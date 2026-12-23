/**
 * Compiles the Rust snippets of the English documentation against the
 * `sheetkit` crate with encryption enabled.
 *
 * Run from the repository root: `node scripts/check-doc-snippets.ts`. Writes
 * each `rust` code block of README.md and the user documentation to its own
 * binary in a scratch package under target/doc-snippets and runs `cargo check` on them. Prints
 * each compiler error and warning with its position in the Markdown file and
 * exits with status 1 when a snippet has one, or when cargo fails for another
 * reason.
 *
 * A block with a `main` function, or one that holds only items, compiles as it
 * is written. Any other block is a fragment. It compiles as the body of a
 * function with `use sheetkit::*`, and may use the values of `contextValues`
 * that an earlier Rust block of the same page defines with `let`. Every other
 * missing name is an error.
 *
 * Not compiled: blocks marked `rust,ignore`, and, unless they have a `main`
 * function, blocks with a `...` placeholder, lists of function signatures, and
 * blocks that use a crate in `otherCrates`. The output lists these excerpts.
 */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { copyFileSync, globSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { env } from 'node:process';

const scratchDir = join('target', 'doc-snippets');
const targetDir = resolve(env.CARGO_TARGET_DIR ?? 'target');

/** Crates that snippets show but SheetKit does not depend on. */
const otherCrates = ['chrono'];

/**
 * The values that a fragment may take from an earlier Rust block of its page,
 * and their types. A name that no fragment needs is an error.
 */
const contextValues = new Map([
  ['wb', 'sheetkit::Workbook'],
  ['sw', 'sheetkit::StreamWriter'],
  ['style_id', 'u32'],
  ['comment_id', 'String'],
  ['runs', 'Vec<sheetkit::RichTextRun>'],
]);

/** Return types to try for a snippet that has no `main` of its own. */
const resultTypes = ['std::result::Result<(), Box<dyn std::error::Error>>', 'sheetkit::Result<()>'];

interface Snippet {
  /** The name of its binary. */
  name: string;
  file: string;
  /** The line of the opening fence, from 1. */
  line: number;
  body: string;
  /** The names in `contextValues` that earlier blocks of the page define. */
  available: string[];
  /** Those of `available` that the compiler does not find in the block itself. */
  context: string[];
}

/** The fields read from a line of `cargo check --message-format json`. */
interface CargoMessage {
  reason: string;
  target?: { name: string };
  message?: {
    level: string;
    message: string;
    code: { code: string } | null;
    spans: { file_name: string; line_start: number; is_primary: boolean }[];
  };
}

/** Returns Rust source with a space for each comment, string, and character literal. */
function codeOnly(source: string): string {
  // In order: line comment, start of a block comment, raw string, string, and
  // character. A lifetime such as 'a has no closing quote and does not match.
  const token =
    /\/\/[^\n]*|\/\*|(?<!\w)(?:b|c)?r(#*)"[^]*?"\1|"(?:\\[^]|[^"\\])*"|'(?:\\(?:u\{[^}]*\}|x..|.)|[^\\'\n])'/gu;

  let code = '';
  let position = 0;

  for (let match = token.exec(source); match != null; match = token.exec(source)) {
    code += `${source.slice(position, match.index)} `;
    position = token.lastIndex;

    // Rust block comments nest.
    for (let depth = match[0] === '/*' ? 1 : 0; depth > 0 && position < source.length;) {
      const mark = source.slice(position, position + 2);

      if (mark === '/*') depth += 1;

      if (mark === '*/') depth -= 1;
      position += mark === '/*' || mark === '*/' ? 2 : 1;
    }

    token.lastIndex = position;
  }

  return code + source.slice(position);
}

function definesValue(code: string, name: string): boolean {
  return new RegExp(`\\blet\\s+(?:mut\\s+)?${name}\\b`).test(code);
}

/** Returns the `rust` blocks of a Markdown file that are meant to compile. */
function readSnippets(file: string): Snippet[] {
  const text = readFileSync(file, 'utf8');
  const fences = text.matchAll(/^( *)(~{3,}|`{3,}) *(\S+)[^\n]*\n(.*?)^\1\2 *$/gms);
  const defined = new Set<string>();
  const snippets: Snippet[] = [];

  for (const fence of fences) {
    const [, indent = '', , info = '', block = ''] = fence;

    if (!/^rust(?:,|$)/.test(info) || info === 'rust,ignore') continue;

    const body = block
      .split('\n')
      .map((line) => (line.startsWith(indent) ? line.slice(indent.length) : line))
      .join('\n');

    const names = [...contextValues.keys()];
    const code = codeOnly(body);
    const available = [...defined];

    for (const name of names) {
      if (definesValue(code, name)) defined.add(name);
    }

    const line = text.slice(0, fence.index).split('\n').length;
    const name = `${file}_${line}`.replaceAll(/\W+/g, '_');

    snippets.push({ name, file, line, body, available, context: [] });
  }

  return snippets;
}

/** Returns the name in a compiler message about a value that is not defined. */
function missingValue(message: string): string | undefined {
  return /^cannot find value `(\w+)`/.exec(message)?.[1];
}

function hasMain({ body }: Snippet): boolean {
  return /\bfn main\s*\(/.test(body);
}

/** Reports whether every statement of a block is an item, such as a function. */
function hasOnlyItems({ body }: Snippet): boolean {
  const item =
    /^(?:\/\/|#\[|[)}]|(?:pub|use|fn|async|unsafe|struct|enum|impl|trait|type|const|static|mod)\b)/;

  return body.split('\n').every((line) => line === '' || line.startsWith(' ') || item.test(line));
}

/** Reports whether a snippet is an excerpt that cannot compile by design. */
function isExcerpt(snippet: Snippet): boolean {
  const code = codeOnly(snippet.body);
  const signature = /^\s*(?:pub )?fn [^{}]*;\s*$/m;

  return (
    !hasMain(snippet) &&
    (code.includes('...') ||
      signature.test(code) ||
      otherCrates.some((name) => new RegExp(`\\b${name}::`).test(code)))
  );
}

/** Returns the source of the binary for a snippet, and the lines put before it. */
function wrap(snippet: Snippet, resultType: string) {
  const { body, context } = snippet;

  if (hasMain(snippet)) return { source: body, offset: 0 };

  // Nothing calls the items that the block shows.
  if (hasOnlyItems(snippet)) {
    return { source: `#![allow(dead_code)]\n${body}\nfn main() {}\n`, offset: 1 };
  }

  // Only some fragments change the workbook that they are given.
  const parameters = context.map(
    (name) => `#[allow(unused_mut)] mut ${name}: ${contextValues.get(name)}`,
  );

  // A fragment may bind a result to show its type or name and leave the use to
  // the reader. No other lint is allowed for the code of the documentation.
  const header = [
    '#[allow(unused_imports)] use sheetkit::*;',
    'fn main() { let _ = snippet; }',
    '#[allow(unused_variables)]',
    `fn snippet(${parameters.join(', ')}) -> ${resultType} {`,
  ];

  const isStatement = /[;}]\s*$/.test(body.replaceAll(/(?<=^|\s)\/\/.*$/gm, ''));
  const end = isStatement ? 'Ok(())\n}\n' : ';\nOk(())\n}\n';

  return { source: `${header.join('\n')}\n${body}\n${end}`, offset: header.length };
}

/**
 * Compiles the snippets and returns the errors and warnings of each one that
 * has any. Adds a value that a fragment misses to its `context` when it is
 * available, so that the next call supplies it. Throws when cargo fails and the
 * output of no snippet explains it.
 */
function check(snippets: Snippet[], resultType: string): Map<Snippet, string[]> {
  const binDir = join(scratchDir, 'src', 'bin');

  rmSync(scratchDir, { recursive: true, force: true });
  mkdirSync(binDir, { recursive: true });

  writeFileSync(
    join(scratchDir, 'Cargo.toml'),
    `[package]
name = "doc-snippets"
version = "0.0.0"
edition = "2021"
publish = false

[dependencies]
sheetkit = { path = ${JSON.stringify(resolve('crates', 'sheetkit'))}, features = ["encryption"] }
# Its types are part of the date and time API, so snippets use it directly.
jiff = "1"

[workspace]
`,
  );
  // Resolves the dependencies to the versions that the workspace uses.
  copyFileSync('Cargo.lock', join(scratchDir, 'Cargo.lock'));

  const byName = new Map<string, { snippet: Snippet; offset: number }>();

  for (const snippet of snippets) {
    const { source, offset } = wrap(snippet, resultType);

    writeFileSync(join(binDir, `${snippet.name}.rs`), source);
    byName.set(snippet.name, { snippet, offset });
  }

  const cargo = spawnSync(
    'cargo',
    ['check', '--bins', '--keep-going', '--message-format', 'json', '--target-dir', targetDir],
    { cwd: scratchDir, encoding: 'utf8', maxBuffer: 1024 * 1024 * 1024 },
  );

  const problems = new Map<Snippet, string[]>();
  /** The snippets that compiled, and those with an error that says why not. */
  const explained = new Set<Snippet>();
  const otherErrors: string[] = [];

  for (const line of (cargo.stdout ?? '').split('\n')) {
    if (!line.startsWith('{')) continue;

    // SAFETY: cargo's documented JSON output, one object per line.
    const { reason, target, message } = JSON.parse(line) as CargoMessage;
    const entry = byName.get(target?.name ?? '');

    if (reason === 'compiler-artifact' && entry != null) explained.add(entry.snippet);

    if (reason !== 'compiler-message' || message == null) continue;

    const isError = message.level.startsWith('error');

    if (!isError && message.level !== 'warning') continue;

    if (entry == null) {
      if (isError) otherErrors.push(message.message);
      continue;
    }

    const { snippet, offset } = entry;

    // These lines only count the messages before them.
    if (/^(?:aborting due to|\d+ warnings? emitted)/.test(message.message)) continue;

    if (isError) explained.add(snippet);

    const missing = missingValue(message.message);

    if (
      missing != null &&
      snippet.available.includes(missing) &&
      !snippet.context.includes(missing) &&
      !hasMain(snippet) &&
      !hasOnlyItems(snippet)
    ) {
      snippet.context.push(missing);
    }

    const span = message.spans.find(
      (candidate) => candidate.is_primary && candidate.file_name.endsWith(`${snippet.name}.rs`),
    );

    const position = snippet.line + (span == null ? 0 : span.line_start - offset);
    const code = message.code == null ? '' : `[${message.code.code}]`;
    const list = problems.get(snippet) ?? [];

    list.push(`${snippet.file}:${position}: ${message.level}${code}: ${message.message}`);
    problems.set(snippet, list);
  }

  const unexplained = snippets.filter((snippet) => !explained.has(snippet));
  const allCompiled = snippets.every((snippet) => explained.has(snippet) && !problems.has(snippet));

  assert(
    cargo.error == null &&
      otherErrors.length === 0 &&
      unexplained.length === 0 &&
      (cargo.status === 0 || (cargo.status != null && !allCompiled)),
    [
      `cargo check failed outside the snippets (status ${cargo.status}, signal ${cargo.signal})`,
      ...(cargo.error == null ? [] : [cargo.error.message]),
      ...otherErrors,
      ...unexplained.map(({ file, line }) => `${file}:${line}: not compiled`),
      cargo.stderr ?? '',
    ].join('\n'),
  );

  return problems;
}

// contributing.md and architecture.md show internal code, not the public API.
const files = globSync([
  'README.md',
  'docs/{index,getting-started,performance}.md',
  'docs/{guide,api-reference}/**/*.md',
]).toSorted();

const all = files.flatMap((file) => readSnippets(file));
const excerpts = all.filter((snippet) => isExcerpt(snippet));
const snippets = all.filter((snippet) => !excerpts.includes(snippet));

assert(snippets.length > 0, 'found no Rust snippet; run this from the repository root');

const [resultType, ...otherResultTypes] = resultTypes;

assert(resultType != null);

const failures = check(snippets, resultType);

// The first pass finds the values that a fragment misses, this one supplies them.
const supplied = snippets.filter(({ context }) => context.length > 0);

if (supplied.length > 0) {
  const problems = check(supplied, resultType);

  for (const snippet of supplied) {
    const list = problems.get(snippet);

    if (list == null) failures.delete(snippet);
    else failures.set(snippet, list);
  }
}

// A snippet that never compiles keeps the messages of the first return type.
for (const otherType of otherResultTypes) {
  if (failures.size === 0) break;

  const problems = check([...failures.keys()], otherType);

  for (const snippet of failures.keys()) {
    if (!problems.has(snippet)) failures.delete(snippet);
  }
}

// cargo reports the binaries in no fixed order.
for (const snippet of snippets) {
  for (const problem of failures.get(snippet) ?? []) {
    console.error(problem);
  }
}

for (const { file, line } of excerpts) console.log(`${file}:${line}: excerpt, not compiled`);

for (const name of contextValues.keys()) {
  const count = snippets.filter(({ context }) => context.includes(name)).length;

  console.log(`${count} fragments take ${name} from an earlier block`);

  if (count === 0) {
    console.error(`no fragment takes ${name}; remove it from contextValues`);
    process.exitCode = 1;
  }
}

console.log(`${snippets.length} Rust snippets checked, ${excerpts.length} excerpts skipped`);

if (failures.size > 0) {
  console.error(`${failures.size} snippets do not compile without errors and warnings`);
  process.exitCode = 1;
}
