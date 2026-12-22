/**
 * Compiles the Rust snippets of the English documentation against the
 * `sheetkit` crate with encryption enabled.
 *
 * Run from the repository root: `node scripts/check-doc-snippets.ts`. Writes
 * each `rust` code block of README.md and the user documentation to its own
 * binary in a scratch package under target/doc-snippets and runs `cargo check` on them. Prints
 * each compiler error with its position in the Markdown file and exits with
 * status 1 when a snippet does not compile.
 *
 * Not compiled: blocks marked `rust,ignore`, blocks with a `...` placeholder,
 * lists of function signatures, and blocks that use a crate in `otherCrates`.
 * A value that only the surrounding text defines is not an error; the other
 * errors of such a block still are.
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

/** Return types to try for a snippet that has no `main` of its own. */
const resultTypes = ['std::result::Result<(), Box<dyn std::error::Error>>', 'sheetkit::Result<()>'];

interface Snippet {
  file: string;
  /** The line of the opening fence, from 1. */
  line: number;
  body: string;
}

/** The fields read from a line of `cargo check --message-format json`. */
interface CargoMessage {
  reason: string;
  target?: { name: string };
  message?: {
    level: string;
    message: string;
    code: { code: string } | null;
    spans: { line_start: number; is_primary: boolean }[];
  };
}

/** Returns the `rust` blocks of a Markdown file that are meant to compile. */
function readSnippets(file: string): Snippet[] {
  const text = readFileSync(file, 'utf8');
  const fences = text.matchAll(/^( *)(~{3,}|`{3,}) *(\S+)[^\n]*\n(.*?)^\1\2 *$/gms);
  const snippets: Snippet[] = [];

  for (const fence of fences) {
    const [, indent = '', , info = '', block = ''] = fence;

    if (info !== 'rust') continue;

    const body = block
      .split('\n')
      .map((line) => (line.startsWith(indent) ? line.slice(indent.length) : line))
      .join('\n');

    snippets.push({ file, line: text.slice(0, fence.index).split('\n').length, body });
  }

  return snippets;
}

/** Reports whether a snippet is an excerpt that cannot compile by design. */
function isExcerpt({ body }: Snippet): boolean {
  const code = body.replaceAll(/\/\/.*$/gm, '');
  const signature = /^\s*(?:pub )?fn [^{}]*;\s*$/m;

  return (
    code.includes('...') ||
    signature.test(code) ||
    otherCrates.some((name) => new RegExp(`\\b${name}::`).test(code))
  );
}

/** Returns the source of the binary for a snippet, and the lines put before it. */
function wrap({ body }: Snippet, resultType: string) {
  if (/\bfn main\s*\(/.test(body)) return { source: body, offset: 0 };

  const usesWorkbook = /\bwb\b/.test(body) && !/\blet (?:mut )?wb\b/.test(body);

  const header = [
    'use sheetkit::*;',
    'fn main() {}',
    `fn snippet() -> ${resultType} {`,
    usesWorkbook ? 'let mut wb: sheetkit::Workbook = todo!();' : '',
  ];

  return { source: `${header.join('\n')}\n${body}\n;Ok(())\n}\n`, offset: header.length };
}

/** Compiles the snippets and returns the errors of each one that fails. */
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

[lints.rust]
warnings = "allow"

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

  for (const [index, snippet] of snippets.entries()) {
    const name = `snippet_${index}`;
    const { source, offset } = wrap(snippet, resultType);

    writeFileSync(join(binDir, `${name}.rs`), source);
    byName.set(name, { snippet, offset });
  }

  const cargo = spawnSync(
    'cargo',
    ['check', '--bins', '--keep-going', '--message-format', 'json', '--target-dir', targetDir],
    { cwd: scratchDir, encoding: 'utf8', maxBuffer: 1024 * 1024 * 1024 },
  );

  const errors = new Map<Snippet, string[]>();
  let reported = 0;

  for (const line of (cargo.stdout ?? '').split('\n')) {
    if (!line.startsWith('{')) continue;

    // SAFETY: cargo's documented JSON output, one object per line.
    const { reason, target, message } = JSON.parse(line) as CargoMessage;
    const entry = byName.get(target?.name ?? '');

    if (reason !== 'compiler-message' || entry == null || message?.level !== 'error') continue;

    reported += 1;

    const span = message.spans.find((candidate) => candidate.is_primary);

    // "aborting due to ..." has no position.
    if (span == null) continue;

    const missingValue =
      ['E0423', 'E0425'].includes(message.code?.code ?? '') &&
      message.message.startsWith('cannot find value');

    if (missingValue) continue;

    const { snippet, offset } = entry;
    const position = `${snippet.file}:${snippet.line + span.line_start - offset}`;
    const code = message.code == null ? '' : `[${message.code.code}]`;
    const list = errors.get(snippet) ?? [];

    list.push(`${position}: error${code}: ${message.message}`);
    errors.set(snippet, list);
  }

  // A failure without a snippet error means that the check itself is broken.
  assert(cargo.status === 0 || reported > 0, `cargo check failed:\n${cargo.stderr}`);

  return errors;
}

// contributing.md and architecture.md show internal code, not the public API.
const files = globSync([
  'README.md',
  'docs/{index,getting-started,performance}.md',
  'docs/{guide,api-reference}/**/*.md',
]).toSorted();

const all = files.flatMap((file) => readSnippets(file));
const snippets = all.filter((snippet) => !isExcerpt(snippet));

assert(snippets.length > 0, 'found no Rust snippet; run this from the repository root');

let failures = new Map<Snippet, string[]>();

for (const [index, resultType] of resultTypes.entries()) {
  const pending = index === 0 ? snippets : [...failures.keys()];

  if (pending.length === 0) break;

  const errors = check(pending, resultType);

  // Keep the errors of the first return type for a snippet that never compiles.
  failures =
    index === 0 ? errors : new Map([...failures].filter(([snippet]) => errors.has(snippet)));
}

// cargo reports the binaries in no fixed order.
for (const snippet of snippets) {
  for (const error of failures.get(snippet) ?? []) {
    console.error(error);
  }
}

const skipped = all.length - snippets.length;

console.log(`${snippets.length} Rust snippets checked, ${skipped} excerpts skipped`);

if (failures.size > 0) {
  console.error(`${failures.size} snippets do not compile`);
  process.exitCode = 1;
}
