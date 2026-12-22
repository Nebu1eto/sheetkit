/**
 * Checks the CI and release hardening invariants.
 *
 * Run from the repository root: `node scripts/check-ci-hardening.ts`.
 * Reads .github/workflows/*.yml and *.yaml, the manifests of the packages
 * under packages/, and git state, prints one line per violation, and exits
 * with status 1 when any invariant is broken.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const workflowDir = join('.github', 'workflows');

/** Jobs allowed to request `id-token: write`, as `<file>:<job>`. */
const oidcJobs = new Set(['release.yml:publish', 'docs.yml:deploy']);

/** The script of packages/wasm that runs cargo, which must pass it `--locked`. */
const wasmBuildScript = 'build:wasm';

const violations: string[] = [];

interface PackageManifest {
  private?: boolean;
  files?: string[];
  scripts?: Record<string, string>;
  dependencies?: Record<string, string>;
  devDependencies?: Record<string, string>;
}

/** Reads `packages/<dir>/package.json`. */
function readManifest(dir: string): PackageManifest {
  // SAFETY: a package.json of this repository; only the optional fields above are read.
  return JSON.parse(readFileSync(join('packages', dir, 'package.json'), 'utf8')) as PackageManifest;
}

interface WorkflowLine {
  file: string;
  line: number;
  text: string;
  job: string | null;
}

/** Splits a workflow into lines tagged with the job each line belongs to. */
function readWorkflow(file: string): WorkflowLine[] {
  const lines = readFileSync(join(workflowDir, file), 'utf8').split('\n');
  const result: WorkflowLine[] = [];
  let inJobs = false;
  let job: string | null = null;

  for (const [index, text] of lines.entries()) {
    const topLevel = /^([A-Za-z_][\w-]*):/.exec(text);

    if (topLevel != null) {
      inJobs = topLevel[1] === 'jobs';
      job = null;
    } else if (inJobs) {
      const jobKey = /^ {2}([A-Za-z_][\w-]*):\s*$/.exec(text);

      if (jobKey != null) {
        job = jobKey[1] ?? null;
      }
    }

    result.push({ file, line: index + 1, text, job });
  }

  return result;
}

/** Joins shell continuation lines so one command reads as one string. */
function logicalCommands(lines: WorkflowLine[]): WorkflowLine[] {
  const result: WorkflowLine[] = [];
  let pending: WorkflowLine | null = null;

  for (const entry of lines) {
    const current: WorkflowLine =
      pending == null ? entry : { ...pending, text: `${pending.text} ${entry.text.trim()}` };

    if (current.text.trimEnd().endsWith('\\')) {
      pending = { ...current, text: current.text.trimEnd().slice(0, -1) };
    } else {
      pending = null;
      result.push(current);
    }
  }

  return result;
}

function report(entry: WorkflowLine, message: string): void {
  violations.push(`${entry.file}:${entry.line}: ${message}`);
}

const files = readdirSync(workflowDir).filter((name) => /\.ya?ml$/.test(name));
const workflows = new Map(files.map((file) => [file, readWorkflow(file)]));

/** Jobs, as `<file>:<job>`, that assert the lockfile with `cargo fetch --locked`. */
const lockCheckedJobs = new Set<string>();

/** The same for fuzz/Cargo.lock, which belongs to a separate Cargo workspace. */
const fuzzLockCheckedJobs = new Set<string>();

for (const lines of workflows.values()) {
  for (const entry of lines) {
    const key = `${entry.file}:${entry.job ?? '<workflow>'}`;

    if (/\bcargo fetch --locked --manifest-path fuzz\/Cargo\.toml\b/.test(entry.text)) {
      fuzzLockCheckedJobs.add(key);
    } else if (/\bcargo fetch --locked\b/.test(entry.text)) {
      lockCheckedJobs.add(key);
    }
  }
}

for (const lines of workflows.values()) {
  for (const entry of lines) {
    // Every action is pinned to a full commit SHA with a version comment.
    const uses = /^\s*(?:- )?uses:\s*(\S+)(.*)$/.exec(entry.text);

    if (uses != null) {
      const ref = uses[1] ?? '';
      const rest = uses[2] ?? '';

      if (!ref.startsWith('./') && !/^[\w.-]+\/[\w./-]+@[0-9a-f]{40}$/.test(ref)) {
        report(entry, `action ${ref} is not pinned to a full commit SHA`);
      } else if (!ref.startsWith('./') && !/^\s+# \S+/.test(rest)) {
        report(entry, `action ${ref} has no version comment`);
      }
    }

    // OIDC only where a job publishes or deploys.
    if (
      /\bid-token:\s*write\b/.test(entry.text) ||
      /\bpermissions:\s*write-all\b/.test(entry.text)
    ) {
      const key = `${entry.file}:${entry.job ?? '<workflow>'}`;

      if (!oidcJobs.has(key) || /write-all/.test(entry.text)) {
        report(entry, `id-token: write is granted to ${key}`);
      }
    }
  }

  // Cargo commands that resolve dependencies use the lockfile.
  for (const entry of logicalCommands(lines)) {
    if (entry.text.trimStart().startsWith('#')) {
      continue;
    }

    // A single | also separates commands, as in `pnpm ... build | tee log`.
    for (const segment of entry.text.split(/&&|\|\|?|;/)) {
      const resolves = /\bcargo (?:build|run|clippy|test|llvm-cov|doc)\b/.test(segment);
      const napi = /\bpnpm build:napi\b/.test(segment);
      const wasmScript = /\bbuild-wasm\.ts\b/.test(segment);

      // These compile through cargo without taking --locked themselves, so
      // the job must assert the lockfile first. `pnpm build:wasm` takes
      // --locked from its package script, which is checked below.
      const indirect =
        /\bcargo publish\b/.test(segment) ||
        /\bpublish-crates\.sh\b/.test(segment) ||
        /\bpnpm (?:--filter \S+ |-r |--recursive )?build\s*$/.test(segment) ||
        /\bpnpm (?:--filter \S+ )?build:wasm\b/.test(segment) ||
        /\bpnpm docs:build\b/.test(segment);

      if (
        (resolves && !/\s--locked\b/.test(segment)) ||
        ((napi || wasmScript) && !/ -- --locked\b/.test(segment))
      ) {
        report(entry, 'cargo build without --locked');
      } else if (indirect && !lockCheckedJobs.has(`${entry.file}:${entry.job ?? '<workflow>'}`)) {
        report(entry, 'cargo build in a job without "cargo fetch --locked"');
      }

      // cargo fuzz takes no --locked option.
      if (
        /\bcargo (?:\+\S+ )?fuzz (?:build|run)\b/.test(segment) &&
        !fuzzLockCheckedJobs.has(`${entry.file}:${entry.job ?? '<workflow>'}`)
      ) {
        report(entry, 'cargo fuzz in a job that does not check fuzz/Cargo.lock');
      }
    }
  }
}

const release = workflows.get('release.yml') ?? [];

// The publish job runs behind a protected environment.
if (
  !release.some(
    (entry) => entry.job === 'publish' && /^\s+environment:\s*release\s*$/.test(entry.text),
  )
) {
  violations.push('release.yml: the publish job has no "environment: release"');
}

// Nothing is published before CI has passed for the tagged commit and every
// built addon has been loaded on its own platform.
const publishLines = release.filter((entry) => entry.job === 'publish');

for (const job of ['smoke', 'verify']) {
  if (!publishLines.some((entry) => entry.text.trim() === `- ${job}`)) {
    violations.push(`release.yml: the publish job does not need the ${job} job`);
  }
}

if (
  !release.some(
    (entry) => entry.job === 'verify' && /^\s+run: scripts\/wait-for-ci\.sh\b/.test(entry.text),
  )
) {
  violations.push('release.yml: the verify job does not run scripts/wait-for-ci.sh');
}

// The platform packages go to npm before @sheetkit/node, which depends on them.
const platformAt = publishLines.find((entry) => entry.text.includes("--filter '@sheetkit/node-*'"));
const nodeAt = publishLines.find((entry) => entry.text.includes("--filter '@sheetkit/node'"));

if (platformAt == null || nodeAt == null || platformAt.line > nodeAt.line) {
  violations.push('release.yml: the platform packages are not published before @sheetkit/node');
}

// Release builds restore no mutable cache.
for (const entry of release) {
  if (
    /uses:\s*(?:actions\/cache(?:\/restore)?|Swatinem\/rust-cache)@/.test(entry.text) ||
    /^\s+cache:/.test(entry.text)
  ) {
    report(entry, 'release builds must not restore a cache');
  }
}

// setup-zig restores its compiler cache unless told not to.
const setupZigSteps = release.filter((entry) => /uses:\s*mlugg\/setup-zig@/.test(entry.text));
const zigCacheOff = release.filter((entry) => /^\s+use-cache:\s*false\s*$/.test(entry.text));

if (setupZigSteps.length > zigCacheOff.length) {
  violations.push('release.yml: mlugg/setup-zig must set "use-cache: false"');
}

// Every workflow builds the wasm package through `pnpm build:wasm`, so that
// script is what must hand --locked to cargo.
const wasmScripts = readManifest('wasm').scripts ?? {};

if (!/\bbuild-wasm\.ts -- --locked\b/.test(wasmScripts[wasmBuildScript] ?? '')) {
  violations.push(`packages/wasm/package.json: "${wasmBuildScript}" does not pass -- --locked`);
}

if (!new RegExp(`\\bpnpm ${wasmBuildScript}\\b`).test(wasmScripts.build ?? '')) {
  violations.push(`packages/wasm/package.json: "build" does not run "pnpm ${wasmBuildScript}"`);
}

// The wasm build reads the binding.d.ts that the @sheetkit/node build
// writes, so the workspace graph must build node first and never the reverse.
const wasmManifest = readManifest('wasm');
const nodeManifest = readManifest('sheetkit');

if (wasmManifest.devDependencies?.['@sheetkit/node'] !== 'workspace:*') {
  violations.push('packages/wasm/package.json: @sheetkit/node is not a workspace:* devDependency');
}

if (
  nodeManifest.dependencies?.['@sheetkit/wasm'] !== undefined ||
  nodeManifest.devDependencies?.['@sheetkit/wasm'] !== undefined
) {
  violations.push('packages/sheetkit/package.json: depends on @sheetkit/wasm, a cycle');
}

// `pnpm publish --recursive` publishes every public workspace package, and
// dist/ is not tracked, so the publish job must download each built dist/
// before it publishes.
const publishAt = publishLines.find((entry) => /\bpnpm publish\b/.test(entry.text))?.line;

for (const dir of readdirSync('packages')) {
  if (!existsSync(join('packages', dir, 'package.json'))) continue;

  const manifest = readManifest(dir);

  if (manifest.private === true) continue;

  if (!(manifest.files ?? []).some((file) => file === 'dist' || file.startsWith('dist/'))) continue;

  const target = `packages/${dir}/dist`;

  const downloaded = publishLines.some(
    (entry) =>
      entry.text.trim() === `path: ${target}` && publishAt !== undefined && entry.line < publishAt,
  );

  if (!downloaded) {
    violations.push(`release.yml: the publish job does not download ${target} before publishing`);
  }
}

// The lockfiles exist and are not ignored, so they can be tracked.
for (const lockfile of ['Cargo.lock', join('fuzz', 'Cargo.lock')]) {
  if (!existsSync(lockfile)) {
    violations.push(`${lockfile}: missing`);
    continue;
  }

  // git check-ignore exits with 0 when ignored and 1 when not ignored.
  const status = spawnSync('git', ['check-ignore', '-q', lockfile]).status;

  if (status === 0) {
    violations.push(`${lockfile}: ignored by .gitignore`);
  } else if (status !== 1) {
    violations.push(`${lockfile}: git check-ignore failed with status ${String(status)}`);
  }
}

for (const violation of violations) {
  console.error(violation);
}

if (violations.length > 0) {
  process.exitCode = 1;
} else {
  console.log(`CI hardening checks passed for ${files.length} workflows`);
}
