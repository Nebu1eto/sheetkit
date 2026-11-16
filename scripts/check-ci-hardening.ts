/**
 * Checks the CI and release hardening invariants.
 *
 * Run from the repository root: `node scripts/check-ci-hardening.ts`.
 * Reads .github/workflows/*.yml and *.yaml and git state, prints one line
 * per violation, and exits with status 1 when any invariant is broken.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const workflowDir = join('.github', 'workflows');

/** Jobs allowed to request `id-token: write`, as `<file>:<job>`. */
const oidcJobs = new Set(['release.yml:publish', 'docs.yml:deploy']);

const violations: string[] = [];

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

for (const lines of workflows.values()) {
  for (const entry of lines) {
    if (/\bcargo fetch --locked\b/.test(entry.text)) {
      lockCheckedJobs.add(`${entry.file}:${entry.job ?? '<workflow>'}`);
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

    for (const segment of entry.text.split(/&&|\|\||;/)) {
      const resolves = /\bcargo (?:build|clippy|test|llvm-cov|doc)\b/.test(segment);
      const napi = /\bpnpm build:napi\b/.test(segment);

      // These compile through cargo without taking --locked themselves, so
      // the job must assert the lockfile first.
      const indirect =
        /\bcargo publish\b/.test(segment) ||
        /\bpnpm (?:--filter \S+ )?build\s*$/.test(segment) ||
        /\bpnpm docs:build\b/.test(segment);

      if (
        (resolves && !/\s--locked\b/.test(segment)) ||
        (napi && !/ -- --locked\b/.test(segment))
      ) {
        report(entry, 'cargo build without --locked');
      } else if (indirect && !lockCheckedJobs.has(`${entry.file}:${entry.job ?? '<workflow>'}`)) {
        report(entry, 'cargo build in a job without "cargo fetch --locked"');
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

// The review job uses the scoped workflow token and a pinned marketplace.
const review = workflows.get('claude-code-review.yml') ?? [];

if (
  !review.some((entry) =>
    /^\s+github_token:\s*\$\{\{\s*secrets\.GITHUB_TOKEN\s*\}\}/.test(entry.text),
  )
) {
  violations.push('claude-code-review.yml: github_token is not the workflow GITHUB_TOKEN');
}

for (const entry of review) {
  if (/^\s+plugin_marketplaces:.*https?:\/\//.test(entry.text)) {
    report(entry, 'plugin marketplace is fetched from a moving remote ref');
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
