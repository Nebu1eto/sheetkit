/**
 * Fails when a published npm package depends on a version with a known
 * advisory.
 *
 * Run from the repository root: `node scripts/audit-published.ts`. Runs
 * `pnpm audit --prod --json`, which covers the whole lockfile, and separates
 * the findings that only private workspace packages (the benchmarks and
 * examples) reach. Those are printed but do not fail the check: they never
 * reach a user, and a permanent failure would hide a new advisory.
 */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

interface Advisory {
  title: string;
  severity: string;
  url: string;
  findings: { version: string; paths: string[] }[];
}

interface AuditReport {
  advisories?: Record<string, Advisory>;
}

/**
 * Reports whether an audit path starts at a private workspace package. pnpm
 * writes `benchmarks/node` as `benchmarks__node`. An unknown start counts as
 * published, so a format change cannot hide a finding.
 */
function startsAtPrivatePackage(path: string): boolean {
  const importer = path.split('>')[0]?.trim() ?? '';
  const manifestPath = join(...importer.split('__'), 'package.json');

  if (!existsSync(manifestPath)) return false;

  // SAFETY: a package.json of this repository; only the optional field is read.
  const manifest = JSON.parse(readFileSync(manifestPath, 'utf8')) as { private?: boolean };

  return manifest.private === true;
}

const audit = spawnSync('pnpm', ['audit', '--prod', '--json'], { encoding: 'utf8' });

assert(audit.error == null, `pnpm audit did not run: ${String(audit.error)}`);

// SAFETY: the output of `pnpm audit --json`; the key read below is asserted.
const report = JSON.parse(audit.stdout) as AuditReport;

// A registry error also prints JSON, but without this key.
assert(report.advisories != null, `pnpm audit reported no result: ${audit.stdout}`);

let failures = 0;

for (const advisory of Object.values(report.advisories)) {
  const paths = advisory.findings.flatMap((finding) => finding.paths);
  const published = paths.filter((path) => !startsAtPrivatePackage(path));
  const affectsUsers = published.length > 0 || paths.length === 0;
  const label = affectsUsers ? 'published' : 'private packages only';

  if (affectsUsers) failures += 1;

  console.log(`[${label}] ${advisory.severity}: ${advisory.title} (${advisory.url})`);

  for (const path of affectsUsers ? published : paths) {
    console.log(`  ${path}`);
  }
}

if (failures > 0) {
  process.exitCode = 1;
} else {
  console.log('No known advisory affects a published npm package');
}
