import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { TestProject } from 'vitest/node';

declare module 'vitest' {
  export interface ProvidedContext {
    wasmTempRoot: string;
  }
}

/** Create the directory that holds the spool directory of every test file, and remove it after the run. */
export default function setup(project: TestProject): () => void {
  const root = mkdtempSync(join(tmpdir(), 'sheetkit-wasm-'));

  project.provide('wasmTempRoot', root);

  return () => rmSync(root, { recursive: true, force: true });
}
