import { unlink } from 'node:fs/promises';
import { join } from 'node:path';

const TEST_DIR = join(import.meta.dirname, '..');

/**
 * Path of a scratch file in `__test__`. Test files run in parallel, so `name`
 * must be unique across the suite.
 */
export function tmpFile(name: string): string {
  return join(TEST_DIR, name);
}

/** Deletes `files`; a file that does not exist is not an error. */
export async function cleanup(...files: string[]): Promise<void> {
  for (const file of files) {
    await unlink(file).catch(() => {});
  }
}
