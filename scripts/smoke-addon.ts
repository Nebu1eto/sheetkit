/**
 * Loads the built native addon through the published loader and round-trips a
 * workbook.
 *
 * Usage: `node scripts/smoke-addon.ts <addon-file-name>`, for example
 * `sheetkit.linux-x64-musl.node`. Expects that file and the built JS wrapper in
 * packages/sheetkit. Throws, so it exits with status 1, when the loader picks
 * another binary or a value does not survive.
 */
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { basename } from 'node:path';
import { argv } from 'node:process';
import { Workbook } from '../packages/sheetkit/index.js';

const expected = argv[2];

assert(expected != null, 'usage: node scripts/smoke-addon.ts <addon-file-name>');

// The loader falls back to an installed platform package, so check which
// binary it loaded. Every require() in the process shares this module cache.
const loaded = Object.keys(createRequire(import.meta.url).cache)
  .filter((path) => path.endsWith('.node'))
  .map((path) => basename(path));

assert.deepEqual(loaded, [expected]);

const workbook = new Workbook();

workbook.setCellValue('Sheet1', 'A1', 'text');

workbook.setCellValue('Sheet1', 'B1', 42.5);

workbook.setCellValue('Sheet1', 'C1', true);

const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

assert.deepEqual(reopened.sheetNames, ['Sheet1']);

assert.equal(reopened.getCellValue('Sheet1', 'A1'), 'text');

assert.equal(reopened.getCellValue('Sheet1', 'B1'), 42.5);

assert.equal(reopened.getCellValue('Sheet1', 'C1'), true);

console.log(`${expected}: loaded and round-tripped a workbook`);
