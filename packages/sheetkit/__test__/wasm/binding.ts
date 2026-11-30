import * as fs from 'node:fs';
import { join } from 'node:path';
// The built loader of packages/wasm; `pnpm -r build` builds it after this package.
import { instantiate } from '../../../wasm/dist/loader.js';
import { inject } from 'vitest';

/**
 * Stand-in for the native `binding.js` under `vitest.wasm.config.ts`.
 *
 * Every test file evaluates this module afresh, so each file runs on its own
 * module instance and a trap latches only the file that caused it. Paths
 * resolve on the real file system through `node:fs`, and spool files go to a
 * per-file directory under the one the global setup creates.
 */
const tempDirectory = fs.mkdtempSync(join(inject('wasmTempRoot'), 'file-'));

const { binding } = await instantiate({
  fileSystem: fs,
  tempDirectory,
  debug: process.env.SHEETKIT_WASM_DEBUG === '1',
});

export const { JsStreamWriter, NativeSheetStreamReader, Workbook } = binding;

const bindingTarget = 'wasm32-wasip1';

export { bindingTarget as __napiBindingTarget };
