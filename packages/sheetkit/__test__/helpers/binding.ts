/** True when the suite runs on the WebAssembly binding (`vitest.wasm.config.ts`). */
export const isWasmBinding = process.env.SHEETKIT_BINDING === 'wasm';
