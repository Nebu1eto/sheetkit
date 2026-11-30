import { fileURLToPath } from 'node:url';
import { defineConfig, type Plugin } from 'vitest/config';

const NATIVE_BINDING = fileURLToPath(new URL('./binding.js', import.meta.url));
const WASM_BINDING = fileURLToPath(new URL('./__test__/wasm/binding.ts', import.meta.url));

/** Resolve every import of the native `binding.js` to the WebAssembly stand-in. */
function wasmBinding(): Plugin {
  return {
    name: 'sheetkit-wasm-binding',
    enforce: 'pre',
    async resolveId(source, importer, options) {
      if (!source.endsWith('binding.js')) return null;

      const resolved = await this.resolve(source, importer, { ...options, skipSelf: true });

      return resolved?.id === NATIVE_BINDING ? WASM_BINDING : null;
    },
  };
}

/**
 * Run the Node.js suite against the WebAssembly binding. Files that cannot
 * hold on a single-threaded WASI module are excluded with the reason.
 */
export default defineConfig({
  plugins: [wasmBinding()],
  test: {
    globals: true,
    environment: 'node',
    globalSetup: ['./__test__/global-setup.ts', './__test__/wasm/global-setup.ts'],
    env: { SHEETKIT_BINDING: 'wasm' },
    exclude: ['**/node_modules/**'],
  },
});
