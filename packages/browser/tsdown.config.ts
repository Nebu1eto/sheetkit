import { defineConfig } from 'tsdown';

export default defineConfig({
  // `src/platform.ts` is an entry so that its declarations keep every export.
  entry: ['index.ts', 'configure.ts', 'src/platform.ts'],
  outDir: 'dist',
  format: 'esm',
  // The declaration plugin turns on source maps for every output when the
  // tsconfig enables declarationMap, overriding `sourcemap` below.
  dts: { sourcemap: false },
  unbundle: true,
  clean: false,
  fixedExtension: false,
  sourcemap: false,
  // The wrapper declares `Symbol.dispose` on stream writers, which ES2022
  // lacks. The declaration bundler drops `reference lib` directives from the
  // sources, so the declaration that needs one gets it here.
  banner: ({ fileName }) =>
    fileName === 'src/index.d.ts' ? '/// <reference lib="esnext.disposable" />' : undefined,
  deps: {
    neverBundle: [/^@sheetkit\/wasm/],
  },
});
