import { defineConfig } from 'tsdown';

export default defineConfig({
  // `open-flags.ts` is an entry so that its tests can type the built module.
  entry: ['index.ts', 'instance.ts', 'loader.ts', 'configure.ts', 'files.ts', 'open-flags.ts'],
  outDir: 'dist',
  format: 'esm',
  // The declaration plugin turns on source maps for every output when the
  // tsconfig enables declarationMap, overriding `sourcemap` below.
  dts: { sourcemap: false },
  unbundle: true,
  clean: false,
  fixedExtension: false,
  sourcemap: false,
  deps: {
    neverBundle: [/\.\/binding/],
  },
});
