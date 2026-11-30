import { defineConfig } from 'tsdown';

export default defineConfig({
  entry: ['index.ts', 'buffer-codec.ts', 'sheet-data.ts', 'open-options.ts', 'platform.ts'],
  outDir: '.',
  format: 'esm',
  dts: true,
  unbundle: true,
  clean: false,
  fixedExtension: false,
  sourcemap: false,
  deps: {
    neverBundle: [/\.\/binding/],
  },
});
