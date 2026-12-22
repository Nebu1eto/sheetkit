import { defineConfig } from 'tsdown';

export default defineConfig({
  entry: [
    'index.ts',
    'buffer-codec.ts',
    'sheet-data.ts',
    'open-options.ts',
    'export-common.ts',
    'export-csv.ts',
    'export-html.ts',
    'export-json.ts',
    'import-json.ts',
    'column-names.ts',
    'platform.ts',
  ],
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
