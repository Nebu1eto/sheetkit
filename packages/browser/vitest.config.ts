import { configDefaults, defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    globals: true,
    environment: 'node',
    // The real-browser lane runs through vitest.browser.config.ts.
    exclude: [...configDefaults.exclude, '__test__/browser-mode/**'],
  },
});
