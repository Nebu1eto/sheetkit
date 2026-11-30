import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    globals: true,
    environment: 'node',
    // The trap test forces garbage collection to run the module's finalizers.
    execArgv: ['--expose-gc'],
  },
});
