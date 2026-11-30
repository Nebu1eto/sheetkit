import { defineConfig } from 'vite';

export default defineConfig({
  // The default `iife` worker format rejects the top-level `await` that
  // `@sheetkit/browser` uses to load its WebAssembly module.
  worker: { format: 'es' },
});
