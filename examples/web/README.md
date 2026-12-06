SheetKit web example
====================

This Vite example runs `@sheetkit/browser` inside a module Web Worker. Pick an
`.xlsx` file to list its sheets and preview the first rows of the first sheet,
or create a small workbook and download it.

Build the workspace packages and start the Vite development server:

~~~~ bash
pnpm -r build
pnpm --filter @sheetkit/example-web dev
~~~~

The worker posts `ready` once SheetKit finishes loading, and the page waits for
that signal before sending work. `vite.config.ts` sets
`worker: { format: 'es' }` because `@sheetkit/browser` uses top-level `await`.
