# SheetKit web example

A Vite page that runs `@sheetkit/browser` in a module Web Worker. Pick an
`.xlsx` file to list its sheets and preview the first rows of the first
sheet, or create a small workbook and download it.

```bash
pnpm -r build
pnpm --filter @sheetkit/example-web dev
```

The worker announces `ready` once SheetKit has loaded, and the page posts
work only after that. `vite.config.ts` sets `worker: { format: 'es' }`,
which the top-level `await` of `@sheetkit/browser` requires.
