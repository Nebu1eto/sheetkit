import type { InstantiateOptions } from './loader.js';

let pending: InstantiateOptions | undefined;
let taken = false;

/**
 * Set the options the default instance of `@sheetkit/wasm` loads with.
 *
 * The default instance loads when the package entry is first imported, so
 * call this before that import, which then has to be a dynamic `import()`.
 * Throws when the default instance has already loaded.
 */
export function configure(options: InstantiateOptions): void {
  if (taken) {
    throw new Error('configure() must run before @sheetkit/wasm is first imported');
  }

  pending = options;
}

/** Return the configured options and reject any later {@link configure} call. */
export function takeOptions(): InstantiateOptions | undefined {
  taken = true;

  return pending;
}
