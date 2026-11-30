/**
 * Types for `@napi-rs/wasm-runtime`, which ships none. The runtime re-exports
 * these names from the packages that declare them.
 */
declare module '@napi-rs/wasm-runtime' {
  import type { WASIInstance } from '@emnapi/core';
  import type { SyncWASIOptions } from '@tybys/wasm-util';

  /**
   * The WASI of `@tybys/wasm-util`. Under synchronous options it returns none
   * of the promises that its own declaration allows for. Its `fs` option is
   * the public file system type, which carries the calls WASI makes only by
   * contract.
   */
  export class WASI implements WASIInstance {
    constructor(options?: Omit<SyncWASIOptions, 'fs'> & { fs?: import('./loader.js').FileSystem });
    initialize(instance: WebAssembly.Instance): void;
    start(instance: WebAssembly.Instance): number;
  }
}

declare module '@napi-rs/wasm-runtime/fs' {
  import type { BufferCtor } from '@emnapi/runtime';

  export const Buffer: BufferCtor;
  /** Create an in-memory file system that provides every call WASI makes. */
  export function memfs(): { fs: import('./loader.js').FileSystem };
}
