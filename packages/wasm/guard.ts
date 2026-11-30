import type { NativeBinding } from './loader.js';

const TRAP_MESSAGE =
  'internal error: the SheetKit WebAssembly module trapped and can no longer be used; ' +
  'discard every workbook it holds and load the module again';

/**
 * Latches when the module traps, after which nothing may enter it.
 *
 * The loader shares one latch between the guarded binding and every entry
 * point emnapi reaches on its own: the function table, the exports, and the
 * callbacks it schedules.
 */
export class TrapLatch {
  #cause: Error | null = null;
  /** Calls into the module that are running, counting nested ones. */
  #depth = 0;

  /** Throw when an earlier call trapped. */
  check(): void {
    if (this.#cause !== null) throw trapError(this.#cause);
  }

  /** Whether the module has trapped. */
  get tripped(): boolean {
    return this.#cause !== null;
  }

  /** Latch on `cause` and return the error to throw for it. */
  trip(cause: Error): Error {
    this.#cause ??= cause;

    return trapError(this.#cause);
  }

  /** Run `call`, which enters the module, and latch when it traps. */
  enter<Result>(call: () => Result): Result {
    this.#depth += 1;

    try {
      return call();
    } catch (error) {
      if (isTrap(error)) this.#cause ??= error;

      throw error;
    } finally {
      this.#depth -= 1;
    }
  }

  /** Await `load`, which instantiates the module, as one call into it. */
  async load<Result>(load: () => Promise<Result>): Promise<Result> {
    this.#depth += 1;

    try {
      return await load();
    } finally {
      this.#depth -= 1;
    }
  }

  /**
   * Wrap an entry point of the module that emnapi can call on its own.
   *
   * After a trap the wrapper returns `undefined` without entering. Outside
   * any other call into the module, such as from a finalizer that garbage
   * collection or a timer runs, it latches on a trap and returns
   * `undefined`, because nothing there could catch the error.
   */
  gate<Args extends unknown[], Result>(
    entry: (...args: Args) => Result,
  ): (...args: Args) => Result | undefined {
    return (...args) => {
      if (this.#cause !== null) return undefined;

      const outermost = this.#depth === 0;

      try {
        return this.enter(() => entry(...args));
      } catch (error) {
        if (outermost && this.#cause !== null) return undefined;

        throw error;
      }
    };
  }

  /**
   * Run a callback that emnapi scheduled, unless the module has trapped.
   * What a callback throws once the module has trapped, such as emnapi's own
   * abort for the handle scopes a trapped finalizer left open, is dropped.
   */
  settle(callback: () => void): void {
    if (this.#cause !== null) return;

    try {
      callback();
    } catch (error) {
      if (this.#cause === null) throw error;
    }
  }
}

function trapError(cause: Error): Error {
  return Object.assign(new Error(TRAP_MESSAGE, { cause }), { code: 'GenericFailure' });
}

/**
 * Return whether `value` left the module without unwinding it.
 *
 * A Rust panic aborts as an `unreachable` trap, and exhausting the call stack
 * throws from inside WebAssembly frames. Either way no destructor ran, so
 * locks stay held and state is half-written.
 */
function isTrap(value: unknown): value is Error {
  if (value instanceof WebAssembly.RuntimeError) return true;

  return (
    value instanceof Error &&
    (value.name === 'RangeError' || value.name === 'InternalError') &&
    /call stack|recursion/i.test(value.message)
  );
}

type Method<This, Args extends unknown[], Result> = (this: This, ...args: Args) => Result;

function isMethod(value: unknown): value is Method<object, never[], object> {
  return typeof value === 'function';
}

/** Wrap `call` so that it refuses to run after a trap and latches on a new one. */
function guarded<This, Args extends unknown[], Result>(
  latch: TrapLatch,
  call: Method<This, Args, Result>,
): Method<This, Args, Result> {
  return function (this: This, ...args: Args): Result {
    latch.check();

    try {
      return latch.enter(() => call.apply(this, args));
    } catch (error) {
      throw isTrap(error) ? latch.trip(error) : error;
    }
  };
}

/**
 * Run a synchronous method behind a promise.
 *
 * The native binding runs its asynchronous methods on a worker thread. This
 * module has one thread, where that machinery would only defer the same work
 * and leave the promise pending forever if the work trapped.
 */
function deferred<This, Args extends unknown[], Result>(
  call: Method<This, Args, Result>,
): Method<This, Args, Promise<Result>> {
  return function (this: This, ...args: Args): Promise<Result> {
    return new Promise((resolve) => {
      resolve(call.apply(this, args));
    });
  };
}

type NativeClass = abstract new (...args: never[]) => object;

const FUNCTION_OWN_KEYS = new Set(['length', 'name', 'prototype']);

/** Return whether `value` is a constructor whose instances are those of `native`. */
function standsInFor<Class extends NativeClass>(
  value: (...args: never[]) => object,
  native: Class,
): value is typeof value & Class {
  return value.prototype === native.prototype;
}

/**
 * Return a constructor that stands in for `native` with every entry guarded.
 *
 * Prototype methods and accessors are replaced in place. The static methods
 * are read-only on `native`, so the stand-in carries guarded copies, and it
 * shares the prototype so that `instanceof` and instances made by the module
 * keep working.
 */
function guardClass<Class extends NativeClass>(latch: TrapLatch, native: Class): Class {
  const prototype: object = native.prototype;

  for (const [name, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(prototype))) {
    if (name === 'constructor') continue;

    if (isMethod(descriptor.value)) descriptor.value = guarded(latch, descriptor.value);

    if (descriptor.get !== undefined) descriptor.get = guarded(latch, descriptor.get);

    if (descriptor.set !== undefined) descriptor.set = guarded(latch, descriptor.set);

    Object.defineProperty(prototype, name, descriptor);
  }

  const construct = guarded(latch, (args: never[], newTarget: Function): object =>
    Reflect.construct(native, args, newTarget),
  );

  function Guarded(...args: never[]): object {
    if (new.target === undefined) {
      throw new TypeError(`Class constructor ${native.name} cannot be invoked without 'new'`);
    }

    // Constructing through the stand-in itself must reach the native constructor.
    return construct(args, new.target === Guarded ? native : new.target);
  }

  for (const [name, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(native))) {
    if (FUNCTION_OWN_KEYS.has(name)) continue;

    Object.defineProperty(Guarded, name, {
      value: isMethod(descriptor.value) ? guarded(latch, descriptor.value) : descriptor.value,
      writable: true,
      configurable: true,
    });
  }

  Object.defineProperty(Guarded, 'name', { value: native.name, configurable: true });
  Object.defineProperty(Guarded, 'prototype', { value: prototype });
  Object.defineProperty(prototype, 'constructor', {
    value: Guarded,
    writable: true,
    configurable: true,
  });

  const standIn = Guarded;

  if (!standsInFor(standIn, native)) {
    throw new TypeError(`Cannot guard ${native.name}: its prototype is not shared`);
  }

  return standIn;
}

/**
 * Return `native` with every constructor, method, accessor, and static
 * guarded by `latch`, and its promise-returning methods run synchronously.
 */
export function guardBinding(native: NativeBinding, latch: TrapLatch): NativeBinding {
  const Workbook = guardClass(latch, native.Workbook);

  Workbook.open = deferred(Workbook.openSync);
  Workbook.openBuffer = deferred(Workbook.openBufferSync);
  Workbook.openWithPassword = deferred(Workbook.openWithPasswordSync);
  Workbook.openBufferWithPassword = deferred(Workbook.openBufferWithPasswordSync);
  Workbook.prototype.save = deferred(Workbook.prototype.saveSync);
  Workbook.prototype.saveWithPassword = deferred(Workbook.prototype.saveWithPasswordSync);
  Workbook.prototype.writeBuffer = deferred(Workbook.prototype.writeBufferSync);

  return {
    JsStreamWriter: guardClass(latch, native.JsStreamWriter),
    NativeSheetStreamReader: guardClass(latch, native.NativeSheetStreamReader),
    Workbook,
  };
}
