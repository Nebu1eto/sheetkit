/** A function as the view calls it: with a receiver and a list of arguments. */
type Method<Receiver> = (this: Receiver, ...args: never[]) => void;

/**
 * Call `method` with `receiver` as `this` and `args`, reading nothing from
 * `method`. This is `Function.prototype.apply` taken once, when the module
 * loads, and invoked through `Function.prototype.call`, so an own `call`,
 * `apply`, or `bind` property of `method` does not matter.
 */
// SAFETY: `call.bind(apply)` is `(method, receiver, args) =>
// apply.call(method, receiver, args)`, which is `method.apply(receiver,
// args)` without the lookup; the cast only states that signature.
export const applyMethod = Function.prototype.call.bind(Function.prototype.apply) as <
  Receiver,
  Args extends unknown[],
  Result,
>(
  method: (this: Receiver, ...args: Args) => Result,
  receiver: Receiver,
  args: Args,
) => Result;

function isMethod<Value, Receiver>(value: Value): value is Value & Method<Receiver> {
  return typeof value === 'function';
}

/**
 * Return a view of `target` whose members named in `overrides` are replaced.
 *
 * The view answers only what calling code does with an object:
 *
 * - Reading a member that `overrides` lacks reads `target[key]` at that
 *   moment, so getters, inheritance, and proxy traps of `target` apply with
 *   `target` as the receiver. A function read this way is returned as a
 *   wrapper that calls it with `target` as `this`, one wrapper per function.
 *   The wrapper is not the function (`view.method !== target.method`), does
 *   not construct with `new`, and lacks the function's own properties, such
 *   as `realpathSync.native`.
 * - `key in view` is `key in target`, overridden keys included.
 * - Assigning `view[key]` assigns `target[key]`, and deleting it deletes
 *   `target[key]`. An overridden key keeps reading its override afterwards.
 * - `Object.getPrototypeOf(view)` and `instanceof` ask `target` when they run.
 *
 * Nothing is read from `target` until one of those happens. `Object.keys`,
 * spreading, and `Object.getOwnPropertyDescriptor` see an empty object, and
 * `structuredClone` throws, as it does for every proxy. The view refuses
 * defining a property, changing the prototype, and preventing extensions:
 * the `Object.*` forms, including `Object.freeze` and `Object.seal`, throw a
 * `TypeError`, and the `Reflect.*` forms return `false`. This keeps the
 * proxy target empty and extensible so that no proxy invariant ever
 * constrains the answers above.
 */
export function override<Target extends object>(
  target: Target,
  overrides: Partial<Target>,
): Target {
  const wrappers = new WeakMap<Method<Target>, Method<Target>>();

  // SAFETY: the shell is only the proxy target, and the traps below never
  // let it gain a property or stop being extensible. Every read, `in` check,
  // write, and prototype query is answered from `target` or `overrides`, so
  // the shell itself is never observed as a `Target`.
  const shell = Object.create(null) as Target;

  return new Proxy(shell, {
    get(_shell, key) {
      // SAFETY: an ordinary read by a key that `target` lacks yields what its
      // prototypes, getters, or traps give, else `undefined`; the cast only
      // names the key so that the read types.
      const name = key as keyof Target;

      if (Object.hasOwn(overrides, key)) return overrides[name];

      const value = target[name];

      if (!isMethod<typeof value, Target>(value)) return value;

      const known = wrappers.get(value);

      if (known !== undefined) return known;

      const wrapper = (...args: never[]): void => applyMethod(value, target, args);

      wrappers.set(value, wrapper);

      return wrapper;
    },
    has(_shell, key) {
      return key in target;
    },
    set(_shell, key, value) {
      return Reflect.set(target, key, value);
    },
    deleteProperty(_shell, key) {
      return Reflect.deleteProperty(target, key);
    },
    // The shell stays extensible, so any prototype may be reported.
    getPrototypeOf() {
      return Object.getPrototypeOf(target);
    },
    defineProperty: () => false,
    setPrototypeOf: () => false,
    preventExtensions: () => false,
  });
}
