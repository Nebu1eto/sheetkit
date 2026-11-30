import { instance } from './instance.js';

export const { JsStreamWriter, NativeSheetStreamReader, Workbook } = instance.binding;

const bindingTarget = 'wasm32-wasip1';

// The native loader reports its target under this name, and the declarations
// of this binding derive from the native ones.
export { bindingTarget as __napiBindingTarget };
