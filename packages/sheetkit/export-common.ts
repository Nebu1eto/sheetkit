import type { ResourceLimitError } from './index.js';
import type { CellValue as SheetDataCellValue, DateValue } from './sheet-data.js';

/**
 * Build an error that carries the stable resource-limit fields.
 *
 * @internal
 */
export function createResourceLimitError(
  message: string,
  metadata: Omit<ResourceLimitError, keyof Error>,
): ResourceLimitError {
  return Object.assign(new Error(message), metadata);
}

/**
 * True for string primitives.
 *
 * @internal
 */
export function isStringValue<Value>(value: Value): value is Value & string {
  return typeof value === 'string';
}

/** True for the date member of a decoded sheet cell value. */
function isSheetDateValue(value: SheetDataCellValue): value is DateValue {
  return typeof value === 'object' && value !== null;
}

/**
 * Text of a decoded cell value: '' for an empty cell, the ISO form of a date when it has one.
 *
 * @internal
 */
export function cellValueToString(v: SheetDataCellValue): string {
  if (v === null || v === undefined) return '';

  if (isSheetDateValue(v) && v.type === 'date') return v.iso ?? String(v.serial);

  return String(v);
}
