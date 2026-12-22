import type { DateValue } from '../../index.js';

/** Whether `value` is the object that a date cell reads as. */
export function isDateValue(value: unknown): value is DateValue & { iso: string | null } {
  return (
    typeof value === 'object' &&
    value !== null &&
    'type' in value &&
    value.type === 'date' &&
    'serial' in value &&
    'iso' in value
  );
}
