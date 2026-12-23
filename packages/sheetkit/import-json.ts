import type {
  DateValueInput as NativeDateValueInput,
  FormulaResultValueInput as NativeFormulaResultValueInput,
  JsCellEntry as NativeJsCellEntry,
} from './binding.js';
import { columnNumberToName } from './column-names.js';
import { createResourceLimitError, isStringValue } from './export-common.js';
import type {
  CellValueInput,
  FromJsonFormulaPolicy,
  FromJsonLimits,
  FromJsonOptions,
  ResourceLimitError,
} from './index.js';
import { OwnElements, ownSnapshot } from './open-options.js';
import { isProxy, utf8ByteLength } from './platform.js';

/** Resolve the `formulas` option, rechecking it at runtime for untyped callers. */
function resolveFromJsonFormulaPolicy(
  value: FromJsonFormulaPolicy | undefined,
): FromJsonFormulaPolicy {
  if (value === undefined) return 'allow';

  if (value === 'allow' || value === 'reject' || value === 'text') return value;
  throw new TypeError("formulas must be 'allow', 'reject', or 'text'");
}

const EXCEL_MAX_ROWS = 1_048_576;
const EXCEL_MAX_COLUMNS = 16_384;
const DEFAULT_FROM_JSON_MAX_CELLS = 10_000_000;
const HARD_FROM_JSON_MAX_CELLS = 100_000_000;
const DEFAULT_FROM_JSON_MAX_RETAINED_BYTES = 512 * 1_024 * 1_024;
const HARD_FROM_JSON_MAX_RETAINED_BYTES = 2 * 1_024 * 1_024 * 1_024;
const FROM_JSON_KEY_OVERHEAD_BYTES = 16;
const FROM_JSON_ENTRY_OVERHEAD_BYTES = 64;

/** Excel's cell text limit in UTF-16 code units, the unit of `string.length`. */
const MAX_FROM_JSON_CELL_STRING_LENGTH = 32_767;

const MAX_FROM_JSON_DATE_ISO_BYTES = 64;

/**
 * A non-null, non-callable object whose structure has not been verified.
 * Callers read its members only through own-property descriptors.
 */
interface UntrustedObject {}

/** True for number primitives, including NaN and the infinities. */
function isNumberValue<Value>(value: Value): value is Value & number {
  return typeof value === 'number';
}

/** True for boolean primitives. */
function isBooleanValue<Value>(value: Value): value is Value & boolean {
  return typeof value === 'boolean';
}

/** True for non-null, non-callable, non-array objects, including proxies. */
function isNonArrayObject<Value>(value: Value): value is Value & object {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

interface ResolvedFromJsonLimits {
  maxRows: number;
  maxColumns: number;
  maxCells: number;
  maxRetainedBytes: number;
}

function fromJsonLimitError(
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
  limit: number,
  observed: number,
): ResourceLimitError {
  return createResourceLimitError('JSON import resource limit exceeded', {
    code: 'resource_limit_exceeded',
    operation: 'data_traverse',
    category: 'structure',
    dimension,
    limit: BigInt(limit),
    observed: BigInt(Math.max(observed, limit + 1)),
    stage: 'validate',
  });
}

function resolveFromJsonLimit(
  value: number | undefined,
  fallback: number,
  hardLimit: number,
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
): number {
  if (value === undefined) return fallback;

  if (!Number.isSafeInteger(value) || value < 0) {
    throw new TypeError('JSON import limits must be non-negative safe integers');
  }

  if (value === 0) throw fromJsonLimitError(dimension, 0, 1);

  if (value > hardLimit) throw fromJsonLimitError(dimension, hardLimit, value);

  return value;
}

function resolveFromJsonLimits(limits: FromJsonLimits | undefined): ResolvedFromJsonLimits {
  if (limits !== undefined && !isNonArrayObject(limits)) {
    throw new TypeError('JSON import limits must be an object');
  }

  return {
    maxRows: resolveFromJsonLimit(limits?.maxRows, EXCEL_MAX_ROWS, EXCEL_MAX_ROWS, 'row_count'),
    maxColumns: resolveFromJsonLimit(
      limits?.maxColumns,
      EXCEL_MAX_COLUMNS,
      EXCEL_MAX_COLUMNS,
      'column_count',
    ),
    maxCells: resolveFromJsonLimit(
      limits?.maxCells,
      DEFAULT_FROM_JSON_MAX_CELLS,
      HARD_FROM_JSON_MAX_CELLS,
      'cell_count',
    ),
    maxRetainedBytes: resolveFromJsonLimit(
      limits?.maxRetainedBytes,
      DEFAULT_FROM_JSON_MAX_RETAINED_BYTES,
      HARD_FROM_JSON_MAX_RETAINED_BYTES,
      'retained_bytes',
    ),
  };
}

function checkFromJsonLimit(
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
  limit: number,
  observed: number,
): void {
  if (observed > limit) throw fromJsonLimitError(dimension, limit, observed);
}

function checkedFromJsonAdd(
  current: number,
  additional: number,
  limit: number,
  dimension: 'cell_count' | 'retained_bytes',
): number {
  const observed = current + additional;

  if (!Number.isSafeInteger(observed)) {
    throw fromJsonLimitError(dimension, limit, limit + 1);
  }

  checkFromJsonLimit(dimension, limit, observed);

  return observed;
}

interface OwnDataProperty {
  present: boolean;
  value: unknown;
}

interface JsonCellSnapshot {
  value: NativeJsCellEntry['value'];
  retainedBytes: number;
}

interface JsonDateSnapshot {
  value: NativeDateValueInput;
  retainedBytes: number;
}

interface JsonFormulaResultSnapshot {
  value: NativeFormulaResultValueInput;
  retainedBytes: number;
}

function ownDataProperty(value: UntrustedObject, key: string): OwnDataProperty {
  const descriptor = Object.getOwnPropertyDescriptor(value, key);

  if (descriptor === undefined) return { present: false, value: undefined };

  // An own check: the descriptor of an accessor would take `value` from a
  // polluted Object.prototype.
  if (!Object.hasOwn(descriptor, 'value')) {
    throw new TypeError('JSON values must use data properties');
  }

  return { present: true, value: descriptor.value };
}

/** Snapshot a date object; callers have already verified a non-null, non-array object. */
function snapshotDateValue(candidate: UntrustedObject, knownKind?: 'date'): JsonDateSnapshot {
  const kind = knownKind ?? ownDataProperty(candidate, 'type').value;
  const serial = ownDataProperty(candidate, 'serial');
  const iso = ownDataProperty(candidate, 'iso');

  if (
    kind !== 'date' ||
    !isNumberValue(serial.value) ||
    !Number.isFinite(serial.value) ||
    (iso.value !== null && iso.value !== undefined && !isStringValue(iso.value))
  ) {
    throw new TypeError('Invalid JSON cell value');
  }

  const isoBytes = isStringValue(iso.value) ? utf8ByteLength(iso.value) : 0;

  if (isoBytes > MAX_FROM_JSON_DATE_ISO_BYTES) {
    throw new TypeError('Invalid JSON cell value');
  }

  return {
    value: Object.freeze({
      type: 'date',
      serial: serial.value,
      iso: isStringValue(iso.value) ? iso.value : undefined,
    }),
    retainedBytes: 16 + isoBytes,
  };
}

/** Snapshot a formula result; callers have already verified a non-null, non-array object. */
function snapshotFormulaResult(candidate: UntrustedObject): JsonFormulaResultSnapshot {
  const valueType = ownDataProperty(candidate, 'valueType');
  const stringValue = ownDataProperty(candidate, 'value');
  const numberValue = ownDataProperty(candidate, 'numberValue');
  const boolValue = ownDataProperty(candidate, 'boolValue');
  const date = ownDataProperty(candidate, 'date');
  const hasValue = stringValue.present && stringValue.value !== undefined;
  const hasNumber = numberValue.present && numberValue.value !== undefined;
  const hasBoolean = boolValue.present && boolValue.value !== undefined;
  const hasDate = date.present && date.value !== undefined;

  switch (valueType.value) {
    case 'empty':
      if (hasValue || hasNumber || hasBoolean || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      return { value: Object.freeze({ valueType: 'empty' }), retainedBytes: 0 };
    case 'boolean':
      if (!isBooleanValue(boolValue.value) || hasValue || hasNumber || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      return {
        value: Object.freeze({ valueType: 'boolean', boolValue: boolValue.value }),
        retainedBytes: 1,
      };
    case 'number':
      if (
        !isNumberValue(numberValue.value) ||
        !Number.isFinite(numberValue.value) ||
        hasValue ||
        hasBoolean ||
        hasDate
      ) {
        throw new TypeError('Invalid JSON formula result');
      }

      return {
        value: Object.freeze({ valueType: 'number', numberValue: numberValue.value }),
        retainedBytes: 8,
      };
    case 'date': {
      if (hasValue || hasNumber || hasBoolean || !hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      if (!isNonArrayObject(date.value)) throw new TypeError('Invalid JSON cell value');

      const snapshot = snapshotDateValue(date.value);

      return {
        value: Object.freeze({ valueType: 'date', date: snapshot.value }),
        retainedBytes: snapshot.retainedBytes,
      };
    }

    case 'error':
    case 'string': {
      if (!isStringValue(stringValue.value) || hasNumber || hasBoolean || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      if (stringValue.value.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
        throw new TypeError('JSON cell string exceeds the Excel limit');
      }

      return {
        value: Object.freeze({ valueType: valueType.value, value: stringValue.value }),
        retainedBytes: utf8ByteLength(stringValue.value),
      };
    }

    default:
      throw new TypeError('Invalid JSON formula result');
  }
}

/** Snapshot an optional formula result after verifying it is a non-null, non-array object. */
function snapshotOptionalFormulaResult(result: OwnDataProperty): JsonFormulaResultSnapshot | null {
  if (result.value === undefined) return null;

  if (!isNonArrayObject(result.value)) throw new TypeError('Invalid JSON formula result');

  return snapshotFormulaResult(result.value);
}

/**
 * Snapshot one imported cell. The declared type is the public input contract;
 * every member is still checked at runtime because callers may pass any value.
 * `formulas` decides whether a formula object is kept, rejected, or stored
 * as its formula source text.
 */
function snapshotJsonCellValue(
  value: CellValueInput | undefined,
  formulas: FromJsonFormulaPolicy,
): JsonCellSnapshot {
  if (value === undefined || value === null) return { value: null, retainedBytes: 0 };

  if (isStringValue(value)) {
    if (value.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
      throw new TypeError('JSON cell string exceeds the Excel limit');
    }

    return { value, retainedBytes: utf8ByteLength(value) };
  }

  if (isBooleanValue(value)) return { value, retainedBytes: 1 };

  if (isNumberValue(value)) {
    if (!Number.isFinite(value)) throw new TypeError('Invalid JSON cell value');

    return { value, retainedBytes: 8 };
  }

  if (!isNonArrayObject(value)) throw new TypeError('Invalid JSON cell value');

  const candidate = value;
  const kind = ownDataProperty(candidate, 'type');

  if (kind.value === 'date') return snapshotDateValue(candidate, 'date');

  if (kind.value !== 'formula') throw new TypeError('Invalid JSON cell value');

  if (formulas === 'reject') {
    throw new TypeError("JSON formula cells are rejected by the formulas: 'reject' option");
  }

  const formula = ownDataProperty(candidate, 'formula');
  const result = ownDataProperty(candidate, 'result');

  if (!isStringValue(formula.value)) throw new TypeError('Invalid JSON cell value');

  // Store the source through the plain-string path, which applies the cell length limit.
  if (formulas === 'text') return snapshotJsonCellValue(formula.value, formulas);

  const resultSnapshot = snapshotOptionalFormulaResult(result);

  return {
    value: Object.freeze({
      type: 'formula',
      formula: formula.value,
      result: resultSnapshot?.value,
    }),
    retainedBytes: utf8ByteLength(formula.value) + (resultSnapshot?.retainedBytes ?? 0),
  };
}

function* jsonRecordKeys(record: Record<string, CellValueInput>): Generator<string> {
  if (isProxy(record)) {
    throw new TypeError('JSON import rows must be plain objects');
  }

  const prototype = Object.getPrototypeOf(record);

  if (prototype !== null && prototype !== Object.prototype) {
    throw new TypeError('JSON import rows must be plain objects');
  }

  if (prototype === Object.prototype) {
    for (const inheritedKey in Object.prototype) {
      throw new TypeError('JSON import rows require an unmodified object prototype', {
        cause: `inherited key "${inheritedKey}"`,
      });
    }
  }

  for (const key in record) {
    yield key;
  }
}

function jsonRecordValue(
  record: Record<string, CellValueInput>,
  key: string,
): CellValueInput | undefined {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);

  if (descriptor === undefined || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value')) {
    throw new TypeError('JSON import rows must use enumerable data properties');
  }

  return descriptor.value;
}

function jsonArrayLength<Element>(value: readonly Element[]): number {
  const descriptor = Object.getOwnPropertyDescriptor(value, 'length');

  if (
    descriptor === undefined ||
    !('value' in descriptor) ||
    !Number.isSafeInteger(descriptor.value) ||
    descriptor.value < 0
  ) {
    throw new TypeError('Invalid JSON array');
  }

  return descriptor.value;
}

function jsonArrayElement<Element>(value: readonly Element[], index: number): Element {
  const descriptor = Object.getOwnPropertyDescriptor(value, String(index));

  if (descriptor === undefined || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value')) {
    throw new TypeError('JSON arrays must use dense data properties');
  }

  return descriptor.value;
}

/** One-based column and row numbers of an A1-style cell reference. */
interface CellCoordinates {
  col: number;
  row: number;
}

function parseCellRef(ref: string): CellCoordinates {
  const match = ref.match(/^([A-Za-z]+)(\d+)$/);

  if (!match) {
    throw new TypeError('Invalid cell reference');
  }

  const letters = match[1].toUpperCase();
  let col = 0;

  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);

    if (col > EXCEL_MAX_COLUMNS) {
      throw fromJsonLimitError('column_count', EXCEL_MAX_COLUMNS, col);
    }
  }

  let row = 0;

  for (const digit of match[2]) {
    row = row * 10 + (digit.charCodeAt(0) - 48);

    if (row > EXCEL_MAX_ROWS) {
      throw fromJsonLimitError('row_count', EXCEL_MAX_ROWS, row);
    }
  }

  if (row === 0) throw new TypeError('Invalid cell reference');

  return { col, row };
}

/**
 * Validate an array of JSON objects and convert it to the cells to write.
 * Nothing is written when an entry or a limit is rejected.
 *
 * @internal
 */
export function jsonToCellEntries(
  data: Record<string, CellValueInput>[],
  options: FromJsonOptions | undefined,
): NativeJsCellEntry[] {
  if (!Array.isArray(data)) throw new TypeError('JSON import data must be an array');

  if (options !== undefined && !isNonArrayObject(options)) {
    throw new TypeError('JSON import options must be an object');
  }

  options = ownSnapshot(options);

  const limits = resolveFromJsonLimits(options?.limits);
  const formulas = resolveFromJsonFormulaPolicy(options?.formulas);
  const startCell = options?.startCell ?? 'A1';

  if (!isStringValue(startCell)) throw new TypeError('Invalid cell reference');
  const { col: startCol, row: startRow } = parseCellRef(startCell);

  const headerOpt = options?.header;

  if (headerOpt !== undefined && !isBooleanValue(headerOpt) && !Array.isArray(headerOpt)) {
    throw new TypeError('header must be a boolean or an array of strings');
  }

  const writeHeader = headerOpt !== false;
  const dataLength = jsonArrayLength(data);
  const rowCount = dataLength === 0 ? 0 : dataLength + (writeHeader ? 1 : 0);

  if (!Number.isSafeInteger(rowCount)) {
    throw fromJsonLimitError('row_count', limits.maxRows, limits.maxRows + 1);
  }

  checkFromJsonLimit('row_count', limits.maxRows, rowCount);

  if (rowCount > 0) {
    const lastRow = startRow + rowCount - 1;
    checkFromJsonLimit('row_count', EXCEL_MAX_ROWS, lastRow);
  }

  const keys = new OwnElements<string>();
  const keyToOffset = new Map<string, number>();
  let retainedBytes = 0;

  const addKey = (key: string): number => {
    const existing = keyToOffset.get(key);

    if (existing !== undefined) return existing;
    const columnCount = keys.length + 1;
    checkFromJsonLimit('column_count', limits.maxColumns, columnCount);
    checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, columnCount);
    checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, startCol + columnCount - 1);
    retainedBytes = checkedFromJsonAdd(
      retainedBytes,
      FROM_JSON_KEY_OVERHEAD_BYTES + utf8ByteLength(key),
      limits.maxRetainedBytes,
      'retained_bytes',
    );
    const offset = keys.length;
    keys[offset] = key;
    keyToOffset.set(key, offset);

    return offset;
  };

  if (Array.isArray(headerOpt)) {
    const headerLength = jsonArrayLength(headerOpt);
    checkFromJsonLimit('column_count', limits.maxColumns, headerLength);
    checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, headerLength);

    for (let index = 0; index < headerLength; index++) {
      const key = jsonArrayElement(headerOpt, index);

      if (!isStringValue(key)) throw new TypeError('header names must be strings');

      if (keyToOffset.has(key)) throw new TypeError('header names must be unique');
      addKey(key);
    }
  }

  if (dataLength === 0) return [];

  const entries = new OwnElements<NativeJsCellEntry>();
  let cellCount = 0;

  for (let rowOffset = 0; rowOffset < dataLength; rowOffset++) {
    const record = jsonArrayElement(data, rowOffset);

    if (!isNonArrayObject(record)) throw new TypeError('JSON import rows must be objects');

    for (const key of jsonRecordKeys(record)) {
      let columnOffset = keyToOffset.get(key);

      if (columnOffset === undefined) {
        if (Array.isArray(headerOpt)) {
          throw new TypeError('JSON import row keys must match custom headers');
        }

        columnOffset = addKey(key);
      }

      cellCount = checkedFromJsonAdd(cellCount, 1, limits.maxCells, 'cell_count');

      const cell = `${columnNumberToName(startCol + columnOffset)}${
        startRow + rowOffset + (writeHeader ? 1 : 0)
      }`;

      retainedBytes = checkedFromJsonAdd(
        retainedBytes,
        FROM_JSON_ENTRY_OVERHEAD_BYTES + utf8ByteLength(cell),
        limits.maxRetainedBytes,
        'retained_bytes',
      );
      const snapshot = snapshotJsonCellValue(jsonRecordValue(record, key), formulas);
      retainedBytes = checkedFromJsonAdd(
        retainedBytes,
        snapshot.retainedBytes,
        limits.maxRetainedBytes,
        'retained_bytes',
      );
      entries[entries.length] = {
        cell,
        value: snapshot.value,
      };
    }
  }

  if (writeHeader) {
    for (let offset = 0; offset < keys.length; offset++) {
      const key = keys[offset];
      const keyBytes = utf8ByteLength(key);

      if (key.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
        throw new TypeError('JSON cell string exceeds the Excel limit');
      }

      cellCount = checkedFromJsonAdd(cellCount, 1, limits.maxCells, 'cell_count');
      const cell = `${columnNumberToName(startCol + offset)}${startRow}`;
      retainedBytes = checkedFromJsonAdd(
        retainedBytes,
        FROM_JSON_ENTRY_OVERHEAD_BYTES + utf8ByteLength(cell) + keyBytes,
        limits.maxRetainedBytes,
        'retained_bytes',
      );
      entries[entries.length] = { cell, value: key };
    }
  }

  return entries;
}
