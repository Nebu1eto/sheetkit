import { columnNumberToName } from './column-names.js';
import { cellValueToString, isStringValue } from './export-common.js';
import type { CellValue, ToJsonOptions } from './index.js';
import type { SheetData } from './sheet-data.js';

function createJsonOutputObject(): Record<string, CellValue> {
  // SAFETY: Object.create(null) returns a fresh object with no own or inherited
  // properties, so it is an empty Record<string, CellValue>.
  return Object.create(null) as Record<string, CellValue>;
}

function finishJsonOutputObject(object: Record<string, CellValue>): Record<string, CellValue> {
  Object.setPrototypeOf(object, Object.prototype);

  return object;
}

/** Column letters for `count` consecutive columns starting at `minCol`. */
function columnLetterKeys(minCol: number, count: number): string[] {
  const keys = new Array<string>(count);

  for (let index = 0; index < count; index++) keys[index] = columnNumberToName(minCol + index);

  return keys;
}

/**
 * Object keys for the columns of a header row that starts at column `minCol`:
 * the header text, or the column letter where it is empty. A key that an
 * earlier column already has gets the first free suffix `_2`, `_3`, ...
 */
function headerKeys(minCol: number, headers: readonly string[]): string[] {
  const used = new Set<string>();
  const nextSuffix = new Map<string, number>();

  return headers.map((header, index) => {
    const base = header === '' ? columnNumberToName(minCol + index) : header;
    let key = base;

    if (used.has(base)) {
      let suffix = nextSuffix.get(base) ?? 2;

      while (used.has(`${base}_${suffix}`)) suffix++;
      key = `${base}_${suffix}`;
      nextSuffix.set(base, suffix + 1);
    }

    used.add(key);

    return key;
  });
}

/**
 * True when assigning each derived key to an ordinary object creates an own
 * data property: every key is a string absent from `Object.prototype`, so no
 * inherited setter, accessor, or read-only property can intercept the store.
 */
function jsonKeysAvoidPrototype(keys: readonly string[]): boolean {
  return keys.every((key) => isStringValue(key) && !(key in Object.prototype));
}

/**
 * Convert decoded rows to objects, one per row, keyed as
 * {@link ToJsonOptions.header} describes.
 *
 * @internal
 */
export function sheetDataToJson(
  sd: SheetData,
  options: ToJsonOptions | undefined,
): Record<string, CellValue>[] {
  if (options?.mode !== 'dense') {
    const rows = [...sd.occupiedRows()];

    if (rows.length === 0) return [];

    const headerOpt = options?.header;
    const minCol = sd.minCol;
    let keys: string[];
    let dataStartIndex = 0;

    if (Array.isArray(headerOpt)) {
      keys = headerOpt;
    } else if (headerOpt === true || headerOpt === undefined) {
      const headers = new Array<string>(sd.colCount).fill('');

      for (const { column, value } of rows[0].cells) {
        headers[column - minCol] = cellValueToString(value);
      }

      keys = headerKeys(minCol, headers);
      dataStartIndex = 1;
    } else {
      keys = columnLetterKeys(minCol, sd.colCount);
    }

    const result: Record<string, CellValue>[] = [];

    // Workbook-derived keys that cannot reach Object.prototype use ordinary
    // objects; caller-supplied headers keep the null-prototype construction.
    if (!Array.isArray(headerOpt) && jsonKeysAvoidPrototype(keys)) {
      for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
        const cells = rows[rowIndex].cells;
        const obj: Record<string, CellValue> = {};

        for (let cellIndex = 0; cellIndex < cells.length; cellIndex++) {
          const { column, value } = cells[cellIndex];

          obj[keys[column - minCol]] = value;
        }

        result.push(obj);
      }

      return result;
    }

    for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
      const obj = createJsonOutputObject();

      for (const { column, value } of rows[rowIndex].cells) {
        const key = keys[column - minCol];

        if (key === undefined) continue;
        obj[key] = value;
      }

      result.push(finishJsonOutputObject(obj));
    }

    return result;
  }

  const rows = sd.toArray();

  if (rows.length === 0) return [];

  const headerOpt = options?.header;
  let keys: string[];
  let dataStartIndex: number;

  if (Array.isArray(headerOpt)) {
    keys = headerOpt;
    dataStartIndex = 0;
  } else if (headerOpt === true || headerOpt === undefined) {
    keys = headerKeys(sd.minCol, rows[0].map(cellValueToString));
    dataStartIndex = 1;
  } else {
    const colCount = rows.reduce((max, row) => Math.max(max, row.length), 0);
    keys = Array.from({ length: colCount }, (_, i) => columnNumberToName(sd.minCol + i));
    dataStartIndex = 0;
  }

  const result: Record<string, CellValue>[] = [];

  if (!Array.isArray(headerOpt) && jsonKeysAvoidPrototype(keys)) {
    for (let r = dataStartIndex; r < rows.length; r++) {
      const row = rows[r];
      const obj: Record<string, CellValue> = {};

      for (let c = 0; c < keys.length; c++) {
        obj[keys[c]] = c < row.length ? row[c] : null;
      }

      result.push(obj);
    }

    return result;
  }

  for (let r = dataStartIndex; r < rows.length; r++) {
    const row = rows[r];
    const obj = createJsonOutputObject();

    for (let c = 0; c < keys.length; c++) {
      obj[keys[c]] = c < row.length ? row[c] : null;
    }

    result.push(finishJsonOutputObject(obj));
  }

  return result;
}
