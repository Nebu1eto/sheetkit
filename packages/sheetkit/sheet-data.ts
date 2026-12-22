import { asciiSlice, assert, type Bytes, bytesView } from './platform.js';
import {
  parseRowsBuffer,
  type ValidatedRowIndexEntry,
  type ValidatedStringTable,
} from './buffer-codec.js';

/** An Excel date value represented by its serial number. */
export interface DateValue {
  type: 'date';
  serial: number;
  iso: string | null;
}

export type CellValue = string | number | boolean | DateValue | null;

export type CellTypeName = 'empty' | 'number' | 'string' | 'boolean' | 'date' | 'error' | 'formula';

/** An occupied cell with its absolute 1-based worksheet column. */
export interface OccupiedCell {
  column: number;
  value: CellValue;
}

/** An occupied worksheet row with coordinate-bearing cells. */
export interface OccupiedRow {
  row: number;
  cells: OccupiedCell[];
}

export interface TypedOccupiedCell extends OccupiedCell {
  cellType: CellTypeName;
}

export interface TypedOccupiedRow {
  row: number;
  cells: TypedOccupiedCell[];
}

/** Options for decoding a row buffer. */
export interface SheetDataOptions {
  /**
   * Positional cells that `toArray()` and `rows()` may build from a sparse
   * buffer. `Infinity` removes the limit. Default: the larger of 10,000,000
   * and 4 per occupied cell.
   */
  maxPositionalCells?: number;
}

/**
 * Appended to a resource-limit message whose limit is a default for
 * untrusted workbooks that trust lifts; identical to the native suffix.
 */
export const TRUST_HINT_SUFFIX =
  '; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted';

const CELL_STRIDE = 9;
const TYPE_EMPTY = 0x00;
const TYPE_NUMBER = 0x01;
const TYPE_STRING = 0x02;
const TYPE_BOOL = 0x03;
const TYPE_DATE = 0x04;
const TYPE_ERROR = 0x05;
const TYPE_FORMULA = 0x06;
const TYPE_RICH_STRING = 0x07;
const TYPE_STRING_REF = 0x08;
const SPARSE_ENTRY_SIZE = 11;
const EMPTY_ROW_OFFSET = 0xffffffff;

/** Positional cells that `toArray()` and `rows()` may always build from a sparse buffer. */
const MAX_POSITIONAL_CELLS = 10_000_000;

/** Positional cells allowed per occupied cell when that exceeds `MAX_POSITIONAL_CELLS`. */
const POSITIONAL_CELLS_PER_OCCUPIED_CELL = 4;

/** Bytes of the smallest string record: column, type, and a zero length. */
const MIN_STRING_RECORD_BYTES = 7;

/** Slots a reference cache starts with. */
const INITIAL_STRING_REF_SLOTS = 64;

/**
 * Text of each string record named by a validated reference, decoded once.
 *
 * Record starts are at least `MIN_STRING_RECORD_BYTES` apart, so slot
 * `floor(target / MIN_STRING_RECORD_BYTES)` names one record; it holds 0
 * before the first reference and `i + 1` once `values[i]` holds the text.
 * The slots cover the largest target seen so far, at most one 4-byte slot per
 * 7 bytes of cell data. A Map cost more than decoding the text again on
 * sheets whose repeated strings are each referenced once.
 */
interface StringRefCache {
  slots: Int32Array;
  readonly values: string[];
}

// `ignoreBOM` keeps a leading U+FEFF, which is part of the cell text.
const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

function decodeUtf8(bytes: Uint8Array): string {
  try {
    return decoder.decode(bytes);
  } catch {
    throw new Error('Invalid buffer: malformed UTF-8 string');
  }
}

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 31);
const MILLISECONDS_PER_DAY = 86_400_000;

/** Serial of 262142-12-31, the last day the native `iso` covers. */
const MAX_ISO_SERIAL_DAY = 95_051_805;

function twoDigits(value: number): string {
  return String(value).padStart(2, '0');
}

/**
 * ISO 8601 text of `serial`, the same as the native `iso` of a date value:
 * `YYYY-MM-DD` without a fraction and `YYYY-MM-DDTHH:MM:SS` with one, the
 * time rounded to the second, and years after 9999 with a leading `+`.
 * Null below serial 1, after 262142-12-31, and when the time rounds to 24:00.
 */
function excelSerialToIso(serial: number): string | null {
  if (!Number.isFinite(serial)) return null;
  const serialDay = Math.floor(serial);

  if (serialDay < 1 || serialDay > MAX_ISO_SERIAL_DAY) return null;
  const adjustedDay = serialDay >= 60 ? serialDay - 1 : serialDay;
  const seconds = Math.round((serial - serialDay) * 86_400);

  if (seconds >= 86_400) return null;
  const date = new Date(EXCEL_EPOCH_UTC + adjustedDay * MILLISECONDS_PER_DAY + seconds * 1_000);
  const year = date.getUTCFullYear();
  const day = `${year > 9999 ? `+${year}` : year}-${twoDigits(date.getUTCMonth() + 1)}-${twoDigits(date.getUTCDate())}`;

  if (serial % 1 === 0) return day;

  return `${day}T${twoDigits(date.getUTCHours())}:${twoDigits(date.getUTCMinutes())}:${twoDigits(date.getUTCSeconds())}`;
}

const TYPE_NAMES: CellTypeName[] = [
  'empty',
  'number',
  'string',
  'boolean',
  'date',
  'error',
  'formula',
  'string',
  // A validated string reference names a string or rich-string record.
  'string',
];

function columnNumberToName(n: number): string {
  let name = '';

  while (n > 0) {
    n--;
    name = String.fromCharCode(65 + (n % 26)) + name;
    n = Math.floor(n / 26);
  }

  return name;
}

/** The stable resource-limit error for positional rows that would amplify a sparse buffer. */
function positionalLimitError(limit: number, observed: number): Error {
  const hint = limit === MAX_POSITIONAL_CELLS ? TRUST_HINT_SUFFIX : '';

  return Object.assign(new Error(`resource limit exceeded during positional row decoding${hint}`), {
    code: 'resource_limit_exceeded' as const,
    operation: 'data_traverse' as const,
    category: 'traversal' as const,
    dimension: 'cell_count' as const,
    limit: BigInt(limit),
    observed: BigInt(observed),
    stage: 'decode' as const,
  });
}

const EMPTY_VIEW = new DataView(new ArrayBuffer(0));
const EMPTY_BYTES = new Uint8Array(0);
const EMPTY_TEXT = bytesView(EMPTY_BYTES.buffer, 0, 0);

export class SheetData {
  /**
   * One instance that lives as long as the class. V8 reaches the hidden class
   * of a SheetData only through weak transitions, so a garbage collection
   * with no instance alive dropped it together with every optimized decoder
   * built for it, and the next call decoded unoptimized again.
   */
  static readonly #retainedShape = new SheetData(null);

  static {
    // Built from no buffer, so keeping it alive retains no row data.
    assert(SheetData.#retainedShape.rowCount === 0, 'retained SheetData must be empty');
  }

  // Keep private instance fields at the 1.0 count of 13. With 15 or more,
  // V8 (Node.js 26) runs every cell decode loop about 2.4 times slower.
  #text: Bytes;
  #bytes: Uint8Array;
  #view: DataView;
  #strings: ValidatedStringTable | null;
  #rowCount: number;
  #colCount: number;
  #minCol: number;
  #isSparse: boolean;
  #isV2: boolean;
  #rowIndex: ValidatedRowIndexEntry[];
  #cellDataStart: number;
  /** Text of each string record named by a reference, decoded once. */
  #refText: StringRefCache | null = null;
  /** Positional cell limit of a sparse buffer not yet checked; null otherwise. */
  #positionalLimit: number | null;

  /**
   * Decode `buffer` (a row buffer of `getRowsBuffer` or `getRowsBufferV2`).
   * `options.maxPositionalCells` must be a positive safe integer or
   * `Infinity`.
   */
  constructor(buffer: Bytes | null, options?: SheetDataOptions) {
    const maxPositionalCells = options?.maxPositionalCells;

    if (
      maxPositionalCells !== undefined &&
      maxPositionalCells !== Infinity &&
      (!Number.isSafeInteger(maxPositionalCells) || maxPositionalCells <= 0)
    ) {
      throw new TypeError('maxPositionalCells must be a positive safe integer or Infinity');
    }

    const parsed = parseRowsBuffer(buffer);

    if (!parsed) {
      this.#rowCount = 0;
      this.#colCount = 0;
      this.#minCol = 1;
      this.#isSparse = false;
      this.#isV2 = false;
      this.#rowIndex = [];
      this.#strings = null;
      this.#cellDataStart = 0;
      this.#positionalLimit = null;
      this.#view = EMPTY_VIEW;
      this.#bytes = EMPTY_BYTES;
      this.#text = EMPTY_TEXT;

      return;
    }

    this.#view = parsed.view;
    this.#bytes = new Uint8Array(
      parsed.view.buffer,
      parsed.view.byteOffset,
      parsed.view.byteLength,
    );
    this.#text = bytesView(parsed.view.buffer, parsed.view.byteOffset, parsed.view.byteLength);
    this.#rowCount = parsed.header.rowCount;
    this.#colCount = parsed.header.colCount;
    this.#minCol = parsed.minCol;
    this.#isSparse = parsed.header.isSparse;
    this.#isV2 = parsed.format === 'v2';
    this.#rowIndex = parsed.rowIndex;
    this.#strings = parsed.format === 'v1' ? parsed.strings : null;
    this.#cellDataStart = parsed.cellDataStart;
    this.#positionalLimit =
      !this.#isSparse || maxPositionalCells === Infinity
        ? null
        : (maxPositionalCells ??
          Math.max(MAX_POSITIONAL_CELLS, parsed.totalCells * POSITIONAL_CELLS_PER_OCCUPIED_CELL));

    if (!this.#isSparse) this.#rowCount = this.#denseOccupiedRowCount();
  }

  /** Number of occupied row-index entries represented by this buffer. */
  get rowCount(): number {
    return this.#rowCount;
  }

  get colCount(): number {
    return this.#colCount;
  }

  /** First absolute worksheet row represented by this buffer, or 0 when empty. */
  get minRow(): number {
    return this.#rowIndex.length === 0 ? 0 : this.#rowIndex[0].rowNum;
  }

  /** Last absolute worksheet row represented by this buffer, or 0 when empty. */
  get maxRow(): number {
    return this.#rowIndex.length === 0 ? 0 : this.#rowIndex[this.#rowIndex.length - 1].rowNum;
  }

  /** Inclusive distance between the first and last represented rows. */
  get rowSpan(): number {
    return this.#rowCount === 0 ? 0 : this.maxRow - this.minRow + 1;
  }

  #denseOccupiedRowCount(): number {
    let occupied = 0;

    for (const { cellOffset } of this.#rowIndex) {
      if (cellOffset === EMPTY_ROW_OFFSET) continue;
      const rowStart = this.#cellDataStart + cellOffset;

      for (let column = 0; column < this.#colCount; column++) {
        if (this.#view.getUint8(rowStart + column * CELL_STRIDE) !== TYPE_EMPTY) {
          occupied++;
          break;
        }
      }
    }

    return occupied;
  }

  /** 1-based worksheet column represented by the first buffered column. */
  get minCol(): number {
    return this.#minCol;
  }

  #decodeCellValueV1(type: number, payloadOffset: number): CellValue {
    switch (type) {
      case TYPE_NUMBER:
        return this.#view.getFloat64(payloadOffset, true);
      case TYPE_DATE: {
        const serial = this.#view.getFloat64(payloadOffset, true);

        return { type: 'date', serial, iso: excelSerialToIso(serial) };
      }

      case TYPE_STRING:
      case TYPE_RICH_STRING: {
        const idx = this.#view.getUint32(payloadOffset, true);
        assert(this.#strings != null, 'String table must be available for v1 data');

        return this.#strings.get(idx);
      }

      case TYPE_BOOL:
        return this.#view.getUint8(payloadOffset) !== 0;
      case TYPE_ERROR: {
        const idx = this.#view.getUint32(payloadOffset, true);
        assert(this.#strings != null, 'String table must be available for v1 data');

        return this.#strings.get(idx);
      }

      case TYPE_FORMULA: {
        const idx = this.#view.getUint32(payloadOffset, true);
        assert(this.#strings != null, 'String table must be available for v1 data');

        return this.#strings.get(idx);
      }

      default:
        return null;
    }
  }

  /** Decode a validated inline string; all-ASCII bytes skip the UTF-8 decoder. */
  #readInlineString(offset: number): string {
    const start = offset + 4;
    const end = start + this.#view.getUint32(offset, true);
    const bytes = this.#bytes;

    for (let i = start; i < end; i++) {
      if (bytes[i] > 0x7f) return decodeUtf8(bytes.subarray(start, end));
    }

    return asciiSlice(this.#text, start, end);
  }

  #decodeCellValueV2(type: number, payloadOffset: number): CellValue {
    switch (type) {
      case TYPE_NUMBER:
        return this.#view.getFloat64(payloadOffset, true);
      case TYPE_DATE: {
        const serial = this.#view.getFloat64(payloadOffset, true);

        return { type: 'date', serial, iso: excelSerialToIso(serial) };
      }

      case TYPE_STRING:
      case TYPE_RICH_STRING:
        return this.#readInlineString(payloadOffset);
      case TYPE_BOOL:
        return this.#view.getUint8(payloadOffset) !== 0;
      case TYPE_ERROR:
        return this.#readInlineString(payloadOffset);
      case TYPE_FORMULA:
        return this.#readInlineString(payloadOffset);
      case TYPE_STRING_REF:
        return this.#readStringRef(payloadOffset);
      default:
        return null;
    }
  }

  /** Resolve a validated version 3 reference to its record's shared text. */
  #readStringRef(payloadOffset: number): string {
    const target = this.#view.getUint32(payloadOffset, true);
    // Validated targets are below 2^32, so the quotient fits in 31 bits and
    // `| 0` truncates it exactly.
    const slot = (target / MIN_STRING_RECORD_BYTES) | 0;
    let refText = this.#refText;

    if (refText === null) {
      refText = { slots: new Int32Array(INITIAL_STRING_REF_SLOTS), values: [] };
      this.#refText = refText;
    }

    let slots = refText.slots;

    if (slot >= slots.length) {
      const maxSlots =
        (((this.#bytes.length - this.#cellDataStart) / MIN_STRING_RECORD_BYTES) | 0) + 1;

      const grown = new Int32Array(Math.min(maxSlots, Math.max(slot + 1, slots.length * 2)));

      grown.set(slots);
      refText.slots = grown;
      slots = grown;
    }

    const index = slots[slot];

    if (index !== 0) return refText.values[index - 1];
    const value = this.#readInlineString(this.#cellDataStart + target + 3);
    slots[slot] = refText.values.push(value);

    return value;
  }

  #v2PayloadSize(payloadOffset: number, type: number): number {
    switch (type) {
      case TYPE_EMPTY:
        return 0;
      case TYPE_NUMBER:
      case TYPE_DATE:
        return 8;
      case TYPE_BOOL:
        return 1;
      case TYPE_STRING:
      case TYPE_ERROR:
      case TYPE_FORMULA:
      case TYPE_RICH_STRING: {
        const len = this.#view.getUint32(payloadOffset, true);

        return 4 + len;
      }

      case TYPE_STRING_REF:
        return 4;

      default:
        return 0;
    }
  }

  #findRowIndex(rowNum: number): number {
    let low = 0;
    let high = this.#rowIndex.length - 1;

    while (low <= high) {
      const middle = low + Math.floor((high - low) / 2);
      const candidate = this.#rowIndex[middle].rowNum;

      if (candidate === rowNum) return middle;

      if (candidate < rowNum) low = middle + 1;
      else high = middle - 1;
    }

    return -1;
  }

  getCell(row: number, col: number): CellValue {
    if (this.#rowCount === 0) return null;
    const ri = this.#findRowIndex(row);

    if (ri === -1) return null;
    const { cellOffset } = this.#rowIndex[ri];

    if (cellOffset === EMPTY_ROW_OFFSET) return null;
    const colIdx = col - this.#minCol;

    if (colIdx < 0 || colIdx >= this.#colCount) return null;

    if (this.#isV2) {
      return this.#getCellV2(cellOffset, colIdx);
    }

    if (this.#isSparse) {
      const absOff = this.#cellDataStart + cellOffset;
      const cellCount = this.#view.getUint16(absOff, true);
      let pos = absOff + 2;

      for (let i = 0; i < cellCount; i++) {
        const c = this.#view.getUint16(pos, true);

        if (c === colIdx) {
          const type = this.#view.getUint8(pos + 2);

          if (type === TYPE_EMPTY) return null;

          return this.#decodeCellValueV1(type, pos + 3);
        }

        pos += SPARSE_ENTRY_SIZE;
      }

      return null;
    }

    const cellPos = this.#cellDataStart + cellOffset + colIdx * CELL_STRIDE;
    const type = this.#view.getUint8(cellPos);

    if (type === TYPE_EMPTY) return null;

    return this.#decodeCellValueV1(type, cellPos + 1);
  }

  #getCellV2(cellOffset: number, colIdx: number): CellValue {
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;

    for (let i = 0; i < cellCount; i++) {
      const c = this.#view.getUint16(pos, true);
      const type = this.#view.getUint8(pos + 2);
      const payloadOffset = pos + 3;

      if (c === colIdx) {
        if (type === TYPE_EMPTY) return null;

        return this.#decodeCellValueV2(type, payloadOffset);
      }

      pos = payloadOffset + this.#v2PayloadSize(payloadOffset, type);
    }

    return null;
  }

  getCellType(row: number, col: number): CellTypeName {
    if (this.#rowCount === 0) return 'empty';
    const ri = this.#findRowIndex(row);

    if (ri === -1) return 'empty';
    const { cellOffset } = this.#rowIndex[ri];

    if (cellOffset === EMPTY_ROW_OFFSET) return 'empty';
    const colIdx = col - this.#minCol;

    if (colIdx < 0 || colIdx >= this.#colCount) return 'empty';

    if (this.#isV2) {
      return this.#getCellTypeV2(cellOffset, colIdx);
    }

    if (this.#isSparse) {
      const absOff = this.#cellDataStart + cellOffset;
      const cellCount = this.#view.getUint16(absOff, true);
      let pos = absOff + 2;

      for (let i = 0; i < cellCount; i++) {
        const c = this.#view.getUint16(pos, true);

        if (c === colIdx) {
          const type = this.#view.getUint8(pos + 2);

          return TYPE_NAMES[type] ?? 'empty';
        }

        pos += SPARSE_ENTRY_SIZE;
      }

      return 'empty';
    }

    const cellPos = this.#cellDataStart + cellOffset + colIdx * CELL_STRIDE;
    const type = this.#view.getUint8(cellPos);

    return TYPE_NAMES[type] ?? 'empty';
  }

  #getCellTypeV2(cellOffset: number, colIdx: number): CellTypeName {
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;

    for (let i = 0; i < cellCount; i++) {
      const c = this.#view.getUint16(pos, true);
      const type = this.#view.getUint8(pos + 2);
      const payloadOffset = pos + 3;

      if (c === colIdx) {
        return TYPE_NAMES[type] ?? 'empty';
      }

      pos = payloadOffset + this.#v2PayloadSize(payloadOffset, type);
    }

    return 'empty';
  }

  /**
   * Values of one row at index `column - minCol`; `null` marks an empty
   * cell. Dense rows span every buffered column. Sparse rows end at their last
   * occupied column, so one call builds at most `colCount` entries.
   */
  getRow(rowNum: number): CellValue[] {
    if (this.#rowCount === 0) return [];
    const ri = this.#findRowIndex(rowNum);

    if (ri === -1) return [];
    const { cellOffset } = this.#rowIndex[ri];

    if (cellOffset === EMPTY_ROW_OFFSET) return [];

    if (this.#isSparse) {
      const cells = this.#getOccupiedCells(cellOffset);

      if (cells.length === 0) return [];
      const lastIndex = cells[cells.length - 1].column - this.#minCol;
      const values = new Array<CellValue>(lastIndex + 1).fill(null);

      for (const { column, value } of cells) values[column - this.#minCol] = value;

      return values;
    }

    const result: CellValue[] = [];

    for (let c = 0; c < this.#colCount; c++) {
      const cellPos = this.#cellDataStart + cellOffset + c * CELL_STRIDE;
      const type = this.#view.getUint8(cellPos);

      if (type === TYPE_EMPTY) {
        result.push(null);
      } else {
        result.push(this.#decodeCellValueV1(type, cellPos + 1));
      }
    }

    return result;
  }

  /** 0-based buffered column of the last occupied cell in a sparse row, or -1. */
  #lastOccupiedColumn(cellOffset: number): number {
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;
    let last = -1;

    for (let i = 0; i < cellCount; i++) {
      const type = this.#view.getUint8(pos + 2);

      if (type !== TYPE_EMPTY) last = this.#view.getUint16(pos, true);
      pos = this.#isV2 ? pos + 3 + this.#v2PayloadSize(pos + 3, type) : pos + SPARSE_ENTRY_SIZE;
    }

    return last;
  }

  /**
   * Throw a resource-limit error when the positional rows of a sparse buffer
   * would hold more than `MAX_POSITIONAL_CELLS` entries and more than
   * `POSITIONAL_CELLS_PER_OCCUPIED_CELL` entries per occupied cell.
   */
  #assertPositionalBudget(): void {
    const limit = this.#positionalLimit;

    if (limit === null) return;

    if (this.#rowIndex.length * this.#colCount > limit) {
      let positional = 0;

      for (const { cellOffset } of this.#rowIndex) {
        if (cellOffset === EMPTY_ROW_OFFSET) continue;
        positional += this.#lastOccupiedColumn(cellOffset) + 1;
      }

      if (positional > limit) throw positionalLimitError(limit, positional);
    }

    this.#positionalLimit = null;
  }

  #getOccupiedCells(cellOffset: number): OccupiedCell[] {
    if (!this.#isSparse) {
      const cells: OccupiedCell[] = [];
      const rowStart = this.#cellDataStart + cellOffset;

      for (let column = 0; column < this.#colCount; column++) {
        const cellPos = rowStart + column * CELL_STRIDE;
        const type = this.#view.getUint8(cellPos);

        if (type === TYPE_EMPTY) continue;
        cells.push({
          column: this.#minCol + column,
          value: this.#decodeCellValueV1(type, cellPos + 1),
        });
      }

      return cells;
    }

    return this.#isV2 ? this.#getOccupiedCellsV2(cellOffset) : this.#getOccupiedCellsV1(cellOffset);
  }

  #getOccupiedCellsV1(cellOffset: number): OccupiedCell[] {
    const cells: OccupiedCell[] = [];
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;

    for (let i = 0; i < cellCount; i++) {
      const column = this.#view.getUint16(pos, true);
      const type = this.#view.getUint8(pos + 2);

      if (type !== TYPE_EMPTY) {
        cells.push({
          column: this.#minCol + column,
          value: this.#decodeCellValueV1(type, pos + 3),
        });
      }

      pos += SPARSE_ENTRY_SIZE;
    }

    return cells;
  }

  #getOccupiedCellsV2(cellOffset: number): OccupiedCell[] {
    const cells: OccupiedCell[] = [];
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;

    for (let i = 0; i < cellCount; i++) {
      const column = this.#view.getUint16(pos, true);
      const type = this.#view.getUint8(pos + 2);
      const payloadOffset = pos + 3;

      if (type !== TYPE_EMPTY) {
        cells.push({
          column: this.#minCol + column,
          value: this.#decodeCellValueV2(type, payloadOffset),
        });
      }

      pos = payloadOffset + this.#v2PayloadSize(payloadOffset, type);
    }

    return cells;
  }

  #getTypedOccupiedCells(cellOffset: number): TypedOccupiedCell[] {
    if (!this.#isSparse) {
      const cells: TypedOccupiedCell[] = [];
      const rowStart = this.#cellDataStart + cellOffset;

      for (let column = 0; column < this.#colCount; column++) {
        const cellPos = rowStart + column * CELL_STRIDE;
        const type = this.#view.getUint8(cellPos);

        if (type === TYPE_EMPTY) continue;
        cells.push({
          column: this.#minCol + column,
          value: this.#decodeCellValueV1(type, cellPos + 1),
          cellType: TYPE_NAMES[type] ?? 'empty',
        });
      }

      return cells;
    }

    const cells: TypedOccupiedCell[] = [];
    const absOff = this.#cellDataStart + cellOffset;
    const cellCount = this.#view.getUint16(absOff, true);
    let pos = absOff + 2;

    for (let i = 0; i < cellCount; i++) {
      const column = this.#view.getUint16(pos, true);
      const type = this.#view.getUint8(pos + 2);
      const payloadOffset = pos + 3;

      if (type !== TYPE_EMPTY) {
        cells.push({
          column: this.#minCol + column,
          value: this.#isV2
            ? this.#decodeCellValueV2(type, payloadOffset)
            : this.#decodeCellValueV1(type, payloadOffset),
          cellType: TYPE_NAMES[type] ?? 'empty',
        });
      }

      pos = this.#isV2
        ? payloadOffset + this.#v2PayloadSize(payloadOffset, type)
        : pos + SPARSE_ENTRY_SIZE;
    }

    return cells;
  }

  toArray(): CellValue[][] {
    this.#assertPositionalBudget();
    const result: CellValue[][] = [];

    for (const { rowNum, cellOffset } of this.#rowIndex) {
      if (cellOffset === EMPTY_ROW_OFFSET) {
        result.push([]);
        continue;
      }

      result.push(this.getRow(rowNum));
    }

    return result;
  }

  *rows(): Generator<{ row: number; values: CellValue[] }> {
    this.#assertPositionalBudget();

    for (const { rowNum, cellOffset } of this.#rowIndex) {
      if (cellOffset === EMPTY_ROW_OFFSET) {
        yield { row: rowNum, values: [] };
        continue;
      }

      yield { row: rowNum, values: this.getRow(rowNum) };
    }
  }

  /** Iterate occupied rows without allocating arrays for coordinate gaps. */
  *occupiedRows(): Generator<OccupiedRow> {
    for (const { rowNum, cellOffset } of this.#rowIndex) {
      if (cellOffset === EMPTY_ROW_OFFSET) continue;
      const cells = this.#getOccupiedCells(cellOffset);

      if (cells.length > 0) yield { row: rowNum, cells };
    }
  }

  /** Iterate occupied rows with cell types without repeating coordinate lookups. */
  *typedOccupiedRows(): Generator<TypedOccupiedRow> {
    for (const { rowNum, cellOffset } of this.#rowIndex) {
      if (cellOffset === EMPTY_ROW_OFFSET) continue;
      const cells = this.#getTypedOccupiedCells(cellOffset);

      if (cells.length > 0) yield { row: rowNum, cells };
    }
  }

  columnName(colIndex: number): string {
    return columnNumberToName(this.#minCol + colIndex);
  }
}
