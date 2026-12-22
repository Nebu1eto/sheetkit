/**
 * Verbatim copies of the bulk-output decoder (SheetData) and the toCSV,
 * toJSON, and toHTML bodies as they were before their performance tuning,
 * used only by bulk-output-equivalence.spec.ts to prove that the tuned code
 * keeps every output identical. Each body reads a row buffer that the caller
 * produces with the options the library method would use.
 *
 * Two later behaviour changes are applied to the copies: strings keep a
 * leading byte order mark, and toJSON derives unique keys from the header row
 * (see `headerKeys`).
 */
import assert from 'node:assert';
import {
  parseRowsBuffer,
  type ValidatedRowIndexEntry,
  type ValidatedStringTable,
} from '../../buffer-codec.js';
import {
  MAX_CSV_OUTPUT_BYTES,
  type CsvFormulaPolicy,
  type ResourceLimitError,
  type ToCsvOptions,
  type ToHtmlOptions,
  type ToJsonOptions,
} from '../../index.js';

/** An Excel date value represented by its serial number. */
interface DateValue {
  type: 'date';
  serial: number;
  iso: string | null;
}

type CellValue = string | number | boolean | DateValue | null;

type CellTypeName = 'empty' | 'number' | 'string' | 'boolean' | 'date' | 'error' | 'formula';

/** An occupied cell with its absolute 1-based worksheet column. */
interface OccupiedCell {
  column: number;
  value: CellValue;
}

/** An occupied worksheet row with coordinate-bearing cells. */
interface OccupiedRow {
  row: number;
  cells: OccupiedCell[];
}

interface TypedOccupiedCell extends OccupiedCell {
  cellType: CellTypeName;
}

interface TypedOccupiedRow {
  row: number;
  cells: TypedOccupiedCell[];
}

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

function excelSerialToIso(serial: number): string | null {
  if (!Number.isFinite(serial)) return null;
  const serialDay = Math.floor(serial);

  if (serialDay < 1) return null;
  const adjustedDay = serialDay >= 60 ? serialDay - 1 : serialDay;
  const seconds = Math.round(Math.abs(serial - serialDay) * 86_400);

  if (seconds >= 86_400) return null;
  const timestamp = EXCEL_EPOCH_UTC + adjustedDay * MILLISECONDS_PER_DAY + seconds * 1_000;
  const date = new Date(timestamp);

  if (!Number.isFinite(date.getTime())) return null;
  const iso = date.toISOString();

  return serial % 1 === 0 ? iso.slice(0, 10) : iso.slice(0, 19);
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
  return Object.assign(new Error('resource limit exceeded during positional row decoding'), {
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
const EMPTY_TEXT = Buffer.alloc(0);

export class ReferenceSheetData {
  #text: Buffer;
  #bytes: Uint8Array;
  #view: DataView;
  #strings: ValidatedStringTable | null;
  #rowCount: number;
  #colCount: number;
  #minRow: number;
  #maxRow: number;
  #minCol: number;
  #isSparse: boolean;
  #isV2: boolean;
  #rowIndex: ValidatedRowIndexEntry[];
  #cellDataStart: number;
  /** Text of each string record named by a reference, decoded once. */
  readonly #refText = new Map<number, string>();
  #occupiedCells: number;
  #positionalChecked = false;

  constructor(buffer: Buffer | null) {
    const parsed = parseRowsBuffer(buffer);

    if (!parsed) {
      this.#rowCount = 0;
      this.#colCount = 0;
      this.#minRow = 0;
      this.#maxRow = 0;
      this.#minCol = 1;
      this.#isSparse = false;
      this.#isV2 = false;
      this.#rowIndex = [];
      this.#strings = null;
      this.#cellDataStart = 0;
      this.#occupiedCells = 0;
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
    this.#text = Buffer.from(parsed.view.buffer, parsed.view.byteOffset, parsed.view.byteLength);
    this.#rowCount = parsed.header.rowCount;
    this.#colCount = parsed.header.colCount;
    this.#minRow = parsed.rowIndex[0].rowNum;
    this.#maxRow = parsed.rowIndex[parsed.rowIndex.length - 1].rowNum;
    this.#minCol = parsed.minCol;
    this.#isSparse = parsed.header.isSparse;
    this.#isV2 = parsed.format === 'v2';
    this.#rowIndex = parsed.rowIndex;
    this.#strings = parsed.format === 'v1' ? parsed.strings : null;
    this.#cellDataStart = parsed.cellDataStart;
    this.#occupiedCells = parsed.totalCells;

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
    return this.#minRow;
  }

  /** Last absolute worksheet row represented by this buffer, or 0 when empty. */
  get maxRow(): number {
    return this.#maxRow;
  }

  /** Inclusive distance between the first and last represented rows. */
  get rowSpan(): number {
    return this.#rowCount === 0 ? 0 : this.#maxRow - this.#minRow + 1;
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

    return this.#text.toString('latin1', start, end);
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
    const cached = this.#refText.get(target);

    if (cached !== undefined) return cached;
    const value = this.#readInlineString(this.#cellDataStart + target + 3);
    this.#refText.set(target, value);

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
    if (!this.#isSparse || this.#positionalChecked) return;

    const limit = Math.max(
      MAX_POSITIONAL_CELLS,
      this.#occupiedCells * POSITIONAL_CELLS_PER_OCCUPIED_CELL,
    );

    if (this.#rowIndex.length * this.#colCount > limit) {
      let positional = 0;

      for (const { cellOffset } of this.#rowIndex) {
        if (cellOffset === EMPTY_ROW_OFFSET) continue;
        positional += this.#lastOccupiedColumn(cellOffset) + 1;
      }

      if (positional > limit) throw positionalLimitError(limit, positional);
    }

    this.#positionalChecked = true;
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

type SheetDataCellValue = CellValue;

const DEFAULT_TRAVERSAL_OUTPUT_BYTES = 512 * 1024 * 1024;

/** True for string primitives. */
function isStringValue<Value>(value: Value): value is Value & string {
  return typeof value === 'string';
}

/** True for the date member of a decoded sheet cell value. */
function isSheetDateValue(value: SheetDataCellValue): value is DateValue {
  return typeof value === 'object' && value !== null;
}

function cellValueToString(v: SheetDataCellValue): string {
  if (v === null || v === undefined) return '';

  if (isSheetDateValue(v) && v.type === 'date') return v.iso ?? String(v.serial);

  return String(v);
}

function isFormulaLeadingCharacter(character: string): boolean {
  const codePoint = character.codePointAt(0);

  return (
    character === '\uFEFF' ||
    /\s/u.test(character) ||
    (codePoint !== undefined && (codePoint <= 0x1f || (codePoint >= 0x7f && codePoint <= 0x9f)))
  );
}

function isFormulaCapableText(value: string): boolean {
  for (const character of value) {
    if (isFormulaLeadingCharacter(character)) continue;

    return '=+-@'.includes(character);
  }

  return false;
}

function csvFormulaPolicy(value: CsvFormulaPolicy | undefined): CsvFormulaPolicy {
  const policy = value ?? 'spreadsheet-safe';

  if (policy !== 'spreadsheet-safe' && policy !== 'raw-exchange') {
    throw new TypeError('formulaPolicy must be "spreadsheet-safe" or "raw-exchange"');
  }

  return policy;
}

function csvOutputLimit(options: ToCsvOptions | undefined): number {
  const requested = options?.limits?.maxOutputBytes;

  if (requested === undefined) return MAX_CSV_OUTPUT_BYTES;

  if (!Number.isSafeInteger(requested) || requested <= 0) {
    throw new TypeError('maxOutputBytes must be a positive safe integer');
  }

  return Math.min(requested, MAX_CSV_OUTPUT_BYTES);
}

function csvOutputLimitError(limit: number, observed: number): ResourceLimitError {
  return createResourceLimitError('resource limit exceeded during CSV serialization', {
    code: 'resource_limit_exceeded' as const,
    operation: 'export' as const,
    category: 'output' as const,
    dimension: 'output_bytes' as const,
    limit: BigInt(limit),
    observed: BigInt(observed),
    stage: 'serialize' as const,
  });
}

const HTML_TABLE_CLOSE = '</table>';

/** One empty table cell covering `count` columns. */
function emptyHtmlCells(count: number): string {
  return count === 1 ? '<td></td>' : `<td colspan="${count}"></td>`;
}

/** Add `bytes` to `observed`; throw the HTML output limit error when the total exceeds `limit`. */
function chargeHtmlOutput(observed: number, bytes: number, limit: number): number {
  const next = observed + bytes;

  if (next > limit || !Number.isSafeInteger(next)) {
    throw htmlOutputLimitError(limit, Number.isSafeInteger(next) ? next : limit + 1);
  }

  return next;
}

function htmlOutputLimitError(limit: number, observed: number): ResourceLimitError {
  return createResourceLimitError('resource limit exceeded during HTML serialization', {
    code: 'resource_limit_exceeded' as const,
    operation: 'export' as const,
    category: 'output' as const,
    dimension: 'output_bytes' as const,
    limit: BigInt(limit),
    observed: BigInt(observed),
    stage: 'serialize' as const,
  });
}

interface CsvCell {
  value: SheetDataCellValue;
  formula?: boolean;
  cellType?: CellTypeName;
}

/**
 * Rows to serialize as CSV. Dense rows are positional from `leadingEmptyFields`
 * + 1 and span `maxColumns`; sparse rows carry absolute columns and span
 * columns 1 through `lastColumn`.
 */
type CsvRows =
  | { mode: 'dense'; rows: CsvCell[][]; leadingEmptyFields: number; maxColumns: number }
  | { mode: 'sparse'; rows: TypedOccupiedCell[][]; lastColumn: number };

function countOccurrences(value: string, needle: string): number {
  let count = 0;
  let offset = 0;

  while (true) {
    const index = value.indexOf(needle, offset);

    if (index === -1) return count;
    count++;
    offset = index + needle.length;
  }
}

function csvField(
  row: CsvCell[],
  column: number,
  leadingEmptyFields: number,
  formulaPolicy: CsvFormulaPolicy,
): string {
  const rowColumn = column - leadingEmptyFields;

  return csvCellField(
    rowColumn >= 0 && rowColumn < row.length ? row[rowColumn] : undefined,
    formulaPolicy,
  );
}

/** CSV text of one cell before quoting; `undefined` is an empty field. */
function csvCellField(cell: CsvCell | undefined, formulaPolicy: CsvFormulaPolicy): string {
  const value = cell?.value ?? null;
  const isFormula = cell?.formula === true || cell?.cellType === 'formula';
  const field = isFormula ? `=${cellValueToString(value)}` : cellValueToString(value);

  return formulaPolicy === 'spreadsheet-safe' &&
    (isFormula || isStringValue(value)) &&
    isFormulaCapableText(field)
    ? `'${field}`
    : field;
}

function encodeCsvOutput(
  input: CsvRows,
  delimiter: string,
  quote: string,
  lineEnding: string,
  formulaPolicy: CsvFormulaPolicy,
  limit: number,
): string {
  const delimiterBytes = Buffer.byteLength(delimiter);
  const quoteBytes = Buffer.byteLength(quote);
  const lineEndingBytes = Buffer.byteLength(lineEnding);
  const quotePattern = new RegExp(escapeRegExp(quote), 'g');
  const lines: string[] = [];
  let observed = 0;

  const charge = (bytes: number): void => {
    const next = observed + bytes;

    if (!Number.isSafeInteger(next) || next > limit) {
      throw csvOutputLimitError(limit, Number.isSafeInteger(next) ? next : limit + 1);
    }

    observed = next;
  };

  /** Charge and return one field, quoted when it holds syntax characters. */
  const escapeField = (field: string): string => {
    // Spreadsheet-safe output also quotes the other common list separators,
    // matching Rust serialize_csv, so a reader that splits on them cannot
    // start an unneutralized field inside this one.
    const needsQuotes =
      field.includes(delimiter) ||
      field.includes(quote) ||
      field.includes('\n') ||
      field.includes('\r') ||
      (formulaPolicy === 'spreadsheet-safe' &&
        (field.includes(',') || field.includes(';') || field.includes('\t')));

    const escapedBytes =
      Buffer.byteLength(field) +
      (needsQuotes ? (countOccurrences(field, quote) + 2) * quoteBytes : 0);

    charge(escapedBytes);

    return needsQuotes ? quote + field.replace(quotePattern, quote + quote) + quote : field;
  };

  if (input.mode === 'sparse') {
    const { rows, lastColumn } = input;

    for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
      if (rowIndex > 0) charge(lineEndingBytes);
      // Write an empty field for every column without a cell, from column 1
      // through lastColumn as the Rust serializer does, so each value stays
      // under its header. A gap costs one charge and one repeat.
      let line = '';
      let position = 1;

      for (const cell of rows[rowIndex]) {
        const gap = cell.column - position;
        charge(gap * delimiterBytes);
        line += delimiter.repeat(gap) + escapeField(csvCellField(cell, formulaPolicy));
        position = cell.column;
      }

      charge((lastColumn - position) * delimiterBytes);
      lines.push(line + delimiter.repeat(lastColumn - position));
    }

    return lines.join(lineEnding);
  }

  const { rows, leadingEmptyFields, maxColumns } = input;

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    if (rowIndex > 0) charge(lineEndingBytes);
    const row = rows[rowIndex];
    const fieldCount = leadingEmptyFields + maxColumns;
    const escapedFields: string[] = [];

    for (let column = 0; column < fieldCount; column++) {
      if (column > 0) charge(delimiterBytes);
      escapedFields.push(escapeField(csvField(row, column, leadingEmptyFields, formulaPolicy)));
    }

    lines.push(escapedFields.join(delimiter));
  }

  return lines.join(lineEnding);
}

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

  for (let index = 0; index < count; index++) keys[index] = columnNumberToLetter(minCol + index);

  return keys;
}

/**
 * True when assigning each derived key to an ordinary object creates an own
 * data property: every key is a string absent from `Object.prototype`, so no
 * inherited setter, accessor, or read-only property can intercept the store.
 */
function jsonKeysAvoidPrototype(keys: ReadonlyArray<string | undefined>): boolean {
  for (let index = 0; index < keys.length; index++) {
    const key = keys[index];

    if (key === undefined) continue;

    if (!isStringValue(key) || key in Object.prototype) return false;
  }

  return true;
}

/** Header texts as unique keys: column letters for empty ones, then `_2`, `_3`, ... */
function headerKeys(minCol: number, texts: string[]): string[] {
  const keys: string[] = [];

  for (const [index, text] of texts.entries()) {
    const base = text || columnNumberToLetter(minCol + index);
    let key = base;

    for (let suffix = 2; keys.includes(key); suffix++) key = `${base}_${suffix}`;
    keys.push(key);
  }

  return keys;
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function columnNumberToLetter(n: number): string {
  let name = '';
  let num = n;

  while (num > 0) {
    num--;
    name = String.fromCharCode(65 + (num % 26)) + name;
    num = Math.floor(num / 26);
  }

  return name;
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function createResourceLimitError(
  message: string,
  metadata: Omit<ResourceLimitError, keyof Error>,
): ResourceLimitError {
  return Object.assign(new Error(message), metadata);
}

/** Reference toJSON over a sparse v2 or dense v1 row buffer. */
export function referenceToJson(buf: Buffer, options?: ToJsonOptions): Record<string, CellValue>[] {
  const sd = new ReferenceSheetData(buf);

  if (options?.mode !== 'dense') {
    const rows = [...sd.occupiedRows()];

    if (rows.length === 0) return [];

    const headerOpt = options?.header;
    let keys: Array<string | undefined> | null = null;
    let dataStartIndex = 0;

    if (Array.isArray(headerOpt)) {
      keys = headerOpt;
    } else if (headerOpt === true || headerOpt === undefined) {
      const texts = new Map(
        rows[0].cells.map(({ column, value }) => [column, cellValueToString(value)]),
      );

      keys = headerKeys(
        sd.minCol,
        Array.from({ length: sd.colCount }, (_, i) => texts.get(sd.minCol + i) ?? ''),
      );

      dataStartIndex = 1;
    }

    const result: Record<string, CellValue>[] = [];

    // Workbook-derived keys that cannot reach Object.prototype use ordinary
    // objects; caller-supplied headers keep the null-prototype construction.
    const plainKeys =
      keys === null
        ? columnLetterKeys(sd.minCol, sd.colCount)
        : Array.isArray(headerOpt)
          ? null
          : keys;

    if (plainKeys !== null && jsonKeysAvoidPrototype(plainKeys)) {
      const minCol = sd.minCol;

      for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
        const cells = rows[rowIndex].cells;
        const obj: Record<string, CellValue> = {};

        for (let cellIndex = 0; cellIndex < cells.length; cellIndex++) {
          const { column, value } = cells[cellIndex];
          const key = plainKeys[column - minCol];

          if (key === undefined) continue;
          obj[key] = value;
        }

        result.push(obj);
      }

      return result;
    }

    for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
      const obj = createJsonOutputObject();

      for (const { column, value } of rows[rowIndex].cells) {
        const key = keys === null ? columnNumberToLetter(column) : keys[column - sd.minCol];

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
    keys = headerKeys(
      sd.minCol,
      rows[0].map((v) => cellValueToString(v)),
    );
    dataStartIndex = 1;
  } else {
    const colCount = rows.reduce((max, row) => Math.max(max, row.length), 0);
    keys = Array.from({ length: colCount }, (_, i) => columnNumberToLetter(sd.minCol + i));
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

/** Reference toCSV over a sparse v2 or dense v1 row buffer. */
export function referenceToCsv(buf: Buffer, options?: ToCsvOptions): string {
  const delimiter = options?.delimiter ?? ',';
  const quote = options?.quote ?? '"';
  const lineEnding = options?.lineEnding ?? '\n';
  const formulaPolicy = csvFormulaPolicy(options?.formulaPolicy);
  const outputLimit = csvOutputLimit(options);

  const sd = new ReferenceSheetData(buf);

  if (options?.mode !== 'dense') {
    const rows = [...sd.typedOccupiedRows()].map(({ cells }) => cells);

    if (rows.length === 0) return '';

    return encodeCsvOutput(
      { mode: 'sparse', rows, lastColumn: sd.minCol + sd.colCount - 1 },
      delimiter,
      quote,
      lineEnding,
      formulaPolicy,
      outputLimit,
    );
  }

  const rows: CsvCell[][] = sd.toArray().map((row, rowIndex) =>
    row.map((value, columnIndex) => ({
      value,
      formula: sd.getCellType(sd.minRow + rowIndex, sd.minCol + columnIndex) === 'formula',
    })),
  );

  if (rows.length === 0) return '';

  return encodeCsvOutput(
    {
      mode: 'dense',
      rows,
      leadingEmptyFields: sd.minCol - 1,
      maxColumns: rows.reduce((max, row) => Math.max(max, row.length), 0),
    },
    delimiter,
    quote,
    lineEnding,
    formulaPolicy,
    outputLimit,
  );
}

/** Reference toHTML over a sparse v2 or dense v1 row buffer. */
export function referenceToHtml(buf: Buffer, options?: ToHtmlOptions): string {
  const className = options?.className;
  const sd = new ReferenceSheetData(buf);
  const limit = options?.limits?.maxOutputBytes ?? DEFAULT_TRAVERSAL_OUTPUT_BYTES;
  const classAttr = className ? ` class="${escapeHtml(className)}"` : '';
  const open = `<table${classAttr}>`;
  let observed = chargeHtmlOutput(0, Buffer.byteLength(open), limit);
  const parts: string[] = [open];

  // Charge UTF-8 bytes once per row; per-cell byte counting dominated
  // runtime. Before each append, the UTF-16 length, a lower bound of the
  // UTF-8 size, keeps a wide row from growing past the limit.
  const append = (line: string, html: string): string => {
    const next = observed + line.length + html.length;

    if (next > limit) throw htmlOutputLimitError(limit, next);

    return line + html;
  };

  const finishRow = (line: string): void => {
    const row = append(line, '</tr>');
    observed = chargeHtmlOutput(observed, Buffer.byteLength(row), limit);
    parts.push(row);
  };

  if (options?.mode === 'dense') {
    for (const row of sd.toArray()) {
      let line = '<tr>';

      for (const cell of row) {
        line = append(line, `<td>${escapeHtml(cellValueToString(cell))}</td>`);
      }

      finishRow(line);
    }
  } else {
    // Keep each value in its column from minCol through the last buffered
    // column. One cell covers each gap, so output stays proportional to the
    // occupied cells.
    const lastColumn = sd.minCol + sd.colCount - 1;

    for (const { cells } of sd.occupiedRows()) {
      let line = '<tr>';
      let column = sd.minCol;

      for (const cell of cells) {
        if (cell.column > column) line = append(line, emptyHtmlCells(cell.column - column));
        line = append(line, `<td>${escapeHtml(cellValueToString(cell.value))}</td>`);
        column = cell.column + 1;
      }

      if (column <= lastColumn) line = append(line, emptyHtmlCells(lastColumn - column + 1));
      finishRow(line);
    }
  }

  chargeHtmlOutput(observed, HTML_TABLE_CLOSE.length, limit);
  parts.push(HTML_TABLE_CLOSE);

  return parts.join('');
}
