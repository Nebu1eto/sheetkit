import { describe, expect, it } from 'vitest';
import {
  decodeRowsBuffer,
  decodeRowsIterator,
  decodeRowsRawBuffer,
  parseRowsBuffer,
} from '../buffer-codec.js';
import { SheetData, Workbook } from '../index.js';

const MAGIC_V2 = 0x534b5232;
const TYPE_NUMBER = 0x01;
const TYPE_STRING = 0x02;
const TYPE_RICH_STRING = 0x07;
const TYPE_STRING_REF = 0x08;

const LONG_TEXT = 'A'.repeat(32_767);

/** A workbook whose cells all reference one 32,767-character shared string. */
function repeatedStringWorkbook(rows: number, columns: number): Workbook {
  const wb = new Workbook();
  const data = Array.from({ length: rows }, () => Array.from({ length: columns }, () => LONG_TEXT));
  wb.setSheetData('Sheet1', data);

  return wb;
}

/** Build a one-row v2-layout buffer from raw cell records. */
function rowBuffer(version: number, columns: number, cells: Buffer[]): Buffer {
  const header = Buffer.alloc(16 + 8 + 2);
  header.writeUInt32LE(MAGIC_V2, 0);
  header.writeUInt16LE(version, 4);
  header.writeUInt32LE(1, 6);
  header.writeUInt16LE(columns, 10);
  header.writeUInt32LE(1 << 16, 12);
  header.writeUInt32LE(1, 16);
  header.writeUInt32LE(0, 20);
  header.writeUInt16LE(cells.length, 24);

  return Buffer.concat([header, ...cells]);
}

function stringRecord(column: number, text: string, type = TYPE_STRING): Buffer {
  const bytes = Buffer.from(text, 'utf8');
  const record = Buffer.alloc(7);
  record.writeUInt16LE(column, 0);
  record.writeUInt8(type, 2);
  record.writeUInt32LE(bytes.length, 3);

  return Buffer.concat([record, bytes]);
}

function refRecord(column: number, target: number): Buffer {
  const record = Buffer.alloc(7);
  record.writeUInt16LE(column, 0);
  record.writeUInt8(TYPE_STRING_REF, 2);
  record.writeUInt32LE(target, 3);

  return record;
}

function numberRecord(column: number, value: number): Buffer {
  const record = Buffer.alloc(11);
  record.writeUInt16LE(column, 0);
  record.writeUInt8(TYPE_NUMBER, 2);
  record.writeDoubleLE(value, 3);

  return record;
}

/** Run every buffer decoder and collect the error each one throws. */
function decoderErrors(buf: Buffer): unknown[] {
  const attempts = [
    () => decodeRowsBuffer(buf),
    () => decodeRowsRawBuffer(buf),
    () => [...decodeRowsIterator(buf)],
    () => parseRowsBuffer(buf),
    () => new SheetData(buf),
  ];

  return attempts.map((attempt) => {
    try {
      attempt();

      return null;
    } catch (error) {
      return error;
    }
  });
}

describe('repeated shared strings in the row transfer', () => {
  it('stores a repeated shared string once in a v2 buffer with string references', () => {
    const wb = repeatedStringWorkbook(10, 100);
    const buf = wb.getRowsBufferV2('Sheet1', { stringReferences: true });

    expect(buf.readUInt16LE(4)).toBe(3);
    // One inline copy plus a 7-byte reference for each of the other 999 cells.
    expect(buf.length).toBe(16 + 10 * 8 + 10 * 2 + (7 + LONG_TEXT.length) + 999 * 7);
  });

  it('reads repeated strings under an output limit sized for one copy', () => {
    const wb = repeatedStringWorkbook(10, 100);
    // Inline copies would need about 32 MB of transfer buffer.
    const options = { limits: { maxOutputBytes: 64 * 1024 } };

    const rows = wb.getRows('Sheet1', options);
    expect(rows).toHaveLength(10);
    expect(rows.every((row) => row.cells.every((cell) => cell.value === LONG_TEXT))).toBe(true);

    const raw = wb.getRowsRaw('Sheet1', options);
    expect(raw.totalCells).toBe(1_000);
    expect([...raw.cellTypes].every((type) => type === TYPE_STRING)).toBe(true);
    expect(raw.cellStringValues.every((value) => value === LONG_TEXT)).toBe(true);

    let iterated = 0;

    for (const row of wb.getRowsIterator('Sheet1', options)) {
      for (const cell of row.cells) {
        expect(cell.valueType).toBe('string');
        expect(cell.value).toBe(LONG_TEXT);
        iterated++;
      }
    }

    expect(iterated).toBe(1_000);

    const json = wb.toJSON('Sheet1', { ...options, header: false });
    expect(json).toHaveLength(10);

    const sheet = new SheetData(
      wb.getRowsBufferV2('Sheet1', { ...options, stringReferences: true }),
    );

    expect(sheet.getCell(10, 100)).toBe(LONG_TEXT);
    expect(sheet.getCellType(10, 100)).toBe('string');
  });

  it('decodes references to the same values as the v1 buffer', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['north', 1, 'south'],
      ['south', 'north', 2],
      ['north', 'east', 'south'],
    ]);
    const v2 = wb.getRowsBufferV2('Sheet1', { stringReferences: true });
    expect(v2.readUInt16LE(4)).toBe(3);

    const v1 = wb.getRowsBuffer('Sheet1');
    expect(decodeRowsBuffer(v2)).toEqual(decodeRowsBuffer(v1));
    expect([...decodeRowsIterator(v2)]).toEqual(decodeRowsBuffer(v1));
    expect(decodeRowsRawBuffer(v2)).toEqual(decodeRowsRawBuffer(v1));
    expect(new SheetData(v2).toArray()).toEqual(new SheetData(v1).toArray());

    const target = new Workbook();
    target.setSheetDataBuffer('Sheet1', v2);
    expect(target.getRows('Sheet1')).toEqual(wb.getRows('Sheet1'));
  });

  it('keeps unique strings in version 2 without references', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['one', 'two', 'three']]);

    expect(wb.getRowsBufferV2('Sheet1', { stringReferences: true }).readUInt16LE(4)).toBe(2);
  });
});

describe('v2 string reference validation', () => {
  // Cell data starts with the u16 cell count, so the first record is at 2.
  it('resolves a reference to the type and text of the named record', () => {
    const buf = rowBuffer(3, 2, [stringRecord(0, 'rich', TYPE_RICH_STRING), refRecord(1, 2)]);

    expect(decodeRowsBuffer(buf)[0].cells[1]).toEqual({
      column: 'B',
      valueType: 'string',
      value: 'rich',
    });
    expect([...decodeRowsRawBuffer(buf).cellTypes]).toEqual([TYPE_RICH_STRING, TYPE_RICH_STRING]);
    expect(new SheetData(buf).getCell(1, 2)).toBe('rich');
  });

  it.each([
    ['a version 2 buffer', rowBuffer(2, 2, [stringRecord(0, 'text'), refRecord(1, 2)])],
    ['a target inside a payload', rowBuffer(3, 2, [stringRecord(0, 'text'), refRecord(1, 5)])],
    ['a forward target', rowBuffer(3, 2, [refRecord(0, 9), stringRecord(1, 'text')])],
    ['a number target', rowBuffer(3, 2, [numberRecord(0, 1), refRecord(1, 2)])],
    [
      'a reference target',
      rowBuffer(3, 3, [stringRecord(0, 'text'), refRecord(1, 2), refRecord(2, 13)]),
    ],
    ['a version 4 buffer', rowBuffer(4, 2, [stringRecord(0, 'text'), refRecord(1, 2)])],
  ])('rejects a reference in %s in every decoder', (_, buf) => {
    for (const error of decoderErrors(buf)) {
      expect(error).toBeInstanceOf(Error);
      expect(String(error)).toMatch(/Invalid buffer/);
    }

    expect(() => new Workbook().setSheetDataBuffer('Sheet1', buf)).toThrow(
      /unknown cell type|string reference|unsupported buffer version/,
    );
  });
});

describe('row transfer buffer ownership', () => {
  it('returns row buffers in JS-owned memory that garbage collection can reclaim', () => {
    const wb = new Workbook();
    wb.setSheetData(
      'Sheet1',
      Array.from({ length: 2_000 }, (_, row) =>
        Array.from({ length: 10 }, (__, column) => `row ${row} column ${column} text`),
      ),
    );

    for (const read of [() => wb.getRowsBuffer('Sheet1'), () => wb.getRowsBufferV2('Sheet1')]) {
      const before = process.memoryUsage().arrayBuffers;
      const buf = read();
      const after = process.memoryUsage().arrayBuffers;

      // External native buffers are not counted in arrayBuffers; buffers
      // allocated by Node's ArrayBuffer allocator are.
      expect(buf.length).toBeGreaterThan(400_000);
      expect(after - before).toBeGreaterThanOrEqual(buf.length);
    }
  });
});
