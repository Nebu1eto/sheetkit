import { describe, expect, it } from 'vitest';
import { decodeRowsBuffer, decodeRowsRawBuffer } from '../buffer-codec.js';
import { isResourceLimitError, SheetData, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

const MAGIC_V1 = 0x534b5244;
const MAGIC_V2 = 0x534b5232;

function u16(value: number): Buffer {
  const buf = Buffer.alloc(2);
  buf.writeUInt16LE(value);

  return buf;
}

function u32(value: number): Buffer {
  const buf = Buffer.alloc(4);
  buf.writeUInt32LE(value >>> 0);

  return buf;
}

function header(magic: number, version: number, rows: number, cols: number, flags: number): Buffer {
  return Buffer.concat([u32(magic), u16(version), u32(rows), u16(cols), u32(flags)]);
}

/** One-row, one-column v1 sparse buffer whose only record is `cell` (tag + 8-byte payload). */
function v1SparseSingleCell(cell: Buffer): Buffer {
  return Buffer.concat([
    header(MAGIC_V1, 1, 1, 1, 1 | (1 << 16)),
    u32(1),
    u32(0),
    u32(0),
    u32(0),
    u16(1),
    u16(0),
    cell,
  ]);
}

/** Row 1: Name, -, Amount; row 2: alice, -, 100; row 3: bob, 999999, 1. */
function shiftedHeaderWorkbook(): Workbook {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'Name');
  workbook.setCellValue('Sheet1', 'C1', 'Amount');
  workbook.setCellValue('Sheet1', 'A2', 'alice');
  workbook.setCellValue('Sheet1', 'C2', 100);
  workbook.setCellValue('Sheet1', 'A3', 'bob');
  workbook.setCellValue('Sheet1', 'B3', 999999);
  workbook.setCellValue('Sheet1', 'C3', 1);

  return workbook;
}

function expectApplyRejected(buf: Buffer, message: string): void {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'keep');
  expect(() => workbook.setSheetDataBuffer('Sheet1', buf)).toThrow(message);
  expect(workbook.getCellValue('Sheet1', 'A1')).toBe('keep');
}

function columnName(column: number): string {
  let name = '';

  for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) {
    name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
  }

  return name;
}

describe('SheetData positional rows on sparse buffers', () => {
  it('keeps every value at column minus minCol with null gaps', () => {
    const workbook = shiftedHeaderWorkbook();
    const dense = new SheetData(workbook.getRowsBuffer('Sheet1', { mode: 'dense' })).toArray();

    expect(dense).toEqual([
      ['Name', null, 'Amount'],
      ['alice', null, 100],
      ['bob', 999999, 1],
    ]);

    for (const buffer of [workbook.getRowsBuffer('Sheet1'), workbook.getRowsBufferV2('Sheet1')]) {
      const data = new SheetData(buffer);
      const headers = data.getRow(1);
      expect(headers).toEqual(['Name', null, 'Amount']);
      expect(data.getRow(3)[headers.indexOf('Amount')]).toBe(1);
      expect(data.toArray()).toEqual(dense);
      expect([...data.rows()].map(({ values }) => values)).toEqual(dense);
    }
  });

  it('ends sparse rows at their last occupied column', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'B1', 'left');
    workbook.setCellValue('Sheet1', 'XFD1', 'right');
    workbook.setCellValue('Sheet1', 'C2', 'short');
    const data = new SheetData(workbook.getRowsBufferV2('Sheet1'));

    const wide = data.getRow(1);
    expect(wide).toHaveLength(16_383);
    expect(wide[0]).toBe('left');
    expect(wide[16_382]).toBe('right');
    expect(wide.filter((value) => value !== null)).toEqual(['left', 'right']);
    expect(data.getRow(2)).toEqual([null, 'short']);
  });

  it('rejects positional rows that would amplify a sparse buffer', () => {
    const workbook = new Workbook();
    const rowCount = 700;

    for (let row = 1; row <= rowCount; row++) {
      workbook.setCellValue('Sheet1', `A${row}`, row);
      workbook.setCellValue('Sheet1', `XFD${row}`, row);
    }

    for (const buffer of [workbook.getRowsBuffer('Sheet1'), workbook.getRowsBufferV2('Sheet1')]) {
      const data = new SheetData(buffer);

      for (const action of [() => data.toArray(), () => [...data.rows()]]) {
        const error = captureError(action);
        expect(isResourceLimitError(error)).toBe(true);

        if (!isResourceLimitError(error)) throw error;
        expect(error.operation).toBe('data_traverse');
        expect(error.dimension).toBe('cell_count');
        expect(error.limit).toBe(10_000_000n);
        expect(error.observed).toBe(BigInt(rowCount * 16_384));
      }

      expect(data.getRow(rowCount)).toHaveLength(16_384);
      expect([...data.occupiedRows()]).toHaveLength(rowCount);
    }
  });
});

describe('sparse CSV and HTML keep column positions', () => {
  function gapWorkbook(): Workbook {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', 'name');
    workbook.setCellValue('Sheet1', 'B1', 'amount');
    workbook.setCellValue('Sheet1', 'C1', 'note');
    workbook.setCellValue('Sheet1', 'A2', 'alice');
    workbook.setCellValue('Sheet1', 'C2', '=1+1 sneaky');
    workbook.setCellValue('Sheet1', 'B3', 5);

    return workbook;
  }

  it('writes an empty CSV field for every gap, as the Rust serializer does', () => {
    const workbook = gapWorkbook();
    const expected = "name,amount,note\nalice,,'=1+1 sneaky\n,5,";

    expect(workbook.toCSV('Sheet1')).toBe(expected);
    expect(workbook.toCSV('Sheet1', { mode: 'dense' })).toBe(expected);

    const shifted = new Workbook();
    shifted.setCellValue('Sheet1', 'C1', 'x');
    shifted.setCellValue('Sheet1', 'E2', 'y');
    expect(shifted.toCSV('Sheet1')).toBe(',,x,,\n,,,,y');
    expect(shifted.toCSV('Sheet1', { delimiter: ';', lineEnding: '\r\n' })).toBe(';;x;;\r\n;;;;y');
  });

  it('covers HTML gaps with one cell per gap', () => {
    const workbook = gapWorkbook();

    expect(workbook.toHTML('Sheet1')).toBe(
      '<table><tr><td>name</td><td>amount</td><td>note</td></tr>' +
        '<tr><td>alice</td><td></td><td>=1+1 sneaky</td></tr>' +
        '<tr><td></td><td>5</td><td></td></tr></table>',
    );

    const wide = new Workbook();
    wide.setCellValue('Sheet1', 'B1', 'left');
    wide.setCellValue('Sheet1', 'XFD1', 'right');
    wide.setCellValue('Sheet1', 'D2', 'middle');
    expect(wide.toHTML('Sheet1')).toBe(
      '<table><tr><td>left</td><td colspan="16381"></td><td>right</td></tr>' +
        '<tr><td colspan="2"></td><td>middle</td><td colspan="16380"></td></tr></table>',
    );
  });

  it('checks the HTML output limit before each cell of a wide row', () => {
    const workbook = new Workbook();
    const text = '"'.repeat(32_767);

    for (let column = 1; column <= 3_000; column++) {
      workbook.setCellValue('Sheet1', `${columnName(column)}1`, text);
    }

    const limit = 1_048_576;

    const error = captureError(() =>
      workbook.toHTML('Sheet1', { mode: 'dense', limits: { maxOutputBytes: limit } }),
    );

    expect(isResourceLimitError(error)).toBe(true);

    if (!isResourceLimitError(error)) throw error;
    expect(error.dimension).toBe('output_bytes');
    expect(error.stage).toBe('serialize');
    // One escaped cell is 6 * 32,767 + 9 characters; the check stops within it.
    expect(error.observed).toBeLessThanOrEqual(BigInt(limit + 6 * 32_767 + 9));
  });
});

describe('raw buffer decoders agree on acceptance', () => {
  it('ignores empty records when applying v1 sparse buffers', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', 'keep');
    workbook.setSheetDataBuffer('Sheet1', v1SparseSingleCell(Buffer.alloc(9)));

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('keep');
  });

  it('rejects boolean payloads above one in Rust as in TypeScript', () => {
    const cell = Buffer.alloc(9);
    cell[0] = 0x03;
    cell[1] = 2;
    const buf = v1SparseSingleCell(cell);

    expect(() => new SheetData(buf)).toThrow('boolean payload');
    expectApplyRejected(buf, 'invalid boolean payload');
  });

  it('rejects the v2 empty-row sentinel in Rust as in TypeScript', () => {
    const buf = Buffer.concat([
      header(MAGIC_V2, 2, 1, 1, 1 << 16),
      u32(1),
      u32(0xffffffff),
      u16(0),
    ]);

    expect(() => new SheetData(buf)).toThrow('empty-row sentinel');
    expectApplyRejected(buf, 'v2 row cannot use an empty-row sentinel');
  });

  it('rejects zero-length buffers in TypeScript as in Rust', () => {
    const empty = Buffer.alloc(0);

    expect(() => new SheetData(empty)).toThrow('truncated header');
    expect(() => decodeRowsBuffer(empty)).toThrow('truncated header');
    expect(() => decodeRowsRawBuffer(empty)).toThrow('truncated header');
    expectApplyRejected(empty, 'buffer too short for header');
  });

  it('rejects a dense empty-row sentinel in TypeScript as in Rust', () => {
    const number = Buffer.alloc(8);
    number.writeDoubleLE(42);

    const buf = Buffer.concat([
      header(MAGIC_V1, 1, 1, 1, 1 << 16),
      u32(1),
      u32(0xffffffff),
      u32(0),
      u32(0),
      Buffer.from([1]),
      number,
    ]);

    expect(() => new SheetData(buf)).toThrow('empty-row sentinel');
    expect(() => decodeRowsBuffer(buf)).toThrow('empty-row sentinel');
    expectApplyRejected(buf, 'dense row index cannot be empty');
  });

  it('rejects malformed UTF-8 in unreferenced v1 strings in TypeScript as in Rust', () => {
    const stringCell = Buffer.concat([Buffer.from([0x02]), u32(0), u32(0)]);

    const buf = Buffer.concat([
      header(MAGIC_V1, 1, 1, 1, 1 | (1 << 16)),
      u32(1),
      u32(0),
      u32(2),
      u32(3),
      u32(0),
      u32(1),
      Buffer.from([0x41, 0xff, 0xfe]),
      u16(1),
      u16(0),
      stringCell,
    ]);

    // A boundary inside a multi-byte sequence is invalid even when the blob is not.
    const split = Buffer.from(buf);
    split.set([0xc3, 0xa9, 0x41], split.length - 13 - 3);

    for (const invalid of [buf, split]) {
      expect(() => new SheetData(invalid)).toThrow('malformed UTF-8 string');
      expect(() => decodeRowsRawBuffer(invalid)).toThrow('malformed UTF-8 string');
      expectApplyRejected(invalid, 'invalid UTF-8 in string table');
    }
  });
});
