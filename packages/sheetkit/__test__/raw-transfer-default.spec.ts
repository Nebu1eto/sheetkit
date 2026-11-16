import { describe, expect, it } from 'vitest';
import { decodeRowsBuffer, decodeRowsIterator, decodeRowsRawBuffer } from '../buffer-codec.js';
import { SheetData, Workbook } from '../index.js';
import { captureResourceLimitError } from './helpers/errors.js';

const ROWS = 10;
const COLUMNS = 100;

/** A workbook whose cells all reference one shared string `text`. */
function repeatedStringWorkbook(text: string): Workbook {
  const wb = new Workbook();
  wb.setSheetData(
    'Sheet1',
    Array.from({ length: ROWS }, () => Array.from({ length: COLUMNS }, () => text)),
  );

  return wb;
}

/** Header, row index, and per-row cell counts of a sparse v2 buffer. */
const FIXED_BYTES = 16 + ROWS * 8 + ROWS * 2;

describe('default v2 row buffer', () => {
  it('writes every string inline as version 2 unless references are requested', () => {
    const text = 'repeated';
    const wb = repeatedStringWorkbook(text);
    const inline = wb.getRowsBufferV2('Sheet1');
    const explicit = wb.getRowsBufferV2('Sheet1', { stringReferences: false });
    const referenced = wb.getRowsBufferV2('Sheet1', { stringReferences: true });

    expect(inline.readUInt16LE(4)).toBe(2);
    // Every cell is a 7-byte string record followed by its text.
    expect(inline.length).toBe(FIXED_BYTES + ROWS * COLUMNS * (7 + text.length));
    expect(explicit.equals(inline)).toBe(true);

    expect(referenced.readUInt16LE(4)).toBe(3);
    expect(referenced.length).toBe(FIXED_BYTES + (7 + text.length) + (ROWS * COLUMNS - 1) * 7);
  });

  it('decodes to the same rows with and without references', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['north', 1, 'south'],
      ['south', 'north', 2],
      ['north', 'east', 'south'],
    ]);
    const inline = wb.getRowsBufferV2('Sheet1');
    const referenced = wb.getRowsBufferV2('Sheet1', { stringReferences: true });
    const v1 = wb.getRowsBuffer('Sheet1');

    expect(inline.readUInt16LE(4)).toBe(2);
    expect(decodeRowsBuffer(inline)).toEqual(decodeRowsBuffer(v1));
    expect(decodeRowsBuffer(inline)).toEqual(decodeRowsBuffer(referenced));
    expect([...decodeRowsIterator(inline)]).toEqual(decodeRowsBuffer(v1));
    expect(decodeRowsRawBuffer(inline)).toEqual(decodeRowsRawBuffer(referenced));
    expect(new SheetData(inline).toArray()).toEqual(new SheetData(referenced).toArray());

    const target = new Workbook();
    target.setSheetDataBuffer('Sheet1', inline);
    expect(target.getRows('Sheet1')).toEqual(wb.getRows('Sheet1'));
  });

  it('fails with an output limit error when inline copies exceed maxOutputBytes', () => {
    const wb = repeatedStringWorkbook('A'.repeat(32_767));
    const limits = { maxOutputBytes: 64 * 1024 };

    const error = captureResourceLimitError(() => wb.getRowsBufferV2('Sheet1', { limits }));

    expect(error.operation).toBe('data_traverse');
    expect(error.dimension).toBe('output_bytes');
    expect(error.limit).toBe(65_536n);

    // SheetKit's own readers request references and fit the same limit.
    expect(wb.getRows('Sheet1', { limits })).toHaveLength(ROWS);
  });

  it('exports CSV under a limit the inline buffer exceeds', () => {
    const text = 'repeated';
    const wb = repeatedStringWorkbook(text);
    // Inline buffer 15,120 bytes, referenced buffer 7,128, CSV text 9,000.
    const limits = { maxOutputBytes: 10_000 };

    expect(
      captureResourceLimitError(() => wb.getRowsBufferV2('Sheet1', { limits })).dimension,
    ).toBe('output_bytes');
    expect(wb.toCSV('Sheet1', { limits })).toHaveLength(ROWS * COLUMNS * (text.length + 1) - 1);
  });

  it('lets internal readers ignore a caller that turns references off', () => {
    const wb = repeatedStringWorkbook('A'.repeat(32_767));
    const options = { limits: { maxOutputBytes: 64 * 1024 }, stringReferences: false };

    expect(wb.getRowsRaw('Sheet1', options).totalCells).toBe(ROWS * COLUMNS);
    expect([...wb.getRowsIterator('Sheet1', options)]).toHaveLength(ROWS);
    expect(wb.toJSON('Sheet1', { ...options, header: false })).toHaveLength(ROWS);
  });
});
