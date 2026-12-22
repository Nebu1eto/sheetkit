import assert from 'node:assert';
import { afterEach, describe, expect, it } from 'vitest';
import { decodeRowsBuffer } from '../../buffer-codec.js';
import { Workbook } from '../../index.js';
import { SheetData } from '../../sheet-data.js';
import { isDateValue } from '../helpers/dates.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { WIRE_FORMATS } from '../helpers/wire-formats.js';

describe.each(WIRE_FORMATS)('$name row buffer', ({ magic, read }) => {
  describe('header', () => {
    it('should return a Buffer with the magic of its format', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'test');
      const buf = read(wb, 'Sheet1');
      expect(buf).toBeInstanceOf(Buffer);
      expect(buf.readUInt32LE(0)).toBe(magic);
    });

    it('should return a header-only buffer for an empty sheet', () => {
      const wb = new Workbook();
      const buf = read(wb, 'Sheet1');
      expect(buf).toBeInstanceOf(Buffer);
      expect(buf.length).toBe(16);
      const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
      expect(view.getUint32(6, true)).toBe(0);
      expect(view.getUint16(10, true)).toBe(0);
    });

    it('should contain correct row and col counts', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'r1c1');
      wb.setCellValue('Sheet1', 'C1', 'r1c3');
      wb.setCellValue('Sheet1', 'A2', 'r2c1');
      const buf = read(wb, 'Sheet1');
      const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
      expect(view.getUint32(6, true)).toBe(2);
      expect(view.getUint16(10, true)).toBe(3);
    });

    it('should throw on non-existent sheet', () => {
      const wb = new Workbook();
      expect(() => read(wb, 'NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    });
  });

  describe('cell types', () => {
    it('should transfer string cells', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'hello world');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe('hello world');
      expect(sd.getCellType(1, 1)).toBe('string');
    });

    it('should transfer integer and float number cells', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 42);
      wb.setCellValue('Sheet1', 'B1', 3.14);
      wb.setCellValue('Sheet1', 'C1', -100.5);
      wb.setCellValue('Sheet1', 'D1', 0);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe(42);
      expect(sd.getCell(1, 2)).toBe(3.14);
      expect(sd.getCell(1, 3)).toBe(-100.5);
      expect(sd.getCell(1, 4)).toBe(0);
    });

    it('should transfer boolean cells', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', true);
      wb.setCellValue('Sheet1', 'B1', false);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe(true);
      expect(sd.getCell(1, 2)).toBe(false);
      expect(sd.getCellType(1, 1)).toBe('boolean');
      expect(sd.getCellType(1, 2)).toBe('boolean');
    });

    it('should transfer date cells as date values', () => {
      const wb = new Workbook();
      const styleId = wb.addStyle({ numFmtId: 14 });
      wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45292, iso: null });
      wb.setCellValue('Sheet1', 'B1', { type: 'date', serial: 60, iso: null });
      wb.setCellStyle('Sheet1', 'A1', styleId);
      wb.setCellStyle('Sheet1', 'B1', styleId);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toEqual({ type: 'date', serial: 45292, iso: '2024-01-01' });
      expect(sd.getCell(1, 2)).toEqual({ type: 'date', serial: 60, iso: '1900-02-28' });
    });

    it('should transfer formula cells with formula text', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 10);
      wb.setCellValue('Sheet1', 'A2', 20);
      wb.setCellFormula('Sheet1', 'A3', 'SUM(A1:A2)');
      wb.calculateAll();
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCellType(3, 1)).toBe('formula');
      expect(sd.getCell(3, 1)).toBe('SUM(A1:A2)');
    });

    it('should transfer rich text cells as concatenated strings', () => {
      const wb = new Workbook();
      wb.setCellRichText('Sheet1', 'A1', [{ text: 'Bold', bold: true }, { text: 'Normal' }]);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCellType(1, 1)).toBe('string');
      expect(sd.getCell(1, 1)).toBe('BoldNormal');
    });

    it('should preserve date-styled numeric cells as dates', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 45292);
      wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ numFmtId: 14 }));

      const value = new SheetData(read(wb, 'Sheet1')).getCell(1, 1);
      assert(isDateValue(value));
      expect(value.serial).toBe(45292);
    });

    it('should transfer mixed types in a single row', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'text');
      wb.setCellValue('Sheet1', 'B1', 42);
      wb.setCellValue('Sheet1', 'C1', true);
      wb.setCellValue('Sheet1', 'D1', false);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe('text');
      expect(sd.getCell(1, 2)).toBe(42);
      expect(sd.getCell(1, 3)).toBe(true);
      expect(sd.getCell(1, 4)).toBe(false);
      expect(sd.getCellType(1, 1)).toBe('string');
      expect(sd.getCellType(1, 2)).toBe('number');
      expect(sd.getCellType(1, 3)).toBe('boolean');
      expect(sd.getCellType(1, 4)).toBe('boolean');
    });
  });

  describe('sparse data', () => {
    it('should handle cells at A1 and Z50', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'first');
      wb.setCellValue('Sheet1', 'Z50', 'last');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe('first');
      expect(sd.getCell(50, 26)).toBe('last');
      expect(sd.getCell(1, 2)).toBeNull();
      expect(sd.getCell(25, 1)).toBeNull();
    });

    it('should decode sparse cells correctly with decodeRowsBuffer', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'first');
      wb.setCellValue('Sheet1', 'Z50', 'last');
      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      expect(decoded.length).toBe(2);
      expect(decoded[0].cells[0].column).toBe('A');
      expect(decoded[0].cells[0].value).toBe('first');
      expect(decoded[1].cells[0].column).toBe('Z');
      expect(decoded[1].cells[0].value).toBe('last');
    });

    it('should handle empty rows correctly', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'row1');
      wb.setCellValue('Sheet1', 'A3', 'row3');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getRow(1)).toEqual(['row1']);
      expect(sd.getRow(2)).toEqual([]);
      expect(sd.getRow(3)).toEqual(['row3']);
    });
  });

  describe('long and non-ASCII strings', () => {
    it('should handle strings longer than 255 bytes', () => {
      const wb = new Workbook();
      const longStr = 'A'.repeat(1000);
      wb.setCellValue('Sheet1', 'A1', longStr);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe(longStr);
    });

    it('should handle multi-byte UTF-8 strings', () => {
      const wb = new Workbook();
      const unicodeStr = 'Hello \u00e9\u00e8\u00ea \u00fc\u00f6\u00e4';
      wb.setCellValue('Sheet1', 'A1', unicodeStr);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe(unicodeStr);
    });

    it('should handle CJK characters', () => {
      const wb = new Workbook();
      const cjkStr = '\u4f60\u597d\u4e16\u754c';
      wb.setCellValue('Sheet1', 'A1', cjkStr);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe(cjkStr);
    });
  });
});

describe('v1 and v2 consistency', () => {
  it('should produce identical decoded results for mixed data', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 3.14);
    wb.setCellValue('Sheet1', 'C2', false);

    const v1buf = wb.getRowsBuffer('Sheet1');
    const v2buf = wb.getRowsBufferV2('Sheet1');

    const v1sd = new SheetData(v1buf);
    const v2sd = new SheetData(v2buf);

    expect(v2sd.rowCount).toBe(v1sd.rowCount);
    expect(v2sd.colCount).toBe(v1sd.colCount);

    for (let ri = 0; ri < v1sd.rowCount; ri++) {
      const v1row = v1sd.toArray()[ri];
      const v2row = v2sd.toArray()[ri];

      for (let ci = 0; ci < Math.max(v1row.length, v2row.length); ci++) {
        expect(v2row[ci] ?? null).toBe(v1row[ci] ?? null);
      }
    }
  });

  it('should produce identical decodeRowsBuffer results', () => {
    const wb = new Workbook();
    const data: (string | number | boolean)[][] = [];

    for (let r = 0; r < 50; r++) {
      const row: (string | number | boolean)[] = [];

      for (let c = 0; c < 5; c++) {
        if (c === 0) row.push(`row_${r}`);
        else if (c === 1) row.push(r * 10 + c);
        else if (c === 2) row.push(r % 2 === 0);
        else if (c === 3) row.push(`data_${r}_${c}`);
        else row.push(r + 0.5);
      }

      data.push(row);
    }

    wb.setSheetData('Sheet1', data);

    const v1buf = wb.getRowsBuffer('Sheet1');
    const v2buf = wb.getRowsBufferV2('Sheet1');

    const v1decoded = decodeRowsBuffer(v1buf);
    const v2decoded = decodeRowsBuffer(v2buf);
    expect(v2decoded).toEqual(v1decoded);
  });
});

describe('setSheetDataBuffer', () => {
  it('should round-trip data through getRowsBuffer and setSheetDataBuffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 42.5);
    const buf = wb.getRowsBuffer('Sheet1');

    const wb2 = new Workbook();
    wb2.newSheet('Target');
    wb2.setSheetDataBuffer('Target', buf);
    expect(wb2.getCellValue('Target', 'A1')).toBe('Name');
    expect(wb2.getCellValue('Target', 'B1')).toBe(100);
    expect(wb2.getCellValue('Target', 'C1')).toBe(true);
    expect(wb2.getCellValue('Target', 'A2')).toBe('Alice');
    expect(wb2.getCellValue('Target', 'B2')).toBe(42.5);
  });

  it('should use default startCell A1', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    const buf = wb.getRowsBuffer('Sheet1');

    const wb2 = new Workbook();
    wb2.setSheetDataBuffer('Sheet1', buf);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('hello');
  });

  it('should apply data at a custom startCell offset', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'val1');
    wb.setCellValue('Sheet1', 'B1', 'val2');
    wb.setCellValue('Sheet1', 'A2', 'val3');
    const buf = wb.getRowsBuffer('Sheet1');

    const wb2 = new Workbook();
    wb2.setSheetDataBuffer('Sheet1', buf, 'C3');
    expect(wb2.getCellValue('Sheet1', 'C3')).toBe('val1');
    expect(wb2.getCellValue('Sheet1', 'D3')).toBe('val2');
    expect(wb2.getCellValue('Sheet1', 'C4')).toBe('val3');
    expect(wb2.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('should handle empty buffer without error', () => {
    const wb = new Workbook();
    const emptyBuf = wb.getRowsBuffer('Sheet1');
    expect(decodeRowsBuffer(emptyBuf)).toEqual([]);
    const wb2 = new Workbook();
    wb2.setSheetDataBuffer('Sheet1', emptyBuf);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('accepts v2 buffers and preserves their absolute C-column coordinates', () => {
    const source = new Workbook();
    source.setCellValue('Sheet1', 'C1', 'column C');
    const target = new Workbook();
    target.setSheetDataBuffer('Sheet1', source.getRowsBufferV2('Sheet1'));
    expect(target.getCellValue('Sheet1', 'C1')).toBe('column C');
    expect(target.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('leaves the sheet unchanged when a transfer buffer is malformed', () => {
    const source = new Workbook();
    source.setCellValue('Sheet1', 'A1', 'new value');
    const malformed = Buffer.from(source.getRowsBuffer('Sheet1'));
    malformed.writeUInt16LE(99, 4);

    const target = new Workbook();
    target.setCellValue('Sheet1', 'A1', 'existing value');
    expect(() => target.setSheetDataBuffer('Sheet1', malformed)).toThrow(
      'unsupported buffer version',
    );
    expect(target.getCellValue('Sheet1', 'A1')).toBe('existing value');
  });
});

describe('Buffer save/open round-trip', () => {
  const out = tmpFile('test-buffer-roundtrip.xlsx');
  afterEach(async () => cleanup(out));

  it('should preserve values through save, open, and buffer read', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'Bob');
    wb.setCellValue('Sheet1', 'B2', 55.5);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const buf = wb2.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe('Name');
    expect(sd.getCell(1, 2)).toBe(100);
    expect(sd.getCell(1, 3)).toBe(true);
    expect(sd.getCell(2, 1)).toBe('Bob');
    expect(sd.getCell(2, 2)).toBe(55.5);
  });

  it('should preserve values through setSheetData, save, open, and buffer verify', async () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Header', 'Value'],
      ['Row1', 10],
      ['Row2', 20],
    ]);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const buf = wb2.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.toArray()).toEqual([
      ['Header', 'Value'],
      ['Row1', 10],
      ['Row2', 20],
    ]);
  });
});

describe('Buffer large dataset', () => {
  it('should handle 1000 rows x 20 cols via SheetData', () => {
    const wb = new Workbook();
    const data: number[][] = [];

    for (let r = 0; r < 1000; r++) {
      const row: number[] = [];

      for (let c = 0; c < 20; c++) {
        row.push(r * 20 + c);
      }

      data.push(row);
    }

    wb.setSheetData('Sheet1', data);

    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.rowCount).toBe(1000);
    expect(sd.colCount).toBe(20);
    expect(sd.getCell(1, 1)).toBe(0);
    expect(sd.getCell(1, 20)).toBe(19);
    expect(sd.getCell(500, 1)).toBe(499 * 20);
    expect(sd.getCell(500, 10)).toBe(499 * 20 + 9);
    expect(sd.getCell(1000, 1)).toBe(999 * 20);
    expect(sd.getCell(1000, 20)).toBe(999 * 20 + 19);
  });

  it('should produce consistent results between getRows and decodeRowsBuffer for large data', () => {
    const wb = new Workbook();
    const data: (string | number)[][] = [];

    for (let r = 0; r < 100; r++) {
      const row: (string | number)[] = [];

      for (let c = 0; c < 10; c++) {
        row.push(r % 2 === 0 ? r * 10 + c : `val_${r}_${c}`);
      }

      data.push(row);
    }

    wb.setSheetData('Sheet1', data);

    const rows = wb.getRows('Sheet1');
    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded).toEqual(rows);
  });
});
