import { describe, expect, it } from 'vitest';
import { decodeRowsBuffer, decodeRowsIterator, decodeRowsRawBuffer } from '../../buffer-codec.js';
import { Workbook } from '../../index.js';
import { SheetData } from '../../sheet-data.js';
import { WIRE_FORMATS } from '../helpers/wire-formats.js';

describe.each(WIRE_FORMATS)('decoding a $name row buffer', ({ read }) => {
  describe('SheetData', () => {
    it('should construct from a valid buffer', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'test');
      wb.setCellValue('Sheet1', 'B1', 42);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.rowCount).toBe(1);
      expect(sd.colCount).toBe(2);
    });

    it('should return correct rowCount and colCount', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'a');
      wb.setCellValue('Sheet1', 'C2', 'c');
      wb.setCellValue('Sheet1', 'D3', 'd');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.rowCount).toBe(3);
      expect(sd.colCount).toBe(4);
    });

    it('should return correct values from getCell for all types', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'text');
      wb.setCellValue('Sheet1', 'B1', 99);
      wb.setCellValue('Sheet1', 'C1', true);
      wb.setCellValue('Sheet1', 'D1', false);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(1, 1)).toBe('text');
      expect(sd.getCell(1, 2)).toBe(99);
      expect(sd.getCell(1, 3)).toBe(true);
      expect(sd.getCell(1, 4)).toBe(false);
    });

    it('should return null from getCell for non-existent row/col', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'x');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCell(99, 1)).toBeNull();
      expect(sd.getCell(1, 99)).toBeNull();
    });

    it('should return correct type strings from getCellType', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'text');
      wb.setCellValue('Sheet1', 'B1', 42);
      wb.setCellValue('Sheet1', 'C1', true);
      wb.setCellValue('Sheet1', 'D1', false);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getCellType(1, 1)).toBe('string');
      expect(sd.getCellType(1, 2)).toBe('number');
      expect(sd.getCellType(1, 3)).toBe('boolean');
      expect(sd.getCellType(1, 4)).toBe('boolean');
      expect(sd.getCellType(99, 1)).toBe('empty');
    });

    it('should return correct array from getRow', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'Name');
      wb.setCellValue('Sheet1', 'B1', 100);
      wb.setCellValue('Sheet1', 'C1', true);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      const row = sd.getRow(1);
      expect(row).toEqual(['Name', 100, true]);
    });

    it('should return empty array from getRow for non-existent row', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'x');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      expect(sd.getRow(99)).toEqual([]);
    });

    it('should return full 2D array from toArray', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'r1');
      wb.setCellValue('Sheet1', 'B1', 10);
      wb.setCellValue('Sheet1', 'A2', 'r2');
      wb.setCellValue('Sheet1', 'B2', 20);
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      const arr = sd.toArray();
      expect(arr).toEqual([
        ['r1', 10],
        ['r2', 20],
      ]);
    });

    it('should yield row objects from rows() generator', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'first');
      wb.setCellValue('Sheet1', 'A2', 'second');
      const buf = read(wb, 'Sheet1');
      const sd = new SheetData(buf);
      const collected = [];

      for (const r of sd.rows()) {
        collected.push(r);
      }

      expect(collected.length).toBe(2);
      expect(collected[0].row).toBe(1);
      expect(collected[0].values).toEqual(['first']);
      expect(collected[1].row).toBe(2);
      expect(collected[1].values).toEqual(['second']);
    });
  });

  describe('decodeRowsBuffer', () => {
    it('should decode buffer to JsRowData array matching getRows output', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'Name');
      wb.setCellValue('Sheet1', 'B1', 100);
      wb.setCellValue('Sheet1', 'A2', 'Alice');
      wb.setCellValue('Sheet1', 'B2', true);
      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      const rows = wb.getRows('Sheet1');
      expect(decoded).toEqual(rows);
    });

    it('should include correct row number and cell properties', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'hello');
      wb.setCellValue('Sheet1', 'B1', 42);
      wb.setCellValue('Sheet1', 'C1', true);
      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      expect(decoded.length).toBe(1);
      expect(decoded[0].row).toBe(1);
      expect(decoded[0].cells.length).toBe(3);
      expect(decoded[0].cells[0]).toEqual({ column: 'A', valueType: 'string', value: 'hello' });
      expect(decoded[0].cells[1]).toEqual({ column: 'B', valueType: 'number', numberValue: 42 });
      expect(decoded[0].cells[2]).toEqual({ column: 'C', valueType: 'boolean', boolValue: true });
    });

    it('should return correct valueType strings', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'text');
      wb.setCellValue('Sheet1', 'B1', 42);
      wb.setCellValue('Sheet1', 'C1', true);
      wb.setCellFormula('Sheet1', 'D1', 'A1');
      wb.calculateAll();
      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      expect(decoded[0].cells[0].valueType).toBe('string');
      expect(decoded[0].cells[1].valueType).toBe('number');
      expect(decoded[0].cells[2].valueType).toBe('boolean');
      expect(decoded[0].cells[3].valueType).toBe('formula');
    });
  });

  describe('decodeRowsRawBuffer', () => {
    it('should decode the same data as decodeRowsBuffer', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'Name');
      wb.setCellValue('Sheet1', 'B1', 100);
      wb.setCellValue('Sheet1', 'C1', true);
      wb.setCellValue('Sheet1', 'A2', 'Alice');
      wb.setCellValue('Sheet1', 'B2', 55.5);

      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      const raw = decodeRowsRawBuffer(buf);

      expect(raw.totalRows).toBe(decoded.length);
      const actualValues: Array<number | string | undefined> = [];
      const expectedValues: Array<number | string | undefined> = [];
      let ci = 0;

      for (let ri = 0; ri < decoded.length; ri++) {
        expect(raw.rowNumbers[ri]).toBe(decoded[ri].row);
        expect(raw.rowCellCounts[ri]).toBe(decoded[ri].cells.length);

        for (const cell of decoded[ri].cells) {
          if (cell.valueType === 'number') {
            actualValues.push(raw.cellNumericValues[ci]);
            expectedValues.push(cell.numberValue);
          } else if (cell.valueType === 'string') {
            actualValues.push(raw.cellStringValues[ci]);
            expectedValues.push(cell.value);
          } else if (cell.valueType === 'boolean') {
            actualValues.push(raw.cellBoolValues[ci]);
            expectedValues.push(cell.boolValue ? 1 : 0);
          }

          ci++;
        }
      }

      expect(actualValues).toHaveLength(ci);
      expect(actualValues).toEqual(expectedValues);
    });
  });

  describe('decodeRowsIterator', () => {
    it('should yield the same rows as decodeRowsBuffer', () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'Name');
      wb.setCellValue('Sheet1', 'B1', 100);
      wb.setCellValue('Sheet1', 'A2', 'Bob');
      wb.setCellValue('Sheet1', 'B2', false);

      const buf = read(wb, 'Sheet1');
      const decoded = decodeRowsBuffer(buf);
      const iterated = [...decodeRowsIterator(buf)];
      expect(iterated).toEqual(decoded);
    });
  });
});

describe('SheetData', () => {
  it('should handle null buffer without crashing', () => {
    const sd = new SheetData(null);
    expect(sd.rowCount).toBe(0);
    expect(sd.colCount).toBe(0);
  });

  it('rejects a zero-length buffer as the Rust decoder does', () => {
    expect(() => new SheetData(Buffer.alloc(0))).toThrow('truncated header');
  });

  it('rejects malformed structure before constructing public views', () => {
    expect(() => new SheetData(Buffer.alloc(5))).toThrow('truncated header');

    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'B1', 'second');
    wb.setCellValue('Sheet1', 'A2', 'third');
    const valid = Buffer.from(wb.getRowsBuffer('Sheet1'));

    const invalidVersion = Buffer.from(valid);
    invalidVersion.writeUInt16LE(99, 4);

    const oversizedRows = Buffer.from(valid);
    oversizedRows.writeUInt32LE(0xffffffff, 6);

    const invalidRow = Buffer.from(valid);
    invalidRow.writeUInt32LE(1_048_577, 16);

    const duplicateRow = Buffer.from(valid);
    duplicateRow.writeUInt32LE(1, 24);

    const invalidColumns = Buffer.from(valid);
    invalidColumns.writeUInt32LE((16_384 << 16) | 1, 12);

    const nonzeroFirstStringOffset = Buffer.from(valid);
    const validStringTable = 16 + nonzeroFirstStringOffset.readUInt32LE(6) * 8;
    nonzeroFirstStringOffset.writeUInt32LE(1, validStringTable + 8);

    const malformedUtf8 = Buffer.from(valid);
    const utf8StringTable = 16 + malformedUtf8.readUInt32LE(6) * 8;
    const utf8StringCount = malformedUtf8.readUInt32LE(utf8StringTable);
    const utf8BlobStart = utf8StringTable + 8 + utf8StringCount * 4;
    malformedUtf8[utf8BlobStart] = 0xff;

    const duplicateCell = Buffer.from(valid);
    const rowCount = duplicateCell.readUInt32LE(6);
    const stringTable = 16 + rowCount * 8;
    const stringCount = duplicateCell.readUInt32LE(stringTable);
    const blobSize = duplicateCell.readUInt32LE(stringTable + 4);
    const cellData = stringTable + 8 + stringCount * 4 + blobSize;
    const firstColumn = duplicateCell.readUInt16LE(cellData + 2);
    duplicateCell.writeUInt16LE(firstColumn, cellData + 2 + 11);

    const v2Source = new Workbook();
    v2Source.setCellValue('Sheet1', 'A1', true);
    v2Source.setCellValue('Sheet1', 'B1', false);
    const validV2 = Buffer.from(v2Source.getRowsBufferV2('Sheet1'));
    const duplicateV2Cell = Buffer.from(validV2);
    const v2CellData = 16 + duplicateV2Cell.readUInt32LE(6) * 8;
    const firstV2Column = duplicateV2Cell.readUInt16LE(v2CellData + 2);
    duplicateV2Cell.writeUInt16LE(firstV2Column, v2CellData + 2 + 4);

    const emptySentinelV2 = Buffer.from(validV2);
    emptySentinelV2.writeUInt32LE(0xffffffff, 20);
    const truncatedV2 = validV2.subarray(0, validV2.length - 1);

    for (const [buffer, message] of [
      [invalidVersion, 'unsupported version'],
      [oversizedRows, 'truncated row index'],
      [invalidRow, 'row number is out of range'],
      [duplicateRow, 'row numbers must be strictly increasing'],
      [invalidColumns, 'column range is out of bounds'],
      [nonzeroFirstStringOffset, 'first string offset must be zero'],
      [malformedUtf8, 'malformed UTF-8 string'],
      [duplicateCell, 'cell columns must be strictly increasing'],
      [duplicateV2Cell, 'cell columns must be strictly increasing'],
      [emptySentinelV2, 'v2 row cannot use an empty-row sentinel'],
      [truncatedV2, 'truncated v2 cell payload'],
    ] as const) {
      expect(() => new SheetData(buffer), `SheetData: ${message}`).toThrow(message);
      expect(() => decodeRowsBuffer(buffer), `decodeRowsBuffer: ${message}`).toThrow(message);
    }

    for (let length = 16; length < valid.length; length++) {
      expect(() => new SheetData(valid.subarray(0, length))).toThrow('Invalid buffer');
    }
  });

  it('should convert column indices to names with columnName', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'x');
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.columnName(0)).toBe('A');
    expect(sd.columnName(25)).toBe('Z');
    expect(sd.columnName(26)).toBe('AA');
  });
});

describe('decodeRowsBuffer', () => {
  it('should return empty array for null and reject a zero-length buffer', () => {
    expect(decodeRowsBuffer(null)).toEqual([]);
    expect(() => decodeRowsBuffer(Buffer.alloc(0))).toThrow('truncated header');
    expect(() => decodeRowsBuffer(Buffer.alloc(5))).toThrow('truncated header');
  });

  it('rejects malformed versions, sections, and offsets before decoding', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'value');
    const valid = wb.getRowsBuffer('Sheet1');

    const unknownVersion = Buffer.from(valid);
    unknownVersion.writeUInt16LE(99, 4);
    expect(() => decodeRowsBuffer(unknownVersion)).toThrow('unsupported version');

    const descendingOffsets = Buffer.from(valid);
    const stringTable = 16 + 8;
    descendingOffsets.writeUInt32LE(2, stringTable);
    descendingOffsets.writeUInt32LE(4, stringTable + 8);
    descendingOffsets.writeUInt32LE(3, stringTable + 12);
    expect(() => decodeRowsBuffer(descendingOffsets)).toThrow(
      'Invalid buffer: first string offset must be zero',
    );

    const oversizedRows = Buffer.from(valid);
    oversizedRows.writeUInt32LE(0xffffffff, 6);
    expect(() => decodeRowsBuffer(oversizedRows)).toThrow('truncated row index');

    for (let length = 16; length < valid.length; length++) {
      expect(() => decodeRowsBuffer(valid.subarray(0, length))).toThrow(
        /^Invalid buffer: truncated /,
      );
    }
  });

  it('rejects malformed v1 dense and sparse cell tags and string indexes', () => {
    const denseSource = new Workbook();
    denseSource.setCellValue('Sheet1', 'A1', 'value');
    const dense = Buffer.from(denseSource.getRowsBuffer('Sheet1', { mode: 'dense' }));
    const denseStringTable = 16 + 8;
    const denseStringCount = dense.readUInt32LE(denseStringTable);
    const denseBlobSize = dense.readUInt32LE(denseStringTable + 4);
    const denseCellData = denseStringTable + 8 + denseStringCount * 4 + denseBlobSize;

    dense[denseCellData] = 0xff;
    expect(() => decodeRowsBuffer(dense)).toThrow('unknown cell type');

    const sparseSource = new Workbook();
    sparseSource.setCellValue('Sheet1', 'A1', 'first');
    sparseSource.setCellValue('Sheet1', 'Z50', 'last');
    const sparse = Buffer.from(sparseSource.getRowsBuffer('Sheet1'));
    const sparseStringTable = 16 + sparse.readUInt32LE(6) * 8;
    const sparseStringCount = sparse.readUInt32LE(sparseStringTable);
    const sparseBlobSize = sparse.readUInt32LE(sparseStringTable + 4);
    const sparseCellData = sparseStringTable + 8 + sparseStringCount * 4 + sparseBlobSize;
    const firstSparseCell = sparseCellData + 2;
    sparse.writeUInt32LE(sparseStringCount, firstSparseCell + 3);

    expect(() => decodeRowsBuffer(sparse)).toThrow('string index is out of range');
    const target = new Workbook();
    target.setCellValue('Sheet1', 'A1', 'existing value');
    expect(() => target.setSheetDataBuffer('Sheet1', sparse)).toThrow('string index');
    expect(target.getCellValue('Sheet1', 'A1')).toBe('existing value');
  });

  it('retains C-column coordinates for v1 and v2 buffers', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'C1', 'column C');
    expect(decodeRowsBuffer(wb.getRowsBuffer('Sheet1'))[0].cells[0].column).toBe('C');
    expect(decodeRowsBuffer(wb.getRowsBufferV2('Sheet1'))[0].cells[0].column).toBe('C');
  });
});

describe('decodeRowsRawBuffer', () => {
  it('should return empty result for null buffer', () => {
    const raw = decodeRowsRawBuffer(null);
    expect(raw.totalRows).toBe(0);
    expect(raw.totalCells).toBe(0);
  });

  it('should reject a truncated buffer header', () => {
    expect(() => decodeRowsRawBuffer(Buffer.alloc(5))).toThrow('truncated header');
  });

  it('rejects malformed UTF-8 before returning raw output', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', 'valid');
    const buffer = Buffer.from(workbook.getRowsBufferV2('Sheet1'));
    const cellData = 16 + buffer.readUInt32LE(6) * 8;
    const stringPayload = cellData + 2 + 3;
    buffer[stringPayload + 4] = 0xff;

    expect(() => decodeRowsRawBuffer(buffer)).toThrow('malformed UTF-8 string');
  });
});

describe('decodeRowsIterator', () => {
  it('should return empty iterator for null buffer', () => {
    const items = [...decodeRowsIterator(null)];
    expect(items).toEqual([]);
  });

  it('should reject a truncated iterator buffer header', () => {
    expect(() => [...decodeRowsIterator(Buffer.alloc(5))]).toThrow('truncated header');
  });
});
