import assert from 'node:assert';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { isDateValue } from '../helpers/dates.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Cell values', () => {
  const out = tmpFile('test-cell.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get string cell value', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('hello');
  });

  it('should set and get number cell value', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'B2', 42.5);
    expect(wb.getCellValue('Sheet1', 'B2')).toBe(42.5);
  });

  it('should set and get boolean cell value', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'C3', true);
    expect(wb.getCellValue('Sheet1', 'C3')).toBe(true);
  });

  it('should clear cell with null', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    wb.setCellValue('Sheet1', 'A1', null);
    expect(wb.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('should return null for empty cell', () => {
    const wb = new Workbook();
    expect(wb.getCellValue('Sheet1', 'Z99')).toBeNull();
  });

  it('should roundtrip cell values through save/open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 123);
    wb.setCellValue('Sheet1', 'C1', true);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('text');
    expect(wb2.getCellValue('Sheet1', 'B1')).toBe(123);
    expect(wb2.getCellValue('Sheet1', 'C1')).toBe(true);
  });
});

describe('Batch writes', () => {
  const out = tmpFile('test-batch.xlsx');
  afterEach(async () => cleanup(out));

  it('should set multiple cell values at once with setCellValues', () => {
    const wb = new Workbook();
    wb.setCellValues('Sheet1', [
      { cell: 'A1', value: 'Hello' },
      { cell: 'B1', value: 42 },
      { cell: 'C1', value: true },
      { cell: 'A2', value: 'World' },
    ]);

    expect(wb.getCellValue('Sheet1', 'A1')).toBe('Hello');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(wb.getCellValue('Sheet1', 'C1')).toBe(true);
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('World');
  });

  it('should clear cells with null in setCellValues', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'existing');
    wb.setCellValues('Sheet1', [{ cell: 'A1', value: null }]);
    expect(wb.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('should set row values with setRowValues', () => {
    const wb = new Workbook();
    wb.setRowValues('Sheet1', 1, 'A', ['Name', 'Age', 'Active']);

    expect(wb.getCellValue('Sheet1', 'A1')).toBe('Name');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('Age');
    expect(wb.getCellValue('Sheet1', 'C1')).toBe('Active');
  });

  it('should set row values with column offset', () => {
    const wb = new Workbook();
    wb.setRowValues('Sheet1', 2, 'C', [100, 200, 300]);

    expect(wb.getCellValue('Sheet1', 'C2')).toBe(100);
    expect(wb.getCellValue('Sheet1', 'D2')).toBe(200);
    expect(wb.getCellValue('Sheet1', 'E2')).toBe(300);
    // A2 and B2 should be empty
    expect(wb.getCellValue('Sheet1', 'A2')).toBeNull();
  });

  it('should set entire sheet data with setSheetData', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Score', 'Pass'],
      ['Alice', 95, true],
      ['Bob', 80, true],
      ['Charlie', 55, false],
    ]);

    expect(wb.getCellValue('Sheet1', 'A1')).toBe('Name');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('Score');
    expect(wb.getCellValue('Sheet1', 'C1')).toBe('Pass');
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('Alice');
    expect(wb.getCellValue('Sheet1', 'B2')).toBe(95);
    expect(wb.getCellValue('Sheet1', 'C2')).toBe(true);
    expect(wb.getCellValue('Sheet1', 'A4')).toBe('Charlie');
    expect(wb.getCellValue('Sheet1', 'B4')).toBe(55);
    expect(wb.getCellValue('Sheet1', 'C4')).toBe(false);
  });

  it('should set sheet data with start cell offset', () => {
    const wb = new Workbook();
    wb.setSheetData(
      'Sheet1',
      [
        [1, 2],
        [3, 4],
      ],
      'C3',
    );

    expect(wb.getCellValue('Sheet1', 'C3')).toBe(1);
    expect(wb.getCellValue('Sheet1', 'D3')).toBe(2);
    expect(wb.getCellValue('Sheet1', 'C4')).toBe(3);
    expect(wb.getCellValue('Sheet1', 'D4')).toBe(4);
    // A1 should be empty
    expect(wb.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('should roundtrip batch data through save/open', async () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Header1', 'Header2'],
      [100, true],
      ['text', 42.5],
    ]);
    await wb.save(out);

    const wb2 = Workbook.openSync(out);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('Header1');
    expect(wb2.getCellValue('Sheet1', 'B1')).toBe('Header2');
    expect(wb2.getCellValue('Sheet1', 'A2')).toBe(100);
    expect(wb2.getCellValue('Sheet1', 'B2')).toBe(true);
    expect(wb2.getCellValue('Sheet1', 'A3')).toBe('text');
    expect(wb2.getCellValue('Sheet1', 'B3')).toBe(42.5);
  });

  it('should handle large batch efficiently', () => {
    const wb = new Workbook();
    const rows: (string | number)[][] = [];

    for (let r = 0; r < 1000; r++) {
      const row: (string | number)[] = [];

      for (let c = 0; c < 20; c++) {
        row.push(r * 20 + c);
      }

      rows.push(row);
    }

    wb.setSheetData('Sheet1', rows);

    // Spot-check
    expect(wb.getCellValue('Sheet1', 'A1')).toBe(0);
    expect(wb.getCellValue('Sheet1', 'T1')).toBe(19);
    expect(wb.getCellValue('Sheet1', 'A1000')).toBe(999 * 20);
    expect(wb.getCellValue('Sheet1', 'T1000')).toBe(999 * 20 + 19);
  });

  it('should handle mixed types in setSheetData', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['text', 42, true, null]]);

    expect(wb.getCellValue('Sheet1', 'A1')).toBe('text');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(wb.getCellValue('Sheet1', 'C1')).toBe(true);
    expect(wb.getCellValue('Sheet1', 'D1')).toBeNull();
  });

  it('should handle ragged rows in setSheetData', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['a', 'b', 'c'], ['d'], ['e', 'f']]);

    expect(wb.getCellValue('Sheet1', 'A1')).toBe('a');
    expect(wb.getCellValue('Sheet1', 'C1')).toBe('c');
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('d');
    expect(wb.getCellValue('Sheet1', 'B2')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'A3')).toBe('e');
    expect(wb.getCellValue('Sheet1', 'B3')).toBe('f');
  });
});

describe('Date cell values', () => {
  const out = tmpFile('test-date.xlsx');
  afterEach(async () => cleanup(out));

  it('should set a date value object and read it back as date', () => {
    const wb = new Workbook();
    // Create a date style (numFmtId 14 = m/d/yyyy)
    const styleId = wb.addStyle({ numFmtId: 14 });
    // Set a date value using the object format (Jan 1, 2024 = serial 45292)
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45292, iso: null });
    wb.setCellStyle('Sheet1', 'A1', styleId);

    // Read it back - should be a date object
    const val = wb.getCellValue('Sheet1', 'A1');
    expect(val).not.toBeNull();
    assert(isDateValue(val));
    expect(val.serial).toBe(45292);
    expect(val.iso).toBe('2024-01-01');
  });

  it('should return number for date without date style', () => {
    const wb = new Workbook();
    // Set a date serial as a plain number
    wb.setCellValue('Sheet1', 'A1', 45292);
    // Without a date style, it should come back as a number
    const val = wb.getCellValue('Sheet1', 'A1');
    expect(val).toBeTypeOf('number');
    expect(val).toBe(45292);
  });

  it('should roundtrip date values through save/open', async () => {
    const wb = new Workbook();
    // Create a datetime style (numFmtId 22 = m/d/yyyy h:mm)
    const styleId = wb.addStyle({ numFmtId: 22 });
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45292.5, iso: null });
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const val = wb2.getCellValue('Sheet1', 'A1');
    assert(isDateValue(val));
    expect(val.serial).toBe(45292.5);
    expect(val.iso).toBe('2024-01-01T12:00:00');
  });

  it('should handle date with custom date format', () => {
    const wb = new Workbook();
    const styleId = wb.addStyle({ customNumFmt: 'yyyy-mm-dd' });
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45292, iso: null });
    wb.setCellStyle('Sheet1', 'A1', styleId);

    const val = wb.getCellValue('Sheet1', 'A1');
    assert(isDateValue(val));
    expect(val.serial).toBe(45292);
  });

  it('should return the formula and cached result through getCellValue after reopen', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', {
      type: 'formula',
      formula: '1+1',
      result: { valueType: 'number', numberValue: 2 },
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Sheet1', 'A1')).toEqual({
      type: 'formula',
      formula: '1+1',
      result: { valueType: 'number', numberValue: 2 },
    });
  });

  it('should reject a formula result without its required payload', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'existing value');

    expect(() =>
      wb.setCellValue('Sheet1', 'A1', {
        type: 'formula',
        formula: '1+1',
        result: { valueType: 'number' },
      }),
    ).toThrow('requires numberValue');
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('existing value');
  });

  it('should read date values after 9999 through the native read paths', async () => {
    // `SheetData` and `toJSON` decode dates in TypeScript; date-values.spec.ts
    // compares them with these native results.
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 2958466, iso: null });
    wb.setCellValue('Sheet1', 'B1', { type: 'date', serial: 95051805.5, iso: null });
    wb.setCellValue('Sheet1', 'C1', { type: 'date', serial: 95051806, iso: null });
    wb.setCellValue('Sheet1', 'D1', { type: 'date', serial: 2958465.9999999, iso: null });

    // `iso` covers dates up to 262142-12-31 and is null without a date-time.
    const values = [
      { type: 'date', serial: 2958466, iso: '+10000-01-01' },
      { type: 'date', serial: 95051805.5, iso: '+262142-12-31T12:00:00' },
      { type: 'date', serial: 95051806, iso: null },
      { type: 'date', serial: 2958465.9999999, iso: null },
    ];

    const cells = ['A1', 'B1', 'C1', 'D1'];
    expect(cells.map((cell) => wb.getCellValue('Sheet1', cell))).toStrictEqual(values);
    expect(wb.getCols('Sheet1')).toStrictEqual([
      {
        column: 'A',
        cells: [{ row: 1, valueType: 'date', value: '+10000-01-01', numberValue: 2958466 }],
      },
      {
        column: 'B',
        cells: [
          { row: 1, valueType: 'date', value: '+262142-12-31T12:00:00', numberValue: 95051805.5 },
        ],
      },
      { column: 'C', cells: [{ row: 1, valueType: 'date', numberValue: 95051806 }] },
      { column: 'D', cells: [{ row: 1, valueType: 'date', numberValue: 2958465.9999999 }] },
    ]);
    expect(wb.evaluateFormula('Sheet1', 'DATEVALUE("+10000-01-01")')).toStrictEqual({
      type: 'date',
      serial: 2958466,
      iso: '+10000-01-01',
    });

    const saved = Workbook.openBufferSync(wb.writeBufferSync());
    expect(cells.map((cell) => saved.getCellValue('Sheet1', cell))).toStrictEqual(values);
    const batches: unknown[] = [];

    for await (const batch of await saved.openSheetReader('Sheet1')) {
      batches.push(batch);
    }

    expect(batches).toStrictEqual([
      [
        {
          row: 1,
          cells: [
            { column: 'A', valueType: 'date', value: '+10000-01-01', numberValue: 2958466 },
            {
              column: 'B',
              valueType: 'date',
              value: '+262142-12-31T12:00:00',
              numberValue: 95051805.5,
            },
            { column: 'C', valueType: 'date', numberValue: 95051806 },
            { column: 'D', valueType: 'date', numberValue: 2958465.9999999 },
          ],
        },
      ],
    ]);
  });

  it('should cache formula date results without ISO date text as numbers in getRows, getRowsIterator, getCols, and the stream reader', async () => {
    // A `t="d"` cell holds only ISO text in years 1..=9999, so these
    // results are stored, and read back, as plain numbers.
    const serials = [2958466, 95051805.5, 95051806, 2958465.9999999];
    const columns = ['A', 'B', 'C', 'D'];
    const wb = new Workbook();
    serials.forEach((serial, index) => {
      wb.setCellValue('Sheet1', `${columns[index]}1`, {
        type: 'formula',
        formula: '1',
        result: { valueType: 'date', date: { type: 'date', serial, iso: null } },
      });
    });

    const formulas = serials.map((serial) => ({
      type: 'formula',
      formula: '1',
      result: { valueType: 'number', numberValue: serial },
    }));

    const rows = [
      {
        row: 1,
        cells: formulas.map((formula, index) => ({
          column: columns[index],
          valueType: 'formula',
          value: '1',
          formula,
        })),
      },
    ];

    const cols = formulas.map((formula, index) => ({
      column: columns[index],
      cells: [{ row: 1, valueType: 'formula', value: '1', formula }],
    }));

    const saved = Workbook.openBufferSync(wb.writeBufferSync());

    for (const book of [wb, saved]) {
      expect(book.getRows('Sheet1')).toStrictEqual(rows);
      expect([...book.getRowsIterator('Sheet1')]).toStrictEqual(rows);
      expect(book.getCols('Sheet1')).toStrictEqual(cols);
    }

    const batches: unknown[] = [];

    for await (const batch of await saved.openSheetReader('Sheet1')) {
      batches.push(batch);
    }

    expect(batches).toStrictEqual([rows]);
  });
});
