import assert from 'node:assert';
import { describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { isDateValue } from '../helpers/dates.js';

describe('toJSON', () => {
  it('matches getCellValue date interpretation for styled numeric cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Date');
    wb.setCellValue('Sheet1', 'A2', 45292);
    wb.setCellStyle('Sheet1', 'A2', wb.addStyle({ numFmtId: 14 }));

    const value = wb.getCellValue('Sheet1', 'A2');
    assert(isDateValue(value));
    expect(wb.toJSON('Sheet1')[0].Date).toEqual(value);
  });

  it('should convert sheet data to JSON with first row as headers', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Age', 'Active'],
      ['Alice', 30, true],
      ['Bob', 25, false],
    ]);
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual([
      { Name: 'Alice', Age: 30, Active: true },
      { Name: 'Bob', Age: 25, Active: false },
    ]);
  });

  it('should convert with custom header keys', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Alice', 30],
      ['Bob', 25],
    ]);
    const result = wb.toJSON('Sheet1', { header: ['name', 'age'] });
    expect(result).toEqual([
      { name: 'Alice', age: 30 },
      { name: 'Bob', age: 25 },
    ]);
  });

  it('should use column letters when header is false', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Alice', 30],
      ['Bob', 25],
    ]);
    const result = wb.toJSON('Sheet1', { header: false });
    expect(result).toEqual([
      { A: 'Alice', B: 30 },
      { B: 25, A: 'Bob' },
    ]);
  });

  it('should return empty array for empty sheet', () => {
    const wb = new Workbook();
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual([]);
  });

  it('should handle mixed types including null', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Key', 'Value'],
      ['number', 42],
      ['text', 'hello'],
      ['bool', true],
      ['empty', null],
    ]);
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual([
      { Key: 'number', Value: 42 },
      { Key: 'text', Value: 'hello' },
      { Key: 'bool', Value: true },
      { Key: 'empty' },
    ]);
  });

  it('should omit sparse cells missing from a row', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A', 'B', 'C'], ['only_one']]);
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual([{ A: 'only_one' }]);

    expect(
      wb.toJSON('Sheet1', {
        mode: 'dense',
        limits: { maxRows: 2, maxColumns: 3, maxCells: 6, maxOutputBytes: 1_024 },
      }),
    ).toEqual([{ A: 'only_one', B: null, C: null }]);
  });

  it('should handle single-row sheet (header only)', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['Name', 'Age']]);
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual([]);
  });
});

describe('fromJSON', () => {
  it('should write JSON objects to a sheet with auto-detected headers', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', [
      { Name: 'Alice', Age: 30 },
      { Name: 'Bob', Age: 25 },
    ]);
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('Name');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('Age');
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('Alice');
    expect(wb.getCellValue('Sheet1', 'B2')).toBe(30);
    expect(wb.getCellValue('Sheet1', 'A3')).toBe('Bob');
    expect(wb.getCellValue('Sheet1', 'B3')).toBe(25);
  });

  it('should write with custom headers', () => {
    const wb = new Workbook();
    wb.fromJSON(
      'Sheet1',
      [
        { name: 'Alice', age: 30 },
        { name: 'Bob', age: 25 },
      ],
      { header: ['name', 'age'] },
    );
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('name');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('age');
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('Alice');
  });

  it('should skip header row when header is false', () => {
    const wb = new Workbook();
    wb.fromJSON(
      'Sheet1',
      [
        { Name: 'Alice', Age: 30 },
        { Name: 'Bob', Age: 25 },
      ],
      { header: false },
    );
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('Alice');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe(30);
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('Bob');
  });

  it('should write to a custom start cell', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', [{ X: 1, Y: 2 }], { startCell: 'C3' });
    expect(wb.getCellValue('Sheet1', 'C3')).toBe('X');
    expect(wb.getCellValue('Sheet1', 'D3')).toBe('Y');
    expect(wb.getCellValue('Sheet1', 'C4')).toBe(1);
    expect(wb.getCellValue('Sheet1', 'D4')).toBe(2);
  });

  it('should handle empty data array', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', []);
    expect(wb.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  it('should handle null values in objects', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', [{ A: 'value', B: null }]);
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('value');
    expect(wb.getCellValue('Sheet1', 'B2')).toBeNull();
  });

  it('should handle missing keys in records (undefined becomes null)', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', [{ A: 1, B: 2, C: 3 }, { A: 4 }]);
    expect(wb.getCellValue('Sheet1', 'A3')).toBe(4);
    expect(wb.getCellValue('Sheet1', 'B3')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'C3')).toBeNull();
  });

  it('should roundtrip with toJSON', () => {
    const wb = new Workbook();

    const original = [
      { Name: 'Alice', Score: 95, Pass: true },
      { Name: 'Bob', Score: 80, Pass: true },
      { Name: 'Charlie', Score: 55, Pass: false },
    ];

    wb.fromJSON('Sheet1', original);
    const result = wb.toJSON('Sheet1');
    expect(result).toEqual(original);
  });

  it('should roundtrip with toJSON using header: false on both sides', () => {
    const wb = new Workbook();
    wb.fromJSON(
      'Sheet1',
      [
        { A: 'x', B: 1 },
        { A: 'y', B: 2 },
      ],
      { header: false },
    );
    const result = wb.toJSON('Sheet1', { header: false });
    expect(result).toEqual([
      { A: 'x', B: 1 },
      { A: 'y', B: 2 },
    ]);
  });

  it('should use absolute column names without a header', () => {
    const wb = new Workbook();
    wb.setSheetData(
      'Sheet1',
      [
        ['first', 1],
        ['second', 2],
      ],
      'C1',
    );

    expect(wb.toJSON('Sheet1', { header: false })).toEqual([
      { C: 'first', D: 1 },
      { C: 'second', D: 2 },
    ]);
  });

  it('should collect keys from all records, not just the first', () => {
    const wb = new Workbook();
    wb.fromJSON('Sheet1', [{ A: 1 }, { B: 2 }, { A: 3, C: 4 }]);
    expect(wb.getCellValue('Sheet1', 'A1')).toBe('A');
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('B');
    expect(wb.getCellValue('Sheet1', 'C1')).toBe('C');
    expect(wb.getCellValue('Sheet1', 'A2')).toBe(1);
    expect(wb.getCellValue('Sheet1', 'B2')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'C2')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'A3')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'B3')).toBe(2);
    expect(wb.getCellValue('Sheet1', 'C3')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'A4')).toBe(3);
    expect(wb.getCellValue('Sheet1', 'B4')).toBeNull();
    expect(wb.getCellValue('Sheet1', 'C4')).toBe(4);
  });
});
