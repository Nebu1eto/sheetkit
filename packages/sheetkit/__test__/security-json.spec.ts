import assert from 'node:assert';
import { describe, expect, it } from 'vitest';
import { type CellValue, type DateValue, Workbook } from '../index.js';
import { parseJsonObject } from './helpers/json.js';

describe('toJSON property safety', () => {
  it('preserves special headers as own data properties', () => {
    const wb = new Workbook();
    const dateValue = { type: 'date' as const, serial: 45292, iso: '2024-01-01' };
    wb.setCellValue('Sheet1', 'A1', 45292);
    wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ numFmtId: 14 }));
    wb.setRowValues('Sheet1', 1, 'B', [
      'constructor-value',
      'prototype-value',
      'first-value',
      'last-value',
      'Unicode value',
    ]);

    const [row] = wb.toJSON('Sheet1', {
      header: ['__proto__', 'constructor', 'prototype', 'duplicate', 'duplicate', '顧客名'],
    });

    assert(row != null);

    expect(Object.getPrototypeOf(row)).toBe(Object.prototype);
    expect(Object.prototype).not.toHaveProperty('serial');
    expect(row).toEqual({
      ['__proto__']: dateValue,
      constructor: 'constructor-value',
      prototype: 'prototype-value',
      duplicate: 'last-value',
      顧客名: 'Unicode value',
    });

    for (const key of ['__proto__', 'constructor', 'prototype', 'duplicate', '顧客名']) {
      const descriptor = Object.getOwnPropertyDescriptor(row, key);
      assert(descriptor != null);
      expect(descriptor.writable).toBe(true);
      expect(descriptor.enumerable).toBe(true);
      expect(descriptor.configurable).toBe(true);
    }

    const parsed = parseJsonObject(JSON.stringify(row));
    expect(Object.getPrototypeOf(parsed)).toBe(Object.prototype);
    expect(Object.hasOwn(parsed, '__proto__')).toBe(true);
    expect(parsed).toEqual(row);
  });

  it('does not invoke the inherited __proto__ setter for caller-supplied headers', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45000, iso: '2023-03-15' });

    for (const mode of ['sparse', 'dense'] as const) {
      const [row] = workbook.toJSON('Sheet1', { mode, header: ['__proto__'] });
      assert(row != null);

      // Had the inherited setter run, the object value would have become the prototype.
      expect(Object.getPrototypeOf(row)).toBe(Object.prototype);
      expect(Object.getOwnPropertyDescriptor(row, '__proto__')).toEqual({
        value: { type: 'date', serial: 45000, iso: '2023-03-15' },
        writable: true,
        enumerable: true,
        configurable: true,
      });
    }
  });

  it('keeps prototype-named header cells as own data properties', () => {
    const workbook = new Workbook();
    workbook.setRowValues('Sheet1', 1, 'A', ['__proto__', 'constructor', 'toString', 'name']);
    workbook.setRowValues('Sheet1', 2, 'A', ['proto-value', 'ctor-value', 'string-value', 'v']);

    for (const mode of ['sparse', 'dense'] as const) {
      const [row] = workbook.toJSON('Sheet1', { mode });
      assert(row != null);
      expect(Object.getPrototypeOf(row)).toBe(Object.prototype);
      expect(Object.keys(row)).toEqual(['__proto__', 'constructor', 'toString', 'name']);

      for (const key of Object.keys(row)) {
        const descriptor = Object.getOwnPropertyDescriptor(row, key);
        assert(descriptor != null);
        expect(descriptor).toMatchObject({ writable: true, enumerable: true, configurable: true });
      }

      expect(Object.getOwnPropertyDescriptor(row, '__proto__')?.value).toBe('proto-value');
    }
  });

  it('does not invoke the inherited __proto__ setter for header cells or column letters', () => {
    const cellValue: DateValue = { type: 'date', serial: 45000, iso: '2023-03-15' };

    const dataProperty = (value: CellValue) => ({
      value,
      writable: true,
      enumerable: true,
      configurable: true,
    });

    const workbook = new Workbook();
    workbook.setRowValues('Sheet1', 1, 'A', ['__proto__', 'plain']);
    workbook.setCellValue('Sheet1', 'A2', cellValue);
    workbook.setCellValue('Sheet1', 'B2', 'second');

    for (const mode of ['sparse', 'dense'] as const) {
      const [row] = workbook.toJSON('Sheet1', { mode });
      assert(row != null);
      // Had the inherited setter run, the object value would have become the prototype.
      expect(Object.getPrototypeOf(row)).toBe(Object.prototype);
      expect(Object.getOwnPropertyDescriptor(row, '__proto__')).toEqual(dataProperty(cellValue));
      expect(Object.getOwnPropertyDescriptor(row, 'plain')).toEqual(dataProperty('second'));

      const [lettered] = workbook.toJSON('Sheet1', { mode, header: false });
      assert(lettered != null);
      expect(Object.getPrototypeOf(lettered)).toBe(Object.prototype);
      expect(Object.getOwnPropertyDescriptor(lettered, 'A')).toEqual(dataProperty('__proto__'));
      expect(Object.getOwnPropertyDescriptor(lettered, 'B')).toEqual(dataProperty('plain'));
    }
  });
});
