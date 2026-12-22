import { describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';

describe('Row and column operations', () => {
  it('should set and get row height', () => {
    const wb = new Workbook();
    wb.setRowHeight('Sheet1', 1, 30);
    expect(wb.getRowHeight('Sheet1', 1)).toBe(30);
  });

  it('should set and get col width', () => {
    const wb = new Workbook();
    wb.setColWidth('Sheet1', 'A', 20);
    expect(wb.getColWidth('Sheet1', 'A')).toBe(20);
  });

  it('should insert rows and shift cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'row1');
    wb.insertRows('Sheet1', 1, 2);
    expect(wb.getCellValue('Sheet1', 'A3')).toBe('row1');
  });

  it('should insert cols and shift cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'colA');
    wb.insertCols('Sheet1', 'A', 1);
    expect(wb.getCellValue('Sheet1', 'B1')).toBe('colA');
  });

  it('should duplicate a row', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.duplicateRow('Sheet1', 1);
    expect(wb.getCellValue('Sheet1', 'A2')).toBe('hello');
  });
});

describe('Row and column visibility and outline levels', () => {
  it('should get row visible default as true', () => {
    const wb = new Workbook();
    expect(wb.getRowVisible('Sheet1', 1)).toBe(true);
  });

  it('should get row visible false after hiding', () => {
    const wb = new Workbook();
    wb.setRowVisible('Sheet1', 1, false);
    expect(wb.getRowVisible('Sheet1', 1)).toBe(false);
  });

  it('should get row visible true after show', () => {
    const wb = new Workbook();
    wb.setRowVisible('Sheet1', 1, false);
    wb.setRowVisible('Sheet1', 1, true);
    expect(wb.getRowVisible('Sheet1', 1)).toBe(true);
  });

  it('should set and get row outline level', () => {
    const wb = new Workbook();
    wb.setRowOutlineLevel('Sheet1', 1, 3);
    expect(wb.getRowOutlineLevel('Sheet1', 1)).toBe(3);
  });

  it('should return 0 for default row outline level', () => {
    const wb = new Workbook();
    expect(wb.getRowOutlineLevel('Sheet1', 1)).toBe(0);
  });

  it('should get col visible default as true', () => {
    const wb = new Workbook();
    expect(wb.getColVisible('Sheet1', 'A')).toBe(true);
  });

  it('should get col visible false after hiding', () => {
    const wb = new Workbook();
    wb.setColVisible('Sheet1', 'B', false);
    expect(wb.getColVisible('Sheet1', 'B')).toBe(false);
  });

  it('should set and get col outline level', () => {
    const wb = new Workbook();
    wb.setColOutlineLevel('Sheet1', 'A', 5);
    expect(wb.getColOutlineLevel('Sheet1', 'A')).toBe(5);
  });

  it('should return 0 for default col outline level', () => {
    const wb = new Workbook();
    expect(wb.getColOutlineLevel('Sheet1', 'A')).toBe(0);
  });

  it('should reject outline level > 7 for row', () => {
    const wb = new Workbook();
    expect(() => wb.setRowOutlineLevel('Sheet1', 1, 8)).toThrow(
      'outline level 8 exceeds maximum 7',
    );
  });

  it('should reject outline level > 7 for col', () => {
    const wb = new Workbook();
    expect(() => wb.setColOutlineLevel('Sheet1', 'A', 8)).toThrow(
      'outline level 8 exceeds maximum 7',
    );
  });
});
