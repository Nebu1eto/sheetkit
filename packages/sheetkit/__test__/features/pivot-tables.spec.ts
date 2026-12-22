import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Pivot Tables', () => {
  const out = tmpFile('test-pivot.xlsx');
  afterEach(async () => cleanup(out));

  it('should add and get pivot tables', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Region');
    wb.setCellValue('Sheet1', 'C1', 'Sales');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 'East');
    wb.setCellValue('Sheet1', 'C2', 1000);
    wb.setCellValue('Sheet1', 'A3', 'Bob');
    wb.setCellValue('Sheet1', 'B3', 'West');
    wb.setCellValue('Sheet1', 'C3', 2000);

    wb.newSheet('PivotSheet');
    wb.addPivotTable({
      name: 'PivotTable1',
      sourceSheet: 'Sheet1',
      sourceRange: 'A1:C3',
      targetSheet: 'PivotSheet',
      targetCell: 'A1',
      rows: [{ name: 'Region' }],
      columns: [],
      data: [{ name: 'Sales', function: 'sum' }],
    });

    const pivots = wb.getPivotTables();
    expect(pivots.length).toBe(1);
    expect(pivots[0].name).toBe('PivotTable1');
    expect(pivots[0].sourceSheet).toBe('Sheet1');
  });

  it('should delete a pivot table', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Sales');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 100);

    wb.newSheet('PivotSheet');
    wb.addPivotTable({
      name: 'PT1',
      sourceSheet: 'Sheet1',
      sourceRange: 'A1:B2',
      targetSheet: 'PivotSheet',
      targetCell: 'A1',
      rows: [{ name: 'Name' }],
      columns: [],
      data: [{ name: 'Sales', function: 'sum' }],
    });

    expect(wb.getPivotTables().length).toBe(1);
    wb.deletePivotTable('PT1');
    expect(wb.getPivotTables().length).toBe(0);
  });

  it('should save and open with pivot tables', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Category');
    wb.setCellValue('Sheet1', 'B1', 'Amount');
    wb.setCellValue('Sheet1', 'A2', 'Food');
    wb.setCellValue('Sheet1', 'B2', 500);
    wb.setCellValue('Sheet1', 'A3', 'Transport');
    wb.setCellValue('Sheet1', 'B3', 300);

    wb.newSheet('PivotSheet');
    wb.addPivotTable({
      name: 'PT1',
      sourceSheet: 'Sheet1',
      sourceRange: 'A1:B3',
      targetSheet: 'PivotSheet',
      targetCell: 'A1',
      rows: [{ name: 'Category' }],
      columns: [],
      data: [{ name: 'Amount', function: 'sum' }],
    });

    await wb.save(out);
    const wb2 = await Workbook.open(out);
    const pivots = wb2.getPivotTables();
    expect(pivots.length).toBe(1);
    expect(pivots[0].name).toBe('PT1');
  });

  it('should throw on duplicate pivot table name', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'X');
    wb.setCellValue('Sheet1', 'B1', 'Y');
    wb.setCellValue('Sheet1', 'A2', 'a');
    wb.setCellValue('Sheet1', 'B2', 1);

    wb.newSheet('PivotSheet');
    wb.addPivotTable({
      name: 'PT1',
      sourceSheet: 'Sheet1',
      sourceRange: 'A1:B2',
      targetSheet: 'PivotSheet',
      targetCell: 'A1',
      rows: [{ name: 'X' }],
      columns: [],
      data: [{ name: 'Y', function: 'sum' }],
    });

    expect(() =>
      wb.addPivotTable({
        name: 'PT1',
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B2',
        targetSheet: 'PivotSheet',
        targetCell: 'A5',
        rows: [{ name: 'X' }],
        columns: [],
        data: [{ name: 'Y', function: 'count' }],
      }),
    ).toThrow("pivot table 'PT1' already exists");
  });

  it('should throw on unknown pivot aggregate function', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addPivotTable({
        name: 'PT1',
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B2',
        targetSheet: 'Sheet1',
        targetCell: 'D1',
        rows: [],
        columns: [],
        data: [{ name: 'Amount', function: 'unknown-fn' }],
      }),
    ).toThrow('unknown aggregate function: unknown-fn');
  });
});
