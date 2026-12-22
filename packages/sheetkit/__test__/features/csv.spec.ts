import assert from 'node:assert';
import { describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { isDateValue } from '../helpers/dates.js';

describe('toCSV', () => {
  it('matches getCellValue date interpretation for styled numeric cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 45292);
    wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ numFmtId: 14 }));

    const value = wb.getCellValue('Sheet1', 'A1');
    assert(isDateValue(value));
    expect(wb.toCSV('Sheet1')).toBe(value.iso);
  });

  it('should convert sheet data to CSV', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Age'],
      ['Alice', 30],
      ['Bob', 25],
    ]);
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe('Name,Age\nAlice,30\nBob,25');
  });

  it('should escape values containing delimiter', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Notes'],
      ['Alice', 'likes cats, dogs'],
    ]);
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe('Name,Notes\nAlice,"likes cats, dogs"');
  });

  it('should escape values containing quotes', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Quote'],
      ['Alice', 'She said "hello"'],
    ]);
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe('Name,Quote\nAlice,"She said ""hello"""');
  });

  it('should escape values containing newlines', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Bio'],
      ['Alice', 'Line 1\nLine 2'],
    ]);
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe('Name,Bio\nAlice,"Line 1\nLine 2"');
  });

  it('should use custom delimiter and line ending', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Age'],
      ['Alice', 30],
    ]);
    const csv = wb.toCSV('Sheet1', { delimiter: ';', lineEnding: '\r\n' });
    expect(csv).toBe('Name;Age\r\nAlice;30');
  });

  it('should return empty string for empty sheet', () => {
    const wb = new Workbook();
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe('');
  });

  it('should keep null cell positions in sparse and dense mode', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [[true, false, null, 0]]);
    expect(wb.toCSV('Sheet1')).toBe('true,false,,0');
    expect(
      wb.toCSV('Sheet1', {
        mode: 'dense',
        limits: { maxRows: 1, maxColumns: 4, maxCells: 4, maxOutputBytes: 1_024 },
      }),
    ).toBe('true,false,,0');
  });

  it('should escape custom quote character', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [["it's a test", 'normal']]);
    const csv = wb.toCSV('Sheet1', { quote: "'" });
    expect(csv).toBe("'it''s a test',normal");
  });

  it('should escape formula-like values by default', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['=cmd|calc', '+1', '-1', '@SUM(A1)', 'safe']]);
    const csv = wb.toCSV('Sheet1');
    expect(csv).toBe("'=cmd|calc,'+1,'-1,'@SUM(A1),safe");
  });

  it('should preserve formulas only with raw-exchange policy', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['=SUM(A1)']]);
    const csv = wb.toCSV('Sheet1', { formulaPolicy: 'raw-exchange' });
    expect(csv).toBe('=SUM(A1)');
  });

  it('should keep absolute column offsets in sparse and dense mode', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['=SUM(A1)', 'value']], 'C1');

    expect(wb.toCSV('Sheet1')).toBe(",,'=SUM(A1),value");
    expect(
      wb.toCSV('Sheet1', {
        mode: 'dense',
        limits: { maxRows: 1, maxColumns: 2, maxCells: 2, maxOutputBytes: 1_024 },
      }),
    ).toBe(",,'=SUM(A1),value");
  });
});
