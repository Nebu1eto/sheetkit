import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Merge Cells', () => {
  const out = tmpFile('test-merge.xlsx');
  afterEach(async () => cleanup(out));

  it('should merge and get merge cells', () => {
    const wb = new Workbook();
    wb.mergeCells('Sheet1', 'A1', 'B2');
    const merged = wb.getMergeCells('Sheet1');
    expect(merged).toEqual(['A1:B2']);
  });

  it('should merge multiple ranges', () => {
    const wb = new Workbook();
    wb.mergeCells('Sheet1', 'A1', 'B2');
    wb.mergeCells('Sheet1', 'D1', 'F3');
    const merged = wb.getMergeCells('Sheet1');
    expect(merged.length).toBe(2);
    expect(merged).toContain('A1:B2');
    expect(merged).toContain('D1:F3');
  });

  it('should detect overlapping merge ranges', () => {
    const wb = new Workbook();
    wb.mergeCells('Sheet1', 'A1', 'C3');
    expect(() => wb.mergeCells('Sheet1', 'B2', 'D4')).toThrow(
      "merge cell range 'B2:D4' overlaps with existing range 'A1:C3'",
    );
  });

  it('should unmerge a range', () => {
    const wb = new Workbook();
    wb.mergeCells('Sheet1', 'A1', 'B2');
    wb.unmergeCell('Sheet1', 'A1:B2');
    expect(wb.getMergeCells('Sheet1').length).toBe(0);
  });

  it('should throw when unmerging non-existent range', () => {
    const wb = new Workbook();
    expect(() => wb.unmergeCell('Sheet1', 'A1:B2')).toThrow("merge cell range 'A1:B2' not found");
  });

  it('should return empty array for no merge cells', () => {
    const wb = new Workbook();
    expect(wb.getMergeCells('Sheet1')).toEqual([]);
  });

  it('should roundtrip merge cells through save/open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Merged');
    wb.mergeCells('Sheet1', 'A1', 'C3');
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const merged = wb2.getMergeCells('Sheet1');
    expect(merged).toEqual(['A1:C3']);
  });
});
