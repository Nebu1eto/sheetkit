import { execFileSync } from 'node:child_process';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Cell styles', () => {
  it('should add a style with font and apply to cell', () => {
    const wb = new Workbook();

    const styleId = wb.addStyle({
      font: { bold: true, size: 14, color: '#FF0000' },
    });

    expect(styleId).toBeGreaterThanOrEqual(0);
    wb.setCellStyle('Sheet1', 'A1', styleId);
    expect(wb.getCellStyle('Sheet1', 'A1')).toBe(styleId);
  });

  it('should add a style with fill', () => {
    const wb = new Workbook();

    const styleId = wb.addStyle({
      fill: { pattern: 'solid', fgColor: '#FFFF00' },
    });

    expect(styleId).toBeGreaterThanOrEqual(0);
  });

  it('should add a style with border', () => {
    const wb = new Workbook();

    const styleId = wb.addStyle({
      border: {
        left: { style: 'thin', color: '#000000' },
        right: { style: 'thin', color: '#000000' },
      },
    });

    expect(styleId).toBeGreaterThanOrEqual(0);
  });

  it('should add a style with alignment', () => {
    const wb = new Workbook();

    const styleId = wb.addStyle({
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
    });

    expect(styleId).toBeGreaterThanOrEqual(0);
  });

  it('should add a style with number format', () => {
    const wb = new Workbook();
    const sid1 = wb.addStyle({ numFmtId: 2 });
    const sid2 = wb.addStyle({ customNumFmt: '0.00%' });
    expect(sid1).toBeGreaterThanOrEqual(0);
    expect(sid2).toBeGreaterThanOrEqual(0);
  });
});

describe('Row and column styles', () => {
  it('should set and get row style', () => {
    const wb = new Workbook();
    const styleId = wb.addStyle({ font: { bold: true } });
    wb.setRowStyle('Sheet1', 1, styleId);
    expect(wb.getRowStyle('Sheet1', 1)).toBe(styleId);
  });

  it('should return 0 for default row style', () => {
    const wb = new Workbook();
    expect(wb.getRowStyle('Sheet1', 1)).toBe(0);
  });

  it('should apply row style to existing cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    const styleId = wb.addStyle({ font: { bold: true } });
    wb.setRowStyle('Sheet1', 1, styleId);
    // Cells in the row should now have this style
    expect(wb.getCellStyle('Sheet1', 'A1')).toBe(styleId);
    expect(wb.getCellStyle('Sheet1', 'B1')).toBe(styleId);
  });

  it('should reject invalid row style ID', () => {
    const wb = new Workbook();
    expect(() => wb.setRowStyle('Sheet1', 1, 999)).toThrow('style not found: 999');
  });

  it('should set and get col style', () => {
    const wb = new Workbook();
    const styleId = wb.addStyle({ font: { italic: true } });
    wb.setColStyle('Sheet1', 'A', styleId);
    expect(wb.getColStyle('Sheet1', 'A')).toBe(styleId);
  });

  it('should return 0 for default col style', () => {
    const wb = new Workbook();
    expect(wb.getColStyle('Sheet1', 'A')).toBe(0);
  });

  it('should reject invalid col style ID', () => {
    const wb = new Workbook();
    expect(() => wb.setColStyle('Sheet1', 'A', 999)).toThrow('style not found: 999');
  });
});

describe('Style normalization', () => {
  const out = tmpFile('test-style-normalization.xlsx');
  afterEach(async () => cleanup(out));

  it('should normalize RGB colors and omit none border sides', async () => {
    const wb = new Workbook();

    const styleId = wb.addStyle({
      font: { color: '#a1b2c3' },
      fill: { pattern: 'solid', fgColor: '80d4e5f6' },
      border: { left: { style: 'none', color: '#ff0000' } },
    });

    wb.setCellValue('Sheet1', 'A1', 'styled');
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const stylesXml = execFileSync('unzip', ['-p', out, 'xl/styles.xml'], { encoding: 'utf8' });
    expect(stylesXml).toContain('FFA1B2C3');
    expect(stylesXml).toContain('80D4E5F6');
    expect(stylesXml).not.toContain('style="none"');
    expect(stylesXml).not.toContain('FFFF0000');
  });
});

describe('Theme Colors', () => {
  it('should return default theme colors by index', () => {
    const wb = new Workbook();
    expect(wb.getThemeColor(0, null)).toBe('FFFFFFFF');
    expect(wb.getThemeColor(1, null)).toBe('FF000000');
    expect(wb.getThemeColor(4, null)).toBe('FF4472C4');
    expect(wb.getThemeColor(11, null)).toBe('FF954F72');
  });

  it('should return null for out-of-range index', () => {
    const wb = new Workbook();
    expect(wb.getThemeColor(99, null)).toBeNull();
  });

  it('should apply tint to theme colors', () => {
    const wb = new Workbook();
    expect(wb.getThemeColor(1, 0.5)).toBe('FF808080');
  });

  it('should return base color with zero tint', () => {
    const wb = new Workbook();
    expect(wb.getThemeColor(4, 0.0)).toBe('FF4472C4');
  });
});
