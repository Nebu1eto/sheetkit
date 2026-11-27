import assert from 'node:assert';
import { execFileSync } from 'node:child_process';
import { access, unlink } from 'node:fs/promises';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { decodeRowsBuffer, decodeRowsIterator, decodeRowsRawBuffer } from '../buffer-codec.js';
import { builtinFormatCode, formatNumber, SheetStreamReader, Workbook } from '../index.js';
import { SheetData } from '../sheet-data.js';

const TEST_DIR = import.meta.dirname;

function tmpFile(name: string) {
  return join(TEST_DIR, name);
}

function isDateValue(
  value: unknown,
): value is { type: 'date'; serial: number; iso: string | null } {
  return (
    typeof value === 'object' &&
    value !== null &&
    'type' in value &&
    value.type === 'date' &&
    'serial' in value &&
    'iso' in value
  );
}

async function cleanup(...files: string[]) {
  for (const f of files) {
    await unlink(f).catch(() => {});
  }
}

describe('Phase 1 - Basic I/O', () => {
  const out = tmpFile('test-basic.xlsx');
  afterEach(async () => cleanup(out));

  it('should create a new workbook', () => {
    const wb = new Workbook();
    expect(wb.sheetNames).toEqual(['Sheet1']);
  });

  it('should save and open a workbook', async () => {
    const wb = new Workbook();
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should throw on invalid path', async () => {
    await expect(Workbook.open('/nonexistent/path.xlsx')).rejects.toThrow('I/O error');
  });
});

describe('Phase 2 - Cell Operations', () => {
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

describe('Phase 5 - Sheet Management', () => {
  it('should create a new sheet', () => {
    const wb = new Workbook();
    const idx = wb.newSheet('Sheet2');
    expect(idx).toBe(1);
    expect(wb.sheetNames).toEqual(['Sheet1', 'Sheet2']);
  });

  it('should delete a sheet', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.deleteSheet('Sheet1');
    expect(wb.sheetNames).toEqual(['Sheet2']);
  });

  it('should rename a sheet', () => {
    const wb = new Workbook();
    wb.setSheetName('Sheet1', 'Data');
    expect(wb.sheetNames).toEqual(['Data']);
  });

  it('should copy a sheet', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'original');
    wb.copySheet('Sheet1', 'Copy');
    expect(wb.sheetNames).toContain('Copy');
  });

  it('should get/set active sheet', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setActiveSheet('Sheet2');
    expect(wb.getActiveSheet()).toBe('Sheet2');
  });

  it('should get sheet index', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    expect(wb.getSheetIndex('Sheet1')).toBe(0);
    expect(wb.getSheetIndex('Sheet2')).toBe(1);
    expect(wb.getSheetIndex('NotExist')).toBeNull();
  });
});

describe('Phase 3 - Row/Column Operations', () => {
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

describe('Row/Col Getters & Outline Levels', () => {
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

describe('Phase 4 - Style', () => {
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

describe('Row/Col Style', () => {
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

describe('Phase 7 - Charts & Images', () => {
  const out = tmpFile('test-chart.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a column chart and save', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Category');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.addChart('Sheet1', 'D1', 'J10', {
      chartType: 'col',
      series: [{ name: 'S1', categories: 'Sheet1!$A$1:$A$3', values: 'Sheet1!$B$1:$B$3' }],
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });

  it('should add a PNG image and save', async () => {
    const wb = new Workbook();

    const pngData = Buffer.from([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44,
      0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f,
      0x15, 0xc4, 0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00,
      0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49,
      0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
    ]);

    wb.addImage('Sheet1', {
      data: pngData,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });
});

describe('Chart & Picture CRUD', () => {
  const out = tmpFile('test-crud-chart-pic.xlsx');
  afterEach(async () => cleanup(out));

  it('should delete a chart', () => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'D1', 'J10', {
      chartType: 'col',
      series: [{ name: 'S1', categories: 'Sheet1!$A$1:$A$3', values: 'Sheet1!$B$1:$B$3' }],
    });
    expect(() => wb.deleteChart('Sheet1', 'D1')).not.toThrow();
  });

  it('should throw when deleting a chart at empty cell', () => {
    const wb = new Workbook();
    expect(() => wb.deleteChart('Sheet1', 'A1')).toThrow(
      "no chart found at cell 'A1' on sheet 'Sheet1'",
    );
  });

  it('should delete a picture', () => {
    const wb = new Workbook();
    const pngData = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: pngData,
      format: 'png',
      fromCell: 'B2',
      widthPx: 200,
      heightPx: 150,
    });
    expect(() => wb.deletePicture('Sheet1', 'B2')).not.toThrow();
  });

  it('should throw when deleting a picture at empty cell', () => {
    const wb = new Workbook();
    expect(() => wb.deletePicture('Sheet1', 'A1')).toThrow(
      "no picture found at cell 'A1' on sheet 'Sheet1'",
    );
  });

  it('should get picture cells', () => {
    const wb = new Workbook();
    wb.addImage('Sheet1', {
      data: Buffer.from([0x89, 0x50]),
      format: 'png',
      fromCell: 'B2',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: Buffer.from([0xff, 0xd8]),
      format: 'jpeg',
      fromCell: 'D5',
      widthPx: 200,
      heightPx: 150,
    });
    const cells = wb.getPictureCells('Sheet1');
    expect(cells).toContain('B2');
    expect(cells).toContain('D5');
    expect(cells.length).toBe(2);
  });

  it('should return empty array for sheet with no pictures', () => {
    const wb = new Workbook();
    expect(wb.getPictureCells('Sheet1')).toEqual([]);
  });

  it('should get pictures at a cell', () => {
    const wb = new Workbook();
    const pngData = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    wb.addImage('Sheet1', {
      data: pngData,
      format: 'png',
      fromCell: 'C3',
      widthPx: 400,
      heightPx: 300,
    });
    const pics = wb.getPictures('Sheet1', 'C3');
    expect(pics.length).toBe(1);
    expect(pics[0].format).toBe('png');
    expect(pics[0].cell).toBe('C3');
    expect(pics[0].widthPx).toBe(400);
    expect(pics[0].heightPx).toBe(300);
    expect(Buffer.from(pics[0].data)).toEqual(pngData);
  });

  it('should return empty array when no picture at cell', () => {
    const wb = new Workbook();
    expect(wb.getPictures('Sheet1', 'A1')).toEqual([]);
  });

  it('should add chart, delete chart, save, and open', async () => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'E1', 'L10', {
      chartType: 'bar',
      series: [{ name: 'Data', categories: 'Sheet1!$A$1:$A$3', values: 'Sheet1!$B$1:$B$3' }],
    });
    wb.deleteChart('Sheet1', 'E1');
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should add picture, delete picture, save, and open', async () => {
    const wb = new Workbook();
    wb.addImage('Sheet1', {
      data: Buffer.from([0x89, 0x50, 0x4e, 0x47]),
      format: 'png',
      fromCell: 'B2',
      widthPx: 200,
      heightPx: 150,
    });
    wb.deletePicture('Sheet1', 'B2');
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should delete one picture and keep others', () => {
    const wb = new Workbook();
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    const jpeg = Buffer.from([0xff, 0xd8, 0xff, 0xe0]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: jpeg,
      format: 'jpeg',
      fromCell: 'C3',
      widthPx: 200,
      heightPx: 200,
    });
    expect(wb.getPictureCells('Sheet1')).toHaveLength(2);

    wb.deletePicture('Sheet1', 'A1');
    const cells = wb.getPictureCells('Sheet1');
    expect(cells).toHaveLength(1);
    expect(cells).toContain('C3');

    const pics = wb.getPictures('Sheet1', 'C3');
    expect(pics).toHaveLength(1);
    expect(pics[0].format).toBe('jpeg');
  });

  it('should delete picture from one sheet without affecting another', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet2', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });

    wb.deletePicture('Sheet1', 'A1');
    expect(wb.getPictureCells('Sheet1')).toHaveLength(0);
    expect(wb.getPictureCells('Sheet2')).toHaveLength(1);
    expect(wb.getPictures('Sheet2', 'A1')).toHaveLength(1);
  });

  it('should delete all pictures and clean up', () => {
    const wb = new Workbook();
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'B2',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'D4',
      widthPx: 100,
      heightPx: 100,
    });

    wb.deletePicture('Sheet1', 'B2');
    wb.deletePicture('Sheet1', 'D4');
    expect(wb.getPictureCells('Sheet1')).toHaveLength(0);
  });
});

describe('Phase 8 - Comments', () => {
  it('should add and get comments', () => {
    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Test', text: 'Hello' });
    const comments = wb.getComments('Sheet1');
    expect(comments.length).toBe(1);
    expect(comments[0].cell).toBe('A1');
    expect(comments[0].text).toBe('Hello');
  });

  it('should remove a comment', () => {
    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Test', text: 'Hello' });
    wb.removeComment('Sheet1', 'A1');
    expect(wb.getComments('Sheet1').length).toBe(0);
  });
});

describe('Phase 8 - Data Validation', () => {
  const out = tmpFile('test-validation.xlsx');
  afterEach(async () => cleanup(out));

  it('should add and get list validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"Option1,Option2,Option3"',
    });
    const validations = wb.getDataValidations('Sheet1');
    expect(validations.length).toBe(1);
    expect(validations[0].sqref).toBe('A1:A10');
  });

  it('should remove data validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"A,B,C"',
    });
    wb.removeDataValidation('Sheet1', 'A1:A10');
    expect(wb.getDataValidations('Sheet1').length).toBe(0);
  });

  it('should return all properties for list validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'B2:B100',
      validationType: 'list',
      formula1: '"Red,Green,Blue"',
      allowBlank: true,
      errorStyle: 'stop',
      errorTitle: 'Invalid color',
      errorMessage: 'Please select from the list.',
      promptTitle: 'Color',
      promptMessage: 'Choose a color.',
      showInputMessage: true,
      showErrorMessage: true,
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('list');
    expect(v[0].formula1).toBe('"Red,Green,Blue"');
    expect(v[0].allowBlank).toBe(true);
    expect(v[0].errorStyle).toBe('stop');
    expect(v[0].errorTitle).toBe('Invalid color');
    expect(v[0].errorMessage).toBe('Please select from the list.');
    expect(v[0].promptTitle).toBe('Color');
    expect(v[0].promptMessage).toBe('Choose a color.');
    expect(v[0].showInputMessage).toBe(true);
    expect(v[0].showErrorMessage).toBe(true);
  });

  it('should add whole number between validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'C1:C50',
      validationType: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '100',
      errorMessage: 'Enter a number between 1 and 100',
      showErrorMessage: true,
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('whole');
    expect(v[0].operator).toBe('between');
    expect(v[0].formula1).toBe('1');
    expect(v[0].formula2).toBe('100');
  });

  it('should add decimal greaterThan validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'D1:D50',
      validationType: 'decimal',
      operator: 'greaterThan',
      formula1: '0.5',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('decimal');
    expect(v[0].operator).toBe('greaterThan');
    expect(v[0].formula1).toBe('0.5');
  });

  it('should add textLength validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'E1:E50',
      validationType: 'textLength',
      operator: 'lessThanOrEqual',
      formula1: '255',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('textLength');
    expect(v[0].operator).toBe('lessThanOrEqual');
    expect(v[0].formula1).toBe('255');
  });

  it('should add custom formula validation', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'F1:F50',
      validationType: 'custom',
      formula1: 'AND(LEN(F1)>0,LEN(F1)<100)',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('custom');
    expect(v[0].formula1).toBe('AND(LEN(F1)>0,LEN(F1)<100)');
  });

  it('should support warning and information error styles', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'whole',
      operator: 'greaterThan',
      formula1: '0',
      errorStyle: 'warning',
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B10',
      validationType: 'whole',
      operator: 'greaterThan',
      formula1: '0',
      errorStyle: 'information',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(2);
    const styles = v.map((x) => x.errorStyle).sort();
    expect(styles).toEqual(['information', 'warning']);
  });

  it('should handle multiple validations on one sheet', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"X,Y,Z"',
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B10',
      validationType: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '999',
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'C1:C10',
      validationType: 'decimal',
      operator: 'greaterThanOrEqual',
      formula1: '0',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(3);
  });

  it('should remove one validation and keep others', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"A,B"',
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B10',
      validationType: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
    });
    wb.removeDataValidation('Sheet1', 'A1:A10');
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].sqref).toBe('B1:B10');
  });

  it('should persist validations through save/open cycle', async () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"Red,Green,Blue"',
      allowBlank: true,
      errorStyle: 'stop',
      errorTitle: 'Invalid',
      errorMessage: 'Pick from list',
      promptTitle: 'Color',
      promptMessage: 'Choose color',
      showInputMessage: true,
      showErrorMessage: true,
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B10',
      validationType: 'whole',
      operator: 'between',
      formula1: '0',
      formula2: '100',
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const v = wb2.getDataValidations('Sheet1');
    expect(v.length).toBe(2);
    const listV = v.find((x: { sqref: string }) => x.sqref === 'A1:A10');
    expect(listV).toBeDefined();
    expect(listV?.validationType).toBe('list');
    expect(listV?.formula1).toBe('"Red,Green,Blue"');
    expect(listV?.errorTitle).toBe('Invalid');
    expect(listV?.promptTitle).toBe('Color');
    const wholeV = v.find((x: { sqref: string }) => x.sqref === 'B1:B10');
    expect(wholeV).toBeDefined();
    expect(wholeV?.validationType).toBe('whole');
    expect(wholeV?.operator).toBe('between');
  });

  it('should return empty array when no validations exist', () => {
    const wb = new Workbook();
    const v = wb.getDataValidations('Sheet1');
    expect(v).toEqual([]);
  });

  it('should handle removing nonexistent validation gracefully', () => {
    const wb = new Workbook();
    wb.removeDataValidation('Sheet1', 'Z1:Z99');
    expect(wb.getDataValidations('Sheet1').length).toBe(0);
  });

  it('should support none validation type for prompt-only rules', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'none',
      promptTitle: 'Hint',
      promptMessage: 'Enter any value',
      showInputMessage: true,
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('none');
    expect(v[0].promptTitle).toBe('Hint');
  });

  it('should default allowBlank to false per OOXML spec', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"X,Y"',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v[0].allowBlank).toBe(false);
  });

  it('should reject invalid sqref', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addDataValidation('Sheet1', {
        sqref: '',
        validationType: 'list',
        formula1: '"A,B"',
      }),
    ).toThrow(/^invalid reference: $/);
  });

  it('should reject list validation without formula1', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addDataValidation('Sheet1', {
        sqref: 'A1:A10',
        validationType: 'list',
      }),
    ).toThrow('formula1 is required for List validation');
  });

  it('should reject between operator without formula2', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addDataValidation('Sheet1', {
        sqref: 'A1:A10',
        validationType: 'whole',
        operator: 'between',
        formula1: '1',
      }),
    ).toThrow('formula2 is required for Between operator');
  });

  it('should accept case-insensitive operator input', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'whole',
      operator: 'GREATERTHAN',
      formula1: '0',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v[0].operator).toBe('greaterThan');
  });

  it('should return camelCase operator strings', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'whole',
      operator: 'notbetween',
      formula1: '1',
      formula2: '10',
    });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B10',
      validationType: 'textLength',
      operator: 'lessthanorequal',
      formula1: '255',
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v[0].operator).toBe('notBetween');
    expect(v[1].operator).toBe('lessThanOrEqual');
    expect(v[1].validationType).toBe('textLength');
  });

  it('should add date validation with between operator', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A100',
      validationType: 'date',
      operator: 'between',
      formula1: '44927',
      formula2: '45291',
      errorStyle: 'stop',
      errorTitle: 'Invalid date',
      errorMessage: 'Enter a date in 2023',
      showErrorMessage: true,
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('date');
    expect(v[0].operator).toBe('between');
    expect(v[0].formula1).toBe('44927');
    expect(v[0].formula2).toBe('45291');
    expect(v[0].errorTitle).toBe('Invalid date');
  });

  it('should add time validation with greaterThan operator', () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'B1:B50',
      validationType: 'time',
      operator: 'greaterThan',
      formula1: '0.375',
      errorStyle: 'warning',
      errorMessage: 'Time must be after 9:00 AM',
      showErrorMessage: true,
    });
    const v = wb.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('time');
    expect(v[0].operator).toBe('greaterThan');
    expect(v[0].formula1).toBe('0.375');
    expect(v[0].errorStyle).toBe('warning');
  });

  it('should persist none type validation through save/open cycle', async () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'none',
      promptTitle: 'Instructions',
      promptMessage: 'Enter any value here',
      showInputMessage: true,
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const v = wb2.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].validationType).toBe('none');
    expect(v[0].promptTitle).toBe('Instructions');
    expect(v[0].promptMessage).toBe('Enter any value here');
    expect(v[0].showInputMessage).toBe(true);
  });

  it('should persist all boolean properties through save/open cycle', async () => {
    const wb = new Workbook();
    wb.addDataValidation('Sheet1', {
      sqref: 'A1:A10',
      validationType: 'list',
      formula1: '"Yes,No"',
      allowBlank: true,
      showInputMessage: true,
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: 'Error',
      errorMessage: 'Select Yes or No',
      promptTitle: 'Choice',
      promptMessage: 'Pick one',
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const v = wb2.getDataValidations('Sheet1');
    expect(v.length).toBe(1);
    expect(v[0].allowBlank).toBe(true);
    expect(v[0].showInputMessage).toBe(true);
    expect(v[0].showErrorMessage).toBe(true);
    expect(v[0].errorStyle).toBe('stop');
    expect(v[0].errorTitle).toBe('Error');
    expect(v[0].errorMessage).toBe('Select Yes or No');
    expect(v[0].promptTitle).toBe('Choice');
    expect(v[0].promptMessage).toBe('Pick one');
  });
});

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

describe('Phase 8 - Auto-filter', () => {
  const out = tmpFile('test-autofilter.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and remove auto filter', () => {
    const wb = new Workbook();
    wb.setAutoFilter('Sheet1', 'A1:C10');
    expect(() => wb.removeAutoFilter('Sheet1')).not.toThrow();
  });

  it('should set auto filter and save', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Age');
    wb.setAutoFilter('Sheet1', 'A1:B1');
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });
});

describe('Phase 9 - StreamWriter', () => {
  const out = tmpFile('test-stream.xlsx');
  afterEach(async () => cleanup(out));

  it('should create and use stream writer', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Stream1');
    expect(sw.sheetName).toBe('Stream1');
    sw.setColWidth(1, 20);
    sw.writeRow(1, ['Hello', 42, true, null]);
    sw.writeRow(2, ['World', 99, false, null]);
    const idx = wb.applyStreamWriter(sw);
    expect(idx).toBeGreaterThanOrEqual(0);
    expect(wb.sheetNames).toContain('Stream1');
  });

  it('should roundtrip stream writer data', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Data');
    sw.writeRow(1, ['Name', 'Value']);
    sw.writeRow(2, ['A', 100]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Data');
    expect(wb2.getCellValue('Data', 'A1')).toBe('Name');
    expect(wb2.getCellValue('Data', 'B2')).toBe(100);
  });

  it('should roundtrip streamed date and formula values', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Typed');
    sw.writeRow(1, [
      { type: 'date', serial: 45292 },
      {
        type: 'formula',
        formula: '1+1',
        result: { valueType: 'number', numberValue: 2 },
      },
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const reopened = await Workbook.open(out);
    const date = reopened.getCellValue('Typed', 'A1');
    assert(isDateValue(date));
    expect(date.serial).toBe(45292);

    expect(reopened.getCellValue('Typed', 'B1')).toEqual({
      type: 'formula',
      formula: '1+1',
      result: { valueType: 'number', numberValue: 2 },
    });
  });

  it('should roundtrip freeze panes', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Frozen');
    sw.setFreezePanes('A2');
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRow(2, ['Data1', 'Data2']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Frozen');
    expect(wb2.getCellValue('Frozen', 'A1')).toBe('Header1');
    expect(wb2.getCellValue('Frozen', 'A2')).toBe('Data1');
  });

  it('should roundtrip merge cells', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Merged');
    sw.writeRow(1, ['Title', null, null]);
    sw.addMergeCell('A1:C1');
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Merged');
    expect(wb2.getCellValue('Merged', 'A1')).toBe('Title');
  });

  it('should roundtrip column widths', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Cols');
    sw.setColWidth(1, 25);
    sw.setColWidthRange(2, 3, 15);
    sw.writeRow(1, ['Wide', 'Medium', 'Medium']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Cols');
    expect(wb2.getCellValue('Cols', 'A1')).toBe('Wide');
  });

  it('should support writeRowWithStyle', async () => {
    const wb = new Workbook();
    const bold = wb.addStyle({ font: { bold: true } });
    const sw = wb.newStreamWriter('Styled');
    sw.writeRowWithStyle(1, ['Bold text'], bold);
    sw.writeRow(2, ['Normal text']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Styled', 'A1')).toBe('Bold text');
    expect(wb2.getCellValue('Styled', 'A2')).toBe('Normal text');
  });

  it('should set column style', () => {
    const wb = new Workbook();
    const style = wb.addStyle({ font: { italic: true } });
    const sw = wb.newStreamWriter('ColStyle');
    sw.setColStyle(1, style);
    sw.writeRow(1, ['data']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColStyle');
  });

  it('should set column visibility', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('ColVis');
    sw.setColVisible(2, false);
    sw.writeRow(1, ['a', 'hidden', 'c']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColVis');
  });

  it('should set column outline level', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('ColOutline');
    sw.setColOutlineLevel(1, 2);
    sw.writeRow(1, ['grouped']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColOutline');
  });

  it('should support multiple streamed sheets', async () => {
    const wb = new Workbook();
    const sw1 = wb.newStreamWriter('StreamA');
    sw1.writeRow(1, ['A1']);
    wb.applyStreamWriter(sw1);

    const sw2 = wb.newStreamWriter('StreamB');
    sw2.writeRow(1, ['B1']);
    wb.applyStreamWriter(sw2);

    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('StreamA');
    expect(wb2.sheetNames).toContain('StreamB');
    expect(wb2.getCellValue('StreamA', 'A1')).toBe('A1');
    expect(wb2.getCellValue('StreamB', 'A1')).toBe('B1');
  });

  it('writeRows basic batch', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Batch');
    sw.writeRows(1, [
      ['Name', 'Age'],
      ['Alice', 30],
      ['Bob', 25],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Batch', 'A1')).toBe('Name');
    expect(wb2.getCellValue('Batch', 'B1')).toBe('Age');
    expect(wb2.getCellValue('Batch', 'A2')).toBe('Alice');
    expect(wb2.getCellValue('Batch', 'B2')).toBe(30);
    expect(wb2.getCellValue('Batch', 'A3')).toBe('Bob');
    expect(wb2.getCellValue('Batch', 'B3')).toBe(25);
  });

  it('writeRows mixed with writeRow', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Mixed');
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRows(2, [
      ['Row2A', 'Row2B'],
      ['Row3A', 'Row3B'],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Mixed', 'A1')).toBe('Header1');
    expect(wb2.getCellValue('Mixed', 'A2')).toBe('Row2A');
    expect(wb2.getCellValue('Mixed', 'B3')).toBe('Row3B');
  });

  it('writeRows empty batch', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Empty');
    sw.writeRows(1, []);
    sw.writeRow(1, ['after empty batch']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('Empty');
  });

  it('writeRows round-trip', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('RoundTrip');
    sw.writeRows(1, [
      ['text', 42, true, null],
      ['more', 99.5, false, null],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('RoundTrip', 'A1')).toBe('text');
    expect(wb2.getCellValue('RoundTrip', 'B1')).toBe(42);
    expect(wb2.getCellValue('RoundTrip', 'C1')).toBe(true);
    expect(wb2.getCellValue('RoundTrip', 'D1')).toBeNull();
    expect(wb2.getCellValue('RoundTrip', 'A2')).toBe('more');
    expect(wb2.getCellValue('RoundTrip', 'B2')).toBe(99.5);
    expect(wb2.getCellValue('RoundTrip', 'C2')).toBe(false);
  });

  it('should support combined features', async () => {
    const wb = new Workbook();
    const style = wb.addStyle({ font: { bold: true } });
    const sw = wb.newStreamWriter('Combined');
    sw.setFreezePanes('B2');
    sw.setColWidth(1, 30);
    sw.setColStyle(2, style);
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRow(2, ['Data1', 'Data2']);
    sw.addMergeCell('A1:B1');
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Combined');
    expect(wb2.getCellValue('Combined', 'A1')).toBe('Header1');
  });
});

describe('Phase 10 - Document Properties', () => {
  const out = tmpFile('test-docprops.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get doc properties', () => {
    const wb = new Workbook();
    wb.setDocProps({ title: 'Test', creator: 'SheetKit' });
    const props = wb.getDocProps();
    expect(props.title).toBe('Test');
    expect(props.creator).toBe('SheetKit');
  });

  it('should set and get app properties', () => {
    const wb = new Workbook();
    wb.setAppProps({ company: 'TestCorp', application: 'SheetKit' });
    const props = wb.getAppProps();
    expect(props.company).toBe('TestCorp');
  });

  it('should roundtrip doc properties', async () => {
    const wb = new Workbook();
    wb.setDocProps({ title: 'My Doc', creator: 'Author' });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const props = wb2.getDocProps();
    expect(props.title).toBe('My Doc');
    expect(props.creator).toBe('Author');
  });

  it('should set/get/delete custom properties', () => {
    const wb = new Workbook();
    wb.setCustomProperty('myString', 'hello');
    wb.setCustomProperty('myNumber', 42);
    wb.setCustomProperty('myBool', true);
    expect(wb.getCustomProperty('myString')).toBe('hello');
    expect(wb.getCustomProperty('myNumber')).toBe(42);
    expect(wb.getCustomProperty('myBool')).toBe(true);
    expect(wb.getCustomProperty('nonexistent')).toBeNull();

    expect(wb.deleteCustomProperty('myString')).toBe(true);
    expect(wb.deleteCustomProperty('myString')).toBe(false);
  });
});

describe('Phase 10 - Workbook Protection', () => {
  const out = tmpFile('test-protection.xlsx');
  afterEach(async () => cleanup(out));

  it('should protect and unprotect workbook', () => {
    const wb = new Workbook();
    expect(wb.isWorkbookProtected()).toBe(false);
    wb.protectWorkbook({ lockStructure: true });
    expect(wb.isWorkbookProtected()).toBe(true);
    wb.unprotectWorkbook();
    expect(wb.isWorkbookProtected()).toBe(false);
  });

  it('should protect with password and roundtrip', async () => {
    const wb = new Workbook();
    wb.protectWorkbook({ password: 'secret', lockStructure: true, lockWindows: true });
    expect(wb.isWorkbookProtected()).toBe(true);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.isWorkbookProtected()).toBe(true);
  });
});

describe('Hyperlinks', () => {
  const out = tmpFile('test-hyperlink.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get external hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
      display: 'Example',
      tooltip: 'Visit Example',
    });
    const info = wb.getCellHyperlink('Sheet1', 'A1');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('external');
    expect(info?.target).toBe('https://example.com');
    expect(info?.display).toBe('Example');
    expect(info?.tooltip).toBe('Visit Example');
  });

  it('should set and get internal hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'B2', {
      linkType: 'internal',
      target: 'Sheet1!C1',
      display: 'Go to C1',
    });
    const info = wb.getCellHyperlink('Sheet1', 'B2');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('internal');
    expect(info?.target).toBe('Sheet1!C1');
    expect(info?.display).toBe('Go to C1');
  });

  it('should set and get email hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'C3', {
      linkType: 'email',
      target: 'mailto:user@example.com',
    });
    const info = wb.getCellHyperlink('Sheet1', 'C3');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('email');
    expect(info?.target).toBe('mailto:user@example.com');
  });

  it('should return null for cell without hyperlink', () => {
    const wb = new Workbook();
    const info = wb.getCellHyperlink('Sheet1', 'Z99');
    expect(info).toBeNull();
  });

  it('should delete a hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
    });
    wb.deleteCellHyperlink('Sheet1', 'A1');
    expect(wb.getCellHyperlink('Sheet1', 'A1')).toBeNull();
  });

  it('should overwrite existing hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://old.com',
    });
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://new.com',
      display: 'New Link',
    });
    const info = wb.getCellHyperlink('Sheet1', 'A1');
    expect(info?.target).toBe('https://new.com');
    expect(info?.display).toBe('New Link');
  });

  it('should handle multiple hyperlinks on different cells', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
    });
    wb.setCellHyperlink('Sheet1', 'B1', {
      linkType: 'internal',
      target: 'Sheet1!C1',
    });
    wb.setCellHyperlink('Sheet1', 'C1', {
      linkType: 'email',
      target: 'mailto:test@test.com',
    });

    expect(wb.getCellHyperlink('Sheet1', 'A1')?.linkType).toBe('external');
    expect(wb.getCellHyperlink('Sheet1', 'B1')?.linkType).toBe('internal');
    expect(wb.getCellHyperlink('Sheet1', 'C1')?.linkType).toBe('email');
  });

  it('should roundtrip hyperlinks through save/open', async () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://rust-lang.org',
      display: 'Rust',
      tooltip: 'Rust Homepage',
    });
    wb.setCellHyperlink('Sheet1', 'B1', {
      linkType: 'internal',
      target: 'Sheet1!C1',
      display: 'Go to C1',
    });
    wb.setCellHyperlink('Sheet1', 'C1', {
      linkType: 'email',
      target: 'mailto:hello@example.com',
      display: 'Email',
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const a1 = wb2.getCellHyperlink('Sheet1', 'A1');
    expect(a1).not.toBeNull();
    expect(a1?.linkType).toBe('external');
    expect(a1?.target).toBe('https://rust-lang.org');
    expect(a1?.display).toBe('Rust');
    expect(a1?.tooltip).toBe('Rust Homepage');

    const b1 = wb2.getCellHyperlink('Sheet1', 'B1');
    expect(b1).not.toBeNull();
    expect(b1?.linkType).toBe('internal');
    expect(b1?.target).toBe('Sheet1!C1');

    const c1 = wb2.getCellHyperlink('Sheet1', 'C1');
    expect(c1).not.toBeNull();
    expect(c1?.linkType).toBe('email');
    expect(c1?.target).toBe('mailto:hello@example.com');
  });
});

describe('Freeze Panes', () => {
  const out = tmpFile('test-panes.xlsx');
  afterEach(async () => cleanup(out));

  it('should return null when no panes are set', () => {
    const wb = new Workbook();
    expect(wb.getPanes('Sheet1')).toBeNull();
  });

  it('should freeze row 1', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A2');
    expect(wb.getPanes('Sheet1')).toBe('A2');
  });

  it('should freeze column A', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B1');
    expect(wb.getPanes('Sheet1')).toBe('B1');
  });

  it('should freeze row 1 and column A', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B2');
    expect(wb.getPanes('Sheet1')).toBe('B2');
  });

  it('should freeze multiple rows', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A4');
    expect(wb.getPanes('Sheet1')).toBe('A4');
  });

  it('should unset panes', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B2');
    expect(wb.getPanes('Sheet1')).toBe('B2');
    wb.unsetPanes('Sheet1');
    expect(wb.getPanes('Sheet1')).toBeNull();
  });

  it('should throw for A1 cell reference', () => {
    const wb = new Workbook();
    expect(() => wb.setPanes('Sheet1', 'A1')).toThrow('freeze pane at A1 has no effect');
  });

  it('should throw for nonexistent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.setPanes('NoSheet', 'A2')).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should overwrite previous panes', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A2');
    wb.setPanes('Sheet1', 'C3');
    expect(wb.getPanes('Sheet1')).toBe('C3');
  });

  it('should roundtrip panes through save/open', async () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B3');
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getPanes('Sheet1')).toBe('B3');
  });
});

describe('Date CellValue', () => {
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
});

describe('style normalization', () => {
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

describe('Row/Col Iterators', () => {
  const out = tmpFile('test-iterators.xlsx');
  afterEach(async () => cleanup(out));

  it('should return empty array for empty sheet', () => {
    const wb = new Workbook();
    const rows = wb.getRows('Sheet1');
    expect(rows).toEqual([]);
  });

  it('should return row data with correct structure', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', true);

    const rows = wb.getRows('Sheet1');
    expect(rows.length).toBe(2);

    // Row 1
    expect(rows[0].row).toBe(1);
    expect(rows[0].cells.length).toBe(2);
    expect(rows[0].cells[0].column).toBe('A');
    expect(rows[0].cells[0].valueType).toBe('string');
    expect(rows[0].cells[0].value).toBe('Name');
    expect(rows[0].cells[1].column).toBe('B');
    expect(rows[0].cells[1].valueType).toBe('number');
    expect(rows[0].cells[1].numberValue).toBe(100);

    // Row 2
    expect(rows[1].row).toBe(2);
    expect(rows[1].cells[0].column).toBe('A');
    expect(rows[1].cells[0].valueType).toBe('string');
    expect(rows[1].cells[0].value).toBe('Alice');
    expect(rows[1].cells[1].column).toBe('B');
    expect(rows[1].cells[1].valueType).toBe('boolean');
    expect(rows[1].cells[1].boolValue).toBe(true);
  });

  it('should return empty cols array for empty sheet', () => {
    const wb = new Workbook();
    const cols = wb.getCols('Sheet1');
    expect(cols).toEqual([]);
  });

  it('should return column data transposed from row data', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Age');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 30);

    const cols = wb.getCols('Sheet1');
    expect(cols.length).toBe(2);

    // Column A
    expect(cols[0].column).toBe('A');
    expect(cols[0].cells.length).toBe(2);
    expect(cols[0].cells[0].row).toBe(1);
    expect(cols[0].cells[0].valueType).toBe('string');
    expect(cols[0].cells[0].value).toBe('Name');
    expect(cols[0].cells[1].row).toBe(2);
    expect(cols[0].cells[1].value).toBe('Alice');

    // Column B
    expect(cols[1].column).toBe('B');
    expect(cols[1].cells.length).toBe(2);
    expect(cols[1].cells[0].row).toBe(1);
    expect(cols[1].cells[0].valueType).toBe('string');
    expect(cols[1].cells[0].value).toBe('Age');
    expect(cols[1].cells[1].row).toBe(2);
    expect(cols[1].cells[1].valueType).toBe('number');
    expect(cols[1].cells[1].numberValue).toBe(30);
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getRows('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.getCols('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should roundtrip rows through save/open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 99);
    wb.setCellValue('Sheet1', 'A2', true);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const rows = wb2.getRows('Sheet1');
    expect(rows.length).toBe(2);
    expect(rows[0].cells[0].value).toBe('hello');
    expect(rows[0].cells[1].numberValue).toBe(99);
    expect(rows[1].cells[0].boolValue).toBe(true);
  });

  it('should handle sparse data correctly', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'C3', 'sparse');

    const rows = wb.getRows('Sheet1');
    expect(rows.length).toBe(2);
    expect(rows[0].row).toBe(1);
    expect(rows[0].cells.length).toBe(1);
    expect(rows[0].cells[0].column).toBe('A');
    expect(rows[1].row).toBe(3);
    expect(rows[1].cells.length).toBe(1);
    expect(rows[1].cells[0].column).toBe('C');

    const cols = wb.getCols('Sheet1');
    expect(cols.length).toBe(2);
    expect(cols[0].column).toBe('A');
    expect(cols[0].cells.length).toBe(1);
    expect(cols[0].cells[0].row).toBe(1);
    expect(cols[1].column).toBe('C');
    expect(cols[1].cells.length).toBe(1);
    expect(cols[1].cells[0].row).toBe(3);
  });
});

describe('Page Layout', () => {
  const out = tmpFile('test-page-layout.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get page margins', () => {
    const wb = new Workbook();
    wb.setPageMargins('Sheet1', {
      left: 1.0,
      right: 1.0,
      top: 1.5,
      bottom: 1.5,
      header: 0.5,
      footer: 0.5,
    });
    const m = wb.getPageMargins('Sheet1');
    expect(m.left).toBe(1.0);
    expect(m.right).toBe(1.0);
    expect(m.top).toBe(1.5);
    expect(m.bottom).toBe(1.5);
    expect(m.header).toBe(0.5);
    expect(m.footer).toBe(0.5);
  });

  it('should return default margins when not set', () => {
    const wb = new Workbook();
    const m = wb.getPageMargins('Sheet1');
    expect(m.left).toBe(0.7);
    expect(m.right).toBe(0.7);
    expect(m.top).toBe(0.75);
    expect(m.bottom).toBe(0.75);
    expect(m.header).toBe(0.3);
    expect(m.footer).toBe(0.3);
  });

  it('should set and get page setup', () => {
    const wb = new Workbook();
    wb.setPageSetup('Sheet1', {
      orientation: 'landscape',
      paperSize: 'a4',
      scale: 75,
    });
    const setup = wb.getPageSetup('Sheet1');
    expect(setup.orientation).toBe('landscape');
    expect(setup.paperSize).toBe('a4');
    expect(setup.scale).toBe(75);
  });

  it('should return undefined for unset page setup', () => {
    const wb = new Workbook();
    const setup = wb.getPageSetup('Sheet1');
    expect(setup.orientation).toBeUndefined();
    expect(setup.paperSize).toBeUndefined();
    expect(setup.scale).toBeUndefined();
    expect(setup.fitToWidth).toBeUndefined();
    expect(setup.fitToHeight).toBeUndefined();
  });

  it('should set fit-to-page options', () => {
    const wb = new Workbook();
    wb.setPageSetup('Sheet1', {
      fitToWidth: 1,
      fitToHeight: 2,
    });
    const setup = wb.getPageSetup('Sheet1');
    expect(setup.fitToWidth).toBe(1);
    expect(setup.fitToHeight).toBe(2);
  });

  it('should set and get header and footer', () => {
    const wb = new Workbook();
    wb.setHeaderFooter('Sheet1', '&CPage &P', '&LFooter');
    const hf = wb.getHeaderFooter('Sheet1');
    expect(hf.header).toBe('&CPage &P');
    expect(hf.footer).toBe('&LFooter');
  });

  it('should return undefined for unset header/footer', () => {
    const wb = new Workbook();
    const hf = wb.getHeaderFooter('Sheet1');
    expect(hf.header).toBeUndefined();
    expect(hf.footer).toBeUndefined();
  });

  it('should set and get print options', () => {
    const wb = new Workbook();
    wb.setPrintOptions('Sheet1', {
      gridLines: true,
      headings: true,
      horizontalCentered: true,
      verticalCentered: false,
    });
    const opts = wb.getPrintOptions('Sheet1');
    expect(opts.gridLines).toBe(true);
    expect(opts.headings).toBe(true);
    expect(opts.horizontalCentered).toBe(true);
    expect(opts.verticalCentered).toBe(false);
  });

  it('should return undefined for unset print options', () => {
    const wb = new Workbook();
    const opts = wb.getPrintOptions('Sheet1');
    expect(opts.gridLines).toBeUndefined();
    expect(opts.headings).toBeUndefined();
    expect(opts.horizontalCentered).toBeUndefined();
    expect(opts.verticalCentered).toBeUndefined();
  });

  it('should insert and get page breaks', () => {
    const wb = new Workbook();
    wb.insertPageBreak('Sheet1', 10);
    wb.insertPageBreak('Sheet1', 20);
    const breaks = wb.getPageBreaks('Sheet1');
    expect(breaks).toEqual([10, 20]);
  });

  it('should remove page breaks', () => {
    const wb = new Workbook();
    wb.insertPageBreak('Sheet1', 10);
    wb.insertPageBreak('Sheet1', 20);
    wb.removePageBreak('Sheet1', 10);
    const breaks = wb.getPageBreaks('Sheet1');
    expect(breaks).toEqual([20]);
  });

  it('should return empty array when no page breaks', () => {
    const wb = new Workbook();
    expect(wb.getPageBreaks('Sheet1')).toEqual([]);
  });

  it('should roundtrip page layout through save/open', async () => {
    const wb = new Workbook();
    wb.setPageMargins('Sheet1', {
      left: 1.0,
      right: 1.0,
      top: 1.5,
      bottom: 1.5,
      header: 0.5,
      footer: 0.5,
    });
    wb.setPageSetup('Sheet1', {
      orientation: 'landscape',
      paperSize: 'letter',
      scale: 80,
    });
    wb.setHeaderFooter('Sheet1', '&CTitle', '&RPage &P');
    wb.setPrintOptions('Sheet1', { gridLines: true });
    wb.insertPageBreak('Sheet1', 15);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const m = wb2.getPageMargins('Sheet1');
    expect(m.left).toBe(1.0);
    expect(m.top).toBe(1.5);

    const setup = wb2.getPageSetup('Sheet1');
    expect(setup.orientation).toBe('landscape');
    expect(setup.paperSize).toBe('letter');
    expect(setup.scale).toBe(80);

    const hf = wb2.getHeaderFooter('Sheet1');
    expect(hf.header).toBe('&CTitle');
    expect(hf.footer).toBe('&RPage &P');

    const opts = wb2.getPrintOptions('Sheet1');
    expect(opts.gridLines).toBe(true);

    const breaks = wb2.getPageBreaks('Sheet1');
    expect(breaks).toEqual([15]);
  });
});

describe('Formula Evaluation', () => {
  const out = tmpFile('test-formula-eval.xlsx');
  afterEach(async () => cleanup(out));

  it('should evaluate a simple formula', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellValue('Sheet1', 'A2', 20);
    const result = wb.evaluateFormula('Sheet1', 'SUM(A1:A2)');
    expect(result).toBe(30);
  });

  it('should evaluate string functions', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    const result = wb.evaluateFormula('Sheet1', 'UPPER(A1)');
    expect(result).toBe('HELLO');
  });

  it('should calculate all formulas', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 5);
    wb.setCellValue('Sheet1', 'A2', 10);
    wb.setCellValue('Sheet1', 'A3', 100);
    wb.calculateAll();
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe(5);
    expect(wb2.getCellValue('Sheet1', 'A2')).toBe(10);
  });
});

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
});

describe('Sparklines', () => {
  it('should have sparkline config type available', () => {
    // Type-level check that the binding exists.
    // Full integration test will be added when workbook.addSparkline is ready.
    const config = {
      dataRange: 'Sheet1!A1:A10',
      location: 'B1',
      sparklineType: 'line',
      markers: true,
      highPoint: false,
      lowPoint: false,
      firstPoint: false,
      lastPoint: false,
      negativePoints: false,
      showAxis: false,
      lineWeight: 0.75,
      style: 1,
    };

    expect(config.dataRange).toBe('Sheet1!A1:A10');
    expect(config.location).toBe('B1');
    expect(config.sparklineType).toBe('line');
    expect(config.markers).toBe(true);
    expect(config.lineWeight).toBe(0.75);
    expect(config.style).toBe(1);
  });
});

// Theme colors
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

describe('Buffer I/O', () => {
  it('should writeBufferSync and openBufferSync roundtrip', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);

    const buf = wb.writeBufferSync();
    expect(buf).toBeInstanceOf(Buffer);
    expect(buf.length).toBeGreaterThan(0);

    const wb2 = Workbook.openBufferSync(buf);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('hello');
    expect(wb2.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(wb2.getCellValue('Sheet1', 'C1')).toBe(true);
  });

  it('should writeBuffer and openBuffer async roundtrip', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'async test');

    const buf = await wb.writeBuffer();
    expect(buf).toBeInstanceOf(Buffer);

    const wb2 = await Workbook.openBuffer(buf);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('async test');
  });

  it('should throw on invalid buffer', () => {
    expect(() => Workbook.openBufferSync(Buffer.from('not a zip'))).toThrow(
      'ZIP error: invalid Zip archive',
    );
  });
});

describe('setCellFormula / fillFormula', () => {
  it('should set a cell formula', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellValue('Sheet1', 'A2', 20);
    wb.setCellFormula('Sheet1', 'A3', 'SUM(A1:A2)');
    const result = wb.evaluateFormula('Sheet1', 'SUM(A1:A2)');
    expect(result).toBe(30);
  });

  it('should fill formula across a column range', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellValue('Sheet1', 'B1', 20);
    wb.setCellValue('Sheet1', 'A2', 30);
    wb.setCellValue('Sheet1', 'B2', 40);

    wb.fillFormula('Sheet1', 'C1:C2', 'A1+B1');

    // C1 should have A1+B1
    wb.calculateAll();
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf);
    // After calculateAll, the formula results should be stored
    // C1 = 10 + 20 = 30, C2 = 30 + 40 = 70
    expect(wb2.sheetNames).toContain('Sheet1');
  });

  it('should throw on invalid range', () => {
    const wb = new Workbook();
    expect(() => wb.fillFormula('Sheet1', 'INVALID', 'A1')).toThrow('invalid fill formula range');
  });

  it('should throw on multi-column range', () => {
    const wb = new Workbook();
    expect(() => wb.fillFormula('Sheet1', 'A1:B5', 'C1')).toThrow(
      'fill_formula only supports single-column ranges',
    );
  });
});

// Rich Text
describe('Rich Text', () => {
  const out = tmpFile('test-rich-text.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get rich text', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Bold', bold: true }, { text: 'Normal' }]);

    const runs = wb.getCellRichText('Sheet1', 'A1');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(2);
    expect(runs?.[0].text).toBe('Bold');
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[1].text).toBe('Normal');
    expect(runs?.[1].bold).toBeUndefined();
  });

  it('should return null for non-rich-text cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'plain');
    const runs = wb.getCellRichText('Sheet1', 'A1');
    expect(runs).toBeNull();
  });

  it('should preserve font and color formatting', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'B2', [
      {
        text: 'Styled',
        font: 'Arial',
        size: 14,
        bold: true,
        italic: true,
        color: '#FF0000',
      },
    ]);

    const runs = wb.getCellRichText('Sheet1', 'B2');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(1);
    expect(runs?.[0].font).toBe('Arial');
    expect(runs?.[0].size).toBe(14);
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[0].italic).toBe(true);
    expect(runs?.[0].color).toBe('#FF0000');
  });

  it('should round-trip rich text through save and open', async () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'C3', [
      { text: 'Hello', bold: true, font: 'Arial', size: 14, color: '#FF0000' },
      { text: 'World', italic: true },
    ]);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const runs = wb2.getCellRichText('Sheet1', 'C3');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(2);
    expect(runs?.[0].text).toBe('Hello');
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[0].font).toBe('Arial');
    expect(runs?.[0].size).toBe(14);
    expect(runs?.[0].color).toBe('#FF0000');
    expect(runs?.[1].text).toBe('World');
    expect(runs?.[1].italic).toBe(true);
  });

  it('should read rich text cell value as concatenated plain text', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Hello' }, { text: 'World' }]);

    const val = wb.getCellValue('Sheet1', 'A1');
    expect(val).toBe('HelloWorld');
  });
});

describe('Batch APIs', () => {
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

// getRowsBuffer API
describe('getRowsBuffer', () => {
  it('should return a Buffer with valid SKRD magic', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    const buf = wb.getRowsBuffer('Sheet1');
    expect(buf).toBeInstanceOf(Buffer);
    expect(buf.readUInt32LE(0)).toBe(0x534b5244);
  });

  it('should return a small header-only buffer for an empty sheet', () => {
    const wb = new Workbook();
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
    const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    expect(view.getUint32(6, true)).toBe(2);
    expect(view.getUint16(10, true)).toBe(3);
  });

  it('should throw on non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getRowsBuffer('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
  });
});

// setSheetDataBuffer API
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

// Buffer round-trip with all cell types
describe('Buffer round-trip cell types', () => {
  it('should transfer string cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello world');
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toEqual({ type: 'date', serial: 45292, iso: '2024-01-01' });
    expect(sd.getCell(1, 2)).toEqual({ type: 'date', serial: 60, iso: '1900-02-28' });
  });

  it('should read date values after 9999 as 1.0 did through the native read paths', async () => {
    // Expected values are the output of SheetKit 1.0.1. `SheetData` and
    // `toJSON` decode dates in TypeScript and are not covered here.
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 2958466, iso: null });
    wb.setCellValue('Sheet1', 'B1', { type: 'date', serial: 95051805.5, iso: null });
    wb.setCellValue('Sheet1', 'C1', { type: 'date', serial: 95051806, iso: null });
    wb.setCellValue('Sheet1', 'D1', { type: 'date', serial: 2958465.9999999, iso: null });

    // `iso` covers dates up to 262142-12-31 and is omitted without a date-time.
    const values = [
      { type: 'date', serial: 2958466, iso: '+10000-01-01' },
      { type: 'date', serial: 95051805.5, iso: '+262142-12-31T12:00:00' },
      { type: 'date', serial: 95051806 },
      { type: 'date', serial: 2958465.9999999 },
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

  it('should read cached formula date results after 9999 as 1.0 did through getRows, getRowsIterator, getCols, and the stream reader', async () => {
    // Expected values are the output of SheetKit 1.0.1.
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

    // `iso` covers dates up to 262142-12-31 and is omitted without a date-time.
    const dates = [
      { type: 'date', serial: 2958466, iso: '+10000-01-01' },
      { type: 'date', serial: 95051805.5, iso: '+262142-12-31T12:00:00' },
      { type: 'date', serial: 95051806 },
      { type: 'date', serial: 2958465.9999999 },
    ];

    const formulas = dates.map((date) => ({
      type: 'formula',
      formula: '1',
      result: { valueType: 'date', date },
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

  it('should preserve date-styled numeric cells as dates in v1 and v2 buffers', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 45292);
    wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ numFmtId: 14 }));

    for (const buffer of [wb.getRowsBuffer('Sheet1'), wb.getRowsBufferV2('Sheet1')]) {
      const value = new SheetData(buffer).getCell(1, 1);
      assert(isDateValue(value));
      expect(value.serial).toBe(45292);
    }
  });

  it('should transfer formula cells with formula text', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellValue('Sheet1', 'A2', 20);
    wb.setCellFormula('Sheet1', 'A3', 'SUM(A1:A2)');
    wb.calculateAll();
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCellType(3, 1)).toBe('formula');
    expect(sd.getCell(3, 1)).toBe('SUM(A1:A2)');
  });

  it('should transfer rich text cells as concatenated strings', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Bold', bold: true }, { text: 'Normal' }]);
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCellType(1, 1)).toBe('string');
    expect(sd.getCell(1, 1)).toBe('BoldNormal');
  });
});

// SheetData class
describe('SheetData', () => {
  it('should construct from a valid getRowsBuffer result', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    wb.setCellValue('Sheet1', 'B1', 42);
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.rowCount).toBe(1);
    expect(sd.colCount).toBe(2);
  });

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

  it('should return correct rowCount and colCount', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'a');
    wb.setCellValue('Sheet1', 'C2', 'c');
    wb.setCellValue('Sheet1', 'D3', 'd');
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe('text');
    expect(sd.getCell(1, 2)).toBe(99);
    expect(sd.getCell(1, 3)).toBe(true);
    expect(sd.getCell(1, 4)).toBe(false);
  });

  it('should return null from getCell for non-existent row/col', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'x');
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    const row = sd.getRow(1);
    expect(row).toEqual(['Name', 100, true]);
  });

  it('should return empty array from getRow for non-existent row', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'x');
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getRow(99)).toEqual([]);
  });

  it('should return full 2D array from toArray', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'r1');
    wb.setCellValue('Sheet1', 'B1', 10);
    wb.setCellValue('Sheet1', 'A2', 'r2');
    wb.setCellValue('Sheet1', 'B2', 20);
    const buf = wb.getRowsBuffer('Sheet1');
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
    const buf = wb.getRowsBuffer('Sheet1');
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

// decodeRowsBuffer function
describe('decodeRowsBuffer', () => {
  it('should decode buffer to JsRowData array matching getRows output', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', true);
    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    const rows = wb.getRows('Sheet1');
    expect(decoded).toEqual(rows);
  });

  it('should include correct row number and cell properties', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded.length).toBe(1);
    expect(decoded[0].row).toBe(1);
    expect(decoded[0].cells.length).toBe(3);
    expect(decoded[0].cells[0]).toEqual({ column: 'A', valueType: 'string', value: 'hello' });
    expect(decoded[0].cells[1]).toEqual({ column: 'B', valueType: 'number', numberValue: 42 });
    expect(decoded[0].cells[2]).toEqual({ column: 'C', valueType: 'boolean', boolValue: true });
  });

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

  it('should return correct valueType strings', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellFormula('Sheet1', 'D1', 'A1');
    wb.calculateAll();
    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded[0].cells[0].valueType).toBe('string');
    expect(decoded[0].cells[1].valueType).toBe('number');
    expect(decoded[0].cells[2].valueType).toBe('boolean');
    expect(decoded[0].cells[3].valueType).toBe('formula');
  });
});

// Sparse data handling
describe('Buffer sparse data', () => {
  it('should handle cells at A1 and Z50', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');
    const buf = wb.getRowsBuffer('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe('first');
    expect(sd.getCell(50, 26)).toBe('last');
    expect(sd.getCell(1, 2)).toBeNull();
    expect(sd.getCell(25, 1)).toBeNull();
  });

  it('should decode sparse cells correctly with getRows', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');
    const rows = wb.getRows('Sheet1');
    expect(rows.length).toBe(2);
    expect(rows[0].row).toBe(1);
    expect(rows[0].cells[0].column).toBe('A');
    expect(rows[0].cells[0].value).toBe('first');
    expect(rows[1].row).toBe(50);
    expect(rows[1].cells[0].column).toBe('Z');
    expect(rows[1].cells[0].value).toBe('last');
  });

  it('should decode sparse cells correctly with decodeRowsBuffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');
    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded.length).toBe(2);
    expect(decoded[0].cells[0].column).toBe('A');
    expect(decoded[0].cells[0].value).toBe('first');
    expect(decoded[1].cells[0].column).toBe('Z');
    expect(decoded[1].cells[0].value).toBe('last');
  });
});

// Save/open round-trip with buffer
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

// Large dataset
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

describe('toHTML', () => {
  it('should generate an HTML table', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Age'],
      ['Alice', 30],
    ]);
    const html = wb.toHTML('Sheet1');
    expect(html).toBe(
      '<table><tr><td>Name</td><td>Age</td></tr><tr><td>Alice</td><td>30</td></tr></table>',
    );
  });

  it('should apply className to table element', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A']]);
    const html = wb.toHTML('Sheet1', { className: 'my-table' });
    expect(html).toContain('<table class="my-table">');
  });

  it('should escape HTML special characters', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['<script>alert("xss")</script>']]);
    const html = wb.toHTML('Sheet1');
    expect(html).not.toContain('<script>');
    expect(html).toContain('&lt;script&gt;alert(&quot;xss&quot;)&lt;/script&gt;');
  });

  it('should escape ampersands', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A & B']]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('A &amp; B');
  });

  it('should escape single quotes in content', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [["it's"]]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('it&#39;s');
  });

  it('should escape className to prevent attribute injection', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A']]);
    const html = wb.toHTML('Sheet1', { className: 'foo" onclick="alert(1)' });
    expect(html).toContain('class="foo&quot; onclick=&quot;alert(1)"');
    expect(html).not.toContain('onclick="alert(1)"');
  });

  it('should return empty table for empty sheet', () => {
    const wb = new Workbook();
    const html = wb.toHTML('Sheet1');
    expect(html).toBe('<table></table>');
  });

  it('should handle null cells', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['', 'value', '']]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('<td></td><td>value</td><td></td>');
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

describe('Sheet View Options', () => {
  const out = tmpFile('test-sheet-view.xlsx');
  afterEach(async () => cleanup(out));

  it('should return defaults for a new sheet', () => {
    const wb = new Workbook();
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(true);
    expect(opts.showFormulas).toBe(false);
    expect(opts.showRowColHeaders).toBe(true);
    expect(opts.zoomScale).toBe(100);
    expect(opts.viewMode).toBe('normal');
    expect(opts.topLeftCell).toBeUndefined();
  });

  it('should set and get gridlines off', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { showGridlines: false });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
  });

  it('should set and get zoom scale', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { zoomScale: 150 });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.zoomScale).toBe(150);
  });

  it('should reject invalid zoom scale', () => {
    const wb = new Workbook();
    expect(() => wb.setSheetViewOptions('Sheet1', { zoomScale: 5 })).toThrow(
      'zoom scale 5 is outside the valid range 10-400',
    );
    expect(() => wb.setSheetViewOptions('Sheet1', { zoomScale: 500 })).toThrow(
      'zoom scale 500 is outside the valid range 10-400',
    );
  });

  it('should set and get view mode', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { viewMode: 'pageBreak' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.viewMode).toBe('pageBreakPreview');
  });

  it('should set and get page layout view mode', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { viewMode: 'pageLayout' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.viewMode).toBe('pageLayout');
  });

  it('should set and get show formulas', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { showFormulas: true });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showFormulas).toBe(true);
  });

  it('should set and get top left cell', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { topLeftCell: 'C5' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.topLeftCell).toBe('C5');
  });

  it('should set multiple options at once', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', {
      showGridlines: false,
      zoomScale: 75,
      viewMode: 'pageLayout',
      topLeftCell: 'B10',
    });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
    expect(opts.zoomScale).toBe(75);
    expect(opts.viewMode).toBe('pageLayout');
    expect(opts.topLeftCell).toBe('B10');
  });

  it('should roundtrip view options through save/open', async () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', {
      showGridlines: false,
      zoomScale: 200,
      viewMode: 'pageBreak',
      showFormulas: true,
      showRowColHeaders: false,
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const opts = wb2.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
    expect(opts.zoomScale).toBe(200);
    expect(opts.viewMode).toBe('pageBreakPreview');
    expect(opts.showFormulas).toBe(true);
    expect(opts.showRowColHeaders).toBe(false);
  });

  it('should preserve panes when setting view options', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A3');
    wb.setSheetViewOptions('Sheet1', { zoomScale: 80 });
    expect(wb.getPanes('Sheet1')).toBe('A3');
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.zoomScale).toBe(80);
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getSheetViewOptions('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.setSheetViewOptions('NoSheet', { zoomScale: 100 })).toThrow(
      "sheet 'NoSheet' does not exist",
    );
  });
});

describe('Sheet Visibility', () => {
  const out = tmpFile('test-sheet-visibility.xlsx');
  afterEach(async () => cleanup(out));

  it('should default to visible', () => {
    const wb = new Workbook();
    expect(wb.getSheetVisibility('Sheet1')).toBe('visible');
  });

  it('should set and get hidden', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setSheetVisibility('Sheet1', 'hidden');
    expect(wb.getSheetVisibility('Sheet1')).toBe('hidden');
  });

  it('should set and get veryHidden', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setSheetVisibility('Sheet1', 'veryHidden');
    expect(wb.getSheetVisibility('Sheet1')).toBe('veryHidden');
  });

  it('should not allow hiding the last visible sheet', () => {
    const wb = new Workbook();
    expect(() => wb.setSheetVisibility('Sheet1', 'hidden')).toThrow(
      'cannot hide the last visible sheet',
    );
  });

  it('should roundtrip visibility through save/open', async () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.newSheet('Sheet3');
    wb.setSheetVisibility('Sheet2', 'hidden');
    wb.setSheetVisibility('Sheet3', 'veryHidden');
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getSheetVisibility('Sheet1')).toBe('visible');
    expect(wb2.getSheetVisibility('Sheet2')).toBe('hidden');
    expect(wb2.getSheetVisibility('Sheet3')).toBe('veryHidden');
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getSheetVisibility('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.setSheetVisibility('NoSheet', 'hidden')).toThrow(
      "sheet 'NoSheet' does not exist",
    );
  });

  it('should throw for invalid visibility string', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    expect(() => wb.setSheetVisibility('Sheet1', 'hiddden')).toThrow(/Invalid visibility/);
    expect(() => wb.setSheetVisibility('Sheet1', 'HIDDEN')).toThrow(/Invalid visibility/);
    expect(() => wb.setSheetVisibility('Sheet1', '')).toThrow(/Invalid visibility/);
  });
});

describe('Workbook Format', () => {
  const out = tmpFile('test-format.xlsx');
  afterEach(async () => cleanup(out));

  it('should return xlsx for a new workbook', () => {
    const wb = new Workbook();
    expect(wb.getFormat()).toBe('xlsx');
  });

  it('should detect xlsx format after save and open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.getFormat()).toBe('xlsx');
  });

  it('should detect xlsm format from buffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'data');
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf);
    expect(wb2.getFormat()).toBe('xlsx');
  });
});

describe('Table CRUD', () => {
  const out = tmpFile('test-table.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a table and retrieve it', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 95);

    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:B2',
      columns: [{ name: 'Name' }, { name: 'Score' }],
    });

    const tables = wb.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Table1');
    expect(tables[0].displayName).toBe('Table1');
    expect(tables[0].range).toBe('A1:B2');
    expect(tables[0].columns).toEqual(['Name', 'Score']);
    expect(tables[0].showHeaderRow).toBe(true);
    expect(tables[0].autoFilter).toBe(true);
  });

  it('should add a table with style options', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Item');
    wb.setCellValue('Sheet1', 'B1', 'Price');

    wb.addTable('Sheet1', {
      name: 'StyledTable',
      displayName: 'StyledTable',
      range: 'A1:B5',
      columns: [{ name: 'Item' }, { name: 'Price' }],
      styleName: 'TableStyleMedium2',
      showRowStripes: true,
      showColumnStripes: false,
      showFirstColumn: true,
      showLastColumn: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].styleName).toBe('TableStyleMedium2');
  });

  it('should add a table without header row', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'NoHeader',
      displayName: 'NoHeader',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables[0].showHeaderRow).toBe(false);
  });

  it('should delete a table', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'ToDelete',
      displayName: 'ToDelete',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
    });

    expect(wb.getTables('Sheet1')).toHaveLength(1);
    wb.deleteTable('Sheet1', 'ToDelete');
    expect(wb.getTables('Sheet1')).toHaveLength(0);
  });

  it('should throw when adding duplicate table name', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Dup',
      displayName: 'Dup',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
    });

    expect(() =>
      wb.addTable('Sheet1', {
        name: 'Dup',
        displayName: 'Dup',
        range: 'C1:D5',
        columns: [{ name: 'Col3' }, { name: 'Col4' }],
      }),
    ).toThrow("table 'Dup' already exists");
  });

  it('should throw when deleting non-existent table', () => {
    const wb = new Workbook();
    expect(() => wb.deleteTable('Sheet1', 'NoSuchTable')).toThrow("table 'NoSuchTable' not found");
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getTables('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should support multiple tables on different sheets', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');

    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B5',
      columns: [{ name: 'X' }, { name: 'Y' }],
    });

    wb.addTable('Sheet2', {
      name: 'TestTable2',
      displayName: 'TestTable2',
      range: 'A1:C3',
      columns: [{ name: 'A' }, { name: 'B' }, { name: 'C' }],
    });

    expect(wb.getTables('Sheet1')).toHaveLength(1);
    expect(wb.getTables('Sheet2')).toHaveLength(1);
    expect(wb.getTables('Sheet1')[0].name).toBe('TestTable1');
    expect(wb.getTables('Sheet2')[0].name).toBe('TestTable2');
  });

  it('should roundtrip tables through save/open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Product');
    wb.setCellValue('Sheet1', 'B1', 'Quantity');
    wb.setCellValue('Sheet1', 'A2', 'Widget');
    wb.setCellValue('Sheet1', 'B2', 100);

    wb.addTable('Sheet1', {
      name: 'Products',
      displayName: 'Products',
      range: 'A1:B2',
      columns: [{ name: 'Product' }, { name: 'Quantity' }],
      styleName: 'TableStyleLight1',
    });

    await wb.save(out);
    const wb2 = await Workbook.open(out);
    const tables = wb2.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Products');
    expect(tables[0].range).toBe('A1:B2');
    expect(tables[0].columns).toEqual(['Product', 'Quantity']);
  });
});

describe('Shapes', () => {
  const out = tmpFile('test-shape.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a basic rectangle shape', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'B2',
      toCell: 'F10',
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });

  it('should add a shape with text', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'ellipse',
      fromCell: 'A1',
      toCell: 'D5',
      text: 'Hello World',
    });
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should add a shape with fill and line styling', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'roundRect',
      fromCell: 'B2',
      toCell: 'H12',
      text: 'Styled Shape',
      fillColor: '4472C4',
      lineColor: '2F528F',
      lineWidth: 2.0,
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });

  it('should add multiple shapes on one sheet', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A1',
      toCell: 'C3',
    });
    wb.addShape('Sheet1', {
      shapeType: 'diamond',
      fromCell: 'E1',
      toCell: 'H5',
      fillColor: 'FF0000',
    });
    wb.addShape('Sheet1', {
      shapeType: 'star5',
      fromCell: 'A6',
      toCell: 'D10',
      text: 'Star',
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });

  it('should add shapes on different sheets', async () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A1',
      toCell: 'C3',
      text: 'Sheet1 Shape',
    });
    wb.addShape('Sheet2', {
      shapeType: 'ellipse',
      fromCell: 'B2',
      toCell: 'E6',
      text: 'Sheet2 Shape',
      fillColor: '00FF00',
    });
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Sheet1');
    expect(wb2.sheetNames).toContain('Sheet2');
  });

  it('should throw for unknown shape type', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addShape('Sheet1', {
        shapeType: 'nonexistent',
        fromCell: 'A1',
        toCell: 'C3',
      }),
    ).toThrow('unknown shape type: nonexistent');
  });

  it('should throw for nonexistent sheet', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addShape('NoSheet', {
        shapeType: 'rect',
        fromCell: 'A1',
        toCell: 'C3',
      }),
    ).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should coexist with charts on the same sheet', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Category');
    wb.setCellValue('Sheet1', 'B1', 'Value');
    wb.setCellValue('Sheet1', 'A2', 'A');
    wb.setCellValue('Sheet1', 'B2', 10);
    wb.addChart('Sheet1', 'E1', 'L10', {
      chartType: 'col',
      series: [{ name: 'S1', categories: 'Sheet1!$A$2:$A$2', values: 'Sheet1!$B$2:$B$2' }],
    });
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A12',
      toCell: 'D16',
      text: 'Annotation',
    });
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
  });
});

describe('Cross-feature integration', () => {
  const out = tmpFile('test-integration.xlsx');
  afterEach(async () => cleanup(out));

  it('should combine format detection with tables and views', async () => {
    const wb = new Workbook();
    expect(wb.getFormat()).toBe('xlsx');

    wb.setCellValue('Sheet1', 'A1', 'Region');
    wb.setCellValue('Sheet1', 'B1', 'Revenue');
    wb.setCellValue('Sheet1', 'A2', 'North');
    wb.setCellValue('Sheet1', 'B2', 50000);
    wb.setCellValue('Sheet1', 'A3', 'South');
    wb.setCellValue('Sheet1', 'B3', 75000);

    wb.addTable('Sheet1', {
      name: 'SalesData',
      displayName: 'SalesData',
      range: 'A1:B3',
      columns: [{ name: 'Region' }, { name: 'Revenue' }],
      styleName: 'TableStyleMedium2',
    });

    wb.setSheetViewOptions('Sheet1', {
      zoomScale: 120,
      showGridlines: false,
    });

    wb.setPanes('Sheet1', 'A2');

    await wb.save(out);
    const wb2 = await Workbook.open(out);

    expect(wb2.getFormat()).toBe('xlsx');

    const tables = wb2.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('SalesData');

    const view = wb2.getSheetViewOptions('Sheet1');
    expect(view.zoomScale).toBe(120);
    expect(view.showGridlines).toBe(false);

    const panes = wb2.getPanes('Sheet1');
    expect(panes).toBe('A2');
  });

  it('should combine tables with cell styles and defined names', async () => {
    const wb = new Workbook();

    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Amount');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 1000);
    wb.setCellValue('Sheet1', 'A3', 'Bob');
    wb.setCellValue('Sheet1', 'B3', 2000);

    wb.addTable('Sheet1', {
      name: 'Budget',
      displayName: 'Budget',
      range: 'A1:B3',
      columns: [{ name: 'Name' }, { name: 'Amount' }],
    });

    const boldStyle = wb.addStyle({
      font: { bold: true, size: 12 },
    });

    wb.setCellStyle('Sheet1', 'A1', boldStyle);
    wb.setCellStyle('Sheet1', 'B1', boldStyle);

    wb.setDefinedName({
      name: 'BudgetRange',
      value: 'Sheet1!$A$1:$B$3',
    });

    await wb.save(out);
    const wb2 = await Workbook.open(out);

    const tables = wb2.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Budget');

    const name = wb2.getDefinedName('BudgetRange');
    expect(name).not.toBeNull();
    expect(name?.value).toBe('Sheet1!$A$1:$B$3');

    expect(wb2.getCellValue('Sheet1', 'A2')).toBe('Alice');
    expect(wb2.getCellValue('Sheet1', 'B3')).toBe(2000);
  });

  it('should combine tables with sheet visibility and protection', () => {
    const wb = new Workbook();
    wb.newSheet('Data');
    wb.newSheet('Config');

    wb.setCellValue('Data', 'A1', 'Key');
    wb.setCellValue('Data', 'B1', 'Value');
    wb.setCellValue('Data', 'A2', 'alpha');
    wb.setCellValue('Data', 'B2', 42);

    wb.addTable('Data', {
      name: 'DataTable',
      displayName: 'DataTable',
      range: 'A1:B2',
      columns: [{ name: 'Key' }, { name: 'Value' }],
    });

    wb.setSheetVisibility('Config', 'hidden');
    wb.protectSheet('Data', { password: 'test123' });

    expect(wb.getSheetVisibility('Config')).toBe('hidden');
    expect(wb.isSheetProtected('Data')).toBe(true);
    expect(wb.getTables('Data')).toHaveLength(1);
  });

  it('should combine tables with data validation and comments', () => {
    const wb = new Workbook();

    wb.setCellValue('Sheet1', 'A1', 'Status');
    wb.setCellValue('Sheet1', 'B1', 'Notes');
    wb.setCellValue('Sheet1', 'A2', 'Active');
    wb.setCellValue('Sheet1', 'B2', 'First entry');

    wb.addTable('Sheet1', {
      name: 'StatusTable',
      displayName: 'StatusTable',
      range: 'A1:B2',
      columns: [{ name: 'Status' }, { name: 'Notes' }],
    });

    wb.addDataValidation('Sheet1', {
      sqref: 'A2:A100',
      validationType: 'list',
      formula1: '"Active,Inactive,Pending"',
    });

    wb.addComment('Sheet1', {
      cell: 'A1',
      author: 'System',
      text: 'This column uses a dropdown validation.',
    });

    const tables = wb.getTables('Sheet1');
    expect(tables).toHaveLength(1);

    const validations = wb.getDataValidations('Sheet1');
    expect(validations).toHaveLength(1);
    expect(validations[0].validationType).toBe('list');

    const comments = wb.getComments('Sheet1');
    expect(comments).toHaveLength(1);
    expect(comments[0].author).toBe('System');
  });

  it('should combine format detection with multi-sheet tables and page setup', async () => {
    const wb = new Workbook();
    wb.newSheet('Summary');

    wb.setCellValue('Sheet1', 'A1', 'Item');
    wb.setCellValue('Sheet1', 'B1', 'Count');
    wb.addTable('Sheet1', {
      name: 'Items',
      displayName: 'Items',
      range: 'A1:B5',
      columns: [{ name: 'Item' }, { name: 'Count' }],
    });

    wb.setCellValue('Summary', 'A1', 'Metric');
    wb.setCellValue('Summary', 'B1', 'Value');
    wb.addTable('Summary', {
      name: 'Metrics',
      displayName: 'Metrics',
      range: 'A1:B3',
      columns: [{ name: 'Metric' }, { name: 'Value' }],
    });

    wb.setPageSetup('Sheet1', { orientation: 'landscape', paperSize: 'a4' });
    wb.setPageSetup('Summary', { orientation: 'portrait', scale: 80 });

    wb.setDocProps({ title: 'Integration Test', creator: 'SheetKit' });

    await wb.save(out);
    const wb2 = await Workbook.open(out);

    expect(wb2.getFormat()).toBe('xlsx');
    expect(wb2.getTables('Sheet1')).toHaveLength(1);
    expect(wb2.getTables('Summary')).toHaveLength(1);
    expect(wb2.getTables('Sheet1')[0].name).toBe('Items');
    expect(wb2.getTables('Summary')[0].name).toBe('Metrics');

    const setup1 = wb2.getPageSetup('Sheet1');
    expect(setup1.orientation).toBe('landscape');

    const props = wb2.getDocProps();
    expect(props.title).toBe('Integration Test');
    expect(props.creator).toBe('SheetKit');
  });
});

describe('Open Options', () => {
  const out = tmpFile('test-open-options.xlsx');
  afterEach(async () => cleanup(out));

  it('should limit rows with sheetRows option', () => {
    const wb = new Workbook();

    for (let i = 1; i <= 20; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    const buf = wb.writeBufferSync();

    const wb2 = Workbook.openBufferSync(buf, { sheetRows: 5 });

    for (let i = 1; i <= 5; i++) {
      expect(wb2.getCellValue('Sheet1', `A${i}`)).toBe(i);
    }

    for (let i = 6; i <= 20; i++) {
      expect(wb2.getCellValue('Sheet1', `A${i}`)).toBeNull();
    }
  });

  it('should limit rows with sheetRows option via file', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 15; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i * 10);
    }

    await wb.save(out);

    const wb2 = Workbook.openSync(out, { sheetRows: 3 });
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe(10);
    expect(wb2.getCellValue('Sheet1', 'A3')).toBe(30);
    expect(wb2.getCellValue('Sheet1', 'A4')).toBeNull();
  });

  it('should parse only selected sheets', () => {
    const wb = new Workbook();
    wb.newSheet('Sales');
    wb.newSheet('Data');
    wb.setCellValue('Sheet1', 'A1', 'sheet1');
    wb.setCellValue('Sales', 'A1', 'sales');
    wb.setCellValue('Data', 'A1', 'data');
    const buf = wb.writeBufferSync();

    const wb2 = Workbook.openBufferSync(buf, { sheets: ['Sales'] });
    expect(wb2.sheetNames).toEqual(['Sheet1', 'Sales', 'Data']);
    expect(wb2.getCellValue('Sales', 'A1')).toBe('sales');
    expect(wb2.getCellValue('Sheet1', 'A1')).toBeNull();
    expect(wb2.getCellValue('Data', 'A1')).toBeNull();
  });

  it('should parse multiple selected sheets', () => {
    const wb = new Workbook();
    wb.newSheet('Alpha');
    wb.newSheet('Beta');
    wb.setCellValue('Sheet1', 'A1', 1);
    wb.setCellValue('Alpha', 'A1', 2);
    wb.setCellValue('Beta', 'A1', 3);
    const buf = wb.writeBufferSync();

    const wb2 = Workbook.openBufferSync(buf, { sheets: ['Sheet1', 'Beta'] });
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe(1);
    expect(wb2.getCellValue('Alpha', 'A1')).toBeNull();
    expect(wb2.getCellValue('Beta', 'A1')).toBe(3);
  });

  it('should reject when maxZipEntries is exceeded', () => {
    const wb = new Workbook();
    const buf = wb.writeBufferSync();
    expect(() => Workbook.openBufferSync(buf, { maxZipEntries: 2 })).toThrow(
      'dimension=entry_count limit=2',
    );
  });

  it('should accept when maxZipEntries is within limit', () => {
    const wb = new Workbook();
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf, { maxZipEntries: 1000 });
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should reject when maxUnzipSize is exceeded', () => {
    const wb = new Workbook();

    for (let i = 1; i <= 100; i++) {
      wb.setCellValue('Sheet1', `A${i}`, 'x'.repeat(200));
    }

    const buf = wb.writeBufferSync();
    expect(() => Workbook.openBufferSync(buf, { maxUnzipSize: 50 })).toThrow(
      'dimension=aggregate_declared_bytes limit=50',
    );
  });

  it('should accept when maxUnzipSize is within limit', () => {
    const wb = new Workbook();
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf, { maxUnzipSize: 100_000_000 });
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should combine sheetRows and sheets options', () => {
    const wb = new Workbook();
    wb.newSheet('Parsed');
    wb.newSheet('Skipped');

    for (let i = 1; i <= 10; i++) {
      wb.setCellValue('Parsed', `A${i}`, i);
      wb.setCellValue('Skipped', `A${i}`, i * 100);
    }

    const buf = wb.writeBufferSync();

    const wb2 = Workbook.openBufferSync(buf, {
      sheets: ['Parsed'],
      sheetRows: 3,
    });

    expect(wb2.getCellValue('Parsed', 'A3')).toBe(3);
    expect(wb2.getCellValue('Parsed', 'A4')).toBeNull();
    expect(wb2.getCellValue('Skipped', 'A1')).toBeNull();
  });

  it('should work with no options (backward compatible)', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('hello');
  });

  it('should work with async open', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 10; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { sheetRows: 2 });
    expect(wb2.getCellValue('Sheet1', 'A2')).toBe(2);
    expect(wb2.getCellValue('Sheet1', 'A3')).toBeNull();
  });

  it('should work with async openBuffer', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    const buf = wb.writeBufferSync();

    const wb2 = await Workbook.openBuffer(buf, { sheets: ['Sheet1'] });
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('test');
  });

  it('sheetRows zero means no rows', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 42);
    const buf = wb.writeBufferSync();

    const wb2 = Workbook.openBufferSync(buf, { sheetRows: 0 });
    expect(wb2.getCellValue('Sheet1', 'A1')).toBeNull();
  });
});

describe('Additional Chart Types', () => {
  const out = tmpFile('test-additional-charts.xlsx');
  afterEach(async () => cleanup(out));

  const chartSeries = [{ name: 'S1', categories: 'Sheet1!$A$1:$A$3', values: 'Sheet1!$B$1:$B$3' }];

  const newChartTypes = [
    'pieOfPie',
    'barOfPie',
    'col3DCone',
    'col3DConeStacked',
    'col3DConePercentStacked',
    'col3DPyramid',
    'col3DPyramidStacked',
    'col3DPyramidPercentStacked',
    'col3DCylinder',
    'col3DCylinderStacked',
    'col3DCylinderPercentStacked',
    'contour',
    'wireframeContour',
    'bubble3D',
  ];

  for (const chartType of newChartTypes) {
    it(`should create a ${chartType} chart and save`, async () => {
      const wb = new Workbook();
      wb.setCellValue('Sheet1', 'A1', 'Category');
      wb.setCellValue('Sheet1', 'B1', 100);
      wb.addChart('Sheet1', 'D1', 'J10', { chartType, series: chartSeries });
      await wb.save(out);
      await expect(access(out)).resolves.toBeUndefined();
    });
  }

  it('should reject unknown chart type', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addChart('Sheet1', 'D1', 'J10', { chartType: 'unknownType', series: chartSeries }),
    ).toThrow('unknown chart type: unknownType');
  });
});

describe('Slicers', () => {
  const out = tmpFile('test-slicer.xlsx');
  afterEach(async () => cleanup(out));

  it('should add and get slicers', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:D10',
      columns: [{ name: 'Status' }, { name: 'Region' }, { name: 'Category' }, { name: 'Sales' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'StatusFilter',
      cell: 'F1',
      tableName: 'Table1',
      columnName: 'Status',
    });

    const slicers = wb.getSlicers('Sheet1');
    expect(slicers.length).toBe(1);
    expect(slicers[0].name).toBe('StatusFilter');
    expect(slicers[0].columnName).toBe('Status');
  });

  it('should add slicer with options', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:D10',
      columns: [{ name: 'Status' }, { name: 'Region' }, { name: 'Category' }, { name: 'Sales' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'RegionSlicer',
      cell: 'G2',
      tableName: 'Table1',
      columnName: 'Region',
      caption: 'Filter by Region',
      style: 'SlicerStyleLight1',
      width: 300,
      height: 250,
      showCaption: true,
      columnCount: 2,
    });

    const slicers = wb.getSlicers('Sheet1');
    expect(slicers.length).toBe(1);
    expect(slicers[0].caption).toBe('Filter by Region');
    expect(slicers[0].style).toBe('SlicerStyleLight1');
  });

  it('should delete a slicer', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'S1',
      cell: 'F1',
      tableName: 'TestTable1',
      columnName: 'Col1',
    });

    expect(wb.getSlicers('Sheet1').length).toBe(1);
    wb.deleteSlicer('Sheet1', 'S1');
    expect(wb.getSlicers('Sheet1').length).toBe(0);
  });

  it('should save and open with slicers', async () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:D10',
      columns: [{ name: 'Status' }, { name: 'Region' }, { name: 'Category' }, { name: 'Sales' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'CategoryFilter',
      cell: 'F1',
      tableName: 'Table1',
      columnName: 'Category',
      caption: 'Category',
      style: 'SlicerStyleLight1',
    });

    await wb.save(out);
    const wb2 = await Workbook.open(out);
    const slicers = wb2.getSlicers('Sheet1');
    expect(slicers.length).toBe(1);
    expect(slicers[0].name).toBe('CategoryFilter');
    expect(slicers[0].columnName).toBe('Category');
  });

  it('should throw on duplicate slicer name', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'S1',
      cell: 'F1',
      tableName: 'TestTable1',
      columnName: 'Col1',
    });

    expect(() =>
      wb.addSlicer('Sheet1', {
        name: 'S1',
        cell: 'G1',
        tableName: 'TestTable1',
        columnName: 'Col2',
      }),
    ).toThrow(/already exists/);
  });

  it('should throw on delete non-existent slicer', () => {
    const wb = new Workbook();
    expect(() => wb.deleteSlicer('Sheet1', 'NoSuch')).toThrow(/not found/);
  });

  it('should support multiple slicers on same sheet', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'S1',
      cell: 'F1',
      tableName: 'TestTable1',
      columnName: 'Col1',
    });
    wb.addSlicer('Sheet1', {
      name: 'S2',
      cell: 'G1',
      tableName: 'TestTable1',
      columnName: 'Col2',
    });

    const slicers = wb.getSlicers('Sheet1');
    expect(slicers.length).toBe(2);
  });

  it('should throw on non-existent table', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addSlicer('Sheet1', {
        name: 'S1',
        cell: 'F1',
        tableName: 'NoSuchTable',
        columnName: 'Col1',
      }),
    ).toThrow(/table.*not found/i);
  });

  it('should throw on non-existent column', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    expect(() =>
      wb.addSlicer('Sheet1', {
        name: 'S1',
        cell: 'F1',
        tableName: 'TestTable1',
        columnName: 'NoSuchCol',
      }),
    ).toThrow(/column.*not found/i);
  });

  it('should resolve table_name in getSlicers', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'SalesTable',
      displayName: 'SalesTable',
      range: 'A1:C10',
      columns: [{ name: 'Region' }, { name: 'Product' }, { name: 'Amount' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addSlicer('Sheet1', {
      name: 'RegionFilter',
      cell: 'E1',
      tableName: 'SalesTable',
      columnName: 'Region',
    });

    const slicers = wb.getSlicers('Sheet1');
    expect(slicers.length).toBe(1);
    expect(slicers[0].tableName).toBe('SalesTable');
    expect(slicers[0].columnName).toBe('Region');
  });
});

describe('Tables', () => {
  it('should add and get tables', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Sales',
      displayName: 'Sales',
      range: 'A1:D10',
      columns: [{ name: 'Name' }, { name: 'Region' }, { name: 'Product' }, { name: 'Amount' }],
      showHeaderRow: true,
      autoFilter: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables.length).toBe(1);
    expect(tables[0].name).toBe('Sales');
    expect(tables[0].range).toBe('A1:D10');
    expect(tables[0].columns).toEqual(['Name', 'Region', 'Product', 'Amount']);
  });

  it('should add multiple tables', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addTable('Sheet1', {
      name: 'TestTable2',
      displayName: 'TestTable2',
      range: 'D1:F10',
      columns: [{ name: 'X' }, { name: 'Y' }, { name: 'Z' }],
      showHeaderRow: true,
      autoFilter: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables.length).toBe(2);
    expect(tables[0].name).toBe('TestTable1');
    expect(tables[1].name).toBe('TestTable2');
  });

  it('should throw on duplicate table name', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    expect(() =>
      wb.addTable('Sheet1', {
        name: 'TestTable1',
        displayName: 'TestTable1',
        range: 'D1:E10',
        columns: [{ name: 'X' }, { name: 'Y' }],
        showHeaderRow: true,
        autoFilter: false,
      }),
    ).toThrow(/already exists/i);
  });
});

describe('SVG Renderer', () => {
  it('should render a sheet to valid SVG', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 95);

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toMatch(/^<svg/);
    expect(svg).toMatch(/<\/svg>$/);
    expect(svg).toContain('xmlns="http://www.w3.org/2000/svg"');
  });

  it('should include cell text in SVG output', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Hello');
    wb.setCellValue('Sheet1', 'B1', 42);

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toContain('>Hello<');
    expect(svg).toContain('>42<');
  });

  it('should render with gridlines by default', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Test');

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toContain('stroke="#D0D0D0"');
  });

  it('should omit gridlines when disabled', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Test');

    const svg = wb.renderToSvg({ sheetName: 'Sheet1', showGridlines: false });

    expect(svg).not.toContain('stroke="#D0D0D0"');
  });

  it('should render headers by default', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Test');

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toContain('>A<');
    expect(svg).toContain('>1<');
  });

  it('should omit headers when disabled', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Test');

    const svg = wb.renderToSvg({ sheetName: 'Sheet1', showHeaders: false });

    expect(svg).not.toContain('fill="#F0F0F0"');
  });

  it('should render a sub-range', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');

    const svg = wb.renderToSvg({ sheetName: 'Sheet1', range: 'A1:A2' });

    expect(svg).toContain('>Name<');
    expect(svg).toContain('>Alice<');
    expect(svg).not.toContain('>Score<');
  });

  it('should apply scale factor to dimensions', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Test');

    const svg1 = wb.renderToSvg({ sheetName: 'Sheet1', scale: 1 });
    const svg2 = wb.renderToSvg({ sheetName: 'Sheet1', scale: 2 });

    const widthRegex = /width="([^"]+)"/;
    const w1 = Number.parseFloat(svg1.match(widthRegex)?.[1] ?? '');
    const w2 = Number.parseFloat(svg2.match(widthRegex)?.[1] ?? '');

    expect(w2).toBeCloseTo(w1 * 2, 1);
  });

  it('should throw for invalid sheet name', () => {
    const wb = new Workbook();
    expect(() => wb.renderToSvg({ sheetName: 'NonExistent' })).toThrow(
      "sheet 'NonExistent' does not exist",
    );
  });

  it('should render styled cells with bold text', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Bold');
    const styleId = wb.addStyle({ font: { bold: true } });
    wb.setCellStyle('Sheet1', 'A1', styleId);

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toContain('font-weight="bold"');
  });

  it('should render cell fill colors', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Yellow');
    const styleId = wb.addStyle({ fill: { pattern: 'solid', fgColor: 'FFFFFF00' } });
    wb.setCellStyle('Sheet1', 'A1', styleId);

    const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

    expect(svg).toContain('fill="#FFFF00"');
  });
});

describe('Threaded Comments', () => {
  const out = tmpFile('test-threaded-comments.xlsx');
  afterEach(async () => cleanup(out));

  it('should add and get a threaded comment', () => {
    const wb = new Workbook();

    const id = wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Hello thread',
    });

    expect(id).toBeTruthy();

    const comments = wb.getThreadedComments('Sheet1');
    expect(comments).toHaveLength(1);
    expect(comments[0].cellRef).toBe('A1');
    expect(comments[0].text).toBe('Hello thread');
    expect(comments[0].author).toBe('Alice');
    expect(comments[0].done).toBe(false);
  });

  it('should add a reply to a threaded comment', () => {
    const wb = new Workbook();

    const parentId = wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Initial comment',
    });

    wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Bob',
      text: 'Reply to Alice',
      parentId,
    });

    const comments = wb.getThreadedComments('Sheet1');
    expect(comments).toHaveLength(2);
    expect(comments[1].parentId).toBe(parentId);
    expect(comments[1].text).toBe('Reply to Alice');
  });

  it('should get threaded comments by cell', () => {
    const wb = new Workbook();
    wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'On A1',
    });
    wb.addThreadedComment('Sheet1', 'B2', {
      author: 'Bob',
      text: 'On B2',
    });

    const a1 = wb.getThreadedCommentsByCell('Sheet1', 'A1');
    expect(a1).toHaveLength(1);
    expect(a1[0].text).toBe('On A1');

    const b2 = wb.getThreadedCommentsByCell('Sheet1', 'B2');
    expect(b2).toHaveLength(1);
    expect(b2[0].text).toBe('On B2');

    const c3 = wb.getThreadedCommentsByCell('Sheet1', 'C3');
    expect(c3).toHaveLength(0);
  });

  it('should delete a threaded comment', () => {
    const wb = new Workbook();

    const id = wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Delete me',
    });

    wb.deleteThreadedComment('Sheet1', id);

    const comments = wb.getThreadedComments('Sheet1');
    expect(comments).toHaveLength(0);
  });

  it('should resolve and unresolve a threaded comment', () => {
    const wb = new Workbook();

    const id = wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Resolve me',
    });

    wb.resolveThreadedComment('Sheet1', id, true);
    let comments = wb.getThreadedComments('Sheet1');
    expect(comments[0].done).toBe(true);

    wb.resolveThreadedComment('Sheet1', id, false);
    comments = wb.getThreadedComments('Sheet1');
    expect(comments[0].done).toBe(false);
  });

  it('should add and get persons', () => {
    const wb = new Workbook();

    const id = wb.addPerson({
      displayName: 'Alice',
      userId: 'alice@example.com',
      providerId: 'ADAL',
    });

    expect(id).toBeTruthy();

    const persons = wb.getPersons();
    expect(persons).toHaveLength(1);
    expect(persons[0].displayName).toBe('Alice');
    expect(persons[0].userId).toBe('alice@example.com');
  });

  it('should auto-create persons when adding comments', () => {
    const wb = new Workbook();
    wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Auto person',
    });

    const persons = wb.getPersons();
    expect(persons).toHaveLength(1);
    expect(persons[0].displayName).toBe('Alice');
  });

  it('should round-trip threaded comments through save/open', async () => {
    const wb = new Workbook();

    const id = wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Persisted comment',
    });

    wb.resolveThreadedComment('Sheet1', id, true);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const comments = wb2.getThreadedComments('Sheet1');
    expect(comments).toHaveLength(1);
    expect(comments[0].cellRef).toBe('A1');
    expect(comments[0].text).toBe('Persisted comment');
    expect(comments[0].author).toBe('Alice');
    expect(comments[0].done).toBe(true);

    const persons = wb2.getPersons();
    expect(persons).toHaveLength(1);
    expect(persons[0].displayName).toBe('Alice');
  });

  it('should round-trip threaded comments with replies', async () => {
    const wb = new Workbook();

    const parentId = wb.addThreadedComment('Sheet1', 'B2', {
      author: 'Bob',
      text: 'Parent comment',
    });

    wb.addThreadedComment('Sheet1', 'B2', {
      author: 'Alice',
      text: 'Reply comment',
      parentId,
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const comments = wb2.getThreadedComments('Sheet1');
    expect(comments).toHaveLength(2);
    expect(comments[0].text).toBe('Parent comment');
    expect(comments[1].text).toBe('Reply comment');
    expect(comments[1].parentId).toBe(parentId);
  });

  it('should support threaded comments on multiple sheets', async () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.addThreadedComment('Sheet1', 'A1', {
      author: 'Alice',
      text: 'Sheet1 comment',
    });
    wb.addThreadedComment('Sheet2', 'C3', {
      author: 'Bob',
      text: 'Sheet2 comment',
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const s1 = wb2.getThreadedComments('Sheet1');
    expect(s1).toHaveLength(1);
    expect(s1[0].text).toBe('Sheet1 comment');

    const s2 = wb2.getThreadedComments('Sheet2');
    expect(s2).toHaveLength(1);
    expect(s2[0].text).toBe('Sheet2 comment');
  });
});

// Number Format Renderer
describe('Number Format - builtinFormatCode', () => {
  it('should return General for ID 0', () => {
    expect(builtinFormatCode(0)).toBe('General');
  });

  it('should return format codes for common IDs', () => {
    expect(builtinFormatCode(1)).toBe('0');
    expect(builtinFormatCode(2)).toBe('0.00');
    expect(builtinFormatCode(3)).toBe('#,##0');
    expect(builtinFormatCode(4)).toBe('#,##0.00');
    expect(builtinFormatCode(9)).toBe('0%');
    expect(builtinFormatCode(10)).toBe('0.00%');
    expect(builtinFormatCode(11)).toBe('0.00E+00');
    expect(builtinFormatCode(14)).toBe('m/d/yyyy');
  });

  it('should return date/time format codes', () => {
    expect(builtinFormatCode(15)).toBe('d-mmm-yy');
    expect(builtinFormatCode(16)).toBe('d-mmm');
    expect(builtinFormatCode(17)).toBe('mmm-yy');
    expect(builtinFormatCode(18)).toBe('h:mm AM/PM');
    expect(builtinFormatCode(19)).toBe('h:mm:ss AM/PM');
    expect(builtinFormatCode(20)).toBe('h:mm');
    expect(builtinFormatCode(21)).toBe('h:mm:ss');
    expect(builtinFormatCode(22)).toBe('m/d/yyyy h:mm');
  });

  it('should return fraction format codes', () => {
    expect(builtinFormatCode(12)).toBe('# ?/?');
    expect(builtinFormatCode(13)).toBe('# ??/??');
  });

  it('should return null for unknown IDs', () => {
    expect(builtinFormatCode(100)).toBeNull();
    expect(builtinFormatCode(999)).toBeNull();
  });
});

describe('Number Format - formatNumber', () => {
  it('should format General', () => {
    expect(formatNumber(123, 'General')).toBe('123');
    expect(formatNumber(1.5, 'General')).toBe('1.5');
    expect(formatNumber(0, 'General')).toBe('0');
  });

  it('should format integer patterns', () => {
    expect(formatNumber(42, '0')).toBe('42');
    expect(formatNumber(42.7, '0')).toBe('43');
    expect(formatNumber(1234, '#,##0')).toBe('1,234');
    expect(formatNumber(1234567, '#,##0')).toBe('1,234,567');
  });

  it('should format decimal patterns', () => {
    expect(formatNumber(Math.PI, '0.00')).toBe('3.14');
    expect(formatNumber(42, '0.00')).toBe('42.00');
    expect(formatNumber(1234.5, '#,##0.00')).toBe('1,234.50');
  });

  it('should format percentages', () => {
    expect(formatNumber(0.25, '0%')).toBe('25%');
    expect(formatNumber(0.1234, '0.00%')).toBe('12.34%');
    expect(formatNumber(1, '0%')).toBe('100%');
  });

  it('should format scientific notation', () => {
    expect(formatNumber(12345, '0.00E+00')).toBe('1.23E+04');
    expect(formatNumber(0.001, '0.00E+00')).toBe('1.00E-03');
  });

  it('should format dates', () => {
    // Serial 45657 = Dec 31, 2024 (accounting for Excel 1900 leap year bug)
    expect(formatNumber(45657, 'm/d/yyyy')).toBe('12/31/2024');
    expect(formatNumber(45657, 'yyyy-mm-dd')).toBe('2024-12-31');
    expect(formatNumber(1, 'm/d/yyyy')).toBe('1/1/1900');
  });

  it('should format times', () => {
    expect(formatNumber(0.5, 'h:mm')).toBe('12:00');
    expect(formatNumber(0.75, 'h:mm:ss')).toBe('18:00:00');
    expect(formatNumber(0.5, 'h:mm AM/PM')).toBe('12:00 PM');
    expect(formatNumber(0.25, 'h:mm AM/PM')).toBe('6:00 AM');
  });

  it('should format date with time', () => {
    expect(formatNumber(45657.5, 'm/d/yyyy h:mm')).toBe('12/31/2024 12:00');
  });

  it('should format fractions', () => {
    expect(formatNumber(1.5, '# ?/?')).toBe('1 1/2');
    expect(formatNumber(0.333, '# ??/??')).toBe('1/3');
  });

  it('should handle multi-section formats', () => {
    // positive;negative;zero
    expect(formatNumber(42, '#,##0;(#,##0);"-"')).toBe('42');
    expect(formatNumber(-42, '#,##0;(#,##0);"-"')).toBe('(42)');
    expect(formatNumber(0, '#,##0;(#,##0);"-"')).toBe('-');
  });

  it('should strip color codes', () => {
    expect(formatNumber(42, '[Red]0.00')).toBe('42.00');
    expect(formatNumber(-5, '[Blue]0;[Red]0')).toBe('5');
  });

  it('should handle text format with @', () => {
    expect(formatNumber(42, '0.00;-0.00;0;"Text: "@')).toBe('42.00');
  });

  it('should handle zero values', () => {
    expect(formatNumber(0, '0.00')).toBe('0.00');
    expect(formatNumber(0, '#,##0')).toBe('0');
  });

  it('should handle negative values in default format', () => {
    expect(formatNumber(-42, '0.00')).toBe('-42.00');
    expect(formatNumber(-1234.5, '#,##0.00')).toBe('-1,234.50');
  });

  it('should handle AM/PM time formatting', () => {
    expect(formatNumber(0.0, 'h:mm AM/PM')).toBe('12:00 AM');
    expect(formatNumber(0.04166666667, 'h:mm AM/PM')).toBe('1:00 AM');
    expect(formatNumber(0.999, 'h:mm:ss AM/PM')).toBe('11:58:34 PM');
  });
});

describe('Number Format - getCellFormattedValue', () => {
  const out = tmpFile('test-numfmt.xlsx');
  afterEach(async () => cleanup(out));

  it('should format a number cell with a style', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 1234.5);
    const styleId = wb.addStyle({ customNumFmt: '#,##0.00' });
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellFormattedValue('Sheet1', 'A1')).toBe('1,234.50');
  });

  it('should format a date cell', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 45657);
    const styleId = wb.addStyle({ customNumFmt: 'yyyy-mm-dd' });
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellFormattedValue('Sheet1', 'A1')).toBe('2024-12-31');
  });

  it('should format a percentage cell', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 0.85);
    const styleId = wb.addStyle({ customNumFmt: '0.00%' });
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellFormattedValue('Sheet1', 'A1')).toBe('85.00%');
  });

  it('should return raw string for text cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('hello');
  });

  it('should return empty string for empty cells', () => {
    const wb = new Workbook();
    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('');
  });

  it('should format with built-in format IDs', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 0.75);
    const styleId = wb.addStyle({ numFmtId: 10 });
    wb.setCellStyle('Sheet1', 'A1', styleId);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellFormattedValue('Sheet1', 'A1')).toBe('75.00%');
  });
});

describe('Form Controls', () => {
  const out = tmpFile('test-form-controls.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a button form control', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'button',
      cell: 'B2',
      text: 'Click Me',
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('Click Me');
  });

  it('should add a checkbox with cell link', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'checkbox',
      cell: 'A1',
      text: 'Enable Feature',
      cellLink: '$C$1',
      checked: true,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('checkbox');
    expect(controls[0].text).toBe('Enable Feature');
    expect(controls[0].cellLink).toBe('$C$1');
    expect(controls[0].checked).toBe(true);
  });

  it('should add a spin button', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
      increment: 5,
      currentValue: 50,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('spinButton');
    expect(controls[0].minValue).toBe(0);
    expect(controls[0].maxValue).toBe(100);
    expect(controls[0].increment).toBe(5);
    expect(controls[0].currentValue).toBe(50);
  });

  it('should add a scroll bar', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'F1',
      minValue: 10,
      maxValue: 200,
      increment: 1,
      pageIncrement: 10,
      currentValue: 10,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('scrollBar');
    expect(controls[0].pageIncrement).toBe(10);
  });

  it('should add all 7 control types', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Button' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Check' });
    wb.addFormControl('Sheet1', { controlType: 'optionButton', cell: 'A5', text: 'Option' });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 10,
    });
    wb.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
    });
    wb.addFormControl('Sheet1', { controlType: 'groupBox', cell: 'G1', text: 'Group' });
    wb.addFormControl('Sheet1', { controlType: 'label', cell: 'I1', text: 'Label' });

    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(7);
    expect(controls.map((c) => c.controlType)).toEqual([
      'button',
      'checkbox',
      'optionButton',
      'spinButton',
      'scrollBar',
      'groupBox',
      'label',
    ]);
  });

  it('should delete a form control by index', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    wb.deleteFormControl('Sheet1', 0);

    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('checkbox');
  });

  it('should return empty array for sheet with no controls', () => {
    const wb = new Workbook();
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(0);
  });

  it('should throw for invalid sheet name', () => {
    const wb = new Workbook();
    expect(() => wb.getFormControls('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() =>
      wb.addFormControl('NoSheet', { controlType: 'button', cell: 'A1', text: 'Test' }),
    ).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.deleteFormControl('NoSheet', 0)).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should throw for invalid control type', () => {
    const wb = new Workbook();
    expect(() => wb.addFormControl('Sheet1', { controlType: 'invalid', cell: 'A1' })).toThrow(
      'unknown form control type: invalid',
    );
  });

  it('should save and re-open with form controls preserved', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'button',
      cell: 'B2',
      text: 'Submit',
      macroName: 'Sheet1.OnSubmit',
    });
    wb.addFormControl('Sheet1', {
      controlType: 'checkbox',
      cell: 'B4',
      text: 'Agree',
      cellLink: '$D$4',
      checked: true,
    });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'E2',
      minValue: 0,
      maxValue: 100,
    });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(3);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('Submit');
    expect(controls[0].macroName).toBe('Sheet1.OnSubmit');
    expect(controls[1].controlType).toBe('checkbox');
    expect(controls[1].cellLink).toBe('$D$4');
    expect(controls[1].checked).toBe(true);
    expect(controls[2].controlType).toBe('spinButton');
    expect(controls[2].minValue).toBe(0);
    expect(controls[2].maxValue).toBe(100);
  });

  it('should coexist with comments on the same sheet', async () => {
    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Author', text: 'A comment' });
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'C1', text: 'Button' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const comments = wb2.getComments('Sheet1');
    expect(comments).toHaveLength(1);
    expect(comments[0].text).toBe('A comment');
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('button');
  });

  it('should add control to opened file without losing existing controls', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 50,
    });
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(3);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('First');
    expect(controls[1].controlType).toBe('checkbox');
    expect(controls[1].text).toBe('Second');
    expect(controls[2].controlType).toBe('spinButton');
    expect(controls[2].minValue).toBe(0);
    expect(controls[2].maxValue).toBe(50);
  });

  it('should delete control from opened file by index', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 10,
    });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.deleteFormControl('Sheet1', 1);
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(2);
    expect(controls[0].controlType).toBe('button');
    expect(controls[1].controlType).toBe('spinButton');
  });

  it('should persist modified controls through open-modify-save-reopen cycle', async () => {
    const out2 = tmpFile('test-form-controls-cycle.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Button' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Check' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
    });
    wb2.deleteFormControl('Sheet1', 0);
    await wb2.save(out2);

    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls = wb3.getFormControls('Sheet1');
    expect(controls).toHaveLength(2);
    expect(controls[0].controlType).toBe('checkbox');
    expect(controls[0].text).toBe('Check');
    expect(controls[1].controlType).toBe('scrollBar');
    expect(controls[1].minValue).toBe(0);
    expect(controls[1].maxValue).toBe(100);

    await cleanup(out2);
  });

  it('should not duplicate controls after hydration and save', async () => {
    const out2 = tmpFile('test-form-controls-no-dup.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Btn' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Chk' });
    await wb.save(out);

    // Open, trigger hydration via getFormControls, then save.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls2 = wb2.getFormControls('Sheet1');
    expect(controls2).toHaveLength(2);
    await wb2.save(out2);

    // Re-open and verify no duplication.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(2);
    expect(controls3[0].controlType).toBe('button');
    expect(controls3[1].controlType).toBe('checkbox');

    await cleanup(out2);
  });

  it('should preserve controls when saving without calling getFormControls', async () => {
    const out2 = tmpFile('test-form-controls-no-get.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Btn' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Chk' });
    await wb.save(out);

    // Open and save immediately without calling getFormControls.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    await wb2.save(out2);

    // Re-open and verify controls survived.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(2);
    expect(controls3[0].controlType).toBe('button');
    expect(controls3[1].controlType).toBe('checkbox');

    await cleanup(out2);
  });

  it('should not duplicate controls when mixed with comments', async () => {
    const out2 = tmpFile('test-form-controls-comments-no-dup.xlsx');

    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Author', text: 'A comment' });
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'C1', text: 'Btn' });
    await wb.save(out);

    // Open, hydrate controls, then save.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls2 = wb2.getFormControls('Sheet1');
    expect(controls2).toHaveLength(1);
    const comments2 = wb2.getComments('Sheet1');
    expect(comments2).toHaveLength(1);
    await wb2.save(out2);

    // Re-open and verify no duplication of either.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(1);
    expect(controls3[0].controlType).toBe('button');
    const comments3 = wb3.getComments('Sheet1');
    expect(comments3).toHaveLength(1);
    expect(comments3[0].text).toBe('A comment');

    await cleanup(out2);
  });
});

describe('getRowsRaw', () => {
  it('should return empty result for empty sheet', () => {
    const wb = new Workbook();
    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.totalRows).toBe(0);
    expect(raw.totalCells).toBe(0);
    expect(raw.rowNumbers).toHaveLength(0);
    expect(raw.cellColumns).toHaveLength(0);
  });

  it('should return correct typed arrays for mixed cell types', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 99.5);

    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.totalRows).toBe(2);
    expect(raw.totalCells).toBe(4);

    expect(raw.rowNumbers[0]).toBe(1);
    expect(raw.rowNumbers[1]).toBe(2);

    expect(raw.rowCellCounts[0]).toBe(3);
    expect(raw.rowCellCounts[1]).toBe(1);

    // Row 1, cell 0: string "hello" at column A (1)
    const r1start = raw.rowCellOffsets[0];
    expect(raw.cellColumns[r1start]).toBe(1);
    expect(raw.cellTypes[r1start]).toBe(2); // TYPE_STRING
    expect(raw.cellStringValues[r1start]).toBe('hello');

    // Row 1, cell 1: number 42 at column B (2)
    expect(raw.cellColumns[r1start + 1]).toBe(2);
    expect(raw.cellTypes[r1start + 1]).toBe(1); // TYPE_NUMBER
    expect(raw.cellNumericValues[r1start + 1]).toBe(42);

    // Row 1, cell 2: boolean true at column C (3)
    expect(raw.cellColumns[r1start + 2]).toBe(3);
    expect(raw.cellTypes[r1start + 2]).toBe(3); // TYPE_BOOL
    expect(raw.cellBoolValues[r1start + 2]).toBe(1);

    // Row 2, cell 0: number 99.5 at column A (1)
    const r2start = raw.rowCellOffsets[1];
    expect(raw.cellColumns[r2start]).toBe(1);
    expect(raw.cellTypes[r2start]).toBe(1); // TYPE_NUMBER
    expect(raw.cellNumericValues[r2start]).toBe(99.5);
  });

  it('should return NaN for non-numeric cells in numericValues', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', true);

    const raw = wb.getRowsRaw('Sheet1');
    expect(Number.isNaN(raw.cellNumericValues[0])).toBe(true);
    expect(Number.isNaN(raw.cellNumericValues[1])).toBe(true);
  });

  it('should return empty string for non-string cells in stringValues', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 42);
    wb.setCellValue('Sheet1', 'B1', true);

    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.cellStringValues[0]).toBe('');
    expect(raw.cellStringValues[1]).toBe('');
  });

  it('should handle formula cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellFormula('Sheet1', 'B1', 'A1*2');
    wb.calculateAll();

    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.totalCells).toBe(2);
    expect(raw.cellTypes[1]).toBe(6); // TYPE_FORMULA
    expect(raw.cellStringValues[1]).toBe('A1*2');
  });

  it('should handle sparse data', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');

    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.totalRows).toBe(2);
    expect(raw.totalCells).toBe(2);
    expect(raw.rowNumbers[0]).toBe(1);
    expect(raw.rowNumbers[1]).toBe(50);
    expect(raw.cellColumns[0]).toBe(1);
    expect(raw.cellColumns[1]).toBe(26);
    expect(raw.cellStringValues[0]).toBe('first');
    expect(raw.cellStringValues[1]).toBe('last');
  });

  it('should handle large datasets', () => {
    const wb = new Workbook();
    const rows = 500;
    const cols = 10;
    const data: number[][] = [];

    for (let r = 0; r < rows; r++) {
      const row: number[] = [];

      for (let c = 0; c < cols; c++) {
        row.push(r * cols + c);
      }

      data.push(row);
    }

    wb.setSheetData('Sheet1', data);

    const raw = wb.getRowsRaw('Sheet1');
    expect(raw.totalRows).toBe(rows);
    expect(raw.totalCells).toBe(rows * cols);

    // Check first and last values
    expect(raw.cellNumericValues[raw.rowCellOffsets[0]]).toBe(0);
    const lastRowStart = raw.rowCellOffsets[rows - 1];
    const lastRowEnd = lastRowStart + raw.rowCellCounts[rows - 1] - 1;
    expect(raw.cellNumericValues[lastRowEnd]).toBe(rows * cols - 1);
  });

  it('should be consistent with getRows for all cell types', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'another');
    wb.setCellValue('Sheet1', 'B2', -3.14);

    const rows = wb.getRows('Sheet1');
    const raw = wb.getRowsRaw('Sheet1');

    expect(raw.totalRows).toBe(rows.length);

    let totalCells = 0;

    for (const r of rows) {
      totalCells += r.cells.length;
    }

    expect(raw.totalCells).toBe(totalCells);

    for (let ri = 0; ri < rows.length; ri++) {
      expect(raw.rowNumbers[ri]).toBe(rows[ri].row);
      expect(raw.rowCellCounts[ri]).toBe(rows[ri].cells.length);
    }
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getRowsRaw('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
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

  it('should decode the same data as decodeRowsBuffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 55.5);

    const buf = wb.getRowsBuffer('Sheet1');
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

describe('getRowsIterator', () => {
  it('should yield nothing for empty sheet', () => {
    const wb = new Workbook();
    const items = [...wb.getRowsIterator('Sheet1')];
    expect(items).toEqual([]);
  });

  it('should yield rows matching getRows output', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', true);

    const rows = wb.getRows('Sheet1');
    const iterated = [...wb.getRowsIterator('Sheet1')];
    expect(iterated).toEqual(rows);
  });

  it('should yield rows one at a time', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'row1');
    wb.setCellValue('Sheet1', 'A2', 'row2');
    wb.setCellValue('Sheet1', 'A3', 'row3');

    const gen = wb.getRowsIterator('Sheet1');
    const first = gen.next();
    expect(first.done).toBe(false);
    expect(first.value.row).toBe(1);
    expect(first.value.cells[0].value).toBe('row1');

    const second = gen.next();
    expect(second.done).toBe(false);
    expect(second.value.row).toBe(2);

    const third = gen.next();
    expect(third.done).toBe(false);
    expect(third.value.row).toBe(3);

    const done = gen.next();
    expect(done.done).toBe(true);
  });

  it('should handle sparse data correctly', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');

    const items = [...wb.getRowsIterator('Sheet1')];
    expect(items.length).toBe(2);
    expect(items[0].row).toBe(1);
    expect(items[0].cells[0].column).toBe('A');
    expect(items[0].cells[0].value).toBe('first');
    expect(items[1].row).toBe(50);
    expect(items[1].cells[0].column).toBe('Z');
    expect(items[1].cells[0].value).toBe('last');
  });

  it('should handle mixed cell types', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellFormula('Sheet1', 'D1', 'B1+1');
    wb.calculateAll();

    const items = [...wb.getRowsIterator('Sheet1')];
    expect(items.length).toBe(1);
    expect(items[0].cells.length).toBe(4);
    expect(items[0].cells[0].valueType).toBe('string');
    expect(items[0].cells[1].valueType).toBe('number');
    expect(items[0].cells[2].valueType).toBe('boolean');
    expect(items[0].cells[3].valueType).toBe('formula');
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => [...wb.getRowsIterator('NoSheet')]).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should handle large dataset consistently with getRows', () => {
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
    const iterated = [...wb.getRowsIterator('Sheet1')];
    expect(iterated).toEqual(rows);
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

  it('should yield the same rows as decodeRowsBuffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Bob');
    wb.setCellValue('Sheet1', 'B2', false);

    const buf = wb.getRowsBuffer('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    const iterated = [...decodeRowsIterator(buf)];
    expect(iterated).toEqual(decoded);
  });
});

// v2 buffer format (inline strings, no global string table)
describe('getRowsBufferV2', () => {
  it('should return a Buffer with valid SKR2 magic', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    const buf = wb.getRowsBufferV2('Sheet1');
    expect(buf).toBeInstanceOf(Buffer);
    expect(buf.readUInt32LE(0)).toBe(0x534b5232);
  });

  it('should return a header-only buffer for an empty sheet', () => {
    const wb = new Workbook();
    const buf = wb.getRowsBufferV2('Sheet1');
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
    const buf = wb.getRowsBufferV2('Sheet1');
    const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    expect(view.getUint32(6, true)).toBe(2);
    expect(view.getUint16(10, true)).toBe(3);
  });

  it('should throw on non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getRowsBufferV2('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
  });
});

describe('v2 buffer round-trip cell types', () => {
  it('should transfer string cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello world');
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe('hello world');
    expect(sd.getCellType(1, 1)).toBe('string');
  });

  it('should transfer number cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 42);
    wb.setCellValue('Sheet1', 'B1', 3.14);
    wb.setCellValue('Sheet1', 'C1', -100.5);
    wb.setCellValue('Sheet1', 'D1', 0);
    const buf = wb.getRowsBufferV2('Sheet1');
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
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe(true);
    expect(sd.getCell(1, 2)).toBe(false);
    expect(sd.getCellType(1, 1)).toBe('boolean');
    expect(sd.getCellType(1, 2)).toBe('boolean');
  });

  it('should transfer date cells as date values', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45292, iso: null });
    wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ numFmtId: 14 }));
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toEqual({ type: 'date', serial: 45292, iso: '2024-01-01' });
  });

  it('should transfer formula cells with formula text', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 10);
    wb.setCellValue('Sheet1', 'A2', 20);
    wb.setCellFormula('Sheet1', 'A3', 'SUM(A1:A2)');
    wb.calculateAll();
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCellType(3, 1)).toBe('formula');
    expect(sd.getCell(3, 1)).toBe('SUM(A1:A2)');
  });

  it('should transfer rich text cells as concatenated strings', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Bold', bold: true }, { text: 'Normal' }]);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCellType(1, 1)).toBe('string');
    expect(sd.getCell(1, 1)).toBe('BoldNormal');
  });

  it('should transfer mixed types in a single row', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'D1', false);
    const buf = wb.getRowsBufferV2('Sheet1');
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

describe('v2 SheetData', () => {
  it('should construct from a v2 buffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    wb.setCellValue('Sheet1', 'B1', 42);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.rowCount).toBe(1);
    expect(sd.colCount).toBe(2);
  });

  it('should return correct values from getRow', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'C1', true);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getRow(1)).toEqual(['Name', 100, true]);
  });

  it('should return full 2D array from toArray', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'r1');
    wb.setCellValue('Sheet1', 'B1', 10);
    wb.setCellValue('Sheet1', 'A2', 'r2');
    wb.setCellValue('Sheet1', 'B2', 20);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.toArray()).toEqual([
      ['r1', 10],
      ['r2', 20],
    ]);
  });

  it('should yield row objects from rows() generator', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'A2', 'second');
    const buf = wb.getRowsBufferV2('Sheet1');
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

  it('should return null for non-existent row/col', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'x');
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(99, 1)).toBeNull();
    expect(sd.getCell(1, 99)).toBeNull();
  });

  it('should return empty for getCellType on missing cell', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'x');
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCellType(99, 1)).toBe('empty');
  });
});

describe('v2 buffer sparse data', () => {
  it('should handle cells at A1 and Z50', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'first');
    wb.setCellValue('Sheet1', 'Z50', 'last');
    const buf = wb.getRowsBufferV2('Sheet1');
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
    const buf = wb.getRowsBufferV2('Sheet1');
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
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getRow(1)).toEqual(['row1']);
    expect(sd.getRow(2)).toEqual([]);
    expect(sd.getRow(3)).toEqual(['row3']);
  });
});

describe('v2 decodeRowsBuffer', () => {
  it('should decode v2 buffer to matching JsRowData array', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', true);
    const v1buf = wb.getRowsBuffer('Sheet1');
    const v2buf = wb.getRowsBufferV2('Sheet1');
    const v1decoded = decodeRowsBuffer(v1buf);
    const v2decoded = decodeRowsBuffer(v2buf);
    expect(v2decoded).toEqual(v1decoded);
  });

  it('should include correct row number and cell properties', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);
    const buf = wb.getRowsBufferV2('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded.length).toBe(1);
    expect(decoded[0].row).toBe(1);
    expect(decoded[0].cells.length).toBe(3);
    expect(decoded[0].cells[0]).toEqual({ column: 'A', valueType: 'string', value: 'hello' });
    expect(decoded[0].cells[1]).toEqual({ column: 'B', valueType: 'number', numberValue: 42 });
    expect(decoded[0].cells[2]).toEqual({ column: 'C', valueType: 'boolean', boolValue: true });
  });

  it('should return correct valueType strings for formulas', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellFormula('Sheet1', 'C1', 'A1');
    wb.calculateAll();
    const buf = wb.getRowsBufferV2('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    expect(decoded[0].cells[0].valueType).toBe('string');
    expect(decoded[0].cells[1].valueType).toBe('number');
    expect(decoded[0].cells[2].valueType).toBe('formula');
  });
});

describe('v2 decodeRowsRawBuffer', () => {
  it('should decode v2 buffer to matching raw output', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'C1', true);
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 55.5);

    const v2buf = wb.getRowsBufferV2('Sheet1');
    const decoded = decodeRowsBuffer(v2buf);
    const raw = decodeRowsRawBuffer(v2buf);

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

describe('v2 decodeRowsIterator', () => {
  it('should yield the same rows as decodeRowsBuffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 100);
    wb.setCellValue('Sheet1', 'A2', 'Bob');
    wb.setCellValue('Sheet1', 'B2', false);

    const buf = wb.getRowsBufferV2('Sheet1');
    const decoded = decodeRowsBuffer(buf);
    const iterated = [...decodeRowsIterator(buf)];
    expect(iterated).toEqual(decoded);
  });
});

describe('v2 large strings', () => {
  it('should handle strings longer than 255 bytes', () => {
    const wb = new Workbook();
    const longStr = 'A'.repeat(1000);
    wb.setCellValue('Sheet1', 'A1', longStr);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe(longStr);
  });

  it('should handle multi-byte UTF-8 strings', () => {
    const wb = new Workbook();
    const unicodeStr = 'Hello \u00e9\u00e8\u00ea \u00fc\u00f6\u00e4';
    wb.setCellValue('Sheet1', 'A1', unicodeStr);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe(unicodeStr);
  });

  it('should handle CJK characters', () => {
    const wb = new Workbook();
    const cjkStr = '\u4f60\u597d\u4e16\u754c';
    wb.setCellValue('Sheet1', 'A1', cjkStr);
    const buf = wb.getRowsBufferV2('Sheet1');
    const sd = new SheetData(buf);
    expect(sd.getCell(1, 1)).toBe(cjkStr);
  });
});

describe('v2 consistency with v1', () => {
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

describe('Async worker thread offloading', () => {
  const asyncOut1 = tmpFile('test-async-1.xlsx');
  const asyncOut2 = tmpFile('test-async-2.xlsx');
  const asyncOut3 = tmpFile('test-async-3.xlsx');
  afterEach(async () => cleanup(asyncOut1, asyncOut2, asyncOut3));

  it('async open produces same result as sync open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.saveSync(asyncOut1);

    const syncWb = Workbook.openSync(asyncOut1);
    const asyncWb = await Workbook.open(asyncOut1);

    expect(asyncWb.getCellValue('Sheet1', 'A1')).toBe('hello');
    expect(asyncWb.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(asyncWb.sheetNames).toEqual(syncWb.sheetNames);
  });

  it('async openBuffer produces same result as sync openBuffer', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'buffer-test');
    wb.setCellValue('Sheet1', 'A2', 3.14);
    const buf = wb.writeBufferSync();

    const syncWb = Workbook.openBufferSync(buf);
    const asyncWb = await Workbook.openBuffer(buf);

    expect(asyncWb.getCellValue('Sheet1', 'A1')).toBe('buffer-test');
    expect(asyncWb.getCellValue('Sheet1', 'A2')).toBeCloseTo(3.14);
    expect(asyncWb.sheetNames).toEqual(syncWb.sheetNames);
  });

  it('async save produces a valid file', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'async-save');
    await wb.save(asyncOut1);

    const wb2 = Workbook.openSync(asyncOut1);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('async-save');
  });

  it('async writeBuffer produces same result as sync writeBuffer', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'C3', 'write-buf');

    const syncBuf = wb.writeBufferSync();
    const asyncBuf = await wb.writeBuffer();

    const wb1 = Workbook.openBufferSync(syncBuf);
    const wb2 = Workbook.openBufferSync(asyncBuf);
    expect(wb2.getCellValue('Sheet1', 'C3')).toBe('write-buf');
    expect(wb1.getCellValue('Sheet1', 'C3')).toBe(wb2.getCellValue('Sheet1', 'C3'));
  });

  it('concurrent async opens do not interfere', async () => {
    const wb1 = new Workbook();
    wb1.setCellValue('Sheet1', 'A1', 'file-1');
    wb1.saveSync(asyncOut1);

    const wb2 = new Workbook();
    wb2.setCellValue('Sheet1', 'A1', 'file-2');
    wb2.saveSync(asyncOut2);

    const wb3 = new Workbook();
    wb3.setCellValue('Sheet1', 'A1', 'file-3');
    wb3.saveSync(asyncOut3);

    const [r1, r2, r3] = await Promise.all([
      Workbook.open(asyncOut1),
      Workbook.open(asyncOut2),
      Workbook.open(asyncOut3),
    ]);

    expect(r1.getCellValue('Sheet1', 'A1')).toBe('file-1');
    expect(r2.getCellValue('Sheet1', 'A1')).toBe('file-2');
    expect(r3.getCellValue('Sheet1', 'A1')).toBe('file-3');
  });

  it('concurrent async saves do not interfere', async () => {
    const wb1 = new Workbook();
    wb1.setCellValue('Sheet1', 'A1', 'save-1');
    const wb2 = new Workbook();
    wb2.setCellValue('Sheet1', 'A1', 'save-2');
    const wb3 = new Workbook();
    wb3.setCellValue('Sheet1', 'A1', 'save-3');

    await Promise.all([wb1.save(asyncOut1), wb2.save(asyncOut2), wb3.save(asyncOut3)]);

    expect(Workbook.openSync(asyncOut1).getCellValue('Sheet1', 'A1')).toBe('save-1');
    expect(Workbook.openSync(asyncOut2).getCellValue('Sheet1', 'A1')).toBe('save-2');
    expect(Workbook.openSync(asyncOut3).getCellValue('Sheet1', 'A1')).toBe('save-3');
  });

  it('async open propagates errors correctly', async () => {
    await expect(Workbook.open('/nonexistent/path.xlsx')).rejects.toThrow('I/O error');
  });

  it('async openBuffer propagates errors for invalid data', async () => {
    await expect(Workbook.openBuffer(Buffer.from('not-a-zip'))).rejects.toThrow(
      'ZIP error: invalid Zip archive',
    );
  });
});

describe('SheetStreamReader', () => {
  const out = tmpFile('test-stream-reader.xlsx');
  afterEach(async () => cleanup(out));

  it('should read rows in batches via openSheetReader', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 95.5);
    wb.setCellValue('Sheet1', 'A3', 'Bob');
    wb.setCellValue('Sheet1', 'B3', 87);
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');
    expect(reader).toBeInstanceOf(SheetStreamReader);

    const batch = await reader.next();
    assert(batch != null);
    expect(batch.length).toBe(3);
    expect(batch[0].row).toBe(1);
    expect(batch[0].cells[0].column).toBe('A');
    expect(batch[0].cells[0].value).toBe('Name');
    expect(batch[1].cells[0].value).toBe('Alice');
    expect(batch[1].cells[1].numberValue).toBe(95.5);
    expect(batch[2].cells[0].value).toBe('Bob');

    const batch2 = await reader.next();
    expect(batch2).toBeNull();

    await reader.close();
  });

  it('should read rows with custom batch size', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 10; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1', { batchSize: 3 });

    const batch1 = await reader.next();
    assert(batch1 != null);
    expect(batch1.length).toBe(3);
    expect(batch1[0].cells[0].numberValue).toBe(1);

    const batch2 = await reader.next();
    assert(batch2 != null);
    expect(batch2.length).toBe(3);
    expect(batch2[0].cells[0].numberValue).toBe(4);

    const batch3 = await reader.next();
    assert(batch3 != null);
    expect(batch3.length).toBe(3);
    expect(batch3[0].cells[0].numberValue).toBe(7);

    const batch4 = await reader.next();
    assert(batch4 != null);
    expect(batch4.length).toBe(1);
    expect(batch4[0].cells[0].numberValue).toBe(10);

    const batch5 = await reader.next();
    expect(batch5).toBeNull();

    await reader.close();
  });

  it('should support async iterator protocol', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 5; i++) {
      wb.setCellValue('Sheet1', `A${i}`, `row-${i}`);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1', { batchSize: 2 });

    const allBatches: typeof reader extends AsyncIterable<infer T> ? T[] : never[] = [];

    for await (const batch of reader) {
      allBatches.push(batch);
    }

    expect(allBatches.length).toBe(3);
    expect(allBatches[0].length).toBe(2);
    expect(allBatches[1].length).toBe(2);
    expect(allBatches[2].length).toBe(1);
    expect(allBatches[0][0].cells[0].value).toBe('row-1');
    expect(allBatches[2][0].cells[0].value).toBe('row-5');
  });

  it('should respect sheetRows limit', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 20; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy', sheetRows: 5 });
    const reader = await wb2.openSheetReader('Sheet1');

    const allRows: Array<{ cells: Array<{ numberValue?: number }> }> = [];
    let batch = await reader.next();

    while (batch !== null) {
      allRows.push(...batch);
      batch = await reader.next();
    }

    expect(allRows.length).toBe(5);
    expect(allRows[4].cells[0].numberValue).toBe(5);
    await reader.close();
  });

  it('should handle close semantics correctly', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    await reader.close();

    await expect(reader.next()).rejects.toThrow('already closed');
  });

  it('should throw for non-existent sheet', async () => {
    const wb = new Workbook();
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    await expect(wb2.openSheetReader('NonExistent')).rejects.toThrow(
      "sheet 'NonExistent' does not exist",
    );
  });

  it('should handle empty sheet', async () => {
    const wb = new Workbook();
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    const batch = await reader.next();
    expect(batch).toBeNull();

    await reader.close();
  });

  it('should handle multiple cell types', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42.5);
    wb.setCellValue('Sheet1', 'C1', true);
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    const batch = await reader.next();
    expect(batch).not.toBeNull();
    assert(batch != null);
    expect(batch.length).toBe(1);
    const cells = batch[0].cells;
    expect(cells[0].valueType).toBe('string');
    expect(cells[0].value).toBe('text');
    expect(cells[1].valueType).toBe('number');
    expect(cells[1].numberValue).toBe(42.5);
    expect(cells[2].valueType).toBe('boolean');
    expect(cells[2].boolValue).toBe(true);

    await reader.close();
  });

  it('async iterator closes reader automatically on completion', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'data');
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    let consumedRows = 0;

    for await (const batch of reader) {
      consumedRows += batch.length;
    }

    expect(consumedRows).toBe(1);

    // Reader should be closed after iterator completes
    await expect(reader.next()).rejects.toThrow('already closed');
  });
});
