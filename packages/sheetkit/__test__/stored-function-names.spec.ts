import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { entryText, readZip } from './helpers/zip.js';

// Rust and Node.js store a function newer than Excel 2007 under the name that
// Excel needs. The Rust tests cover the names themselves.
const plain = 'IFS(1,XOR(TRUE,FALSE))';
const stored = '_xlfn.IFS(1,_xlfn.XOR(TRUE,FALSE))';

function sheetXml(wb: Workbook, index: number): string {
  return entryText(readZip(wb.writeBufferSync()), `xl/worksheets/sheet${index}.xml`);
}

describe('stored function names', () => {
  it('get their prefix from every cell setter', () => {
    const wb = new Workbook();
    wb.setCellFormula('Sheet1', 'A1', plain);
    wb.setCellValue('Sheet1', 'A2', { type: 'formula', formula: plain });
    wb.setCellValues('Sheet1', [{ cell: 'A3', value: { type: 'formula', formula: plain } }]);
    wb.setSheetData('Sheet1', [[{ type: 'formula', formula: plain }]], 'A4');
    wb.setRowValues('Sheet1', 5, 'A', [{ type: 'formula', formula: plain }]);
    wb.fillFormula('Sheet1', 'A6:A7', plain);

    const xml = sheetXml(wb, 1);
    expect(xml.split(`<f>${stored}</f>`)).toHaveLength(8);
    expect(wb.getCellValue('Sheet1', 'A1')).toMatchObject({ formula: stored });
  });

  it('get their prefix from the stream writer, names, and validations', () => {
    const wb = new Workbook();
    const writer = wb.newStreamWriter('Rows');
    writer.writeRow(1, [{ type: 'formula', formula: plain }]);
    wb.applyStreamWriter(writer);
    wb.setDefinedName({ name: 'Newer', value: plain });
    wb.addDataValidation('Sheet1', {
      sqref: 'B1',
      validationType: 'custom',
      formula1: plain,
    });

    expect(sheetXml(wb, 2)).toContain(`<f>${stored}</f>`);
    expect(sheetXml(wb, 1)).toContain(`<formula1>${stored}</formula1>`);
    expect(wb.getDefinedName('Newer')?.value).toBe(stored);
  });

  it('calculate the same in both forms', () => {
    const wb = new Workbook();
    wb.setCellFormula('Sheet1', 'A1', 'IFNA(#N/A,CONCAT("a","b"))');
    wb.calculateAll();
    expect(wb.evaluateFormula('Sheet1', 'A1')).toBe('ab');
  });
});
