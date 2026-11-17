import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureResourceLimitError } from './helpers/errors.js';

/** Data on Sheet1 and Sheet2; the formulas read it from the Calc sheet. */
function lookupWorkbook(): Workbook {
  const workbook = new Workbook();
  workbook.newSheet('Sheet2');
  workbook.newSheet('Calc');

  for (let row = 1; row <= 20; row += 1) {
    workbook.setCellValue('Sheet1', `A${row}`, `k${row % 4}`);
    workbook.setCellValue('Sheet1', `B${row}`, row);

    if (row % 3 === 0) workbook.setCellValue('Sheet1', `C${row}`, row * 10);
    workbook.setCellValue('Sheet2', `B${row}`, row / 2);
  }

  workbook.setCellValue('Sheet1', 'Z1', 7);
  workbook.setCellValue('Sheet1', 'XFD1', 9);

  return workbook;
}

/** Whole-column and whole-row formulas with the values the Rust tests assert. */
const CASES: [string, number][] = [
  ['SUM(Sheet1!B:B)', 210],
  ['SUM(Sheet1!$A:$C)', 840],
  ['SUM(Sheet1!1:1)', 17],
  ['SUM(Sheet1!$1:$3)', 52],
  ['SUM(Sheet2!B:B)', 105],
  ['SUMIF(Sheet1!A:A,"k1",Sheet1!B:B)', 45],
  ['COUNTIFS(Sheet1!A:A,"k2",Sheet1!C:C,">0")', 2],
  ['VLOOKUP("k3",Sheet1!A:C,2,FALSE)', 3],
  ['INDEX(Sheet1!B:B,MATCH("k0",Sheet1!A:A,0))', 4],
  ['COUNTA(Sheet1!1:3)', 9],
  ['ROWS(Sheet1!A:A)', 1_048_576],
  ['COLUMNS(Sheet1!1:1)', 16_384],
];

describe('whole-column and whole-row references', () => {
  it('calculate through evaluateFormula and calculateAll', () => {
    const workbook = lookupWorkbook();

    CASES.forEach(([formula, expected], index) => {
      expect(workbook.evaluateFormula('Calc', formula)).toBe(expected);
      workbook.setCellFormula('Calc', `A${index + 1}`, formula);
    });
    workbook.calculateAll();
    CASES.forEach(([formula, expected], index) => {
      expect(workbook.getCellValue('Calc', `A${index + 1}`)).toEqual({
        type: 'formula',
        formula,
        result: { valueType: 'number', numberValue: expected },
      });
    });
  });

  it('charges the area of a whole-sheet range under untrusted limits', () => {
    const source = new Workbook();
    source.setCellValue('Sheet1', 'A1', 2);
    const workbook = Workbook.openBufferSync(source.writeBufferSync());

    expect(workbook.evaluateFormula('Sheet1', 'SUM(A:A)')).toBe(2);

    const error = captureResourceLimitError(() => workbook.evaluateFormula('Sheet1', 'SUM(A:XFD)'));

    expect(error.operation).toBe('formula_calculate');
    expect(error.dimension).toBe('range_cell_count');
    expect(error.limit).toBe(268_435_456n);
    expect(error.observed).toBe(17_179_869_184n);
    expect(error.message).toBe(
      'resource limit exceeded: operation=formula_calculate category=formula ' +
        'dimension=range_cell_count limit=268435456 observed=17179869184 stage=calculate' +
        '; this is the default limit for untrusted workbooks: if the file comes from ' +
        'a trusted source, open it as trusted',
    );
  });
});
