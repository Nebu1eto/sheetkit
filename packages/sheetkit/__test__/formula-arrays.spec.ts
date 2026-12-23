import { describe, expect, it } from 'vitest';
import { type CellValue, Workbook } from '../index.js';
import { captureError, captureResourceLimitError } from './helpers/errors.js';

/** 1, 2, 3 in A1:A3 and 10, a text, true in B1:B3 of Sheet1. */
function dataWorkbook(): Workbook {
  const workbook = new Workbook();
  workbook.setSheetData('Sheet1', [
    [1, 10],
    [2, 'x'],
    [3, true],
  ]);

  return workbook;
}

/** Formulas and elements that tests/formula_multi_cell_arrays.rs asserts too. */
const CASES: [string, CellValue[][]][] = [
  ['1+1', [[2]]],
  ['SUM(A1:A3*2)', [[12]]],
  ['A1:A3*2', [[2], [4], [6]]],
  [
    'A1:A2*{1,10}',
    [
      [1, 10],
      [2, 20],
    ],
  ],
  ['INDEX(A1:A3,{3,1})', [[3, 1]]],
  [
    'B1:C2',
    [
      [10, null],
      ['x', null],
    ],
  ],
  ['B3:B3', [[true]]],
  ['1/{1,0}', [[1, '#DIV/0!']]],
  ['NOSUCH(1)', [['#NAME?']]],
];

describe('evaluateFormulaArray', () => {
  it.each(CASES)('returns every element of %s', (formula, expected) => {
    expect(dataWorkbook().evaluateFormulaArray('Sheet1', formula)).toEqual(expected);
  });

  it('returns dates like evaluateFormula', () => {
    const workbook = dataWorkbook();
    const dates = workbook.evaluateFormulaArray('Sheet1', 'DATE(2024,{1,2},1)');

    expect(dates).toEqual([
      [
        workbook.evaluateFormula('Sheet1', 'DATE(2024,1,1)'),
        workbook.evaluateFormula('Sheet1', 'DATE(2024,2,1)'),
      ],
    ]);
  });

  it('leaves evaluateFormula with one value', () => {
    expect(dataWorkbook().evaluateFormula('Sheet1', 'A1:A3*2')).toBe(2);
  });

  it('throws what evaluateFormula throws', () => {
    const workbook = dataWorkbook();

    for (const [sheet, formula] of [
      ['None', '1'],
      ['Sheet1', '1+'],
    ] as const) {
      const single = captureError(() => workbook.evaluateFormula(sheet, formula));
      const elements = captureError(() => workbook.evaluateFormulaArray(sheet, formula));

      expect(elements.message).toBe(single.message);
    }
  });

  it('applies the limits', () => {
    const workbook = dataWorkbook();

    const error = captureResourceLimitError(() =>
      workbook.evaluateFormulaArray('Sheet1', 'ROW(1:100000)', {
        operationOutputBytes: 100_000,
      }),
    );

    expect(error.dimension).toBe('output_bytes');
  });
});
