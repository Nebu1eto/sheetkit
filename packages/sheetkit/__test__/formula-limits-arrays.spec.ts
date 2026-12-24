import { describe, expect, it } from 'vitest';
import { type FormulaLimits, Workbook } from '../index.js';
import { captureResourceLimitError } from './helpers/errors.js';

const MIB = 1024 * 1024;

/**
 * Numbers in A1:A3, chains of INDIRECT in B and of OFFSET in C, and a lambda
 * that calls itself. Opened from bytes, so that it is untrusted.
 */
function openedWorkbook(): Workbook {
  const workbook = new Workbook();

  workbook.setSheetData('Sheet1', [[1], [2], [3]]);

  for (let row = 1; row <= 200; row++) {
    workbook.setCellFormula('Sheet1', `B${row}`, `INDIRECT("B${row + 1}")`);
    workbook.setCellFormula('Sheet1', `C${row}`, `OFFSET(C${row},1,0)`);
  }

  workbook.setCellValue('Sheet1', 'B201', 7);
  workbook.setCellValue('Sheet1', 'C201', 7);
  workbook.setDefinedName({
    name: 'Holds1',
    value: 'LAMBDA(n,IF(n=0,0,LET(a,SEQUENCE(1000)+n,Holds1(n-1)+SUM(a))))',
  });

  return Workbook.openBufferSync(workbook.writeBufferSync());
}

/** A formula, the limits of the caller, and the dimension and limit of the error. */
type Refusal = [formula: string, limits: FormulaLimits, dimension: string, limit: number];

const REFUSED: Refusal[] = [
  // The most elements of one array, and of all arrays at a time.
  [
    'ROWS(REDUCE(1,SEQUENCE(40),LAMBDA(a,b,IF(ISODD(b),HSTACK(a,a),VSTACK(a,a)))))',
    {},
    'range_cell_count',
    2_097_152,
  ],
  [
    'SUM(SEQUENCE(1048576,2)*SEQUENCE(1048576,2)*SEQUENCE(1048576,2))',
    {},
    'range_cell_count',
    4_194_304,
  ],
  [
    'SUM(MAP(SEQUENCE(1024,2048),LAMBDA(a,SUM(SEQUENCE(1000)))))',
    {},
    'range_cell_count',
    4_194_304,
  ],
  ['Holds1(4900)', {}, 'range_cell_count', 4_194_304],
  // Array constants are tokens and nodes of the formula.
  ['SUM({1,2,3,4,5,6,7,8})', { perFormulaTokens: 10 }, 'token_count', 10],
  ['SUM({1,2,3,4,5,6,7,8})', { perFormulaAstNodes: 5 }, 'node_count', 5],
  // Elements that a function makes.
  ['SUM(SEQUENCE(20000))', { operationMatchWork: 100_000 }, 'match_work', 100_000],
  ['SUM(RANDARRAY(200,100))', { operationMatchWork: 100_000 }, 'match_work', 100_000],
  ['SUM(MUNIT(200))', { operationMatchWork: 100_000 }, 'match_work', 100_000],
  ['SUM(EXPAND(1,200,100,0))', { operationMatchWork: 1_000 }, 'match_work', 1_000],
  ['SUM(SORT(SEQUENCE(20000)))', { operationMatchWork: 100_000 }, 'match_work', 100_000],
  [
    'SUM(HSTACK(SEQUENCE(9000),SEQUENCE(9000)))',
    { operationMatchWork: 100_000 },
    'match_work',
    100_000,
  ],
  ['COLUMNS(TEXTSPLIT(REPT("a,",5000),","))', { operationMatchWork: 10_000 }, 'match_work', 10_000],
  // Calls.
  ...[
    'SUM(ABS(SEQUENCE(20000)))',
    'SUM(MAP(SEQUENCE(20000),LAMBDA(a,1)))',
    'SUM(MAKEARRAY(20000,1,LAMBDA(r,c,1)))',
    'SUM(SCAN(0,SEQUENCE(20000),LAMBDA(a,b,1)))',
    'SUM(BYROW(SEQUENCE(20000),LAMBDA(r,1)))',
    'SUM(BYCOL(SEQUENCE(1,16000),LAMBDA(c,1)))',
    'REDUCE(0,SEQUENCE(20000),LAMBDA(a,b,1))',
  ].map((formula): Refusal => [
    formula,
    { operationEvaluationSteps: 10_000 },
    'operation_count',
    10_000,
  ]),
  // Cells that are read.
  ['SUM(A1:A3*1)', { operationRangeCells: 2 }, 'range_cell_count', 2],
  ['SUM(OFFSET(A1,0,0,3,1))', { operationRangeCells: 2 }, 'range_cell_count', 2],
  ['SUM(INDIRECT("A1:A3"))', { operationRangeCells: 2 }, 'range_cell_count', 2],
  ['SUM(A1:A3*1)', { perFormulaReadBytes: 16 }, 'retained_bytes', 16],
  // Texts.
  [
    'REPT("abcdefgh",4000)&REPT("abcdefgh",4000)',
    { perFormulaOutputBytes: 40_000 },
    'output_bytes',
    40_000,
  ],
  [
    // The texts in arrays can take a quarter at a time.
    'SUM(LEN(REPT("x",SEQUENCE(1000))))',
    { operationOutputBytes: 100_000 },
    'output_bytes',
    25_000,
  ],
  [
    'REDUCE("x",SEQUENCE(40),LAMBDA(a,b,a&a))',
    { operationOutputBytes: 100_000 },
    'output_bytes',
    100_000,
  ],
  [
    'LEN(TEXTJOIN(",",TRUE,SEQUENCE(1000)))',
    { perFormulaOutputBytes: 1_000 },
    'output_bytes',
    1_000,
  ],
  // Chains of INDIRECT and OFFSET.
  ['B1', { operationEvaluationSteps: 100 }, 'operation_count', 100],
  ['C1', { operationEvaluationSteps: 100 }, 'operation_count', 100],
  ['B1', { operationInputBytes: 200 }, 'input_bytes', 200],
];

describe('limits of arrays, lambdas, and calculated references', () => {
  it.each(REFUSED)('%s with %o', (formula, limits, dimension, limit) => {
    const workbook = openedWorkbook();

    expect(workbook.trust).toBe('untrusted');

    for (const evaluate of [
      () => workbook.evaluateFormula('Sheet1', formula, limits),
      () => workbook.evaluateFormulaArray('Sheet1', formula, limits),
    ]) {
      const error = captureResourceLimitError(evaluate);

      expect({ dimension: error.dimension, limit: error.limit }).toEqual({
        dimension,
        limit: BigInt(limit),
      });
      expect(error).toMatchObject({ code: 'resource_limit_exceeded', category: 'formula' });
      expect(error.observed).toBeGreaterThan(error.limit);
      expect(error.message).toContain(`dimension=${dimension} limit=${limit} `);
    }

    expect(workbook.evaluateFormulaArray('Sheet1', 'A1:A3*2')).toEqual([[2], [4], [6]]);
  });

  it('stops calculateAll, which changes no cell, and works with larger limits', () => {
    const workbook = openedWorkbook();

    workbook.setCellFormula('Sheet1', 'D1', 'SUM(A1:A3*{2,3})');
    workbook.setCellFormula('Sheet1', 'D2', 'SUM(MAP(SEQUENCE(20000),LAMBDA(a,1)))');

    const before = workbook.getRows('Sheet1');

    const error = captureResourceLimitError(() =>
      workbook.calculateAll({ operationEvaluationSteps: 10_000 }),
    );

    expect(error).toMatchObject({ operation: 'formula_calculate', limit: 10_000n });
    expect(workbook.getRows('Sheet1')).toEqual(before);

    workbook.calculateAll({ perFormulaReadBytes: 16 * MIB });

    for (const [cell, numberValue] of [
      ['B1', 7],
      ['C1', 7],
      ['D1', 5],
      ['D2', 20_000],
    ] as const) {
      expect(workbook.getCellValue('Sheet1', cell), cell).toMatchObject({
        result: { valueType: 'number', numberValue },
      });
    }
  });
});
