import { describe, expect, it } from 'vitest';
import { type FormulaLimits, isResourceLimitError, Workbook } from '../index.js';
import { captureError, captureResourceLimitError } from './helpers/errors.js';
import { untrustedWorkbook } from './helpers/trust.js';

const MIB = 1024 * 1024;
const GIB = 1024 * MIB;

/** Hard ceiling of every FormulaLimits field, as validated by the Rust core. */
const CEILINGS: Required<FormulaLimits> = {
  perFormulaInputBytes: 65_536,
  perFormulaNestingDepth: 128,
  perFormulaBinaryChainDepth: 4_096,
  perFormulaTokens: 65_536,
  perFormulaAstNodes: 32_768,
  perFormulaReadBytes: 4 * GIB,
  perFormulaOutputBytes: 64 * MIB,
  operationInputBytes: 4 * GIB,
  operationTokens: 2 ** 32,
  operationAstNodes: 2 ** 26,
  operationRangeCells: 2 ** 32,
  operationDependencyEdges: 2 ** 30,
  operationReadyQueueOps: 2 ** 25,
  operationEvaluationSteps: 2 ** 30,
  operationMatchWork: 2 ** 36,
  operationOutputBytes: 16 * GIB,
  operationReadBytes: 64 * GIB,
};

/** A workbook whose A1 holds a six-byte string. */
function textWorkbook(): Workbook {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'abcdef');

  return workbook;
}

describe('formula limits', () => {
  it('charges cell text reads to operationReadBytes in evaluateFormula and calculateAll', () => {
    const workbook = textWorkbook();

    expect(workbook.evaluateFormula('Sheet1', 'LEN(A1)', { operationReadBytes: 6 })).toBe(6);

    const error = captureResourceLimitError(() =>
      workbook.evaluateFormula('Sheet1', 'LEN(A1)', { operationReadBytes: 5 }),
    );

    expect(error.operation).toBe('formula_calculate');
    expect(error.dimension).toBe('output_bytes');
    expect(error.limit).toBe(5n);
    expect(error.observed).toBe(6n);

    workbook.setCellFormula('Sheet1', 'B1', 'LEN(A1)');
    workbook.calculateAll({ operationReadBytes: 6 });
    expect(workbook.getCellValue('Sheet1', 'B1')).toEqual({
      type: 'formula',
      formula: 'LEN(A1)',
      result: { valueType: 'number', numberValue: 6 },
    });
    expect(
      captureResourceLimitError(() => workbook.calculateAll({ operationReadBytes: 5 })).limit,
    ).toBe(5n);
  });

  it('caps one built text value with perFormulaOutputBytes', () => {
    const workbook = new Workbook();

    expect(workbook.evaluateFormula('Sheet1', 'REPT("a",4)', { perFormulaOutputBytes: 4 })).toBe(
      'aaaa',
    );

    const error = captureResourceLimitError(() =>
      workbook.evaluateFormula('Sheet1', 'REPT("a",5)', { perFormulaOutputBytes: 4 }),
    );

    expect(error.dimension).toBe('output_bytes');
    expect(error.limit).toBe(4n);
  });

  it('caps the cell values one formula holds with perFormulaReadBytes', () => {
    const workbook = textWorkbook();

    expect(workbook.evaluateFormula('Sheet1', 'LEN(A1)', { perFormulaReadBytes: 6 })).toBe(6);

    const error = captureResourceLimitError(() =>
      workbook.evaluateFormula('Sheet1', 'LEN(A1)', { perFormulaReadBytes: 5 }),
    );

    expect(error.dimension).toBe('retained_bytes');
    expect(error.limit).toBe(5n);
  });

  it('accepts every ceiling and rejects one more with a validation error when untrusted', () => {
    const workbook = untrustedWorkbook();

    expect(workbook.trust).toBe('untrusted');

    expect(workbook.evaluateFormula('Sheet1', '1+1', CEILINGS)).toBe(2);

    for (const [name, ceiling] of Object.entries(CEILINGS)) {
      const error = captureResourceLimitError(() =>
        workbook.evaluateFormula('Sheet1', '1+1', { [name]: ceiling + 1 }),
      );

      expect(error.stage, name).toBe('validate');
      expect(error.limit, name).toBe(BigInt(ceiling));
      expect(error.observed, name).toBe(BigInt(ceiling + 1));
    }
  });

  it('accepts values above the untrusted ceilings when trusted, except the stack bounds', () => {
    const workbook = new Workbook();
    const stackBound = new Set(['perFormulaNestingDepth', 'perFormulaBinaryChainDepth']);
    const entries = Object.entries(CEILINGS);

    expect(workbook.trust).toBe('trusted');

    for (const [name, ceiling] of entries.filter(([key]) => stackBound.has(key))) {
      const error = captureResourceLimitError(() =>
        workbook.evaluateFormula('Sheet1', '1+1', { [name]: ceiling + 1 }),
      );

      expect(error.stage, name).toBe('validate');
      expect(error.limit, name).toBe(BigInt(ceiling));
    }

    for (const [name, ceiling] of entries.filter(([key]) => !stackBound.has(key))) {
      expect(workbook.evaluateFormula('Sheet1', '1+1', { [name]: ceiling + 1 }), name).toBe(2);
    }
  });

  it.each(['perFormulaReadBytes', 'perFormulaOutputBytes', 'operationReadBytes'])(
    'rejects non-finite, negative, and fractional %s values as arguments',
    (name) => {
      const workbook = new Workbook();

      for (const value of [Number.NaN, Number.POSITIVE_INFINITY, -1, 0.5]) {
        const error = captureError(() =>
          workbook.evaluateFormula('Sheet1', '1+1', { [name]: value }),
        );

        expect(isResourceLimitError(error)).toBe(false);
        expect(error.message).toContain(`${name} must be a finite non-negative safe integer`);
      }
    },
  );

  it('calculates 1,000 COUNTIF formulas over 1,000 rows under the defaults', () => {
    // The 1.0 defaults rejected this workload on dependency edges.
    const workbook = new Workbook();
    workbook.setSheetData(
      'Sheet1',
      Array.from({ length: 1_000 }, (_, row) => [row % 10 === 0 ? 'k' : 'other']),
    );

    for (let row = 1; row <= 1_000; row++) {
      workbook.setCellFormula('Sheet1', `B${row}`, 'COUNTIF(A1:A1000,"k")');
    }

    workbook.calculateAll();
    expect(workbook.getCellValue('Sheet1', 'B1000')).toEqual({
      type: 'formula',
      formula: 'COUNTIF(A1:A1000,"k")',
      result: { valueType: 'number', numberValue: 100 },
    });
  });
});
