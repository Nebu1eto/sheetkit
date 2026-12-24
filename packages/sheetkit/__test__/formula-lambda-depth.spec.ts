import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { isWasmBinding } from './helpers/binding.js';
import { captureError } from './helpers/errors.js';
import { COUNTING_LAMBDAS, defineLambdas, TOO_DEEP_CALLS } from './helpers/lambdas.js';

function lambdaWorkbook(): Workbook {
  const workbook = new Workbook();

  defineLambdas(workbook);

  return workbook;
}

/** On WebAssembly a trap would make every later call throw. */
function expectUsable(workbook: Workbook): void {
  expect(workbook.evaluateFormula('Sheet1', 'Count1(10)')).toBe(10);
  expect(new Workbook().evaluateFormula('Sheet1', '1+1')).toBe(2);
}

/** Lambdas that call themselves in functions that fill arrays, and their deepest recursions. */
const DEEPEST_IN_ARRAYS = [
  ['InMap1', 'SUM(MAP(n,LAMBDA(a,1+InMap1(a-1))))', { wasm: 12, node: 77 }],
  ['InReduce1', 'REDUCE(0,n,LAMBDA(a,b,1+InReduce1(b-1)))', { wasm: 15, node: 111 }],
  ['InScan1', 'SUM(SCAN(0,n,LAMBDA(a,b,1+InScan1(b-1))))', { wasm: 12, node: 77 }],
  ['InByrow1', 'SUM(BYROW(n,LAMBDA(r,1+InByrow1(r-1))))', { wasm: 12, node: 77 }],
  ['InBycol1', 'SUM(BYCOL(n,LAMBDA(c,1+InBycol1(c-1))))', { wasm: 12, node: 77 }],
  ['InMakearray1', 'SUM(MAKEARRAY(1,1,LAMBDA(r,c,1+InMakearray1(n-1))))', { wasm: 12, node: 77 }],
] as const;

describe('recursion of lambdas', () => {
  it.each(Object.keys(COUNTING_LAMBDAS))(
    'of %s goes as deep as Excel was measured to go',
    (name) => {
      expect(lambdaWorkbook().evaluateFormula('Sheet1', `${name}(5000)`)).toBe(5_000);
    },
  );

  it.each(TOO_DEEP_CALLS)('ends %s with an error that leaves the module usable', (formula) => {
    const workbook = lambdaWorkbook();

    for (const evaluate of [
      () => workbook.evaluateFormula('Sheet1', formula),
      () => workbook.evaluateFormulaArray('Sheet1', formula),
    ]) {
      expect(captureError(evaluate).message).toContain('a recursion this deep');
    }

    expectUsable(workbook);
  });

  it('does not keep calculateAll from calculating the other cells', () => {
    const workbook = lambdaWorkbook();

    for (const [index, formula] of TOO_DEEP_CALLS.entries()) {
      workbook.setCellFormula('Sheet1', `A${index + 1}`, formula);
    }

    workbook.setCellFormula('Sheet1', 'B1', 'Count1(10)');
    workbook.calculateAll();
    expect(workbook.getCellValue('Sheet1', 'B1')).toMatchObject({
      result: { valueType: 'number', numberValue: 10 },
    });
    expectUsable(workbook);
  });

  it.each(DEEPEST_IN_ARRAYS)('of %s in %s ends at a fixed depth', (name, call, deepest) => {
    const workbook = lambdaWorkbook();
    const depth = isWasmBinding ? deepest.wasm : deepest.node;

    workbook.setDefinedName({ name, value: `LAMBDA(n,IF(n=0,0,${call}))` });

    expect(workbook.evaluateFormula('Sheet1', `${name}(${depth})`)).toBe(depth);
    expect(
      captureError(() => workbook.evaluateFormula('Sheet1', `${name}(${depth + 1})`)).message,
    ).toContain('a recursion this deep');
    expectUsable(workbook);
  });

  it('nests calls in the text of a formula', () => {
    const formula = `${'LAMBDA(x,x+1)('.repeat(50)}0${')'.repeat(50)}`;

    expect(new Workbook().evaluateFormula('Sheet1', formula)).toBe(50);
  });
});

/** Parts of a formula that are repeated around 1, with the levels of nesting that each has. */
const NESTED = [
  ['(', ')', 1],
  ['-(', ')', 2],
  ['1+(', ')', 1],
  ['ABS(', ')', 1],
  ['SUM({1,2}*', ')', 1],
  ['1+SUM(', ',{1,2})', 1],
  ['IF(TRUE,', ')', 1],
  ['IFERROR(', ',{1,2})', 1],
  ['IFNA(', ',0)', 1],
  ['IFS(TRUE,', ')', 1],
  ['SWITCH(1,1,', ')', 1],
  ['CHOOSE({1,1},', ')', 1],
  ['LET(x,', ',x)', 1],
  ['INDEX(', ',1)', 1],
  ['SORT(', ')', 1],
  ['MAP(', ',LAMBDA(a,a+1))', 1],
  ['SUM(MAP({1,2},LAMBDA(a,', ')))', 3],
  ['REDUCE(0,{1,2},LAMBDA(a,b,', '))', 2],
  ['SUM(SCAN(0,{1,2},LAMBDA(a,b,', ')))', 3],
  ['SUM(BYROW({1;2},LAMBDA(r,', ')))', 3],
  ['SUM(BYCOL({1,2},LAMBDA(c,', ')))', 3],
  ['SUM(MAKEARRAY(1,1,LAMBDA(r,c,', ')))', 3],
] as const;

describe('nesting in the text of a formula', () => {
  it.each(NESTED)('%s 1 %s ends with a value or an error', (open, close, levels) => {
    const workbook = lambdaWorkbook();

    for (const depth of [32, 64, 100, 126, 128, 1_000]) {
      // The calls in a lambda double with each level.
      const count = Math.floor(depth / levels);
      const formula = `${open.repeat(count)}1${close.repeat(count)}`;

      for (const evaluate of [
        () => workbook.evaluateFormula('Sheet1', formula, { operationEvaluationSteps: 1_000_000 }),
        () =>
          workbook.evaluateFormulaArray('Sheet1', formula, { operationEvaluationSteps: 1_000_000 }),
      ]) {
        let outcome = 'a value';

        try {
          evaluate();
        } catch (error) {
          outcome = String(error);
        }

        expect(outcome, `${depth}`).toMatch(
          /^a value$|resource limit exceeded|a recursion this deep/,
        );
      }
    }

    expectUsable(workbook);
  });
});

/** 1 inside the calls that each pair of a text and a count opens, the outermost first. */
function nested(...parts: readonly (readonly [open: string, count: number])[]): string {
  const opened = parts.map(([open, count]) => open.repeat(count)).join('');

  return `${opened}1${')'.repeat(opened.split('(').length - 1)}`;
}

/** The value of `formula`, or the error that it throws, as a text. */
function outcomeOf(workbook: Workbook, formula: string): string {
  try {
    return String(workbook.evaluateFormula('Sheet1', formula));
  } catch (error) {
    return String(error);
  }
}

/**
 * Formulas that weigh more than 2,600 on WebAssembly, with the weight at which each ends.
 * The first five end at different frames, so that a change of any weight changes one of
 * them. The weights of cell reads do not show here: a cell is calculated on its own when
 * there is no room for it.
 */
const PAST_WEIGHT_LIMIT = [
  ['a function body', nested(['SUM(', 8], ['1+SUM(', 52]), 2_604],
  ['an operator', nested(['SUM(', 12], ['1+SUM(', 51]), 2_608],
  ['a left operand', nested(['SUM(', 2], ['1+SUM(', 55]), 2_604],
  ['an expression in a right operand', nested(['SUM(', 4], ['1+SUM(', 54]), 2_606],
  ['56 levels of 1+SUM(', nested(['1+SUM(', 56]), 2_603],
  ['an array operand', nested(['SUM({1,2}*', 43]), 2_610],
  ['a function that evaluates its arguments itself', nested(['IF({1,1},', 37]), 2_620],
  ['37 levels of LET', `${'LET(x,'.repeat(37)}1${',x)'.repeat(37)}`, 2_620],
  ['37 levels of MAP', `${'MAP('.repeat(37)}1${',LAMBDA(a,a+1))'.repeat(37)}`, 2_620],
  ['85 levels of the call of a LAMBDA', `${'LAMBDA(x,x+1)('.repeat(85)}1${')'.repeat(85)}`, 2_620],
] as const;

describe('the limits of nesting', () => {
  it.each(PAST_WEIGHT_LIMIT)('end %s on WebAssembly only', (_name, formula, observed) => {
    const workbook = lambdaWorkbook();

    expect(outcomeOf(workbook, formula)).toMatch(
      isWasmBinding
        ? `dimension=nesting_depth limit=2600 observed=${observed} stage=calculate`
        : /^\d+$/,
    );
    expectUsable(workbook);
  });

  it('allow 55 levels of 1+SUM( on WebAssembly and 127 in Node.js', () => {
    const depth = isWasmBinding ? 55 : 127;

    expect(new Workbook().evaluateFormula('Sheet1', nested(['1+SUM(', depth]))).toBe(depth + 1);
  });

  it.each([
    ['LET(x,', ',x)', { wasm: 36, node: 127 }, 0],
    ['MAP(', ',LAMBDA(a,a+1))', { wasm: 36, node: 126 }, 1],
    ['LAMBDA(x,x+1)(', ')', { wasm: 84, node: 126 }, 1],
  ] as const)('are fixed for %s 1 %s', (open, close, deepest, added) => {
    const workbook = lambdaWorkbook();
    const depth = isWasmBinding ? deepest.wasm : deepest.node;
    const formula = (levels: number): string => open.repeat(levels) + 1 + close.repeat(levels);

    expect(workbook.evaluateFormula('Sheet1', formula(depth))).toBe(1 + added * depth);
    expect(outcomeOf(workbook, formula(depth + 1))).toContain('dimension=nesting_depth');
    expectUsable(workbook);
  });

  it.each([
    ['REDUCE(0,1,LAMBDA(a,b,', { wasm: 28, node: 63 }],
    ['SUM(MAP(1,LAMBDA(a,', { wasm: 21, node: 42 }],
  ] as const)('are fixed for %s in the body of a lambda', (open, deepest) => {
    const workbook = lambdaWorkbook();
    const depth = isWasmBinding ? deepest.wasm : deepest.node;

    expect(outcomeOf(workbook, nested([open, depth]))).toBe('1');
    expect(outcomeOf(workbook, nested([open, depth + 1]))).toContain(
      isWasmBinding ? 'a recursion this deep' : 'dimension=nesting_depth limit=128',
    );
    expectUsable(workbook);
  });

  it('allow 127 levels of functions', () => {
    const workbook = new Workbook();

    expect(workbook.evaluateFormula('Sheet1', nested(['SUM(', 127]))).toBe(1);
    expect(
      captureError(() => workbook.evaluateFormula('Sheet1', nested(['SUM(', 128]))).message,
    ).toContain('limit=128 observed=129 stage=parse');
  });

  it('count the call of a lambda', () => {
    const workbook = lambdaWorkbook();

    // One unit more or less for each of the 20 calls would move the end.
    const formula = (levels: number): string =>
      nested(['REDUCE(0,1,LAMBDA(a,b,', 20], ['LET(x,1,', 1], ['ABS(', levels]);

    expect(outcomeOf(workbook, formula(23))).toBe('1');
    expect(outcomeOf(workbook, formula(24))).toMatch(
      isWasmBinding ? 'a recursion this deep' : /^1$/,
    );
    expectUsable(workbook);
  });
});

/** Longest text of a formula in bytes. */
const LONGEST_TEXT = 32_768;

/** Texts that are repeated up to the longest formula: before a tail, or after A1. */
const REPEATED_BEFORE = [
  '#REF!D!',
  'D!#REF!',
  '@',
  '-',
  '(',
  'F(',
  'SUM (',
  '{',
  '[',
  'T[',
  "'",
  '"',
  'LAMBDA(',
  'LET(x,',
];

const REPEATED_AFTER = ['%', '#', '()', '(1)', ':A1', ' A1', ',A1', '+1'];

describe('texts at the input limit', () => {
  const filled = (unit: string, other: string): string =>
    unit.repeat(Math.floor((LONGEST_TEXT - other.length) / unit.length));

  it.each([
    ...REPEATED_BEFORE.flatMap((unit) =>
      ['', '#REF!A1'].map((tail) => [unit, `before '${tail}'`, filled(unit, tail) + tail] as const),
    ),
    ...REPEATED_AFTER.map((unit) => [unit, 'after A1', `A1${filled(unit, 'A1')}`] as const),
  ])('of %s %s end with a value or an error', (_unit, _place, text) => {
    const workbook = lambdaWorkbook();

    expect(outcomeOf(workbook, text)).not.toMatch(/trapped|RuntimeError|RangeError/);
    expectUsable(workbook);
  });
});

describe('depth of references', () => {
  it.each([
    ['ordinary formulas', (row: number) => `A${row + 1}+1`],
    ['array functions', (row: number) => `SUM(A${row + 1}*{1,0})+1`],
    ['lambdas', (row: number) => `LAMBDA(x,x+1)(A${row + 1})`],
    ['calculated references', (row: number) => `OFFSET(A${row},1,0)+1`],
    ['references in a text', (row: number) => `INDIRECT("A${row + 1}")+1`],
  ])(
    '100,000 cells of %s',
    (_name, formulaOf) => {
      const workbook = new Workbook();
      const links = 100_000;

      workbook.setCellValues(
        'Sheet1',
        Array.from({ length: links }, (_, index) => ({
          cell: `A${index + 1}`,
          value: { type: 'formula', formula: formulaOf(index + 1) },
        })),
      );
      workbook.setCellValue('Sheet1', `A${links + 1}`, 0);

      expect(workbook.evaluateFormula('Sheet1', 'A1')).toBe(links);
      workbook.calculateAll();
      expect(workbook.getCellValue('Sheet1', 'A1')).toMatchObject({
        result: { valueType: 'number', numberValue: links },
      });
    },
    60_000,
  );

  it('names that refer to one another end with a value or an error', () => {
    const workbook = lambdaWorkbook();

    workbook.setDefinedName({ name: 'Link0', value: '0' });

    for (let link = 1; link <= 2_000; link++) {
      workbook.setDefinedName({ name: `Link${link}`, value: `(Link${link - 1}+1)` });
    }

    expect(workbook.evaluateFormula('Sheet1', 'Link30')).toBe(30);

    for (const link of [60, 63, 64, 65, 100, 126, 127, 128, 129, 1_000, 2_000]) {
      let outcome: string;

      try {
        outcome = String(workbook.evaluateFormula('Sheet1', `Link${link}`));
      } catch (error) {
        outcome = String(error);
      }

      expect(outcome).toMatch(new RegExp(`^${link}$|resource limit exceeded.*nesting_depth`));
    }

    expectUsable(workbook);
  });
});

describe('the largest arrays', () => {
  it.each([
    ['SUM(SEQUENCE(1048576,2))', 2_199_024_304_128],
    ['SUM(SEQUENCE(1024,2048)*2)', 4_398_048_608_256],
    ['SUM(MAKEARRAY(1024,2048,LAMBDA(r,c,1)))', 2_097_152],
    ['SUM(MAP(SEQUENCE(1024,1024),LAMBDA(a,1)))', 1_048_576],
    ['SUM(SCAN(0,SEQUENCE(1024,1024),LAMBDA(a,b,1)))', 1_048_576],
    ['INDEX(SORT(SEQUENCE(1048576,2),1,-1),1,1)', 2_097_151],
    ['ROWS(UNIQUE(SEQUENCE(1048576)))', 1_048_576],
    ['SUM(TRANSPOSE(SEQUENCE(16384,128)))', 2_199_024_304_128],
  ])(
    '%s',
    (formula, expected) => {
      const workbook = new Workbook();

      expect(workbook.evaluateFormula('Sheet1', formula)).toBe(expected);
      expect(workbook.evaluateFormulaArray('Sheet1', formula)).toEqual([[expected]]);
    },
    60_000,
  );

  it('of repeated rows inside a function leave the module usable', () => {
    const workbook = lambdaWorkbook();
    const formula = 'SUM(AGGREGATE(EXPAND("a",900,{1,2;3,4},0),6,A1:A6,A5:A6))';
    let outcome = 'a value';

    try {
      workbook.evaluateFormula('Sheet1', formula);
    } catch (error) {
      outcome = String(error);
    }

    expect(outcome).not.toContain('trapped');
    expectUsable(workbook);
  });

  it('come back to JavaScript, and one more element is an error', () => {
    const workbook = lambdaWorkbook();
    const rows = workbook.evaluateFormulaArray('Sheet1', 'SEQUENCE(1024,2048)');

    expect(rows).toHaveLength(1_024);
    expect(rows.at(-1)?.at(-1)).toBe(2_097_152);

    for (const formula of ['SEQUENCE(1048576,3)', 'SEQUENCE(1048576,16384)', 'A1:XFD1048576*1']) {
      captureError(() => workbook.evaluateFormulaArray('Sheet1', formula));
      expectUsable(workbook);
    }
  }, 60_000);
});
