import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

/** Lambdas that call themselves, all but the first without an end. */
const RECURSIVE_NAMES = {
  Count1: 'LAMBDA(n,IF(n=0,0,1+Count1(n-1)))',
  Endless1: 'LAMBDA(n,Endless1(n+1))',
  InError1: 'LAMBDA(n,IFERROR(InError1(n+1),0))',
  // Calls in the functions below nest on the native stack.
  InMap1: 'LAMBDA(n,SUM(MAP(n+1,LAMBDA(a,InMap1(a)))))',
  InReduce1: 'LAMBDA(n,REDUCE(n,{1,2},LAMBDA(a,b,ABS(-(1+InReduce1(a))))))',
  InRow1: 'LAMBDA(n,SUM(BYROW({1,2},LAMBDA(r,CHOOSE(1,SWITCH(1,1,InRow1(n+1)))))))',
};

const ENDLESS = ['Endless1(1)', 'InError1(1)', 'InMap1(1)', 'InReduce1(1)', 'InRow1(1)'];

function lambdaWorkbook(): Workbook {
  const workbook = new Workbook();

  for (const [name, value] of Object.entries(RECURSIVE_NAMES)) {
    workbook.setDefinedName({ name, value });
  }

  return workbook;
}

describe('recursion of lambdas', () => {
  it('goes as deep as Excel was measured to go', () => {
    expect(lambdaWorkbook().evaluateFormula('Sheet1', 'Count1(5000)')).toBe(5000);
  });

  it.each(ENDLESS)('ends %s with an error that leaves the module usable', (formula) => {
    const workbook = lambdaWorkbook();

    expect(captureError(() => workbook.evaluateFormula('Sheet1', formula)).message).toContain(
      'a recursion this deep',
    );
    expect(workbook.evaluateFormula('Sheet1', 'Count1(10)')).toBe(10);
    expect(new Workbook().evaluateFormula('Sheet1', '1+1')).toBe(2);
  });

  it('does not keep calculateAll from calculating the other cells', () => {
    const workbook = lambdaWorkbook();

    for (const [index, formula] of ENDLESS.entries()) {
      workbook.setCellFormula('Sheet1', `A${index + 1}`, formula);
    }

    workbook.setCellFormula('Sheet1', 'B1', 'Count1(10)');
    workbook.calculateAll();
    expect(workbook.getCellValue('Sheet1', 'B1')).toMatchObject({
      result: { valueType: 'number', numberValue: 10 },
    });
  });

  it('nests calls in the text of a formula', () => {
    const nested = `${'LAMBDA(x,x+1)('.repeat(50)}0${')'.repeat(50)}`;

    expect(new Workbook().evaluateFormula('Sheet1', nested)).toBe(50);
  });
});
