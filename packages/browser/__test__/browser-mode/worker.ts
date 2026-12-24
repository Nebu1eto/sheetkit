import { type CellValue, isResourceLimitError, Workbook } from '../../dist/index.js';
import { defineLambdas, TOO_DEEP_CALLS } from '../../../sheetkit/__test__/helpers/lambdas.js';
import {
  additionChain,
  CHAIN_LINKS,
  DEEPEST_FORMULAS,
  FORMULA_PAST_CEILING,
  referenceChain,
} from './formulas.js';

/** Return the value of `formula`, or the error it throws with its cause. */
function evaluate(workbook: Workbook, formula: string): CellValue {
  try {
    return workbook.evaluateFormula('Sheet1', formula);
  } catch (error) {
    const cause =
      error instanceof Error && error.cause !== undefined ? `; cause: ${String(error.cause)}` : '';

    return `${String(error)}${cause}`;
  }
}

/** The fields of the resource-limit error `call` throws, or what it gave instead. */
function limitErrorOf(call: () => void) {
  try {
    call();
  } catch (error) {
    if (!isResourceLimitError(error)) return { unexpected: String(error) };

    return {
      message: error.message,
      code: error.code,
      operation: error.operation,
      category: error.category,
      dimension: error.dimension,
      limit: String(error.limit),
      observed: String(error.observed),
      stage: error.stage,
    };
  }

  return { unexpected: 'no error' };
}

/**
 * Answer bytes with what the workbook they hold reads back as, `nesting`
 * with the values of the deepest accepted formulas, `cells` with the error
 * of one formula past the recursion ceiling and then the value of a long chain
 * of formula cells, and `lambdas` with what lambdas give that call themselves
 * too often and then the value of the deepest recursion that is calculated.
 */
self.onmessage = (event: MessageEvent<Uint8Array | 'nesting' | 'cells' | 'lambdas'>) => {
  if (event.data === 'lambdas') {
    const workbook = new Workbook();

    defineLambdas(workbook);
    self.postMessage({
      tooDeep: TOO_DEEP_CALLS.map((formula) => evaluate(workbook, formula)),
      deepest: evaluate(workbook, 'Count1(5000)'),
    });

    return;
  }

  if (event.data === 'cells') {
    const workbook = new Workbook();

    referenceChain(workbook, 'A', CHAIN_LINKS);

    const past = limitErrorOf(() => workbook.evaluateFormula('Sheet1', FORMULA_PAST_CEILING));

    self.postMessage({ past, chain: evaluate(workbook, 'A1') });

    return;
  }

  if (event.data === 'nesting') {
    const workbook = new Workbook();

    self.postMessage({
      deepest: DEEPEST_FORMULAS.map((formula) => evaluate(workbook, formula)),
      chain: evaluate(workbook, additionChain(1_024)),
    });

    return;
  }

  try {
    const workbook = Workbook.openBufferSync(event.data);

    self.postMessage({
      value: workbook.getCellValue('Sheet1', 'A1'),
      plain: workbook.writeBufferSync().constructor === Uint8Array,
    });
  } catch (error) {
    self.postMessage({ error: String(error) });
  }
};

// Messages that arrive before the module has loaded would be lost.
self.postMessage('ready');
