import { type CellValue, isResourceLimitError, Workbook } from '../../dist/index.js';
import {
  additionChain,
  CHAIN_PAST_CEILING,
  CHAIN_WITHIN_CEILING,
  DEEPEST_FORMULAS,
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
 * with the values of the deepest accepted formulas, and `cells` with the
 * error of a chain of formula cells past the recursion ceiling and then the
 * value of one within it.
 */
self.onmessage = (event: MessageEvent<Uint8Array | 'nesting' | 'cells'>) => {
  if (event.data === 'cells') {
    const workbook = new Workbook();

    referenceChain(workbook, 'A', CHAIN_PAST_CEILING);
    referenceChain(workbook, 'B', CHAIN_WITHIN_CEILING);

    const past = limitErrorOf(() => workbook.evaluateFormula('Sheet1', 'A1'));

    self.postMessage({ past, within: evaluate(workbook, 'B1') });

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
