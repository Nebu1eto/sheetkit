import { describe, expect, it } from 'vitest';
import {
  type CellValue,
  files,
  isResourceLimitError,
  type ResourceLimitError,
  Workbook,
} from '../../dist/index.js';
import { TOO_DEEP_CALLS } from '../../../sheetkit/__test__/helpers/lambdas.js';
import {
  additionChain,
  CHAIN_LINKS,
  DEEPEST_FORMULAS,
  FORMULA_PAST_CEILING,
  referenceChain,
} from './formulas.js';
import { readZip, storedEntry, writeZip } from './zip.js';

const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];
const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const MILLISECONDS_PER_DAY = 86_400_000;

/** Excel serial of the Unix epoch. */
const UNIX_EPOCH_SERIAL = 25_569;

/** Deepest element nesting the table parser keeps (`MAX_TABLE_XML_DEPTH`). */
const TABLE_DEPTH_CAP = 128;

/** Deepest element nesting the XML reader accepts, counting the root. */
const XML_DEPTH_LIMIT = 65_535;

/** Ceiling of the weighted native recursion of one evaluation on WebAssembly. */
const WASM_RECURSION_LIMIT = 2_600;

/** What `worker.ts` answers: computed values by name. */
type WorkerAnswer = Readonly<
  Record<string, CellValue | CellValue[] | Readonly<Record<string, CellValue>>>
>;

function isWorkerAnswer(value: unknown): value is WorkerAnswer {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** Start `worker.ts`, send `message` once it is ready, and return its answer. */
async function askWorker(
  message: Uint8Array | 'nesting' | 'cells' | 'lambdas',
): Promise<WorkerAnswer> {
  const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

  return new Promise<WorkerAnswer>((resolve, reject) => {
    worker.onerror = (event) => reject(new Error(`worker failed: ${event.message}`));

    worker.onmessage = (event: MessageEvent<unknown>) => {
      if (event.data === 'ready') worker.postMessage(message);
      else if (isWorkerAnswer(event.data)) resolve(event.data);
      else reject(new TypeError(`unexpected worker answer: ${String(event.data)}`));
    };
  }).finally(() => worker.terminate());
}

function isDateValue(value: CellValue): value is CellValue & { serial: number } {
  return typeof value === 'object' && value !== null && 'serial' in value;
}

function isNumber(value: CellValue): value is number {
  return typeof value === 'number';
}

function messageOf(call: () => void): string {
  try {
    call();
  } catch (error) {
    if (error instanceof Error) return error.message;

    throw new TypeError('expected the call to throw an Error', { cause: error });
  }

  throw new Error('expected the call to throw');
}

/** Return the error `call` throws, failing unless `isResourceLimitError` accepts it. */
function resourceLimitErrorOf(call: () => void): ResourceLimitError {
  try {
    call();
  } catch (error) {
    if (isResourceLimitError(error)) return error;

    throw new TypeError('expected a structured resource-limit error', { cause: error });
  }

  throw new Error('expected the call to throw');
}

/** Assert that `call` throws the structured formula nesting-depth limit error. */
function expectNestingLimit(call: () => void, limit: number, stage: string, label?: string): void {
  expect(resourceLimitErrorOf(call), label).toMatchObject({
    message:
      `resource limit exceeded: operation=formula_calculate category=formula ` +
      `dimension=nesting_depth limit=${limit} observed=${limit + 1} stage=${stage}`,
    code: 'resource_limit_exceeded',
    operation: 'formula_calculate',
    category: 'formula',
    dimension: 'nesting_depth',
    limit: BigInt(limit),
    observed: BigInt(limit + 1),
    stage,
  });
}

function nested(depth: number): string {
  return '<u>'.repeat(depth) + '</u>'.repeat(depth);
}

/** The core's `table_with_ext_nesting`: the innermost element sits `depth` levels deep. */
function tableWithExtNesting(depth: number): string {
  return (
    `<table xmlns="${MAIN_NAMESPACE}" id="1" name="T" displayName="T" ref="A1:A2">` +
    '<tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns>' +
    `<extLst><ext uri="{x}">${nested(depth - 3)}</ext></extLst></table>`
  );
}

/** Shared strings holding `A`, followed by elements nested to `depth` levels with the root. */
function sharedStringsWithNesting(depth: number): string {
  return (
    `<sst xmlns="${MAIN_NAMESPACE}" count="1" uniqueCount="1"><si><t>A</t></si>` +
    `${nested(depth - 1)}</sst>`
  );
}

/** A workbook with `A` in A1, 1 in A2, and table T over A1:A2, with `parts` replaced. */
function packageWith(parts: Record<string, string>): Uint8Array {
  const workbook = new Workbook();

  workbook.setCellValue('Sheet1', 'A1', 'A');
  workbook.setCellValue('Sheet1', 'A2', 1);
  workbook.addTable('Sheet1', {
    name: 'T',
    displayName: 'T',
    range: 'A1:A2',
    columns: [{ name: 'A' }],
  });

  const entries = readZip(workbook.writeBufferSync());

  return writeZip(
    entries.map((entry) => {
      const text = parts[entry.name];

      return text === undefined ? entry : storedEntry(entry.name, text);
    }),
  );
}

/** Excel serial of the local wall-clock time at `milliseconds` since the epoch. */
function localSerial(milliseconds: number): number {
  const offset = new Date(milliseconds).getTimezoneOffset() * 60_000;

  return (milliseconds - offset) / MILLISECONDS_PER_DAY + UNIX_EPOCH_SERIAL;
}

describe('@sheetkit/browser in a real browser', () => {
  it('loads without cross-origin isolation and round-trips plain Uint8Array bytes', () => {
    expect(globalThis.crossOriginIsolated).toBe(false);

    const workbook = new Workbook();

    workbook.setCellValue('Sheet1', 'A1', 'caf\u00e9');
    workbook.setCellValue('Sheet1', 'B1', 42.5);

    const bytes = workbook.writeBufferSync();

    expect(bytes.constructor).toBe(Uint8Array);
    expect([...bytes.subarray(0, 4)]).toEqual(ZIP_MAGIC);

    const reopened = Workbook.openBufferSync(bytes);

    expect(reopened.getCellValue('Sheet1', 'A1')).toBe('caf\u00e9');
    expect(reopened.getCellValue('Sheet1', 'B1')).toBe(42.5);
    expect(reopened.writeBufferSync().constructor).toBe(Uint8Array);
  });

  it('saves with a password to the in-memory files and opens the bytes again', async () => {
    const workbook = new Workbook();

    workbook.setCellValue('Sheet1', 'A1', 'secret value');

    await workbook.saveWithPassword('/first.xlsx', 'pa55word');
    await workbook.saveWithPassword('/second.xlsx', 'pa55word');

    const first = files.read('/first.xlsx');
    const second = files.read('/second.xlsx');

    files.remove('/first.xlsx');
    files.remove('/second.xlsx');

    expect([...first.subarray(0, 8)]).toEqual(CFB_MAGIC);
    // Each save draws a fresh salt and key from the browser's random source.
    expect(first).not.toEqual(second);

    const reopened = await Workbook.openBufferWithPassword(first, 'pa55word');

    expect(reopened.getCellValue('Sheet1', 'A1')).toBe('secret value');
    await expect(Workbook.openBufferWithPassword(first, 'wrong')).rejects.toThrow(
      'incorrect password',
    );
  });

  it('works inside a module Web Worker after a ready handshake', async () => {
    const workbook = new Workbook();

    workbook.setCellValue('Sheet1', 'A1', 'from the page');

    expect(await askWorker(workbook.writeBufferSync())).toEqual({
      value: 'from the page',
      plain: true,
    });
  });

  it('evaluates inputs at the nesting limits and rejects one level deeper', async () => {
    // A new workbook is trusted, so the hard formula ceilings apply.
    const workbook = new Workbook();

    for (const formula of DEEPEST_FORMULAS) {
      expect(isNumber(workbook.evaluateFormula('Sheet1', formula)), formula).toBe(true);

      const deeper = formula.startsWith('1') ? `${formula}%` : `-${formula}`;

      expectNestingLimit(() => workbook.evaluateFormula('Sheet1', deeper), 128, 'parse', formula);
    }

    // Evaluation recursion stops at 1,024 levels, below the 4,096 binary chain ceiling.
    expect(workbook.evaluateFormula('Sheet1', additionChain(1_024))).toBe(1_024);
    expectNestingLimit(
      () => workbook.evaluateFormula('Sheet1', additionChain(1_025)),
      1_024,
      'calculate',
    );
    expectNestingLimit(
      () => workbook.evaluateFormula('Sheet1', additionChain(4_098)),
      4_096,
      'parse',
    );

    // The table parser recurses; at its cap it parses, writes, and reopens.
    const table = Workbook.openBufferSync(
      packageWith({ 'xl/tables/table1.xml': tableWithExtNesting(TABLE_DEPTH_CAP) }),
    );

    expect(table.getTables('Sheet1').map(({ name }) => name)).toEqual(['T']);
    expect(Workbook.openBufferSync(table.writeBufferSync()).getTables('Sheet1')).toHaveLength(1);

    const strings = (depth: number): Uint8Array =>
      packageWith({ 'xl/sharedStrings.xml': sharedStringsWithNesting(depth) });

    expect(Workbook.openBufferSync(strings(XML_DEPTH_LIMIT)).getCellValue('Sheet1', 'A1')).toBe(
      'A',
    );
    expect(messageOf(() => Workbook.openBufferSync(strings(XML_DEPTH_LIMIT + 1)))).toBe(
      `XML deserialization error: document nests elements deeper than the supported limit of ${XML_DEPTH_LIMIT}`,
    );

    // A worker gets its own, possibly smaller, engine stack.
    expect(await askWorker('nesting')).toEqual({
      deepest: DEEPEST_FORMULAS.map((formula) => workbook.evaluateFormula('Sheet1', formula)),
      chain: 1_024,
    });

    // The module bounds the native stack that evaluation recurses through, so
    // in a worker too a formula past that bound fails with the limit error,
    // and the module keeps evaluating. A chain of formula cells does not
    // recurse as deep as it is long, so 1,000 links give their value.
    const chained = new Workbook();

    referenceChain(chained, 'A', CHAIN_LINKS);
    expect(chained.evaluateFormula('Sheet1', 'A1')).toBe(7);

    const past = resourceLimitErrorOf(() =>
      chained.evaluateFormula('Sheet1', FORMULA_PAST_CEILING),
    );

    expect(past.limit).toBe(BigInt(WASM_RECURSION_LIMIT));
    expect(past.observed).toBeGreaterThan(past.limit);
    expect(await askWorker('cells')).toEqual({
      past: {
        message:
          'resource limit exceeded: operation=formula_calculate category=formula ' +
          `dimension=nesting_depth limit=${WASM_RECURSION_LIMIT} ` +
          `observed=${past.observed} stage=calculate`,
        code: 'resource_limit_exceeded',
        operation: 'formula_calculate',
        category: 'formula',
        dimension: 'nesting_depth',
        limit: String(WASM_RECURSION_LIMIT),
        observed: String(past.observed),
        stage: 'calculate',
      },
      chain: 7,
    });
  });

  it('ends lambdas that call themselves too often with an error in a worker', async () => {
    const answer = await askWorker('lambdas');

    // A trap would keep the module from calculating the recursion after the others.
    expect(answer).toEqual({
      tooDeep: TOO_DEEP_CALLS.map(() => expect.stringContaining('a recursion this deep')),
      deepest: 5_000,
    });
  });

  it('evaluates NOW() in the local time zone of the browser', () => {
    // The config pins a zone off UTC, so a module evaluating in UTC fails here.
    expect(new Date().getTimezoneOffset()).not.toBe(0);

    const before = Date.now();
    const now = new Workbook().evaluateFormula('Sheet1', 'NOW()');
    const after = Date.now();

    if (!isDateValue(now)) throw new TypeError('NOW() did not return a date');

    const tolerance = 2_000 / MILLISECONDS_PER_DAY;

    expect(now.serial).toBeGreaterThanOrEqual(localSerial(before) - tolerance);
    expect(now.serial).toBeLessThanOrEqual(localSerial(after) + tolerance);
  });
});
