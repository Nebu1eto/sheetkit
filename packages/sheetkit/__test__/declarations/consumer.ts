import {
  type CellValue,
  type CellValueInput,
  type DateValue,
  type DateValueInput,
  type FormulaLimits,
  isResourceLimitError,
  type NativeDateValue,
  type NativeFormulaValueInput,
  type OpenOptions,
  type ResourceLimitError,
  type SaveOptions,
  type TraversalOptions,
  Workbook,
} from '@sheetkit/node';
import {
  type JsFormulaLimits,
  type JsOpenOptions,
  type JsSaveOptions,
  type JsTraversalOptions,
  Workbook as NativeWorkbook,
} from '@sheetkit/node/binding.js';

const openOptions: OpenOptions = {
  readMode: 'lazy',
  auxParts: 'deferred',
  maxOuterInputBytes: 1024,
  maxUnzipSize: 1024,
  maxZipEntries: 16,
  cryptLimits: { kdfIterations: 100_000 },
  vbaLimits: { moduleCount: 16 },
};

const legacyOpenOptions: JsOpenOptions = { parseMode: 'readfast' };

const traversal: TraversalOptions = {
  mode: 'sparse',
  limits: { maxRows: 10, maxColumns: 10, maxCells: 100, maxOutputBytes: 4096 },
};

const nativeTraversal: JsTraversalOptions = traversal;

const formulaLimits: FormulaLimits = {
  perFormulaInputBytes: 1024,
  operationInputBytes: 4096,
  operationEvaluationSteps: 4096,
};

const nativeFormulaLimits: JsFormulaLimits = formulaLimits;

const workbook = new Workbook();

workbook.getRows('Sheet1', traversal);

workbook.getCols('Sheet1', traversal);

workbook.evaluateFormula('Sheet1', '1+1', formulaLimits);

workbook.calculateAll(formulaLimits);

Workbook.openSync('workbook.xlsx', openOptions);

Workbook.open('workbook.xlsx', legacyOpenOptions);

const saveOptions: SaveOptions = { durable: true };
const nativeSaveOptions: JsSaveOptions = saveOptions;

workbook.saveSync('workbook.xlsx', undefined, saveOptions);

workbook.save('workbook.xlsx', { outputBytes: 1024 }, nativeSaveOptions);

workbook.saveWithPasswordSync('workbook.xlsx', 'password', undefined, saveOptions);

const nativeWorkbook = new NativeWorkbook();

nativeWorkbook.getRows('Sheet1', nativeTraversal);

nativeWorkbook.getCols('Sheet1', nativeTraversal);

nativeWorkbook.evaluateFormula('Sheet1', '1+1', nativeFormulaLimits);

nativeWorkbook.calculateAll(nativeFormulaLimits);

declare const unknownError: unknown;

if (isResourceLimitError(unknownError)) {
  const error: ResourceLimitError = unknownError;
  const observed: bigint = error.observed;
  void observed;
}

type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2 ? true : false;

// Read dates always carry `iso`, a string or null.
const publicIso: Equal<DateValue['iso'], string | null> = true;
const nativeIso: Equal<NativeDateValue['iso'], string | null> = true;
const publicIsoRequired: Equal<{} extends Pick<DateValue, 'iso'> ? true : false, false> = true;

const nativeIsoRequired: Equal<
  {} extends Pick<NativeDateValue, 'iso'> ? true : false,
  false
> = true;

void [publicIso, nativeIso, publicIsoRequired, nativeIsoRequired];

// Written dates need no `iso`, and every read value can be written back.
const writtenDate: DateValueInput = { type: 'date', serial: 45_000 };
const writtenNullIso: DateValueInput = { type: 'date', serial: 45_000, iso: null };
declare const readValue: CellValue;
const rewritten: CellValueInput = readValue;

const cachedDate: CellValueInput = {
  type: 'formula',
  formula: 'TODAY()',
  result: { valueType: 'date', date: { type: 'date', serial: 45_000 } },
};

workbook.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45_000 });

workbook.setCellValue('Sheet1', 'A2', writtenNullIso);

workbook.setCellValue('Sheet1', 'A3', rewritten);

workbook.setCellValues('Sheet1', [{ cell: 'A4', value: writtenDate }]);

workbook.setRowValues('Sheet1', 5, 'A', [writtenDate, cachedDate]);

workbook.setSheetData('Sheet1', [[{ type: 'date', serial: 45_000 }, cachedDate]]);

workbook.fromJSON('Sheet1', [{ when: { type: 'date', serial: 45_000 } }]);

const streamWriter = workbook.newStreamWriter('Streamed');

const nativeCachedDate: NativeFormulaValueInput = {
  type: 'formula',
  formula: 'TODAY()',
  result: { valueType: 'date', date: { type: 'date', serial: 45_000 } },
};

streamWriter.writeRow(1, [{ type: 'date', serial: 45_000 }, nativeCachedDate]);

streamWriter.writeRows(2, [[{ type: 'date', serial: 45_000 }]]);

streamWriter.writeRowWithStyle(3, [{ type: 'date', serial: 45_000, iso: '2023-03-15' }], 0);

const nativeNullIso: NativeFormulaValueInput = {
  type: 'formula',
  formula: 'TODAY()',
  result: { valueType: 'date', date: { type: 'date', serial: 45_000, iso: null } },
};

streamWriter.writeRow(4, [{ type: 'date', serial: 45_000, iso: null }, nativeNullIso]);

declare const nativeReadDate: NativeDateValue;

streamWriter.writeRows(5, [[nativeReadDate, writtenNullIso]]);

nativeWorkbook.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45_000 });
