import { type Bytes, bytesView, isProxy, toBytes, utf8ByteLength, utf8Slice } from './platform.js';
import type {
  FormulaResultValueInput as NativeFormulaResultValueInput,
  FormulaValue as NativeFormulaValue,
  DateValueInput as NativeDateValueInput,
  JsAppProperties,
  JsCellEntry as NativeJsCellEntry,
  JsCellHyperlink,
  JsChartConfig,
  JsColData,
  JsCommentConfig,
  JsConditionalFormatEntry,
  JsConditionalFormatRule,
  JsCryptLimits,
  JsDataValidationConfig,
  JsDefinedNameConfig,
  JsDefinedNameInfo,
  JsDocProperties,
  JsFormControlConfig,
  JsFormControlInfo,
  JsHeaderFooter,
  JsHyperlinkInfo,
  JsHyperlinkOptions,
  JsHyperlinkPolicy,
  JsImageConfig,
  JsOpenOptions,
  JsPageMargins,
  JsPageSetup,
  JsPersonData,
  JsPersonInput,
  JsPictureInfo,
  JsPivotTableConfig,
  JsPivotTableInfo,
  JsPrintOptions,
  JsRenderOptions,
  JsRichTextRun,
  JsRowData,
  JsSaveLimits,
  JsSaveOptions,
  JsShapeConfig,
  JsSheetProtectionConfig,
  JsSheetViewOptions,
  JsSlicerConfig,
  JsSlicerInfo,
  JsSparklineConfig,
  JsStreamLimits,
  JsStyle,
  JsTableConfig,
  JsTableInfo,
  JsThreadedCommentData,
  JsThreadedCommentInput,
  JsVbaLimits,
  JsVbaProject,
  JsWorkbookProtectionConfig,
} from './binding.js';

/** Value types as the native binding declares them, used by the native stream and column APIs. */
export type {
  DateValue as NativeDateValue,
  DateValueInput as NativeDateValueInput,
  FormulaResultValue as NativeFormulaResultValue,
  FormulaResultValueInput as NativeFormulaResultValueInput,
  FormulaValue as NativeFormulaValue,
  FormulaValueInput as NativeFormulaValueInput,
} from './binding.js';

import {
  type JsStreamWriter as NativeStreamWriter,
  type NativeSheetStreamReader,
  Workbook as NativeWorkbook,
} from './binding.js';
import { ownSnapshot, toNativeOpenOptions } from './open-options.js';
import type { RawRowsResult } from './buffer-codec.js';
import {
  decodeParsedRowsIterator,
  decodeRowsBuffer,
  decodeRowsRawBuffer,
  parseRowsBuffer,
} from './buffer-codec.js';
import type {
  CellTypeName,
  CellValue as SheetDataCellValue,
  TypedOccupiedCell,
} from './sheet-data.js';
import { SheetData, TRUST_HINT_SUFFIX, type SheetDataOptions } from './sheet-data.js';

export type {
  CellValue as SheetDataCellValue,
  DateValue,
  OccupiedCell,
  OccupiedRow,
  SheetDataOptions,
  TypedOccupiedCell,
  TypedOccupiedRow,
} from './sheet-data.js';

import type { DateValue } from './sheet-data.js';

export type { Bytes } from './platform.js';

export type {
  JsAlignmentStyle,
  JsAppProperties,
  JsBorderSideStyle,
  JsBorderStyle,
  JsCellHyperlink,
  JsChartConfig,
  JsChartSeries,
  JsColCell,
  JsColData,
  JsCommentConfig,
  JsConditionalFormatEntry,
  JsConditionalFormatRule,
  JsConditionalStyle,
  JsCryptLimits,
  JsDataValidationConfig,
  JsDefinedNameConfig,
  JsDefinedNameInfo,
  JsDocProperties,
  JsFillStyle,
  JsFontStyle,
  JsFormControlConfig,
  JsFormControlInfo,
  JsFormulaLimits,
  JsHeaderFooter,
  JsHyperlinkInfo,
  JsHyperlinkOptions,
  JsHyperlinkPolicy,
  JsImageConfig,
  JsOpenOptions,
  JsPageMargins,
  JsPageSetup,
  JsPersonData,
  JsPersonInput,
  JsPictureInfo,
  JsPivotDataField,
  JsPivotField,
  JsPivotTableConfig,
  JsPivotTableInfo,
  JsPrintOptions,
  JsProtectionStyle,
  JsRenderOptions,
  JsRichTextRun,
  JsRowCell,
  JsRowData,
  JsSaveLimits,
  JsSaveOptions,
  JsShapeConfig,
  JsSheetProtectionConfig,
  JsSheetViewOptions,
  JsSlicerConfig,
  JsSlicerInfo,
  JsSparklineConfig,
  JsStreamLimits,
  JsStyle,
  JsTableColumn,
  JsTableConfig,
  JsTableInfo,
  JsThreadedCommentData,
  JsThreadedCommentInput,
  JsVbaLimits,
  JsVbaModule,
  JsVbaProject,
  JsView3DConfig,
  JsWorkbookProtectionConfig,
} from './binding.js';

/** Read mode controls how much of the .xlsx file is parsed during open. */
export type ReadMode = 'lazy' | 'stream' | 'eager';

/**
 * How far the source of a workbook is trusted. `'untrusted'` (the default
 * for opened files) applies SheetKit's finite quantity limits;
 * `'trusted'` (the default for `new Workbook()`) keeps only Excel
 * specification limits, safety checks, and limits set explicitly.
 */
export type TrustLevel = 'trusted' | 'untrusted';

/**
 * Auxiliary parts loading policy.
 * - "deferred": auxiliary parts (comments, charts, images, etc.) are not parsed during open.
 * - "eager": all parts are parsed during open.
 */
export type AuxParts = 'deferred' | 'eager';

/**
 * Controls how date-formatted number cells are interpreted while reading.
 * - "numFmt" (default): promote `t="n"` (or untyped) cells whose style
 *   points at a built-in date format ID (14-22, 45-47) or a custom format
 *   code containing date/time tokens to a date cell. Matches how Microsoft
 *   Excel stores dates in practice.
 * - "cellType": follow the cell's `t` attribute strictly. A `t="n"` cell
 *   remains a number even when its style references a date number format;
 *   only `t="d"` cells are returned as dates. Opt in when you need
 *   spec-literal behavior.
 */
export type DateInterpretation = 'cellType' | 'numFmt';

/** Workbook file format, named by its file extension. */
export type WorkbookFormat = 'xlsx' | 'xlsm' | 'xltx' | 'xltm' | 'xlam';

/** Day count that a workbook's stored dates use: from 1900 or from 1904-01-01. */
export type DateSystem = '1900' | '1904';

/** Worksheet traversal layout. Dense traversal is available only for v1 buffers. */
export type TraversalMode = 'sparse' | 'dense';

/** Finite resource limits for one worksheet traversal. */
export interface TraversalLimits {
  /** Maximum occupied rows in sparse mode or spanned rows in dense mode. */
  maxRows?: number;
  /** Maximum occupied or spanned columns. */
  maxColumns?: number;
  /** Maximum occupied cells in sparse mode or spanned cells in dense mode. */
  maxCells?: number;
  /** Maximum binary output size in bytes. */
  maxOutputBytes?: number;
}

/** Options shared by worksheet row traversal and export methods. */
export interface TraversalOptions {
  /** Sparse by default. Dense is an explicit, finite v1 compatibility mode. */
  mode?: TraversalMode;
  /** Per-operation finite limits. Omitted fields use secure finite defaults. */
  limits?: TraversalLimits;
  /**
   * Let `getRowsBufferV2` store a repeated shared string once and reference
   * it from later cells (buffer version 3, readable by SheetKit 1.1 and later
   * decoders). Default: false, which writes every string inline (version 2).
   * Ignored by the v1 buffer. SheetKit's own row readers and exporters
   * (`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`,
   * `toHTML`) always use references internally.
   */
  stringReferences?: boolean;
}

/** Copy only the traversal fields the native row readers accept, or undefined when none are set. */
function toNativeTraversalOptions(
  options: TraversalOptions | undefined,
): TraversalOptions | undefined {
  const own = ownSnapshot(options);

  return own?.mode === undefined && own?.limits === undefined
    ? undefined
    : ownSnapshot({ mode: own.mode, limits: own.limits });
}

/** Set `formula` on the formula cells of a decoded row from a `row:column` lookup. */
function attachFormulas(row: JsRowData, lookup: Map<string, NativeFormulaValue>): void {
  for (const cell of row.cells) {
    if (cell.valueType !== 'formula') continue;
    const formula = lookup.get(`${row.row}:${cell.column}`);

    if (formula !== undefined) cell.formula = formula;
  }
}

/** Finite limits for encrypted Office containers and password derivation. */
export interface CryptLimits {
  outerCfbBytes?: number;
  namedStreamCount?: number;
  namedStreamDeclaredBytes?: number;
  namedStreamReadBytes?: number;
  encryptedPackageBytes?: number;
  kdfIterations?: number;
  kdfWork?: number;
}

/** Finite limits for one workbook save operation. */
export interface SaveLimits {
  outputBytes?: number;
  xmlPartBytes?: number;
  rowCount?: number;
  cellCount?: number;
}

/**
 * Durability options for one path save.
 *
 * Every path save writes a `.sheetkit-` temporary file in the destination
 * directory and renames it over the destination, so a failed save or an
 * application crash leaves the previous file intact.
 * With `durable: false` (default) no flush is requested: a power loss or OS
 * crash shortly after a successful save may leave the previous version, the
 * new one, or an empty or incomplete file. With `durable: true` the file is
 * flushed to storage before the rename and, on Unix, the directory is synced
 * after it; a failed directory sync throws even though the new file is
 * already in place.
 *
 * When the destination is a symbolic link, the save replaces the file the
 * link points to (default). That target must have an extension of the same
 * workbook format as `path`, and a destination that is not a regular file is
 * refused. Anyone who can create files in the destination directory can pick
 * which workbook file of that format the save replaces; pass
 * `followSymlinks: false` when saving into a directory other users can write.
 */
export interface SaveOptions {
  /** Flush the file and its directory entry to storage. Defaults to false. */
  durable?: boolean;
  /** Replace the target of a symbolic link destination. When false, a destination that is a symbolic link throws. Defaults to true. */
  followSymlinks?: boolean;
}

/** Finite limits for one streaming worksheet writer. */
export interface StreamLimits {
  rowCount?: number;
  cellCount?: number;
  rowXmlBytes?: number;
  outputBytes?: number;
  configCount?: number;
  configBytes?: number;
}

/** Finite limits for VBA project loading and module extraction. */
export interface VbaLimits {
  inputBytes?: number;
  cfbStreamCount?: number;
  cfbStreamDeclaredBytes?: number;
  cfbAggregateDeclaredBytes?: number;
  cfbStreamReadBytes?: number;
  cfbAggregateReadBytes?: number;
  compressedBytes?: number;
  moduleCount?: number;
  chunkCount?: number;
  moduleDecodedBytes?: number;
  aggregateDecodedBytes?: number;
  retainedBytes?: number;
  outputBytes?: number;
}

/**
 * Finite limits for one formula parse, mutation, or calculation operation.
 * `perFormula*` limits apply to one formula; `operation*` limits are
 * cumulative over one `calculateAll`, `evaluateFormula`, or formula
 * mutation. Omitted fields use the Rust defaults. Each value must be a
 * non-negative safe integer at or below its ceiling; larger values are
 * rejected with a resource limit error.
 */
export interface FormulaLimits {
  /** UTF-8 bytes of one formula's text. Default 32,768; ceiling 65,536. */
  perFormulaInputBytes?: number;
  /** Nested functions, parentheses, and unary operators. Default 64; ceiling 128. */
  perFormulaNestingDepth?: number;
  /** Binary operators chained in one formula. Default 512; ceiling 4,096. */
  perFormulaBinaryChainDepth?: number;
  /** Lexical tokens in one formula. Default 16,384; ceiling 65,536. */
  perFormulaTokens?: number;
  /** Syntax-tree nodes in one formula. Default 16,384; ceiling 32,768. */
  perFormulaAstNodes?: number;
  /**
   * Memory one formula evaluation may hold in values copied from cells,
   * including expanded ranges. Exceeding it reports dimension
   * `retained_bytes`. Default 256 MiB; ceiling 4 GiB.
   */
  perFormulaReadBytes?: number;
  /**
   * UTF-8 bytes of one text value a formula builds (`&`, CONCAT, REPT,
   * SUBSTITUTE, TEXT, and similar). Exceeding it reports dimension
   * `output_bytes`. Default 1 MiB; ceiling 64 MiB.
   */
  perFormulaOutputBytes?: number;
  /** Formula text bytes parsed or scanned. Default 256 MiB; ceiling 4 GiB. */
  operationInputBytes?: number;
  /** Lexical tokens across all formulas. Default 2^28; ceiling 2^32. */
  operationTokens?: number;
  /** Syntax-tree nodes across all formulas. Default 2^24; ceiling 2^26. */
  operationAstNodes?: number;
  /** Cells visited by range references or targeted by a mutation. Default 2^28; ceiling 2^32. */
  operationRangeCells?: number;
  /** Dependency-graph work during calculation. Default 2^26; ceiling 2^30. */
  operationDependencyEdges?: number;
  /** Ready-queue operations, two per formula. Default 2^23; ceiling 2^25. */
  operationReadyQueueOps?: number;
  /** Evaluated syntax-tree nodes plus loop work in functions. Default 2^26; ceiling 2^30. */
  operationEvaluationSteps?: number;
  /** Wildcard and criteria matching work. Default 2^32; ceiling 2^36. */
  operationMatchWork?: number;
  /** Bytes of string values evaluation produces. Default 1 GiB; ceiling 16 GiB. */
  operationOutputBytes?: number;
  /**
   * Text bytes copied out of cells into formula evaluation, counted apart
   * from `operationOutputBytes`. Exceeding it reports dimension
   * `output_bytes`. Default 4 GiB; ceiling 64 GiB.
   */
  operationReadBytes?: number;
}

/** Options for controlling how a workbook is opened and parsed. */
export interface OpenOptions {
  /**
   * How far the source of the file is trusted. Default: `'untrusted'`.
   * Under `'trusted'`, every limit left unset (or set to its untrusted
   * default) is lifted; limits set to other values still apply.
   */
  trust?: TrustLevel;
  /** Maximum bytes accepted from the outer ZIP or encrypted container. */
  maxOuterInputBytes?: number;
  /** Maximum bytes read from one XML part, including lazy hydration. */
  maxXmlPartBytes?: number;
  /**
   * Maximum fixed-size bytes of typed XML list elements (shared strings and
   * their runs, style records, relationships) created during one open or one
   * lazy sheet hydration. Worksheet rows and cells are not counted. Exceeding
   * it fails with a resource limit error of category `xml` and dimension
   * `retained_bytes`. Untrusted default: 1 GiB (from 1 byte to 4 GiB);
   * trusted: unlimited, where exactly 1 GiB counts as unset and any other
   * value of at least 1 byte applies.
   */
  maxParsedElementBytes?: number;
  /**
   * Decompressed entry size at or below which the compression ratio is not
   * enforced. Default: 8 MiB. `0` enforces the ratio for every entry.
   */
  compressionRatioFloorBytes?: number;
  /**
   * Maximum size one archive entry may declare. Untrusted default: 256 MiB
   * (at most 1 GiB); trusted: unlimited.
   */
  maxEntryDeclaredBytes?: number;
  /**
   * Maximum bytes actually read from one archive entry. Untrusted default:
   * 256 MiB (at most 1 GiB); trusted: unlimited.
   */
  maxEntryActualBytes?: number;
  /**
   * Maximum sum of the sizes archive entries declare. Untrusted default:
   * 512 MiB (at most 4 GiB); trusted: unlimited. `maxUnzipSize`, when also
   * given, sets both aggregate limits and wins.
   */
  maxAggregateDeclaredBytes?: number;
  /**
   * Maximum bytes actually read from all archive entries. Untrusted default:
   * 512 MiB (at most 4 GiB); trusted: unlimited. `maxUnzipSize`, when also
   * given, sets both aggregate limits and wins.
   */
  maxAggregateActualBytes?: number;
  /**
   * Maximum uncompressed-to-compressed ratio of one archive entry above
   * `compressionRatioFloorBytes`. Untrusted default: 100 (at most 1,000);
   * trusted: unlimited.
   */
  maxCompressionRatio?: number;
  /**
   * Maximum raw package bytes the opened workbook retains. Untrusted
   * default: 512 MiB (at most 2 GiB); trusted: unlimited.
   */
  maxRetainedPackageBytes?: number;
  /** Read mode: "lazy" (recommended for read-only), "eager", or "stream". Default: "lazy". */
  readMode?: ReadMode;
  /** Only parse sheets whose names are in this list. Omit to parse all sheets. */
  sheets?: string[];
  /**
   * Maximum rows read per sheet. Omit to use the worksheet format maximum.
   * The first operation that can change a sheet loads all of its rows, so a
   * save keeps them; later reads of that sheet see every row.
   */
  sheetRows?: number;
  /**
   * Maximum total decompressed size of all ZIP entries in bytes. Sets both
   * `maxAggregateDeclaredBytes` and `maxAggregateActualBytes`.
   */
  maxUnzipSize?: number;
  /** Maximum number of ZIP entries allowed. */
  maxZipEntries?: number;
  /** Finite encrypted-container and password-derivation limits. */
  cryptLimits?: CryptLimits | JsCryptLimits;
  /**
   * Reject encrypted files that use Standard Encryption, which has no
   * integrity check, so only authenticated (Agile) encryption opens.
   * Default: false (both schemes open).
   */
  requireAuthenticatedEncryption?: boolean;
  /** Finite VBA project loading limits. */
  vbaLimits?: VbaLimits | JsVbaLimits;
  /** Auxiliary parts loading policy. Default: "deferred". */
  auxParts?: AuxParts;
  /**
   * How to interpret date-formatted number cells while reading. Default:
   * "numFmt" (promote `t="n"` cells with a date number format into date
   * cells). Set to "cellType" for spec-literal behavior where only
   * `t="d"` cells become dates.
   */
  dateInterpretation?: DateInterpretation;
}

/**
 * Encryption scheme of an encrypted workbook. `'standard'` (Office 2007,
 * AES-ECB) has no integrity check; `'agile'` (Office 2010+) is authenticated
 * with an HMAC.
 */
export type EncryptionType = 'standard' | 'agile';

/** Public operation that exhausted a finite resource budget. */
export type ResourceOperation =
  | 'workbook_open'
  | 'workbook_save'
  | 'formula_parse'
  | 'formula_mutate'
  | 'formula_calculate'
  | 'data_traverse'
  | 'render'
  | 'export'
  | 'encrypt'
  | 'decrypt'
  | 'macro_read'
  | 'stream_read'
  | 'stream_write';

/** Subsystem whose finite resource budget was exhausted. */
export type ResourceCategory =
  | 'archive'
  | 'container'
  | 'xml'
  | 'formula'
  | 'traversal'
  | 'output'
  | 'encryption'
  | 'macro'
  | 'streaming'
  | 'structure';

/** Independently bounded resource dimension that was exhausted. */
export type ResourceDimension =
  | 'input_bytes'
  | 'output_bytes'
  | 'retained_bytes'
  | 'entry_count'
  | 'entry_declared_bytes'
  | 'entry_actual_bytes'
  | 'aggregate_declared_bytes'
  | 'aggregate_actual_bytes'
  | 'compression_ratio'
  | 'compression_ratio_floor_bytes'
  | 'xml_bytes'
  | 'nesting_depth'
  | 'token_count'
  | 'node_count'
  | 'range_cell_count'
  | 'dependency_edge_count'
  | 'operation_count'
  | 'match_work'
  | 'row_count'
  | 'column_count'
  | 'cell_count'
  | 'stream_count'
  | 'module_count'
  | 'chunk_count'
  | 'iteration_count'
  | 'collection_count';

/** Processing stage at which resource exhaustion was detected. */
export type ResourceStage =
  | 'inspect'
  | 'read'
  | 'parse'
  | 'decode'
  | 'validate'
  | 'calculate'
  | 'render'
  | 'serialize'
  | 'write'
  | 'replace';

/**
 * Builds the runtime list for a closed string-literal union. The compiler rejects
 * a list that omits a union member or contains a value outside the union.
 */
const closedCodes =
  <Code extends string>() =>
  <const Values extends readonly Code[]>(
    codes: Values & ([Code] extends [Values[number]] ? unknown : never),
  ): Values =>
    codes;

const RESOURCE_OPERATIONS = closedCodes<ResourceOperation>()([
  'workbook_open',
  'workbook_save',
  'formula_parse',
  'formula_mutate',
  'formula_calculate',
  'data_traverse',
  'render',
  'export',
  'encrypt',
  'decrypt',
  'macro_read',
  'stream_read',
  'stream_write',
]);

const RESOURCE_CATEGORIES = closedCodes<ResourceCategory>()([
  'archive',
  'container',
  'xml',
  'formula',
  'traversal',
  'output',
  'encryption',
  'macro',
  'streaming',
  'structure',
]);

const RESOURCE_DIMENSIONS = closedCodes<ResourceDimension>()([
  'input_bytes',
  'output_bytes',
  'retained_bytes',
  'entry_count',
  'entry_declared_bytes',
  'entry_actual_bytes',
  'aggregate_declared_bytes',
  'aggregate_actual_bytes',
  'compression_ratio',
  'compression_ratio_floor_bytes',
  'xml_bytes',
  'nesting_depth',
  'token_count',
  'node_count',
  'range_cell_count',
  'dependency_edge_count',
  'operation_count',
  'match_work',
  'row_count',
  'column_count',
  'cell_count',
  'stream_count',
  'module_count',
  'chunk_count',
  'iteration_count',
  'collection_count',
]);

const RESOURCE_STAGES = closedCodes<ResourceStage>()([
  'inspect',
  'read',
  'parse',
  'decode',
  'validate',
  'calculate',
  'render',
  'serialize',
  'write',
  'replace',
]);

/** Stable machine-readable contract for bounded resource failures. */
export interface ResourceLimitError extends Error {
  readonly code: 'resource_limit_exceeded';
  readonly operation: ResourceOperation;
  readonly category: ResourceCategory;
  readonly dimension: ResourceDimension;
  readonly limit: bigint;
  readonly observed: bigint;
  readonly stage: ResourceStage | null;
}

function createResourceLimitError(
  message: string,
  metadata: Omit<ResourceLimitError, keyof Error>,
): ResourceLimitError {
  return Object.assign(new Error(message), metadata);
}

/**
 * A non-null, non-callable object whose structure has not been verified.
 * Callers read its members only through own-property descriptors.
 */
interface UntrustedObject {}

/** Optional resource-error fields read from a thrown non-callable object. */
interface ResourceLimitErrorCandidate {
  readonly code?: unknown;
  readonly operation?: unknown;
  readonly category?: unknown;
  readonly dimension?: unknown;
  readonly limit?: unknown;
  readonly observed?: unknown;
  readonly stage?: unknown;
}

/** True for string primitives. */
function isStringValue<Value>(value: Value): value is Value & string {
  return typeof value === 'string';
}

/** True for number primitives, including NaN and the infinities. */
function isNumberValue<Value>(value: Value): value is Value & number {
  return typeof value === 'number';
}

/** True for boolean primitives. */
function isBooleanValue<Value>(value: Value): value is Value & boolean {
  return typeof value === 'boolean';
}

/** True for bigint primitives. */
function isBigIntValue<Value>(value: Value): value is Value & bigint {
  return typeof value === 'bigint';
}

/** True for non-null, non-callable, non-array objects, including proxies. */
function isNonArrayObject<Value>(value: Value): value is Value & object {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** True for thrown non-null, non-callable objects; every such object has these optional fields. */
function isResourceLimitErrorCandidate(value: unknown): value is ResourceLimitErrorCandidate {
  return typeof value === 'object' && value !== null;
}

function isClosedCode<const Values extends readonly string[]>(
  values: Values,
  value: unknown,
): value is Values[number] {
  return isStringValue(value) && values.some((code) => code === value);
}

/** Returns whether a thrown value satisfies the stable resource-error contract. */
export function isResourceLimitError(error: unknown): error is ResourceLimitError {
  if (!isResourceLimitErrorCandidate(error)) return false;

  try {
    const candidate = error;
    const { limit, observed, stage } = candidate;
    const maxU64 = 18_446_744_073_709_551_615n;

    return (
      candidate.code === 'resource_limit_exceeded' &&
      isClosedCode(RESOURCE_OPERATIONS, candidate.operation) &&
      isClosedCode(RESOURCE_CATEGORIES, candidate.category) &&
      isClosedCode(RESOURCE_DIMENSIONS, candidate.dimension) &&
      isBigIntValue(limit) &&
      limit >= 0n &&
      limit <= maxU64 &&
      isBigIntValue(observed) &&
      observed > limit &&
      observed <= maxU64 &&
      (stage === null || isClosedCode(RESOURCE_STAGES, stage))
    );
  } catch {
    return false;
  }
}

/** Cached output associated with a formula expression. */
export interface FormulaResultValue {
  valueType: 'empty' | 'string' | 'number' | 'boolean' | 'date' | 'error' | 'formula';
  value?: string;
  numberValue?: number;
  boolValue?: boolean;
  date?: DateValue;
}

/** A formula expression with the cached result read from the workbook. */
export interface FormulaValue {
  type: 'formula';
  formula: string;
  result?: FormulaResultValue;
}

/** A cell's public value representation. */
export type CellValue = string | number | boolean | DateValue | FormulaValue | null;

/**
 * A date value to write. The serial is the value; `iso` is optional and
 * ignored, so a {@link DateValue} read from a workbook can be written back.
 */
export interface DateValueInput {
  type: 'date';
  serial: number;
  iso?: string | null;
}

/** A cached formula result to write; see {@link FormulaResultValue}. */
export interface FormulaResultValueInput {
  valueType: 'empty' | 'string' | 'number' | 'boolean' | 'date' | 'error' | 'formula';
  value?: string;
  numberValue?: number;
  boolValue?: boolean;
  date?: DateValueInput;
}

/** A formula expression to write, with an optional cached result. */
export interface FormulaValueInput {
  type: 'formula';
  formula: string;
  result?: FormulaResultValueInput;
}

/** A value accepted by the cell write APIs. Every {@link CellValue} is one. */
export type CellValueInput = string | number | boolean | DateValueInput | FormulaValueInput | null;

/** One cell address paired with the value to write there. */
export interface JsCellEntry {
  /** Cell reference such as "A1". */
  cell: string;
  value: CellValueInput;
}

type NativeCellValueInput = Parameters<NativeWorkbook['setCellValue']>[2];

/** True for the date and formula members of a declared cell value input. */
function isStructuredCellValue(
  value: NativeCellValueInput,
): value is Extract<NativeCellValueInput, object> {
  return typeof value === 'object' && value !== null;
}

function toNativeCellValue(value: NativeCellValueInput): NativeCellValueInput {
  if (!isStructuredCellValue(value)) return value;
  // An own-property copy: a polluted Object.prototype cannot supply `type`,
  // `result`, or `iso` to the native reader.
  const own = ownSnapshot(value);

  // The binding reads object fields through the prototype chain, so require
  // the discriminator and its payload as own properties: an inherited
  // `type: 'formula'` must not turn an object into a live formula. Other
  // `type` values are rejected by the binding.
  if (value.type === 'formula' || value.type === 'date') {
    const payload = value.type === 'formula' ? 'formula' : 'serial';

    if (!Object.hasOwn(value, 'type') || !Object.hasOwn(value, payload)) {
      throw new Error(`cell value objects must have own "type" and "${payload}" properties`);
    }
  }

  return own;
}

export interface ToJsonOptions extends TraversalOptions {
  /**
   * Use the first row as keys (true, the default), use column letters
   * (false), or provide custom key names. With the first row, an empty header
   * cell gives its column letter as the key, and a name that an earlier column
   * already uses gets the suffix `_2`, `_3`, and so on.
   */
  header?: boolean | string[];
}

/** Policy for text that spreadsheet applications may interpret as a formula. */
export type CsvFormulaPolicy = 'spreadsheet-safe' | 'raw-exchange';

/**
 * Maximum UTF-8 bytes returned by one CSV serialization of an untrusted
 * workbook. Trusted workbooks have no default CSV limit.
 */
export const MAX_CSV_OUTPUT_BYTES = 64 * 1024 * 1024;

const CSV_TRANSFER_BASE_BYTES = 64;
const CSV_TRANSFER_OVERHEAD_FACTOR = 21;
const DEFAULT_CSV_TRANSFER_BYTES = 512 * 1024 * 1024;

export interface ToCsvOptions extends TraversalOptions {
  /**
   * Traversal limits; maxOutputBytes bounds the returned UTF-8 CSV. On an
   * untrusted workbook it is capped at {@link MAX_CSV_OUTPUT_BYTES}.
   */
  limits?: TraversalLimits;
  /** Field delimiter. Default: "," */
  delimiter?: string;
  /** Quote character. Default: '"' */
  quote?: string;
  /** Line ending. Default: "\n" */
  lineEnding?: string;
  /** Formula-capable text policy. Default: "spreadsheet-safe". */
  formulaPolicy?: CsvFormulaPolicy;
}

/** Default traversal output ceiling, matching the native traversal default. */
const DEFAULT_TRAVERSAL_OUTPUT_BYTES = 512 * 1024 * 1024;

export interface ToHtmlOptions extends TraversalOptions {
  /**
   * Traversal limits; maxOutputBytes bounds both the native transfer buffer
   * and the returned UTF-8 HTML. Default: 512 MiB for untrusted workbooks,
   * unlimited for trusted ones.
   */
  limits?: TraversalLimits;
  /** CSS class name for the table element. */
  className?: string;
}

export interface FromJsonOptions {
  /** Write column headers as the first row (true), or provide custom headers. */
  header?: boolean | string[];
  /** Top-left cell to start writing. Default: "A1" */
  startCell?: string;
  /** Per-operation finite import limits. Omitted fields use secure defaults. */
  limits?: FromJsonLimits;
  /**
   * How `{ type: 'formula' }` cell objects are imported. `'allow'` (the
   * default) writes them as live formulas with any supplied cached result,
   * `'reject'` throws a TypeError before anything is written, and `'text'`
   * stores the formula source as a plain string cell. Plain strings are never
   * turned into formulas under any setting. Use `'reject'` or `'text'` for
   * JSON from untrusted sources: a formula object can carry DDE, WEBSERVICE,
   * or HYPERLINK payloads together with a harmless-looking cached result.
   */
  formulas?: FromJsonFormulaPolicy;
}

/** Treatment of `{ type: 'formula' }` cell objects in `fromJSON`. */
export type FromJsonFormulaPolicy = 'allow' | 'reject' | 'text';

/** Resolve the `formulas` option, rechecking it at runtime for untyped callers. */
function resolveFromJsonFormulaPolicy(
  value: FromJsonFormulaPolicy | undefined,
): FromJsonFormulaPolicy {
  if (value === undefined) return 'allow';

  if (value === 'allow' || value === 'reject' || value === 'text') return value;
  throw new TypeError("formulas must be 'allow', 'reject', or 'text'");
}

/** Finite limits for one `fromJSON` import operation. */
export interface FromJsonLimits {
  /** Maximum number of data and header rows written. */
  maxRows?: number;
  /** Maximum number of distinct imported columns. */
  maxColumns?: number;
  /** Maximum number of coordinate-bearing cells staged for one import. */
  maxCells?: number;
  /** Maximum logical bytes retained by the import staging representation. */
  maxRetainedBytes?: number;
}

const EXCEL_MAX_ROWS = 1_048_576;
const EXCEL_MAX_COLUMNS = 16_384;
const DEFAULT_FROM_JSON_MAX_CELLS = 10_000_000;
const HARD_FROM_JSON_MAX_CELLS = 100_000_000;
const DEFAULT_FROM_JSON_MAX_RETAINED_BYTES = 512 * 1_024 * 1_024;
const HARD_FROM_JSON_MAX_RETAINED_BYTES = 2 * 1_024 * 1_024 * 1_024;
const FROM_JSON_KEY_OVERHEAD_BYTES = 16;
const FROM_JSON_ENTRY_OVERHEAD_BYTES = 64;

/** Excel's cell text limit in UTF-16 code units, the unit of `string.length`. */
const MAX_FROM_JSON_CELL_STRING_LENGTH = 32_767;
const MAX_FROM_JSON_DATE_ISO_BYTES = 64;

interface ResolvedFromJsonLimits {
  maxRows: number;
  maxColumns: number;
  maxCells: number;
  maxRetainedBytes: number;
}

function fromJsonLimitError(
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
  limit: number,
  observed: number,
): ResourceLimitError {
  return createResourceLimitError('JSON import resource limit exceeded', {
    code: 'resource_limit_exceeded',
    operation: 'data_traverse',
    category: 'structure',
    dimension,
    limit: BigInt(limit),
    observed: BigInt(Math.max(observed, limit + 1)),
    stage: 'validate',
  });
}

function resolveFromJsonLimit(
  value: number | undefined,
  fallback: number,
  hardLimit: number,
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
): number {
  if (value === undefined) return fallback;

  if (!Number.isSafeInteger(value) || value < 0) {
    throw new TypeError('JSON import limits must be non-negative safe integers');
  }

  if (value === 0) throw fromJsonLimitError(dimension, 0, 1);

  if (value > hardLimit) throw fromJsonLimitError(dimension, hardLimit, value);

  return value;
}

function resolveFromJsonLimits(limits: FromJsonLimits | undefined): ResolvedFromJsonLimits {
  if (limits !== undefined && !isNonArrayObject(limits)) {
    throw new TypeError('JSON import limits must be an object');
  }

  return {
    maxRows: resolveFromJsonLimit(limits?.maxRows, EXCEL_MAX_ROWS, EXCEL_MAX_ROWS, 'row_count'),
    maxColumns: resolveFromJsonLimit(
      limits?.maxColumns,
      EXCEL_MAX_COLUMNS,
      EXCEL_MAX_COLUMNS,
      'column_count',
    ),
    maxCells: resolveFromJsonLimit(
      limits?.maxCells,
      DEFAULT_FROM_JSON_MAX_CELLS,
      HARD_FROM_JSON_MAX_CELLS,
      'cell_count',
    ),
    maxRetainedBytes: resolveFromJsonLimit(
      limits?.maxRetainedBytes,
      DEFAULT_FROM_JSON_MAX_RETAINED_BYTES,
      HARD_FROM_JSON_MAX_RETAINED_BYTES,
      'retained_bytes',
    ),
  };
}

function checkFromJsonLimit(
  dimension: 'row_count' | 'column_count' | 'cell_count' | 'retained_bytes',
  limit: number,
  observed: number,
): void {
  if (observed > limit) throw fromJsonLimitError(dimension, limit, observed);
}

function checkedFromJsonAdd(
  current: number,
  additional: number,
  limit: number,
  dimension: 'cell_count' | 'retained_bytes',
): number {
  const observed = current + additional;

  if (!Number.isSafeInteger(observed)) {
    throw fromJsonLimitError(dimension, limit, limit + 1);
  }

  checkFromJsonLimit(dimension, limit, observed);

  return observed;
}

interface OwnDataProperty {
  present: boolean;
  value: unknown;
}

interface JsonCellSnapshot {
  value: NativeJsCellEntry['value'];
  retainedBytes: number;
}

interface JsonDateSnapshot {
  value: NativeDateValueInput;
  retainedBytes: number;
}

interface JsonFormulaResultSnapshot {
  value: NativeFormulaResultValueInput;
  retainedBytes: number;
}

function ownDataProperty(value: UntrustedObject, key: string): OwnDataProperty {
  const descriptor = Object.getOwnPropertyDescriptor(value, key);

  if (descriptor === undefined) return { present: false, value: undefined };

  if (!('value' in descriptor)) throw new TypeError('JSON values must use data properties');

  return { present: true, value: descriptor.value };
}

/** Snapshot a date object; callers have already verified a non-null, non-array object. */
function snapshotDateValue(candidate: UntrustedObject, knownKind?: 'date'): JsonDateSnapshot {
  const kind = knownKind ?? ownDataProperty(candidate, 'type').value;
  const serial = ownDataProperty(candidate, 'serial');
  const iso = ownDataProperty(candidate, 'iso');

  if (
    kind !== 'date' ||
    !isNumberValue(serial.value) ||
    !Number.isFinite(serial.value) ||
    (iso.value !== null && iso.value !== undefined && !isStringValue(iso.value))
  ) {
    throw new TypeError('Invalid JSON cell value');
  }

  const isoBytes = isStringValue(iso.value) ? utf8ByteLength(iso.value) : 0;

  if (isoBytes > MAX_FROM_JSON_DATE_ISO_BYTES) {
    throw new TypeError('Invalid JSON cell value');
  }

  return {
    value: Object.freeze({
      type: 'date',
      serial: serial.value,
      iso: isStringValue(iso.value) ? iso.value : undefined,
    }),
    retainedBytes: 16 + isoBytes,
  };
}

/** Snapshot a formula result; callers have already verified a non-null, non-array object. */
function snapshotFormulaResult(candidate: UntrustedObject): JsonFormulaResultSnapshot {
  const valueType = ownDataProperty(candidate, 'valueType');
  const stringValue = ownDataProperty(candidate, 'value');
  const numberValue = ownDataProperty(candidate, 'numberValue');
  const boolValue = ownDataProperty(candidate, 'boolValue');
  const date = ownDataProperty(candidate, 'date');
  const hasValue = stringValue.present && stringValue.value !== undefined;
  const hasNumber = numberValue.present && numberValue.value !== undefined;
  const hasBoolean = boolValue.present && boolValue.value !== undefined;
  const hasDate = date.present && date.value !== undefined;

  switch (valueType.value) {
    case 'empty':
      if (hasValue || hasNumber || hasBoolean || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      return { value: Object.freeze({ valueType: 'empty' }), retainedBytes: 0 };
    case 'boolean':
      if (!isBooleanValue(boolValue.value) || hasValue || hasNumber || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      return {
        value: Object.freeze({ valueType: 'boolean', boolValue: boolValue.value }),
        retainedBytes: 1,
      };
    case 'number':
      if (
        !isNumberValue(numberValue.value) ||
        !Number.isFinite(numberValue.value) ||
        hasValue ||
        hasBoolean ||
        hasDate
      ) {
        throw new TypeError('Invalid JSON formula result');
      }

      return {
        value: Object.freeze({ valueType: 'number', numberValue: numberValue.value }),
        retainedBytes: 8,
      };
    case 'date': {
      if (hasValue || hasNumber || hasBoolean || !hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      if (!isNonArrayObject(date.value)) throw new TypeError('Invalid JSON cell value');

      const snapshot = snapshotDateValue(date.value);

      return {
        value: Object.freeze({ valueType: 'date', date: snapshot.value }),
        retainedBytes: snapshot.retainedBytes,
      };
    }

    case 'error':
    case 'string': {
      if (!isStringValue(stringValue.value) || hasNumber || hasBoolean || hasDate) {
        throw new TypeError('Invalid JSON formula result');
      }

      if (stringValue.value.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
        throw new TypeError('JSON cell string exceeds the Excel limit');
      }

      return {
        value: Object.freeze({ valueType: valueType.value, value: stringValue.value }),
        retainedBytes: utf8ByteLength(stringValue.value),
      };
    }

    default:
      throw new TypeError('Invalid JSON formula result');
  }
}

/** Snapshot an optional formula result after verifying it is a non-null, non-array object. */
function snapshotOptionalFormulaResult(result: OwnDataProperty): JsonFormulaResultSnapshot | null {
  if (result.value === undefined) return null;

  if (!isNonArrayObject(result.value)) throw new TypeError('Invalid JSON formula result');

  return snapshotFormulaResult(result.value);
}

/**
 * Snapshot one imported cell. The declared type is the public input contract;
 * every member is still checked at runtime because callers may pass any value.
 * `formulas` decides whether a formula object is kept, rejected, or stored
 * as its formula source text.
 */
function snapshotJsonCellValue(
  value: CellValueInput | undefined,
  formulas: FromJsonFormulaPolicy,
): JsonCellSnapshot {
  if (value === undefined || value === null) return { value: null, retainedBytes: 0 };

  if (isStringValue(value)) {
    if (value.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
      throw new TypeError('JSON cell string exceeds the Excel limit');
    }

    return { value, retainedBytes: utf8ByteLength(value) };
  }

  if (isBooleanValue(value)) return { value, retainedBytes: 1 };

  if (isNumberValue(value)) {
    if (!Number.isFinite(value)) throw new TypeError('Invalid JSON cell value');

    return { value, retainedBytes: 8 };
  }

  if (!isNonArrayObject(value)) throw new TypeError('Invalid JSON cell value');

  const candidate = value;
  const kind = ownDataProperty(candidate, 'type');

  if (kind.value === 'date') return snapshotDateValue(candidate, 'date');

  if (kind.value !== 'formula') throw new TypeError('Invalid JSON cell value');

  if (formulas === 'reject') {
    throw new TypeError("JSON formula cells are rejected by the formulas: 'reject' option");
  }

  const formula = ownDataProperty(candidate, 'formula');
  const result = ownDataProperty(candidate, 'result');

  if (!isStringValue(formula.value)) throw new TypeError('Invalid JSON cell value');

  // Store the source through the plain-string path, which applies the cell length limit.
  if (formulas === 'text') return snapshotJsonCellValue(formula.value, formulas);

  const resultSnapshot = snapshotOptionalFormulaResult(result);

  return {
    value: Object.freeze({
      type: 'formula',
      formula: formula.value,
      result: resultSnapshot?.value,
    }),
    retainedBytes: utf8ByteLength(formula.value) + (resultSnapshot?.retainedBytes ?? 0),
  };
}

function* jsonRecordKeys(record: Record<string, CellValueInput>): Generator<string> {
  if (isProxy(record)) {
    throw new TypeError('JSON import rows must be plain objects');
  }

  const prototype = Object.getPrototypeOf(record);

  if (prototype !== null && prototype !== Object.prototype) {
    throw new TypeError('JSON import rows must be plain objects');
  }

  if (prototype === Object.prototype) {
    for (const inheritedKey in Object.prototype) {
      throw new TypeError('JSON import rows require an unmodified object prototype', {
        cause: `inherited key "${inheritedKey}"`,
      });
    }
  }

  for (const key in record) {
    yield key;
  }
}

function jsonRecordValue(
  record: Record<string, CellValueInput>,
  key: string,
): CellValueInput | undefined {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);

  if (descriptor === undefined || !descriptor.enumerable || !('value' in descriptor)) {
    throw new TypeError('JSON import rows must use enumerable data properties');
  }

  return descriptor.value;
}

function jsonArrayLength<Element>(value: readonly Element[]): number {
  const descriptor = Object.getOwnPropertyDescriptor(value, 'length');

  if (
    descriptor === undefined ||
    !('value' in descriptor) ||
    !Number.isSafeInteger(descriptor.value) ||
    descriptor.value < 0
  ) {
    throw new TypeError('Invalid JSON array');
  }

  return descriptor.value;
}

function jsonArrayElement<Element>(value: readonly Element[], index: number): Element {
  const descriptor = Object.getOwnPropertyDescriptor(value, String(index));

  if (descriptor === undefined || !descriptor.enumerable || !('value' in descriptor)) {
    throw new TypeError('JSON arrays must use dense data properties');
  }

  return descriptor.value;
}

/** True for the date member of a decoded sheet cell value. */
function isSheetDateValue(value: SheetDataCellValue): value is DateValue {
  return typeof value === 'object' && value !== null;
}

function cellValueToString(v: SheetDataCellValue): string {
  if (v === null || v === undefined) return '';

  if (isSheetDateValue(v) && v.type === 'date') return v.iso ?? String(v.serial);

  return String(v);
}

function isFormulaLeadingCharacter(character: string): boolean {
  const codePoint = character.codePointAt(0);

  return (
    character === '\uFEFF' ||
    /\s/u.test(character) ||
    (codePoint !== undefined && (codePoint <= 0x1f || (codePoint >= 0x7f && codePoint <= 0x9f)))
  );
}

function isFormulaCapableText(value: string): boolean {
  for (const character of value) {
    if (isFormulaLeadingCharacter(character)) continue;

    return '=+-@'.includes(character);
  }

  return false;
}

function csvFormulaPolicy(value: CsvFormulaPolicy | undefined): CsvFormulaPolicy {
  const policy = value ?? 'spreadsheet-safe';

  if (policy !== 'spreadsheet-safe' && policy !== 'raw-exchange') {
    throw new TypeError('formulaPolicy must be "spreadsheet-safe" or "raw-exchange"');
  }

  return policy;
}

function validateCsvSyntax(
  delimiter: string,
  quote: string,
  lineEnding: string,
  formulaPolicy: CsvFormulaPolicy,
): void {
  if ([...delimiter].length !== 1 || [...quote].length !== 1) {
    throw new TypeError('delimiter and quote must each be one character');
  }

  const isControl = (value: string): boolean => {
    const codePoint = value.codePointAt(0);

    return (
      codePoint === undefined ||
      codePoint <= 0x1f ||
      codePoint === 0x7f ||
      (codePoint >= 0x80 && codePoint <= 0x9f)
    );
  };

  if (delimiter === quote || isControl(delimiter) || isControl(quote)) {
    throw new TypeError('delimiter and quote must be distinct non-control characters');
  }

  if (lineEnding !== '\n' && lineEnding !== '\r\n') {
    throw new TypeError('lineEnding must be "\\n" or "\\r\\n"');
  }

  if (formulaPolicy === 'spreadsheet-safe' && [delimiter, quote].some(isFormulaCapableText)) {
    throw new TypeError('CSV syntax must not introduce a spreadsheet formula');
  }
}

/**
 * The CSV output limit: the requested `maxOutputBytes`, capped at
 * {@link MAX_CSV_OUTPUT_BYTES} unless `trusted`; without a request, that
 * cap, or `Infinity` when `trusted`.
 */
function csvOutputLimit(options: ToCsvOptions | undefined, trusted: boolean): number {
  const requested = options?.limits?.maxOutputBytes;

  if (requested === undefined) return trusted ? Infinity : MAX_CSV_OUTPUT_BYTES;

  if (!Number.isSafeInteger(requested) || requested <= 0) {
    throw new TypeError('maxOutputBytes must be a positive safe integer');
  }

  return trusted ? requested : Math.min(requested, MAX_CSV_OUTPUT_BYTES);
}

/**
 * Traversal options for the row buffer behind a CSV of at most
 * `outputLimit` bytes. A trusted workbook keeps no transfer ceiling of its
 * own: without a CSV limit the workbook's traversal limits apply.
 */
function csvTraversalOptions(
  options: ToCsvOptions | undefined,
  outputLimit: number,
  trusted: boolean,
): TraversalOptions {
  const limits = options?.limits;

  const traversal = {
    maxRows: limits?.maxRows,
    maxColumns: limits?.maxColumns,
    maxCells: limits?.maxCells,
  };

  // With R rows, C cells, and F field bytes, sparse v2 is at most
  // 16 + 10R + 10C + F. CSV has R <= C and at least F + C - 1
  // bytes, so 64 + 21 * CSV is a conservative sparse admission bound.
  // Dense v1 may also carry the workbook SST and fails closed at this
  // derived limit. Untrusted workbooks retain the library's finite default
  // ceiling overall.
  const derivedTransferCandidate =
    CSV_TRANSFER_BASE_BYTES + outputLimit * CSV_TRANSFER_OVERHEAD_FACTOR;

  if (trusted) {
    return {
      mode: options?.mode,
      limits: {
        ...traversal,
        maxOutputBytes: Number.isSafeInteger(derivedTransferCandidate)
          ? derivedTransferCandidate
          : undefined,
      },
    };
  }

  if (!Number.isSafeInteger(derivedTransferCandidate)) {
    throw new TypeError('derived CSV transfer limit must be a safe integer');
  }

  const derivedTransferLimit = Math.min(DEFAULT_CSV_TRANSFER_BYTES, derivedTransferCandidate);

  return {
    mode: options?.mode,
    limits: { ...traversal, maxOutputBytes: derivedTransferLimit },
  };
}

/** SheetData options for a row buffer of a workbook: no positional limit when trusted. */
function sheetDataOptions(trusted: boolean): SheetDataOptions | undefined {
  return trusted ? { maxPositionalCells: Infinity } : undefined;
}

function csvOutputLimitError(limit: number, observed: number): ResourceLimitError {
  const hint = limit === MAX_CSV_OUTPUT_BYTES ? TRUST_HINT_SUFFIX : '';

  return createResourceLimitError(`resource limit exceeded during CSV serialization${hint}`, {
    code: 'resource_limit_exceeded' as const,
    operation: 'export' as const,
    category: 'output' as const,
    dimension: 'output_bytes' as const,
    limit: BigInt(limit),
    observed: BigInt(observed),
    stage: 'serialize' as const,
  });
}

const HTML_TABLE_CLOSE = '</table>';

/** One empty table cell covering `count` columns. */
function emptyHtmlCells(count: number): string {
  return count === 1 ? '<td></td>' : `<td colspan="${count}"></td>`;
}

/** Add `bytes` to `observed`; throw the HTML output limit error when the total exceeds `limit`. */
function chargeHtmlOutput(observed: number, bytes: number, limit: number): number {
  const next = observed + bytes;

  if (next > limit || !Number.isSafeInteger(next)) {
    throw htmlOutputLimitError(limit, Number.isSafeInteger(next) ? next : limit + 1);
  }

  return next;
}

function htmlOutputLimitError(limit: number, observed: number): ResourceLimitError {
  const hint = limit === DEFAULT_TRAVERSAL_OUTPUT_BYTES ? TRUST_HINT_SUFFIX : '';

  return createResourceLimitError(`resource limit exceeded during HTML serialization${hint}`, {
    code: 'resource_limit_exceeded' as const,
    operation: 'export' as const,
    category: 'output' as const,
    dimension: 'output_bytes' as const,
    limit: BigInt(limit),
    observed: BigInt(observed),
    stage: 'serialize' as const,
  });
}

interface CsvCell {
  value: SheetDataCellValue;
  formula?: boolean;
  cellType?: CellTypeName;
}

/**
 * Rows to serialize as CSV. Dense rows are positional from `leadingEmptyFields`
 * + 1 and span `maxColumns`; sparse rows carry absolute columns and span
 * columns 1 through `lastColumn`.
 */
type CsvRows =
  | { mode: 'dense'; rows: CsvCell[][]; leadingEmptyFields: number; maxColumns: number }
  | { mode: 'sparse'; rows: TypedOccupiedCell[][]; lastColumn: number };

function countOccurrences(value: string, needle: string): number {
  let count = 0;
  let offset = 0;

  while (true) {
    const index = value.indexOf(needle, offset);

    if (index === -1) return count;
    count++;
    offset = index + needle.length;
  }
}

function csvField(
  row: CsvCell[],
  column: number,
  leadingEmptyFields: number,
  formulaPolicy: CsvFormulaPolicy,
): string {
  const rowColumn = column - leadingEmptyFields;

  return csvCellField(
    rowColumn >= 0 && rowColumn < row.length ? row[rowColumn] : undefined,
    formulaPolicy,
  );
}

/** CSV text of one cell before quoting; `undefined` is an empty field. */
function csvCellField(cell: CsvCell | undefined, formulaPolicy: CsvFormulaPolicy): string {
  const value = cell?.value ?? null;
  const isFormula = cell?.formula === true || cell?.cellType === 'formula';
  const field = isFormula ? `=${cellValueToString(value)}` : cellValueToString(value);

  return formulaPolicy === 'spreadsheet-safe' &&
    (isFormula || isStringValue(value)) &&
    isFormulaCapableText(field)
    ? `'${field}`
    : field;
}

/**
 * Fields up to this many UTF-16 code units are scanned in one pass; longer
 * fields use includes(), whose native search is faster on long text.
 */
const MAX_SCANNED_CSV_FIELD_LENGTH = 32;

/**
 * Number of quote characters in `field` when it must be quoted, or -1 when
 * it is written as is. Spreadsheet-safe output (`quoteSeparators`) also
 * quotes the other common list separators, matching Rust serialize_csv, so a
 * reader that splits on them cannot start an unneutralized field inside it.
 */
function csvQuoteCount(
  field: string,
  delimiter: string,
  quote: string,
  quoteSeparators: boolean,
): number {
  if (
    delimiter.length === 1 &&
    quote.length === 1 &&
    field.length <= MAX_SCANNED_CSV_FIELD_LENGTH
  ) {
    const delimiterCode = delimiter.charCodeAt(0);
    const quoteCode = quote.charCodeAt(0);
    let needsQuotes = false;
    let quoteCount = 0;

    // One pass over the UTF-16 code units finds every syntax character
    // that the includes() checks below would find.
    for (let index = 0; index < field.length; index++) {
      const code = field.charCodeAt(index);

      if (code === quoteCode) {
        quoteCount++;
        needsQuotes = true;
      } else if (
        code === delimiterCode ||
        code === 0x0a ||
        code === 0x0d ||
        (quoteSeparators && (code === 0x2c || code === 0x3b || code === 0x09))
      ) {
        needsQuotes = true;
      }
    }

    return needsQuotes ? quoteCount : -1;
  }

  // A separator equal to the delimiter was already checked.
  const needsQuotes =
    field.includes(delimiter) ||
    field.includes(quote) ||
    field.includes('\n') ||
    field.includes('\r') ||
    (quoteSeparators &&
      ((delimiter !== ',' && field.includes(',')) ||
        (delimiter !== ';' && field.includes(';')) ||
        field.includes('\t')));

  return needsQuotes ? countOccurrences(field, quote) : -1;
}

/** Output bytes of `field` after quoting as `csvQuoteCount` decided. */
function csvFieldBytes(field: string, quoteCount: number, quoteBytes: number): number {
  return utf8ByteLength(field) + (quoteCount < 0 ? 0 : (quoteCount + 2) * quoteBytes);
}

/** `field` quoted as `csvQuoteCount` decided, with every quote doubled. */
function quoteCsvField(
  field: string,
  quoteCount: number,
  quote: string,
  quotePattern: RegExp,
): string {
  if (quoteCount < 0) return field;

  return quote + (quoteCount === 0 ? field : field.replace(quotePattern, quote + quote)) + quote;
}

/**
 * Add `bytes` to the CSV output size `observed` and return the sum; throw
 * the CSV limit error when the sum is above `limit` or not a safe integer.
 */
function chargeCsvOutput(observed: number, bytes: number, limit: number): number {
  const next = observed + bytes;

  if (!Number.isSafeInteger(next) || next > limit) {
    throw csvOutputLimitError(limit, Number.isSafeInteger(next) ? next : limit + 1);
  }

  return next;
}

// Module functions with primitive state rather than per-call closures or
// encoder objects: optimized code for a closure or for an object shape that
// dies with the call is discarded at the next garbage collection.
function encodeCsvOutput(
  input: CsvRows,
  delimiter: string,
  quote: string,
  lineEnding: string,
  formulaPolicy: CsvFormulaPolicy,
  limit: number,
): string {
  const delimiterBytes = utf8ByteLength(delimiter);
  const quoteBytes = utf8ByteLength(quote);
  const lineEndingBytes = utf8ByteLength(lineEnding);
  const quotePattern = new RegExp(escapeRegExp(quote), 'g');
  const quoteSeparators = formulaPolicy === 'spreadsheet-safe';
  const lines: string[] = [];
  let observed = 0;

  if (input.mode === 'sparse') {
    const { rows, lastColumn } = input;

    for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
      if (rowIndex > 0) observed = chargeCsvOutput(observed, lineEndingBytes, limit);
      // Write an empty field for every column without a cell, from column 1
      // through lastColumn as the Rust serializer does, so each value stays
      // under its header. A gap costs one charge.
      const fields: string[] = [];
      let position = 1;

      for (const cell of rows[rowIndex]) {
        observed = chargeCsvOutput(observed, (cell.column - position) * delimiterBytes, limit);

        while (fields.length < cell.column - 1) fields.push('');
        const field = csvCellField(cell, formulaPolicy);
        const quoteCount = csvQuoteCount(field, delimiter, quote, quoteSeparators);
        observed = chargeCsvOutput(observed, csvFieldBytes(field, quoteCount, quoteBytes), limit);
        fields.push(quoteCsvField(field, quoteCount, quote, quotePattern));
        position = cell.column;
      }

      observed = chargeCsvOutput(observed, (lastColumn - position) * delimiterBytes, limit);

      while (fields.length < lastColumn) fields.push('');
      lines.push(fields.join(delimiter));
    }

    return lines.join(lineEnding);
  }

  const { rows, leadingEmptyFields, maxColumns } = input;

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
    if (rowIndex > 0) observed = chargeCsvOutput(observed, lineEndingBytes, limit);
    const row = rows[rowIndex];
    const fieldCount = leadingEmptyFields + maxColumns;
    const escapedFields: string[] = [];

    for (let column = 0; column < fieldCount; column++) {
      if (column > 0) observed = chargeCsvOutput(observed, delimiterBytes, limit);
      const field = csvField(row, column, leadingEmptyFields, formulaPolicy);
      const quoteCount = csvQuoteCount(field, delimiter, quote, quoteSeparators);
      observed = chargeCsvOutput(observed, csvFieldBytes(field, quoteCount, quoteBytes), limit);
      escapedFields.push(quoteCsvField(field, quoteCount, quote, quotePattern));
    }

    lines.push(escapedFields.join(delimiter));
  }

  return lines.join(lineEnding);
}

function createJsonOutputObject(): Record<string, CellValue> {
  // SAFETY: Object.create(null) returns a fresh object with no own or inherited
  // properties, so it is an empty Record<string, CellValue>.
  return Object.create(null) as Record<string, CellValue>;
}

function finishJsonOutputObject(object: Record<string, CellValue>): Record<string, CellValue> {
  Object.setPrototypeOf(object, Object.prototype);

  return object;
}

/** Column letters for `count` consecutive columns starting at `minCol`. */
function columnLetterKeys(minCol: number, count: number): string[] {
  const keys = new Array<string>(count);

  for (let index = 0; index < count; index++) keys[index] = columnNumberToLetter(minCol + index);

  return keys;
}

/**
 * Object keys for the columns of a header row that starts at column `minCol`:
 * the header text, or the column letter where it is empty. A key that an
 * earlier column already has gets the first free suffix `_2`, `_3`, ...
 */
function headerKeys(minCol: number, headers: readonly string[]): string[] {
  const used = new Set<string>();
  const nextSuffix = new Map<string, number>();

  return headers.map((header, index) => {
    const base = header === '' ? columnNumberToLetter(minCol + index) : header;
    let key = base;

    if (used.has(base)) {
      let suffix = nextSuffix.get(base) ?? 2;

      while (used.has(`${base}_${suffix}`)) suffix++;
      key = `${base}_${suffix}`;
      nextSuffix.set(base, suffix + 1);
    }

    used.add(key);

    return key;
  });
}

/**
 * True when assigning each derived key to an ordinary object creates an own
 * data property: every key is a string absent from `Object.prototype`, so no
 * inherited setter, accessor, or read-only property can intercept the store.
 */
function jsonKeysAvoidPrototype(keys: readonly string[]): boolean {
  return keys.every((key) => isStringValue(key) && !(key in Object.prototype));
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** One-based column and row numbers of an A1-style cell reference. */
interface CellCoordinates {
  col: number;
  row: number;
}

function parseCellRef(ref: string): CellCoordinates {
  const match = ref.match(/^([A-Za-z]+)(\d+)$/);

  if (!match) {
    throw new TypeError('Invalid cell reference');
  }

  const letters = match[1].toUpperCase();
  let col = 0;

  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);

    if (col > EXCEL_MAX_COLUMNS) {
      throw fromJsonLimitError('column_count', EXCEL_MAX_COLUMNS, col);
    }
  }

  let row = 0;

  for (const digit of match[2]) {
    row = row * 10 + (digit.charCodeAt(0) - 48);

    if (row > EXCEL_MAX_ROWS) {
      throw fromJsonLimitError('row_count', EXCEL_MAX_ROWS, row);
    }
  }

  if (row === 0) throw new TypeError('Invalid cell reference');

  return { col, row };
}

function columnNumberToLetter(n: number): string {
  let name = '';
  let num = n;

  while (num > 0) {
    num--;
    name = String.fromCharCode(65 + (num % 26)) + name;
    num = Math.floor(num / 26);
  }

  return name;
}

/** Row data from streaming reader, matching JsRowData shape. */
type RowData = JsRowData;

/** Tag strings shared with `encode_stream_batch` in `src/conversions.rs`. */
const STREAM_TAGS = ['empty', 'string', 'number', 'boolean', 'error', 'formula', 'date'];
const STREAM_TAG_LITERAL = 0xff;
const STREAM_HAS_VALUE = 0x01;
const STREAM_HAS_NUMBER = 0x02;
const STREAM_HAS_BOOL = 0x04;
const STREAM_HAS_NESTED = 0x08;

const streamColumnNames: string[] = [''];

function streamColumnName(col: number): string {
  for (let next = streamColumnNames.length; next <= col; next++) {
    let num = next;
    let name = '';

    while (num > 0) {
      num--;
      name = String.fromCharCode(65 + (num % 26)) + name;
      num = Math.floor(num / 26);
    }

    streamColumnNames.push(name);
  }

  return streamColumnNames[col];
}

/**
 * Decode one buffer produced by `NativeSheetStreamReader.nextBatchBuffer`
 * into the same row objects `nextBatch` returns.
 */
class StreamBatchDecoder {
  #buf: Bytes;
  #view: DataView;
  #pos = 0;

  constructor(buf: Bytes) {
    // Zero-copy JS view with a stable hidden class; see `bytesView`.
    this.#buf = bytesView(buf.buffer, buf.byteOffset, buf.byteLength);
    this.#view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  }

  decode(): RowData[] {
    const rowCount = this.#u32();
    const rows: RowData[] = new Array(rowCount);

    for (let r = 0; r < rowCount; r++) {
      const row = this.#u32();
      const cellCount = this.#u32();
      const cells: JsRowData['cells'] = new Array(cellCount);

      for (let c = 0; c < cellCount; c++) {
        cells[c] = this.#cell();
      }

      rows[r] = { row, cells };
    }

    if (this.#pos !== this.#buf.length) {
      throw new Error('Invalid stream batch: trailing bytes');
    }

    return rows;
  }

  #cell(): JsRowData['cells'][number] {
    const col = this.#view.getUint16(this.#pos, true);
    this.#pos += 2;

    const cell: JsRowData['cells'][number] = {
      column: streamColumnName(col),
      valueType: this.#tag(),
    };

    const flags = this.#u8();

    if (flags & STREAM_HAS_VALUE) cell.value = this.#str();

    if (flags & STREAM_HAS_NUMBER) cell.numberValue = this.#f64();

    if (flags & STREAM_HAS_BOOL) cell.boolValue = this.#u8() !== 0;

    if (flags & STREAM_HAS_NESTED) {
      const formula: NonNullable<JsRowData['cells'][number]['formula']> = {
        type: this.#tag(),
        formula: this.#str(),
      };

      if (this.#u8() !== 0) {
        const result: NonNullable<typeof formula.result> = { valueType: this.#tag() };
        const resultFlags = this.#u8();

        if (resultFlags & STREAM_HAS_VALUE) result.value = this.#str();

        if (resultFlags & STREAM_HAS_NUMBER) result.numberValue = this.#f64();

        if (resultFlags & STREAM_HAS_BOOL) result.boolValue = this.#u8() !== 0;

        if (resultFlags & STREAM_HAS_NESTED) {
          const date: NonNullable<typeof result.date> = {
            type: this.#tag(),
            serial: this.#f64(),
            iso: null,
          };

          if (this.#u8() !== 0) date.iso = this.#str();
          result.date = date;
        }

        formula.result = result;
      }

      cell.formula = formula;
    }

    return cell;
  }

  #u8(): number {
    const value = this.#view.getUint8(this.#pos);
    this.#pos += 1;

    return value;
  }

  #u32(): number {
    const value = this.#view.getUint32(this.#pos, true);
    this.#pos += 4;

    return value;
  }

  #f64(): number {
    const value = this.#view.getFloat64(this.#pos, true);
    this.#pos += 8;

    return value;
  }

  #str(): string {
    const length = this.#u32();
    const start = this.#pos;
    const end = start + length;

    if (end > this.#buf.length) throw new Error('Invalid stream batch: truncated string');
    this.#pos = end;

    return utf8Slice(this.#buf, start, end);
  }

  #tag(): string {
    const code = this.#u8();

    if (code === STREAM_TAG_LITERAL) return this.#str();
    const tag = STREAM_TAGS[code];

    if (tag === undefined) throw new Error('Invalid stream batch: unknown tag');

    return tag;
  }
}

/** Forward-only streaming reader for worksheet data. Reads rows in batches. */
class SheetStreamReader {
  #native: NativeSheetStreamReader;
  #defaultBatchSize: number;

  /** @internal Use Workbook.openSheetReader() instead. */
  constructor(native: NativeSheetStreamReader, defaultBatchSize: number) {
    this.#native = native;
    this.#defaultBatchSize = defaultBatchSize;
  }

  /**
   * Read the next batch of rows. Returns an array of row data objects, or
   * null when there are no more rows.
   */
  async next(batchSize?: number): Promise<RowData[] | null> {
    const size = batchSize ?? this.#defaultBatchSize;
    const buf = this.#native.nextBatchBuffer(size);

    return buf === null ? null : new StreamBatchDecoder(buf).decode();
  }

  /** Close the reader and release resources. */
  async close(): Promise<void> {
    this.#native.close();
  }

  /** Async iterator that yields batches of rows. */
  async *[Symbol.asyncIterator](): AsyncGenerator<RowData[], void, undefined> {
    try {
      while (true) {
        const batch = await this.next();

        if (batch === null) break;
        yield batch;
      }
    } finally {
      await this.close();
    }
  }
}

/** The native writer behind a {@link JsStreamWriter}. */
let nativeStreamWriter: (writer: JsStreamWriter) => NativeStreamWriter;

/**
 * Forward-only writer for one new worksheet. Create it with
 * `Workbook.newStreamWriter()` and pass it to `Workbook.applyStreamWriter()`.
 */
class JsStreamWriter {
  #native: NativeStreamWriter;

  static {
    nativeStreamWriter = (writer) => writer.#native;
  }

  /** @internal Use Workbook.newStreamWriter() instead. */
  constructor(native: NativeStreamWriter) {
    this.#native = native;
  }

  /** Get the sheet name. */
  get sheetName(): string {
    return this.#native.sheetName;
  }

  /** Set column width (1-based column number). */
  setColWidth(col: number, width: number): void {
    this.#native.setColWidth(col, width);
  }

  /** Set column width for a range of columns. */
  setColWidthRange(minCol: number, maxCol: number, width: number): void {
    this.#native.setColWidthRange(minCol, maxCol, width);
  }

  /** Write a row of values. Rows must be written in ascending order. */
  writeRow(row: number, values: NativeCellValueInput[]): void {
    this.#native.writeRow(row, values.map(toNativeCellValue));
  }

  /**
   * Write multiple rows at once starting at the given row number.
   * More efficient than calling writeRow in a loop because it crosses
   * the FFI boundary only once.
   */
  writeRows(startRow: number, rows: NativeCellValueInput[][]): void {
    this.#native.writeRows(
      startRow,
      rows.map((row) => row.map(toNativeCellValue)),
    );
  }

  /** Write a row with a specific style ID applied to all cells. */
  writeRowWithStyle(row: number, values: NativeCellValueInput[], styleId: number): void {
    this.#native.writeRowWithStyle(row, values.map(toNativeCellValue), styleId);
  }

  /** Add a merge cell reference (e.g., "A1:C3"). */
  addMergeCell(reference: string): void {
    this.#native.addMergeCell(reference);
  }

  /** Set column style for a single column (1-based). */
  setColStyle(col: number, styleId: number): void {
    this.#native.setColStyle(col, styleId);
  }

  /** Set column visibility (1-based). */
  setColVisible(col: number, visible: boolean): void {
    this.#native.setColVisible(col, visible);
  }

  /** Set column outline level (1-based, level 0-7). */
  setColOutlineLevel(col: number, level: number): void {
    this.#native.setColOutlineLevel(col, level);
  }

  /**
   * Set freeze panes. `topLeftCell` is the cell below and to the right of the
   * frozen area (e.g., "A2" freezes row 1).
   */
  setFreezePanes(topLeftCell: string): void {
    this.#native.setFreezePanes(topLeftCell);
  }

  /**
   * Discard the rows written so far and release the writer's spool file now
   * instead of at garbage collection. Calling it again, or after
   * applyStreamWriter, does nothing. Later writes throw
   * "StreamWriter already consumed".
   */
  close(): void {
    this.#native.close();
  }

  /** Same as {@link JsStreamWriter.close}, for `using` declarations. */
  [Symbol.dispose](): void {
    this.close();
  }
}

/**
 * Excel workbook for reading and writing .xlsx files.
 *
 * While the promise of `save`, `writeBuffer`, or `saveWithPassword` is
 * pending, methods that change the workbook, and `getComments` and
 * `getFormControls`, throw "workbook has an async save operation in progress".
 */
class Workbook {
  #native: NativeWorkbook;

  constructor() {
    this.#native = new NativeWorkbook();
  }

  static #wrap(native: NativeWorkbook): Workbook {
    const wb = new Workbook();
    wb.#native = native;

    return wb;
  }

  /** Open an existing .xlsx file from disk. */
  static openSync(
    path: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Workbook {
    return Workbook.#wrap(NativeWorkbook.openSync(path, toNativeOpenOptions(options)));
  }

  /** Open an existing .xlsx file from disk asynchronously. */
  static async open(
    path: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Promise<Workbook> {
    return Workbook.#wrap(await NativeWorkbook.open(path, toNativeOpenOptions(options)));
  }

  /** Open a workbook from an in-memory buffer. */
  static openBufferSync(
    data: Bytes,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Workbook {
    return Workbook.#wrap(NativeWorkbook.openBufferSync(data, toNativeOpenOptions(options)));
  }

  /** Open a workbook from an in-memory buffer asynchronously. */
  static async openBuffer(
    data: Bytes,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Promise<Workbook> {
    return Workbook.#wrap(await NativeWorkbook.openBuffer(data, toNativeOpenOptions(options)));
  }

  /** Open an encrypted .xlsx file using a password. */
  static openWithPasswordSync(
    path: string,
    password: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Workbook {
    return Workbook.#wrap(
      NativeWorkbook.openWithPasswordSync(path, password, toNativeOpenOptions(options)),
    );
  }

  /** Open an encrypted .xlsx file using a password asynchronously. */
  static async openWithPassword(
    path: string,
    password: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Promise<Workbook> {
    return Workbook.#wrap(
      await NativeWorkbook.openWithPassword(path, password, toNativeOpenOptions(options)),
    );
  }

  /** Open an encrypted workbook from an in-memory buffer. */
  static openBufferWithPasswordSync(
    data: Bytes,
    password: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Workbook {
    return Workbook.#wrap(
      NativeWorkbook.openBufferWithPasswordSync(data, password, toNativeOpenOptions(options)),
    );
  }

  /** Open an encrypted in-memory buffer asynchronously. */
  static async openBufferWithPassword(
    data: Bytes,
    password: string,
    options?: OpenOptions | JsOpenOptions | undefined | null,
  ): Promise<Workbook> {
    return Workbook.#wrap(
      await NativeWorkbook.openBufferWithPassword(data, password, toNativeOpenOptions(options)),
    );
  }

  /** Get the names of all sheets in workbook order. */
  get sheetNames(): string[] {
    return this.#native.sheetNames;
  }

  /**
   * Encryption scheme of the container this workbook was opened from, or
   * `null` when it was not opened with a password. `'standard'` contents
   * are not authenticated.
   */
  get encryptionType(): EncryptionType | null {
    return this.#native.encryptionType;
  }

  /**
   * How far the source of this workbook is trusted: `'untrusted'` for
   * opened files unless {@link OpenOptions.trust} says otherwise,
   * `'trusted'` for `new Workbook()`. Change it with {@link setTrust}.
   */
  get trust(): TrustLevel {
    return this.#native.trust;
  }

  /**
   * Raise the trust level. Operations started afterwards, including lazy
   * sheet loads, use the limits of `level`; limits set explicitly at open
   * keep their values, and checks made during open stay final. The same
   * level is a no-op. Lowering throws "workbook trust cannot be lowered
   * from trusted to untrusted" and leaves the workbook unchanged.
   */
  setTrust(level: TrustLevel): void {
    this.#native.setTrust(level);
  }

  /** Save the workbook to a .xlsx file using atomic replacement. See {@link SaveOptions}. */
  saveSync(
    path: string,
    limits?: SaveLimits | JsSaveLimits,
    options?: SaveOptions | JsSaveOptions,
  ): void {
    this.#native.saveSync(path, ownSnapshot(limits), ownSnapshot(options));
  }

  /** Save the workbook using destination-preserving atomic replacement. See {@link SaveOptions}. */
  async save(
    path: string,
    limits?: SaveLimits | JsSaveLimits,
    options?: SaveOptions | JsSaveOptions,
  ): Promise<void> {
    await this.#native.save(path, ownSnapshot(limits), ownSnapshot(options));
  }

  /** Serialize the workbook to an in-memory buffer. */
  writeBufferSync(limits?: SaveLimits | JsSaveLimits): Bytes {
    return toBytes(this.#native.writeBufferSync(ownSnapshot(limits)));
  }

  /** Serialize the workbook to an in-memory buffer asynchronously. */
  async writeBuffer(limits?: SaveLimits | JsSaveLimits): Promise<Bytes> {
    return toBytes(await this.#native.writeBuffer(ownSnapshot(limits)));
  }

  /** Save the workbook as an encrypted .xlsx file. See {@link SaveOptions}. */
  saveWithPasswordSync(
    path: string,
    password: string,
    limits?: CryptLimits | JsCryptLimits,
    options?: SaveOptions | JsSaveOptions,
  ): void {
    this.#native.saveWithPasswordSync(path, password, ownSnapshot(limits), ownSnapshot(options));
  }

  /** Save the workbook as an encrypted .xlsx file asynchronously. Both sync and async encrypted saves buffer in memory before encrypting, so peak memory is similar. */
  async saveWithPassword(
    path: string,
    password: string,
    limits?: CryptLimits | JsCryptLimits,
    options?: SaveOptions | JsSaveOptions,
  ): Promise<void> {
    await this.#native.saveWithPassword(path, password, ownSnapshot(limits), ownSnapshot(options));
  }

  /** Get the value of a cell. A formula cell returns a FormulaValue with its cached result. */
  getCellValue(sheet: string, cell: string): CellValue {
    // SAFETY: cell_value_to_read_value (src/conversions.rs) returns null, a
    // boolean, number, or string, a DateValue whose `type` is always "date", or
    // a FormulaValue whose `type` is always "formula" and whose result
    // `valueType` comes from cell_value_to_formula_result, which emits only the
    // literals FormulaResultValue lists. A date's `iso` is a string or null.
    return this.#native.getCellValue(sheet, cell) as CellValue;
  }

  /** Get the formatted display text for a cell, applying its number format. */
  getCellFormattedValue(sheet: string, cell: string): string {
    return this.#native.getCellFormattedValue(sheet, cell);
  }

  /** Set the value of a cell. Pass a string, number, boolean, date, formula, or null to clear. */
  setCellValue(sheet: string, cell: string, value: CellValueInput): void {
    this.#native.setCellValue(sheet, cell, toNativeCellValue(value));
  }

  /** Set multiple cell values at once. */
  setCellValues(sheet: string, cells: JsCellEntry[]): void {
    this.#native.setCellValues(
      sheet,
      cells.map(({ cell, value }) => ({ cell, value: toNativeCellValue(value) })),
    );
  }

  /** Set values in a single row starting from the given column. */
  setRowValues(sheet: string, row: number, startCol: string, values: CellValueInput[]): void {
    this.#native.setRowValues(sheet, row, startCol, values.map(toNativeCellValue));
  }

  /**
   * Set a block of cell values from a 2D array. `{ type: 'formula' }` values
   * become live formulas; validate untrusted data first, or import it with
   * `fromJSON` and `formulas: 'reject'`. Plain strings are always text.
   */
  setSheetData(
    sheet: string,
    data: CellValueInput[][],
    startCell?: string | undefined | null,
  ): void {
    this.#native.setSheetData(
      sheet,
      data.map((row) => row.map(toNativeCellValue)),
      startCell,
    );
  }

  /** Create a new empty sheet. Returns the 0-based sheet index. */
  newSheet(name: string): number {
    return this.#native.newSheet(name);
  }

  /** Delete a sheet by name. */
  deleteSheet(name: string): void {
    this.#native.deleteSheet(name);
  }

  /** Rename a sheet. */
  setSheetName(oldName: string, newName: string): void {
    this.#native.setSheetName(oldName, newName);
  }

  /** Copy a sheet. Returns the new sheet's 0-based index. */
  copySheet(source: string, target: string): number {
    return this.#native.copySheet(source, target);
  }

  /** Get the 0-based index of a sheet, or null if not found. */
  getSheetIndex(name: string): number | null {
    return this.#native.getSheetIndex(name);
  }

  /** Get the name of the active sheet. */
  getActiveSheet(): string {
    return this.#native.getActiveSheet();
  }

  /** Set the active sheet by name. */
  setActiveSheet(name: string): void {
    this.#native.setActiveSheet(name);
  }

  /** Insert empty rows starting at the given 1-based row number. */
  insertRows(sheet: string, startRow: number, count: number): void {
    this.#native.insertRows(sheet, startRow, count);
  }

  /** Remove a row (1-based). */
  removeRow(sheet: string, row: number): void {
    this.#native.removeRow(sheet, row);
  }

  /**
   * Remove `count` rows starting at the given 1-based row number and shift the
   * rows below them up. The part of the band past the last row is ignored, and
   * a count of 0 changes nothing. One call is much faster than `count` calls of
   * {@link removeRow} and has the same result.
   */
  removeRows(sheet: string, startRow: number, count: number): void {
    this.#native.removeRows(sheet, startRow, count);
  }

  /** Duplicate a row (1-based). */
  duplicateRow(sheet: string, row: number): void {
    this.#native.duplicateRow(sheet, row);
  }

  /** Set the height of a row (1-based). */
  setRowHeight(sheet: string, row: number, height: number): void {
    this.#native.setRowHeight(sheet, row, height);
  }

  /** Get the height of a row, or null if not explicitly set. */
  getRowHeight(sheet: string, row: number): number | null {
    return this.#native.getRowHeight(sheet, row);
  }

  /** Set whether a row is visible. */
  setRowVisible(sheet: string, row: number, visible: boolean): void {
    this.#native.setRowVisible(sheet, row, visible);
  }

  /** Get whether a row is visible. */
  getRowVisible(sheet: string, row: number): boolean {
    return this.#native.getRowVisible(sheet, row);
  }

  /** Set the outline level of a row (0-7). */
  setRowOutlineLevel(sheet: string, row: number, level: number): void {
    this.#native.setRowOutlineLevel(sheet, row, level);
  }

  /** Get the outline level of a row. Returns 0 if not set. */
  getRowOutlineLevel(sheet: string, row: number): number {
    return this.#native.getRowOutlineLevel(sheet, row);
  }

  /** Set the width of a column (e.g., "A", "B", "AA"). */
  setColWidth(sheet: string, col: string, width: number): void {
    this.#native.setColWidth(sheet, col, width);
  }

  /** Get the width of a column, or null if not explicitly set. */
  getColWidth(sheet: string, col: string): number | null {
    return this.#native.getColWidth(sheet, col);
  }

  /** Set whether a column is visible. */
  setColVisible(sheet: string, col: string, visible: boolean): void {
    this.#native.setColVisible(sheet, col, visible);
  }

  /** Get whether a column is visible. */
  getColVisible(sheet: string, col: string): boolean {
    return this.#native.getColVisible(sheet, col);
  }

  /** Set the outline level of a column (0-7). */
  setColOutlineLevel(sheet: string, col: string, level: number): void {
    this.#native.setColOutlineLevel(sheet, col, level);
  }

  /** Get the outline level of a column. Returns 0 if not set. */
  getColOutlineLevel(sheet: string, col: string): number {
    return this.#native.getColOutlineLevel(sheet, col);
  }

  /** Insert empty columns starting at the given column letter. */
  insertCols(sheet: string, col: string, count: number): void {
    this.#native.insertCols(sheet, col, count);
  }

  /** Remove a column by letter. */
  removeCol(sheet: string, col: string): void {
    this.#native.removeCol(sheet, col);
  }

  /**
   * Remove `count` columns starting at the given column letter and shift the
   * columns to their right left. The part of the band past the last column is
   * ignored, and a count of 0 changes nothing.
   */
  removeCols(sheet: string, col: string, count: number): void {
    this.#native.removeCols(sheet, col, count);
  }

  /** Add a style definition. Returns the style ID for use with setCellStyle. */
  addStyle(style: JsStyle): number {
    return this.#native.addStyle(ownSnapshot(style));
  }

  /** Get the style ID applied to a cell, or null if default. */
  getCellStyle(sheet: string, cell: string): number | null {
    return this.#native.getCellStyle(sheet, cell);
  }

  /** Apply a style ID to a cell. */
  setCellStyle(sheet: string, cell: string, styleId: number): void {
    this.#native.setCellStyle(sheet, cell, styleId);
  }

  /** Apply a style ID to an entire row. */
  setRowStyle(sheet: string, row: number, styleId: number): void {
    this.#native.setRowStyle(sheet, row, styleId);
  }

  /** Get the style ID for a row. Returns 0 if not set. */
  getRowStyle(sheet: string, row: number): number {
    return this.#native.getRowStyle(sheet, row);
  }

  /** Apply a style ID to an entire column. */
  setColStyle(sheet: string, col: string, styleId: number): void {
    this.#native.setColStyle(sheet, col, styleId);
  }

  /** Get the style ID for a column. Returns 0 if not set. */
  getColStyle(sheet: string, col: string): number {
    return this.#native.getColStyle(sheet, col);
  }

  /** Add a chart to a sheet. */
  addChart(sheet: string, fromCell: string, toCell: string, config: JsChartConfig): void {
    this.#native.addChart(sheet, fromCell, toCell, ownSnapshot(config));
  }

  /** Add an image to a sheet. */
  addImage(sheet: string, config: JsImageConfig): void {
    this.#native.addImage(sheet, ownSnapshot(config));
  }

  /** Add a shape to a sheet, anchored between two cells. */
  addShape(sheet: string, config: JsShapeConfig): void {
    this.#native.addShape(sheet, ownSnapshot(config));
  }

  /** Delete a chart anchored at the given cell. */
  deleteChart(sheet: string, cell: string): void {
    this.#native.deleteChart(sheet, cell);
  }

  /** Delete a picture anchored at the given cell. */
  deletePicture(sheet: string, cell: string): void {
    this.#native.deletePicture(sheet, cell);
  }

  /** Get all pictures anchored at the given cell. */
  getPictures(sheet: string, cell: string): JsPictureInfo[] {
    const pictures = this.#native.getPictures(sheet, cell);

    for (const picture of pictures) picture.data = toBytes(picture.data);

    return pictures;
  }

  /** Get all cells that have pictures anchored to them on the given sheet. */
  getPictureCells(sheet: string): string[] {
    return this.#native.getPictureCells(sheet);
  }

  /** Add a form control to a sheet. */
  addFormControl(sheet: string, config: JsFormControlConfig): void {
    this.#native.addFormControl(sheet, ownSnapshot(config));
  }

  /** Get all form controls on a sheet. */
  getFormControls(sheet: string): JsFormControlInfo[] {
    return this.#native.getFormControls(sheet);
  }

  /** Delete a form control by index. */
  deleteFormControl(sheet: string, index: number): void {
    this.#native.deleteFormControl(sheet, index);
  }

  /** Merge a range of cells on a sheet. */
  mergeCells(sheet: string, topLeft: string, bottomRight: string): void {
    this.#native.mergeCells(sheet, topLeft, bottomRight);
  }

  /** Remove a merged cell range from a sheet. */
  unmergeCell(sheet: string, reference: string): void {
    this.#native.unmergeCell(sheet, reference);
  }

  /** Get all merged cell ranges on a sheet. */
  getMergeCells(sheet: string): string[] {
    return this.#native.getMergeCells(sheet);
  }

  /** Add a data validation rule to a sheet. */
  addDataValidation(sheet: string, config: JsDataValidationConfig): void {
    this.#native.addDataValidation(sheet, ownSnapshot(config));
  }

  /** Get all data validations on a sheet. */
  getDataValidations(sheet: string): JsDataValidationConfig[] {
    return this.#native.getDataValidations(sheet);
  }

  /** Remove a data validation by sqref. */
  removeDataValidation(sheet: string, sqref: string): void {
    this.#native.removeDataValidation(sheet, sqref);
  }

  /**
   * Set conditional formatting rules on a cell range. `sqref` accepts cells,
   * two-cell ranges, and whole-column or whole-row ranges separated by
   * spaces; column and row ranges are stored the way Excel stores them
   * (`A:A` as `A1:A1048576`, `2:5` as `A2:XFD5`).
   */
  setConditionalFormat(sheet: string, sqref: string, rules: JsConditionalFormatRule[]): void {
    this.#native.setConditionalFormat(sheet, sqref, ownSnapshot(rules));
  }

  /** Get all conditional formatting rules for a sheet. */
  getConditionalFormats(sheet: string): JsConditionalFormatEntry[] {
    return this.#native.getConditionalFormats(sheet);
  }

  /**
   * Delete conditional formatting for a specific cell range. Matches stored
   * ranges exactly or in their normalized form, so `A:A` deletes rules
   * stored as `A1:A1048576`.
   */
  deleteConditionalFormat(sheet: string, sqref: string): void {
    this.#native.deleteConditionalFormat(sheet, sqref);
  }

  /** Add a comment to a cell. */
  addComment(sheet: string, config: JsCommentConfig): void {
    this.#native.addComment(sheet, ownSnapshot(config));
  }

  /** Get all comments on a sheet. */
  getComments(sheet: string): JsCommentConfig[] {
    return this.#native.getComments(sheet);
  }

  /** Remove a comment from a cell. */
  removeComment(sheet: string, cell: string): void {
    this.#native.removeComment(sheet, cell);
  }

  /** Add a threaded comment to a cell. Returns the comment ID. */
  addThreadedComment(sheet: string, cell: string, input: JsThreadedCommentInput): string {
    return this.#native.addThreadedComment(sheet, cell, ownSnapshot(input));
  }

  /** Get all threaded comments on a sheet. */
  getThreadedComments(sheet: string): JsThreadedCommentData[] {
    return this.#native.getThreadedComments(sheet);
  }

  /** Get threaded comments for a specific cell on a sheet. */
  getThreadedCommentsByCell(sheet: string, cell: string): JsThreadedCommentData[] {
    return this.#native.getThreadedCommentsByCell(sheet, cell);
  }

  /** Delete a threaded comment by ID. */
  deleteThreadedComment(sheet: string, commentId: string): void {
    this.#native.deleteThreadedComment(sheet, commentId);
  }

  /** Set the resolved (done) state of a threaded comment. */
  resolveThreadedComment(sheet: string, commentId: string, done: boolean): void {
    this.#native.resolveThreadedComment(sheet, commentId, done);
  }

  /**
   * Add a person to the person list. Returns the person ID, which is the
   * existing one when the list already names the person. Throws when the person
   * list of the opened file cannot be read.
   */
  addPerson(input: JsPersonInput): string {
    return this.#native.addPerson(ownSnapshot(input));
  }

  /** Get all persons in the person list. */
  getPersons(): JsPersonData[] {
    return this.#native.getPersons();
  }

  /** Set an auto-filter on a sheet. */
  setAutoFilter(sheet: string, range: string): void {
    this.#native.setAutoFilter(sheet, range);
  }

  /** Remove the auto-filter from a sheet. */
  removeAutoFilter(sheet: string): void {
    this.#native.removeAutoFilter(sheet);
  }

  /** Create a new stream writer for a new sheet. */
  newStreamWriter(sheetName: string, limits?: StreamLimits | JsStreamLimits): JsStreamWriter {
    return new JsStreamWriter(this.#native.newStreamWriter(sheetName, ownSnapshot(limits)));
  }

  /**
   * Apply a stream writer's output to the workbook. Returns the sheet index.
   * Style IDs the writer used (cell, row, and column styles) may be
   * registered with `addStyle` before or after this call. Every save throws
   * `style not found` before writing any output while one is still missing.
   */
  applyStreamWriter(writer: JsStreamWriter): number {
    return this.#native.applyStreamWriter(nativeStreamWriter(writer));
  }

  /**
   * Open a forward-only streaming reader for the named sheet.
   * Reads rows from a bounded incremental source without loading the entire
   * worksheet into memory.
   */
  async openSheetReader(sheet: string, opts?: { batchSize?: number }): Promise<SheetStreamReader> {
    const batchSize = ownSnapshot(opts)?.batchSize ?? 1000;
    const native = this.#native.openSheetReader(sheet, batchSize);

    return new SheetStreamReader(native, batchSize);
  }

  /** Set core document properties (title, creator, etc.). */
  setDocProps(props: JsDocProperties): void {
    this.#native.setDocProps(ownSnapshot(props));
  }

  /** Get core document properties. */
  getDocProps(): JsDocProperties {
    return this.#native.getDocProps();
  }

  /** Set application properties (company, app version, etc.). */
  setAppProps(props: JsAppProperties): void {
    this.#native.setAppProps(ownSnapshot(props));
  }

  /** Get application properties. */
  getAppProps(): JsAppProperties {
    return this.#native.getAppProps();
  }

  /** Set a custom property. Value can be string, number, or boolean; a number must be finite. */
  setCustomProperty(name: string, value: string | number | boolean): void {
    this.#native.setCustomProperty(name, value);
  }

  /** Get a custom property value, or null if not found. */
  getCustomProperty(name: string): string | number | boolean | null {
    return this.#native.getCustomProperty(name);
  }

  /** Delete a custom property. Returns true if it existed. */
  deleteCustomProperty(name: string): boolean {
    return this.#native.deleteCustomProperty(name);
  }

  /** Protect the workbook structure/windows with optional password. */
  protectWorkbook(config: JsWorkbookProtectionConfig): void {
    this.#native.protectWorkbook(ownSnapshot(config));
  }

  /** Remove workbook protection. */
  unprotectWorkbook(): void {
    this.#native.unprotectWorkbook();
  }

  /** Check if the workbook is protected. */
  isWorkbookProtected(): boolean {
    return this.#native.isWorkbookProtected();
  }

  /** Set freeze panes on a sheet. */
  setPanes(sheet: string, cell: string): void {
    this.#native.setPanes(sheet, cell);
  }

  /** Remove any freeze or split panes from a sheet. */
  unsetPanes(sheet: string): void {
    this.#native.unsetPanes(sheet);
  }

  /** Get the current freeze pane cell reference for a sheet, or null if none. */
  getPanes(sheet: string): string | null {
    return this.#native.getPanes(sheet);
  }

  /** Set page margins on a sheet (values in inches). */
  setPageMargins(sheet: string, margins: JsPageMargins): void {
    this.#native.setPageMargins(sheet, ownSnapshot(margins));
  }

  /** Get page margins for a sheet. Returns defaults if not explicitly set. */
  getPageMargins(sheet: string): JsPageMargins {
    return this.#native.getPageMargins(sheet);
  }

  /** Set page setup options (paper size, orientation, scale, fit-to-page). */
  setPageSetup(sheet: string, setup: JsPageSetup): void {
    this.#native.setPageSetup(sheet, ownSnapshot(setup));
  }

  /** Get the page setup for a sheet. */
  getPageSetup(sheet: string): JsPageSetup {
    return this.#native.getPageSetup(sheet);
  }

  /** Set header and footer text for printing. */
  setHeaderFooter(
    sheet: string,
    header?: string | undefined | null,
    footer?: string | undefined | null,
  ): void {
    this.#native.setHeaderFooter(sheet, header, footer);
  }

  /** Get the header and footer text for a sheet. */
  getHeaderFooter(sheet: string): JsHeaderFooter {
    return this.#native.getHeaderFooter(sheet);
  }

  /** Set print options on a sheet. */
  setPrintOptions(sheet: string, opts: JsPrintOptions): void {
    this.#native.setPrintOptions(sheet, ownSnapshot(opts));
  }

  /** Get print options for a sheet. */
  getPrintOptions(sheet: string): JsPrintOptions {
    return this.#native.getPrintOptions(sheet);
  }

  /** Insert a horizontal page break before the given 1-based row. */
  insertPageBreak(sheet: string, row: number): void {
    this.#native.insertPageBreak(sheet, row);
  }

  /** Remove a horizontal page break at the given 1-based row. */
  removePageBreak(sheet: string, row: number): void {
    this.#native.removePageBreak(sheet, row);
  }

  /** Get all row page break positions (1-based row numbers). */
  getPageBreaks(sheet: string): number[] {
    return this.#native.getPageBreaks(sheet);
  }

  /**
   * Set a hyperlink on a cell. `cell` is a cell or a top-left to
   * bottom-right range in any A1 spelling (`b2`, `$B$2`, `$b2:c$3`); it is
   * stored in canonical form (`B2`, `B2:C3`) and replaces any link on the
   * same cell or range. Targets are limited to 2084 and tooltips to 255 UTF-16 code
   * units, email targets must start with `mailto:`, and external or email
   * targets must not contain control characters. Any URI scheme is written
   * unless `policy` is given; pass
   * `{ allowedSchemes: ['http', 'https', 'mailto'] }` for untrusted targets
   * to reject `file:` URLs, UNC paths, and protocol handlers.
   */
  setCellHyperlink(
    sheet: string,
    cell: string,
    opts: JsHyperlinkOptions,
    policy?: JsHyperlinkPolicy,
  ): void {
    this.#native.setCellHyperlink(sheet, cell, ownSnapshot(opts), ownSnapshot(policy));
  }

  /**
   * Set several hyperlinks on a sheet. The result is the same as calling
   * {@link setCellHyperlink} for each entry in order, but the links already on
   * the sheet are read only once, so prefer it for many links. An invalid
   * entry, or one that `policy` rejects, throws and leaves the sheet unchanged.
   */
  setCellHyperlinks(sheet: string, links: JsCellHyperlink[], policy?: JsHyperlinkPolicy): void {
    this.#native.setCellHyperlinks(sheet, ownSnapshot(links), ownSnapshot(policy));
  }

  /**
   * Get hyperlink information for a cell, or null if no hyperlink exists.
   * `cell` matches the stored reference in any A1 spelling.
   */
  getCellHyperlink(sheet: string, cell: string): JsHyperlinkInfo | null {
    return this.#native.getCellHyperlink(sheet, cell);
  }

  /** Delete a hyperlink from a cell. `cell` matches the stored reference in any A1 spelling. */
  deleteCellHyperlink(sheet: string, cell: string): void {
    this.#native.deleteCellHyperlink(sheet, cell);
  }

  #rowsBuffer(sheet: string, options?: TraversalOptions): Bytes {
    options = ownSnapshot(options);

    if (options?.mode === 'dense') {
      return this.#native.getRowsBuffer(sheet, toNativeTraversalOptions(options));
    }

    // SheetKit's decoders read string references, so its own sparse readers
    // always request them and transfer one copy of each repeated string.
    return this.#native.getRowsBufferV2(sheet, {
      mode: options?.mode,
      limits: options?.limits,
      stringReferences: true,
    });
  }

  /**
   * Map `row:column` to the formula of every formula cell in a row traversal
   * with one native call. `buf` is the row buffer produced with the same
   * options; its size counts against `limits.maxOutputBytes`.
   */
  #formulaLookup(
    sheet: string,
    options: TraversalOptions | undefined,
    buf: Bytes,
  ): Map<string, NativeFormulaValue> {
    const lookup = new Map<string, NativeFormulaValue>();

    const entries = this.#native.getFormulaCells(
      sheet,
      toNativeTraversalOptions(options),
      buf.length,
    );

    for (const entry of entries) lookup.set(`${entry.row}:${entry.column}`, entry.formula);

    return lookup;
  }

  /**
   * Get all rows with their data from a sheet using buffer-based transfer.
   * Formula cells carry `formula` with the expression and cached result.
   */
  getRows(sheet: string, options?: TraversalOptions): JsRowData[] {
    const buf = this.#rowsBuffer(sheet, options);
    const rows = decodeRowsBuffer(buf);

    if (rows.some((row) => row.cells.some((cell) => cell.valueType === 'formula'))) {
      const lookup = this.#formulaLookup(sheet, options, buf);

      for (const row of rows) attachFormulas(row, lookup);
    }

    return rows;
  }

  /** Serialize a sheet's cell data into a compact binary buffer (v1 format). */
  getRowsBuffer(sheet: string, options?: TraversalOptions): Bytes {
    return toBytes(this.#native.getRowsBuffer(sheet, ownSnapshot(options)));
  }

  /**
   * Serialize a sheet's cell data into a v2 binary buffer with inline strings.
   * The v2 format eliminates the global string table, enabling incremental
   * row-by-row decoding without eagerly materializing all strings.
   * By default every string is written inline (buffer version 2, readable by
   * every SheetKit decoder). With `stringReferences: true`, a repeated shared
   * string is stored once and referenced from later cells (buffer version 3),
   * which needs a SheetKit 1.1 or later decoder.
   */
  getRowsBufferV2(sheet: string, options?: TraversalOptions): Bytes {
    return toBytes(this.#native.getRowsBufferV2(sheet, ownSnapshot(options)));
  }

  /**
   * Get all rows as typed arrays with minimal JS object creation.
   * Returns column numbers (not names), cell types, and values in parallel
   * typed arrays. Use this when processing large sheets where object creation
   * overhead matters.
   */
  getRowsRaw(sheet: string, options?: TraversalOptions): RawRowsResult {
    const buf = this.#rowsBuffer(sheet, options);

    return decodeRowsRawBuffer(buf);
  }

  /**
   * Get a generator that yields one row at a time from the sheet, avoiding
   * materializing the entire result array in memory at once.
   * Formula cells carry `formula` with the expression and cached result.
   */
  *getRowsIterator(sheet: string, options?: TraversalOptions): Generator<JsRowData> {
    const buf = this.#rowsBuffer(sheet, options);
    const parsed = parseRowsBuffer(buf);

    if (parsed === null) return;
    const lookup = parsed.formulaCells > 0 ? this.#formulaLookup(sheet, options, buf) : null;

    for (const row of decodeParsedRowsIterator(parsed)) {
      if (lookup !== null) attachFormulas(row, lookup);
      yield row;
    }
  }

  /** Apply cell data from a binary buffer to a sheet. */
  setSheetDataBuffer(sheet: string, buf: Bytes, startCell?: string | undefined | null): void {
    this.#native.setSheetDataBuffer(sheet, buf, startCell);
  }

  /** Get all occupied columns using finite sparse traversal limits. */
  getCols(sheet: string, options?: TraversalOptions): JsColData[] {
    return this.#native.getCols(sheet, ownSnapshot(options));
  }

  /** Set a formula on a cell using finite mutation limits. */
  setCellFormula(sheet: string, cell: string, formula: string, limits?: FormulaLimits): void {
    this.#native.setCellFormula(sheet, cell, formula, ownSnapshot(limits));
  }

  /** Fill a range with a formula using finite mutation limits. */
  fillFormula(sheet: string, range: string, formula: string, limits?: FormulaLimits): void {
    this.#native.fillFormula(sheet, range, formula, ownSnapshot(limits));
  }

  /**
   * Evaluate a formula string against the current workbook data. A failure
   * that Excel shows in a cell is returned as its error text, such as
   * "#DIV/0!" or "#NAME?"; syntax errors, circular references, and exceeded
   * limits throw.
   */
  evaluateFormula(sheet: string, formula: string, limits?: FormulaLimits): CellValue {
    // SAFETY: evaluate_formula (src/lib.rs) converts its result with
    // cell_value_to_either, whose only object output is a DateValue with
    // `type` "date" and an `iso` string or null.
    return this.#native.evaluateFormula(sheet, formula, ownSnapshot(limits)) as CellValue;
  }

  /** Recalculate all formula cells in the workbook. */
  calculateAll(limits?: FormulaLimits): void {
    this.#native.calculateAll(ownSnapshot(limits));
  }

  /** Add a pivot table using finite dense source traversal limits. */
  addPivotTable(config: JsPivotTableConfig, options?: TraversalOptions): void {
    this.#native.addPivotTable(ownSnapshot(config), ownSnapshot(options));
  }

  /** Get all pivot tables in the workbook. */
  getPivotTables(): JsPivotTableInfo[] {
    return this.#native.getPivotTables();
  }

  /** Delete a pivot table by name. */
  deletePivotTable(name: string): void {
    this.#native.deletePivotTable(name);
  }

  /** Add a sparkline to a worksheet. */
  addSparkline(sheet: string, config: JsSparklineConfig): void {
    this.#native.addSparkline(sheet, ownSnapshot(config));
  }

  /** Get all sparklines for a worksheet. */
  getSparklines(sheet: string): JsSparklineConfig[] {
    return this.#native.getSparklines(sheet);
  }

  /** Remove a sparkline by its location cell reference. */
  removeSparkline(sheet: string, location: string): void {
    this.#native.removeSparkline(sheet, location);
  }

  /** Register a table in the workbook. */
  addTable(sheet: string, config: JsTableConfig): void {
    this.#native.addTable(sheet, ownSnapshot(config));
  }

  /** Get all tables on a sheet. */
  getTables(sheet: string): JsTableInfo[] {
    return this.#native.getTables(sheet);
  }

  /** Delete a table from a sheet by name. */
  deleteTable(sheet: string, name: string): void {
    this.#native.deleteTable(sheet, name);
  }

  /** Add a slicer to a sheet targeting a table column. */
  addSlicer(sheet: string, config: JsSlicerConfig): void {
    this.#native.addSlicer(sheet, ownSnapshot(config));
  }

  /** Get all slicers on a sheet. */
  getSlicers(sheet: string): JsSlicerInfo[] {
    return this.#native.getSlicers(sheet);
  }

  /** Delete a slicer by name from a sheet. */
  deleteSlicer(sheet: string, name: string): void {
    this.#native.deleteSlicer(sheet, name);
  }

  /** Set a cell to a rich text value with multiple formatted runs. */
  setCellRichText(sheet: string, cell: string, runs: JsRichTextRun[]): void {
    this.#native.setCellRichText(sheet, cell, ownSnapshot(runs));
  }

  /** Get rich text runs for a cell, or null if not rich text. */
  getCellRichText(sheet: string, cell: string): JsRichTextRun[] | null {
    return this.#native.getCellRichText(sheet, cell);
  }

  /** Resolve a theme color by index (0-11) with optional tint. */
  getThemeColor(index: number, tint?: number | undefined | null): string | null {
    return this.#native.getThemeColor(index, tint);
  }

  /** Add or update a defined name. */
  setDefinedName(config: JsDefinedNameConfig): void {
    this.#native.setDefinedName(ownSnapshot(config));
  }

  /** Get a defined name by name and optional scope. */
  getDefinedName(name: string, scope?: string | undefined | null): JsDefinedNameInfo | null {
    return this.#native.getDefinedName(name, scope);
  }

  /** Get all defined names in the workbook. */
  getDefinedNames(): JsDefinedNameInfo[] {
    return this.#native.getDefinedNames();
  }

  /** Delete a defined name by name and optional scope. */
  deleteDefinedName(name: string, scope?: string | undefined | null): void {
    this.#native.deleteDefinedName(name, scope);
  }

  /**
   * Protect a sheet with optional password and permission settings. A
   * permission set to true allows the action. Without `config`, or for a field
   * left out, selecting cells is allowed and every other action is not.
   */
  protectSheet(sheet: string, config?: JsSheetProtectionConfig | undefined | null): void {
    this.#native.protectSheet(sheet, ownSnapshot(config));
  }

  /** Remove sheet protection. */
  unprotectSheet(sheet: string): void {
    this.#native.unprotectSheet(sheet);
  }

  /** Check if a sheet is protected. */
  isSheetProtected(sheet: string): boolean {
    return this.#native.isSheetProtected(sheet);
  }

  /**
   * Convert sheet data to an array of JSON objects, one per row. See
   * {@link ToJsonOptions.header} for the keys.
   */
  toJSON(sheet: string, options?: ToJsonOptions): Record<string, CellValue>[] {
    options = ownSnapshot(options);
    const buf = this.#rowsBuffer(sheet, options);
    const sd = new SheetData(buf, sheetDataOptions(this.#native.trust === 'trusted'));

    if (options?.mode !== 'dense') {
      const rows = [...sd.occupiedRows()];

      if (rows.length === 0) return [];

      const headerOpt = options?.header;
      const minCol = sd.minCol;
      let keys: string[];
      let dataStartIndex = 0;

      if (Array.isArray(headerOpt)) {
        keys = headerOpt;
      } else if (headerOpt === true || headerOpt === undefined) {
        const headers = new Array<string>(sd.colCount).fill('');

        for (const { column, value } of rows[0].cells) {
          headers[column - minCol] = cellValueToString(value);
        }

        keys = headerKeys(minCol, headers);
        dataStartIndex = 1;
      } else {
        keys = columnLetterKeys(minCol, sd.colCount);
      }

      const result: Record<string, CellValue>[] = [];

      // Workbook-derived keys that cannot reach Object.prototype use ordinary
      // objects; caller-supplied headers keep the null-prototype construction.
      if (!Array.isArray(headerOpt) && jsonKeysAvoidPrototype(keys)) {
        for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
          const cells = rows[rowIndex].cells;
          const obj: Record<string, CellValue> = {};

          for (let cellIndex = 0; cellIndex < cells.length; cellIndex++) {
            const { column, value } = cells[cellIndex];

            obj[keys[column - minCol]] = value;
          }

          result.push(obj);
        }

        return result;
      }

      for (let rowIndex = dataStartIndex; rowIndex < rows.length; rowIndex++) {
        const obj = createJsonOutputObject();

        for (const { column, value } of rows[rowIndex].cells) {
          const key = keys[column - minCol];

          if (key === undefined) continue;
          obj[key] = value;
        }

        result.push(finishJsonOutputObject(obj));
      }

      return result;
    }

    const rows = sd.toArray();

    if (rows.length === 0) return [];

    const headerOpt = options?.header;
    let keys: string[];
    let dataStartIndex: number;

    if (Array.isArray(headerOpt)) {
      keys = headerOpt;
      dataStartIndex = 0;
    } else if (headerOpt === true || headerOpt === undefined) {
      keys = headerKeys(sd.minCol, rows[0].map(cellValueToString));
      dataStartIndex = 1;
    } else {
      const colCount = rows.reduce((max, row) => Math.max(max, row.length), 0);
      keys = Array.from({ length: colCount }, (_, i) => columnNumberToLetter(sd.minCol + i));
      dataStartIndex = 0;
    }

    const result: Record<string, CellValue>[] = [];

    if (!Array.isArray(headerOpt) && jsonKeysAvoidPrototype(keys)) {
      for (let r = dataStartIndex; r < rows.length; r++) {
        const row = rows[r];
        const obj: Record<string, CellValue> = {};

        for (let c = 0; c < keys.length; c++) {
          obj[keys[c]] = c < row.length ? row[c] : null;
        }

        result.push(obj);
      }

      return result;
    }

    for (let r = dataStartIndex; r < rows.length; r++) {
      const row = rows[r];
      const obj = createJsonOutputObject();

      for (let c = 0; c < keys.length; c++) {
        obj[keys[c]] = c < row.length ? row[c] : null;
      }

      result.push(finishJsonOutputObject(obj));
    }

    return result;
  }

  /**
   * Convert sheet data to CSV. Formula cells export expressions regardless of
   * cached results. Records use LF by default without a trailing terminator.
   */
  toCSV(sheet: string, options?: ToCsvOptions): string {
    options = ownSnapshot(options);
    const delimiter = options?.delimiter ?? ',';
    const quote = options?.quote ?? '"';
    const lineEnding = options?.lineEnding ?? '\n';
    const formulaPolicy = csvFormulaPolicy(options?.formulaPolicy);
    validateCsvSyntax(delimiter, quote, lineEnding, formulaPolicy);
    const trusted = this.#native.trust === 'trusted';
    const outputLimit = csvOutputLimit(options, trusted);

    const buf = this.#rowsBuffer(sheet, csvTraversalOptions(options, outputLimit, trusted));
    const sd = new SheetData(buf, sheetDataOptions(trusted));

    if (options?.mode !== 'dense') {
      const rows = [...sd.typedOccupiedRows()].map(({ cells }) => cells);

      if (rows.length === 0) return '';

      return encodeCsvOutput(
        { mode: 'sparse', rows, lastColumn: sd.minCol + sd.colCount - 1 },
        delimiter,
        quote,
        lineEnding,
        formulaPolicy,
        outputLimit,
      );
    }

    const rows: CsvCell[][] = sd.toArray().map((row, rowIndex) =>
      row.map((value, columnIndex) => ({
        value,
        formula: sd.getCellType(sd.minRow + rowIndex, sd.minCol + columnIndex) === 'formula',
      })),
    );

    if (rows.length === 0) return '';

    return encodeCsvOutput(
      {
        mode: 'dense',
        rows,
        leadingEmptyFields: sd.minCol - 1,
        maxColumns: rows.reduce((max, row) => Math.max(max, row.length), 0),
      },
      delimiter,
      quote,
      lineEnding,
      formulaPolicy,
      outputLimit,
    );
  }

  /** Convert sheet data to an HTML table string. */
  toHTML(sheet: string, options?: ToHtmlOptions): string {
    options = ownSnapshot(options);
    const className = options?.className;
    const buf = this.#rowsBuffer(sheet, options);
    const trusted = this.#native.trust === 'trusted';
    const sd = new SheetData(buf, sheetDataOptions(trusted));

    const limit =
      options?.limits?.maxOutputBytes ?? (trusted ? Infinity : DEFAULT_TRAVERSAL_OUTPUT_BYTES);

    const classAttr = className ? ` class="${escapeHtml(className)}"` : '';
    const open = `<table${classAttr}>`;
    let observed = chargeHtmlOutput(0, utf8ByteLength(open), limit);
    const parts: string[] = [open];

    // Charge UTF-8 bytes once per row; per-cell byte counting dominated
    // runtime. Before each append, the UTF-16 length, a lower bound of the
    // UTF-8 size, keeps a wide row from growing past the limit.
    const append = (line: string, html: string): string => {
      const next = observed + line.length + html.length;

      if (next > limit) throw htmlOutputLimitError(limit, next);

      return line + html;
    };

    const finishRow = (line: string): void => {
      const row = append(line, '</tr>');
      observed = chargeHtmlOutput(observed, utf8ByteLength(row), limit);
      parts.push(row);
    };

    if (options?.mode === 'dense') {
      for (const row of sd.toArray()) {
        let line = '<tr>';

        for (const cell of row) {
          line = append(line, `<td>${escapeHtml(cellValueToString(cell))}</td>`);
        }

        finishRow(line);
      }
    } else {
      // Keep each value in its column from minCol through the last buffered
      // column. One cell covers each gap, so output stays proportional to the
      // occupied cells.
      const lastColumn = sd.minCol + sd.colCount - 1;

      for (const { cells } of sd.occupiedRows()) {
        let line = '<tr>';
        let column = sd.minCol;

        for (const cell of cells) {
          if (cell.column > column) line = append(line, emptyHtmlCells(cell.column - column));
          line = append(line, `<td>${escapeHtml(cellValueToString(cell.value))}</td>`);
          column = cell.column + 1;
        }

        if (column <= lastColumn) line = append(line, emptyHtmlCells(lastColumn - column + 1));
        finishRow(line);
      }
    }

    chargeHtmlOutput(observed, HTML_TABLE_CLOSE.length, limit);
    parts.push(HTML_TABLE_CLOSE);

    return parts.join('');
  }

  /** Write an array of JSON objects to a sheet. */
  fromJSON(sheet: string, data: Record<string, CellValueInput>[], options?: FromJsonOptions): void {
    if (!Array.isArray(data)) throw new TypeError('JSON import data must be an array');

    if (options !== undefined && !isNonArrayObject(options)) {
      throw new TypeError('JSON import options must be an object');
    }

    options = ownSnapshot(options);

    const limits = resolveFromJsonLimits(options?.limits);
    const formulas = resolveFromJsonFormulaPolicy(options?.formulas);
    const startCell = options?.startCell ?? 'A1';

    if (!isStringValue(startCell)) throw new TypeError('Invalid cell reference');
    const { col: startCol, row: startRow } = parseCellRef(startCell);

    const headerOpt = options?.header;

    if (headerOpt !== undefined && !isBooleanValue(headerOpt) && !Array.isArray(headerOpt)) {
      throw new TypeError('header must be a boolean or an array of strings');
    }

    const writeHeader = headerOpt !== false;
    const dataLength = jsonArrayLength(data);
    const rowCount = dataLength === 0 ? 0 : dataLength + (writeHeader ? 1 : 0);

    if (!Number.isSafeInteger(rowCount)) {
      throw fromJsonLimitError('row_count', limits.maxRows, limits.maxRows + 1);
    }

    checkFromJsonLimit('row_count', limits.maxRows, rowCount);

    if (rowCount > 0) {
      const lastRow = startRow + rowCount - 1;
      checkFromJsonLimit('row_count', EXCEL_MAX_ROWS, lastRow);
    }

    const keys: string[] = [];
    const keyToOffset = new Map<string, number>();
    let retainedBytes = 0;

    const addKey = (key: string): number => {
      const existing = keyToOffset.get(key);

      if (existing !== undefined) return existing;
      const columnCount = keys.length + 1;
      checkFromJsonLimit('column_count', limits.maxColumns, columnCount);
      checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, columnCount);
      checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, startCol + columnCount - 1);
      retainedBytes = checkedFromJsonAdd(
        retainedBytes,
        FROM_JSON_KEY_OVERHEAD_BYTES + utf8ByteLength(key),
        limits.maxRetainedBytes,
        'retained_bytes',
      );
      const offset = keys.length;
      keys.push(key);
      keyToOffset.set(key, offset);

      return offset;
    };

    if (Array.isArray(headerOpt)) {
      const headerLength = jsonArrayLength(headerOpt);
      checkFromJsonLimit('column_count', limits.maxColumns, headerLength);
      checkFromJsonLimit('column_count', EXCEL_MAX_COLUMNS, headerLength);

      for (let index = 0; index < headerLength; index++) {
        const key = jsonArrayElement(headerOpt, index);

        if (!isStringValue(key)) throw new TypeError('header names must be strings');

        if (keyToOffset.has(key)) throw new TypeError('header names must be unique');
        addKey(key);
      }
    }

    if (dataLength === 0) return;

    const entries: NativeJsCellEntry[] = [];
    let cellCount = 0;

    for (let rowOffset = 0; rowOffset < dataLength; rowOffset++) {
      const record = jsonArrayElement(data, rowOffset);

      if (!isNonArrayObject(record)) throw new TypeError('JSON import rows must be objects');

      for (const key of jsonRecordKeys(record)) {
        let columnOffset = keyToOffset.get(key);

        if (columnOffset === undefined) {
          if (Array.isArray(headerOpt)) {
            throw new TypeError('JSON import row keys must match custom headers');
          }

          columnOffset = addKey(key);
        }

        cellCount = checkedFromJsonAdd(cellCount, 1, limits.maxCells, 'cell_count');

        const cell = `${columnNumberToLetter(startCol + columnOffset)}${
          startRow + rowOffset + (writeHeader ? 1 : 0)
        }`;

        retainedBytes = checkedFromJsonAdd(
          retainedBytes,
          FROM_JSON_ENTRY_OVERHEAD_BYTES + utf8ByteLength(cell),
          limits.maxRetainedBytes,
          'retained_bytes',
        );
        const snapshot = snapshotJsonCellValue(jsonRecordValue(record, key), formulas);
        retainedBytes = checkedFromJsonAdd(
          retainedBytes,
          snapshot.retainedBytes,
          limits.maxRetainedBytes,
          'retained_bytes',
        );
        entries.push({
          cell,
          value: snapshot.value,
        });
      }
    }

    if (writeHeader) {
      for (let offset = 0; offset < keys.length; offset++) {
        const key = keys[offset];
        const keyBytes = utf8ByteLength(key);

        if (key.length > MAX_FROM_JSON_CELL_STRING_LENGTH) {
          throw new TypeError('JSON cell string exceeds the Excel limit');
        }

        cellCount = checkedFromJsonAdd(cellCount, 1, limits.maxCells, 'cell_count');
        const cell = `${columnNumberToLetter(startCol + offset)}${startRow}`;
        retainedBytes = checkedFromJsonAdd(
          retainedBytes,
          FROM_JSON_ENTRY_OVERHEAD_BYTES + utf8ByteLength(cell) + keyBytes,
          limits.maxRetainedBytes,
          'retained_bytes',
        );
        entries.push({ cell, value: key });
      }
    }

    if (entries.length === 0) return;

    this.#native.setCellValues(sheet, entries);
  }

  /** Get the workbook format; the same as {@link format}. */
  getFormat(): WorkbookFormat {
    return this.#native.getFormat();
  }

  /**
   * The workbook format, detected on open. Setting it decides the content type
   * of the workbook part in the next save; an unknown name throws.
   */
  get format(): WorkbookFormat {
    return this.getFormat();
  }

  set format(format: WorkbookFormat) {
    this.#native.setFormat(format);
  }

  /**
   * The date system of the workbook: `'1904'` for files that count days from
   * 1904-01-01, `'1900'` for all others. Date serials that this API returns
   * and accepts count from 1900 in both systems.
   */
  get dateSystem(): DateSystem {
    return this.#native.dateSystem;
  }

  /** Set sheet view options (gridlines, zoom, view mode, etc.). */
  setSheetViewOptions(sheet: string, opts: JsSheetViewOptions): void {
    this.#native.setSheetViewOptions(sheet, ownSnapshot(opts));
  }

  /** Get sheet view options. */
  getSheetViewOptions(sheet: string): JsSheetViewOptions {
    return this.#native.getSheetViewOptions(sheet);
  }

  /** Set sheet visibility ("visible", "hidden", or "veryHidden"). */
  setSheetVisibility(sheet: string, visibility: string): void {
    this.#native.setSheetVisibility(sheet, visibility);
  }

  /** Get sheet visibility. Returns "visible", "hidden", or "veryHidden". */
  getSheetVisibility(sheet: string): string {
    return this.#native.getSheetVisibility(sheet);
  }

  /** Render a worksheet to SVG using finite dense traversal limits. */
  renderToSvg(options: JsRenderOptions, traversal?: TraversalOptions): string {
    return this.#native.renderToSvg(ownSnapshot(options), ownSnapshot(traversal));
  }

  /** Get the raw VBA project binary (xl/vbaProject.bin), or null if not present. */
  getVbaProject(): Bytes | null {
    const project = this.#native.getVbaProject();

    return project === null ? null : toBytes(project);
  }

  /** Extract VBA module source code from the workbook's VBA project. Returns null if no VBA project. */
  getVbaModules(limits?: VbaLimits | JsVbaLimits): JsVbaProject | null {
    return this.#native.getVbaModules(ownSnapshot(limits));
  }
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Format a numeric value using an Excel format code string. */
function formatNumber(value: number, formatCode: string): string {
  return NativeWorkbook.formatNumber(value, formatCode);
}

/** Get the format code string for a built-in number format ID (0-49). Returns null if unknown. */
function builtinFormatCode(id: number): string | null {
  return NativeWorkbook.builtinFormatCode(id);
}

export type { CellTypeName, RawRowsResult, RowData };

export { builtinFormatCode, formatNumber, JsStreamWriter, SheetData, SheetStreamReader, Workbook };
