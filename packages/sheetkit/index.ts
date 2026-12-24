import { type Bytes, bytesView, toBytes, utf8Slice } from './platform.js';
import type {
  FormulaValue as NativeFormulaValue,
  JsAppProperties,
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
import {
  convertElements,
  isSnapshotLeaf,
  ownSnapshot,
  toNativeOpenOptions,
} from './open-options.js';
import type { RawRowsResult } from './buffer-codec.js';
import {
  decodeParsedRowsIterator,
  decodeRowsBuffer,
  decodeRowsRawBuffer,
  parseRowsBuffer,
} from './buffer-codec.js';
import { cachedColumnName } from './column-names.js';
import { isStringValue } from './export-common.js';
import { csvExportSettings, MAX_CSV_OUTPUT_BYTES, sheetDataToCsv } from './export-csv.js';
import { sheetDataToHtml } from './export-html.js';
import { sheetDataToJson } from './export-json.js';
import { jsonToCellEntries } from './import-json.js';
import type { CellTypeName } from './sheet-data.js';
import { SheetData, type SheetDataOptions } from './sheet-data.js';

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
   * including ranges, whose cells count as for `operationRangeCells`. Exceeding
   * it reports dimension `retained_bytes`. Default 256 MiB; ceiling 4 GiB.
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
  /**
   * Cells read by range references or targeted by a mutation. A range of up to
   * 65,536 cells counts with its whole area. A larger one, such as `A:D`, counts
   * with its used cells, the stored rows in which it has none, and 64 for the
   * read itself. Default 2^28; ceiling 2^32.
   */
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

/** True for bigint primitives. */
function isBigIntValue<Value>(value: Value): value is Value & bigint {
  return typeof value === 'bigint';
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
  // `result`, or `iso` to the native reader. Only the copy is read below, so no
  // inherited getter runs.
  const own = ownSnapshot(value);

  // A snapshot keeps a Date or a buffer itself. The binding would run its
  // getters again and read through its prototype, so refuse it as the value,
  // as the cached result, and as the date of the result.
  const result = !isSnapshotLeaf(own) && 'result' in own ? own.result : undefined;
  const date = result != null && Object.hasOwn(result, 'date') ? result.date : undefined;

  if (isSnapshotLeaf(own) || isSnapshotLeaf(result) || isSnapshotLeaf(date)) {
    throw new Error('cell value objects must not be Date objects or buffers');
  }

  // Require the discriminator and its payload as own properties: an inherited
  // `type: 'formula'` must not turn an object into a live formula. Other
  // `type` values are rejected by the binding.
  if (!Object.hasOwn(own, 'type')) {
    throw new Error('cell value objects must have own "type" and "formula" or "serial" properties');
  }

  if (own.type === 'formula' || own.type === 'date') {
    const payload = own.type === 'formula' ? 'formula' : 'serial';

    if (!Object.hasOwn(own, payload)) {
      throw new Error(`cell value objects must have own "type" and "${payload}" properties`);
    }
  }

  return own;
}

/** Copy a row of cell values for the native layer. */
function toNativeRow(name: string, values: NativeCellValueInput[]): NativeCellValueInput[] {
  return convertElements(name, values, toNativeCellValue);
}

/** Copy rows of cell values for the native layer. */
function toNativeRows(name: string, rows: NativeCellValueInput[][]): NativeCellValueInput[][] {
  return convertElements(name, rows, (row) => toNativeRow('row', row));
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

/** SheetData options for a row buffer of a workbook: no positional limit when trusted. */
function sheetDataOptions(trusted: boolean): SheetDataOptions | undefined {
  return trusted ? { maxPositionalCells: Infinity } : undefined;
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
      column: cachedColumnName(col),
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
    this.#native.writeRow(row, toNativeRow('values', values));
  }

  /**
   * Write multiple rows at once starting at the given row number.
   * More efficient than calling writeRow in a loop because it crosses
   * the FFI boundary only once.
   */
  writeRows(startRow: number, rows: NativeCellValueInput[][]): void {
    this.#native.writeRows(startRow, toNativeRows('rows', rows));
  }

  /** Write a row with a specific style ID applied to all cells. */
  writeRowWithStyle(row: number, values: NativeCellValueInput[], styleId: number): void {
    this.#native.writeRowWithStyle(row, toNativeRow('values', values), styleId);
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
 * In `@sheetkit/node`, while the promise of `save`, `writeBuffer`, or
 * `saveWithPassword` is pending, methods that change the workbook, and
 * `getComments` and `getFormControls`, throw "workbook has an async save
 * operation in progress". The WebAssembly binding finishes the save before it
 * returns the promise, so no call throws this error in `@sheetkit/browser`.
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

  /**
   * Set the value of a cell. Pass a string, number, boolean, date, formula, or null to clear.
   *
   * The cells that an array formula in another cell fills cannot be changed one by one; write
   * the first cell, or a batch that includes it.
   * The cells of a dynamic array can be written, as in Excel: the first one replaces the formula
   * and clears the others, and a value in another one makes the formula show #SPILL!, stored as
   * #VALUE!, until the cell is empty again when `calculateAll` runs.
   */
  setCellValue(sheet: string, cell: string, value: CellValueInput): void {
    this.#native.setCellValue(sheet, cell, toNativeCellValue(value));
  }

  /**
   * Set multiple cell values at once.
   *
   * The cells that an array formula in another cell fills cannot be changed one by one; write
   * the first cell, or a batch that includes it.
   * The cells of a dynamic array can be written, as in Excel: the first one replaces the formula
   * and clears the others, and a value in another one makes the formula show #SPILL!, stored as
   * #VALUE!, until the cell is empty again when `calculateAll` runs.
   */
  setCellValues(sheet: string, cells: JsCellEntry[]): void {
    this.#native.setCellValues(
      sheet,
      convertElements('cells', cells, ({ cell, value }) => ({
        cell,
        value: toNativeCellValue(value),
      })),
    );
  }

  /** Set values in a single row starting from the given column. */
  setRowValues(sheet: string, row: number, startCol: string, values: CellValueInput[]): void {
    this.#native.setRowValues(sheet, row, startCol, toNativeRow('values', values));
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
    this.#native.setSheetData(sheet, toNativeRows('data', data), startCell);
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

  /**
   * Apply cell data from a binary buffer to a sheet.
   *
   * Excel opens no file with a cell that holds #CALC!, #SPILL!, #FIELD!, #BLOCKED!, #UNKNOWN!,
   * #CONNECT!, or #PYTHON!, so a write stores #VALUE! for these codes.
   */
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

  /**
   * Evaluate a formula as an array formula and return every element of its
   * result, row by row; a single value is one row with one element. The result
   * is what Excel shows for the array formula in a range of exactly that size,
   * except that a blank element is null and not 0. Errors are those of
   * `evaluateFormula`, which calculates the same text as an ordinary formula
   * and returns one value.
   */
  evaluateFormulaArray(sheet: string, formula: string, limits?: FormulaLimits): CellValue[][] {
    // SAFETY: evaluate_formula_array (src/lib.rs) converts every element like
    // the result of evaluate_formula.
    return this.#native.evaluateFormulaArray(sheet, formula, ownSnapshot(limits)) as CellValue[][];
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
    const trusted = this.#native.trust === 'trusted';

    return sheetDataToJson(new SheetData(buf, sheetDataOptions(trusted)), options);
  }

  /**
   * Convert sheet data to CSV. Formula cells export expressions regardless of
   * cached results. Records use LF by default without a trailing terminator.
   */
  toCSV(sheet: string, options?: ToCsvOptions): string {
    options = ownSnapshot(options);
    const trusted = this.#native.trust === 'trusted';
    const settings = csvExportSettings(options, trusted);
    const buf = this.#rowsBuffer(sheet, settings.traversal);

    return sheetDataToCsv(new SheetData(buf, sheetDataOptions(trusted)), settings);
  }

  /** Convert sheet data to an HTML table string. */
  toHTML(sheet: string, options?: ToHtmlOptions): string {
    options = ownSnapshot(options);
    const buf = this.#rowsBuffer(sheet, options);
    const trusted = this.#native.trust === 'trusted';

    return sheetDataToHtml(new SheetData(buf, sheetDataOptions(trusted)), options, trusted);
  }

  /** Write an array of JSON objects to a sheet. */
  fromJSON(sheet: string, data: Record<string, CellValueInput>[], options?: FromJsonOptions): void {
    const entries = jsonToCellEntries(data, options);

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

/** Format a numeric value using an Excel format code string. */
function formatNumber(value: number, formatCode: string): string {
  return NativeWorkbook.formatNumber(value, formatCode);
}

/** Get the format code string for a built-in number format ID (0-49). Returns null if unknown. */
function builtinFormatCode(id: number): string | null {
  return NativeWorkbook.builtinFormatCode(id);
}

export type { CellTypeName, RawRowsResult, RowData };

export {
  builtinFormatCode,
  formatNumber,
  JsStreamWriter,
  MAX_CSV_OUTPUT_BYTES,
  SheetData,
  SheetStreamReader,
  Workbook,
};
