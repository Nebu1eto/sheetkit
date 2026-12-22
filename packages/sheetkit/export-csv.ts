import { cellValueToString, createResourceLimitError, isStringValue } from './export-common.js';
import type {
  CsvFormulaPolicy,
  ResourceLimitError,
  ToCsvOptions,
  TraversalOptions,
} from './index.js';
import { utf8ByteLength } from './platform.js';
import {
  type CellTypeName,
  type CellValue as SheetDataCellValue,
  type SheetData,
  TRUST_HINT_SUFFIX,
  type TypedOccupiedCell,
} from './sheet-data.js';

/**
 * Maximum UTF-8 bytes returned by one CSV serialization of an untrusted
 * workbook. Trusted workbooks have no default CSV limit.
 */
export const MAX_CSV_OUTPUT_BYTES = 64 * 1024 * 1024;

const CSV_TRANSFER_BASE_BYTES = 64;
const CSV_TRANSFER_OVERHEAD_FACTOR = 21;
const DEFAULT_CSV_TRANSFER_BYTES = 512 * 1024 * 1024;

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

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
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

/**
 * Settings of one CSV export, resolved from {@link ToCsvOptions}.
 *
 * @internal
 */
export interface CsvExportSettings {
  dense: boolean;
  delimiter: string;
  quote: string;
  lineEnding: string;
  formulaPolicy: CsvFormulaPolicy;
  /** Maximum UTF-8 bytes of the returned text. */
  outputLimit: number;
  /** Options for the row buffer that the export reads. */
  traversal: TraversalOptions;
}

/**
 * Validate the CSV options and resolve their defaults. A trusted workbook has
 * no default output limit.
 *
 * @internal
 */
export function csvExportSettings(
  options: ToCsvOptions | undefined,
  trusted: boolean,
): CsvExportSettings {
  const delimiter = options?.delimiter ?? ',';
  const quote = options?.quote ?? '"';
  const lineEnding = options?.lineEnding ?? '\n';
  const formulaPolicy = csvFormulaPolicy(options?.formulaPolicy);
  validateCsvSyntax(delimiter, quote, lineEnding, formulaPolicy);
  const outputLimit = csvOutputLimit(options, trusted);

  return {
    dense: options?.mode === 'dense',
    delimiter,
    quote,
    lineEnding,
    formulaPolicy,
    outputLimit,
    traversal: csvTraversalOptions(options, outputLimit, trusted),
  };
}

/**
 * Serialize decoded rows as CSV without a trailing line ending. Formula cells
 * give their expression.
 *
 * @internal
 */
export function sheetDataToCsv(sd: SheetData, settings: CsvExportSettings): string {
  const { delimiter, quote, lineEnding, formulaPolicy, outputLimit } = settings;

  if (!settings.dense) {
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
