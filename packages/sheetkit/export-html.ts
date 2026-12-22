import { cellValueToString, createResourceLimitError } from './export-common.js';
import type { ResourceLimitError, ToHtmlOptions } from './index.js';
import { utf8ByteLength } from './platform.js';
import { type SheetData, TRUST_HINT_SUFFIX } from './sheet-data.js';

/** Default traversal output ceiling, matching the native traversal default. */
const DEFAULT_TRAVERSAL_OUTPUT_BYTES = 512 * 1024 * 1024;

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

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Serialize decoded rows as an HTML table. A trusted workbook has no default
 * output limit.
 *
 * @internal
 */
export function sheetDataToHtml(
  sd: SheetData,
  options: ToHtmlOptions | undefined,
  trusted: boolean,
): string {
  const className = options?.className;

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
