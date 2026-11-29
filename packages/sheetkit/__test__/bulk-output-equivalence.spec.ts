import assert from 'node:assert';
import { existsSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { decodeRowsBuffer, decodeRowsRawBuffer } from '../buffer-codec.js';
import { type ToCsvOptions, type ToHtmlOptions, type ToJsonOptions, Workbook } from '../index.js';
import { SheetData } from '../sheet-data.js';
import { editEntry, readZip, writeZip } from './helpers/zip.js';
import {
  referenceToCsv,
  referenceToHtml,
  referenceToJson,
} from './reference/bulk-output-reference.js';

const FIXTURE_DIR = join(import.meta.dirname, '..', '..', '..', 'benchmarks', 'node', 'fixtures');

const FIXTURES = [
  'large-data.xlsx',
  'scale-100k.xlsx',
  'strings.xlsx',
  'multi-sheet.xlsx',
  'mixed-workload.xlsx',
  'merged-cells.xlsx',
  'scale-1k.xlsx',
  'comments.xlsx',
  'heavy-styles.xlsx',
];

// Fixtures above this size run only the default options.
const FULL_MATRIX_FIXTURE_BYTES = 2 * 1024 * 1024;

// The largest fixtures take about 10 seconds on a CI runner.
const FIXTURE_TIMEOUT_MS = 120_000;

const REF_ERROR = 'Invalid buffer: string reference does not name an earlier string cell';

const MAGIC_V2 = 0x534b5232;
const HEADER_SIZE = 16;
const ROW_INDEX_ENTRY_SIZE = 8;
const TYPE_STRING = 0x02;
const TYPE_RICH_STRING = 0x07;
const TYPE_STRING_REF = 0x08;

const LONG_PLAIN = 'a long field without any syntax character at all, well past the scan cutoff';

const SPECIAL_TEXT = [
  'plain',
  'comma, inside',
  'semi;colon',
  'tab\tinside',
  'quote " inside',
  'two "" quotes',
  'line\nbreak',
  'carriage\rreturn',
  'pipe | and tilde ~',
  "apostrophe ' inside",
  '=SUM(A1:A2)',
  '+1',
  '-1',
  '@name',
  ' =lead space',
  '\uFEFF=bom',
  '\u0085=next line',
  'caf\u00e9 \ud55c\uae00',
  'astral \ud83d\ude00 and \ud835\udcac',
  LONG_PLAIN,
  LONG_PLAIN + ', then a comma',
  LONG_PLAIN + ' and a "quote"',
  LONG_PLAIN + '\nand a break',
  LONG_PLAIN + '; then a semicolon',
  LONG_PLAIN + '\tthen a tab',
  LONG_PLAIN + ' then a pipe | and a tilde ~',
  LONG_PLAIN + " then an apostrophe '",
  LONG_PLAIN + ' then astral \ud83d\ude00 and \ud835\udcac',
  '',
];

/** A workbook covering every cell kind the bulk readers decode, reopened from its package. */
function coverageWorkbook(): Workbook {
  const wb = new Workbook();
  const dateStyle = wb.addStyle({ numFmtId: 14 });

  SPECIAL_TEXT.forEach((text, index) => {
    // Leading empty columns: nothing is written to columns A and B.
    wb.setCellValue('Sheet1', 'C' + (index + 1), text);
    wb.setCellValue('Sheet1', 'E' + (index + 1), index % 3 === 0 ? 'repeated' : text);

    if (index % 2 === 0) wb.setCellValue('Sheet1', 'H' + (index + 1), index * 1.5 - 7);

    if (index % 4 === 1) wb.setCellValue('Sheet1', 'I' + (index + 1), index % 8 === 1);
  });

  wb.setCellValue('Sheet1', 'D2', 45_000);
  wb.setCellStyle('Sheet1', 'D2', dateStyle);
  wb.setCellValue('Sheet1', 'D3', 45_000.75);
  wb.setCellStyle('Sheet1', 'D3', dateStyle);
  wb.setCellFormula('Sheet1', 'F1', 'SUM(H1:H5)');
  wb.setCellFormula('Sheet1', 'F2', 'C1&"x"');
  wb.setCellRichText('Sheet1', 'G1', [{ text: 'Bold', bold: true }, { text: ', normal' }]);
  wb.setCellRichText('Sheet1', 'G2', [{ text: '=rich', bold: true }, { text: ' text' }]);
  wb.setCellValue('Sheet1', 'G3', 'repeated');
  // A column beyond the others leaves a wide gap in every sparse row.
  wb.setCellValue('Sheet1', 'P4', 'far');

  const entries = editEntry(readZip(wb.writeBufferSync()), 'xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(
      '</sheetData>',
      '<row r="40"><c r="C40" t="e"><v>#N/A</v></c>' +
        '<c r="F40" t="e"><f>1/0</f><v>#DIV/0!</v></c></row></sheetData>',
    ),
  );

  return Workbook.openBufferSync(writeZip(entries));
}

function sparseBuffer(wb: Workbook, sheet: string): Buffer {
  return wb.getRowsBufferV2(sheet, { stringReferences: true });
}

function rowBuffer(wb: Workbook, sheet: string, mode: 'sparse' | 'dense' | undefined): Buffer {
  return mode === 'dense' ? wb.getRowsBuffer(sheet, { mode }) : sparseBuffer(wb, sheet);
}

const CSV_SYNTAX: readonly (ToCsvOptions | undefined)[] = [
  undefined,
  { delimiter: ';', quote: "'", lineEnding: '\r\n' },
  { delimiter: '|', quote: '~' },
  { quote: "'" },
  { delimiter: '\ud83d\ude00', quote: '\ud835\udcac' },
];

function csvCases(): ToCsvOptions[] {
  const cases: ToCsvOptions[] = [];

  for (const syntax of CSV_SYNTAX) {
    for (const formulaPolicy of ['spreadsheet-safe', 'raw-exchange'] as const) {
      for (const mode of [undefined, 'dense'] as const) {
        cases.push({ ...syntax, formulaPolicy, mode });
      }
    }
  }

  return cases;
}

const JSON_CASES: readonly ToJsonOptions[] = [
  {},
  { header: true },
  { header: false },
  { header: ['first', 'second', 'third', 'fourth', 'fifth', 'sixth', 'seventh'] },
  { mode: 'dense' },
  { mode: 'dense', header: false },
  { mode: 'dense', header: ['first', 'second', 'third'] },
];

const HTML_CASES: readonly ToHtmlOptions[] = [{}, { className: 'grid "x" <y>' }, { mode: 'dense' }];

function expectSameOutputs(wb: Workbook, sheet: string, full: boolean): void {
  const csv = full ? csvCases() : [{}, { formulaPolicy: 'raw-exchange' as const }];

  for (const options of csv) {
    expect(wb.toCSV(sheet, options), JSON.stringify(options)).toBe(
      referenceToCsv(rowBuffer(wb, sheet, options.mode), options),
    );
  }

  for (const options of full ? JSON_CASES : [{}]) {
    expect(wb.toJSON(sheet, options), JSON.stringify(options)).toStrictEqual(
      referenceToJson(rowBuffer(wb, sheet, options.mode), options),
    );
  }

  for (const options of full ? HTML_CASES : [{}]) {
    expect(wb.toHTML(sheet, options), JSON.stringify(options)).toBe(
      referenceToHtml(rowBuffer(wb, sheet, options.mode), options),
    );
  }
}

/** The error that fn throws, or null when it returns. */
function errorThrownBy(fn: () => void): Error | null {
  try {
    fn();

    return null;
  } catch (error) {
    assert(error instanceof Error);

    return error;
  }
}

interface CellRecord {
  /** Cell-data offset of the record. */
  offset: number;
  type: number;
  /** Absolute offset of the payload. */
  payload: number;
}

/** Absolute offset of the cell data in a sparse v2 buffer. */
function cellDataStartOf(buf: Buffer): number {
  return HEADER_SIZE + buf.readUInt32LE(6) * ROW_INDEX_ENTRY_SIZE;
}

/** Every cell record of a valid sparse v2 buffer, in order. */
function cellRecords(buf: Buffer): CellRecord[] {
  const rowCount = buf.readUInt32LE(6);
  const cellDataStart = cellDataStartOf(buf);
  const records: CellRecord[] = [];
  let cursor = cellDataStart;

  for (let row = 0; row < rowCount; row++) {
    const cellCount = buf.readUInt16LE(cursor);
    cursor += 2;

    for (let cell = 0; cell < cellCount; cell++) {
      const type = buf[cursor + 2];
      const payload = cursor + 3;
      records.push({ offset: cursor - cellDataStart, type, payload });

      if (type === 0x01 || type === 0x04) cursor = payload + 8;
      else if (type === 0x03) cursor = payload + 1;
      else if (type === TYPE_STRING_REF) cursor = payload + 4;
      else if (type === 0x00) cursor = payload;
      else cursor = payload + 4 + buf.readUInt32LE(payload);
    }
  }

  expect(cursor).toBe(buf.length);

  return records;
}

const DECODERS: readonly [string, (buf: Buffer) => void][] = [
  [
    'SheetData',
    (buf) => {
      Array.from(new SheetData(buf).occupiedRows());
    },
  ],
  [
    'decodeRowsBuffer',
    (buf) => {
      decodeRowsBuffer(buf);
    },
  ],
  [
    'decodeRowsRawBuffer',
    (buf) => {
      decodeRowsRawBuffer(buf);
    },
  ],
];

describe('bulk outputs match the reference implementation', () => {
  it('matches toCSV, toJSON, and toHTML on a generated workbook', () => {
    const wb = coverageWorkbook();
    const buf = sparseBuffer(wb, 'Sheet1');

    // The generated sheet exercises string references and rich strings.
    expect(buf.readUInt16LE(4)).toBe(3);
    const types = new Set(cellRecords(buf).map(({ type }) => type));
    expect(types).toContain(TYPE_STRING_REF);
    expect(types).toContain(TYPE_RICH_STRING);

    expectSameOutputs(wb, 'Sheet1', true);
  });

  it('charges the CSV output limit exactly as the reference', () => {
    const wb = coverageWorkbook();

    for (const syntax of [undefined, { delimiter: '\ud83d\ude00', quote: '\ud835\udcac' }]) {
      for (const mode of [undefined, 'dense'] as const) {
        const size = Buffer.byteLength(wb.toCSV('Sheet1', { ...syntax, mode }));

        // Smaller limits stop the native row transfer before serialization.
        for (const maxOutputBytes of [size, size - 1, Math.floor(size / 2)]) {
          const options: ToCsvOptions = { ...syntax, mode, limits: { maxOutputBytes } };

          const actual = errorThrownBy(() => {
            wb.toCSV('Sheet1', options);
          });

          const expected = errorThrownBy(() => {
            referenceToCsv(rowBuffer(wb, 'Sheet1', mode), options);
          });

          expect(actual, JSON.stringify(options)).toStrictEqual(expected);
        }
      }
    }
  });

  for (const fixture of FIXTURES) {
    const path = join(FIXTURE_DIR, fixture);

    it.skipIf(!existsSync(path))(
      'matches on the ' + fixture + ' benchmark fixture',
      () => {
        const wb = Workbook.openSync(path);
        const full = statSync(path).size <= FULL_MATRIX_FIXTURE_BYTES;

        for (const sheet of wb.sheetNames) expectSameOutputs(wb, sheet, full);
      },
      FIXTURE_TIMEOUT_MS,
    );
  }
});

describe('string reference validation', () => {
  interface ReferenceBuffer {
    buf: Buffer;
    records: CellRecord[];
  }

  function referenceBuffer(): ReferenceBuffer {
    const buf = sparseBuffer(coverageWorkbook(), 'Sheet1');

    return { buf, records: cellRecords(buf) };
  }

  it('accepts exactly the earlier string and rich-string record starts', () => {
    const { buf, records } = referenceBuffer();
    const refs = records.filter(({ type }) => type === TYPE_STRING_REF);
    expect(refs.length).toBeGreaterThan(1);

    for (const ref of [refs[0], refs[refs.length - 1]]) {
      const earlier = new Set(
        records
          .filter(
            ({ offset, type }) =>
              offset < ref.offset && (type === TYPE_STRING || type === TYPE_RICH_STRING),
          )
          .map(({ offset }) => offset),
      );

      // Every offset up to just past the reference itself, including the
      // reference record and the records after it.
      for (let target = 0; target <= ref.offset + 40; target++) {
        const mutated = Buffer.from(buf);
        mutated.writeUInt32LE(target, ref.payload);

        for (const [name, decode] of DECODERS) {
          const error = errorThrownBy(() => {
            decode(mutated);
          });

          expect(error, name + ' target ' + target).toStrictEqual(
            earlier.has(target) ? null : new Error(REF_ERROR),
          );
        }
      }
    }
  });

  it('rejects forward, mid-record, and non-string targets', () => {
    const { buf, records } = referenceBuffer();
    const ref = records.find(({ type }) => type === TYPE_STRING_REF);
    assert(ref !== undefined);

    const forward = records.find(
      ({ offset, type }) =>
        offset > ref.offset && (type === TYPE_STRING || type === TYPE_RICH_STRING),
    );

    const earlierString = records.find(
      ({ offset, type }) => offset < ref.offset && type === TYPE_STRING,
    );

    const nonString = records.find(
      ({ offset, type }) =>
        offset < ref.offset && type !== TYPE_STRING && type !== TYPE_RICH_STRING,
    );

    assert(forward !== undefined && earlierString !== undefined && nonString !== undefined);

    const targets = [
      forward.offset,
      earlierString.offset + 1,
      earlierString.offset + 3,
      nonString.offset,
      // At and just past the end of the cell data.
      buf.length - cellDataStartOf(buf),
      buf.length - cellDataStartOf(buf) + 31,
      0xffff_ffff,
    ];

    for (const target of targets) {
      const mutated = Buffer.from(buf);
      mutated.writeUInt32LE(target, ref.payload);

      for (const [name, decode] of DECODERS) {
        expect(() => decode(mutated), name + ' target ' + target).toThrow(REF_ERROR);
      }
    }
  });

  it('rejects a reference record in a version 2 buffer as an unknown type', () => {
    const { buf } = referenceBuffer();
    const mutated = Buffer.from(buf);
    expect(mutated.readUInt32LE(0)).toBe(MAGIC_V2);
    mutated.writeUInt16LE(2, 4);

    for (const [name, decode] of DECODERS) {
      expect(() => decode(mutated), name).toThrow('Invalid buffer: unknown cell type 8');
    }
  });
});

describe('string reference decoding', () => {
  const DISTINCT_TEXTS = 600;

  /**
   * A sheet whose first rows hold many distinct strings that later rows
   * repeat in reverse order, plus a pair of rows at the end where the last
   * repeats a string first seen just before it.
   */
  function manyTargetsWorkbook(): Workbook {
    const wb = new Workbook();
    const rows: string[][] = [];

    for (let index = 0; index < DISTINCT_TEXTS; index++) {
      rows.push(['text ' + index, index % 5 === 0 ? 'caf\u00e9 ' + index : 'shared']);
    }

    for (let index = DISTINCT_TEXTS - 1; index >= 0; index--) {
      rows.push(['text ' + index, index % 5 === 0 ? 'caf\u00e9 ' + index : 'shared']);
    }

    rows.push(['last text', 'shared'], ['last text', 'last text']);
    wb.setSheetData('Sheet1', rows);

    return wb;
  }

  it('decodes every reference to the text of the string it names', () => {
    const wb = manyTargetsWorkbook();
    const withRefs = sparseBuffer(wb, 'Sheet1');
    const inline = wb.getRowsBufferV2('Sheet1');

    expect(withRefs.readUInt16LE(4)).toBe(3);
    expect(inline.readUInt16LE(4)).toBe(2);
    const refs = cellRecords(withRefs).filter(({ type }) => type === TYPE_STRING_REF);
    const targets = new Set(refs.map(({ payload }) => withRefs.readUInt32LE(payload)));
    // More distinct targets than the cache starts with, so its slots grow.
    expect(targets.size).toBeGreaterThan(DISTINCT_TEXTS);

    const expected = new SheetData(inline);
    expect([...new SheetData(withRefs).occupiedRows()]).toStrictEqual([...expected.occupiedRows()]);
    expect([...new SheetData(withRefs).typedOccupiedRows()]).toStrictEqual([
      ...expected.typedOccupiedRows(),
    ]);

    // Random access from the last row first reaches the largest target first.
    const sheet = new SheetData(withRefs);

    for (let row = expected.maxRow; row >= expected.minRow; row--) {
      for (let column = 1; column <= 2; column++) {
        expect(sheet.getCell(row, column), row + ':' + column).toStrictEqual(
          expected.getCell(row, column),
        );
      }
    }

    expect(decodeRowsBuffer(withRefs)).toStrictEqual(decodeRowsBuffer(inline));
    expectSameOutputs(wb, 'Sheet1', true);
  });
});
