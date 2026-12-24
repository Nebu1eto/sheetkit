import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import { Workbook as NativeWorkbook } from '../binding.js';
import {
  type CellValueInput,
  isResourceLimitError,
  type JsCellHyperlink,
  type JsConditionalFormatRule,
  type JsStreamWriter,
  type JsStyle,
  SheetData,
  Workbook,
} from '../index.js';
import { isWasmBinding } from './helpers/binding.js';
import { captureError, captureRejection } from './helpers/errors.js';
import { editEntry, entryText, readZip, writeZip } from './helpers/zip.js';

type StreamCellValue = Parameters<JsStreamWriter['writeRow']>[1][number];

const PASSWORD = 'binding-parity';
let directory = '';

beforeAll(() => {
  directory = mkdtempSync(join(tmpdir(), 'sheetkit-binding-parity-'));
});

afterAll(() => {
  if (directory !== '') rmSync(directory, { recursive: true, force: true });
});

/** The text of one part of the package that `workbook` saves. */
function savedPart(workbook: Workbook, name: string): string {
  return entryText(readZip(workbook.writeBufferSync()), name);
}

describe('byte order mark at the start of cell text', () => {
  it('is kept by every read API', async () => {
    const text = '\uFEFFname';
    const workbook = new Workbook();

    workbook.setSheetData('Sheet1', [[text], [text]]);
    const reader = await workbook.openSheetReader('Sheet1');
    const streamed = await reader.next();
    await reader.close();

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe(text);
    expect(workbook.getCols('Sheet1')[0]?.cells[0]?.value).toBe(text);
    expect(streamed?.[0]?.cells[0]?.value).toBe(text);

    for (const mode of ['sparse', 'dense'] as const) {
      expect(workbook.getRows('Sheet1', { mode })[0]?.cells[0]?.value, mode).toBe(text);
      expect([...workbook.getRowsIterator('Sheet1', { mode })][0]?.cells[0]?.value, mode).toBe(
        text,
      );
      expect(workbook.getRowsRaw('Sheet1', { mode }).cellStringValues[0], mode).toBe(text);
      expect(workbook.toJSON('Sheet1', { mode }), mode).toEqual([{ [text]: text }]);
      expect(workbook.toCSV('Sheet1', { mode }), mode).toBe(`${text}\n${text}`);
      expect(workbook.toHTML('Sheet1', { mode }), mode).toContain(`<td>${text}</td>`);
    }

    for (const buffer of [workbook.getRowsBuffer('Sheet1'), workbook.getRowsBufferV2('Sheet1')]) {
      expect(new SheetData(buffer).getCell(1, 1)).toBe(text);
    }
  });
});

describe('unknown names and colors', () => {
  it('throws for every option name that used to be ignored', () => {
    const list = { sqref: 'A1', validationType: 'whole', formula1: '1' };

    const cases: Array<[string, (workbook: Workbook) => void]> = [
      [
        "unknown page orientation 'landscpe'; expected one of: portrait, landscape",
        (workbook) => workbook.setPageSetup('Sheet1', { orientation: 'landscpe' }),
      ],
      [
        "unknown paper size 'A6'; expected one of: letter, tabloid, legal, a3, a4, a5, b4, b5",
        (workbook) => workbook.setPageSetup('Sheet1', { paperSize: 'A6' }),
      ],
      [
        "unknown validation error style 'warn'; expected one of: stop, warning, information",
        (workbook) => workbook.addDataValidation('Sheet1', { ...list, errorStyle: 'warn' }),
      ],
      [
        "unknown validation operator 'gt'; expected one of: between, notBetween, equal, notEqual, " +
          'lessThan, lessThanOrEqual, greaterThan, greaterThanOrEqual',
        (workbook) => workbook.addDataValidation('Sheet1', { ...list, operator: 'gt' }),
      ],
      [
        "unknown view mode 'bogus'; expected one of: normal, pageBreak, pageBreakPreview, pageLayout",
        (workbook) => workbook.setSheetViewOptions('Sheet1', { viewMode: 'bogus' }),
      ],
      [
        "unknown sparkline type 'colum'; expected one of: line, column, stacked, winloss",
        (workbook) =>
          workbook.addSparkline('Sheet1', {
            dataRange: 'Sheet1!A1:A3',
            location: 'B1',
            sparklineType: 'colum',
          }),
      ],
      [
        "unknown workbook format 'ods'; expected one of: xlsx, xlsm, xltx, xltm, xlam",
        (workbook) => {
          Reflect.set(workbook, 'format', 'ods');
        },
      ],
    ];

    for (const [message, call] of cases) {
      const workbook = new Workbook();
      const before = savedPart(workbook, 'xl/worksheets/sheet1.xml');

      expect(captureError(() => call(workbook)).message).toBe(`invalid argument: ${message}`);
      expect(savedPart(workbook, 'xl/worksheets/sheet1.xml')).toBe(before);
    }
  });

  it('throws for a color that is not hex, a theme entry, or an indexed entry', () => {
    const invalid = (color: string) =>
      `invalid argument: invalid colour '${color}': expected RRGGBB or AARRGGBB hex`;

    const styles = (color: string): JsStyle[] => [
      { font: { color } },
      { fill: { pattern: 'solid', fgColor: color } },
      { fill: { pattern: 'solid', bgColor: color } },
      { border: { top: { style: 'thin', color } } },
    ];

    const rules = (color: string): JsConditionalFormatRule[] => [
      { ruleType: 'colorScale', minColor: color, maxColor: 'FFFFFF' },
      { ruleType: 'colorScale', minColor: 'FFFFFF', maxColor: color },
      { ruleType: 'dataBar', barColor: color },
      { ruleType: 'duplicateValues', format: { font: { color } } },
      { ruleType: 'duplicateValues', format: { fill: { pattern: 'solid', bgColor: color } } },
    ];

    for (const color of ['red', '#GGG', '', 'theme:one', '12345']) {
      const workbook = new Workbook();

      for (const style of styles(color)) {
        expect(captureError(() => workbook.addStyle(style)).message).toBe(invalid(color));
      }

      for (const rule of rules(color)) {
        expect(
          captureError(() => workbook.setConditionalFormat('Sheet1', 'A1:A3', [rule])).message,
        ).toBe(invalid(color));
      }

      expect(workbook.getConditionalFormats('Sheet1')).toEqual([]);
    }

    // Colors left out are as invalid as empty ones.
    const workbook = new Workbook();

    for (const ruleType of ['colorScale', 'dataBar']) {
      expect(
        captureError(() => workbook.setConditionalFormat('Sheet1', 'A1:A3', [{ ruleType }]))
          .message,
      ).toBe(invalid(''));
    }
  });

  it('writes the documented color forms as eight hex digits', () => {
    const workbook = new Workbook();

    workbook.addStyle({
      font: { color: '#a1b2c3' },
      fill: { pattern: 'solid', fgColor: '80a1b2c3', bgColor: 'indexed:10' },
      border: { left: { style: 'thin', color: 'theme:4' } },
    });
    workbook.setConditionalFormat('Sheet1', 'A1:A3', [
      { ruleType: 'dataBar', barColor: '#638EC6' },
    ]);
    const styles = savedPart(workbook, 'xl/styles.xml');

    expect(styles).toContain('rgb="FFA1B2C3"');
    expect(styles).toContain('rgb="80A1B2C3"');
    expect(styles).toContain('indexed="10"');
    expect(styles).toContain('theme="4"');
    expect(savedPart(workbook, 'xl/worksheets/sheet1.xml')).toContain('<color rgb="FF638EC6"/>');
  });
});

describe('stream writer', () => {
  // One test writes the shared object prototype on purpose, as prototype
  // pollution elsewhere in an application would.
  const objectPrototype = Object.getPrototypeOf({});

  afterEach(() => {
    Reflect.deleteProperty(objectPrototype, 'type');
    Reflect.deleteProperty(objectPrototype, 'formula');
  });

  it('does not take a formula from a polluted Object.prototype', () => {
    const workbook = new Workbook();
    const writer = workbook.newStreamWriter('Streamed');
    const empty: StreamCellValue = { type: 'formula', formula: '1+1' };

    Reflect.deleteProperty(empty, 'type');
    Reflect.deleteProperty(empty, 'formula');

    for (const [key, value] of [
      ['type', 'formula'],
      ['formula', '1+1'],
    ] as const) {
      Object.defineProperty(objectPrototype, key, { value, configurable: true });
    }

    expect(() => writer.writeRow(1, [empty])).toThrow('own "type" and "formula"');
    expect(() => writer.writeRows(1, [['text'], [empty]])).toThrow('own "type" and "formula"');
    expect(() => writer.writeRowWithStyle(1, [empty], 0)).toThrow('own "type" and "formula"');
    writer.writeRow(1, ['kept']);
    workbook.applyStreamWriter(writer);

    const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

    expect(reopened.toJSON('Streamed', { header: false })).toEqual([{ A: 'kept' }]);
    expect(savedPart(workbook, 'xl/worksheets/sheet2.xml')).not.toContain('<f>');
  });

  it('keeps every method of the native writer', () => {
    const workbook = new Workbook();
    const writer = workbook.newStreamWriter('Streamed');
    const style = workbook.addStyle({ font: { bold: true } });

    expect(writer.sheetName).toBe('Streamed');
    writer.setColWidth(1, 20);
    writer.setColWidthRange(2, 3, 12);
    writer.setColStyle(4, style);
    writer.setColVisible(5, false);
    writer.setColOutlineLevel(6, 2);
    writer.setFreezePanes('A2');
    writer.writeRow(1, ['a', 1, true, null]);
    writer.writeRows(2, [['b'], [{ type: 'formula', formula: 'B1+1' }]]);
    writer.writeRowWithStyle(4, [{ type: 'date', serial: 45_000, iso: null }], style);
    writer.addMergeCell('A5:B5');
    expect(workbook.applyStreamWriter(writer)).toBe(1);
    expect(() => writer.writeRow(9, ['late'])).toThrow('StreamWriter already consumed');
    expect(() => workbook.applyStreamWriter(writer)).toThrow('StreamWriter already consumed');
    writer.close();

    const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

    expect(reopened.getColWidth('Streamed', 'A')).toBe(20);
    expect(reopened.getColWidth('Streamed', 'C')).toBe(12);
    expect(reopened.getColStyle('Streamed', 'D')).toBe(style);
    expect(reopened.getColVisible('Streamed', 'E')).toBe(false);
    expect(reopened.getColOutlineLevel('Streamed', 'F')).toBe(2);
    expect(reopened.getPanes('Streamed')).toBe('A2');
    expect(reopened.getCellStyle('Streamed', 'A4')).toBe(style);
    expect(reopened.getMergeCells('Streamed')).toEqual(['A5:B5']);
    expect(reopened.getCellValue('Streamed', 'A3')).toEqual({ type: 'formula', formula: 'B1+1' });
  });

  it('is released by a using declaration', () => {
    const workbook = new Workbook();
    let leaked: JsStreamWriter;

    {
      using writer = workbook.newStreamWriter('Streamed');
      leaked = writer;
    }

    expect(() => leaked.writeRow(1, ['late'])).toThrow('StreamWriter already consumed');
  });
});

describe('setters with an error channel in the core', () => {
  it('rejects a custom property that is not finite and keeps the old value', () => {
    const workbook = new Workbook();

    workbook.setCustomProperty('p', 1.5);

    for (const value of [Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY, Number.NaN]) {
      expect(() => workbook.setCustomProperty('p', value)).toThrow('invalid argument');
    }

    expect(workbook.getCustomProperty('p')).toBe(1.5);
    expect(savedPart(workbook, 'docProps/custom.xml')).toContain('<vt:r8>1.5</vt:r8>');
  });

  it('reports a person list that cannot be read and keeps it', () => {
    const source = new Workbook();

    source.addPerson({ displayName: 'Ada' });
    const damaged = '<personList><person';

    const workbook = Workbook.openBufferSync(
      writeZip(
        editEntry(readZip(source.writeBufferSync()), 'xl/persons/person.xml', () => damaged),
      ),
    );

    expect(() => workbook.addPerson({ displayName: 'Grace' })).toThrow('XML');
    expect(savedPart(workbook, 'xl/persons/person.xml')).toBe(damaged);
  });

  it('joins the persons of an opened file', () => {
    const source = new Workbook();
    const ada = source.addPerson({ displayName: 'Ada' });
    const workbook = Workbook.openBufferSync(source.writeBufferSync());

    expect(workbook.addPerson({ displayName: 'Ada' })).toBe(ada);
    workbook.addPerson({ displayName: 'Grace' });
    expect(workbook.getPersons().map((person) => person.displayName)).toEqual(['Ada', 'Grace']);
  });
});

describe('toJSON header row', () => {
  it('names blank and duplicate columns the same way in both modes', () => {
    const workbook = new Workbook();

    workbook.setSheetData(
      'Sheet1',
      [
        ['x', null, 'x', 'x_2', '', 'x', 'C'],
        [1, 2, 3, 4, 5, 6, 7],
      ],
      'B1',
    );

    for (const mode of ['sparse', 'dense'] as const) {
      const [row] = workbook.toJSON('Sheet1', { mode });

      expect(Object.entries(row ?? {}), mode).toEqual([
        ['x', 1],
        ['C', 2],
        ['x_2', 3],
        ['x_2_2', 4],
        ['F', 5],
        ['x_3', 6],
        ['C_2', 7],
      ]);
    }
  });

  it('keeps a column whose header cell does not exist', () => {
    const workbook = new Workbook();

    workbook.setSheetData('Sheet1', [['a', null, 'c'], [1, 2, 3], [4]]);

    expect(workbook.toJSON('Sheet1')).toEqual([{ a: 1, B: 2, c: 3 }, { a: 4 }]);
    expect(workbook.toJSON('Sheet1', { mode: 'dense' })).toEqual([
      { a: 1, B: 2, c: 3 },
      { a: 4, B: null, c: null },
    ]);
    expect(workbook.toJSON('Sheet1', { header: ['only'] })).toEqual([
      { only: 'a' },
      { only: 1 },
      { only: 4 },
    ]);
  });

  it('names 16,384 equal headers in linear time', () => {
    const workbook = new Workbook();

    workbook.setRowValues('Sheet1', 1, 'A', new Array<CellValueInput>(16_384).fill('same'));
    workbook.setRowValues('Sheet1', 2, 'A', new Array<CellValueInput>(16_384).fill(1));
    const [row] = workbook.toJSON('Sheet1');
    const keys = Object.keys(row ?? {});

    expect(keys).toHaveLength(16_384);
    expect(keys.at(-1)).toBe('same_16384');
  }, 5_000);
});

describe('fromJSON text limit', () => {
  it('counts UTF-16 code units, as the core does', () => {
    const longest = '\uD55C'.repeat(32_767);
    const workbook = new Workbook();

    const result = { valueType: 'string', value: longest } as const;

    workbook.fromJSON('Sheet1', [
      { [longest]: longest, f: { type: 'formula', formula: 'A2', result } },
    ]);
    expect(workbook.getCellValue('Sheet1', 'A1')).toBe(longest);
    expect(workbook.getCellValue('Sheet1', 'A2')).toBe(longest);
    expect(workbook.getCellValue('Sheet1', 'B2')).toMatchObject({ result: { value: longest } });

    const tooLong = longest + 'x';

    const records: Array<Record<string, CellValueInput>> = [
      { a: tooLong },
      { [tooLong]: 1 },
      { a: { type: 'formula', formula: '1', result: { valueType: 'string', value: tooLong } } },
    ];

    for (const record of records) {
      expect(() => workbook.fromJSON('Sheet1', [record])).toThrow(
        'JSON cell string exceeds the Excel limit',
      );
    }

    expect(() => workbook.setCellValue('Sheet1', 'A1', tooLong)).toThrow('32768');
  });
});

describe('format and dateSystem', () => {
  it('writes the content type of the format that was set', () => {
    const contentTypes = {
      xlsx: 'spreadsheetml.sheet.main+xml',
      xlsm: 'ms-excel.sheet.macroEnabled.main+xml',
      xltx: 'spreadsheetml.template.main+xml',
      xltm: 'ms-excel.template.macroEnabled.main+xml',
      xlam: 'ms-excel.addin.macroEnabled.main+xml',
    } as const;

    for (const format of ['xlsx', 'xlsm', 'xltx', 'xltm', 'xlam'] as const) {
      const workbook = new Workbook();

      expect(workbook.format).toBe('xlsx');
      workbook.format = format;
      expect([workbook.format, workbook.getFormat()]).toEqual([format, format]);
      expect(savedPart(workbook, '[Content_Types].xml')).toContain(contentTypes[format]);
      expect(Workbook.openBufferSync(workbook.writeBufferSync()).format).toBe(format);
    }
  });

  it('reads the date system and keeps date serials counted from 1900', () => {
    const source = new Workbook();

    expect(source.dateSystem).toBe('1900');
    source.setCellValue('Sheet1', 'A1', { type: 'date', serial: 43_831 });

    const workbook = Workbook.openBufferSync(
      writeZip(
        editEntry(readZip(source.writeBufferSync()), 'xl/workbook.xml', (xml) =>
          xml.replace('<workbookPr', '<workbookPr date1904="1"'),
        ),
      ),
    );

    expect(workbook.dateSystem).toBe('1904');
    workbook.setCellValue('Sheet1', 'A2', { type: 'date', serial: 43_831 });
    expect(savedPart(workbook, 'xl/worksheets/sheet1.xml')).toContain('<v>42369</v>');

    for (const cell of [
      workbook.getCellValue('Sheet1', 'A2'),
      Workbook.openBufferSync(workbook.writeBufferSync()).getCellValue('Sheet1', 'A2'),
    ]) {
      expect(cell).toEqual({ type: 'date', serial: 43_831, iso: '2020-01-01' });
    }
  });
});

describe('formulas with the operators @ and #', () => {
  it('are read back in the form that Excel stores, also from a saved file', () => {
    const workbook = new Workbook();

    workbook.setSheetData('Sheet1', [
      ['Qty', 'InTable', 'Short'],
      [1, null, null],
      [2, null, null],
    ]);
    workbook.addTable('Sheet1', {
      name: 'Sales',
      displayName: 'Sales',
      range: 'A1:C3',
      columns: [{ name: 'Qty' }, { name: 'InTable' }, { name: 'Short' }],
    });

    const formulas = [
      ['E1', '@A1:A3', '_xlfn.SINGLE(A1:A3)'],
      ['E2', 'A1#', '_xlfn.ANCHORARRAY(A1)'],
      ['B2', 'Sales[@Qty]', 'Sales[[#This Row],[Qty]]'],
      ['C2', '[@Qty]', 'Sales[[#This Row],[Qty]]'],
    ] as const;

    for (const [cell, formula] of formulas) workbook.setCellFormula('Sheet1', cell, formula);

    for (const source of [workbook, Workbook.openBufferSync(workbook.writeBufferSync())]) {
      for (const [cell, , stored] of formulas) {
        expect(source.getCellValue('Sheet1', cell)).toMatchObject({ formula: stored });
      }
    }
  });
});

describe('removeRows and removeCols', () => {
  /** A sheet whose cells hold their own names, with a formula over them. */
  function named(): Workbook {
    const workbook = new Workbook();

    for (const row of [1, 2, 3, 4, 5]) {
      workbook.setRowValues(
        'Sheet1',
        row,
        'A',
        ['A', 'B', 'C', 'D', 'E'].map((column) => `${column}${row}`),
      );
    }

    workbook.setCellFormula('Sheet1', 'G5', 'COUNTA(A1:E5)');

    return workbook;
  }

  it('removes a band and moves references with it', () => {
    const rows = named();

    rows.removeRows('Sheet1', 2, 3);
    expect(rows.getCellValue('Sheet1', 'A2')).toBe('A5');
    expect(rows.getCellValue('Sheet1', 'G2')).toEqual({
      type: 'formula',
      formula: 'COUNTA(A1:E2)',
    });

    const columns = named();

    columns.removeCols('Sheet1', 'B', 3);
    expect(columns.getCellValue('Sheet1', 'B5')).toBe('E5');
    expect(columns.getCellValue('Sheet1', 'D5')).toEqual({
      type: 'formula',
      formula: 'COUNTA(A1:B5)',
    });
  });

  it('ignores a count of 0 and the part of a band past the edge', () => {
    const workbook = named();
    const before = workbook.toCSV('Sheet1');

    workbook.removeRows('Sheet1', 0, 0);
    workbook.removeCols('Sheet1', 'A', 0);
    expect(workbook.toCSV('Sheet1')).toBe(before);
    workbook.removeRows('Sheet1', 2, 4_294_967_295);
    workbook.removeCols('Sheet1', 'B', 4_294_967_295);
    expect(workbook.toCSV('Sheet1')).toBe('A1');
  });

  it('rejects an unknown sheet, row 0, a malformed column, and a count that is no integer', () => {
    const workbook = named();

    expect(() => workbook.removeRows('Missing', 1, 0)).toThrow("sheet 'Missing' does not exist");
    expect(() => workbook.removeCols('Missing', 'A', 0)).toThrow("sheet 'Missing' does not exist");
    expect(() => workbook.removeRows('Sheet1', 0, 1)).toThrow('invalid row number: 0');
    expect(() => workbook.removeCols('Sheet1', '1', 0)).toThrow('invalid cell reference');

    for (const count of [-1, 1.5, Number.NaN]) {
      expect(() => workbook.removeRows('Sheet1', 1, count)).toThrow('count');
      expect(() => workbook.removeCols('Sheet1', 'A', count)).toThrow('count');
    }
  });
});

describe('setCellHyperlinks', () => {
  const links: JsCellHyperlink[] = [
    { cell: 'a1', linkType: 'external', target: 'https://example.com/', tooltip: 'Open' },
    { cell: '$B$2', linkType: 'internal', target: 'Sheet1!C1', display: 'Go' },
    { cell: 'C3', linkType: 'email', target: 'mailto:user@example.com' },
  ];

  it('gives the same sheet as one call for each link', () => {
    const batch = new Workbook();
    const single = new Workbook();

    batch.setCellHyperlinks('Sheet1', links);

    for (const { cell, ...options } of links) single.setCellHyperlink('Sheet1', cell, options);

    for (const part of ['xl/worksheets/sheet1.xml', 'xl/worksheets/_rels/sheet1.xml.rels']) {
      expect(savedPart(batch, part)).toBe(savedPart(single, part));
    }

    expect(batch.getCellHyperlink('Sheet1', 'B2')).toEqual({
      linkType: 'internal',
      target: 'Sheet1!C1',
      display: 'Go',
    });
  });

  it('checks the policy and every entry before it writes any link', () => {
    const workbook = new Workbook();
    const web = { allowedSchemes: ['https', 'mailto'] };
    const file = { cell: 'D4', linkType: 'external', target: 'file:///etc/passwd' };

    expect(() => workbook.setCellHyperlinks('Sheet1', [...links, file], web)).toThrow(
      captureError(() => workbook.setCellHyperlink('Sheet1', 'D4', file, web)).message,
    );
    expect(() =>
      workbook.setCellHyperlinks('Sheet1', [...links, { ...file, linkType: 'ftp' }]),
    ).toThrow('unknown hyperlink type: ftp');
    expect(() =>
      workbook.setCellHyperlinks('Sheet1', [...links, { ...file, cell: 'not a cell' }]),
    ).toThrow('invalid');
    expect(workbook.getCellHyperlink('Sheet1', 'A1')).toBeNull();

    workbook.setCellHyperlinks('Sheet1', links, web);
    expect(workbook.getCellHyperlink('Sheet1', 'A1')?.target).toBe('https://example.com/');
  });
});

const BUSY = 'workbook has an async save operation in progress';

/** A 1 by 1 pixel PNG image. */
const PIXEL = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

type WorkbookCall = readonly [name: string, call: (workbook: Workbook) => void];

/** Every public method and setter that needs exclusive access to the workbook. */
const EXCLUSIVE_CALLS: readonly WorkbookCall[] = [
  ['setTrust', (w) => w.setTrust('trusted')],
  ['setCellValue', (w) => w.setCellValue('Sheet1', 'A1', 'after')],
  ['setCellValues', (w) => w.setCellValues('Sheet1', [{ cell: 'A1', value: 'after' }])],
  ['setRowValues', (w) => w.setRowValues('Sheet1', 1, 'A', ['after'])],
  ['setSheetData', (w) => w.setSheetData('Sheet1', [['after']])],
  [
    'setSheetDataBuffer',
    (w) => w.setSheetDataBuffer('Sheet1', new Workbook().getRowsBuffer('Sheet1')),
  ],
  ['setCellFormula', (w) => w.setCellFormula('Sheet1', 'E1', '1+1')],
  ['fillFormula', (w) => w.fillFormula('Sheet1', 'E1:E3', '1+1')],
  ['setCellRichText', (w) => w.setCellRichText('Sheet1', 'E1', [{ text: 'rich' }])],
  ['fromJSON', (w) => w.fromJSON('Sheet1', [{ a: 1 }])],
  ['calculateAll', (w) => w.calculateAll()],
  ['newSheet', (w) => w.newSheet('Added')],
  ['copySheet', (w) => w.copySheet('Sheet1', 'Copied')],
  ['setSheetName', (w) => w.setSheetName('Added', 'Renamed')],
  ['deleteSheet', (w) => w.deleteSheet('Renamed')],
  ['setActiveSheet', (w) => w.setActiveSheet('Sheet1')],
  ['setSheetVisibility', (w) => w.setSheetVisibility('Sheet1', 'visible')],
  ['setSheetViewOptions', (w) => w.setSheetViewOptions('Sheet1', { zoomScale: 90 })],
  ['insertRows', (w) => w.insertRows('Sheet1', 9, 1)],
  ['removeRow', (w) => w.removeRow('Sheet1', 9)],
  ['removeRows', (w) => w.removeRows('Sheet1', 9, 2)],
  ['duplicateRow', (w) => w.duplicateRow('Sheet1', 9)],
  ['setRowHeight', (w) => w.setRowHeight('Sheet1', 1, 20)],
  ['setRowVisible', (w) => w.setRowVisible('Sheet1', 1, true)],
  ['setRowOutlineLevel', (w) => w.setRowOutlineLevel('Sheet1', 1, 1)],
  ['setRowStyle', (w) => w.setRowStyle('Sheet1', 1, 0)],
  ['insertCols', (w) => w.insertCols('Sheet1', 'J', 1)],
  ['removeCol', (w) => w.removeCol('Sheet1', 'J')],
  ['removeCols', (w) => w.removeCols('Sheet1', 'J', 2)],
  ['setColWidth', (w) => w.setColWidth('Sheet1', 'A', 20)],
  ['setColVisible', (w) => w.setColVisible('Sheet1', 'A', true)],
  ['setColOutlineLevel', (w) => w.setColOutlineLevel('Sheet1', 'A', 1)],
  ['setColStyle', (w) => w.setColStyle('Sheet1', 'A', 0)],
  ['addStyle', (w) => w.addStyle({ font: { bold: true } })],
  ['setCellStyle', (w) => w.setCellStyle('Sheet1', 'A1', 0)],
  [
    'addChart',
    (w) =>
      w.addChart('Sheet1', 'E1', 'H5', {
        chartType: 'col',
        series: [{ name: 'S', categories: 'Sheet1!$A$1:$A$2', values: 'Sheet1!$B$1:$B$2' }],
      }),
  ],
  ['deleteChart', (w) => w.deleteChart('Sheet1', 'E1')],
  [
    'addImage',
    (w) =>
      w.addImage('Sheet1', {
        data: PIXEL,
        format: 'png',
        fromCell: 'E7',
        widthPx: 10,
        heightPx: 10,
      }),
  ],
  ['deletePicture', (w) => w.deletePicture('Sheet1', 'E7')],
  ['addShape', (w) => w.addShape('Sheet1', { shapeType: 'rect', fromCell: 'E9', toCell: 'F10' })],
  [
    'addFormControl',
    (w) => w.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'G1', text: 'Box' }),
  ],
  ['getFormControls', (w) => w.getFormControls('Sheet1')],
  ['deleteFormControl', (w) => w.deleteFormControl('Sheet1', 0)],
  ['mergeCells', (w) => w.mergeCells('Sheet1', 'K1', 'K2')],
  ['unmergeCell', (w) => w.unmergeCell('Sheet1', 'K1:K2')],
  [
    'addDataValidation',
    (w) =>
      w.addDataValidation('Sheet1', { sqref: 'A9', validationType: 'list', formula1: '"a,b"' }),
  ],
  ['removeDataValidation', (w) => w.removeDataValidation('Sheet1', 'A9')],
  [
    'setConditionalFormat',
    (w) => w.setConditionalFormat('Sheet1', 'A9', [{ ruleType: 'duplicateValues' }]),
  ],
  ['deleteConditionalFormat', (w) => w.deleteConditionalFormat('Sheet1', 'A9')],
  ['addComment', (w) => w.addComment('Sheet1', { cell: 'A9', author: 'Ada', text: 'note' })],
  ['getComments', (w) => w.getComments('Sheet1')],
  ['removeComment', (w) => w.removeComment('Sheet1', 'A9')],
  [
    'addThreadedComment',
    (w) => w.addThreadedComment('Sheet1', 'B9', { author: 'Ada', text: 'thread' }),
  ],
  ['resolveThreadedComment', (w) => w.resolveThreadedComment('Sheet1', 'missing', true)],
  ['deleteThreadedComment', (w) => w.deleteThreadedComment('Sheet1', 'missing')],
  ['addPerson', (w) => w.addPerson({ displayName: 'Ada' })],
  ['setAutoFilter', (w) => w.setAutoFilter('Sheet1', 'A1:B2')],
  ['removeAutoFilter', (w) => w.removeAutoFilter('Sheet1')],
  ['setDocProps', (w) => w.setDocProps({ title: 'Title' })],
  ['setAppProps', (w) => w.setAppProps({ company: 'Company' })],
  ['setCustomProperty', (w) => w.setCustomProperty('p', 1)],
  ['deleteCustomProperty', (w) => w.deleteCustomProperty('p')],
  ['protectWorkbook', (w) => w.protectWorkbook({ lockStructure: true })],
  ['unprotectWorkbook', (w) => w.unprotectWorkbook()],
  ['protectSheet', (w) => w.protectSheet('Sheet1')],
  ['unprotectSheet', (w) => w.unprotectSheet('Sheet1')],
  ['setPanes', (w) => w.setPanes('Sheet1', 'A2')],
  ['unsetPanes', (w) => w.unsetPanes('Sheet1')],
  [
    'setPageMargins',
    (w) =>
      w.setPageMargins('Sheet1', {
        left: 1,
        right: 1,
        top: 1,
        bottom: 1,
        header: 0.5,
        footer: 0.5,
      }),
  ],
  ['setPageSetup', (w) => w.setPageSetup('Sheet1', { scale: 90 })],
  ['setHeaderFooter', (w) => w.setHeaderFooter('Sheet1', 'header', 'footer')],
  ['setPrintOptions', (w) => w.setPrintOptions('Sheet1', { gridLines: true })],
  ['insertPageBreak', (w) => w.insertPageBreak('Sheet1', 5)],
  ['removePageBreak', (w) => w.removePageBreak('Sheet1', 5)],
  [
    'setCellHyperlink',
    (w) => w.setCellHyperlink('Sheet1', 'L1', { linkType: 'internal', target: 'Sheet1!A1' }),
  ],
  [
    'setCellHyperlinks',
    (w) =>
      w.setCellHyperlinks('Sheet1', [{ cell: 'L1', linkType: 'internal', target: 'Sheet1!A1' }]),
  ],
  ['deleteCellHyperlink', (w) => w.deleteCellHyperlink('Sheet1', 'L1')],
  ['setDefinedName', (w) => w.setDefinedName({ name: 'Total', value: 'Sheet1!$A$1' })],
  ['deleteDefinedName', (w) => w.deleteDefinedName('Total')],
  ['addSparkline', (w) => w.addSparkline('Sheet1', { dataRange: 'Sheet1!A1:A2', location: 'M1' })],
  ['removeSparkline', (w) => w.removeSparkline('Sheet1', 'M1')],
  [
    'addTable',
    (w) =>
      w.addTable('Sheet1', {
        name: 'Added',
        displayName: 'Added',
        range: 'N1:N3',
        columns: [{ name: 'n' }],
      }),
  ],
  [
    'addSlicer',
    (w) =>
      w.addSlicer('Sheet1', { name: 'Slicer1', cell: 'P1', tableName: 'Added', columnName: 'n' }),
  ],
  ['deleteSlicer', (w) => w.deleteSlicer('Sheet1', 'Slicer1')],
  ['deleteTable', (w) => w.deleteTable('Sheet1', 'Added')],
  [
    'addPivotTable',
    (w) =>
      w.addPivotTable({
        name: 'Pivot1',
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B2',
        targetSheet: 'Sheet1',
        targetCell: 'R1',
        rows: [{ name: 'after' }],
        columns: [],
        data: [{ name: 'after', function: 'count' }],
      }),
  ],
  ['deletePivotTable', (w) => w.deletePivotTable('Pivot1')],
  ['applyStreamWriter', (w) => w.applyStreamWriter(w.newStreamWriter('Streamed'))],
  ['format', (w) => (w.format = 'xlsx')],
];

/** Every public method and getter that only reads the workbook. */
const SHARED_CALLS: readonly WorkbookCall[] = [
  ['sheetNames', (w) => w.sheetNames],
  ['encryptionType', (w) => w.encryptionType],
  ['trust', (w) => w.trust],
  ['format', (w) => w.format],
  ['getFormat', (w) => w.getFormat()],
  ['dateSystem', (w) => w.dateSystem],
  ['writeBufferSync', (w) => w.writeBufferSync()],
  ['saveSync', (w) => w.saveSync(join(directory, 'sync.xlsx'))],
  ['saveWithPasswordSync', (w) => w.saveWithPasswordSync(join(directory, 'sync.enc.xlsx'), 'p')],
  ['getCellValue', (w) => w.getCellValue('Sheet1', 'A1')],
  ['getCellFormattedValue', (w) => w.getCellFormattedValue('Sheet1', 'A1')],
  ['getCellRichText', (w) => w.getCellRichText('Sheet1', 'A1')],
  ['getCellStyle', (w) => w.getCellStyle('Sheet1', 'A1')],
  ['getRowStyle', (w) => w.getRowStyle('Sheet1', 1)],
  ['getColStyle', (w) => w.getColStyle('Sheet1', 'A')],
  ['getSheetIndex', (w) => w.getSheetIndex('Sheet1')],
  ['getActiveSheet', (w) => w.getActiveSheet()],
  ['getSheetVisibility', (w) => w.getSheetVisibility('Sheet1')],
  ['getSheetViewOptions', (w) => w.getSheetViewOptions('Sheet1')],
  ['getRowHeight', (w) => w.getRowHeight('Sheet1', 1)],
  ['getRowVisible', (w) => w.getRowVisible('Sheet1', 1)],
  ['getRowOutlineLevel', (w) => w.getRowOutlineLevel('Sheet1', 1)],
  ['getColWidth', (w) => w.getColWidth('Sheet1', 'A')],
  ['getColVisible', (w) => w.getColVisible('Sheet1', 'A')],
  ['getColOutlineLevel', (w) => w.getColOutlineLevel('Sheet1', 'A')],
  ['getPictures', (w) => w.getPictures('Sheet1', 'A1')],
  ['getPictureCells', (w) => w.getPictureCells('Sheet1')],
  ['getMergeCells', (w) => w.getMergeCells('Sheet1')],
  ['getDataValidations', (w) => w.getDataValidations('Sheet1')],
  ['getConditionalFormats', (w) => w.getConditionalFormats('Sheet1')],
  ['getThreadedComments', (w) => w.getThreadedComments('Sheet1')],
  ['getThreadedCommentsByCell', (w) => w.getThreadedCommentsByCell('Sheet1', 'A1')],
  ['getPersons', (w) => w.getPersons()],
  ['newStreamWriter', (w) => w.newStreamWriter('Streamed').close()],
  ['openSheetReader', (w) => w.openSheetReader('Sheet1')],
  ['getDocProps', (w) => w.getDocProps()],
  ['getAppProps', (w) => w.getAppProps()],
  ['getCustomProperty', (w) => w.getCustomProperty('p')],
  ['isWorkbookProtected', (w) => w.isWorkbookProtected()],
  ['isSheetProtected', (w) => w.isSheetProtected('Sheet1')],
  ['getPanes', (w) => w.getPanes('Sheet1')],
  ['getPageMargins', (w) => w.getPageMargins('Sheet1')],
  ['getPageSetup', (w) => w.getPageSetup('Sheet1')],
  ['getHeaderFooter', (w) => w.getHeaderFooter('Sheet1')],
  ['getPrintOptions', (w) => w.getPrintOptions('Sheet1')],
  ['getPageBreaks', (w) => w.getPageBreaks('Sheet1')],
  ['getCellHyperlink', (w) => w.getCellHyperlink('Sheet1', 'A1')],
  ['getRows', (w) => w.getRows('Sheet1')],
  ['getRowsBuffer', (w) => w.getRowsBuffer('Sheet1')],
  ['getRowsBufferV2', (w) => w.getRowsBufferV2('Sheet1')],
  ['getRowsRaw', (w) => w.getRowsRaw('Sheet1')],
  ['getRowsIterator', (w) => [...w.getRowsIterator('Sheet1')]],
  ['getCols', (w) => w.getCols('Sheet1')],
  ['toJSON', (w) => w.toJSON('Sheet1')],
  ['toCSV', (w) => w.toCSV('Sheet1')],
  ['toHTML', (w) => w.toHTML('Sheet1')],
  ['evaluateFormula', (w) => w.evaluateFormula('Sheet1', '1+1')],
  ['evaluateFormulaArray', (w) => w.evaluateFormulaArray('Sheet1', '{1,2}')],
  ['getPivotTables', (w) => w.getPivotTables()],
  ['getSparklines', (w) => w.getSparklines('Sheet1')],
  ['getTables', (w) => w.getTables('Sheet1')],
  ['getSlicers', (w) => w.getSlicers('Sheet1')],
  ['getThemeColor', (w) => w.getThemeColor(4)],
  ['getDefinedName', (w) => w.getDefinedName('Total')],
  ['getDefinedNames', (w) => w.getDefinedNames()],
  ['renderToSvg', (w) => w.renderToSvg({ sheetName: 'Sheet1' })],
  ['getVbaProject', (w) => w.getVbaProject()],
  ['getVbaModules', (w) => w.getVbaModules()],
];

const EXCLUSIVE_NAMES = EXCLUSIVE_CALLS.map(([name]) => name);

/** The names of the calls that `workbook` refuses because of a pending save. */
function refused(workbook: Workbook, calls: readonly WorkbookCall[]): string[] {
  const names: string[] = [];

  for (const [name, call] of calls) {
    try {
      call(workbook);
    } catch (error) {
      if (error instanceof Error && error.message === BUSY) names.push(name);
    }
  }

  return names;
}

function pendingSource(): Workbook {
  const workbook = new Workbook();

  workbook.setSheetData('Sheet1', [
    ['before', 'n'],
    ['row', 1],
  ]);

  return Workbook.openBufferSync(workbook.writeBufferSync(), { trust: 'trusted' });
}

interface AsyncSave {
  start(workbook: Workbook): Promise<Buffer | void>;
  reopen(saved: Buffer | void): Workbook;
  /** Starts a save that passes argument validation and then fails. */
  fail(workbook: Workbook): Promise<Buffer | void>;
}

const ASYNC_SAVES: Array<[name: string, save: AsyncSave]> = [
  [
    'save',
    {
      start: (workbook) => workbook.save(join(directory, 'async.xlsx')),
      reopen: () => Workbook.openSync(join(directory, 'async.xlsx')),
      fail: (workbook) => workbook.save(join(directory, 'missing', 'async.xlsx')),
    },
  ],
  [
    'writeBuffer',
    {
      start: (workbook) => workbook.writeBuffer(),
      reopen: (saved) => Workbook.openBufferSync(saved ?? Buffer.alloc(0)),
      fail: (workbook) => workbook.writeBuffer({ outputBytes: 1 }),
    },
  ],
  [
    'saveWithPassword',
    {
      start: (workbook) => workbook.saveWithPassword(join(directory, 'async.enc.xlsx'), PASSWORD),
      reopen: () => Workbook.openWithPasswordSync(join(directory, 'async.enc.xlsx'), PASSWORD),
      fail: (workbook) =>
        workbook.saveWithPassword(join(directory, 'missing', 'async.enc.xlsx'), PASSWORD),
    },
  ],
];

// WebAssembly finishes a save before it returns the promise, so there every
// call is accepted and the saved file holds the state at the time of the save.
describe('a workbook with a pending async save', () => {
  it('has every public member classified', () => {
    const members = Object.getOwnPropertyNames(Workbook.prototype).filter(
      (name) => name !== 'constructor',
    );

    const classified = new Set([
      ...ASYNC_SAVES.map(([name]) => name),
      ...SHARED_CALLS.map(([name]) => name),
      ...EXCLUSIVE_NAMES,
    ]);

    expect([...classified].sort()).toEqual(members.sort());
  });

  it.each(ASYNC_SAVES)('refuses changes with one message until %s settles', async (_, save) => {
    const workbook = pendingSource();
    const pending = save.start(workbook);

    expect(refused(workbook, SHARED_CALLS)).toEqual([]);
    expect(refused(workbook, EXCLUSIVE_CALLS)).toEqual(isWasmBinding ? [] : EXCLUSIVE_NAMES);

    const reopened = save.reopen(await pending);

    expect(reopened.toJSON('Sheet1')).toEqual([{ before: 'row', n: 1 }]);
    expect(refused(workbook, EXCLUSIVE_CALLS)).toEqual([]);
    workbook.setCellValue('Sheet1', 'A1', 'after');
    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('after');
  });

  it.each(ASYNC_SAVES)('accepts changes again after %s is rejected', async (_, save) => {
    const workbook = pendingSource();
    const failed = captureRejection(save.fail(workbook));

    expect(refused(workbook, EXCLUSIVE_CALLS)).toEqual(isWasmBinding ? [] : EXCLUSIVE_NAMES);
    expect((await failed).message).not.toBe(BUSY);
    expect(refused(workbook, EXCLUSIVE_CALLS)).toEqual([]);
    workbook.setCellValue('Sheet1', 'A1', 'after');
    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('after');
  });

  it('returns the same data and runs further saves', async () => {
    const workbook = pendingSource();
    const before = [workbook.toCSV('Sheet1'), workbook.writeBufferSync().toString('base64')];
    const saves = ASYNC_SAVES.map(async ([, save]) => save.reopen(await save.start(workbook)));
    const buffers = [workbook.writeBuffer(), workbook.writeBuffer()];

    expect([workbook.toCSV('Sheet1'), workbook.writeBufferSync().toString('base64')]).toEqual(
      before,
    );

    for (const reopened of await Promise.all(saves)) {
      expect(reopened.toCSV('Sheet1')).toBe(before[0]);
    }

    for (const buffer of await Promise.all(buffers)) {
      expect(buffer.toString('base64')).toBe(before[1]);
    }

    workbook.setCellValue('Sheet1', 'A1', 'after');
  });

  it('rejects invalid arguments and keeps structured errors', async () => {
    const workbook = pendingSource();
    const invalid = 'invalid argument: outputBytes must be a finite non-negative safe integer';

    const buffer = workbook.writeBuffer({ outputBytes: -1 });
    const file = workbook.save(join(directory, 'invalid.xlsx'), { outputBytes: -1 });

    expect((await captureRejection(buffer)).message).toBe(invalid);
    expect((await captureRejection(file)).message).toBe(invalid);

    const limited = workbook.writeBuffer({ outputBytes: 1 });

    expect(isResourceLimitError(await captureRejection(limited))).toBe(true);
    expect((await captureRejection(workbook.saveWithPassword('x.xlsx', '\uD800'))).message).toBe(
      'invalid argument: password contains an unpaired UTF-16 surrogate',
    );
  });

  it.skipIf(isWasmBinding)('throws invalid arguments from the native methods', () => {
    const native = new NativeWorkbook();

    expect(() => native.writeBuffer({ outputBytes: -1 })).toThrow('outputBytes must be');
    expect(() => native.save('x.xlsx', { outputBytes: -1 })).toThrow('outputBytes must be');
    expect(() => native.saveWithPassword('x.xlsx', '\uD800')).toThrow('unpaired UTF-16');
    native.setCellValue('Sheet1', 'A1', 'after');
  });

  it.skipIf(isWasmBinding)('is saved completely after its last reference is dropped', () => {
    const script = [
      `import { Workbook } from ${JSON.stringify(new URL('../binding.js', import.meta.url).href)};`,
      'const rows = Array.from({ length: 200_000 }, (_, row) => [row, "text " + row]);',
      'let workbook = new Workbook();',
      'workbook.setSheetData("Sheet1", rows);',
      'const reference = new WeakRef(workbook);',
      'let settled = false;',
      'const pending = workbook.writeBuffer().finally(() => { settled = true; });',
      'workbook = undefined;',
      'await new Promise(setImmediate);',
      'globalThis.gc();',
      'const collected = reference.deref() === undefined && !settled;',
      'const reopened = Workbook.openBufferSync(await pending);',
      'const last = reopened.getCellValue("Sheet1", "B200000");',
      'console.log(JSON.stringify({ collected, last }));',
    ].join('\n');

    const run = spawnSync(
      process.execPath,
      ['--expose-gc', '--input-type=module', '--eval', script],
      { encoding: 'utf8' },
    );

    expect(run.stderr).toBe('');
    expect(run.stdout.trim()).toBe('{"collected":true,"last":"text 199999"}');
  });
});
