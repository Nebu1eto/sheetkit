import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { type CellValue, type JsTableConfig, Workbook } from '../../index.js';
import { MAIN_NS } from './sheet-xml.js';
import { editEntry, readZip, writeZip, type ZipEntry } from './zip.js';

/** Results of Excel; the README in this folder describes the format. */
const DATA_DIRECTORY = join(
  import.meta.dirname,
  '../../../../crates/sheetkit-core/tests/data/excel',
);

/** The stored result of every formula before the calculation. */
export const STORED = '987654.321';

/** A formula and Excel's result. */
export interface ExcelCase {
  /** The file and the number of the line, for messages. */
  source: string;
  /**
   * `o` for an ordinary formula, `a` for an array formula, `d` for a dynamic
   * array that is stored with one cell, `t` for a formula whose text is shown.
   */
  mode: string;
  /** The row of the formula, or its cell. */
  place: string;
  height: number;
  width: number;
  formula: string;
  /** The result of Excel, or SheetKit's where another one is accepted; rows of columns. */
  expected: string[][];
  /** Whether SheetKit does not calculate the formula. */
  isKept: boolean;
}

/** The workbook of a measurement and its formulas. */
export interface ExcelSection {
  /** `<file> <section>`, such as `matrix.tsv sums`. */
  name: string;
  sheets: string[];
  /** The cells of each sheet: the text of the value by cell. */
  cells: Map<string, Map<string, string>>;
  /** Defined names: the name, what it refers to, and its sheet if it belongs to one. */
  names: [name: string, text: string, sheet?: string][];
  tables: [sheet: string, table: JsTableConfig][];
  /** Hidden rows as `<sheet>!<row>`. */
  hiddenRows: Set<string>;
  mergedRanges: [sheet: string, range: string][];
  cases: ExcelCase[];
  /** Rows of spill.tsv: the writes after the first calculation, and the cells after them. */
  writes: [place: string, text: string][];
  comparedRanges: string[];
  storedCells: StoredCell[];
}

/** What Excel stores for a cell. */
export interface StoredCell {
  /** The sheet and the cell. */
  place: string;
  /** The range of the dynamic array of the cell, or `-`. */
  range: string;
  text: string;
}

function emptySection(name: string): ExcelSection {
  return {
    name,
    sheets: [],
    cells: new Map(),
    names: [],
    tables: [],
    hiddenRows: new Set(),
    mergedRanges: [],
    cases: [],
    writes: [],
    comparedRanges: [],
    storedCells: [],
  };
}

const unescaped = (field: string): string =>
  field.replaceAll(/\\u\{([0-9a-f]+)\}/gi, (_match, code: string) =>
    String.fromCodePoint(Number.parseInt(code, 16)),
  );

const escaped = (text: string): string =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

/** The sheet and the cell of `place`, which is on the sheet D unless it names another. */
export function sheetAndCell(place: string): [sheet: string, cell: string] {
  const mark = place.lastIndexOf('!');

  return mark === -1 ? ['D', place] : [place.slice(0, mark), place.slice(mark + 1)];
}

/** Sets the text of a cell of the workbook of `section`. */
function setCell(section: ExcelSection, place: string, text: string): void {
  const [sheet, cell] = sheetAndCell(place);
  const cells = section.cells.get(sheet) ?? new Map<string, string>();

  section.cells.set(sheet, cells.set(cell, text));
}

function tableOf([, name = '', place = '', columns = '', totals]: string[]): [
  string,
  JsTableConfig,
] {
  const [sheet, range] = sheetAndCell(place);
  const names = columns.split(';');

  return [
    sheet,
    {
      name,
      displayName: name,
      range,
      columns: names.map((column, index) => ({
        name: column,
        totalsRowFunction: totals !== undefined && index === names.length - 1 ? 'sum' : undefined,
      })),
    },
  ];
}

function caseOf(source: string, fields: string[]): ExcelCase {
  const [mode = '', place = '', size = '', formula = '', excel = '', status, ours] = fields;
  const [height = 0, width = 0] = size.split('x').map(Number);
  const result = status === 'known' ? (ours ?? '') : excel;

  const expected = size === '1x1' ? [[result]] : result.split(' ; ').map((row) => row.split(' , '));

  if (expected.length !== height || expected.some((row) => row.length !== width)) {
    throw new Error(`${source}: the results do not fit`);
  }

  return {
    source,
    mode,
    place,
    height,
    width,
    formula,
    expected,
    isKept: status === 'kept',
  };
}

/** Adds the XML of an array formula in a cell, which is a dynamic one in rows with `Y`. */
function addArray(section: ExcelSection, fields: string[]): void {
  const [kind, place = '', range = '', formula = '', value = '0'] = fields;
  const [, cell] = sheetAndCell(place);
  const metadata = kind === 'Y' ? ' cm="1"' : '';

  setCell(
    section,
    place,
    `<c r="${cell}"${metadata}><f t="array" ref="${range}">${escaped(formula)}</f><v>${value}</v></c>`,
  );
}

/** Reads a line that describes the workbook of `section`. */
function addToWorkbook(section: ExcelSection, fields: string[]): void {
  const [kind = '', first = '', second = '', third] = fields;

  if (kind === 'S') section.sheets.push(first);
  else if (kind === 'H') section.hiddenRows.add(`${first}!${second}`);
  else if (kind === 'M') section.mergedRanges.push([first, second]);
  else if (kind === 'T') section.tables.push(tableOf(fields));
  else if (kind === 'L' || kind === 'Y') addArray(section, fields);
  else if (kind === 'E') section.writes.push([first, second]);
  else if (kind === 'P') section.comparedRanges.push(first);
  else if (kind === 'R') {
    section.storedCells.push({ place: first, range: second, text: third ?? '' });
  } else if (kind === 'D') setCell(section, first, second);
  else if (kind === 'NM') {
    section.names.push(third === undefined ? [first, second] : [first, second, third]);
  } else {
    throw new Error(`${section.name}: unknown kind of row ${kind}`);
  }
}

/** A section without formulas that has the workbook of `section`. */
function withWorkbookOf(section: ExcelSection, name: string): ExcelSection {
  return { ...section, name, cases: [], writes: [], comparedRanges: [], storedCells: [] };
}

function sectionsOf(file: string): ExcelSection[] {
  const sections: ExcelSection[] = [];
  let section = emptySection('');
  let hasOwnWorkbook = false;

  for (const [index, line] of readFileSync(join(DATA_DIRECTORY, file), 'utf8')
    .split('\n')
    .entries()) {
    if (line === '' || line.startsWith('#')) continue;

    if (line.startsWith('[')) {
      // Without a workbook of its own a section uses the one before it.
      section = withWorkbookOf(section, `${file} ${line.slice(1, -1)}`);
      sections.push(section);
      hasOwnWorkbook = false;
      continue;
    }

    const fields = line.split('\t').map(unescaped);

    if (/^[oadt]$/.test(fields[0] ?? '')) {
      section.cases.push(caseOf(`${file}:${index + 1}`, fields));
      continue;
    }

    if (!hasOwnWorkbook) {
      hasOwnWorkbook = true;
      section = emptySection(section.name);
      sections[sections.length - 1] = section;
    }

    addToWorkbook(section, fields);
  }

  return sections;
}

/** What formula_fn_reference_info.rs adds to the workbooks of reference_info.tsv. */
const REFERENCE_INFO_SHEETS = ['D', 'Jan', 'My Sheet', 'Hid', "It's", 'Tab'];

const REFERENCE_INFO_NAMES: ExcelSection['names'] = [
  ['Rate', 'D!$A$1'],
  ['Block', 'D!$A$1:$A$3'],
  ['Const', '5'],
  ['Frm', 'D!$A$1:$A$3*2'],
  ['Multi', 'D!$A$1:$A$2,D!$C$1'],
];

/**
 * Sections whose workbooks have sheets that formula_fn_aggregate.rs writes as
 * XML, with filters and with groups of formulas.
 */
const WITHOUT_WORKBOOK = new Set(['aggregate.tsv group_totals', 'aggregate.tsv filters']);

/** Lists dynamic arrays and whole sheets, whose sections {@link spillSections} gives. */
const SPILL_FILE = 'spill.tsv';

/** Every section with formulas and a workbook of every data file. */
export function excelSections(): ExcelSection[] {
  return readdirSync(DATA_DIRECTORY)
    .filter((file) => file.endsWith('.tsv') && file !== SPILL_FILE)
    .sort()
    .flatMap(sectionsOf)
    .filter(({ name, cases }) => cases.length > 0 && !WITHOUT_WORKBOOK.has(name))
    .map((section) =>
      section.name.startsWith('reference_info.tsv')
        ? {
            ...section,
            sheets: REFERENCE_INFO_SHEETS,
            names: section.name.endsWith(' cases') ? REFERENCE_INFO_NAMES : [],
          }
        : section,
    );
}

/** The sections of spill.tsv, which lists only the sheets after D. */
export function spillSections(): ExcelSection[] {
  return sectionsOf(SPILL_FILE).map((section) => ({
    ...section,
    sheets: ['D', ...section.sheets],
  }));
}

/** Text of a cell, in which a file writes characters that XML forbids as `_xHHHH_`. */
const escapedText = (text: string): string =>
  escaped(
    text
      .replaceAll(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_')
      .replaceAll(
        /[^\t\n\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu,
        (character) => `_x${character.charCodeAt(0).toString(16).padStart(4, '0')}_`,
      ),
  );

function cellXml(cell: string, text: string): string {
  if (text.startsWith('<c ')) return text;

  if (text.startsWith('=')) return `<c r="${cell}"><f>${escaped(text.slice(1))}</f></c>`;

  if (text === 'TRUE' || text === 'FALSE') {
    return `<c r="${cell}" t="b"><v>${text === 'TRUE' ? 1 : 0}</v></c>`;
  }

  if (text.startsWith("'")) {
    const content = escapedText(text.slice(1));

    return `<c r="${cell}" t="inlineStr"><is><t xml:space="preserve">${content}</t></is></c>`;
  }

  if (text.startsWith('#')) return `<c r="${cell}" t="e"><v>${text}</v></c>`;

  return `<c r="${cell}"><v>${text}</v></c>`;
}

/** The number of a column in letters. */
function columnNumber(letters: string): number {
  let number = 0;

  for (const letter of letters) number = number * 26 + (Number.parseInt(letter, 36) - 9);

  return number;
}

function columnName(number: number): string {
  const rest = (number - 1) % 26;
  const last = String.fromCodePoint(65 + rest);

  return number > 26 ? columnName((number - 1 - rest) / 26) + last : last;
}

function coordinates(cell: string): [column: number, row: number] {
  const letters = /^[A-Z]+/.exec(cell)?.[0] ?? '';

  return [columnNumber(letters), Number(cell.slice(letters.length))];
}

/** Cells of one sheet as XML, by row and column. */
class SheetCells {
  readonly #rows = new Map<number, Map<number, string>>();

  set(column: number, row: number, xml: string): void {
    const cells = this.#rows.get(row) ?? new Map<number, string>();

    if (cells.has(column)) throw new Error(`${columnName(column)}${row} is used twice`);

    this.#rows.set(row, cells.set(column, xml));
  }

  toXml(isHidden: (row: number) => boolean): string {
    const rows = [...this.#rows]
      .sort(([left], [right]) => left - right)
      .map(([row, columns]) => {
        const cells = [...columns].sort(([left], [right]) => left - right);
        const hidden = isHidden(row) ? ' hidden="1"' : '';

        return `<row r="${row}"${hidden}>${cells.map(([, xml]) => xml).join('')}</row>`;
      });

    return `<sheetData>${rows.join('')}</sheetData>`;
  }
}

/** The cell metadata that Excel stores for dynamic arrays, to which `cm="1"` refers. */
const METADATA = [
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
  `<metadata xmlns="${MAIN_NS}" `,
  'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">',
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" ',
  'cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>',
  '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">',
  '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>',
  '</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>',
  '</metadata>',
].join('');

/** Adds the part with the metadata of dynamic arrays to a package. */
function withMetadata(entries: ZipEntry[]): ZipEntry[] {
  const typed = editEntry(entries, '[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>',
    ),
  );

  const related = editEntry(typed, 'xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      '<Relationship Id="rIdMetadata" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>',
    ),
  );

  return [...related, { name: 'xl/metadata.xml', data: Buffer.from(METADATA) }];
}

/** The first cell of a formula. */
export interface Place {
  sheet: string;
  column: number;
  row: number;
}

/** A workbook with formulas, and the place of each. */
export interface PlacedCases {
  workbook: Workbook;
  places: Map<ExcelCase, Place>;
}

/**
 * Opens the workbook of `section` with `cases` on its sheet C, all with the
 * stored result {@link STORED}. A case that names only its row gets columns of
 * its own. Dynamic arrays are eight columns apart, as in the measurement. The
 * text of a formula is asked for with FORMULATEXT, and both are on the sheet D.
 */
export function openWithCases(section: ExcelSection, cases: ExcelCase[]): PlacedCases {
  const base = new Workbook();
  const [first = 'D', ...others] = section.sheets.length > 0 ? section.sheets : ['D'];
  const sheets = [first, ...others];

  if (!sheets.includes('C') && section.cases.some(({ mode }) => mode !== 't')) sheets.push('C');

  base.setSheetName('Sheet1', first);

  for (const sheet of sheets.slice(1)) base.newSheet(sheet);

  for (const [sheet, range] of section.mergedRanges) {
    const [topLeft = '', bottomRight = ''] = range.split(':');

    base.mergeCells(sheet, topLeft, bottomRight);
  }

  const content = new Map(sheets.map((sheet) => [sheet, new SheetCells()]));

  const put = (sheet: string, column: number, row: number, xml: string): void => {
    const cells = content.get(sheet);

    if (cells === undefined) throw new Error(`${section.name} has no sheet ${sheet}`);

    cells.set(column, row, xml);
  };

  for (const [sheet, cells] of section.cells) {
    for (const [cell, text] of cells) put(sheet, ...coordinates(cell), cellXml(cell, text));
  }

  const places: PlacedCases['places'] = new Map();
  let nextColumn = 100;

  for (const entry of cases) {
    let [column, row] = coordinates(entry.place);

    if (entry.mode === 'd') {
      column = 1 + 8 * places.size;
    } else if (column === 0) {
      column = nextColumn;
      nextColumn += entry.width;
    }

    const sheet = entry.mode === 't' ? 'D' : 'C';

    places.set(entry, { sheet, column, row });

    const name = columnName(column) + row;

    if (entry.mode === 'd') {
      const array = `<f t="array" ref="${name}">${escaped(entry.formula)}</f><v>${STORED}</v>`;

      put(sheet, column, row, `<c r="${name}" cm="1">${array}</c>`);
      continue;
    }

    let formula = `<f>${escaped(entry.formula)}</f>`;

    if (entry.mode === 't') {
      put(sheet, column, row + 100, `<c r="${columnName(column)}${row + 100}">${formula}</c>`);
      formula = `<f>_xlfn.FORMULATEXT(${columnName(column)}${row + 100})</f>`;
    } else if (entry.mode === 'a') {
      const last = columnName(column + entry.width - 1) + (row + entry.height - 1);

      formula = formula.replace('<f>', `<f t="array" ref="${name}:${last}">`);
    }

    for (let index = 0; index < entry.height * entry.width; index++) {
      const at: [number, number] = [
        column + (index % entry.width),
        row + Math.floor(index / entry.width),
      ];

      put(
        sheet,
        ...at,
        `<c r="${columnName(at[0])}${at[1]}">${index === 0 ? formula : ''}<v>${STORED}</v></c>`,
      );
    }
  }

  let entries: ZipEntry[] = readZip(base.writeBufferSync());

  for (const [index, sheet] of sheets.entries()) {
    const isHidden = (row: number): boolean => section.hiddenRows.has(`${sheet}!${row}`);
    const data = content.get(sheet)?.toXml(isHidden) ?? '';

    entries = editEntry(entries, `xl/worksheets/sheet${index + 1}.xml`, (xml) => {
      const filled = xml.replace(/<sheetData\/>|<sheetData>.*<\/sheetData>/s, () => data);

      if (!filled.includes(data) || !xml.includes(MAIN_NS)) throw new Error(`${sheet}: ${xml}`);

      return filled;
    });
  }

  if (entries.some(({ data }) => data.includes('cm="1"'))) entries = withMetadata(entries);

  if (section.tables.length > 0) {
    // A table writes its headers and totals to the sheet.
    const filled = Workbook.openBufferSync(writeZip(entries));

    for (const [sheet, table] of section.tables) filled.addTable(sheet, table);

    entries = readZip(filled.writeBufferSync());
  }

  if (section.names.length > 0) {
    const names = section.names.map(([name, text, sheet]) => {
      const scope = sheet === undefined ? '' : ` localSheetId="${sheets.indexOf(sheet)}"`;

      return `<definedName name="${name}"${scope}>${escaped(text)}</definedName>`;
    });

    entries = editEntry(entries, 'xl/workbook.xml', (xml) =>
      xml.replace('</sheets>', () => `</sheets><definedNames>${names.join('')}</definedNames>`),
    );
  }

  return { workbook: Workbook.openBufferSync(writeZip(entries)), places };
}

/** The name of the cell that is `down` rows below and `right` columns right of `place`. */
export function memberCell({ column, row }: Place, down: number, right: number): string {
  return `${columnName(column + right)}${row + down}`;
}

/** Whether `range` contains `cell`. */
export function isInside(range: string, cell: string): boolean {
  const [first = '', last = first] = range.split(':');
  const [[left, top], [right, bottom]] = [coordinates(first), coordinates(last)];
  const [column, row] = coordinates(cell);

  return left <= column && column <= right && top <= row && row <= bottom;
}

/** The value for `setCellValue` that `text` stands for in a data file. */
export function valueOf(text: string): CellValue {
  if (text === '-') return null;

  if (text.startsWith("'")) return text.slice(1);

  if (text.startsWith('=')) return { type: 'formula', formula: text.slice(1) };

  const number = Number(text);

  if (text === '' || Number.isNaN(number)) throw new Error(`no value: ${text}`);

  return number;
}

const quoted = (text: string): string => (text === '' ? 'EMPTY' : `'${text}`);

const isText = (value: CellValue): value is string => typeof value === 'string';

const isNumber = (value: CellValue): value is number => typeof value === 'number';

const isBoolean = (value: CellValue): value is boolean => typeof value === 'boolean';

/** Whether a cell with `value` shows nothing, also when it holds a formula. */
export function isBlank(value: CellValue): boolean {
  if (value === null) return true;

  if (isText(value) || isNumber(value) || isBoolean(value)) return false;

  return value.type === 'formula' && (value.result?.valueType ?? 'empty') === 'empty';
}

/**
 * `value` as a data file writes it, a blank cell as 0. `evaluateFormula` returns
 * the code of an error as text.
 */
export function written(value: CellValue): string {
  if (value === null) return '0';

  if (isNumber(value)) return String(value);

  if (isBoolean(value)) return String(value).toUpperCase();

  if (isText(value)) return /^#[A-Z0-9/]+[!?A]$/.test(value) ? value : quoted(value);

  if (value.type === 'date') return String(value.serial);

  const {
    valueType,
    value: text = '',
    numberValue,
    boolValue,
    date,
  } = value.result ?? {
    valueType: 'empty',
  };

  if (valueType === 'number') return String(numberValue);

  if (valueType === 'date') return String(date?.serial);

  if (valueType === 'boolean') return String(boolValue).toUpperCase();

  return valueType === 'error' ? text : quoted(text);
}
