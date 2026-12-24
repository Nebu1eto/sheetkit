import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { MAIN_NS } from './helpers/sheet-xml.js';
import { editEntry, readZip, writeZip } from './helpers/zip.js';

/** The cell metadata that Excel stores for dynamic arrays, without optional attributes. */
const METADATA = [
  `<metadata xmlns="${MAIN_NS}" `,
  'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">',
  '<metadataTypes count="1"><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes>',
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst>',
  '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">',
  '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>',
  '</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>',
].join('');

/** A dynamic array in A1:A3 whose size is in C1, and formulas that read it. */
const SHEET_XML = [
  `<worksheet xmlns="${MAIN_NS}"><sheetData>`,
  '<row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A3">_xlfn.SEQUENCE(C1)</f><v>1</v></c>',
  '<c r="B1"><f>SUM(A1:A9)</f><v>6</v></c><c r="C1"><v>3</v></c></row>',
  '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f>A5*10</f><v>0</v></c></row>',
  '<row r="3"><c r="A3"><v>3</v></c></row>',
  '</sheetData></worksheet>',
].join('');

const openSpill = (): Workbook => {
  const base = new Workbook();
  base.setCellValue('Sheet1', 'A1', 1);
  let entries = readZip(base.writeBufferSync());
  entries = editEntry(entries, 'xl/worksheets/sheet1.xml', () => SHEET_XML);
  entries = editEntry(entries, 'xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      '<Relationship Id="rIdMetadata" Target="metadata.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"/></Relationships>',
    ),
  );
  entries = editEntry(entries, '[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>',
    ),
  );
  const metadata = { name: 'xl/metadata.xml', data: Buffer.from(METADATA, 'utf8') };

  return Workbook.openBufferSync(writeZip([...entries, metadata]));
};

/** The text that a cell shows. */
const shown = (workbook: Workbook, cell: string): string =>
  workbook.getCellFormattedValue('Sheet1', cell);

const column = (workbook: Workbook, count: number): string[] =>
  Array.from({ length: count }, (_, index) => shown(workbook, `A${index + 1}`));

describe('dynamic arrays of a file', () => {
  it('follows the size of the result', () => {
    const workbook = openSpill();

    for (const [size, sum, tenfoldFifth] of [
      [5, 15, 50],
      [2, 3, 0],
      [3, 6, 0],
    ] as const) {
      workbook.setCellValue('Sheet1', 'C1', size);
      workbook.calculateAll();

      const expected = [1, 2, 3, 4, 5].map((value) => (value <= size ? String(value) : ''));
      expect(column(workbook, 5)).toEqual(expected);
      expect(shown(workbook, 'B1')).toBe(String(sum));
      expect(shown(workbook, 'B2')).toBe(String(tenfoldFifth));
    }
  });

  it('shows an error while other content is in the way', () => {
    const workbook = openSpill();
    workbook.setCellValue('Sheet1', 'A2', 'mine');
    expect(column(workbook, 3)).toEqual(['#VALUE!', 'mine', '']);
    workbook.calculateAll();
    expect(column(workbook, 3)).toEqual(['#VALUE!', 'mine', '']);
    workbook.setCellValue('Sheet1', 'A2', null);
    workbook.calculateAll();
    expect(column(workbook, 3)).toEqual(['1', '2', '3']);
  });

  it('gives its cells up when the formula is replaced', () => {
    const workbook = openSpill();
    workbook.setCellValues('Sheet1', [
      { cell: 'A3', value: 30 },
      { cell: 'A1', value: 10 },
    ]);
    expect(column(workbook, 3)).toEqual(['10', '', '30']);
  });

  it('keeps its cells when they are cleared', () => {
    const workbook = openSpill();
    workbook.setCellValue('Sheet1', 'A2', null);
    expect(column(workbook, 3)).toEqual(['1', '2', '3']);
  });
});
