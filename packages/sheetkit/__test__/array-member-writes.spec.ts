import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';
import { MAIN_NS, workbookWithSheetXml } from './helpers/sheet-xml.js';

/** An array formula in A1:A3, a dynamic array in C1:C2, and numbers in B1:B3. */
const SHEET_XML = [
  `<worksheet xmlns="${MAIN_NS}"><sheetData>`,
  '<row r="1"><c r="A1"><f t="array" ref="A1:A3">{10;20;30}</f><v>10</v></c><c r="B1"><v>1</v></c>',
  '<c r="C1" cm="1"><f t="array" ref="C1:C2">{5;6}</f><v>5</v></c></row>',
  '<row r="2"><c r="A2"><v>20</v></c><c r="B2"><v>2</v></c><c r="C2"><v>6</v></c></row>',
  '<row r="3"><c r="A3"><v>30</v></c><c r="B3"><v>3</v></c></row>',
  '</sheetData></worksheet>',
].join('');

/** The message that tests/array_member_writes.rs asserts too. */
const refusal = (cell: string, range: string): string =>
  `invalid argument: cell ${cell} is part of the array formula in ${range}; ` +
  `change ${range.split(':')[0]}, or write the whole range`;

const openArrays = (): Workbook => Workbook.openBufferSync(workbookWithSheetXml(SHEET_XML));

const columnBuffer = (values: number[]): Buffer => {
  const source = new Workbook();
  source.setSheetData(
    'Sheet1',
    values.map((value) => [value]),
  );

  return source.getRowsBuffer('Sheet1');
};

/** Writes that leave out the first cell of a range, with the first member they change. */
const REFUSED: [string, string, (workbook: Workbook) => void][] = [
  ['setCellValue', 'A2', (workbook) => workbook.setCellValue('Sheet1', 'A2', 99)],
  ['setCellValue with null', 'A3', (workbook) => workbook.setCellValue('Sheet1', 'A3', null)],
  ['setCellFormula', 'A2', (workbook) => workbook.setCellFormula('Sheet1', 'A2', 'B1*2')],
  [
    'setCellRichText',
    'A2',
    (workbook) => workbook.setCellRichText('Sheet1', 'A2', [{ text: 'rich', bold: true }]),
  ],
  [
    'setCellValues',
    'A2',
    (workbook) =>
      workbook.setCellValues('Sheet1', [
        { cell: 'B1', value: 99 },
        { cell: 'A3', value: 99 },
        { cell: 'A2', value: null },
      ]),
  ],
  ['setRowValues', 'A3', (workbook) => workbook.setRowValues('Sheet1', 3, 'A', [99, 99])],
  ['setSheetData', 'A2', (workbook) => workbook.setSheetData('Sheet1', [[99, 99], [99]], 'A2')],
  [
    'setSheetDataBuffer',
    'A2',
    (workbook) => workbook.setSheetDataBuffer('Sheet1', columnBuffer([99, 99]), 'A2'),
  ],
  ['fillFormula', 'A2', (workbook) => workbook.fillFormula('Sheet1', 'A2:A9', 'B1*2')],
  [
    'fromJSON',
    'A2',
    (workbook) => workbook.fromJSON('Sheet1', [{ A: 99 }], { header: false, startCell: 'A2' }),
  ],
  [
    'addTable',
    'A3',
    (workbook) =>
      workbook.addTable('Sheet1', {
        name: 'Table1',
        displayName: 'Table1',
        range: 'A3:B4',
        columns: [{ name: 'First' }, { name: 'Second' }],
      }),
  ],
];

describe('writes into the cells of an array formula', () => {
  it.each(REFUSED)('%s without the first cell writes nothing', (_name, cell, write) => {
    const workbook = openArrays();
    const before = workbook.getRows('Sheet1');
    const error = captureError(() => write(workbook));

    expect(error.message).toBe(refusal(cell, 'A1:A3'));
    expect(workbook.getRows('Sheet1')).toEqual(before);
  });

  it('refuses the cells of a dynamic array', () => {
    const workbook = openArrays();
    const error = captureError(() => workbook.setCellValue('Sheet1', 'C2', 99));

    expect(error.message).toBe(refusal('C2', 'C1:C2'));
  });

  it('replaces the formula with a write to the first cell', () => {
    const workbook = openArrays();
    workbook.setCellValue('Sheet1', 'A1', 1);
    workbook.setCellValue('Sheet1', 'A2', 2);
    workbook.calculateAll();

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe(1);
    expect(workbook.getCellValue('Sheet1', 'A2')).toBe(2);
    expect(workbook.getCellValue('Sheet1', 'A3')).toBe(30);
  });

  it('accepts a batch with the first cell in any order', () => {
    const workbook = openArrays();
    workbook.setCellValues('Sheet1', [
      { cell: 'A3', value: 3 },
      { cell: 'A2', value: 2 },
      { cell: 'A1', value: 1 },
    ]);
    workbook.calculateAll();

    expect(['A1', 'A2', 'A3'].map((cell) => workbook.getCellValue('Sheet1', cell))).toEqual([
      1, 2, 3,
    ]);
  });

  it('accepts a style', () => {
    const workbook = openArrays();
    const style = workbook.addStyle({ font: { bold: true } });
    workbook.setCellStyle('Sheet1', 'A2', style);

    expect(workbook.getCellStyle('Sheet1', 'A2')).toBe(style);
    expect(workbook.getCellValue('Sheet1', 'A2')).toBe(20);
  });
});
