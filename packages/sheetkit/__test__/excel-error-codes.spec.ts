import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';
import { readZip } from './helpers/zip.js';

/** Error codes and what a file stores for them, as tests/excel_error_codes.rs has them. */
const CODES: [string, string][] = [
  ['#DIV/0!', '#DIV/0!'],
  ['#N/A', '#N/A'],
  ['#GETTING_DATA', '#GETTING_DATA'],
  ['#BUSY!', '#BUSY!'],
  ['#CALC!', '#VALUE!'],
  ['#SPILL!', '#VALUE!'],
  ['#FIELD!', '#VALUE!'],
  ['#BLOCKED!', '#VALUE!'],
  ['#UNKNOWN!', '#VALUE!'],
  ['#CONNECT!', '#VALUE!'],
  ['#PYTHON!', '#VALUE!'],
];

const cached = (code: string) =>
  ({
    type: 'formula',
    formula: 'B1+1',
    result: { valueType: 'error', value: code },
  }) as const;

const sheetXml = (workbook: Workbook, name: string): string => {
  const part = readZip(workbook.writeBufferSync()).find((entry) => entry.name === name);

  return part?.data.toString('utf8') ?? '';
};

type Write = (workbook: Workbook, code: string) => void;

const WRITES: [string, Write][] = [
  ['setCellValue', (workbook, code) => workbook.setCellValue('Sheet1', 'A1', cached(code))],
  [
    'setCellValues',
    (workbook, code) => workbook.setCellValues('Sheet1', [{ cell: 'A1', value: cached(code) }]),
  ],
  ['setRowValues', (workbook, code) => workbook.setRowValues('Sheet1', 1, 'A', [cached(code)])],
  ['setSheetData', (workbook, code) => workbook.setSheetData('Sheet1', [[cached(code)]])],
  [
    'fromJSON',
    (workbook, code) => workbook.fromJSON('Sheet1', [{ A: cached(code) }], { header: false }),
  ],
];

describe('error codes that Excel does not open', () => {
  it.each(WRITES)('are stored as #VALUE! by %s', (_name, write) => {
    for (const [code, expected] of CODES) {
      const workbook = new Workbook();
      write(workbook, code);

      expect(sheetXml(workbook, 'xl/worksheets/sheet1.xml')).toContain(`<v>${expected}</v>`);
    }
  });

  it('are stored as #VALUE! by a stream writer', () => {
    for (const [code, expected] of CODES) {
      const workbook = new Workbook();
      const writer = workbook.newStreamWriter('Streamed');
      writer.writeRow(1, [cached(code)]);
      workbook.applyStreamWriter(writer);

      expect(sheetXml(workbook, 'xl/worksheets/sheet2.xml')).toContain(`<v>${expected}</v>`);
    }
  });

  it('do not include other texts, which are refused', () => {
    const error = captureError(() => new Workbook().setCellValue('Sheet1', 'A1', cached('#CALC')));

    expect(error.message).toBe(
      'invalid argument: error cell value must be an Excel error token such as #N/A or #DIV/0!',
    );
  });
});
