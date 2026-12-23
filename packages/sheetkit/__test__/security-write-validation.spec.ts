import { describe, expect, it } from 'vitest';
import { type CellValue, type FormulaValue, type JsStreamWriter, Workbook } from '../index.js';

type StreamCellValue = Parameters<JsStreamWriter['writeRow']>[1][number];

const NON_FINITE = [Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY];

const ALL_REJECTED = [
  'setCellValue:error',
  'setCellValues:error',
  'setRowValues:error',
  'setSheetData:error',
  'streamWriteRow:error',
];

/**
 * Write `value` through every typed Workbook cell write API and
 * `streamValue` through a stream writer; return each outcome in order.
 */
function writeEverywhere(wb: Workbook, value: CellValue, streamValue: StreamCellValue): string[] {
  const calls: [string, () => void][] = [
    ['setCellValue', () => wb.setCellValue('Sheet1', 'A1', value)],
    ['setCellValues', () => wb.setCellValues('Sheet1', [{ cell: 'A2', value }])],
    ['setRowValues', () => wb.setRowValues('Sheet1', 3, 'A', [value])],
    ['setSheetData', () => wb.setSheetData('Sheet1', [[value]], 'A4')],
    ['streamWriteRow', () => wb.newStreamWriter('S').writeRow(1, [streamValue])],
  ];

  return calls.map(([name, call]) => {
    try {
      call();

      return `${name}:ok`;
    } catch {
      return `${name}:error`;
    }
  });
}

describe('write validation', () => {
  it('rejects non-finite numbers, dates, and cached results on every write path', () => {
    for (const n of NON_FINITE) {
      const result = { valueType: 'number' as const, numberValue: n };

      const cases: [CellValue, StreamCellValue][] = [
        [n, n],
        [
          { type: 'date', serial: n, iso: null },
          { type: 'date', serial: n },
        ],
        [
          { type: 'formula', formula: '1+1', result },
          { type: 'formula', formula: '1+1', result },
        ],
      ];

      for (const [value, streamValue] of cases) {
        const wb = new Workbook();

        expect(writeEverywhere(wb, value, streamValue)).toEqual(ALL_REJECTED);
        expect(() => wb.setCellValue('Sheet1', 'A1', value)).toThrow(
          'streamed numeric values must be finite',
        );
        expect(wb.getRows('Sheet1')).toEqual([]);
      }
    }
  });

  it('rejects formulas with a number that Excel cannot read on every write path', () => {
    const wb = new Workbook();
    const refused = 'IF(A9>1E308,1,0)';
    const accepted = 'IF(A9>9.99999999999999E307,1,0)';

    const message =
      'Excel cannot open a formula with the number 1E308: ' +
      'its decimal exponent must be from -309 to 307';

    const value: FormulaValue = { type: 'formula', formula: refused };

    expect(writeEverywhere(wb, value, value)).toEqual(ALL_REJECTED);
    expect(() => wb.setCellValue('Sheet1', 'A1', value)).toThrow(message);
    expect(() => wb.setCellFormula('Sheet1', 'A1', refused)).toThrow(message);
    expect(() => wb.fillFormula('Sheet1', 'A1:A3', refused)).toThrow(message);
    expect(() => wb.setSheetData('Sheet1', [[value]])).toThrow(message);
    expect(() => wb.newStreamWriter('S').writeRow(1, [value])).toThrow(message);
    expect(wb.getRows('Sheet1')).toEqual([]);

    wb.setCellFormula('Sheet1', 'A1', accepted);
    expect(wb.getCellValue('Sheet1', 'A1')).toEqual({ type: 'formula', formula: accepted });
    expect(wb.evaluateFormula('Sheet1', '1E308/1E308')).toBe(1);
  });

  it('rejects non-finite layout numbers', () => {
    const wb = new Workbook();

    expect(() =>
      wb.setPageMargins('Sheet1', {
        left: Number.NaN,
        right: 1,
        top: 1,
        bottom: 1,
        header: 0.3,
        footer: 0.3,
      }),
    ).toThrow('page margins');
    expect(() => wb.addStyle({ font: { size: Number.NaN } })).toThrow('font size');
    expect(() => wb.setCellRichText('Sheet1', 'A1', [{ text: 'a', size: Number.NaN }])).toThrow(
      'font size',
    );
    expect(() =>
      wb.addShape('Sheet1', {
        shapeType: 'rect',
        fromCell: 'B2',
        toCell: 'C3',
        lineWidth: Number.POSITIVE_INFINITY,
      }),
    ).toThrow('line width');
    expect(() =>
      wb.addSparkline('Sheet1', {
        dataRange: 'Sheet1!A1:C1',
        location: 'F3',
        lineWeight: Number.POSITIVE_INFINITY,
      }),
    ).toThrow('line weight');

    const writer = wb.newStreamWriter('S');

    expect(() => writer.setColWidth(1, Number.NaN)).toThrow('column width');
    expect(() => writer.setColWidth(1, -1)).toThrow('column width');
  });

  it('applies stream style ids the workbook does not define and refuses to save them', () => {
    const wb = new Workbook();
    const writer = wb.newStreamWriter('S');

    writer.writeRowWithStyle(1, ['x'], 4_000_000_000);
    expect(wb.applyStreamWriter(writer)).toBe(1);
    expect(wb.sheetNames).toEqual(['Sheet1', 'S']);
    expect(() => wb.writeBufferSync()).toThrow('style not found: 4000000000');
  });

  it('accepts object cell values only with a matching own discriminator', () => {
    const note: FormulaValue = { type: 'formula', formula: 'HYPERLINK("http://x","y")' };
    const dateTyped: FormulaValue = { type: 'formula', formula: '9+9' };
    const inherited: FormulaValue = { type: 'formula', formula: 'WEBSERVICE("http://x")' };

    Reflect.set(note, 'type', 'note');
    Reflect.set(dateTyped, 'type', 'date');
    Object.setPrototypeOf(inherited, { type: 'formula', formula: 'WEBSERVICE("http://x")' });
    Reflect.deleteProperty(inherited, 'type');
    Reflect.deleteProperty(inherited, 'formula');

    const mislabeled: [string, FormulaValue][] = [
      ['note', note],
      ['date', dateTyped],
    ];

    for (const [kind, value] of mislabeled) {
      const streamValue: StreamCellValue = { type: 'formula', formula: value.formula };

      Reflect.set(streamValue, 'type', kind);
      expect(writeEverywhere(new Workbook(), value, streamValue)).toEqual(ALL_REJECTED);
    }

    const wb = new Workbook();

    expect(writeEverywhere(wb, inherited, inherited)).toEqual(ALL_REJECTED);
    expect(wb.getRows('Sheet1')).toEqual([]);

    const legit = new Workbook();
    expect(
      writeEverywhere(
        legit,
        { type: 'formula', formula: '1+1' },
        { type: 'formula', formula: '1+1' },
      ),
    ).toEqual([
      'setCellValue:ok',
      'setCellValues:ok',
      'setRowValues:ok',
      'setSheetData:ok',
      'streamWriteRow:ok',
    ]);
    expect(legit.getCellValue('Sheet1', 'A1')).toEqual({ type: 'formula', formula: '1+1' });
  });

  it('rejects defined names that collide with tables or R1C1 references, and empty values', () => {
    const wb = new Workbook();

    wb.setCellValue('Sheet1', 'A1', 'h1');
    wb.setCellValue('Sheet1', 'B1', 'h2');
    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:B3',
      columns: [{ name: 'h1' }, { name: 'h2' }],
      showHeaderRow: true,
    });

    const collisions: [string, string | undefined][] = [
      ['TABLE1', undefined],
      ['table1', 'Sheet1'],
      ['RC', undefined],
      ['R1C', undefined],
      ['R10C', undefined],
    ];

    for (const [name, scope] of collisions) {
      expect(() => wb.setDefinedName({ name, value: 'Sheet1!$A$1', scope })).toThrow(
        'invalid defined name',
      );
    }

    for (const value of ['', '  ']) {
      expect(() => wb.setDefinedName({ name: 'Nm', value })).toThrow('value cannot be empty');
    }

    wb.setDefinedName({ name: 'Revenue', value: 'Sheet1!$A$1' });

    const reopened = Workbook.openBufferSync(wb.writeBufferSync());

    expect(reopened.getDefinedNames().map((info) => info.name)).toEqual(['Revenue']);
  });

  it('rejects conditional format ranges that are not cell references', () => {
    const wb = new Workbook();

    for (const sqref of ['A1)))+SUM(INDIRECT("Z1"))+(((0', 'not a ref', '', 'A1:B2:C3']) {
      expect(() =>
        wb.setConditionalFormat('Sheet1', sqref, [{ ruleType: 'containsText', text: 'q' }]),
      ).toThrow('invalid');
    }

    wb.setConditionalFormat('Sheet1', 'A1:A10 C1:C10', [{ ruleType: 'containsText', text: 'q' }]);
    expect(wb.getConditionalFormats('Sheet1').map((format) => format.sqref)).toEqual([
      'A1:A10 C1:C10',
    ]);
  });
});
