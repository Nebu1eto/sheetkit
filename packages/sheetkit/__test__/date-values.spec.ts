import { describe, expect, it } from 'vitest';
import { type DateValue, SheetData, Workbook } from '../index.js';

const SECONDS_PER_DAY = 86_400;

/**
 * The largest serial with an `iso`, 262142-12-31T23:59:59, and the next
 * double, whose time rounds to 24:00 on the last day.
 */
const LAST_ISO_SERIAL = 95_051_805.999_994_2;
const FIRST_SERIAL_PAST_ISO = 95_051_805.999_994_22;

/** Serials around every boundary of the native ISO text, plus a seeded sweep. */
function isoSerials(): number[] {
  const serials = [
    -1,
    -0.5,
    0,
    0.5,
    0.999_999_9,
    1,
    1.5,
    59,
    59.5,
    60,
    60.5,
    61,
    61.25,
    45_458,
    45_458.5,
    45_458.000_001,
    45_458.999_99,
    45_458.999_999_9,
    2_958_465,
    2_958_465.5,
    2_958_465.999_999_9,
    2_958_466,
    2_958_466.5,
    2_958_466.75,
    3_000_000.123_456,
    36_500_000.25,
    95_051_805,
    95_051_805.5,
    95_051_805 + 86_399.4 / SECONDS_PER_DAY,
    LAST_ISO_SERIAL,
    FIRST_SERIAL_PAST_ISO,
    95_051_806,
    95_051_806.5,
    1e9,
    1e15,
  ];

  let state = 0x2024_0615;

  for (let i = 0; i < 400; i++) {
    state = (state * 1_103_515_245 + 12_345) % 2_147_483_648;
    const day = state % 3_000_000;
    state = (state * 1_103_515_245 + 12_345) % 2_147_483_648;
    serials.push(i % 4 === 0 ? day : day + state / 2_147_483_648);
  }

  return serials;
}

describe('date value iso text', () => {
  it('decodes the same iso in SheetData and toJSON as the native read paths', () => {
    const serials = isoSerials();
    const wb = new Workbook();

    serials.forEach((serial, i) => {
      wb.setCellValue('Sheet1', `A${i + 1}`, { type: 'date', serial });
    });

    const json = wb.toJSON('Sheet1', { header: false });
    const v1 = new SheetData(wb.getRowsBuffer('Sheet1'));
    const v2 = new SheetData(wb.getRowsBufferV2('Sheet1'));

    serials.forEach((serial, i) => {
      const native = wb.getCellValue('Sheet1', `A${i + 1}`);
      expect(native, String(serial)).toMatchObject({ type: 'date', serial });
      expect(native, String(serial)).toHaveProperty('iso');
      expect(v1.getCell(i + 1, 1), String(serial)).toStrictEqual(native);
      expect(v2.getCell(i + 1, 1), String(serial)).toStrictEqual(native);
      expect(Object.values(json[i]), String(serial)).toStrictEqual([native]);
    });

    const iso = (serial: number) => {
      const index = serials.indexOf(serial);

      return v2.getCell(index + 1, 1);
    };

    expect(iso(2_958_465)).toStrictEqual({ type: 'date', serial: 2_958_465, iso: '9999-12-31' });
    expect(iso(2_958_465.5)).toStrictEqual({
      type: 'date',
      serial: 2_958_465.5,
      iso: '9999-12-31T12:00:00',
    });
    expect(iso(2_958_466)).toStrictEqual({ type: 'date', serial: 2_958_466, iso: '+10000-01-01' });
    expect(iso(2_958_466.5)).toStrictEqual({
      type: 'date',
      serial: 2_958_466.5,
      iso: '+10000-01-01T12:00:00',
    });
    expect(FIRST_SERIAL_PAST_ISO - LAST_ISO_SERIAL).toBe(2 ** -26);
    expect(iso(LAST_ISO_SERIAL)).toStrictEqual({
      type: 'date',
      serial: LAST_ISO_SERIAL,
      iso: '+262142-12-31T23:59:59',
    });
    expect(iso(FIRST_SERIAL_PAST_ISO)).toStrictEqual({
      type: 'date',
      serial: FIRST_SERIAL_PAST_ISO,
      iso: null,
    });
    expect(iso(95_051_806)).toStrictEqual({ type: 'date', serial: 95_051_806, iso: null });
  });

  it('returns iso null from every native date result without ISO text', async () => {
    const wb = new Workbook();
    const dateStyle = wb.addStyle({ numFmtId: 14 });
    wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 95_051_806 });
    wb.setCellValue('Sheet1', 'B1', {
      type: 'formula',
      formula: 'DATE(1900,1,0)+0.5',
      result: { valueType: 'date', date: { type: 'date', serial: 0.5 } },
    });
    wb.setCellStyle('Sheet1', 'B1', dateStyle);

    const date = { type: 'date', serial: 95_051_806, iso: null };

    const formula = {
      type: 'formula',
      formula: 'DATE(1900,1,0)+0.5',
      result: { valueType: 'date', date: { type: 'date', serial: 0.5, iso: null } },
    };

    const saved = Workbook.openBufferSync(wb.writeBufferSync());

    for (const book of [wb, saved]) {
      expect(book.getCellValue('Sheet1', 'A1')).toStrictEqual(date);
      expect(book.getCellValue('Sheet1', 'B1')).toStrictEqual(formula);
      expect(book.evaluateFormula('Sheet1', 'DATE(1900,1,0)')).toStrictEqual({
        type: 'date',
        serial: 0,
        iso: null,
      });
      expect(book.getRows('Sheet1')[0].cells[1].formula).toStrictEqual(formula);
      expect([...book.getRowsIterator('Sheet1')][0].cells[1].formula).toStrictEqual(formula);
      expect(book.getCols('Sheet1')[1].cells[0].formula).toStrictEqual(formula);
    }

    const batches = [];

    for await (const batch of await saved.openSheetReader('Sheet1')) batches.push(batch);
    expect(batches[0][0].cells[1].formula).toStrictEqual(formula);
  });

  it('stores a streamed date without ISO text as a number of the same serial', () => {
    const wb = new Workbook();
    const writer = wb.newStreamWriter('Streamed');
    const serials = [45_458.5, 2_958_466, 0.5, 45_458.999_999_9];
    serials.forEach((serial, i) => {
      writer.writeRow(i + 1, [
        { type: 'date', serial },
        {
          type: 'formula',
          formula: 'A1',
          result: { valueType: 'date', date: { type: 'date', serial } },
        },
      ]);
    });
    wb.applyStreamWriter(writer);
    const saved = Workbook.openBufferSync(wb.writeBufferSync());

    expect(saved.getCellValue('Streamed', 'A1')).toStrictEqual({
      type: 'date',
      serial: 45_458.5,
      iso: '2024-06-15T12:00:00',
    });
    const numbers = [2, 3, 4].map((row) => saved.getCellValue('Streamed', `A${row}`));
    expect(numbers).toStrictEqual([2_958_466, 0.5, 45_458.999_999_9]);
    expect(saved.getCellValue('Streamed', 'B2')).toStrictEqual({
      type: 'formula',
      formula: 'A1',
      result: { valueType: 'number', numberValue: 2_958_466 },
    });
    const sheet = new SheetData(saved.getRowsBufferV2('Streamed'));
    expect([2, 3, 4].map((row) => sheet.getCell(row, 1))).toStrictEqual(numbers);
    const raw = saved.getRowsRaw('Streamed');
    const columnA = [...raw.cellColumns.keys()].filter((i) => raw.cellColumns[i] === 1).slice(1);
    expect(columnA.map((i) => raw.cellTypes[i])).toStrictEqual([1, 1, 1]);
    expect(columnA.map((i) => raw.cellNumericValues[i])).toStrictEqual(numbers);
  });

  it('writes back a date read with iso null through every write path', () => {
    const source = new Workbook();
    source.setCellValue('Sheet1', 'A1', { type: 'date', serial: 95_051_806 });
    const read: DateValue = { type: 'date', serial: 95_051_806, iso: null };
    expect(source.getCellValue('Sheet1', 'A1')).toStrictEqual(read);

    const cached = {
      type: 'formula',
      formula: '1',
      result: { valueType: 'date', date: read },
    } as const;

    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', read);
    wb.setCellValues('Sheet1', [{ cell: 'A2', value: read }]);
    wb.setRowValues('Sheet1', 3, 'A', [read, cached]);
    wb.setSheetData('Sheet1', [[read, cached]], 'A4');
    wb.fromJSON('Sheet1', [{ when: read }], { startCell: 'A6' });
    const writer = wb.newStreamWriter('Streamed');
    writer.writeRow(1, [read, cached]);
    writer.writeRows(2, [[read, cached]]);
    writer.writeRowWithStyle(3, [read, cached], 0);
    wb.applyStreamWriter(writer);

    // Only setCellValue applies a date style, so the other cells read back
    // as the number; every cached date result here is stored as a number.
    const cachedNumber = {
      type: 'formula',
      formula: '1',
      result: { valueType: 'number', numberValue: 95_051_806 },
    };

    expect(
      ['A1', 'A2', 'A3', 'B3', 'A4', 'B4', 'A7'].map((c) => wb.getCellValue('Sheet1', c)),
    ).toStrictEqual([
      read,
      95_051_806,
      95_051_806,
      cachedNumber,
      95_051_806,
      cachedNumber,
      95_051_806,
    ]);

    const saved = Workbook.openBufferSync(wb.writeBufferSync());

    for (const row of [1, 2, 3]) {
      expect(saved.getCellValue('Streamed', `A${row}`)).toBe(95_051_806);
      expect(saved.getCellValue('Streamed', `B${row}`)).toStrictEqual(cachedNumber);
    }
  });
});
