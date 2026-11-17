import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { type OpenOptions, Workbook } from '../index.js';
import { readZip, writeZip } from './helpers/zip.js';

const CHART_PATH = 'xl/charts/chart1.xml';

/** A chart part written by Microsoft Excel; see the fixture README. */
const EXCEL_CHART = readFileSync(
  join(
    dirname(fileURLToPath(import.meta.url)),
    '../../../crates/sheetkit-core/tests/fixtures/excel/column-chart.xml',
  ),
  'utf8',
);

const OPEN_MODES: Array<[string, OpenOptions]> = [
  ['lazy', {}],
  ['eager', { readMode: 'eager' }],
  ['eager with auxiliary parts', { readMode: 'eager', auxParts: 'eager' }],
];

const ENTITIES = new Map([
  ['amp', '&'],
  ['apos', "'"],
  ['gt', '>'],
  ['lt', '<'],
  ['quot', '"'],
]);

function part(buffer: Buffer, name: string): Buffer {
  const entry = readZip(buffer).find((candidate) => candidate.name === name);

  if (entry == null) {
    throw new Error(`missing part ${name}`);
  }

  return entry.data;
}

function withPart(buffer: Buffer, name: string, data: Buffer): Buffer {
  return writeZip(readZip(buffer).map((entry) => (entry.name === name ? { name, data } : entry)));
}

/** Decoded text of every c:f element of a chart part, in document order. */
function chartFormulas(xml: Buffer | string): string[] {
  return [...xml.toString().matchAll(/<c:f>([^<]*)<\/c:f>/g)].map((match) =>
    (match[1] ?? '').replace(/&(\w+);/g, (entity, name: string) => ENTITIES.get(name) ?? entity),
  );
}

/** Sheet1 holds a column chart over A1:B5 and the sheet Other has no chart. */
function chartWorkbook(): Workbook {
  const wb = new Workbook();

  for (let row = 1; row <= 5; row += 1) {
    wb.setCellValue('Sheet1', `A${row}`, `x${row}`);
    wb.setCellValue('Sheet1', `B${row}`, row);
  }

  wb.addChart('Sheet1', 'D2', 'J15', {
    chartType: 'col',
    series: [{ name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$5', values: 'Sheet1!$B$2:$B$5' }],
  });
  wb.newSheet('Other');
  wb.setCellValue('Other', 'A1', 1);

  return wb;
}

describe('structural edits on charts read from a package', () => {
  const base = chartWorkbook().writeBufferSync();

  it.each(OPEN_MODES)('updates series formulas when opened %s', (_mode, options) => {
    const wb = Workbook.openBufferSync(base, options);
    wb.insertRows('Sheet1', 1, 1);
    const saved = wb.writeBufferSync();
    expect(chartFormulas(part(saved, CHART_PATH))).toEqual([
      'Sheet1!$B$2',
      'Sheet1!$A$3:$A$6',
      'Sheet1!$B$3:$B$6',
    ]);

    const reopened = Workbook.openBufferSync(saved, options);
    reopened.removeRow('Sheet1', 1);
    reopened.insertCols('Sheet1', 'A', 2);
    reopened.removeCol('Sheet1', 'B');
    reopened.duplicateRow('Sheet1', 3);
    expect(chartFormulas(part(reopened.writeBufferSync(), CHART_PATH))).toEqual([
      'Sheet1!$C$1',
      'Sheet1!$B$2:$B$6',
      'Sheet1!$C$2:$C$6',
    ]);
  });

  it.each(OPEN_MODES)(
    'keeps chart bytes for edits on a chart-free sheet when opened %s',
    (_mode, options) => {
      const original = part(base, CHART_PATH);
      const wb = Workbook.openBufferSync(base, options);
      wb.insertRows('Other', 1, 3);
      wb.removeCol('Other', 'A');
      wb.insertCols('Other', 'B', 1);
      wb.insertRows('Sheet1', 100, 1);
      expect(part(wb.writeBufferSync(), CHART_PATH).equals(original)).toBe(true);
    },
  );

  it.each(OPEN_MODES)(
    'changes only the formula texts of an Excel chart when opened %s',
    (_mode, options) => {
      const fixture = EXCEL_CHART.replace(
        '<c:extLst><c:ext uri="{C3380CC4',
        '<x:opaque xmlns:x="urn:example:opaque"><x:f>Sheet1!$B$2</x:f></x:opaque><c:extLst><c:ext uri="{C3380CC4',
      );

      expect(fixture).not.toBe(EXCEL_CHART);
      const wb = Workbook.openBufferSync(withPart(base, CHART_PATH, Buffer.from(fixture)), options);
      wb.insertRows('Sheet1', 1, 1);
      wb.removeCol('Sheet1', 'A');

      const expected = fixture
        .replace('<c:f>Sheet1!$B$1</c:f>', '<c:f>Sheet1!$A$2</c:f>')
        .replace('<c:f>Sheet1!$A$2:$A$5</c:f>', '<c:f>Sheet1!#REF!</c:f>')
        .replace('<c:f>Sheet1!$B$2:$B$5</c:f>', '<c:f>Sheet1!$A$3:$A$6</c:f>');

      expect(part(wb.writeBufferSync(), CHART_PATH).toString()).toBe(expected);
    },
  );

  it('shifts formulas like a chart created in the session', () => {
    const build = (): Workbook => {
      const wb = chartWorkbook();
      wb.newSheet("It's");

      for (let row = 1; row <= 6; row += 1) {
        wb.setCellValue("It's", `A${row}`, row);
      }

      wb.addChart("It's", 'D1', 'J10', {
        chartType: 'scatter',
        series: [
          {
            name: "'It''s'!$B$1",
            categories: '',
            values: "'It''s'!$B$2:$B$6",
            xValues: "'It''s'!$A$2:$A$6",
          },
        ],
      });

      return wb;
    };

    const edit = (wb: Workbook): Buffer => {
      wb.insertRows("It's", 2, 2);
      wb.removeRow('Sheet1', 1);
      wb.removeCol("It's", 'A');
      wb.insertCols('Sheet1', 'B', 1);

      return wb.writeBufferSync();
    };

    const formulas = (buffer: Buffer): string[][] =>
      ['xl/charts/chart1.xml', 'xl/charts/chart2.xml'].map((name) =>
        chartFormulas(part(buffer, name)),
      );

    const typed = formulas(edit(build()));
    expect(typed.flat()).toContain('Sheet1!#REF!');

    for (const [mode, options] of OPEN_MODES) {
      const raw = formulas(edit(Workbook.openBufferSync(build().writeBufferSync(), options)));
      expect(raw, mode).toEqual(typed);
    }
  });
});
