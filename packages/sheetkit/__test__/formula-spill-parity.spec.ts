import { describe, expect, it } from 'vitest';
import type { Workbook } from '../index.js';
import {
  type ExcelSection,
  isBlank,
  isInside,
  memberCell,
  openWithCases,
  sheetAndCell,
  spillSections,
  STORED,
  valueOf,
  written,
} from './helpers/excel-data.js';
import { entryText, readZip, type ZipEntry } from './helpers/zip.js';

/**
 * Cells of the section `sheets` that differ. Excel calculated the lower of two
 * arrays first that both had no cells yet, and SheetKit calculates the upper one
 * first. A random size can be the same twice.
 */
const isAccepted = (place: string): boolean => /^(Over!(A3|B[1-5]|C3)|Vol!(A\d+|C1))$/.test(place);

/** What a cell shows as a data file writes it, `-` for a blank one. */
function shown(workbook: Workbook, sheet: string, cell: string): string {
  const value = workbook.getCellValue(sheet, cell);

  return isBlank(value) ? '-' : written(value);
}

/** The range that the formula of a cell stores, or `-`. */
function storedRange(xml: string, cell: string): string {
  return new RegExp(`<c r="${cell}"[^>]*><f[^>]* ref="([^"]+)"`).exec(xml)?.[1] ?? '-';
}

/** Cells that `area` holds beside those that Excel stores. */
function additionalCells(workbook: Workbook, area: string, expected: Set<string>): string[] {
  const [sheet, range] = sheetAndCell(area);

  return workbook
    .getRows(sheet)
    .flatMap(({ row, cells }) => cells.map(({ column }) => `${column}${row}`))
    .filter((cell) => isInside(range, cell) && !expected.has(`${sheet}!${cell}`))
    .filter((cell) => shown(workbook, sheet, cell) !== '-')
    .map((cell) => `${sheet}!${cell}: ${shown(workbook, sheet, cell)}, Excel blank`);
}

function sheetXml(entries: ZipEntry[], section: ExcelSection, sheet: string): string {
  return entryText(entries, `xl/worksheets/sheet${section.sheets.indexOf(sheet) + 1}.xml`);
}

const SECTIONS = spillSections().map((section) => [section.name, section] as const);

describe.each(SECTIONS.filter(([, { cases }]) => cases.length > 0))('%s', (_name, section) => {
  it('gives the results of dynamic arrays that are stored with one cell', () => {
    const { workbook, places } = openWithCases(section, section.cases);

    workbook.calculateAll();

    const different = [...places].flatMap(([entry, place]) => {
      const expected = entry.isKept ? [[STORED]] : entry.expected;

      return expected.flatMap((texts, down) =>
        texts.flatMap((text, right) => {
          const ours = shown(workbook, place.sheet, memberCell(place, down, right));

          return ours === text
            ? []
            : [`${entry.source}: ${entry.formula} at ${down},${right}: ${ours}, Excel ${text}`];
        }),
      );
    });

    expect(different).toEqual([]);
  });
});

describe.each(SECTIONS.filter(([, { storedCells }]) => storedCells.length > 0))(
  '%s',
  (_name, section) => {
    it('leaves the cells and the ranges that Excel stores', () => {
      const { workbook } = openWithCases(section, []);

      workbook.calculateAll();

      for (const [place, text] of section.writes) {
        const [sheet, cell] = sheetAndCell(place);

        workbook.setCellValue(sheet, cell, valueOf(text));
      }

      workbook.calculateAll();

      const entries = readZip(workbook.writeBufferSync());

      const different = section.storedCells.flatMap(({ place, range, text }) => {
        const [sheet, cell] = sheetAndCell(place);
        const value = shown(workbook, sheet, cell);
        const ourRange = range === '-' ? '-' : storedRange(sheetXml(entries, section, sheet), cell);

        return value === text && ourRange === range
          ? []
          : [`${place}: ${value} over ${ourRange}, Excel ${text} over ${range}`];
      });

      const expected = new Set(section.storedCells.map(({ place }) => place));

      const additional = section.comparedRanges.flatMap((area) =>
        additionalCells(workbook, area, expected),
      );

      expect(
        [...different, ...additional].filter((text) => !isAccepted(text.split(':')[0] ?? '')),
      ).toEqual([]);
    });
  },
);

it('reads every kind of row', () => {
  const sections = SECTIONS.map(([, section]) => section);

  expect(sections.flatMap(({ cases }) => cases).length).toBeGreaterThan(35);
  expect(sections.flatMap(({ storedCells }) => storedCells).length).toBeGreaterThan(170);
  expect(sections.flatMap(({ writes }) => writes)).toHaveLength(8);
  expect(sections.flatMap(({ mergedRanges }) => mergedRanges)).toHaveLength(19);
});
