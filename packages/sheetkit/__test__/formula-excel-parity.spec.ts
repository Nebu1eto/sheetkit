import { describe, expect, it } from 'vitest';
import type { CellValue, Workbook } from '../index.js';
import {
  type ExcelCase,
  type ExcelSection,
  excelSections,
  memberCell,
  openWithCases,
  STORED,
  written,
} from './helpers/excel-data.js';

/** Codes that a cell of a file cannot hold; Excel writes #VALUE! for them. */
const CALCULATION_ERRORS = ['#CALC!', '#SPILL!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!'];

/** The tolerances of the Rust tests that are not the usual one, by section or by file. */
const TOLERANCES = new Map([
  ['financial.tsv loans', 1e-11],
  ['financial.tsv rates', 1e-7],
  ['financial_ext.tsv edges_yields', 2e-9],
  ['financial_ext.tsv main_yields', 2e-9],
  ['financial_ext.tsv order_long', 2e-11],
  ['financial_ext.tsv order_yields', 2e-9],
  ['financial_ext.tsv sample_yields', 2e-9],
  ['financial_ext.tsv schedules_rest', 1e-13],
  ['financial_ext.tsv schedules_yields', 2e-9],
  ['integer_arguments.tsv', 2e-14],
  ['integer_arguments.tsv approximate', 6e-8],
  ['math_trig.tsv multinomials', 1e-12],
  ['stat_dist.tsv imprecise_in_excel', 3e-13],
  ['stat_dist.tsv less_precise', 5e-13],
  ['stat_regression.tsv', 1e-13],
  ['stat_regression.tsv dependent_noise', 1],
  ['stat_regression.tsv nearly_dependent', 1e-9],
  ['stat_regression.tsv noise', 1],
]);

/** Sections with texts of complex numbers whose last digits depend on the platform. */
const COMPLEX_SECTIONS = new Set([
  'engineering.tsv complex',
  'engineering_ext.tsv complex',
  'engineering_ext.tsv corrected',
  'integer_arguments.tsv engineering',
]);

function toleranceOf({ name }: ExcelSection): number {
  const [file = ''] = name.split(' ');

  return TOLERANCES.get(name) ?? TOLERANCES.get(file) ?? 1e-14;
}

/**
 * Whether two texts are the same complex number but for the last digits, which
 * depend on the mathematical functions of the platform: those of WebAssembly
 * differ for IMCOSH, IMLN, IMLOG10, IMLOG2, IMPOWER, IMSECH, IMSINH, and IMTAN.
 */
function isSameComplex(ours: string, expected: string): boolean {
  const number = /[.\d]+(E[-+]\d+)?/g;
  const parts = expected.match(number) ?? [];

  return (
    ours.replaceAll(number, '') === expected.replaceAll(number, '') &&
    (ours.match(number) ?? []).every((part, index) => {
      const excel = Number(parts[index]);

      return Math.abs(Number(part) - excel) <= 4e-14 * excel + 4e-16;
    })
  );
}

function isSame(ours: string, expected: string, tolerance: number): boolean {
  if (ours === expected) return true;

  if (expected === '#VALUE!') return CALCULATION_ERRORS.includes(ours);

  const [left, right] = [Number(ours), Number(expected)];

  return left === right || Math.abs((left - right) / right) < tolerance;
}

/** How the results of `section` are compared with those of Excel. */
function comparisonOf(section: ExcelSection): (ours: string, expected: string) => boolean {
  const tolerance = toleranceOf(section);
  const isComplex = COMPLEX_SECTIONS.has(section.name);

  return (ours, expected) =>
    isSame(ours, expected, tolerance) || (isComplex && isSameComplex(ours, expected));
}

/** The cells of `entry` in which `valueAt` gives something else than `expected`. */
function differences(
  entry: ExcelCase,
  expected: string[][],
  isEqual: ReturnType<typeof comparisonOf>,
  valueAt: (row: number, column: number) => string,
): string[] {
  return expected.flatMap((values, row) =>
    values.flatMap((value, column) => {
      const ours = valueAt(row, column);

      return isEqual(ours, value)
        ? []
        : [
            `${entry.source}: ${entry.mode} ${entry.formula} at ${row},${column} | expected ${value} | ${ours}`,
          ];
    }),
  );
}

/** Files whose ordinary formulas depend on the cell that holds them. */
const ABOUT_CELLS = /^(names_semantics|reference|reference_info|spill_operators)\.tsv/;

/**
 * Whether Excel gives the same for `entry` in the cell A1, for which
 * `evaluateFormula` calculates, and in the cell of the measurement. In an
 * ordinary formula the row and the column select one cell of a range.
 */
function isMeasuredForText({ source, mode, formula }: ExcelCase): boolean {
  const code = formula.replaceAll(/"[^"]*"/g, '');

  if (mode === 't' || ABOUT_CELLS.test(source) || /(ROW|COLUMN)\(\)/.test(code)) return false;

  // The text of another formula of the section, which stands only in its workbook.
  if (formula.startsWith('_xlfn.FORMULATEXT(C!')) return false;

  // Ranges in the sections about texts of formulas that no colon shows.
  if (source.startsWith('dynamic_array.tsv') && /\b(INDIRECT|OFFSET|Rng)\b/.test(code)) {
    return mode === 'a';
  }

  return mode === 'a' || !code.includes(':');
}

/** Every element that the formula of `entry` gives, or null for an error that is thrown. */
function evaluated(workbook: Workbook, { mode, formula }: ExcelCase): CellValue[][] | null {
  try {
    return mode === 'a'
      ? workbook.evaluateFormulaArray('C', formula)
      : [[workbook.evaluateFormula('C', formula)]];
  } catch {
    return null;
  }
}

const SECTIONS = excelSections().map((section) => [section.name, section] as const);

/**
 * The section whose formulas give something else in one cell than over several.
 * `evaluateFormulaArray` gives what Excel shows in a range of the size of the result.
 */
const DEPENDS_ON_SIZE = 'multi_cell_arrays.tsv index_numbers';

describe.each(SECTIONS)('%s', { timeout: 60_000 }, (name, section) => {
  const isEqual = comparisonOf(section);

  it('gives the results of Excel in cells', () => {
    const { workbook, places } = openWithCases(section, section.cases);

    workbook.calculateAll();

    const different = [...places].flatMap(([entry, place]) => {
      const stored = entry.expected.map((row) => row.map(() => STORED));

      return differences(entry, entry.isKept ? stored : entry.expected, isEqual, (row, column) =>
        written(workbook.getCellValue(place.sheet, memberCell(place, row, column))),
      );
    });

    expect(different).toEqual([]);
  });

  it('gives them for the text of a formula', () => {
    const { workbook } = openWithCases(section, []);

    const different = section.cases.filter(isMeasuredForText).flatMap((entry) => {
      const rows = evaluated(workbook, entry);

      // What SheetKit does not calculate throws, except for unknown names.
      if (rows === null) return entry.isKept ? [] : [`${entry.source}: ${entry.formula} throws`];

      if (entry.isKept && entry.height * entry.width > 1) return [];

      const isOneElement = rows.length === 1 && rows[0]?.length === 1;

      if (name === DEPENDS_ON_SIZE && isOneElement && entry.height * entry.width > 1) return [];

      // An error and its code as a text are the same here.
      const expected = entry.expected.map((row) => row.map((text) => text.replace(/^'(?=#)/, '')));

      return differences(entry, expected, isEqual, (down, right) => {
        const row = rows[rows.length === 1 ? 0 : down];
        const value = row?.[row.length === 1 ? 0 : right];

        return value === undefined ? '#N/A' : written(value);
      });
    });

    expect(different).toEqual([]);
  });
});

it('reads every kind of formula', () => {
  const cases = SECTIONS.flatMap(([, section]) => section.cases);

  expect(cases.length).toBeGreaterThan(65_000);
  expect(cases.filter(({ mode }) => mode === 'a').length).toBeGreaterThan(10_000);
  expect(cases.filter(({ mode }) => mode === 't').length).toBeGreaterThan(1_000);
  expect(cases.filter(isMeasuredForText).length).toBeGreaterThan(30_000);
});
