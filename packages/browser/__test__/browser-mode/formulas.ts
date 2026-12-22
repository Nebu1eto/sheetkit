/** Formulas at the trusted nesting ceiling of 128, from the core's deepest-accepted test. */
export const DEEPEST_FORMULAS = [
  `${'('.repeat(127)}1${')'.repeat(127)}`,
  `${'-'.repeat(127)}1`,
  `1${'%'.repeat(127)}`,
  `${'SUM('.repeat(127)}1${')'.repeat(127)}`,
  `${'-('.repeat(63)}-1${')'.repeat(63)}`,
  `-${'-ABS('.repeat(63)}1${')'.repeat(63)}`,
];

/** Return `count` ones joined by `+`, a left-nested chain of `count - 1` additions. */
export function additionChain(count: number): string {
  return Array.from({ length: count }, () => '1').join('+');
}

/**
 * Links of a chain of formula cells. Evaluated inside one another they would
 * weigh several times the module's recursion ceiling.
 */
export const CHAIN_LINKS = 1_000;

/**
 * One formula of calls and additions inside one another, which stays below
 * the parser's nesting ceiling of 128 and weighs more than the module's
 * recursion ceiling.
 */
export const FORMULA_PAST_CEILING = `${'1+SUM('.repeat(100)}1${')'.repeat(100)}`;

/**
 * Fill `{column}1` through `{column}{links}` of Sheet1 with formulas that each
 * reference the next row, and put 7 after the last one.
 */
export function referenceChain(
  workbook: {
    setCellFormula(sheet: string, cell: string, formula: string): void;
    setCellValue(sheet: string, cell: string, value: number): void;
  },
  column: string,
  links: number,
): void {
  for (let row = 1; row <= links; row++) {
    workbook.setCellFormula('Sheet1', `${column}${row}`, `${column}${row + 1}`);
  }

  workbook.setCellValue('Sheet1', `${column}${links + 1}`, 7);
}
