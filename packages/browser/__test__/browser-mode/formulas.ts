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

/** Links of a chain of formula cells that the WebAssembly module evaluates. */
export const CHAIN_WITHIN_CEILING = 100;

/** Links of a chain of formula cells far past the module's recursion ceiling. */
export const CHAIN_PAST_CEILING = 1_000;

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
