import { describe, expect, it } from 'vitest';
import { formatNumber, Workbook } from '../index.js';

// Number-format codes longer than 4,096 bytes format as General, matching
// the Rust core.
const LONGEST_HONORED_CODE = 4096;

function reopenedWithFormat(value: number, code: string): Workbook {
  const wb = new Workbook();
  const styleId = wb.addStyle({ customNumFmt: code });
  wb.setCellValue('Sheet1', 'A1', value);
  wb.setCellStyle('Sheet1', 'A1', styleId);

  return Workbook.openBufferSync(wb.writeBufferSync());
}

describe('number format length bound', () => {
  it('formats over-long precision and width codes as General', () => {
    const zeros = '0'.repeat(70_000);

    for (const code of [`0.${zeros}`, `ss.${zeros}`, `0E+${zeros}`, `0.${zeros}E+0`]) {
      expect(formatNumber(1.5, code)).toBe('1.5');
    }
  });

  it('still interprets a code at the length bound', () => {
    const code = `0.${'0'.repeat(LONGEST_HONORED_CODE - 2)}`;
    expect(formatNumber(1.5, code)).toHaveLength(LONGEST_HONORED_CODE);
    expect(formatNumber(1.5, `${code}0`)).toBe('1.5');
  });

  it('formats an over-long code from a file as General', () => {
    const wb = reopenedWithFormat(1.5, `0.${'0'.repeat(70_000)}`);
    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('1.5');
  });

  it('formats a comma-heavy code from a file as General', () => {
    const wb = reopenedWithFormat(2, ','.repeat(200_000));
    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('2');
  });

  it('formats a concatenated over-long TEXT code as General', () => {
    const wb = new Workbook();
    const formula = 'TEXT(1.5,"0."&REPT("0",32000)&REPT("0",32000)&REPT("0",6000))';
    expect(wb.evaluateFormula('Sheet1', formula)).toBe('1.5');
  });
});
