import { describe, expect, it } from 'vitest';
import { formatNumber, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';
import { editEntry, entryText, readZip, writeZip } from './helpers/zip.js';

// Number-format codes longer than 4,096 bytes format as General, matching
// the Rust core.
const LONGEST_HONORED_CODE = 4096;

// The code is written into the styles part, because addStyle refuses one that
// Excel cannot read.
function reopenedWithFormat(value: number, code: string): Workbook {
  const wb = new Workbook();
  const styleId = wb.addStyle({ customNumFmt: '0.0000' });
  wb.setCellValue('Sheet1', 'A1', value);
  wb.setCellStyle('Sheet1', 'A1', styleId);

  const entries = editEntry(readZip(wb.writeBufferSync()), 'xl/styles.xml', (xml) => {
    expect(xml).toContain('formatCode="0.0000"');

    return xml.replace('formatCode="0.0000"', `formatCode="${code}"`);
  });

  return Workbook.openBufferSync(writeZip(entries));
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

  it('gives #VALUE! for a concatenated over-long TEXT code, as Excel does', () => {
    const wb = new Workbook();
    const formula = 'TEXT(1.5,"0."&REPT("0",32000)&REPT("0",32000)&REPT("0",6000))';
    expect(wb.evaluateFormula('Sheet1', formula)).toBe('#VALUE!');
  });
});

describe('number format codes that Excel refuses', () => {
  // The Rust test in number_format_rendering.rs expects the same text.
  const refusal =
    "invalid argument: number format code '0;0;0;0@' has a digit or date placeholder in its fourth section, " +
    'which is for text; Excel reports a workbook with such a code as damaged';

  it('cannot be added by a style or a conditional format', () => {
    const wb = new Workbook();
    const style = { customNumFmt: '0;0;0;0@' };
    const rule = { ruleType: 'duplicateValues', format: style };

    for (const error of [
      captureError(() => wb.addStyle(style)),
      captureError(() => wb.setConditionalFormat('Sheet1', 'A1:A3', [rule])),
    ]) {
      expect(error.message).toBe(refusal);
    }

    expect(formatNumber(5, '0;0;0;0@')).toBe('5');
  });

  it('stay as they are in a file', () => {
    const wb = reopenedWithFormat(5, '0;0;0;0@');
    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('5');
    const styles = entryText(readZip(wb.writeBufferSync()), 'xl/styles.xml');
    expect(styles).toContain('formatCode="0;0;0;0@"');
  });
});
