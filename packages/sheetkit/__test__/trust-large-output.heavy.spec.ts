import { describe, expect, it } from 'vitest';
import { isResourceLimitError, MAX_CSV_OUTPUT_BYTES, SheetData, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

const HINT =
  '; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted';

const HEAVY_TIMEOUT = 3_600_000;

describe.skipIf(process.env.SHEETKIT_HEAVY_TESTS !== '1')('trusted large outputs (heavy)', () => {
  it(
    'writes CSV above 64 MiB when trusted and fails with the trust hint when untrusted',
    () => {
      // 2,200 rows of one 32,767-character string are about 72 MB of CSV.
      const value = 'x'.repeat(32_767);
      const trusted = new Workbook();
      trusted.setSheetData(
        'Sheet1',
        Array.from({ length: 2_200 }, () => [value]),
      );

      const csv = trusted.toCSV('Sheet1');
      expect(Buffer.byteLength(csv)).toBeGreaterThan(MAX_CSV_OUTPUT_BYTES);

      const untrusted = Workbook.openBufferSync(trusted.writeBufferSync());
      expect(untrusted.trust).toBe('untrusted');
      const error = captureError(() => untrusted.toCSV('Sheet1'));

      expect(isResourceLimitError(error)).toBe(true);

      if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');
      expect(error.limit).toBe(BigInt(MAX_CSV_OUTPUT_BYTES));
      expect(error.message).toBe(`resource limit exceeded during CSV serialization${HINT}`);

      untrusted.setTrust('trusted');
      expect(Buffer.byteLength(untrusted.toCSV('Sheet1'))).toBe(Buffer.byteLength(csv));
    },
    HEAVY_TIMEOUT,
  );

  it(
    'decodes positional rows above 10,000,000 cells without a limit and fails with the hint by default',
    () => {
      // A1 and XFD1..XFD2000 span 32,768,000 positional cells.
      const workbook = new Workbook();
      workbook.setCellValue('Sheet1', 'A1', 0);

      for (let row = 1; row <= 2_000; row++) {
        workbook.setCellValue('Sheet1', `XFD${row}`, row);
      }

      const buffer = workbook.getRowsBufferV2('Sheet1');
      const rows = new SheetData(buffer, { maxPositionalCells: Infinity }).toArray();

      expect(rows).toHaveLength(2_000);
      expect(rows[1_999]?.[16_383]).toBe(2_000);

      const error = captureError(() => new SheetData(buffer).toArray());

      expect(isResourceLimitError(error)).toBe(true);

      if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');
      expect(error.limit).toBe(10_000_000n);
      expect(error.message).toBe(`resource limit exceeded during positional row decoding${HINT}`);
    },
    HEAVY_TIMEOUT,
  );
});
