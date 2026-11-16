import { describe, expect, it } from 'vitest';
import { isResourceLimitError, type OpenOptions, Workbook } from '../index.js';
import { captureError, captureRejection, captureResourceLimitError } from './helpers/errors.js';

const GIB = 1024 * 1024 * 1024;

/** A saved workbook with enough shared strings and styles to charge the budget. */
function sampleBuffer(): Buffer {
  const workbook = new Workbook();
  workbook.setSheetData(
    'Sheet1',
    Array.from({ length: 50 }, (_, row) => [`name ${row}`, `city ${row}`, row]),
  );
  workbook.addStyle({ font: { bold: true } });

  return workbook.writeBufferSync();
}

/** Smallest maxParsedElementBytes that opens `data` eagerly. */
function exactLimit(data: Buffer): number {
  let limit = 1;

  for (let attempt = 0; attempt < 1_000; attempt += 1) {
    try {
      Workbook.openBufferSync(data, { readMode: 'eager', maxParsedElementBytes: limit });

      return limit;
    } catch (error) {
      if (!isResourceLimitError(error)) throw error;
      limit = Number(error.observed);
    }
  }

  throw new Error('parsed element limit did not converge');
}

describe('maxParsedElementBytes open option', () => {
  it('opens at the exact charged size and fails one byte below', async () => {
    const data = sampleBuffer();
    const exact = exactLimit(data);
    const options: OpenOptions = { readMode: 'eager', maxParsedElementBytes: exact };

    expect(exact).toBeGreaterThan(1);
    expect(Workbook.openBufferSync(data, options).getCellValue('Sheet1', 'A50')).toBe('name 49');
    expect((await Workbook.openBuffer(data, options)).getCellValue('Sheet1', 'B1')).toBe('city 0');

    const below: OpenOptions = { readMode: 'eager', maxParsedElementBytes: exact - 1 };
    const error = captureResourceLimitError(() => Workbook.openBufferSync(data, below));

    expect(error.operation).toBe('workbook_open');
    expect(error.category).toBe('xml');
    expect(error.dimension).toBe('retained_bytes');
    expect(error.stage).toBe('parse');
    expect(error.limit).toBe(BigInt(exact - 1));
    expect(error.observed).toBeGreaterThan(error.limit);

    const asyncError = await captureRejection(Workbook.openBuffer(data, below));

    expect(isResourceLimitError(asyncError) && asyncError.limit).toBe(BigInt(exact - 1));
  });

  it('opens with the default and the 4 GiB ceiling', () => {
    const data = sampleBuffer();

    expect(Workbook.openBufferSync(data).getCellValue('Sheet1', 'A1')).toBe('name 0');
    expect(
      Workbook.openBufferSync(data, { maxParsedElementBytes: 4 * GIB }).getCellValue(
        'Sheet1',
        'A1',
      ),
    ).toBe('name 0');
  });

  it.each([0, 4 * GIB + 1])('rejects %d with a validation limit error', (value) => {
    const error = captureResourceLimitError(() =>
      Workbook.openBufferSync(sampleBuffer(), { maxParsedElementBytes: value }),
    );

    expect(error.category).toBe('xml');
    expect(error.dimension).toBe('retained_bytes');
    expect(error.stage).toBe('validate');
    expect(error.limit).toBe(BigInt(4 * GIB));
  });

  it.each([Number.NaN, Number.POSITIVE_INFINITY, -1, 1.5])('rejects %d as an argument', (value) => {
    const error = captureError(() =>
      Workbook.openBufferSync(sampleBuffer(), { maxParsedElementBytes: value }),
    );

    expect(isResourceLimitError(error)).toBe(false);
    expect(error.message).toContain(
      'maxParsedElementBytes must be a finite non-negative safe integer',
    );
  });
});
