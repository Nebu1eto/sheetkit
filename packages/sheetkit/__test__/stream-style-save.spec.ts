import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError, captureRejection } from './helpers/errors.js';

/** A workbook with a streamed sheet whose row uses style 1 and whose column A uses `colStyle`. */
function streamedWorkbook(colStyle?: number): Workbook {
  const workbook = new Workbook();
  const writer = workbook.newStreamWriter('Streamed');

  if (colStyle !== undefined) writer.setColStyle(1, colStyle);
  writer.writeRowWithStyle(1, ['styled'], 1);
  workbook.applyStreamWriter(writer);

  return workbook;
}

describe('stream style IDs checked at save', () => {
  let directory: string;

  beforeEach(() => {
    directory = mkdtempSync(join(tmpdir(), 'sheetkit-stream-style-'));
  });

  afterEach(() => {
    rmSync(directory, { recursive: true, force: true });
  });

  it('applies a writer whose style is registered afterwards', () => {
    const workbook = streamedWorkbook();

    expect(workbook.sheetNames).toEqual(['Sheet1', 'Streamed']);
    expect(workbook.addStyle({ font: { bold: true } })).toBe(1);

    const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

    expect(reopened.getCellValue('Streamed', 'A1')).toBe('styled');
    expect(reopened.getCellStyle('Streamed', 'A1')).toBe(1);
  });

  it('refuses every save while the style is missing and leaves the destination unchanged', async () => {
    const workbook = streamedWorkbook();
    const path = join(directory, 'existing.xlsx');
    const original = Buffer.from('existing destination');

    writeFileSync(path, original);

    const syncErrors = [
      captureError(() => workbook.writeBufferSync()),
      captureError(() => workbook.saveSync(path)),
      captureError(() => workbook.saveWithPasswordSync(path, 'secret')),
    ];

    const asyncErrors = [
      await captureRejection(workbook.writeBuffer()),
      await captureRejection(workbook.save(path)),
      await captureRejection(workbook.saveWithPassword(path, 'secret')),
    ];

    for (const error of [...syncErrors, ...asyncErrors]) {
      expect(error.message).toContain('style not found: 1');
    }

    expect(readFileSync(path).equals(original)).toBe(true);

    workbook.addStyle({ font: { bold: true } });
    workbook.saveSync(path);
    expect(Workbook.openSync(path).getCellStyle('Streamed', 'A1')).toBe(1);
  });

  it('reports the largest missing ID across row and column styles', () => {
    const workbook = streamedWorkbook(2);

    expect(() => workbook.writeBufferSync()).toThrow('style not found: 2');
    expect(workbook.addStyle({ font: { bold: true } })).toBe(1);
    expect(() => workbook.writeBufferSync()).toThrow('style not found: 2');
    expect(workbook.addStyle({ font: { italic: true } })).toBe(2);
    expect(workbook.writeBufferSync().length).toBeGreaterThan(0);
  });
});
