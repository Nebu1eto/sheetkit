import { readFile } from 'node:fs/promises';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip } from '../helpers/zip.js';

/** The `autoFilter` elements of the first worksheet of a package. */
function autoFiltersOf(buffer: Buffer): string[] {
  const xml = entryText(readZip(buffer), 'xl/worksheets/sheet1.xml');

  return [...xml.matchAll(/<autoFilter\b[^>]*>/g)].map((match) => match[0]);
}

describe('Auto-filter', () => {
  const out = tmpFile('test-autofilter.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and remove auto filter', () => {
    const wb = new Workbook();
    wb.setAutoFilter('Sheet1', 'A1:C10');
    expect(autoFiltersOf(wb.writeBufferSync())).toEqual(['<autoFilter ref="A1:C10"/>']);

    const reopened = Workbook.openBufferSync(wb.writeBufferSync());

    for (const book of [wb, reopened]) {
      book.removeAutoFilter('Sheet1');
      expect(autoFiltersOf(book.writeBufferSync())).toEqual([]);
    }
  });

  it('should set auto filter and save', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Age');
    wb.setAutoFilter('Sheet1', 'A1:B1');
    await wb.save(out);
    expect(autoFiltersOf(await readFile(out))).toEqual(['<autoFilter ref="A1:B1"/>']);
  });
});
