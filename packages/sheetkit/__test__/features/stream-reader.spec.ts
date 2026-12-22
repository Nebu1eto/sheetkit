import assert from 'node:assert';
import { afterEach, describe, expect, it } from 'vitest';
import { SheetStreamReader, Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { MAIN_NS, workbookWithSheetXml } from '../helpers/sheet-xml.js';

describe('SheetStreamReader', () => {
  const out = tmpFile('test-stream-reader.xlsx');
  afterEach(async () => cleanup(out));

  it('should read rows in batches via openSheetReader', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 95.5);
    wb.setCellValue('Sheet1', 'A3', 'Bob');
    wb.setCellValue('Sheet1', 'B3', 87);
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');
    expect(reader).toBeInstanceOf(SheetStreamReader);

    const batch = await reader.next();
    assert(batch != null);
    expect(batch.length).toBe(3);
    expect(batch[0].row).toBe(1);
    expect(batch[0].cells[0].column).toBe('A');
    expect(batch[0].cells[0].value).toBe('Name');
    expect(batch[1].cells[0].value).toBe('Alice');
    expect(batch[1].cells[1].numberValue).toBe(95.5);
    expect(batch[2].cells[0].value).toBe('Bob');

    const batch2 = await reader.next();
    expect(batch2).toBeNull();

    await reader.close();
  });

  it('should read rows with custom batch size', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 10; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1', { batchSize: 3 });

    const batch1 = await reader.next();
    assert(batch1 != null);
    expect(batch1.length).toBe(3);
    expect(batch1[0].cells[0].numberValue).toBe(1);

    const batch2 = await reader.next();
    assert(batch2 != null);
    expect(batch2.length).toBe(3);
    expect(batch2[0].cells[0].numberValue).toBe(4);

    const batch3 = await reader.next();
    assert(batch3 != null);
    expect(batch3.length).toBe(3);
    expect(batch3[0].cells[0].numberValue).toBe(7);

    const batch4 = await reader.next();
    assert(batch4 != null);
    expect(batch4.length).toBe(1);
    expect(batch4[0].cells[0].numberValue).toBe(10);

    const batch5 = await reader.next();
    expect(batch5).toBeNull();

    await reader.close();
  });

  it('should support async iterator protocol', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 5; i++) {
      wb.setCellValue('Sheet1', `A${i}`, `row-${i}`);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1', { batchSize: 2 });

    const allBatches: typeof reader extends AsyncIterable<infer T> ? T[] : never[] = [];

    for await (const batch of reader) {
      allBatches.push(batch);
    }

    expect(allBatches.length).toBe(3);
    expect(allBatches[0].length).toBe(2);
    expect(allBatches[1].length).toBe(2);
    expect(allBatches[2].length).toBe(1);
    expect(allBatches[0][0].cells[0].value).toBe('row-1');
    expect(allBatches[2][0].cells[0].value).toBe('row-5');
  });

  it('should respect sheetRows limit', async () => {
    const wb = new Workbook();

    for (let i = 1; i <= 20; i++) {
      wb.setCellValue('Sheet1', `A${i}`, i);
    }

    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy', sheetRows: 5 });
    const reader = await wb2.openSheetReader('Sheet1');

    const allRows: Array<{ cells: Array<{ numberValue?: number }> }> = [];
    let batch = await reader.next();

    while (batch !== null) {
      allRows.push(...batch);
      batch = await reader.next();
    }

    expect(allRows.length).toBe(5);
    expect(allRows[4].cells[0].numberValue).toBe(5);
    await reader.close();
  });

  it('should handle close semantics correctly', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    await reader.close();

    await expect(reader.next()).rejects.toThrow('already closed');
  });

  it('should throw for non-existent sheet', async () => {
    const wb = new Workbook();
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    await expect(wb2.openSheetReader('NonExistent')).rejects.toThrow(
      "sheet 'NonExistent' does not exist",
    );
  });

  it('should handle empty sheet', async () => {
    const wb = new Workbook();
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    const batch = await reader.next();
    expect(batch).toBeNull();

    await reader.close();
  });

  it('should handle multiple cell types', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'text');
    wb.setCellValue('Sheet1', 'B1', 42.5);
    wb.setCellValue('Sheet1', 'C1', true);
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    const batch = await reader.next();
    expect(batch).not.toBeNull();
    assert(batch != null);
    expect(batch.length).toBe(1);
    const cells = batch[0].cells;
    expect(cells[0].valueType).toBe('string');
    expect(cells[0].value).toBe('text');
    expect(cells[1].valueType).toBe('number');
    expect(cells[1].numberValue).toBe(42.5);
    expect(cells[2].valueType).toBe('boolean');
    expect(cells[2].boolValue).toBe(true);

    await reader.close();
  });

  it('async iterator closes reader automatically on completion', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'data');
    await wb.save(out);

    const wb2 = await Workbook.open(out, { readMode: 'lazy' });
    const reader = await wb2.openSheetReader('Sheet1');

    let consumedRows = 0;

    for await (const batch of reader) {
      consumedRows += batch.length;
    }

    expect(consumedRows).toBe(1);

    // Reader should be closed after iterator completes
    await expect(reader.next()).rejects.toThrow('already closed');
  });
});

const SHEET_PREFIX =
  `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN_NS}"><sheetData>` +
  '<row r="1"><c r="A1"><v>1</v></c></row>';

describe('Truncated worksheet XML', () => {
  it('opens a well-formed control workbook', async () => {
    const wb = Workbook.openBufferSync(
      workbookWithSheetXml(`${SHEET_PREFIX}</sheetData></worksheet>`),
    );

    const reader = await wb.openSheetReader('Sheet1');
    const batch = await reader.next();
    expect(batch?.map((row) => row.row)).toEqual([1]);
    await reader.close();
  });

  it('rejects a truncated worksheet instead of returning partial rows', async () => {
    const data = workbookWithSheetXml(`${SHEET_PREFIX}<row r="2"><c r="A2"><v>2</v>`);

    const readAll = async (): Promise<number> => {
      const wb = Workbook.openBufferSync(data);
      const reader = await wb.openSheetReader('Sheet1');
      let rows = 0;

      for (;;) {
        const batch = await reader.next();

        if (batch === null) break;
        rows += batch.length;
      }

      return rows;
    };

    await expect(readAll()).rejects.toThrow('unexpected end of worksheet XML inside an open cell');
  });
});
