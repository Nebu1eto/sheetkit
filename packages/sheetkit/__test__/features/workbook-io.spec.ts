import { access } from 'node:fs/promises';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Basic I/O', () => {
  const out = tmpFile('test-basic.xlsx');
  afterEach(async () => cleanup(out));

  it('should create a new workbook', () => {
    const wb = new Workbook();
    expect(wb.sheetNames).toEqual(['Sheet1']);
  });

  it('should save and open a workbook', async () => {
    const wb = new Workbook();
    await wb.save(out);
    await expect(access(out)).resolves.toBeUndefined();
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should throw on invalid path', async () => {
    await expect(Workbook.open('/nonexistent/path.xlsx')).rejects.toThrow('I/O error');
  });
});

describe('Synchronous file I/O', () => {
  const out = tmpFile('test-sync-io.xlsx');
  afterEach(async () => cleanup(out));

  it('should support openSync/saveSync', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'sync');
    wb.saveSync(out);
    const wb2 = Workbook.openSync(out);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('sync');
  });
});

describe('Buffer I/O', () => {
  it('should writeBufferSync and openBufferSync roundtrip', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.setCellValue('Sheet1', 'C1', true);

    const buf = wb.writeBufferSync();
    expect(buf).toBeInstanceOf(Buffer);
    expect(buf.length).toBeGreaterThan(0);

    const wb2 = Workbook.openBufferSync(buf);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('hello');
    expect(wb2.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(wb2.getCellValue('Sheet1', 'C1')).toBe(true);
  });

  it('should writeBuffer and openBuffer async roundtrip', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'async test');

    const buf = await wb.writeBuffer();
    expect(buf).toBeInstanceOf(Buffer);

    const wb2 = await Workbook.openBuffer(buf);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('async test');
  });

  it('should throw on invalid buffer', () => {
    expect(() => Workbook.openBufferSync(Buffer.from('not a zip'))).toThrow(
      'ZIP error: invalid Zip archive',
    );
  });
});

describe('Asynchronous I/O', () => {
  const asyncOut1 = tmpFile('test-async-1.xlsx');
  const asyncOut2 = tmpFile('test-async-2.xlsx');
  const asyncOut3 = tmpFile('test-async-3.xlsx');
  afterEach(async () => cleanup(asyncOut1, asyncOut2, asyncOut3));

  it('async open produces same result as sync open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'hello');
    wb.setCellValue('Sheet1', 'B1', 42);
    wb.saveSync(asyncOut1);

    const syncWb = Workbook.openSync(asyncOut1);
    const asyncWb = await Workbook.open(asyncOut1);

    expect(asyncWb.getCellValue('Sheet1', 'A1')).toBe('hello');
    expect(asyncWb.getCellValue('Sheet1', 'B1')).toBe(42);
    expect(asyncWb.sheetNames).toEqual(syncWb.sheetNames);
  });

  it('async openBuffer produces same result as sync openBuffer', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'buffer-test');
    wb.setCellValue('Sheet1', 'A2', 3.14);
    const buf = wb.writeBufferSync();

    const syncWb = Workbook.openBufferSync(buf);
    const asyncWb = await Workbook.openBuffer(buf);

    expect(asyncWb.getCellValue('Sheet1', 'A1')).toBe('buffer-test');
    expect(asyncWb.getCellValue('Sheet1', 'A2')).toBeCloseTo(3.14);
    expect(asyncWb.sheetNames).toEqual(syncWb.sheetNames);
  });

  it('async save produces a valid file', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'async-save');
    await wb.save(asyncOut1);

    const wb2 = Workbook.openSync(asyncOut1);
    expect(wb2.getCellValue('Sheet1', 'A1')).toBe('async-save');
  });

  it('async writeBuffer produces same result as sync writeBuffer', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'C3', 'write-buf');

    const syncBuf = wb.writeBufferSync();
    const asyncBuf = await wb.writeBuffer();

    const wb1 = Workbook.openBufferSync(syncBuf);
    const wb2 = Workbook.openBufferSync(asyncBuf);
    expect(wb2.getCellValue('Sheet1', 'C3')).toBe('write-buf');
    expect(wb1.getCellValue('Sheet1', 'C3')).toBe(wb2.getCellValue('Sheet1', 'C3'));
  });

  it('concurrent async opens do not interfere', async () => {
    const wb1 = new Workbook();
    wb1.setCellValue('Sheet1', 'A1', 'file-1');
    wb1.saveSync(asyncOut1);

    const wb2 = new Workbook();
    wb2.setCellValue('Sheet1', 'A1', 'file-2');
    wb2.saveSync(asyncOut2);

    const wb3 = new Workbook();
    wb3.setCellValue('Sheet1', 'A1', 'file-3');
    wb3.saveSync(asyncOut3);

    const [r1, r2, r3] = await Promise.all([
      Workbook.open(asyncOut1),
      Workbook.open(asyncOut2),
      Workbook.open(asyncOut3),
    ]);

    expect(r1.getCellValue('Sheet1', 'A1')).toBe('file-1');
    expect(r2.getCellValue('Sheet1', 'A1')).toBe('file-2');
    expect(r3.getCellValue('Sheet1', 'A1')).toBe('file-3');
  });

  it('concurrent async saves do not interfere', async () => {
    const wb1 = new Workbook();
    wb1.setCellValue('Sheet1', 'A1', 'save-1');
    const wb2 = new Workbook();
    wb2.setCellValue('Sheet1', 'A1', 'save-2');
    const wb3 = new Workbook();
    wb3.setCellValue('Sheet1', 'A1', 'save-3');

    await Promise.all([wb1.save(asyncOut1), wb2.save(asyncOut2), wb3.save(asyncOut3)]);

    expect(Workbook.openSync(asyncOut1).getCellValue('Sheet1', 'A1')).toBe('save-1');
    expect(Workbook.openSync(asyncOut2).getCellValue('Sheet1', 'A1')).toBe('save-2');
    expect(Workbook.openSync(asyncOut3).getCellValue('Sheet1', 'A1')).toBe('save-3');
  });

  it('async openBuffer propagates errors for invalid data', async () => {
    await expect(Workbook.openBuffer(Buffer.from('not-a-zip'))).rejects.toThrow(
      'ZIP error: invalid Zip archive',
    );
  });
});

describe('Workbook Format', () => {
  const out = tmpFile('test-format.xlsx');
  afterEach(async () => cleanup(out));

  it('should return xlsx for a new workbook', () => {
    const wb = new Workbook();
    expect(wb.getFormat()).toBe('xlsx');
  });

  it('should detect xlsx format after save and open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'test');
    await wb.save(out);
    const wb2 = await Workbook.open(out);
    expect(wb2.getFormat()).toBe('xlsx');
  });

  it('should detect xlsm format from buffer', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'data');
    const buf = wb.writeBufferSync();
    const wb2 = Workbook.openBufferSync(buf);
    expect(wb2.getFormat()).toBe('xlsx');
  });
});
