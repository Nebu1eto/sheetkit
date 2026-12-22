import assert from 'node:assert';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { isDateValue } from '../helpers/dates.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Stream writer', () => {
  const out = tmpFile('test-stream.xlsx');
  afterEach(async () => cleanup(out));

  it('should create and use stream writer', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Stream1');
    expect(sw.sheetName).toBe('Stream1');
    sw.setColWidth(1, 20);
    sw.writeRow(1, ['Hello', 42, true, null]);
    sw.writeRow(2, ['World', 99, false, null]);
    const idx = wb.applyStreamWriter(sw);
    expect(idx).toBeGreaterThanOrEqual(0);
    expect(wb.sheetNames).toContain('Stream1');
  });

  it('should roundtrip stream writer data', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Data');
    sw.writeRow(1, ['Name', 'Value']);
    sw.writeRow(2, ['A', 100]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Data');
    expect(wb2.getCellValue('Data', 'A1')).toBe('Name');
    expect(wb2.getCellValue('Data', 'B2')).toBe(100);
  });

  it('should roundtrip streamed date and formula values', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Typed');
    sw.writeRow(1, [
      { type: 'date', serial: 45292 },
      {
        type: 'formula',
        formula: '1+1',
        result: { valueType: 'number', numberValue: 2 },
      },
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const reopened = await Workbook.open(out);
    const date = reopened.getCellValue('Typed', 'A1');
    assert(isDateValue(date));
    expect(date.serial).toBe(45292);

    expect(reopened.getCellValue('Typed', 'B1')).toEqual({
      type: 'formula',
      formula: '1+1',
      result: { valueType: 'number', numberValue: 2 },
    });
  });

  it('should roundtrip freeze panes', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Frozen');
    sw.setFreezePanes('A2');
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRow(2, ['Data1', 'Data2']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Frozen');
    expect(wb2.getCellValue('Frozen', 'A1')).toBe('Header1');
    expect(wb2.getCellValue('Frozen', 'A2')).toBe('Data1');
  });

  it('should roundtrip merge cells', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Merged');
    sw.writeRow(1, ['Title', null, null]);
    sw.addMergeCell('A1:C1');
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Merged');
    expect(wb2.getCellValue('Merged', 'A1')).toBe('Title');
  });

  it('should roundtrip column widths', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Cols');
    sw.setColWidth(1, 25);
    sw.setColWidthRange(2, 3, 15);
    sw.writeRow(1, ['Wide', 'Medium', 'Medium']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Cols');
    expect(wb2.getCellValue('Cols', 'A1')).toBe('Wide');
  });

  it('should support writeRowWithStyle', async () => {
    const wb = new Workbook();
    const bold = wb.addStyle({ font: { bold: true } });
    const sw = wb.newStreamWriter('Styled');
    sw.writeRowWithStyle(1, ['Bold text'], bold);
    sw.writeRow(2, ['Normal text']);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Styled', 'A1')).toBe('Bold text');
    expect(wb2.getCellValue('Styled', 'A2')).toBe('Normal text');
  });

  it('should set column style', () => {
    const wb = new Workbook();
    const style = wb.addStyle({ font: { italic: true } });
    const sw = wb.newStreamWriter('ColStyle');
    sw.setColStyle(1, style);
    sw.writeRow(1, ['data']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColStyle');
  });

  it('should set column visibility', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('ColVis');
    sw.setColVisible(2, false);
    sw.writeRow(1, ['a', 'hidden', 'c']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColVis');
  });

  it('should set column outline level', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('ColOutline');
    sw.setColOutlineLevel(1, 2);
    sw.writeRow(1, ['grouped']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('ColOutline');
  });

  it('should support multiple streamed sheets', async () => {
    const wb = new Workbook();
    const sw1 = wb.newStreamWriter('StreamA');
    sw1.writeRow(1, ['A1']);
    wb.applyStreamWriter(sw1);

    const sw2 = wb.newStreamWriter('StreamB');
    sw2.writeRow(1, ['B1']);
    wb.applyStreamWriter(sw2);

    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('StreamA');
    expect(wb2.sheetNames).toContain('StreamB');
    expect(wb2.getCellValue('StreamA', 'A1')).toBe('A1');
    expect(wb2.getCellValue('StreamB', 'A1')).toBe('B1');
  });

  it('writeRows basic batch', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Batch');
    sw.writeRows(1, [
      ['Name', 'Age'],
      ['Alice', 30],
      ['Bob', 25],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Batch', 'A1')).toBe('Name');
    expect(wb2.getCellValue('Batch', 'B1')).toBe('Age');
    expect(wb2.getCellValue('Batch', 'A2')).toBe('Alice');
    expect(wb2.getCellValue('Batch', 'B2')).toBe(30);
    expect(wb2.getCellValue('Batch', 'A3')).toBe('Bob');
    expect(wb2.getCellValue('Batch', 'B3')).toBe(25);
  });

  it('writeRows mixed with writeRow', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Mixed');
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRows(2, [
      ['Row2A', 'Row2B'],
      ['Row3A', 'Row3B'],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('Mixed', 'A1')).toBe('Header1');
    expect(wb2.getCellValue('Mixed', 'A2')).toBe('Row2A');
    expect(wb2.getCellValue('Mixed', 'B3')).toBe('Row3B');
  });

  it('writeRows empty batch', () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('Empty');
    sw.writeRows(1, []);
    sw.writeRow(1, ['after empty batch']);
    wb.applyStreamWriter(sw);
    expect(wb.sheetNames).toContain('Empty');
  });

  it('writeRows round-trip', async () => {
    const wb = new Workbook();
    const sw = wb.newStreamWriter('RoundTrip');
    sw.writeRows(1, [
      ['text', 42, true, null],
      ['more', 99.5, false, null],
    ]);
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getCellValue('RoundTrip', 'A1')).toBe('text');
    expect(wb2.getCellValue('RoundTrip', 'B1')).toBe(42);
    expect(wb2.getCellValue('RoundTrip', 'C1')).toBe(true);
    expect(wb2.getCellValue('RoundTrip', 'D1')).toBeNull();
    expect(wb2.getCellValue('RoundTrip', 'A2')).toBe('more');
    expect(wb2.getCellValue('RoundTrip', 'B2')).toBe(99.5);
    expect(wb2.getCellValue('RoundTrip', 'C2')).toBe(false);
  });

  it('should support combined features', async () => {
    const wb = new Workbook();
    const style = wb.addStyle({ font: { bold: true } });
    const sw = wb.newStreamWriter('Combined');
    sw.setFreezePanes('B2');
    sw.setColWidth(1, 30);
    sw.setColStyle(2, style);
    sw.writeRow(1, ['Header1', 'Header2']);
    sw.writeRow(2, ['Data1', 'Data2']);
    sw.addMergeCell('A1:B1');
    wb.applyStreamWriter(sw);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Combined');
    expect(wb2.getCellValue('Combined', 'A1')).toBe('Header1');
  });

  it('canonicalizes ranges and rejects overlaps', () => {
    const wb = new Workbook();
    const writer = wb.newStreamWriter('Merged');
    writer.addMergeCell('$b$2:a1');
    writer.addMergeCell('D4:C3');
    expect(() => writer.addMergeCell('B2:C3')).toThrow(/overlaps with existing range/);
    writer.writeRow(1, ['x']);
    wb.applyStreamWriter(writer);

    const reopened = Workbook.openBufferSync(wb.writeBufferSync());
    expect(reopened.getMergeCells('Merged')).toEqual(['A1:B2', 'C3:D4']);
  });
});
