import { describe, expect, it } from 'vitest';
import { type ReadMode, Workbook } from '../index.js';
import { editEntry, entryText, readZip, writeZip, type ZipEntry } from './helpers/zip.js';

const READ_MODES: ReadMode[] = ['lazy', 'eager', 'stream'];

/** A saved workbook with a bold style, rich text, a date, a hidden row and column, and a custom height. */
function sampleEntries(): ZipEntry[] {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'plain');
  workbook.setCellStyle('Sheet1', 'A1', workbook.addStyle({ font: { bold: true } }));
  workbook.setCellRichText('Sheet1', 'A2', [{ text: 'bold', bold: true }, { text: ' tail' }]);
  workbook.setCellValue('Sheet1', 'A3', { type: 'date', serial: 1, iso: null });
  workbook.setCellValue('Sheet1', 'A4', 'hidden row');
  workbook.setRowVisible('Sheet1', 4, false);
  workbook.setColVisible('Sheet1', 'C', false);
  workbook.setRowHeight('Sheet1', 5, 30);

  return readZip(workbook.writeBufferSync());
}

/** Rewrite every boolean the sample writes as `true` into another accepted spelling. */
function respelled(entries: ZipEntry[], customHeight: string): Buffer {
  let edited = editEntry(entries, 'xl/workbook.xml', (xml) =>
    xml.replace('<workbookPr ', '<workbookPr date1904="TRUE" '),
  );

  edited = editEntry(edited, 'xl/worksheets/sheet1.xml', (xml) =>
    xml
      .replace('<row r="4" hidden="true"', '<row r="4" hidden="True"')
      .replace('hidden="true"/></cols>', 'hidden=" 1 "/></cols>')
      .replace('customHeight="true"', `customHeight="${customHeight}"`),
  );
  edited = editEntry(edited, 'xl/styles.xml', (xml) =>
    xml.replace('applyFont="true"', 'applyFont="Yes"'),
  );
  edited = editEntry(edited, 'xl/sharedStrings.xml', (xml) => xml.replace('<b/>', '<b val="t"/>'));

  return writeZip(edited);
}

describe('XML boolean spellings', () => {
  it.each(READ_MODES)('reads True, yes, t, Yes, TRUE, and padded 1 in %s mode', (readMode) => {
    const baseline = Workbook.openBufferSync(writeZip(sampleEntries()), { readMode });
    const workbook = Workbook.openBufferSync(respelled(sampleEntries(), 'yes'), { readMode });

    expect(workbook.getRows('Sheet1').map((row) => row.row)).toEqual([1, 2, 3, 4]);
    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('plain');
    expect(workbook.getCellStyle('Sheet1', 'A1')).toBe(baseline.getCellStyle('Sheet1', 'A1'));
    expect(workbook.getRowVisible('Sheet1', 4)).toBe(false);
    expect(workbook.getColVisible('Sheet1', 'C')).toBe(false);
    expect(workbook.getRowHeight('Sheet1', 5)).toBe(30);
    expect(workbook.getCellRichText('Sheet1', 'A2')?.[0]).toMatchObject({
      text: 'bold',
      bold: true,
    });

    // Edits force the workbook and styles parts to be written again; the
    // canonical spellings show each value was read as true, not dropped.
    workbook.setDefinedName({ name: 'Edited', value: 'Sheet1!$A$1' });
    workbook.addStyle({ font: { italic: true } });

    const saved = readZip(workbook.writeBufferSync());

    expect(entryText(saved, 'xl/workbook.xml')).toContain('date1904="true"');
    expect(entryText(saved, 'xl/styles.xml')).toContain('applyFont="true"');
  });

  it.each(READ_MODES)('still rejects an unknown spelling in %s mode', (readMode) => {
    const data = respelled(sampleEntries(), 'maybe');

    expect(() => {
      Workbook.openBufferSync(data, { readMode }).getRows('Sheet1');
    }).toThrow(/XML|xml/);
  });
});
