import { describe, expect, it } from 'vitest';
import { type ReadMode, Workbook } from '../index.js';
import { editEntry, readZip, writeZip, type ZipEntry } from './helpers/zip.js';

const READ_MODES: ReadMode[] = ['lazy', 'eager', 'stream'];

/** Canonical fixed part names and the case variants this spec stores them under. */
const VARIANTS: [string, string][] = [
  ['xl/sharedStrings.xml', 'xl/SharedStrings.xml'],
  ['xl/styles.xml', 'xl/Styles.xml'],
  ['xl/workbook.xml', 'xl/Workbook.xml'],
  ['xl/_rels/workbook.xml.rels', 'xl/_rels/Workbook.xml.rels'],
  ['docProps/core.xml', 'docProps/Core.xml'],
  ['[Content_Types].xml', '[content_types].xml'],
];

/** Replace every `[from, to]` pair in the text of entry `name`. */
function replaceAll(entries: ZipEntry[], name: string, pairs: [string, string][]): ZipEntry[] {
  return editEntry(entries, name, (text) =>
    pairs.reduce((edited, [from, to]) => edited.replace(from, to), text),
  );
}

/**
 * A workbook with a shared string, a bold cell, a title, and a second sheet,
 * whose fixed parts are stored under case variants that the content types
 * and relationships also name, as a consistent producer would.
 */
function caseVariantPackage(): Buffer {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'shared');
  workbook.setCellStyle('Sheet1', 'A1', workbook.addStyle({ font: { bold: true } }));
  workbook.newSheet('Second');
  workbook.setCellValue('Second', 'B2', 'other');
  workbook.setDocProps({ title: 'Case title' });

  let entries = readZip(workbook.writeBufferSync());

  entries = replaceAll(entries, '[Content_Types].xml', [
    ['/xl/workbook.xml"', '/xl/Workbook.xml"'],
    ['/xl/styles.xml"', '/xl/Styles.xml"'],
    ['/xl/sharedStrings.xml"', '/xl/SharedStrings.xml"'],
    ['/docProps/core.xml"', '/docProps/Core.xml"'],
  ]);
  entries = replaceAll(entries, '_rels/.rels', [
    ['Target="xl/workbook.xml"', 'Target="xl/Workbook.xml"'],
    ['Target="docProps/core.xml"', 'Target="docProps/Core.xml"'],
  ]);
  entries = replaceAll(entries, 'xl/_rels/workbook.xml.rels', [
    ['Target="styles.xml"', 'Target="Styles.xml"'],
    ['Target="sharedStrings.xml"', 'Target="SharedStrings.xml"'],
  ]);

  return writeZip(
    entries.map((entry) => ({
      name: VARIANTS.find(([canonical]) => canonical === entry.name)?.[1] ?? entry.name,
      data: entry.data,
    })),
  );
}

function expectValues(workbook: Workbook, context: string): void {
  expect(workbook.sheetNames, context).toEqual(['Sheet1', 'Second']);
  expect(workbook.getCellValue('Sheet1', 'A1'), context).toBe('shared');
  expect(workbook.getCellValue('Second', 'B2'), context).toBe('other');
  expect(workbook.getDocProps().title, context).toBe('Case title');

  // The stylesheet was read: the bold format of A1 is found, not added.
  const style = workbook.getCellStyle('Sheet1', 'A1');

  expect(style, context).not.toBe(0);
  expect(workbook.addStyle({ font: { bold: true } }), context).toBe(style);
}

describe('fixed parts stored under another case', () => {
  it('stores every fixed part only under its variant name', () => {
    const names = readZip(caseVariantPackage()).map((entry) => entry.name);

    for (const [canonical, variant] of VARIANTS) {
      expect(names).not.toContain(canonical);
      expect(names).toContain(variant);
    }
  });

  it.each(READ_MODES)('opens and reads every fixed part in %s mode', (readMode) => {
    expectValues(Workbook.openBufferSync(caseVariantPackage(), { readMode }), readMode);
  });

  it.each(READ_MODES)(
    'saves each fixed part once under its canonical name in %s mode',
    (readMode) => {
      const workbook = Workbook.openBufferSync(caseVariantPackage(), { readMode });
      const saved = workbook.writeBufferSync();
      const names = readZip(saved).map((entry) => entry.name);
      const folded = names.map((name) => name.toLowerCase());

      expect(new Set(folded).size).toBe(names.length);

      for (const [canonical] of VARIANTS) {
        expect(names.filter((name) => name === canonical)).toHaveLength(1);
      }

      expectValues(Workbook.openBufferSync(saved), readMode);
    },
  );

  it('still rejects two entries that differ only by case', () => {
    const entries = readZip(new Workbook().writeBufferSync());
    const styles = entries.find((entry) => entry.name === 'xl/styles.xml');

    expect(styles).toBeDefined();

    const data = writeZip([
      ...entries,
      { name: 'xl/Styles.xml', data: styles?.data ?? Buffer.alloc(0) },
    ]);

    expect(() => Workbook.openBufferSync(data)).toThrow(/case/i);
  });
});
