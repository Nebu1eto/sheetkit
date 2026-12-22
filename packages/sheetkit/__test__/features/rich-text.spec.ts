import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { captureError } from '../helpers/errors.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip } from '../helpers/zip.js';

describe('Rich Text', () => {
  const out = tmpFile('test-rich-text.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get rich text', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Bold', bold: true }, { text: 'Normal' }]);

    const runs = wb.getCellRichText('Sheet1', 'A1');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(2);
    expect(runs?.[0].text).toBe('Bold');
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[1].text).toBe('Normal');
    expect(runs?.[1].bold).toBeUndefined();
  });

  it('should return null for non-rich-text cells', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'plain');
    const runs = wb.getCellRichText('Sheet1', 'A1');
    expect(runs).toBeNull();
  });

  it('should preserve font and color formatting', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'B2', [
      {
        text: 'Styled',
        font: 'Arial',
        size: 14,
        bold: true,
        italic: true,
        color: '#FF0000',
      },
    ]);

    const runs = wb.getCellRichText('Sheet1', 'B2');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(1);
    expect(runs?.[0].font).toBe('Arial');
    expect(runs?.[0].size).toBe(14);
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[0].italic).toBe(true);
    expect(runs?.[0].color).toBe('FFFF0000');
  });

  it('should round-trip rich text through save and open', async () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'C3', [
      { text: 'Hello', bold: true, font: 'Arial', size: 14, color: '#FF0000' },
      { text: 'World', italic: true },
    ]);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const runs = wb2.getCellRichText('Sheet1', 'C3');
    expect(runs).not.toBeNull();
    expect(runs).toHaveLength(2);
    expect(runs?.[0].text).toBe('Hello');
    expect(runs?.[0].bold).toBe(true);
    expect(runs?.[0].font).toBe('Arial');
    expect(runs?.[0].size).toBe(14);
    expect(runs?.[0].color).toBe('FFFF0000');
    expect(runs?.[1].text).toBe('World');
    expect(runs?.[1].italic).toBe(true);
  });

  it('should read rich text cell value as concatenated plain text', () => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'Hello' }, { text: 'World' }]);

    const val = wb.getCellValue('Sheet1', 'A1');
    expect(val).toBe('HelloWorld');
  });
});

/** The run colours of the shared strings of a package, in document order. */
function runColorsOf(buffer: Buffer): string[] {
  const xml = entryText(readZip(buffer), 'xl/sharedStrings.xml');

  return [...xml.matchAll(/<color rgb="([^"]*)"/g)].map((match) => match[1]);
}

describe('Rich text colors', () => {
  it.each([
    ['#FF0000', 'FFFF0000'],
    ['ff8000', 'FFFF8000'],
    ['804472C4', '804472C4'],
    ['#804472c4', '804472C4'],
  ])('should save and read back the color %s as %s', (color, stored) => {
    const wb = new Workbook();
    wb.setCellRichText('Sheet1', 'A1', [{ text: 'plain ' }, { text: 'colored', color }]);

    const saved = wb.writeBufferSync();
    expect(runColorsOf(saved)).toEqual([stored]);

    for (const book of [wb, Workbook.openBufferSync(saved)]) {
      expect(book.getCellRichText('Sheet1', 'A1')?.[1].color).toBe(stored);
    }
  });

  it.each(['red', '', '#FFF', 'FFFF00000', 'GG0000'])(
    'should reject the color "%s", name the cell, and change nothing',
    (color) => {
      const wb = new Workbook();
      wb.setCellRichText('Sheet1', 'B7', [{ text: 'old', color: '00FF00' }]);
      const before = wb.writeBufferSync();

      // The valid first run must not be stored either.
      const { message } = captureError(() =>
        wb.setCellRichText('Sheet1', 'B7', [
          { text: 'new', color: '0000FF' },
          { text: 'x', color },
        ]),
      );

      expect(message).toBe(
        `invalid argument: cell B7: invalid colour '${color}': expected RRGGBB or AARRGGBB hex`,
      );
      expect(readZip(wb.writeBufferSync())).toEqual(readZip(before));
      expect(runColorsOf(before)).toEqual(['FF00FF00']);
    },
  );
});
