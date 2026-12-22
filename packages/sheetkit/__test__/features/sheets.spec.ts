import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip, type ZipEntry } from '../helpers/zip.js';

describe('Sheet management', () => {
  it('should create a new sheet', () => {
    const wb = new Workbook();
    const idx = wb.newSheet('Sheet2');
    expect(idx).toBe(1);
    expect(wb.sheetNames).toEqual(['Sheet1', 'Sheet2']);
  });

  it('should delete a sheet', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.deleteSheet('Sheet1');
    expect(wb.sheetNames).toEqual(['Sheet2']);
  });

  it('should rename a sheet', () => {
    const wb = new Workbook();
    wb.setSheetName('Sheet1', 'Data');
    expect(wb.sheetNames).toEqual(['Data']);
  });

  it('should copy a sheet', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'original');
    wb.copySheet('Sheet1', 'Copy');
    expect(wb.sheetNames).toContain('Copy');
  });

  it('should get/set active sheet', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setActiveSheet('Sheet2');
    expect(wb.getActiveSheet()).toBe('Sheet2');
  });

  it('should get sheet index', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    expect(wb.getSheetIndex('Sheet1')).toBe(0);
    expect(wb.getSheetIndex('Sheet2')).toBe(1);
    expect(wb.getSheetIndex('NotExist')).toBeNull();
  });
});

describe('Sheet Visibility', () => {
  const out = tmpFile('test-sheet-visibility.xlsx');
  afterEach(async () => cleanup(out));

  it('should default to visible', () => {
    const wb = new Workbook();
    expect(wb.getSheetVisibility('Sheet1')).toBe('visible');
  });

  it('should set and get hidden', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setSheetVisibility('Sheet1', 'hidden');
    expect(wb.getSheetVisibility('Sheet1')).toBe('hidden');
  });

  it('should set and get veryHidden', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.setSheetVisibility('Sheet1', 'veryHidden');
    expect(wb.getSheetVisibility('Sheet1')).toBe('veryHidden');
  });

  it('should not allow hiding the last visible sheet', () => {
    const wb = new Workbook();
    expect(() => wb.setSheetVisibility('Sheet1', 'hidden')).toThrow(
      'cannot hide the last visible sheet',
    );
  });

  it('should roundtrip visibility through save/open', async () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.newSheet('Sheet3');
    wb.setSheetVisibility('Sheet2', 'hidden');
    wb.setSheetVisibility('Sheet3', 'veryHidden');
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getSheetVisibility('Sheet1')).toBe('visible');
    expect(wb2.getSheetVisibility('Sheet2')).toBe('hidden');
    expect(wb2.getSheetVisibility('Sheet3')).toBe('veryHidden');
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getSheetVisibility('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.setSheetVisibility('NoSheet', 'hidden')).toThrow(
      "sheet 'NoSheet' does not exist",
    );
  });

  it('should throw for invalid visibility string', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    expect(() => wb.setSheetVisibility('Sheet1', 'hiddden')).toThrow(/Invalid visibility/);
    expect(() => wb.setSheetVisibility('Sheet1', 'HIDDEN')).toThrow(/Invalid visibility/);
    expect(() => wb.setSheetVisibility('Sheet1', '')).toThrow(/Invalid visibility/);
  });
});

describe('Sheet View Options', () => {
  const out = tmpFile('test-sheet-view.xlsx');
  afterEach(async () => cleanup(out));

  it('should return defaults for a new sheet', () => {
    const wb = new Workbook();
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(true);
    expect(opts.showFormulas).toBe(false);
    expect(opts.showRowColHeaders).toBe(true);
    expect(opts.zoomScale).toBe(100);
    expect(opts.viewMode).toBe('normal');
    expect(opts.topLeftCell).toBeUndefined();
  });

  it('should set and get gridlines off', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { showGridlines: false });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
  });

  it('should set and get zoom scale', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { zoomScale: 150 });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.zoomScale).toBe(150);
  });

  it('should reject invalid zoom scale', () => {
    const wb = new Workbook();
    expect(() => wb.setSheetViewOptions('Sheet1', { zoomScale: 5 })).toThrow(
      'zoom scale 5 is outside the valid range 10-400',
    );
    expect(() => wb.setSheetViewOptions('Sheet1', { zoomScale: 500 })).toThrow(
      'zoom scale 500 is outside the valid range 10-400',
    );
  });

  it('should set and get view mode', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { viewMode: 'pageBreak' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.viewMode).toBe('pageBreakPreview');
  });

  it('should set and get page layout view mode', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { viewMode: 'pageLayout' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.viewMode).toBe('pageLayout');
  });

  it('should set and get show formulas', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { showFormulas: true });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showFormulas).toBe(true);
  });

  it('should set and get top left cell', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', { topLeftCell: 'C5' });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.topLeftCell).toBe('C5');
  });

  it('should set multiple options at once', () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', {
      showGridlines: false,
      zoomScale: 75,
      viewMode: 'pageLayout',
      topLeftCell: 'B10',
    });
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
    expect(opts.zoomScale).toBe(75);
    expect(opts.viewMode).toBe('pageLayout');
    expect(opts.topLeftCell).toBe('B10');
  });

  it('should roundtrip view options through save/open', async () => {
    const wb = new Workbook();
    wb.setSheetViewOptions('Sheet1', {
      showGridlines: false,
      zoomScale: 200,
      viewMode: 'pageBreak',
      showFormulas: true,
      showRowColHeaders: false,
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const opts = wb2.getSheetViewOptions('Sheet1');
    expect(opts.showGridlines).toBe(false);
    expect(opts.zoomScale).toBe(200);
    expect(opts.viewMode).toBe('pageBreakPreview');
    expect(opts.showFormulas).toBe(true);
    expect(opts.showRowColHeaders).toBe(false);
  });

  it('should preserve panes when setting view options', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A3');
    wb.setSheetViewOptions('Sheet1', { zoomScale: 80 });
    expect(wb.getPanes('Sheet1')).toBe('A3');
    const opts = wb.getSheetViewOptions('Sheet1');
    expect(opts.zoomScale).toBe(80);
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getSheetViewOptions('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.setSheetViewOptions('NoSheet', { zoomScale: 100 })).toThrow(
      "sheet 'NoSheet' does not exist",
    );
  });
});

describe('Freeze Panes', () => {
  const out = tmpFile('test-panes.xlsx');
  afterEach(async () => cleanup(out));

  it('should return null when no panes are set', () => {
    const wb = new Workbook();
    expect(wb.getPanes('Sheet1')).toBeNull();
  });

  it('should freeze row 1', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A2');
    expect(wb.getPanes('Sheet1')).toBe('A2');
  });

  it('should freeze column A', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B1');
    expect(wb.getPanes('Sheet1')).toBe('B1');
  });

  it('should freeze row 1 and column A', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B2');
    expect(wb.getPanes('Sheet1')).toBe('B2');
  });

  it('should freeze multiple rows', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A4');
    expect(wb.getPanes('Sheet1')).toBe('A4');
  });

  it('should unset panes', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B2');
    expect(wb.getPanes('Sheet1')).toBe('B2');
    wb.unsetPanes('Sheet1');
    expect(wb.getPanes('Sheet1')).toBeNull();
  });

  it('should throw for A1 cell reference', () => {
    const wb = new Workbook();
    expect(() => wb.setPanes('Sheet1', 'A1')).toThrow('freeze pane at A1 has no effect');
  });

  it('should throw for nonexistent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.setPanes('NoSheet', 'A2')).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should overwrite previous panes', () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'A2');
    wb.setPanes('Sheet1', 'C3');
    expect(wb.getPanes('Sheet1')).toBe('C3');
  });

  it('should roundtrip panes through save/open', async () => {
    const wb = new Workbook();
    wb.setPanes('Sheet1', 'B3');
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.getPanes('Sheet1')).toBe('B3');
  });
});

/** The worksheet parts of a package, in the order of their part names. */
function worksheetParts(entries: ZipEntry[]): string[] {
  return entries
    .filter((entry) => /^xl\/worksheets\/[^/]+\.xml$/.test(entry.name))
    .sort((left, right) => left.name.localeCompare(right.name))
    .map((entry) => entry.data.toString('utf8'));
}

describe.each(['lazy', 'eager', 'stream'] as const)(
  'Sheet management behind a sheetRows limit (%s)',
  (readMode) => {
    const LAST_ROW = 60;
    const NAMES = ['Data', 'Report', 'Plain'];

    /** Three sheets of 60 rows, read up to row 5; Report!B50 names Data. */
    function openLimited(): Workbook {
      const wb = new Workbook();
      wb.setSheetName('Sheet1', 'Data');
      wb.newSheet('Report');
      wb.newSheet('Plain');

      for (const name of NAMES) {
        for (let row = 1; row <= LAST_ROW; row += 1) {
          wb.setCellValue(name, `A${row}`, `${name} ${row}`);
        }
      }

      wb.setCellFormula('Report', 'B50', 'SUM(Data!A1:A9)+1');

      const limited = Workbook.openBufferSync(wb.writeBufferSync(), { readMode, sheetRows: 5 });
      expect(limited.getRows('Plain')).toHaveLength(5);

      return limited;
    }

    /** Checks that `sheet` of a complete workbook has the 60 rows written for `name`. */
    function expectAllRows(wb: Workbook, sheet: string, name: string): void {
      const values = wb.getRows(sheet).map((row) => row.cells[0].value);
      expect(values).toEqual(Array.from({ length: LAST_ROW }, (_, row) => `${name} ${row + 1}`));
    }

    it('should rename a sheet, keep all rows, and update formulas behind the limit', () => {
      const wb = openLimited();
      wb.setSheetName('Data', 'New Data');
      const saved = wb.writeBufferSync();

      const parts = worksheetParts(readZip(saved));
      expect(parts.map((xml) => xml.match(/<row /g)?.length)).toEqual([60, 60, 60]);
      expect(parts.flatMap((xml) => xml.match(/<f>.*?<\/f>/g) ?? [])).toEqual([
        "<f>SUM('New Data'!A1:A9)+1</f>",
      ]);

      const full = Workbook.openBufferSync(saved);
      expect(full.sheetNames).toEqual(['New Data', 'Report', 'Plain']);
      expectAllRows(full, 'New Data', 'Data');
      expectAllRows(full, 'Report', 'Report');
      expectAllRows(full, 'Plain', 'Plain');
    });

    it('should delete a sheet, keep all other rows, and update formulas behind the limit', () => {
      const wb = openLimited();
      wb.deleteSheet('Data');
      const saved = wb.writeBufferSync();

      const parts = worksheetParts(readZip(saved));
      expect(parts.map((xml) => xml.match(/<row /g)?.length)).toEqual([60, 60]);
      expect(parts.flatMap((xml) => xml.match(/<f>.*?<\/f>/g) ?? [])).toEqual([
        '<f>SUM(#REF!)+1</f>',
      ]);

      const full = Workbook.openBufferSync(saved);
      expect(full.sheetNames).toEqual(['Report', 'Plain']);
      expectAllRows(full, 'Report', 'Report');
      expectAllRows(full, 'Plain', 'Plain');
    });
  },
);

describe('Deleting the active sheet', () => {
  /** Visibility of S0, S1 and so on, the active and the deleted sheet, and the next active one. */
  const CASES = [
    ['the next sheet', ['visible', 'visible', 'visible'], 'S1', 'S1', 'S2'],
    [
      'the next visible sheet',
      ['visible', 'visible', 'hidden', 'veryHidden', 'visible'],
      'S1',
      'S1',
      'S4',
    ],
    [
      'the nearest visible sheet before it',
      ['visible', 'visible', 'hidden', 'visible', 'hidden'],
      'S3',
      'S3',
      'S1',
    ],
    ['the same sheet when another one goes', ['visible', 'hidden', 'visible'], 'S2', 'S1', 'S2'],
  ] as const;

  it.each(CASES)('should activate %s', (_name, states, active, deleted, expected) => {
    const source = new Workbook();
    source.setSheetName('Sheet1', 'S0');

    for (const index of states.keys()) {
      if (index > 0) source.newSheet(`S${index}`);
      source.setCellValue(`S${index}`, 'A1', index);
    }

    for (const [index, state] of states.entries()) source.setSheetVisibility(`S${index}`, state);

    source.setActiveSheet(active);

    for (const wb of [source, Workbook.openBufferSync(source.writeBufferSync())]) {
      wb.deleteSheet(deleted);
      expect(wb.getActiveSheet()).toBe(expected);

      const entries = readZip(wb.writeBufferSync());

      const tab = /<workbookView[^>]* activeTab="(\d+)"/.exec(
        entryText(entries, 'xl/workbook.xml'),
      );

      expect(wb.sheetNames[Number(tab?.[1])]).toBe(expected);

      const selected = worksheetParts(entries).filter((xml) =>
        /tabSelected="(?:1|true)"/.test(xml),
      );

      // A1 of each sheet holds its number.
      expect(selected.map((xml) => `S${/<v>(\d+)</.exec(xml)?.[1]}`)).toEqual([expected]);
      const reopened = Workbook.openBufferSync(wb.writeBufferSync());
      expect(reopened.getActiveSheet()).toBe(expected);
    }
  });
});
