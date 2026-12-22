import { spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { Worker } from 'node:worker_threads';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook as NativeWorkbook } from '../binding.js';
import { Workbook } from '../index.js';
import { captureError, captureRejection } from './helpers/errors.js';

const bindingUrl = new URL('../binding.js', import.meta.url).href;

const encrypted = readFileSync(
  new URL(
    '../../../crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/agile-password.xlsx',
    import.meta.url,
  ),
);

const encryptedPassword = 'Password1234_';

/** A small valid workbook with a second sheet and three rows on Sheet1. */
function sampleWorkbook(): Buffer {
  const wb = new Workbook();

  wb.setSheetData('Sheet1', [
    ['public', 1],
    ['row2', 2],
    ['row3', 3],
  ]);
  wb.newSheet('Secret');
  wb.setCellValue('Secret', 'A1', 'secret');

  return wb.writeBufferSync();
}

/** Copy the source bytes into a fresh ArrayBuffer and return it with a Buffer view. */
function ownedCopy(source: Buffer) {
  const store = new ArrayBuffer(source.length);
  const view = Buffer.from(store);

  source.copy(view);

  return { store, view };
}

/** An open-options object whose sheetRows getter detaches the given store. */
function detachingOptions(store: ArrayBuffer) {
  return {
    parseMode: 'full',
    get sheetRows(): undefined {
      structuredClone(store, { transfer: [store] });

      return undefined;
    },
  };
}

const pollutedKeys: string[] = [];

// These tests simulate prototype pollution elsewhere in an application, so
// they write the shared object prototype on purpose and restore it afterwards.
const objectPrototype = Object.getPrototypeOf({});

/** Define an enumerable Object.prototype property; removed after each test. */
function pollute(key: string, value: string | number | string[] | Record<string, string>): void {
  Object.defineProperty(objectPrototype, key, {
    value,
    configurable: true,
    enumerable: true,
    writable: true,
  });
  pollutedKeys.push(key);
}

afterEach(() => {
  for (const key of pollutedKeys.splice(0)) {
    Reflect.deleteProperty(objectPrototype, key);
  }
});

describe('option objects ignore Object.prototype', () => {
  const buf = sampleWorkbook();

  it('does not take open options from the prototype chain', () => {
    pollute('sheetRows', 1);
    pollute('sheets', ['Sheet1']);
    pollute('maxOuterInputBytes', 1);
    const wb = Workbook.openBufferSync(buf);

    expect(wb.getRows('Sheet1')).toHaveLength(3);
    expect(wb.getCellValue('Secret', 'A1')).toBe('secret');
  });

  it('does not take save limits from the prototype chain', () => {
    pollute('outputBytes', 1);

    expect(new Workbook().writeBufferSync({}).length).toBeGreaterThan(1);
  });

  it('does not take a cached formula result from the prototype chain', () => {
    pollute('result', { valueType: 'string', value: 'INJECTED' });
    const wb = new Workbook();

    wb.setCellValue('Sheet1', 'A1', { type: 'formula', formula: 'SUM(1,2)' });
    const reopened = Workbook.openBufferSync(wb.writeBufferSync());

    expect(JSON.stringify(reopened.getCellValue('Sheet1', 'A1'))).not.toContain('INJECTED');
  });

  it('does not take nested style or hyperlink fields from the prototype chain', () => {
    pollute('customNumFmt', '"PAID";"PAID";"PAID"');
    pollute('display', 'Click here');
    const wb = new Workbook();

    wb.setCellValue('Sheet1', 'A1', -5);
    wb.setCellStyle('Sheet1', 'A1', wb.addStyle({ font: { bold: true } }));
    wb.setCellHyperlink('Sheet1', 'B1', { linkType: 'external', target: 'https://example.com' });

    expect(wb.getCellFormattedValue('Sheet1', 'A1')).toBe('-5');
    const link = wb.getCellHyperlink('Sheet1', 'B1');

    expect(link != null && Object.hasOwn(link, 'display')).toBe(false);
  });
});

describe('Buffers are converted after options', () => {
  const buf = sampleWorkbook();

  it('sync native open never parses a buffer an option getter detached', () => {
    const { store, view } = ownedCopy(buf);
    const error = captureError(() => NativeWorkbook.openBufferSync(view, detachingOptions(store)));

    expect(store.byteLength).toBe(0);
    expect(error.message).toMatch(/ZIP error/);
  });

  it('async native open never copies a buffer an option getter detached', async () => {
    const { store, view } = ownedCopy(buf);
    const error = await captureRejection(NativeWorkbook.openBuffer(view, detachingOptions(store)));

    expect(error.message).toMatch(/ZIP error/);
  });

  it('native password opens never read a buffer an option getter detached', async () => {
    for (const open of [
      (data: Buffer, store: ArrayBuffer) =>
        NativeWorkbook.openBufferWithPassword(data, encryptedPassword, detachingOptions(store)),
      async (data: Buffer, store: ArrayBuffer) =>
        NativeWorkbook.openBufferWithPasswordSync(data, encryptedPassword, detachingOptions(store)),
    ]) {
      const { store, view } = ownedCopy(encrypted);
      const error = await captureRejection(open(view, store));

      const empty = await captureRejection(
        NativeWorkbook.openBufferWithPassword(Buffer.alloc(0), encryptedPassword),
      );

      expect(store.byteLength).toBe(0);
      expect(error.message).toBe(empty.message);
    }
  });

  it('public open with a legacy parseMode getter never parses a detached buffer', () => {
    const { store, view } = ownedCopy(buf);
    const error = captureError(() => Workbook.openBufferSync(view, detachingOptions(store)));

    expect(error.message).toMatch(/ZIP error/);
  });

  it('addImage never stores bytes of a buffer a later config getter detached', () => {
    const png = Buffer.alloc(4096, 0x50);

    png.write('\x89PNG\r\n\x1a\n', 0, 'latin1');

    for (const wb of [new NativeWorkbook(), new Workbook()]) {
      const { store, view } = ownedCopy(png);

      const config = {
        data: view,
        get format(): string {
          structuredClone(store, { transfer: [store] });

          return 'png';
        },
        fromCell: 'A1',
        widthPx: 10,
        heightPx: 10,
      };

      let stored = 0;

      try {
        wb.addImage('Sheet1', config);
        stored = wb.getPictures('Sheet1', 'A1')[0]?.data.length ?? 0;
      } catch {
        stored = 0;
      }

      expect(store.byteLength).toBe(0);
      expect(stored).toBe(0);
    }
  });
});

describe('a resizable buffer shrunk by a getter cannot crash the process', () => {
  it.each([
    [
      'openBufferSync',
      'const { store, view } = make(good, 2 * good.length); try { W.openBufferSync(view, { parseMode: "full", get sheetRows() { store.resize(0); return undefined; } }); console.log("opened"); } catch (e) { console.log("threw " + e.message); }',
    ],
    [
      'addImage',
      'const big = Buffer.alloc(8 << 20, 0x50); const { store, view } = make(big, 16 << 20); const w = new W(); try { w.addImage("Sheet1", { data: view, get format() { store.resize(0); return "png"; }, fromCell: "A1", widthPx: 1, heightPx: 1 }); console.log("stored " + w.getPictures("Sheet1", "A1")[0].data.length); } catch (e) { console.log("threw " + e.message); }',
    ],
  ])('%s', (_name, body) => {
    const script = [
      'const { Workbook: W } = await import(' + JSON.stringify(bindingUrl) + ');',
      'const base = new W(); base.setCellValue("Sheet1", "A1", "x"); const good = base.writeBufferSync();',
      'const make = (src, max) => { const store = new ArrayBuffer(src.length, { maxByteLength: max }); const view = Buffer.from(store); src.copy(view); return { store, view }; };',
      body,
    ].join('\n');

    const run = spawnSync(process.execPath, ['--input-type=module', '-e', script], {
      encoding: 'utf8',
      timeout: 60_000,
    });

    expect(run.signal).toBeNull();
    expect(run.status).toBe(0);
    expect(run.stdout).toMatch(/^(threw|stored 0$)/m);
  });
});

describe('setSheetDataBuffer decodes shared memory from a private copy', () => {
  it('accepts a SharedArrayBuffer-backed buffer', () => {
    const src = new Workbook();

    src.setSheetData('Sheet1', [['alpha', 1, true]]);
    const raw = src.getRowsBuffer('Sheet1');
    const view = Buffer.from(new SharedArrayBuffer(raw.length));

    raw.copy(view);
    const wb = new Workbook();

    wb.setSheetDataBuffer('Sheet1', view);

    expect(['A1', 'B1', 'C1'].map((cell) => wb.getCellValue('Sheet1', cell))).toEqual([
      'alpha',
      1,
      true,
    ]);
  });

  it('never accepts invalid UTF-8 while a worker rewrites a string byte', async () => {
    const src = new Workbook();
    const rows: string[][] = [];

    for (let r = 0; r < 500; r += 1) {
      const row: string[] = [];

      for (let c = 0; c < 20; c += 1) {
        row.push((r === 499 && c === 19 ? 'MARKER' : 'r' + r + 'c' + c) + 'a'.repeat(58));
      }

      rows.push(row);
    }

    src.setSheetData('Sheet1', rows);
    const raw = src.getRowsBuffer('Sheet1');
    const shared = new SharedArrayBuffer(raw.length);
    const view = Buffer.from(shared);

    raw.copy(view);
    const offset = view.indexOf('MARKER') + 10;
    const stop = new SharedArrayBuffer(4);

    const worker = new Worker(
      'const { workerData } = require("node:worker_threads");' +
        'const u8 = new Uint8Array(workerData.shared); const stop = new Int32Array(workerData.stop);' +
        'while (Atomics.load(stop, 0) === 0) { u8[workerData.offset] = 0x61; u8[workerData.offset] = 0xff; }',
      { eval: true, workerData: { shared, stop, offset } },
    );

    const values: string[] = [];

    try {
      for (let attempt = 0; attempt < 300; attempt += 1) {
        const wb = new Workbook();

        try {
          wb.setSheetDataBuffer('Sheet1', view);
        } catch {
          continue;
        }

        values.push(String(wb.getCellValue('Sheet1', 'T500')));
      }
    } finally {
      Atomics.store(new Int32Array(stop), 0, 1);
      await worker.terminate();
    }

    expect(values.filter((value) => value.includes('\uFFFD'))).toEqual([]);
  });
});

describe('error messages bound and escape echoed values', () => {
  it('bounds and escapes caller strings in Rust-built messages', () => {
    const wb = new Workbook();
    const longName = captureError(() => wb.newSheet('N'.repeat(1_000_000)));

    expect(longName.message).toBe(
      "invalid sheet name: sheet name '" + 'N'.repeat(64) + "...' exceeds 31 characters",
    );

    const missing = captureError(() => wb.getCellValue('S'.repeat(1_000_000), 'A1'));

    expect(missing.message).toBe("sheet '" + 'S'.repeat(64) + "...' does not exist");

    const control = captureError(() => wb.newSheet('ctl\u0001\u001b[2J'));

    expect(control.message).toContain('ctl\\u{1}\\u{1b}[2J');
    expect(control.message).not.toMatch(/\p{Cc}/u);

    const pattern = captureError(() => wb.addStyle({ fill: { pattern: 'P'.repeat(1_000_000) } }));

    expect(pattern.message.length).toBeLessThan(300);
  });

  it('bounds cell text echoed by errors and keeps it out of formula results', () => {
    const wb = new Workbook();
    const text = 'x'.repeat(30_000);

    wb.setCellValue('Sheet1', 'F1', text);
    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:B2',
      columns: [{ name: 'Region' }, { name: 'Sales' }],
    });

    // A failed conversion is an error value, which does not quote the text.
    expect(wb.evaluateFormula('Sheet1', 'F1*2')).toBe('#VALUE!');

    const error = captureError(() =>
      wb.addSlicer('Sheet1', {
        name: 'Slicer1',
        cell: 'D1',
        tableName: 'Table1',
        columnName: String(wb.getCellValue('Sheet1', 'F1')),
      }),
    );

    expect(error.message).toBe("column '" + 'x'.repeat(64) + "...' not found in table 'Table1'");
  });
});
