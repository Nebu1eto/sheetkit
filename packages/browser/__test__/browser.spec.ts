import { describe, expect, it } from 'vitest';
import * as nodeEntry from '@sheetkit/node';
import * as nodePlatform from '@sheetkit/node/platform.js';
import * as browserEntry from '../dist/index.js';
import * as browserPlatform from '../dist/src/platform.js';

const encoder = new TextEncoder();

const STRINGS = [
  '',
  'plain ASCII',
  'caf\u00e9 \u4f60\u597d \u{1f600}',
  'lone \ud800 high',
  'lone \udc00 low',
  '\ud83d',
];

/** Byte sequences with the `[start, end)` range to decode. */
const BYTE_RANGES: ReadonlyArray<readonly [bytes: number[], start: number, end: number]> = [
  [[], 0, 0],
  [[0x61, 0x62, 0x63], 1, 1],
  [[0xef, 0xbb, 0xbf, 0x41], 0, 4],
  [[...encoder.encode('caf\u00e9 \u{1f600}')], 0, 10],
  [[0xc3, 0x28], 0, 2],
  [[0xe2, 0x82], 0, 2],
  [[0xed, 0xa0, 0x80], 0, 3],
  [[0xf0, 0x9f, 0x98, 0x80, 0xf0, 0x9f], 2, 6],
  [[0xc0, 0xaf, 0xf5, 0x80, 0xff], 0, 5],
  [[0xf4, 0x90, 0x80, 0x80, 0x41], 0, 5],
];

const ASCII = [...encoder.encode('0123456789 short and a longer run of ASCII text')];

function assertionErrorOf(assert: (condition: boolean, message: string) => void): Error {
  try {
    assert(false, 'expected failure');
  } catch (error) {
    if (error instanceof Error) return error;
  }

  throw new Error('assert did not throw an Error');
}

describe('@sheetkit/browser', () => {
  it('exports the value names of @sheetkit/node plus files', () => {
    expect(Object.keys(browserEntry).sort()).toEqual([...Object.keys(nodeEntry), 'files'].sort());
  });

  it('round-trips a workbook and returns plain Uint8Array bytes', () => {
    const workbook = new browserEntry.Workbook();

    workbook.setCellValue('Sheet1', 'A1', 'caf\u00e9');
    workbook.setCellValue('Sheet1', 'B1', 42);

    const bytes = workbook.writeBufferSync();

    expect(bytes.constructor).toBe(Uint8Array);
    expect([...bytes.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04]);

    const reopened = browserEntry.Workbook.openBufferSync(bytes);

    expect(reopened.getRows('Sheet1')).toEqual(
      nodeEntry.Workbook.openBufferSync(Buffer.from(bytes)).getRows('Sheet1'),
    );
    expect(reopened.getCellValue('Sheet1', 'A1')).toBe('caf\u00e9');
  });

  it('agrees with the Node.js platform layer', () => {
    for (const value of STRINGS) {
      expect(browserPlatform.utf8ByteLength(value), value).toBe(nodePlatform.utf8ByteLength(value));
    }

    for (const [values, start, end] of BYTE_RANGES) {
      const bytes = Uint8Array.from(values);
      const nodeBytes = Buffer.from(values);
      const label = `${values.join(',')} [${start}, ${end})`;

      expect(browserPlatform.utf8Slice(bytes, start, end), label).toBe(
        nodePlatform.utf8Slice(nodeBytes, start, end),
      );
      expect(browserPlatform.isValidUtf8(bytes), label).toBe(nodePlatform.isValidUtf8(bytes));
    }

    for (const [start, end] of [
      [0, 0],
      [3, 3],
      [0, 10],
      [0, ASCII.length],
      [5, ASCII.length],
    ]) {
      expect(browserPlatform.asciiSlice(Uint8Array.from(ASCII), start, end)).toBe(
        nodePlatform.asciiSlice(Buffer.from(ASCII), start, end),
      );
    }

    const browserError = assertionErrorOf(browserPlatform.assert);
    const nodeError = assertionErrorOf(nodePlatform.assert);

    expect({ ...browserError, name: browserError.name, message: browserError.message }).toEqual(
      expect.objectContaining({
        code: 'ERR_ASSERTION',
        name: nodeError.name,
        message: nodeError.message,
      }),
    );
  });
});
