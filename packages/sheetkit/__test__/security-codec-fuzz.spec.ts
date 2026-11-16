import { describe, expect, it } from 'vitest';
import {
  decodeParsedRowsIterator,
  decodeRowsBuffer,
  decodeRowsIterator,
  decodeRowsRawBuffer,
  parseRowsBuffer,
} from '../buffer-codec.js';
import { Workbook } from '../index.js';
import { SheetData } from '../sheet-data.js';

/**
 * Deterministic structure-aware fuzzing of the TypeScript row-buffer codec.
 * Seeds come from the native encoders (v1 sparse, v1 dense, v2); mutations
 * target header fields, row-index entries and arbitrary bytes. The scheduled
 * fuzz workflow raises SHEETKIT_FUZZ_ITERATIONS and varies SHEETKIT_FUZZ_SEED.
 */
const ITERATIONS = Number(process.env['SHEETKIT_FUZZ_ITERATIONS'] ?? '1500');
const SEED = Number(process.env['SHEETKIT_FUZZ_SEED'] ?? '1590443607');

const INTERESTING_U32 = [
  0, 1, 2, 0x7f, 0x80, 0xff, 0x100, 0x3fff, 0x4000, 0x4001, 0xffff, 0x10000, 0x100000, 0x100001,
  0x7fffffff, 0x80000000, 0xfffffffe, 0xffffffff,
];

/** mulberry32: a small fixed generator so every run sees the same buffers. */
function generator(seed: number): () => number {
  let state = seed >>> 0;

  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = state;
    value = Math.imul(value ^ (value >>> 15), value | 1);
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61);

    return (value ^ (value >>> 14)) >>> 0;
  };
}

function seedBuffers(): Buffer[] {
  const wb = new Workbook();

  const values: Array<[string, string | number | boolean]> = [
    ['A1', 'plain'],
    ['C1', 'caf\u00e9 \ud55c\uae00 \ud83d\ude00'],
    ['AA2', 1.5],
    ['B3', -0],
    ['D3', Number.MAX_VALUE],
    ['E4', true],
    ['F4', ''],
    ['XFD5', 'last column'],
  ];

  for (const [cell, value] of values) {
    wb.setCellValue('Sheet1', cell, value);
  }

  wb.setCellFormula('Sheet1', 'G2', 'SUM(AA2,D3)');

  return [
    Buffer.from(wb.getRowsBuffer('Sheet1')),
    Buffer.from(wb.getRowsBuffer('Sheet1', { mode: 'dense' })),
    Buffer.from(wb.getRowsBufferV2('Sheet1')),
  ];
}

function mutate(seed: Buffer, next: () => number): Buffer {
  let bytes = Buffer.from(seed);
  const rounds = 1 + (next() % 3);

  for (let round = 0; round < rounds; round += 1) {
    const choice = next() % 8;
    const length = bytes.length;

    if (choice <= 2 && length >= 4) {
      // Header fields and row-index entries sit at small, 2-aligned offsets.
      const limit = choice === 0 ? Math.min(length - 3, 48) : length - 3;
      const offset = choice === 0 ? (next() % Math.ceil(limit / 2)) * 2 : next() % limit;
      bytes.writeUInt32LE(INTERESTING_U32[next() % INTERESTING_U32.length] ?? 0, offset);
    } else if (choice === 3 && length >= 2) {
      bytes.writeUInt16LE(
        INTERESTING_U32[next() % INTERESTING_U32.length] & 0xffff,
        next() % (length - 1),
      );
    } else if (choice === 4 && length > 0) {
      const offset = next() % length;
      bytes[offset] = (bytes[offset] ?? 0) ^ (1 << (next() % 8));
    } else if (choice === 5) {
      bytes = bytes.subarray(0, next() % (length + 1));
    } else if (choice === 6) {
      const extra = Buffer.alloc(1 + (next() % 16));

      for (let index = 0; index < extra.length; index += 1) extra[index] = next() & 0xff;
      bytes = Buffer.concat([bytes, extra]);
    } else if (length > 0) {
      const start = next() % length;
      const end = start + (next() % (length - start + 1));
      bytes = Buffer.concat([
        bytes.subarray(0, start),
        bytes.subarray(start, end),
        bytes.subarray(start),
      ]);
    }
  }

  return bytes;
}

type Attempt<T> = { ok: true; value: T } | { ok: false };

/** Runs one decoder; any error other than an "Invalid buffer" rejection fails. */
function attempt<T>(label: string, run: () => T, failures: string[]): Attempt<T> {
  try {
    return { ok: true, value: run() };
  } catch (error) {
    if (!(error instanceof Error) || !error.message.startsWith('Invalid buffer')) {
      failures.push(label + ': ' + String(error));
    }

    return { ok: false };
  }
}

function exerciseSheetData(buffer: Buffer, failures: string[], label: string): void {
  try {
    const data = new SheetData(buffer);
    const lastRow = Math.min(data.maxRow + 1, data.minRow + 64);
    const lastCol = Math.min(data.minCol + data.colCount, data.minCol + 64);

    for (let row = Math.max(0, data.minRow - 1); row <= lastRow; row += 1) {
      data.getRow(row);

      for (let col = Math.max(0, data.minCol - 1); col <= lastCol; col += 1) {
        data.getCell(row, col);
        data.getCellType(row, col);
      }
    }

    const occupied = [...data.occupiedRows()].length;
    const typed = [...data.typedOccupiedRows()].length;

    const shape = [
      data.toArray().length,
      [...data.rows()].length,
      occupied,
      typed,
      data.columnName(data.minCol).length,
      data.rowSpan,
    ];

    if (occupied !== typed || !shape.every((value) => Number.isFinite(value))) {
      failures.push(label + ' SheetData: inconsistent shape ' + JSON.stringify(shape));
    }
  } catch (error) {
    failures.push(label + ' SheetData: ' + String(error));
  }
}

describe('row-buffer codec structured fuzzing', () => {
  it(
    'rejects malformed buffers only with Invalid buffer errors and decoders agree',
    () => {
      const seeds = seedBuffers();
      const next = generator(SEED);
      const failures: string[] = [];
      let accepted = 0;

      for (let iteration = 0; iteration < ITERATIONS; iteration += 1) {
        const seed = seeds[next() % seeds.length] ?? Buffer.alloc(0);
        const buffer = mutate(seed, next);
        const label = 'iteration ' + String(iteration) + ' buffer ' + buffer.toString('hex');

        const rows = attempt(label + ' decodeRowsBuffer', () => decodeRowsBuffer(buffer), failures);

        const raw = attempt(
          label + ' decodeRowsRawBuffer',
          () => decodeRowsRawBuffer(buffer),
          failures,
        );

        const iterated = attempt(
          label + ' decodeRowsIterator',
          () => [...decodeRowsIterator(buffer)],
          failures,
        );

        const parsed = attempt(
          label + ' parseRowsBuffer',
          () => {
            const validated = parseRowsBuffer(buffer);

            return validated === null ? [] : [...decodeParsedRowsIterator(validated)];
          },
          failures,
        );

        const verdicts = [rows.ok, raw.ok, iterated.ok, parsed.ok];

        if (verdicts.some((ok) => ok !== rows.ok)) {
          failures.push(label + ': decoders disagree on acceptance ' + JSON.stringify(verdicts));
          continue;
        }

        if (!rows.ok || !iterated.ok || !parsed.ok) continue;

        accepted += 1;
        expect(iterated.value).toStrictEqual(rows.value);
        expect(parsed.value).toStrictEqual(rows.value);
        exerciseSheetData(buffer, failures, label);

        if (iteration % 8 === 0) {
          // Native apply and export of an accepted buffer must not throw a
          // non-Error or crash; a typed rejection is allowed.
          const wb = new Workbook();

          try {
            wb.setSheetDataBuffer('Sheet1', buffer);
            wb.toJSON('Sheet1');
            wb.toCSV('Sheet1');
            wb.toHTML('Sheet1');
          } catch (error) {
            if (!(error instanceof Error)) failures.push(label + ' apply: ' + String(error));
          }
        }
      }

      expect(failures).toStrictEqual([]);
      expect(accepted).toBeGreaterThan(0);
    },
    Math.max(30_000, ITERATIONS * 5),
  );
});
