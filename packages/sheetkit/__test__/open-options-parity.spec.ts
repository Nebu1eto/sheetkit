import { crc32, deflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import {
  isResourceLimitError,
  type OpenOptions,
  type ResourceLimitError,
  Workbook,
} from '../index.js';
import { captureError, captureRejection } from './helpers/errors.js';
import { readZip, type ZipEntry } from './helpers/zip.js';

const MIB = 1024 * 1024;
const GIB = 1024 * MIB;

type ArchiveOption =
  | 'maxEntryDeclaredBytes'
  | 'maxEntryActualBytes'
  | 'maxAggregateDeclaredBytes'
  | 'maxAggregateActualBytes'
  | 'maxCompressionRatio'
  | 'maxRetainedPackageBytes';

/** Each new option with its resource dimension and untrusted ceiling. */
const OPTIONS: ReadonlyArray<[ArchiveOption, string, number]> = [
  ['maxEntryDeclaredBytes', 'entry_declared_bytes', GIB],
  ['maxEntryActualBytes', 'entry_actual_bytes', GIB],
  ['maxAggregateDeclaredBytes', 'aggregate_declared_bytes', 4 * GIB],
  ['maxAggregateActualBytes', 'aggregate_actual_bytes', 4 * GIB],
  ['maxCompressionRatio', 'compression_ratio', 1_000],
  ['maxRetainedPackageBytes', 'retained_bytes', 2 * GIB],
];

/** Writes entries as a deflated ZIP32 archive. */
function writeDeflatedZip(entries: ZipEntry[]): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;

  for (const { name, data } of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const compressed = deflateRawSync(data);
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(compressed.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt32LE(offset, 42);
    locals.push(local, nameBytes, compressed);
    centrals.push(central, nameBytes);
    offset += local.length + nameBytes.length + compressed.length;
  }

  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);

  return Buffer.concat([...locals, directory, end]);
}

function plainPackage(): Buffer {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'value');

  return workbook.writeBufferSync();
}

/**
 * A package with a 9 MiB entry of spaces and one letter per 1,000 bytes,
 * compressed about 270 to 1: above the untrusted default ratio of 100 and
 * below the untrusted ceiling of 1,000.
 */
function compressiblePackage(): Buffer {
  const body = Buffer.alloc(9 * MIB, 0x20);
  let seed = 12_345;

  for (let index = 999; index < body.length; index += 1_000) {
    seed = (seed * 1_103_515_245 + 12_345) >>> 0;
    body[index] = 0x61 + (seed % 26);
  }

  const padding = Buffer.concat([Buffer.from('<padding>'), body, Buffer.from('</padding>')]);

  return writeDeflatedZip([
    ...readZip(plainPackage()),
    { name: 'customXml/padding.xml', data: padding },
  ]);
}

function openError(data: Buffer, options: OpenOptions): ResourceLimitError {
  const error = captureError(() => Workbook.openBufferSync(data, options));

  expect(isResourceLimitError(error), error.message).toBe(true);

  if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');

  return error;
}

describe('open option parity with the Rust OpenOptions limits', () => {
  const data = plainPackage();

  it('accepts each new option up to its untrusted ceiling', () => {
    for (const [name, , ceiling] of OPTIONS) {
      const workbook = Workbook.openBufferSync(data, { [name]: ceiling });

      expect(workbook.getCellValue('Sheet1', 'A1'), name).toBe('value');
    }
  });

  it('rejects NaN, Infinity, fractional, and negative values as arguments', async () => {
    for (const [name] of OPTIONS) {
      for (const value of [Number.NaN, Number.POSITIVE_INFINITY, 0.5, -1]) {
        const message = `${name} must be a finite non-negative safe integer`;
        const error = captureError(() => Workbook.openBufferSync(data, { [name]: value }));

        expect(isResourceLimitError(error), name).toBe(false);
        expect(error.message, name).toContain(message);
        expect(
          (await captureRejection(Workbook.openBuffer(data, { [name]: value }))).message,
        ).toContain(message);
      }
    }
  });

  it('rejects zero and values above the untrusted ceiling with a validation error', () => {
    for (const [name, dimension, ceiling] of OPTIONS) {
      for (const trust of ['untrusted', 'trusted'] as const) {
        const zero = openError(data, { [name]: 0, trust });

        expect(zero.dimension, name).toBe(dimension);
        expect(zero.stage, name).toBe('validate');
        expect(zero.limit, name).toBe(BigInt(ceiling));
        expect(zero.observed, name).toBe(BigInt(ceiling + 1));
      }

      const above = openError(data, { [name]: ceiling + 1 });

      expect(above.dimension, name).toBe(dimension);
      expect(above.stage, name).toBe('validate');
      expect(above.limit, name).toBe(BigInt(ceiling));

      const trusted = Workbook.openBufferSync(data, { [name]: ceiling + 1, trust: 'trusted' });
      expect(trusted.getCellValue('Sheet1', 'A1'), name).toBe('value');
    }
  });

  it('fails a normal open when maxEntryActualBytes is 10', () => {
    const error = openError(data, { maxEntryActualBytes: 10 });

    expect(error.dimension).toBe('entry_actual_bytes');
    expect(error.limit).toBe(10n);
  });

  it('enforces the retained package and aggregate limits', () => {
    expect(openError(data, { maxRetainedPackageBytes: 10 }).dimension).toBe('retained_bytes');
    expect(openError(data, { maxAggregateDeclaredBytes: 10 }).dimension).toBe(
      'aggregate_declared_bytes',
    );
    expect(openError(data, { maxEntryDeclaredBytes: 10 }).dimension).toBe('entry_declared_bytes');
  });

  it('lets maxUnzipSize set both aggregate limits and win', () => {
    const workbook = Workbook.openBufferSync(data, {
      maxAggregateDeclaredBytes: 10,
      maxAggregateActualBytes: 10,
      maxUnzipSize: 64 * MIB,
    });

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('value');

    const error = openError(data, {
      maxAggregateDeclaredBytes: 64 * MIB,
      maxAggregateActualBytes: 64 * MIB,
      maxUnzipSize: 10,
    });

    expect(error.dimension).toBe('aggregate_declared_bytes');
    expect(error.limit).toBe(10n);
  });

  it('applies the compression ratio and lifts its default when trusted', () => {
    const compressible = compressiblePackage();
    const untrusted = openError(compressible, {});

    expect(untrusted.dimension).toBe('compression_ratio');
    expect(untrusted.limit).toBe(100n);
    expect(
      Workbook.openBufferSync(compressible, { maxCompressionRatio: 1_000 }).sheetNames,
    ).toEqual(['Sheet1']);

    expect(Workbook.openBufferSync(compressible, { trust: 'trusted' }).sheetNames).toEqual([
      'Sheet1',
    ]);
    // A value equal to the untrusted default counts as unset under trust.
    expect(
      Workbook.openBufferSync(compressible, { trust: 'trusted', maxCompressionRatio: 100 })
        .sheetNames,
    ).toEqual(['Sheet1']);

    const explicit = openError(compressible, { trust: 'trusted', maxCompressionRatio: 50 });
    expect(explicit.dimension).toBe('compression_ratio');
    expect(explicit.limit).toBe(50n);
  });
});
