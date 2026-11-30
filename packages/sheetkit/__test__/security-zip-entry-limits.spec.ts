import { deflateRawSync, inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { isResourceLimitError, type ReadMode, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

const SHEET_PATH = 'xl/worksheets/sheet1.xml';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function crc32(data: Buffer): number {
  let crc = 0xffffffff;

  for (const byte of data) {
    crc ^= byte;

    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }

  return (crc ^ 0xffffffff) >>> 0;
}

interface CentralRecord {
  name: string;
  method: number;
  crc: number;
  compressed: number;
  uncompressed: number;
  offset: number;
  extra?: Buffer;
}

/** Hand-built ZIP archive with explicit local and central records. */
class RawZip {
  private readonly locals: Buffer[] = [];
  private readonly centrals: Buffer[] = [];
  private size = 0;

  /** Append a local header and payload; returns the header offset. */
  local(name: string, method: number, crc: number, payload: Buffer, uncompressed: number): number {
    const nameBytes = Buffer.from(name, 'utf8');
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(20, 4);
    header.writeUInt16LE(method, 8);
    header.writeUInt32LE(crc, 14);
    header.writeUInt32LE(payload.length, 18);
    header.writeUInt32LE(uncompressed, 22);
    header.writeUInt16LE(nameBytes.length, 26);
    const offset = this.size;
    this.locals.push(header, nameBytes, payload);
    this.size += header.length + nameBytes.length + payload.length;

    return offset;
  }

  central(record: CentralRecord): void {
    const nameBytes = Buffer.from(record.name, 'utf8');
    const extra = record.extra ?? Buffer.alloc(0);
    const header = Buffer.alloc(46);
    header.writeUInt32LE(0x02014b50, 0);
    header.writeUInt16LE(20, 4);
    header.writeUInt16LE(20, 6);
    header.writeUInt16LE(record.method, 10);
    header.writeUInt32LE(record.crc, 16);
    header.writeUInt32LE(record.compressed, 20);
    header.writeUInt32LE(record.uncompressed, 24);
    header.writeUInt16LE(nameBytes.length, 28);
    header.writeUInt16LE(extra.length, 30);
    header.writeUInt32LE(record.offset, 42);
    this.centrals.push(Buffer.concat([header, nameBytes, extra]));
  }

  stored(name: string, data: Buffer): void {
    const crc = crc32(data);
    const offset = this.local(name, 0, crc, data, data.length);
    this.central({
      name,
      method: 0,
      crc,
      compressed: data.length,
      uncompressed: data.length,
      offset,
    });
  }

  finish(): Buffer {
    const central = Buffer.concat(this.centrals);
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(this.centrals.length, 8);
    eocd.writeUInt16LE(this.centrals.length, 10);
    eocd.writeUInt32LE(central.length, 12);
    eocd.writeUInt32LE(this.size, 16);

    return Buffer.concat([...this.locals, central, eocd]);
  }
}

/** Read every entry of a SheetKit-written archive. */
function readZip(source: Buffer): [string, Buffer][] {
  const eocd = source.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  const count = source.readUInt16LE(eocd + 10);
  let cursor = source.readUInt32LE(eocd + 16);
  const entries: [string, Buffer][] = [];

  for (let index = 0; index < count; index += 1) {
    const method = source.readUInt16LE(cursor + 10);
    const compressedSize = source.readUInt32LE(cursor + 20);
    const nameLength = source.readUInt16LE(cursor + 28);
    const extraLength = source.readUInt16LE(cursor + 30);
    const commentLength = source.readUInt16LE(cursor + 32);
    const localOffset = source.readUInt32LE(cursor + 42);
    const name = source.toString('utf8', cursor + 46, cursor + 46 + nameLength);

    const dataStart =
      localOffset +
      30 +
      source.readUInt16LE(localOffset + 26) +
      source.readUInt16LE(localOffset + 28);

    const raw = source.subarray(dataStart, dataStart + compressedSize);
    entries.push([name, method === 8 ? inflateRawSync(raw) : Buffer.from(raw)]);
    cursor += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

/** Base workbook rebuilt with stored entries, without its worksheet. */
function packageWithoutSheet(): RawZip {
  const base = new Workbook();
  base.setCellValue('Sheet1', 'A1', 'visible');
  const zip = new RawZip();

  for (const [name, data] of readZip(base.writeBufferSync())) {
    if (name !== SHEET_PATH) zip.stored(name, data);
  }

  return zip;
}

function sheetXml(text: string, padding = 0): Buffer {
  return Buffer.from(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${MAIN_NS}"><sheetData>` +
      `${' '.repeat(padding)}<row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row>` +
      '</sheetData></worksheet>',
    'utf8',
  );
}

const MODES: ReadMode[] = ['eager', 'lazy'];

describe('ZIP entry bounds', () => {
  it('ignores ZIP64 values whose 32-bit fields are not sentinels', () => {
    const shown = sheetXml('shown to every reader');
    const hidden = sheetXml('hidden payload');
    const zip = packageWithoutSheet();
    const crc = crc32(shown);
    const shownOffset = zip.local(SHEET_PATH, 0, crc, shown, shown.length);
    const hiddenOffset = zip.local(SHEET_PATH, 0, crc, hidden, hidden.length);
    const extra = Buffer.alloc(28);
    extra.writeUInt16LE(1, 0);
    extra.writeUInt16LE(24, 2);
    extra.writeBigUInt64LE(BigInt(hidden.length), 4);
    extra.writeBigUInt64LE(BigInt(hidden.length), 12);
    extra.writeBigUInt64LE(BigInt(hiddenOffset), 20);
    zip.central({
      name: SHEET_PATH,
      method: 0,
      crc,
      compressed: shown.length,
      uncompressed: shown.length,
      offset: shownOffset,
      extra,
    });
    const data = zip.finish();

    for (const readMode of MODES) {
      const workbook = Workbook.openBufferSync(data, { readMode });
      expect(workbook.getCellValue('Sheet1', 'A1')).toBe('shown to every reader');
    }
  });

  // Aliases carry names their shared local header does not, so the header
  // consistency check rejects them before the overlap check.
  it('rejects central entries that alias one local entry', () => {
    const zip = packageWithoutSheet();
    zip.stored(SHEET_PATH, sheetXml('visible'));
    const blob = Buffer.alloc(64 * 1024);
    const crc = crc32(blob);
    const offset = zip.local('xl/media/blob0.bin', 0, crc, blob, blob.length);

    for (let index = 0; index < 3; index += 1) {
      zip.central({
        name: `xl/media/blob${index}.bin`,
        method: 0,
        crc,
        compressed: blob.length,
        uncompressed: blob.length,
        offset,
      });
    }

    const data = zip.finish();

    for (const readMode of MODES) {
      const error = captureError(() => Workbook.openBufferSync(data, { readMode }));
      expect(isResourceLimitError(error)).toBe(false);
      expect(error.message).toContain('Local file header does not match');
    }
  });

  it('rejects consistent entries whose data overlaps', () => {
    const outerName = 'xl/media/blob0.bin';
    const innerName = 'xl/media/blob1.bin';
    const blob = Buffer.alloc(64 * 1024);
    const blobCrc = crc32(blob);
    const nested = new RawZip();
    nested.local(innerName, 0, blobCrc, blob, blob.length);
    const nestedArchive = nested.finish();
    const outer = nestedArchive.subarray(0, nestedArchive.length - 22);
    const outerCrc = crc32(outer);

    const zip = packageWithoutSheet();
    zip.stored(SHEET_PATH, sheetXml('visible'));
    const outerOffset = zip.local(outerName, 0, outerCrc, outer, outer.length);
    const innerOffset = outerOffset + 30 + outerName.length;

    const records: [string, number, number, number][] = [
      [outerName, outerCrc, outer.length, outerOffset],
      [innerName, blobCrc, blob.length, innerOffset],
    ];

    for (const [name, crc, size, offset] of records) {
      zip.central({ name, method: 0, crc, compressed: size, uncompressed: size, offset });
    }

    const data = zip.finish();

    for (const readMode of MODES) {
      const error = captureError(() => Workbook.openBufferSync(data, { readMode }));
      expect(isResourceLimitError(error)).toBe(false);
      expect(error.message).toContain('overlap');
    }
  });

  it('rejects a worksheet whose local name differs from its central name', () => {
    const zip = packageWithoutSheet();
    const sheet = sheetXml('visible');
    const crc = crc32(sheet);
    const offset = zip.local('xl/worksheets/hidden.xml', 0, crc, sheet, sheet.length);
    zip.central({
      name: SHEET_PATH,
      method: 0,
      crc,
      compressed: sheet.length,
      uncompressed: sheet.length,
      offset,
    });
    const data = zip.finish();

    for (const readMode of [...MODES, 'stream'] satisfies ReadMode[]) {
      const error = captureError(() => Workbook.openBufferSync(data, { readMode }));
      expect(isResourceLimitError(error)).toBe(false);
      expect(error.message).toContain('Local file header does not match');
    }
  });

  it('stops a lazy read at the declared uncompressed size', () => {
    const sheet = sheetXml('ok', 2 * 1024 * 1024);
    const compressed = deflateRawSync(sheet);
    const zip = packageWithoutSheet();
    const crc = crc32(sheet);
    const offset = zip.local(SHEET_PATH, 8, crc, compressed, 400);
    zip.central({
      name: SHEET_PATH,
      method: 8,
      crc,
      compressed: compressed.length,
      uncompressed: 400,
      offset,
    });
    const workbook = Workbook.openBufferSync(zip.finish(), { readMode: 'lazy' });
    const error = captureError(() => workbook.getRows('Sheet1'));
    expect(isResourceLimitError(error)).toBe(false);
    expect(error.message).toContain('declared size');
  });
});
