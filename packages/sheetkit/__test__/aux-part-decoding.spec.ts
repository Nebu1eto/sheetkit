import { crc32, inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';

/** Read every entry of a ZIP archive as name/bytes pairs. */
function readZip(zip: Buffer): Array<[string, Buffer]> {
  let eocd = zip.length - 22;

  while (eocd >= 0 && zip.readUInt32LE(eocd) !== 0x06054b50) {
    eocd -= 1;
  }

  const count = zip.readUInt16LE(eocd + 10);
  let offset = zip.readUInt32LE(eocd + 16);
  const entries: Array<[string, Buffer]> = [];

  for (let index = 0; index < count; index += 1) {
    const method = zip.readUInt16LE(offset + 10);
    const compressedSize = zip.readUInt32LE(offset + 20);
    const nameLength = zip.readUInt16LE(offset + 28);
    const extraLength = zip.readUInt16LE(offset + 30);
    const commentLength = zip.readUInt16LE(offset + 32);
    const localOffset = zip.readUInt32LE(offset + 42);
    const name = zip.toString('utf8', offset + 46, offset + 46 + nameLength);

    const dataStart =
      localOffset + 30 + zip.readUInt16LE(localOffset + 26) + zip.readUInt16LE(localOffset + 28);

    const data = zip.subarray(dataStart, dataStart + compressedSize);
    entries.push([name, method === 8 ? inflateRawSync(data) : Buffer.from(data)]);
    offset += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

/** Write name/bytes pairs as a ZIP archive of stored entries. */
function writeZip(entries: Array<[string, Buffer]>): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;

  for (const [name, data] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt32LE(offset, 42);
    locals.push(local, nameBytes, data);
    centrals.push(central, nameBytes);
    offset += local.length + nameBytes.length + data.length;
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

/** Well-formed UTF-16LE with a byte order mark. */
function utf16le(xml: string): Buffer {
  return Buffer.concat([
    Buffer.from([0xff, 0xfe]),
    Buffer.from(xml.replace('encoding="UTF-8"', 'encoding="UTF-16"'), 'utf16le'),
  ]);
}

function commentsWorkbook(): Buffer {
  const wb = new Workbook();
  wb.addComment('Sheet1', { cell: 'A1', author: 'Alice', text: 'Visible note' });

  return Buffer.from(wb.writeBufferSync());
}

function withPart(zip: Buffer, name: string, rewrite: (xml: string) => Buffer): [Buffer, Buffer] {
  const entries = readZip(zip);
  const entry = entries.find(([entryName]) => entryName === name);
  expect(entry).toBeDefined();
  const replacement = rewrite(entry?.[1].toString('utf8') ?? '');

  return [
    writeZip(
      entries.map(([entryName, data]) => [entryName, entryName === name ? replacement : data]),
    ),
    replacement,
  ];
}

describe('auxiliary part decoding', () => {
  const cases: Array<[string, (xml: string) => Buffer]> = [
    ['UTF-16', utf16le],
    ['undeclared entity', (xml) => Buffer.from(xml.replace('Visible', 'Visible &foo;'), 'utf8')],
  ];

  for (const [label, rewrite] of cases) {
    for (const auxParts of ['deferred', 'eager'] as const) {
      it(`reports and preserves a ${label} comments part (${auxParts})`, () => {
        const [hostile, replacement] = withPart(commentsWorkbook(), 'xl/comments1.xml', rewrite);
        const wb = Workbook.openBufferSync(hostile, { readMode: 'eager', auxParts });
        expect(() => wb.getComments('Sheet1')).toThrow(/xl\/comments1\.xml/);
        expect(() => wb.addComment('Sheet1', { cell: 'B2', author: 'Carol', text: 'new' })).toThrow(
          /xl\/comments1\.xml/,
        );
        const saved = Buffer.from(wb.writeBufferSync());
        const part = readZip(saved).find(([name]) => name === 'xl/comments1.xml');
        expect(part?.[1].equals(replacement)).toBe(true);
      });
    }
  }

  it('still reads a well-formed comments part', () => {
    const wb = Workbook.openBufferSync(commentsWorkbook());
    expect(wb.getComments('Sheet1')).toEqual([
      { cell: 'A1', author: 'Alice', text: 'Visible note' },
    ]);
  });
});
