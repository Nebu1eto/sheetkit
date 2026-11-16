import { crc32, inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { type AuxParts, type ReadMode, Workbook } from '../index.js';

// Minimal 1x1 PNG.
const PNG = Buffer.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

const COMMENTS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const COMMENTS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';

/** Read every entry of a ZIP archive (stored or deflated) into a map. */
function readZip(buffer: Buffer): Map<string, Buffer> {
  let end = buffer.length - 22;

  while (end >= 0 && buffer.readUInt32LE(end) !== 0x06054b50) {
    end -= 1;
  }

  expect(end).toBeGreaterThanOrEqual(0);
  const count = buffer.readUInt16LE(end + 10);
  let offset = buffer.readUInt32LE(end + 16);
  const entries = new Map<string, Buffer>();

  for (let index = 0; index < count; index += 1) {
    const method = buffer.readUInt16LE(offset + 10);
    const compressedSize = buffer.readUInt32LE(offset + 20);
    const nameLength = buffer.readUInt16LE(offset + 28);
    const extraLength = buffer.readUInt16LE(offset + 30);
    const commentLength = buffer.readUInt16LE(offset + 32);
    const localOffset = buffer.readUInt32LE(offset + 42);
    const name = buffer.toString('utf8', offset + 46, offset + 46 + nameLength);

    const dataStart =
      localOffset +
      30 +
      buffer.readUInt16LE(localOffset + 26) +
      buffer.readUInt16LE(localOffset + 28);

    const data = buffer.subarray(dataStart, dataStart + compressedSize);
    entries.set(name, method === 8 ? inflateRawSync(data) : Buffer.from(data));
    offset += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

/** Write entries into a ZIP archive with stored (uncompressed) members. */
function writeZip(entries: Map<string, Buffer>): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;

  for (const [name, data] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const checksum = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x21, 12);
    local.writeUInt32LE(checksum, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x21, 14);
    central.writeUInt32LE(checksum, 16);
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
  end.writeUInt16LE(entries.size, 8);
  end.writeUInt16LE(entries.size, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);

  return Buffer.concat([...locals, directory, end]);
}

function text(entries: Map<string, Buffer>, name: string): string {
  const entry = entries.get(name);
  expect(entry).toBeDefined();

  return entry === undefined ? '' : entry.toString('utf8');
}

function rels(target: string): Buffer {
  return Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="' +
      COMMENTS_REL +
      '" Target="' +
      target +
      '"/>' +
      '</Relationships>',
  );
}

/** Content-type entries keyed by ASCII-lowercased extension or part name. */
function contentTypeEntries(xml: string, element: 'Default' | 'Override', key: string) {
  const entries: Array<[string, string]> = [];
  const pattern = new RegExp('<' + element + '\\s+([^>]*?)/>', 'g');

  for (const match of xml.matchAll(pattern)) {
    const attributes = new Map<string, string>();

    for (const attribute of match[1].matchAll(/([A-Za-z]+)="([^"]*)"/g)) {
      attributes.set(attribute[1], attribute[2]);
    }

    entries.push([(attributes.get(key) ?? '').toLowerCase(), attributes.get('ContentType') ?? '']);
  }

  return entries;
}

describe('relationship ownership and content types', () => {
  it('rejects a comments part shared by two sheets in every read mode', () => {
    const base = new Workbook();
    base.newSheet('Sheet2');
    const entries = readZip(base.writeBufferSync());
    entries.set(
      '[Content_Types].xml',
      Buffer.from(
        text(entries, '[Content_Types].xml').replace(
          '</Types>',
          '<Override PartName="/xl/comments1.xml" ContentType="' + COMMENTS_TYPE + '"/></Types>',
        ),
      ),
    );
    entries.set('xl/worksheets/_rels/sheet1.xml.rels', rels('../comments1.xml'));
    entries.set('xl/worksheets/_rels/sheet2.xml.rels', rels('../comments1.xml'));
    entries.set(
      'xl/comments1.xml',
      Buffer.from(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
          '<authors><author>a</author></authors><commentList>' +
          '<comment ref="A1" authorId="0"><text><r><t>shared</t></r></text></comment>' +
          '</commentList></comments>',
      ),
    );
    const aliased = writeZip(entries);
    const modes: ReadMode[] = ['lazy', 'eager', 'stream'];
    const auxModes: AuxParts[] = ['deferred', 'eager'];

    for (const readMode of modes) {
      for (const auxParts of auxModes) {
        expect(() => Workbook.openBufferSync(aliased, { readMode, auxParts })).toThrow(
          /shared by multiple owners: xl\/comments1\.xml/,
        );
      }
    }
  });

  it('keeps template Default and Override entries from typing parts it adds', () => {
    const base = new Workbook();
    base.newSheet('Second');
    const entries = readZip(base.writeBufferSync());
    entries.set(
      '[Content_Types].xml',
      Buffer.from(
        text(entries, '[Content_Types].xml').replace(
          '</Types>',
          '<Default Extension="PNG" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>' +
            '<Override PartName="/XL/WORKSHEETS/SHEET3.XML" ContentType="application/vnd.ms-excel.macrosheet+xml"/></Types>',
        ),
      ),
    );
    const workbook = Workbook.openBufferSync(writeZip(entries));
    workbook.addImage('Sheet1', {
      data: PNG,
      format: 'png',
      fromCell: 'B2',
      widthPx: 1,
      heightPx: 1,
    });
    workbook.newSheet('Added');
    const saved = readZip(workbook.writeBufferSync());
    const xml = text(saved, '[Content_Types].xml');

    const defaults = contentTypeEntries(xml, 'Default', 'Extension');
    const overrides = contentTypeEntries(xml, 'Override', 'PartName');
    expect(new Set(defaults.map(([key]) => key)).size).toBe(defaults.length);
    expect(new Set(overrides.map(([key]) => key)).size).toBe(overrides.length);

    const overrideTypes = new Map(overrides);
    expect(overrideTypes.get('/xl/media/image1.png')).toBe('image/png');

    const addedSheet = [...saved.keys()].find(
      (name) =>
        /^xl\/worksheets\/sheet\d+\.xml$/.test(name) &&
        name !== 'xl/worksheets/sheet1.xml' &&
        name !== 'xl/worksheets/sheet2.xml',
    );

    expect(addedSheet).toBeDefined();
    expect(addedSheet).not.toBe('xl/worksheets/sheet3.xml');
    expect(overrideTypes.get('/' + (addedSheet ?? ''))).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
  });
});
