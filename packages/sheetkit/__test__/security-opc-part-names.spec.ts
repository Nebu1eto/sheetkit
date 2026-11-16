import { crc32, inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';

interface ZipEntry {
  name: string;
  data: Buffer;
}

/** Reads every entry of a ZIP32 archive through its central directory. */
function readZip(buffer: Buffer): ZipEntry[] {
  const eocd = buffer.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  const count = buffer.readUInt16LE(eocd + 10);
  let offset = buffer.readUInt32LE(eocd + 16);
  const entries: ZipEntry[] = [];

  for (let index = 0; index < count; index += 1) {
    const method = buffer.readUInt16LE(offset + 10);
    const compressedSize = buffer.readUInt32LE(offset + 20);
    const nameLength = buffer.readUInt16LE(offset + 28);
    const extraLength = buffer.readUInt16LE(offset + 30);
    const commentLength = buffer.readUInt16LE(offset + 32);
    const localOffset = buffer.readUInt32LE(offset + 42);
    const name = buffer.toString('utf8', offset + 46, offset + 46 + nameLength);

    const start =
      localOffset +
      30 +
      buffer.readUInt16LE(localOffset + 26) +
      buffer.readUInt16LE(localOffset + 28);

    const raw = buffer.subarray(start, start + compressedSize);
    entries.push({ name, data: method === 0 ? Buffer.from(raw) : inflateRawSync(raw) });
    offset += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

/** Writes entries as a stored (uncompressed) ZIP32 archive with UTF-8 names. */
function writeZip(entries: ZipEntry[]): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;

  for (const { name, data } of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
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

function replaceInEntry(entries: ZipEntry[], name: string, from: string, to: string): void {
  const entry = entries.find((candidate) => candidate.name === name);
  expect(entry).toBeDefined();

  if (entry === undefined) return;
  const text = entry.data.toString('utf8');
  expect(text).toContain(from);
  entry.data = Buffer.from(text.replace(from, to), 'utf8');
}

function commentedWorkbook(): ZipEntry[] {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'value');
  workbook.addComment('Sheet1', { cell: 'A1', author: 'Author', text: 'Text' });

  return readZip(workbook.writeBufferSync());
}

describe('OPC part names and relationship-derived output paths', () => {
  it('saves a hydrated sheet whose VML target exceeds the ZIP name limit', () => {
    const entries = commentedWorkbook();
    replaceInEntry(
      entries,
      'xl/worksheets/_rels/sheet1.xml.rels',
      'Target="../drawings/vmlDrawing1.vml"',
      `Target="../drawings/${'v'.repeat(70_000)}.vml"`,
    );
    const workbook = Workbook.openBufferSync(writeZip(entries));
    expect(workbook.getComments('Sheet1').map((comment) => comment.cell)).toEqual(['A1']);
    const saved = workbook.writeBufferSync();

    for (const entry of readZip(saved)) {
      expect(entry.name.length).toBeLessThanOrEqual(1024);
    }

    const reopened = Workbook.openBufferSync(saved);
    expect(reopened.getComments('Sheet1').map((comment) => comment.cell)).toEqual(['A1']);
  });

  it('saves after addComment when the comments target aliases the styles part', () => {
    const entries = commentedWorkbook();
    replaceInEntry(
      entries,
      'xl/worksheets/_rels/sheet1.xml.rels',
      'Target="../comments1.xml"',
      'Target="../styles.xml"',
    );
    const styles = entries.find((entry) => entry.name === 'xl/styles.xml')?.data;
    const workbook = Workbook.openBufferSync(writeZip(entries));
    workbook.addComment('Sheet1', { cell: 'H2', author: 'Author', text: 'Added' });
    const saved = readZip(workbook.writeBufferSync());
    expect(saved.find((entry) => entry.name === 'xl/styles.xml')?.data).toEqual(styles);
  });

  it('rejects entry names that are not part names', () => {
    for (const name of ['../../evil.txt', '/etc/evil', 'C:\\evil.dll', 'xl/a\u0000b.bin']) {
      const entries = commentedWorkbook();
      entries.push({ name, data: Buffer.from('payload') });
      expect(() => Workbook.openBufferSync(writeZip(entries))).toThrow(/not a valid part name/);
    }
  });

  it('rejects an officeDocument relationship that names another workbook part', () => {
    const entries = commentedWorkbook();
    const workbookXml = entries.find((entry) => entry.name === 'xl/workbook.xml')?.data;
    expect(workbookXml).toBeDefined();

    if (workbookXml === undefined) return;
    entries.push({ name: 'real/workbook.xml', data: workbookXml });
    replaceInEntry(
      entries,
      '_rels/.rels',
      'Target="xl/workbook.xml"',
      'Target="real/workbook.xml"',
    );
    expect(() => Workbook.openBufferSync(writeZip(entries))).toThrow(/must be xl\/workbook\.xml/);
  });
});
