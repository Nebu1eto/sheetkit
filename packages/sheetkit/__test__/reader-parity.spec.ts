import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';

// Read-path parity: the same cell must read identically through
// getCellValue, getRows, and openSheetReader, or fail on every path.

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

/** Build a ZIP archive with stored (uncompressed) entries. */
function storedZip(entries: [string, Buffer][]): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;

  for (const [path, data] of entries) {
    const name = Buffer.from(path, 'utf8');
    const crc = crc32(data);

    const local = Buffer.alloc(30 + name.length + data.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26);
    name.copy(local, 30);
    data.copy(local, 30 + name.length);

    const central = Buffer.alloc(46 + name.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    name.copy(central, 46);

    locals.push(local);
    centrals.push(central);
    offset += local.length;
  }

  const centralSize = centrals.reduce((sum, entry) => sum + entry.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralSize, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...locals, ...centrals, eocd]);
}

/** Read every entry of a ZIP archive, inflating deflated entries. */
function readZip(source: Buffer): [string, Buffer][] {
  let eocd = -1;

  for (let offset = source.length - 22; offset >= 0; offset -= 1) {
    if (source.readUInt32LE(offset) === 0x06054b50) {
      eocd = offset;
      break;
    }
  }

  if (eocd < 0) throw new Error('EOCD not found');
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

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** A workbook whose shared string 0 is "hello" and whose sheet is replaced. */
function workbookWithSheetData(sheetData: string, tail = ''): Buffer {
  const base = new Workbook();
  base.setCellValue('Sheet1', 'A1', 'hello');

  const sheetXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="' +
    MAIN_NS +
    '"><sheetData>' +
    sheetData +
    '</sheetData>' +
    tail +
    '</worksheet>';

  const entries = readZip(base.writeBufferSync()).map(([name, data]): [string, Buffer] =>
    name === 'xl/worksheets/sheet1.xml' ? [name, Buffer.from(sheetXml, 'utf8')] : [name, data],
  );

  return storedZip(entries);
}

interface CellLike {
  column: string;
  valueType: string;
  value?: string;
  numberValue?: number;
  boolValue?: boolean;
  formula?: { result?: unknown };
}

interface RowLike {
  row: number;
  cells: CellLike[];
}

/** Reduce a row cell to the parts both getRows and the stream reader carry. */
function normalize(rows: RowLike[]): string[] {
  return rows.flatMap((row) =>
    row.cells.map((cell) => {
      const payload =
        cell.valueType === 'number' || cell.valueType === 'date'
          ? cell.numberValue
          : cell.valueType === 'boolean'
            ? cell.boolValue
            : cell.value;

      return cell.column + String(row.row) + ':' + cell.valueType + ':' + String(payload);
    }),
  );
}

async function streamRows(workbook: Workbook): Promise<RowLike[]> {
  const rows: RowLike[] = [];
  const reader = await workbook.openSheetReader('Sheet1', { batchSize: 2 });

  for await (const batch of reader) rows.push(...batch);

  return rows;
}

async function readFailures(workbook: Workbook): Promise<string[]> {
  const failures: string[] = [];

  try {
    workbook.getCellValue('Sheet1', 'A1');
  } catch {
    failures.push('getCellValue');
  }

  try {
    workbook.getRows('Sheet1');
  } catch {
    failures.push('getRows');
  }

  try {
    await streamRows(workbook);
  } catch {
    failures.push('openSheetReader');
  }

  return failures;
}

describe('read-path parity', () => {
  it.each([
    [
      'error cell with a non-error payload',
      '<c r="A1" t="e"><v>=HYPERLINK("http://x")</v></c>',
      'A1:string:=HYPERLINK("http://x")',
      '=HYPERLINK("http://x")',
    ],
    [
      'inline rich text',
      '<c r="A1" t="inlineStr"><is><r><t>rich</t></r><r><t>-inline</t></r></is></c>',
      'A1:string:rich-inline',
      'rich-inline',
    ],
    [
      'inline text mixed with CDATA',
      '<c r="A1" t="inlineStr"><is><t>benign<![CDATA[-hidden]]></t></is></c>',
      'A1:string:benign-hidden',
      'benign-hidden',
    ],
    [
      'formula string in CDATA',
      '<c r="A1" t="str"><v><![CDATA[cdata-str]]></v></c>',
      'A1:string:cdata-str',
      'cdata-str',
    ],
    ['escaped type attribute', '<c r="A1" t="&#115;"><v>0</v></c>', 'A1:string:hello', 'hello'],
    ['boolean written as true', '<c r="A1" t="b"><v>true</v></c>', 'A1:boolean:true', true],
    ['padded number', '<c r="A1"><v> 5 </v></c>', 'A1:number:5', 5],
  ])('%s reads the same on every path', async (_label, cell, expected, cellValue) => {
    const workbook = Workbook.openBufferSync(
      workbookWithSheetData('<row r="1">' + cell + '</row>'),
    );

    expect(normalize(workbook.getRows('Sheet1'))).toEqual([expected]);
    expect(normalize(await streamRows(workbook))).toEqual([expected]);
    expect(workbook.getCellValue('Sheet1', 'A1')).toEqual(cellValue);
  });

  it('formula over a shared string reads its cached string everywhere', async () => {
    const workbook = Workbook.openBufferSync(
      workbookWithSheetData('<row r="1"><c r="A1" t="s"><f>1+1</f><v>0</v></c></row>'),
    );

    const [row] = workbook.getRows('Sheet1');
    const [streamed] = await streamRows(workbook);

    expect(row?.cells[0]?.formula?.result).toEqual({ valueType: 'string', value: 'hello' });
    expect(streamed?.cells[0]?.valueType).toBe('formula');
    expect(streamed?.cells[0]?.value).toBe('1+1');
    expect(streamed?.cells[0]?.formula?.result).toEqual({ valueType: 'string', value: 'hello' });
    expect(workbook.getCellValue('Sheet1', 'A1')).toEqual({
      type: 'formula',
      formula: '1+1',
      result: { valueType: 'string', value: 'hello' },
    });
  });

  it('rows outside sheetData are not read by any path', async () => {
    const workbook = Workbook.openBufferSync(
      workbookWithSheetData(
        '<row r="1"><c r="A1"><v>1</v></c></row>',
        '<extLst><ext uri="{x}"><row r="9"><c r="A9"><v>999</v></c></row></ext></extLst>',
      ),
    );

    expect(normalize(workbook.getRows('Sheet1'))).toEqual(['A1:number:1']);
    expect(normalize(await streamRows(workbook))).toEqual(['A1:number:1']);
    expect(workbook.getCellValue('Sheet1', 'A9')).toBeNull();
  });

  it.each([
    ['NaN', '<c r="A1"><v>NaN</v></c>'],
    ['infinity', '<c r="A1"><v>inf</v></c>'],
    ['overflowing literal', '<c r="A1"><v>1e999</v></c>'],
    ['invalid number', '<c r="A1"><v>abc</v></c>'],
    ['shared string index out of range', '<c r="A1" t="s"><v>999</v></c>'],
  ])('%s fails on every path', async (_label, cell) => {
    const workbook = Workbook.openBufferSync(
      workbookWithSheetData('<row r="1">' + cell + '</row>'),
    );

    expect(await readFailures(workbook)).toEqual(['getCellValue', 'getRows', 'openSheetReader']);
  });

  it('a worksheet truncated after a row fails on every lazy path', async () => {
    const base = workbookWithSheetData('<row r="1"><c r="A1"><v>1</v></c></row>');

    const truncated = storedZip(
      readZip(base).map(([name, data]): [string, Buffer] =>
        name === 'xl/worksheets/sheet1.xml'
          ? [name, Buffer.from(data.toString('utf8').replace('</sheetData></worksheet>', ''))]
          : [name, data],
      ),
    );

    const workbook = Workbook.openBufferSync(truncated, { readMode: 'lazy' });

    expect(await readFailures(workbook)).toEqual(['getCellValue', 'getRows', 'openSheetReader']);
  });
});
