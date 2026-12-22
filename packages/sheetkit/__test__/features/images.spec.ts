import { readFile } from 'node:fs/promises';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { captureError } from '../helpers/errors.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip, type ZipEntry } from '../helpers/zip.js';

/** The first bytes of a PNG file; SheetKit stores image data without decoding it. */
const IMAGE_DATA = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function addTestImage(wb: Workbook, format: string): void {
  wb.addImage('Sheet1', {
    data: IMAGE_DATA,
    format,
    fromCell: 'B3',
    widthPx: 100,
    heightPx: 50,
  });
}

/** Format argument, extension of the media part, and its content type. */
const IMAGE_FORMATS: ReadonlyArray<readonly [string, string, string]> = [
  ['png', 'png', 'image/png'],
  ['jpeg', 'jpeg', 'image/jpeg'],
  ['jpg', 'jpeg', 'image/jpeg'],
  ['gif', 'gif', 'image/gif'],
  ['bmp', 'bmp', 'image/bmp'],
  ['ico', 'ico', 'image/x-icon'],
  ['tiff', 'tiff', 'image/tiff'],
  ['tif', 'tiff', 'image/tiff'],
  ['svg', 'svg', 'image/svg+xml'],
  ['emf', 'emf', 'image/x-emf'],
  ['emz', 'emz', 'image/x-emz'],
  ['wmf', 'wmf', 'image/x-wmf'],
  ['wmz', 'wmz', 'image/x-wmz'],
  ['PNG', 'png', 'image/png'],
  ['Svg', 'svg', 'image/svg+xml'],
  ['TIFF', 'tiff', 'image/tiff'],
  ['JPEG', 'jpeg', 'image/jpeg'],
  ['Emf', 'emf', 'image/x-emf'],
];

describe('Image formats', () => {
  it.each(IMAGE_FORMATS)(
    'should save the %s format as a .%s part of type %s',
    (format, extension, contentType) => {
      const wb = new Workbook();
      addTestImage(wb, format);

      const entries = readZip(wb.writeBufferSync());
      const media = entries.filter((entry) => entry.name.startsWith('xl/media/'));
      expect(media).toEqual([{ name: `xl/media/image1.${extension}`, data: IMAGE_DATA }]);
      expect(entryText(entries, '[Content_Types].xml')).toContain(
        `<Default Extension="${extension}" ContentType="${contentType}"/>`,
      );
      expect(entryText(entries, 'xl/drawings/_rels/drawing1.xml.rels')).toContain(
        `Target="../media/image1.${extension}"`,
      );
    },
  );

  it('should anchor an image at its cell with its size in EMU', () => {
    const wb = new Workbook();
    addTestImage(wb, 'png');

    const drawing = entryText(readZip(wb.writeBufferSync()), 'xl/drawings/drawing1.xml');
    expect(drawing).toMatch(
      /<xdr:from><xdr:col>1<\/xdr:col>.*?<xdr:row>2<\/xdr:row>.*?<\/xdr:from><xdr:ext cx="952500" cy="476250"\/><xdr:pic>/s,
    );
  });

  it.each(['webp', '', 'notaformat'])('should reject the unsupported format "%s"', (format) => {
    const wb = new Workbook();
    const { message } = captureError(() => addTestImage(wb, format));
    expect(message).toBe(`unsupported image format: ${format}`);
  });
});

/** The media parts of a package and the pictures its drawings show. */
function pictureTraces(entries: ZipEntry[]): string[] {
  return entries.flatMap(({ name, data }) => {
    if (name.startsWith('xl/media/')) return [name];

    if (!name.startsWith('xl/drawings/')) return [];

    return [...data.toString('utf8').matchAll(/<xdr:pic>|media\/[^"]*/g)].map((match) => match[0]);
  });
}

describe('Pictures', () => {
  const out = tmpFile('test-pictures.xlsx');
  afterEach(async () => cleanup(out));

  it('should delete a picture', () => {
    const wb = new Workbook();
    const pngData = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: pngData,
      format: 'png',
      fromCell: 'B2',
      widthPx: 200,
      heightPx: 150,
    });
    wb.deletePicture('Sheet1', 'B2');
    expect(wb.getPictures('Sheet1', 'B2')).toEqual([]);
    expect(pictureTraces(readZip(wb.writeBufferSync()))).toEqual([]);
  });

  it('should throw when deleting a picture at empty cell', () => {
    const wb = new Workbook();
    expect(() => wb.deletePicture('Sheet1', 'A1')).toThrow(
      "no picture found at cell 'A1' on sheet 'Sheet1'",
    );
  });

  it('should get picture cells', () => {
    const wb = new Workbook();
    wb.addImage('Sheet1', {
      data: Buffer.from([0x89, 0x50]),
      format: 'png',
      fromCell: 'B2',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: Buffer.from([0xff, 0xd8]),
      format: 'jpeg',
      fromCell: 'D5',
      widthPx: 200,
      heightPx: 150,
    });
    const cells = wb.getPictureCells('Sheet1');
    expect(cells).toContain('B2');
    expect(cells).toContain('D5');
    expect(cells.length).toBe(2);
  });

  it('should return empty array for sheet with no pictures', () => {
    const wb = new Workbook();
    expect(wb.getPictureCells('Sheet1')).toEqual([]);
  });

  it('should get pictures at a cell', () => {
    const wb = new Workbook();
    const pngData = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    wb.addImage('Sheet1', {
      data: pngData,
      format: 'png',
      fromCell: 'C3',
      widthPx: 400,
      heightPx: 300,
    });
    const pics = wb.getPictures('Sheet1', 'C3');
    expect(pics.length).toBe(1);
    expect(pics[0].format).toBe('png');
    expect(pics[0].cell).toBe('C3');
    expect(pics[0].widthPx).toBe(400);
    expect(pics[0].heightPx).toBe(300);
    expect(Buffer.from(pics[0].data)).toEqual(pngData);
  });

  it('should return empty array when no picture at cell', () => {
    const wb = new Workbook();
    expect(wb.getPictures('Sheet1', 'A1')).toEqual([]);
  });

  it('should add picture, delete picture, save, and open', async () => {
    const wb = new Workbook();
    wb.addImage('Sheet1', {
      data: Buffer.from([0x89, 0x50, 0x4e, 0x47]),
      format: 'png',
      fromCell: 'B2',
      widthPx: 200,
      heightPx: 150,
    });
    wb.deletePicture('Sheet1', 'B2');
    await wb.save(out);
    expect(pictureTraces(readZip(await readFile(out)))).toEqual([]);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should delete one picture and keep others', () => {
    const wb = new Workbook();
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    const jpeg = Buffer.from([0xff, 0xd8, 0xff, 0xe0]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: jpeg,
      format: 'jpeg',
      fromCell: 'C3',
      widthPx: 200,
      heightPx: 200,
    });
    expect(wb.getPictureCells('Sheet1')).toHaveLength(2);

    wb.deletePicture('Sheet1', 'A1');
    const cells = wb.getPictureCells('Sheet1');
    expect(cells).toHaveLength(1);
    expect(cells).toContain('C3');

    const pics = wb.getPictures('Sheet1', 'C3');
    expect(pics).toHaveLength(1);
    expect(pics[0].format).toBe('jpeg');

    const traces = pictureTraces(readZip(wb.writeBufferSync()));
    expect(traces).toHaveLength(3);
    expect(traces.join(' ')).not.toContain('.png');
  });

  it('should delete picture from one sheet without affecting another', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet2', {
      data: png,
      format: 'png',
      fromCell: 'A1',
      widthPx: 100,
      heightPx: 100,
    });

    wb.deletePicture('Sheet1', 'A1');
    expect(wb.getPictureCells('Sheet1')).toHaveLength(0);
    expect(wb.getPictureCells('Sheet2')).toHaveLength(1);
    expect(wb.getPictures('Sheet2', 'A1')).toHaveLength(1);
  });

  it('should delete all pictures and clean up', () => {
    const wb = new Workbook();
    const png = Buffer.from([0x89, 0x50, 0x4e, 0x47]);
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'B2',
      widthPx: 100,
      heightPx: 100,
    });
    wb.addImage('Sheet1', {
      data: png,
      format: 'png',
      fromCell: 'D4',
      widthPx: 100,
      heightPx: 100,
    });

    wb.deletePicture('Sheet1', 'B2');
    wb.deletePicture('Sheet1', 'D4');
    expect(wb.getPictureCells('Sheet1')).toHaveLength(0);
  });
});
