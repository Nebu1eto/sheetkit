import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { entryText, readZip } from './helpers/zip.js';

const https = { linkType: 'external', target: 'https://example.com' };

/** Count matches of `pattern` in the saved part `name`. */
function countInPart(workbook: Workbook, name: string, pattern: RegExp): number {
  return entryText(readZip(workbook.writeBufferSync()), name).match(pattern)?.length ?? 0;
}

describe('hyperlink cell references', () => {
  it.each([
    ['b2', 'B2'],
    ['$B$2', 'B2'],
    ['$b2:c$3', 'B2:C3'],
  ])('stores %s as %s and finds it under either spelling', (input, canonical) => {
    const workbook = new Workbook();

    workbook.setCellHyperlink('Sheet1', input, https);

    expect(workbook.getCellHyperlink('Sheet1', input)?.target).toBe('https://example.com');
    expect(workbook.getCellHyperlink('Sheet1', canonical)?.target).toBe('https://example.com');
    expect(
      countInPart(workbook, 'xl/worksheets/sheet1.xml', new RegExp(`ref="${canonical}"`, 'g')),
    ).toBe(1);

    const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

    expect(reopened.getCellHyperlink('Sheet1', canonical)?.target).toBe('https://example.com');
  });

  it('deletes a link through another spelling', () => {
    const workbook = new Workbook();

    workbook.setCellHyperlink('Sheet1', 'B2', https);
    workbook.deleteCellHyperlink('Sheet1', '$B$2');

    expect(workbook.getCellHyperlink('Sheet1', 'B2')).toBeNull();
  });

  it('replaces a link set under another spelling without duplicates', () => {
    const workbook = new Workbook();

    workbook.setCellHyperlink('Sheet1', 'B2', https);
    workbook.setCellHyperlink('Sheet1', 'b2', {
      linkType: 'external',
      target: 'https://example.org',
    });

    expect(workbook.getCellHyperlink('Sheet1', 'B2')?.target).toBe('https://example.org');
    expect(countInPart(workbook, 'xl/worksheets/sheet1.xml', /<hyperlink /g)).toBe(1);
    expect(
      countInPart(workbook, 'xl/worksheets/_rels/sheet1.xml.rels', /relationships\/hyperlink"/g),
    ).toBe(1);
  });

  it.each([
    ['B2:A1', 'top-left to bottom-right'],
    ['not a cell', 'invalid A1 syntax'],
    ['A0', 'row is outside'],
    ['XFE1', 'column is outside'],
    ['', 'cell reference is empty'],
  ])('still rejects %j', (cell, message) => {
    const workbook = new Workbook();

    expect(() => workbook.setCellHyperlink('Sheet1', cell, https)).toThrow(message);
    expect(workbook.getCellHyperlink('Sheet1', 'A1')).toBeNull();
  });
});
