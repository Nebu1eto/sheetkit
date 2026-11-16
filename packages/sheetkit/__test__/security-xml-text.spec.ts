import { describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

const cellTexts = [
  'nul\u0000x\u0001\u000b\ufffe',
  'a\uffffb',
  '\u001b[31mred',
  'lit_x0041_ and _x000D_ end',
  'line1\r\nline2\rline3\ttab',
];

function reopen(workbook: Workbook): Workbook {
  return Workbook.openBufferSync(workbook.writeBufferSync());
}

describe('XML-illegal characters and _xHHHH_ escapes', () => {
  it('round-trips cell and comment text exactly through save and open', () => {
    for (const text of cellTexts) {
      const workbook = new Workbook();
      workbook.setCellValue('Sheet1', 'A1', text);
      workbook.addComment('Sheet1', { cell: 'B1', author: 'author', text });
      const writer = workbook.newStreamWriter('Streamed');
      writer.writeRow(1, [text]);
      workbook.applyStreamWriter(writer);

      const reopened = reopen(workbook);
      expect(reopened.getCellValue('Sheet1', 'A1')).toBe(text);
      expect(reopened.getCellValue('Streamed', 'A1')).toBe(text);
      expect(reopened.getComments('Sheet1')[0]?.text).toBe(text);
    }
  });

  it('removes characters XML cannot carry from fields without an escape form', () => {
    const workbook = new Workbook();
    workbook.setDocProps({ title: 'ti\u0000tle\u0001' });
    expect(() =>
      workbook.setCellHyperlink('Sheet1', 'C1', {
        linkType: 'external',
        target: 'https://example.com/\u0001',
      }),
    ).toThrow('hyperlink target must not contain control characters');
    workbook.setCellHyperlink('Sheet1', 'C1', {
      linkType: 'external',
      target: 'https://example.com/\ufffe',
      tooltip: 't\u0000ip\ufffe',
    });

    const reopened = reopen(workbook);
    expect(reopened.getDocProps().title).toBe('title');
    const link = reopened.getCellHyperlink('Sheet1', 'C1');
    expect(link?.target).toBe('https://example.com/');
    expect(link?.tooltip).toBe('tip');
  });

  it('rejects error values that are not Excel error tokens', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', {
      type: 'formula',
      formula: '1/0',
      result: { valueType: 'error', value: '#DIV/0!' },
    });

    const error = captureError(() =>
      workbook.setCellValue('Sheet1', 'A2', {
        type: 'formula',
        formula: '1/0',
        result: { valueType: 'error', value: 'x\u0001<not an error>' },
      }),
    );

    expect(error.message).toContain('error cell value must be an Excel error token');
    expect(workbook.getCellValue('Sheet1', 'A2')).toBeNull();
  });

  it('bounds rich text by its total length like plain text', () => {
    const workbook = new Workbook();
    const half = 'x'.repeat(20_000);

    const error = captureError(() =>
      workbook.setCellRichText('Sheet1', 'A1', [{ text: half }, { text: half }]),
    );

    expect(error.message).toContain('cell value too long: 40000 characters (max 32767)');
    workbook.setCellRichText('Sheet1', 'A2', [{ text: half }, { text: 'y'.repeat(12_767) }]);
  });
});
