import { describe, expect, it } from 'vitest';
import { type JsConditionalFormatRule, Workbook } from '../index.js';
import { editEntry, entryText, readZip, writeZip } from './helpers/zip.js';

const RULE: JsConditionalFormatRule = { ruleType: 'containsText', text: 'x' };

describe('whole-column and whole-row conditional formats', () => {
  it.each([
    ['A:A', 'A1:A1048576'],
    ['$A:$C', 'A1:C1048576'],
    ['C:A', 'A1:C1048576'],
    ['1:1', 'A1:XFD1'],
    ['2:5', 'A2:XFD5'],
    ['A:A 3:3 B5', 'A1:A1048576 A3:XFD3 B5'],
  ])('stores %s as %s', (input, stored) => {
    const workbook = new Workbook();

    workbook.setConditionalFormat('Sheet1', input, [RULE]);

    expect(workbook.getConditionalFormats('Sheet1').map((entry) => entry.sqref)).toEqual([stored]);

    const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

    expect(reopened.getConditionalFormats('Sheet1').map((entry) => entry.sqref)).toEqual([stored]);
  });

  it('writes text rule formulas against the first cell of the range', () => {
    const workbook = new Workbook();

    workbook.setConditionalFormat('Sheet1', 'A:A', [RULE]);
    workbook.setConditionalFormat('Sheet1', '2:5', [RULE]);

    const sheet = entryText(readZip(workbook.writeBufferSync()), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('NOT(ISERROR(SEARCH("x",A1)))');
    expect(sheet).toContain('NOT(ISERROR(SEARCH("x",A2)))');
  });

  it('deletes a stored range by either spelling', () => {
    const workbook = new Workbook();

    workbook.setConditionalFormat('Sheet1', 'A:A', [RULE]);
    workbook.setConditionalFormat('Sheet1', '2:2', [RULE]);
    workbook.deleteConditionalFormat('Sheet1', 'A:A');
    workbook.deleteConditionalFormat('Sheet1', 'A2:XFD2');

    expect(workbook.getConditionalFormats('Sheet1')).toEqual([]);
  });

  it('deletes a column range stored unexpanded in a loaded file', () => {
    const source = new Workbook();

    source.setConditionalFormat('Sheet1', 'A:A', [RULE]);

    const edited = writeZip(
      editEntry(readZip(source.writeBufferSync()), 'xl/worksheets/sheet1.xml', (xml) =>
        xml.replace('sqref="A1:A1048576"', 'sqref="A:A"'),
      ),
    );

    const workbook = Workbook.openBufferSync(edited);

    expect(workbook.getConditionalFormats('Sheet1').map((entry) => entry.sqref)).toEqual(['A:A']);
    workbook.deleteConditionalFormat('Sheet1', 'A:A');
    expect(workbook.getConditionalFormats('Sheet1')).toEqual([]);
  });

  it.each(['Sheet1!A1', 'A', '1', 'A:1', '0:0', '1048577:1048577', 'XFE:XFE', 'A:A:B', '=A1', ''])(
    'still rejects %j',
    (sqref) => {
      const workbook = new Workbook();

      expect(() => workbook.setConditionalFormat('Sheet1', sqref, [RULE])).toThrow(
        `invalid reference: ${sqref}`,
      );
      expect(workbook.getConditionalFormats('Sheet1')).toEqual([]);
    },
  );
});
