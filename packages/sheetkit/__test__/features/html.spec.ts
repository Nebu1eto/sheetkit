import { describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';

describe('toHTML', () => {
  it('should generate an HTML table', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [
      ['Name', 'Age'],
      ['Alice', 30],
    ]);
    const html = wb.toHTML('Sheet1');
    expect(html).toBe(
      '<table><tr><td>Name</td><td>Age</td></tr><tr><td>Alice</td><td>30</td></tr></table>',
    );
  });

  it('should apply className to table element', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A']]);
    const html = wb.toHTML('Sheet1', { className: 'my-table' });
    expect(html).toContain('<table class="my-table">');
  });

  it('should escape HTML special characters', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['<script>alert("xss")</script>']]);
    const html = wb.toHTML('Sheet1');
    expect(html).not.toContain('<script>');
    expect(html).toContain('&lt;script&gt;alert(&quot;xss&quot;)&lt;/script&gt;');
  });

  it('should escape ampersands', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A & B']]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('A &amp; B');
  });

  it('should escape single quotes in content', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [["it's"]]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('it&#39;s');
  });

  it('should escape className to prevent attribute injection', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['A']]);
    const html = wb.toHTML('Sheet1', { className: 'foo" onclick="alert(1)' });
    expect(html).toContain('class="foo&quot; onclick=&quot;alert(1)"');
    expect(html).not.toContain('onclick="alert(1)"');
  });

  it('should return empty table for empty sheet', () => {
    const wb = new Workbook();
    const html = wb.toHTML('Sheet1');
    expect(html).toBe('<table></table>');
  });

  it('should handle null cells', () => {
    const wb = new Workbook();
    wb.setSheetData('Sheet1', [['', 'value', '']]);
    const html = wb.toHTML('Sheet1');
    expect(html).toContain('<td></td><td>value</td><td></td>');
  });
});
