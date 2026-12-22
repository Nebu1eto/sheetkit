import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Hyperlinks', () => {
  const out = tmpFile('test-hyperlink.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get external hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
      display: 'Example',
      tooltip: 'Visit Example',
    });
    const info = wb.getCellHyperlink('Sheet1', 'A1');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('external');
    expect(info?.target).toBe('https://example.com');
    expect(info?.display).toBe('Example');
    expect(info?.tooltip).toBe('Visit Example');
  });

  it('should set and get internal hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'B2', {
      linkType: 'internal',
      target: 'Sheet1!C1',
      display: 'Go to C1',
    });
    const info = wb.getCellHyperlink('Sheet1', 'B2');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('internal');
    expect(info?.target).toBe('Sheet1!C1');
    expect(info?.display).toBe('Go to C1');
  });

  it('should set and get email hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'C3', {
      linkType: 'email',
      target: 'mailto:user@example.com',
    });
    const info = wb.getCellHyperlink('Sheet1', 'C3');
    expect(info).not.toBeNull();
    expect(info?.linkType).toBe('email');
    expect(info?.target).toBe('mailto:user@example.com');
  });

  it('should return null for cell without hyperlink', () => {
    const wb = new Workbook();
    const info = wb.getCellHyperlink('Sheet1', 'Z99');
    expect(info).toBeNull();
  });

  it('should delete a hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
    });
    wb.deleteCellHyperlink('Sheet1', 'A1');
    expect(wb.getCellHyperlink('Sheet1', 'A1')).toBeNull();
  });

  it('should overwrite existing hyperlink', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://old.com',
    });
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://new.com',
      display: 'New Link',
    });
    const info = wb.getCellHyperlink('Sheet1', 'A1');
    expect(info?.target).toBe('https://new.com');
    expect(info?.display).toBe('New Link');
  });

  it('should handle multiple hyperlinks on different cells', () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://example.com',
    });
    wb.setCellHyperlink('Sheet1', 'B1', {
      linkType: 'internal',
      target: 'Sheet1!C1',
    });
    wb.setCellHyperlink('Sheet1', 'C1', {
      linkType: 'email',
      target: 'mailto:test@test.com',
    });

    expect(wb.getCellHyperlink('Sheet1', 'A1')?.linkType).toBe('external');
    expect(wb.getCellHyperlink('Sheet1', 'B1')?.linkType).toBe('internal');
    expect(wb.getCellHyperlink('Sheet1', 'C1')?.linkType).toBe('email');
  });

  it('should roundtrip hyperlinks through save/open', async () => {
    const wb = new Workbook();
    wb.setCellHyperlink('Sheet1', 'A1', {
      linkType: 'external',
      target: 'https://rust-lang.org',
      display: 'Rust',
      tooltip: 'Rust Homepage',
    });
    wb.setCellHyperlink('Sheet1', 'B1', {
      linkType: 'internal',
      target: 'Sheet1!C1',
      display: 'Go to C1',
    });
    wb.setCellHyperlink('Sheet1', 'C1', {
      linkType: 'email',
      target: 'mailto:hello@example.com',
      display: 'Email',
    });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const a1 = wb2.getCellHyperlink('Sheet1', 'A1');
    expect(a1).not.toBeNull();
    expect(a1?.linkType).toBe('external');
    expect(a1?.target).toBe('https://rust-lang.org');
    expect(a1?.display).toBe('Rust');
    expect(a1?.tooltip).toBe('Rust Homepage');

    const b1 = wb2.getCellHyperlink('Sheet1', 'B1');
    expect(b1).not.toBeNull();
    expect(b1?.linkType).toBe('internal');
    expect(b1?.target).toBe('Sheet1!C1');

    const c1 = wb2.getCellHyperlink('Sheet1', 'C1');
    expect(c1).not.toBeNull();
    expect(c1?.linkType).toBe('email');
    expect(c1?.target).toBe('mailto:hello@example.com');
  });
});
