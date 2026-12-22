import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Workbook protection', () => {
  const out = tmpFile('test-protection.xlsx');
  afterEach(async () => cleanup(out));

  it('should protect and unprotect workbook', () => {
    const wb = new Workbook();
    expect(wb.isWorkbookProtected()).toBe(false);
    wb.protectWorkbook({ lockStructure: true });
    expect(wb.isWorkbookProtected()).toBe(true);
    wb.unprotectWorkbook();
    expect(wb.isWorkbookProtected()).toBe(false);
  });

  it('should protect with password and roundtrip', async () => {
    const wb = new Workbook();
    wb.protectWorkbook({ password: 'secret', lockStructure: true, lockWindows: true });
    expect(wb.isWorkbookProtected()).toBe(true);
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    expect(wb2.isWorkbookProtected()).toBe(true);
  });
});
