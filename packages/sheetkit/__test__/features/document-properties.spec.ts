import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Document properties', () => {
  const out = tmpFile('test-docprops.xlsx');
  afterEach(async () => cleanup(out));

  it('should set and get doc properties', () => {
    const wb = new Workbook();
    wb.setDocProps({ title: 'Test', creator: 'SheetKit' });
    const props = wb.getDocProps();
    expect(props.title).toBe('Test');
    expect(props.creator).toBe('SheetKit');
  });

  it('should set and get app properties', () => {
    const wb = new Workbook();
    wb.setAppProps({ company: 'TestCorp', application: 'SheetKit' });
    const props = wb.getAppProps();
    expect(props.company).toBe('TestCorp');
  });

  it('should roundtrip doc properties', async () => {
    const wb = new Workbook();
    wb.setDocProps({ title: 'My Doc', creator: 'Author' });
    await wb.save(out);

    const wb2 = await Workbook.open(out);
    const props = wb2.getDocProps();
    expect(props.title).toBe('My Doc');
    expect(props.creator).toBe('Author');
  });

  it('should set/get/delete custom properties', () => {
    const wb = new Workbook();
    wb.setCustomProperty('myString', 'hello');
    wb.setCustomProperty('myNumber', 42);
    wb.setCustomProperty('myBool', true);
    expect(wb.getCustomProperty('myString')).toBe('hello');
    expect(wb.getCustomProperty('myNumber')).toBe(42);
    expect(wb.getCustomProperty('myBool')).toBe(true);
    expect(wb.getCustomProperty('nonexistent')).toBeNull();

    expect(wb.deleteCustomProperty('myString')).toBe(true);
    expect(wb.deleteCustomProperty('myString')).toBe(false);
  });
});
