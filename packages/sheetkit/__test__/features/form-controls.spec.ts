import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';

describe('Form Controls', () => {
  const out = tmpFile('test-form-controls.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a button form control', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'button',
      cell: 'B2',
      text: 'Click Me',
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('Click Me');
  });

  it('should add a checkbox with cell link', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'checkbox',
      cell: 'A1',
      text: 'Enable Feature',
      cellLink: '$C$1',
      checked: true,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('checkbox');
    expect(controls[0].text).toBe('Enable Feature');
    expect(controls[0].cellLink).toBe('$C$1');
    expect(controls[0].checked).toBe(true);
  });

  it('should add a spin button', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
      increment: 5,
      currentValue: 50,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('spinButton');
    expect(controls[0].minValue).toBe(0);
    expect(controls[0].maxValue).toBe(100);
    expect(controls[0].increment).toBe(5);
    expect(controls[0].currentValue).toBe(50);
  });

  it('should add a scroll bar', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'F1',
      minValue: 10,
      maxValue: 200,
      increment: 1,
      pageIncrement: 10,
      currentValue: 10,
    });
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('scrollBar');
    expect(controls[0].pageIncrement).toBe(10);
  });

  it('should add all 7 control types', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Button' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Check' });
    wb.addFormControl('Sheet1', { controlType: 'optionButton', cell: 'A5', text: 'Option' });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 10,
    });
    wb.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
    });
    wb.addFormControl('Sheet1', { controlType: 'groupBox', cell: 'G1', text: 'Group' });
    wb.addFormControl('Sheet1', { controlType: 'label', cell: 'I1', text: 'Label' });

    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(7);
    expect(controls.map((c) => c.controlType)).toEqual([
      'button',
      'checkbox',
      'optionButton',
      'spinButton',
      'scrollBar',
      'groupBox',
      'label',
    ]);
  });

  it('should delete a form control by index', () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    wb.deleteFormControl('Sheet1', 0);

    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('checkbox');
  });

  it('should return empty array for sheet with no controls', () => {
    const wb = new Workbook();
    const controls = wb.getFormControls('Sheet1');
    expect(controls).toHaveLength(0);
  });

  it('should throw for invalid sheet name', () => {
    const wb = new Workbook();
    expect(() => wb.getFormControls('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
    expect(() =>
      wb.addFormControl('NoSheet', { controlType: 'button', cell: 'A1', text: 'Test' }),
    ).toThrow("sheet 'NoSheet' does not exist");
    expect(() => wb.deleteFormControl('NoSheet', 0)).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should throw for invalid control type', () => {
    const wb = new Workbook();
    expect(() => wb.addFormControl('Sheet1', { controlType: 'invalid', cell: 'A1' })).toThrow(
      'unknown form control type: invalid',
    );
  });

  it('should save and re-open with form controls preserved', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', {
      controlType: 'button',
      cell: 'B2',
      text: 'Submit',
      macroName: 'Sheet1.OnSubmit',
    });
    wb.addFormControl('Sheet1', {
      controlType: 'checkbox',
      cell: 'B4',
      text: 'Agree',
      cellLink: '$D$4',
      checked: true,
    });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'E2',
      minValue: 0,
      maxValue: 100,
    });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(3);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('Submit');
    expect(controls[0].macroName).toBe('Sheet1.OnSubmit');
    expect(controls[1].controlType).toBe('checkbox');
    expect(controls[1].cellLink).toBe('$D$4');
    expect(controls[1].checked).toBe(true);
    expect(controls[2].controlType).toBe('spinButton');
    expect(controls[2].minValue).toBe(0);
    expect(controls[2].maxValue).toBe(100);
  });

  it('should coexist with comments on the same sheet', async () => {
    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Author', text: 'A comment' });
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'C1', text: 'Button' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const comments = wb2.getComments('Sheet1');
    expect(comments).toHaveLength(1);
    expect(comments[0].text).toBe('A comment');
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(1);
    expect(controls[0].controlType).toBe('button');
  });

  it('should add control to opened file without losing existing controls', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 50,
    });
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(3);
    expect(controls[0].controlType).toBe('button');
    expect(controls[0].text).toBe('First');
    expect(controls[1].controlType).toBe('checkbox');
    expect(controls[1].text).toBe('Second');
    expect(controls[2].controlType).toBe('spinButton');
    expect(controls[2].minValue).toBe(0);
    expect(controls[2].maxValue).toBe(50);
  });

  it('should delete control from opened file by index', async () => {
    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'First' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Second' });
    wb.addFormControl('Sheet1', {
      controlType: 'spinButton',
      cell: 'C1',
      minValue: 0,
      maxValue: 10,
    });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.deleteFormControl('Sheet1', 1);
    const controls = wb2.getFormControls('Sheet1');
    expect(controls).toHaveLength(2);
    expect(controls[0].controlType).toBe('button');
    expect(controls[1].controlType).toBe('spinButton');
  });

  it('should persist modified controls through open-modify-save-reopen cycle', async () => {
    const out2 = tmpFile('test-form-controls-cycle.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Button' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Check' });
    await wb.save(out);

    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    wb2.addFormControl('Sheet1', {
      controlType: 'scrollBar',
      cell: 'E1',
      minValue: 0,
      maxValue: 100,
    });
    wb2.deleteFormControl('Sheet1', 0);
    await wb2.save(out2);

    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls = wb3.getFormControls('Sheet1');
    expect(controls).toHaveLength(2);
    expect(controls[0].controlType).toBe('checkbox');
    expect(controls[0].text).toBe('Check');
    expect(controls[1].controlType).toBe('scrollBar');
    expect(controls[1].minValue).toBe(0);
    expect(controls[1].maxValue).toBe(100);

    await cleanup(out2);
  });

  it('should not duplicate controls after hydration and save', async () => {
    const out2 = tmpFile('test-form-controls-no-dup.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Btn' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Chk' });
    await wb.save(out);

    // Open, trigger hydration via getFormControls, then save.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls2 = wb2.getFormControls('Sheet1');
    expect(controls2).toHaveLength(2);
    await wb2.save(out2);

    // Re-open and verify no duplication.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(2);
    expect(controls3[0].controlType).toBe('button');
    expect(controls3[1].controlType).toBe('checkbox');

    await cleanup(out2);
  });

  it('should preserve controls when saving without calling getFormControls', async () => {
    const out2 = tmpFile('test-form-controls-no-get.xlsx');

    const wb = new Workbook();
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'A1', text: 'Btn' });
    wb.addFormControl('Sheet1', { controlType: 'checkbox', cell: 'A3', text: 'Chk' });
    await wb.save(out);

    // Open and save immediately without calling getFormControls.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    await wb2.save(out2);

    // Re-open and verify controls survived.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(2);
    expect(controls3[0].controlType).toBe('button');
    expect(controls3[1].controlType).toBe('checkbox');

    await cleanup(out2);
  });

  it('should not duplicate controls when mixed with comments', async () => {
    const out2 = tmpFile('test-form-controls-comments-no-dup.xlsx');

    const wb = new Workbook();
    wb.addComment('Sheet1', { cell: 'A1', author: 'Author', text: 'A comment' });
    wb.addFormControl('Sheet1', { controlType: 'button', cell: 'C1', text: 'Btn' });
    await wb.save(out);

    // Open, hydrate controls, then save.
    const wb2 = Workbook.openSync(out, { readMode: 'eager', auxParts: 'eager' });
    const controls2 = wb2.getFormControls('Sheet1');
    expect(controls2).toHaveLength(1);
    const comments2 = wb2.getComments('Sheet1');
    expect(comments2).toHaveLength(1);
    await wb2.save(out2);

    // Re-open and verify no duplication of either.
    const wb3 = Workbook.openSync(out2, { readMode: 'eager', auxParts: 'eager' });
    const controls3 = wb3.getFormControls('Sheet1');
    expect(controls3).toHaveLength(1);
    expect(controls3[0].controlType).toBe('button');
    const comments3 = wb3.getComments('Sheet1');
    expect(comments3).toHaveLength(1);
    expect(comments3[0].text).toBe('A comment');

    await cleanup(out2);
  });
});
