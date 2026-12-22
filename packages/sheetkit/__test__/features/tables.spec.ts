import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip } from '../helpers/zip.js';

describe('Tables', () => {
  const out = tmpFile('test-table.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a table and retrieve it', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Name');
    wb.setCellValue('Sheet1', 'B1', 'Score');
    wb.setCellValue('Sheet1', 'A2', 'Alice');
    wb.setCellValue('Sheet1', 'B2', 95);

    wb.addTable('Sheet1', {
      name: 'Table1',
      displayName: 'Table1',
      range: 'A1:B2',
      columns: [{ name: 'Name' }, { name: 'Score' }],
    });

    const tables = wb.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Table1');
    expect(tables[0].displayName).toBe('Table1');
    expect(tables[0].range).toBe('A1:B2');
    expect(tables[0].columns).toEqual(['Name', 'Score']);
    expect(tables[0].showHeaderRow).toBe(true);
    expect(tables[0].autoFilter).toBe(true);

    wb.addTable('Sheet1', {
      name: 'Sales',
      displayName: 'Sales',
      range: 'D1:G10',
      columns: [{ name: 'Name' }, { name: 'Region' }, { name: 'Product' }, { name: 'Amount' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    expect(wb.getTables('Sheet1')[1]).toMatchObject({
      name: 'Sales',
      range: 'D1:G10',
      columns: ['Name', 'Region', 'Product', 'Amount'],
      autoFilter: false,
    });

    const entries = readZip(wb.writeBufferSync());
    expect(entryText(entries, 'xl/tables/table1.xml')).toContain('<autoFilter ref="A1:B2"');
    expect(entryText(entries, 'xl/tables/table2.xml')).not.toContain('<autoFilter');
  });

  it('should add a table with style options', () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Item');
    wb.setCellValue('Sheet1', 'B1', 'Price');

    wb.addTable('Sheet1', {
      name: 'StyledTable',
      displayName: 'StyledTable',
      range: 'A1:B5',
      columns: [{ name: 'Item' }, { name: 'Price' }],
      styleName: 'TableStyleMedium2',
      showRowStripes: true,
      showColumnStripes: false,
      showFirstColumn: true,
      showLastColumn: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].styleName).toBe('TableStyleMedium2');
  });

  it('should add a table without header row', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'NoHeader',
      displayName: 'NoHeader',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables[0].showHeaderRow).toBe(false);
  });

  it('should delete a table', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'ToDelete',
      displayName: 'ToDelete',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
    });

    expect(wb.getTables('Sheet1')).toHaveLength(1);
    wb.deleteTable('Sheet1', 'ToDelete');
    expect(wb.getTables('Sheet1')).toHaveLength(0);
  });

  it('should throw when adding duplicate table name', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'Dup',
      displayName: 'Dup',
      range: 'A1:B5',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
    });

    expect(() =>
      wb.addTable('Sheet1', {
        name: 'Dup',
        displayName: 'Dup',
        range: 'C1:D5',
        columns: [{ name: 'Col3' }, { name: 'Col4' }],
      }),
    ).toThrow("table 'Dup' already exists");
  });

  it('should throw when deleting non-existent table', () => {
    const wb = new Workbook();
    expect(() => wb.deleteTable('Sheet1', 'NoSuchTable')).toThrow("table 'NoSuchTable' not found");
  });

  it('should throw for non-existent sheet', () => {
    const wb = new Workbook();
    expect(() => wb.getTables('NoSheet')).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should support multiple tables on different sheets', () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');

    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B5',
      columns: [{ name: 'X' }, { name: 'Y' }],
    });

    wb.addTable('Sheet2', {
      name: 'TestTable2',
      displayName: 'TestTable2',
      range: 'A1:C3',
      columns: [{ name: 'A' }, { name: 'B' }, { name: 'C' }],
    });

    expect(wb.getTables('Sheet1')).toHaveLength(1);
    expect(wb.getTables('Sheet2')).toHaveLength(1);
    expect(wb.getTables('Sheet1')[0].name).toBe('TestTable1');
    expect(wb.getTables('Sheet2')[0].name).toBe('TestTable2');
  });

  it('should roundtrip tables through save/open', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Product');
    wb.setCellValue('Sheet1', 'B1', 'Quantity');
    wb.setCellValue('Sheet1', 'A2', 'Widget');
    wb.setCellValue('Sheet1', 'B2', 100);

    wb.addTable('Sheet1', {
      name: 'Products',
      displayName: 'Products',
      range: 'A1:B2',
      columns: [{ name: 'Product' }, { name: 'Quantity' }],
      styleName: 'TableStyleLight1',
    });

    await wb.save(out);
    const wb2 = await Workbook.open(out);
    const tables = wb2.getTables('Sheet1');
    expect(tables).toHaveLength(1);
    expect(tables[0].name).toBe('Products');
    expect(tables[0].range).toBe('A1:B2');
    expect(tables[0].columns).toEqual(['Product', 'Quantity']);
  });

  it('should add multiple tables', () => {
    const wb = new Workbook();
    wb.addTable('Sheet1', {
      name: 'TestTable1',
      displayName: 'TestTable1',
      range: 'A1:B10',
      columns: [{ name: 'Col1' }, { name: 'Col2' }],
      showHeaderRow: true,
      autoFilter: false,
    });
    wb.addTable('Sheet1', {
      name: 'TestTable2',
      displayName: 'TestTable2',
      range: 'D1:F10',
      columns: [{ name: 'X' }, { name: 'Y' }, { name: 'Z' }],
      showHeaderRow: true,
      autoFilter: false,
    });

    const tables = wb.getTables('Sheet1');
    expect(tables.length).toBe(2);
    expect(tables[0].name).toBe('TestTable1');
    expect(tables[1].name).toBe('TestTable2');
  });
});

function tableConfig(name: string, range: string) {
  return {
    name,
    displayName: name,
    range,
    columns: [{ name: 'Col1' }, { name: 'Col2' }],
    showHeaderRow: true,
    autoFilter: false,
  };
}

describe('Table name validation', () => {
  it('rejects cell-like, invalid, and case-only duplicate names', () => {
    const wb = new Workbook();
    expect(() => wb.addTable('Sheet1', tableConfig('A1', 'A1:B5'))).toThrow(
      /^invalid argument: .*must not be a cell reference/,
    );
    expect(() => wb.addTable('Sheet1', tableConfig('Bad Name', 'A1:B5'))).toThrow(
      /^invalid argument: .*invalid character/,
    );
    expect(wb.getTables('Sheet1')).toEqual([]);

    wb.addTable('Sheet1', tableConfig('SalesTable', 'A1:B5'));
    expect(() => wb.addTable('Sheet1', tableConfig('SALESTABLE', 'D1:E5'))).toThrow(
      /already exists/,
    );
    expect(wb.getTables('Sheet1').map((table) => table.name)).toEqual(['SalesTable']);
  });
});
