import { Workbook } from '../../index.js';
import { editEntry, readZip, writeZip } from './zip.js';

/** The SpreadsheetML main namespace. */
export const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** Returns a package whose only sheet, "Sheet1", has `sheetXml` as its worksheet part. */
export function workbookWithSheetXml(sheetXml: string): Buffer {
  const base = new Workbook();
  base.setCellValue('Sheet1', 'A1', 1);

  return writeZip(
    editEntry(readZip(base.writeBufferSync()), 'xl/worksheets/sheet1.xml', () => sheetXml),
  );
}
