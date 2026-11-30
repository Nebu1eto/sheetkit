import { type DateValue, SheetData, type SheetDataCellValue, Workbook } from '@sheetkit/browser';
import type { SheetPreview, WorkerRequest, WorkerResponse } from './protocol.js';

/** Rows of the first sheet that the page shows. */
const PREVIEW_ROWS = 10;

function isDateValue(value: SheetDataCellValue): value is DateValue {
  return typeof value === 'object' && value !== null;
}

function formatCell(value: SheetDataCellValue): string {
  if (value === null) return '';

  if (isDateValue(value)) return value.iso ?? String(value.serial);

  return String(value);
}

/** Read the first rows of `sheet` through the buffer reader, which decodes cells on demand. */
function previewSheet(workbook: Workbook, sheet: string): SheetPreview {
  const data = new SheetData(workbook.getRowsBufferV2(sheet));
  const rows: string[][] = [];
  const lastRow = Math.min(data.maxRow, data.minRow + PREVIEW_ROWS - 1);

  for (let row = data.minRow; data.rowCount > 0 && row <= lastRow; row++) {
    rows.push(data.getRow(row).map(formatCell));
  }

  return { name: sheet, firstRow: data.minRow, firstColumn: data.minCol, rows };
}

/** Build a small workbook and return its bytes in a buffer the worker may transfer. */
function createWorkbook(): ArrayBuffer {
  const workbook = new Workbook();

  workbook.setSheetData('Sheet1', [
    ['Product', 'Quantity', 'Price'],
    ['Apples', 12, 0.5],
    ['Pears', 7, 0.75],
    ['Plums', 30, 0.2],
  ]);

  workbook.setCellValue('Sheet1', 'A5', 'Total');

  workbook.setCellFormula('Sheet1', 'C5', 'SUMPRODUCT(B2:B4,C2:C4)');

  // The returned bytes can be a view of WebAssembly memory, which cannot be
  // transferred, so copy them into a buffer of their own.
  return workbook.writeBufferSync().slice().buffer;
}

function reply(message: WorkerResponse, transfer: Transferable[] = []): void {
  self.postMessage(message, { transfer });
}

self.onmessage = (event: MessageEvent<WorkerRequest>) => {
  try {
    if (event.data.type === 'create') {
      const bytes = createWorkbook();

      reply({ type: 'created', bytes }, [bytes]);

      return;
    }

    const workbook = Workbook.openBufferSync(new Uint8Array(event.data.bytes));
    const { sheetNames } = workbook;

    reply({ type: 'opened', sheetNames, preview: previewSheet(workbook, sheetNames[0] ?? '') });
  } catch (error) {
    reply({ type: 'failed', message: String(error) });
  }
};

// SheetKit has finished loading once this line runs. A message posted before
// the handler above was set would have been lost, so the page waits for this.
reply({ type: 'ready' });
