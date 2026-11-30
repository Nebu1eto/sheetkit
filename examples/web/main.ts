import type { SheetPreview, WorkerRequest, WorkerResponse } from './protocol.js';

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function element<T extends HTMLElement>(selector: string, type: new () => T): T {
  const found = document.querySelector(selector);

  if (!(found instanceof type)) throw new Error(`Missing element ${selector}`);

  return found;
}

const fileInput = element('#file', HTMLInputElement);
const createButton = element('#create', HTMLButtonElement);
const status = element('#status', HTMLElement);
const sheetList = element('#sheets', HTMLUListElement);
const previewTable = element('#preview', HTMLTableElement);

// SheetKit loads only in the worker, so the page never blocks on it.
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

function send(request: WorkerRequest, transfer: Transferable[] = []): void {
  fileInput.disabled = true;

  createButton.disabled = true;

  worker.postMessage(request, transfer);
}

function columnName(column: number): string {
  let name = '';

  for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) {
    name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
  }

  return name;
}

function showPreview(sheetNames: string[], preview: SheetPreview): void {
  sheetList.replaceChildren(
    ...sheetNames.map((name) => {
      const item = document.createElement('li');

      item.textContent = name;

      return item;
    }),
  );

  const width = Math.max(0, ...preview.rows.map((row) => row.length));
  const header = document.createElement('tr');

  header.append(document.createElement('th'));

  for (let column = 0; column < width; column++) {
    const cell = document.createElement('th');

    cell.textContent = columnName(preview.firstColumn + column);

    header.append(cell);
  }

  const body = preview.rows.map((row, index) => {
    const line = document.createElement('tr');
    const label = document.createElement('th');

    label.textContent = String(preview.firstRow + index);

    line.append(label);

    for (let column = 0; column < width; column++) {
      const cell = document.createElement('td');

      cell.textContent = row[column] ?? '';

      line.append(cell);
    }

    return line;
  });

  previewTable.replaceChildren(header, ...body);
}

function download(bytes: ArrayBuffer, name: string): void {
  const url = URL.createObjectURL(new Blob([bytes], { type: XLSX_TYPE }));
  const link = document.createElement('a');

  link.href = url;

  link.download = name;

  link.click();

  URL.revokeObjectURL(url);
}

worker.onmessage = (event: MessageEvent<WorkerResponse>) => {
  const message = event.data;

  fileInput.disabled = false;

  createButton.disabled = false;

  switch (message.type) {
    case 'ready':
      status.textContent = 'Ready.';
      break;
    case 'opened':
      showPreview(message.sheetNames, message.preview);

      status.textContent = `Opened ${message.sheetNames.length} sheet(s); showing ${message.preview.name}.`;
      break;
    case 'created':
      download(message.bytes, 'sheetkit-example.xlsx');

      status.textContent = `Created sheetkit-example.xlsx (${message.bytes.byteLength} bytes).`;
      break;
    case 'failed':
      status.textContent = `Error: ${message.message}`;
      break;
  }
};

// A worker that fails to load, for example when the module cannot be fetched,
// never sends `ready`.
worker.addEventListener('error', (event) => {
  status.textContent = `The worker failed to load: ${event.message}`;
});

fileInput.addEventListener('change', async () => {
  const file = fileInput.files?.[0];

  if (file === undefined) return;

  const bytes = await file.arrayBuffer();

  status.textContent = `Opening ${file.name}...`;

  send({ type: 'open', bytes }, [bytes]);
});

createButton.addEventListener('click', () => {
  status.textContent = 'Creating a workbook...';

  send({ type: 'create' });
});
