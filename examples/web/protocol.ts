/** Messages between the page (`main.ts`) and the SheetKit worker (`worker.ts`). */

/** A request from the page. Workbook bytes travel as transferred `ArrayBuffer`s. */
export type WorkerRequest = { type: 'open'; bytes: ArrayBuffer } | { type: 'create' };

/** The first rows of one sheet, with every cell already formatted as text. */
export interface SheetPreview {
  name: string;
  /** 1-based worksheet row of `rows[0]`. */
  firstRow: number;
  /** 1-based worksheet column of `rows[n][0]`. */
  firstColumn: number;
  rows: string[][];
}

/** A reply from the worker. `ready` comes once, after SheetKit has loaded. */
export type WorkerResponse =
  | { type: 'ready' }
  | { type: 'opened'; sheetNames: string[]; preview: SheetPreview }
  | { type: 'created'; bytes: ArrayBuffer }
  | { type: 'failed'; message: string };
