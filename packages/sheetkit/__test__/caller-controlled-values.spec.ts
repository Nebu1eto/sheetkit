import { afterEach, describe, expect, it } from 'vitest';
import { type CellValueInput, type JsRichTextRun, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';

type CellRow = CellValueInput[];

/** The argument of a call whose value need not match the declared type. */
interface UntypedCall {
  row: CellRow;
}

/** Every method that takes an array of cell values, and how it writes one row. */
const ROW_WRITERS: ReadonlyArray<
  readonly [name: string, write: (workbook: Workbook, row: CellRow) => void]
> = [
  ['setRowValues', (workbook, row) => workbook.setRowValues('Sheet1', 1, 'A', row)],
  ['setSheetData', (workbook, row) => workbook.setSheetData('Sheet1', [row])],
  ['writeRow', (workbook, row) => stream(workbook, (writer) => writer.writeRow(1, row))],
  ['writeRows', (workbook, row) => stream(workbook, (writer) => writer.writeRows(1, [row]))],
  [
    'writeRowWithStyle',
    (workbook, row) => stream(workbook, (writer) => writer.writeRowWithStyle(1, row, 0)),
  ],
];

/** Fill the sheet "Streamed" with a stream writer. */
function stream(
  workbook: Workbook,
  write: (writer: ReturnType<Workbook['newStreamWriter']>) => void,
): void {
  const writer = workbook.newStreamWriter('Streamed');

  write(writer);
  workbook.applyStreamWriter(writer);
}

/** The values of the first row that was written, on whichever sheet. */
function writtenRow(workbook: Workbook): CellValueInput[] {
  // The rows of a stream writer can be read only after a save.
  const reopened = Workbook.openBufferSync(workbook.writeBufferSync());
  const sheet = reopened.sheetNames.at(-1) ?? 'Sheet1';
  const [row = {}] = reopened.toJSON(sheet, { header: false });

  return Object.values(row);
}

/** Replace every array method and iterator that could supply other elements. */
function overrideMethods<Element>(elements: Element[], replacement: Element[]): Element[] {
  for (const key of ['map', 'slice', 'concat', 'values', Symbol.iterator] as const) {
    Object.defineProperty(elements, key, {
      value: () =>
        key === 'values' || key === Symbol.iterator ? replacement.values() : replacement,
    });
  }

  return elements;
}

// Some tests write the shared prototypes on purpose, as prototype pollution
// elsewhere in an application would.
const objectPrototype = Object.getPrototypeOf({});
const arrayPrototype = Object.getPrototypeOf([]);

afterEach(() => {
  Reflect.deleteProperty(objectPrototype, 'value');
  Reflect.deleteProperty(arrayPrototype, 0);
});

describe('arrays of cell values', () => {
  it.each(ROW_WRITERS)('%s writes the elements, not what an override returns', (_name, write) => {
    const workbook = new Workbook();
    const inherited: CellValueInput = { type: 'formula', formula: 'replaced' };

    Object.setPrototypeOf(inherited, { type: 'formula', formula: '1+1' });
    Reflect.deleteProperty(inherited, 'type');
    Reflect.deleteProperty(inherited, 'formula');
    write(workbook, overrideMethods<CellValueInput>(['original', 2], [inherited, 'replacement']));

    expect(writtenRow(workbook)).toEqual(['original', 2]);
  });

  it('ignores an override of the outer array', () => {
    const rows = () => overrideMethods<CellRow>([['original']], [['replacement']]);
    const data = new Workbook();
    const streamed = new Workbook();
    const cells = new Workbook();

    data.setSheetData('Sheet1', rows());
    stream(streamed, (writer) => writer.writeRows(1, rows()));
    cells.setCellValues(
      'Sheet1',
      overrideMethods([{ cell: 'A1', value: 'original' }], [{ cell: 'A1', value: 'replacement' }]),
    );

    for (const workbook of [data, streamed, cells]) {
      expect(writtenRow(workbook)).toEqual(['original']);
    }
  });

  it.each(ROW_WRITERS)('%s does not run a species constructor', (_name, write) => {
    let created = 0;

    class Row extends Array<CellValueInput> {
      static get [Symbol.species](): ArrayConstructor {
        created += 1;

        return Array;
      }
    }

    const workbook = new Workbook();
    const row = new Row();

    row.push('original');
    write(workbook, row);

    expect(writtenRow(workbook)).toEqual(['original']);
    expect(created).toBe(0);
  });

  it.each(ROW_WRITERS)('%s reads the length and each element once', (_name, write) => {
    const reads = new Map<string | symbol, number>();

    const row = new Proxy<CellRow>(['a', 'b'], {
      get(target, key): CellValueInput | number | undefined {
        reads.set(key, (reads.get(key) ?? 0) + 1);

        return key === 'length' ? target.length : target[Number(key)];
      },
    });

    const workbook = new Workbook();

    write(workbook, row);

    expect(writtenRow(workbook)).toEqual(['a', 'b']);
    expect([...reads]).toEqual([
      ['length', 1],
      ['0', 1],
      ['1', 1],
    ]);
  });

  it.each(ROW_WRITERS)('%s refuses values that are not a dense array', (_name, write) => {
    const sparse: CellRow = ['a'];

    sparse[2] = 'c';
    Object.defineProperty(arrayPrototype, 0, {
      value: { type: 'formula', formula: '1+1' },
      configurable: true,
      writable: true,
    });
    const inheritedElement: CellRow = [];

    inheritedElement.length = 1;

    for (const row of [sparse, inheritedElement]) {
      const workbook = new Workbook();

      expect(() => write(workbook, row)).toThrow(TypeError);
      expect(workbook.getRows('Sheet1')).toEqual([]);
    }

    for (const row of [new Float64Array([1]), new Set(['a']), { length: 1, 0: 'a' }, 'a', null]) {
      const workbook = new Workbook();
      const untyped: UntypedCall = { row: [] };

      Reflect.set(untyped, 'row', row);
      expect(() => write(workbook, untyped.row)).toThrow('must be an array');
      expect(workbook.getRows('Sheet1')).toEqual([]);
    }
  });

  it('copies an option array with the length it had at the start', () => {
    const workbook = new Workbook();
    const runs: JsRichTextRun[] = [{ text: 'first' }];

    Object.defineProperty(runs, 0, {
      get(): JsRichTextRun {
        runs.push({ text: 'added' });

        return { text: 'first' };
      },
    });
    workbook.setCellRichText('Sheet1', 'A1', runs);

    expect(workbook.getCellRichText('Sheet1', 'A1')?.map(({ text }) => text)).toEqual(['first']);
  });
});

describe('cell value objects', () => {
  it.each(ROW_WRITERS)('%s runs no inherited getter', (_name, write) => {
    const message = 'cell value objects must have own "type" and "formula" or "serial" properties';

    for (const key of ['type', 'formula', 'serial']) {
      const value: CellValueInput = { type: 'formula', formula: '1+1' };
      let reads = 0;

      Reflect.deleteProperty(value, 'type');
      Object.setPrototypeOf(value, {
        get [key](): string {
          reads += 1;

          return 'formula';
        },
      });

      expect(captureError(() => write(new Workbook(), [value])).message, key).toBe(message);
      expect(() => new Workbook().setCellValue('Sheet1', 'A1', value), key).toThrow(message);
      expect(() => new Workbook().setCellValues('Sheet1', [{ cell: 'A1', value }]), key).toThrow(
        message,
      );
      expect(reads, key).toBe(0);
    }
  });

  it('decides on the type that it copied', () => {
    let reads = 0;

    const value: CellValueInput = {
      get type(): 'formula' {
        reads += 1;

        return 'formula';
      },
      formula: '1+1',
    };

    const workbook = new Workbook();

    workbook.setCellValue('Sheet1', 'A1', value);

    expect(reads).toBe(1);
    expect(workbook.getCellValue('Sheet1', 'A1')).toEqual({ type: 'formula', formula: '1+1' });
  });
});

describe('fromJSON accessors', () => {
  it('are refused when Object.prototype has a value property', () => {
    const accessorCell: Record<string, CellValueInput> = {};
    const accessorElement: Record<string, CellValueInput>[] = [];
    const formula: CellValueInput = { type: 'formula', formula: '2+2' };

    Object.defineProperty(accessorCell, 'a', { get: () => 'x', enumerable: true });
    Object.defineProperty(accessorElement, 0, { get: () => ({ a: 'x' }), enumerable: true });
    Object.defineProperty(formula, 'formula', { get: () => '2+2', enumerable: true });

    const cases = [
      { value: 'inherited', data: [accessorCell] },
      { value: '1+1', data: [{ a: formula }] },
      { value: { a: 'inherited' }, data: accessorElement },
    ];

    for (const { value, data } of cases) {
      const workbook = new Workbook();

      Object.defineProperty(objectPrototype, 'value', {
        value,
        configurable: true,
        writable: true,
      });
      const error = captureError(() => workbook.fromJSON('Sheet1', data));

      Reflect.deleteProperty(objectPrototype, 'value');
      expect(error.message).toContain('data properties');
      expect(workbook.getRows('Sheet1')).toEqual([]);
    }
  });
});
