import { describe, expect, it } from 'vitest';
import {
  type CellValueInput,
  type DateValueInput,
  type FormulaValueInput,
  type JsRichTextRun,
  Workbook,
} from '../index.js';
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

type PropertyMap = Record<string | number, PropertyDescriptor>;

/** Run `action` while `prototype` has additional properties, as after prototype pollution. */
function withPolluted<Result>(
  prototype: typeof objectPrototype,
  properties: PropertyMap,
  action: () => Result,
): Result {
  try {
    Object.defineProperties(prototype, properties);

    return action();
  } finally {
    for (const key of Object.keys(properties)) Reflect.deleteProperty(prototype, key);
  }
}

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
    const inheritedElement: CellRow = [];

    inheritedElement.length = 1;

    for (const row of [sparse, inheritedElement]) {
      const workbook = new Workbook();

      withPolluted(
        arrayPrototype,
        {
          0: { value: { type: 'formula', formula: '1+1' }, configurable: true, writable: true },
        },
        () => expect(() => write(workbook, row)).toThrow(TypeError),
      );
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

      // A null prototype, because the polluted key is a descriptor field.
      const inherited = Object.assign(Object.create(null), {
        value,
        configurable: true,
        writable: true,
      });

      const error = withPolluted(objectPrototype, { value: inherited }, () =>
        captureError(() => workbook.fromJSON('Sheet1', data)),
      );

      expect(error.message).toContain('data properties');
      expect(workbook.getRows('Sheet1')).toEqual([]);
    }
  });
});

/** Every method that writes cell values; each writes `value` to one cell or more. */
const VALUE_WRITERS: ReadonlyArray<
  readonly [name: string, write: (workbook: Workbook, value: CellValueInput) => void]
> = [
  ['setCellValue', (workbook, value) => workbook.setCellValue('Sheet1', 'A1', value)],
  [
    'setCellValues',
    (workbook, value) =>
      workbook.setCellValues('Sheet1', [
        { cell: 'A1', value },
        { cell: 'B1', value },
      ]),
  ],
  ['fromJSON', (workbook, value) => workbook.fromJSON('Sheet1', [{ a: value, b: value }])],
  ...ROW_WRITERS.map(
    ([name, write]) =>
      [
        name,
        (workbook: Workbook, value: CellValueInput) => write(workbook, [value, value]),
      ] as const,
  ),
];

/** One value of every kind that the cell-writing methods accept. */
const VALUES = {
  text: 'plain',
  number: 1.5,
  boolean: true,
  empty: null,
  date: { type: 'date', serial: 45_000, iso: null },
  formula: { type: 'formula', formula: '1+1' },
  'text result': {
    type: 'formula',
    formula: '1+1',
    result: { valueType: 'string', value: 'cached' },
  },
  'date result': {
    type: 'formula',
    formula: '1+1',
    result: { valueType: 'date', date: { type: 'date', serial: 45_000 } },
  },
} satisfies Record<string, CellValueInput>;

const VALUE_KINDS = Object.entries<CellValueInput>(VALUES);

/** The cells of the last sheet after a save. */
function savedCells(workbook: Workbook): ReturnType<Workbook['getRows']> {
  const reopened = Workbook.openBufferSync(workbook.writeBufferSync());

  return reopened.getRows(reopened.sheetNames.at(-1) ?? 'Sheet1');
}

describe('a polluted Array.prototype', () => {
  /** Accessors for the first indexes that swallow a store and return a live formula. */
  function pollution(onUse: () => void) {
    const accessor: PropertyDescriptor = {
      configurable: true,
      get() {
        onUse();

        return { type: 'formula', formula: '123+123' };
      },
      set() {
        onUse();
      },
    };

    return { 0: accessor, 1: accessor, 2: accessor };
  }

  it('does not replace a converted cell with a formula', () => {
    const workbook = new Workbook();
    const row = ['plain'];

    withPolluted(
      arrayPrototype,
      {
        0: {
          configurable: true,
          set() {},
          get: () => ({ type: 'formula', formula: '123+123' }),
        },
      },
      () => workbook.setRowValues('Sheet1', 1, 'A', row),
    );

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('plain');
  });

  it.each(VALUE_WRITERS.filter(([name]) => name !== 'setCellValue'))(
    '%s writes every kind of value and runs no inherited accessor',
    (_name, write) => {
      for (const [kind, value] of VALUE_KINDS) {
        const expected = new Workbook();
        const actual = new Workbook();
        let uses = 0;

        write(expected, value);
        withPolluted(
          arrayPrototype,
          pollution(() => {
            uses += 1;
          }),
          () => write(actual, value),
        );

        expect(uses, kind).toBe(0);
        expect(savedCells(actual), kind).toEqual(savedCells(expected));
      }
    },
  );

  it('does not change the header row of fromJSON', () => {
    const workbook = new Workbook();

    withPolluted(
      arrayPrototype,
      pollution(() => {}),
      () => {
        workbook.fromJSON('Sheet1', [{ a: 1, b: 2 }], { header: ['b', 'a'] });
      },
    );

    expect(workbook.getCellValue('Sheet1', 'A1')).toBe('b');
    expect(workbook.getCellValue('Sheet1', 'B1')).toBe('a');
    expect(workbook.getCellValue('Sheet1', 'A2')).toBe(2);
  });

  it('does not change an array in an option object', () => {
    const workbook = new Workbook();
    let uses = 0;

    withPolluted(
      arrayPrototype,
      pollution(() => {
        uses += 1;
      }),
      () => {
        workbook.setCellRichText('Sheet1', 'A1', [{ text: 'first' }, { text: 'second' }]);
        workbook.setCellHyperlinks('Sheet1', [
          { cell: 'B1', linkType: 'external', target: 'https://example.com' },
        ]);
      },
    );

    expect(uses).toBe(0);
    expect(workbook.getCellRichText('Sheet1', 'A1')?.map(({ text }) => text)).toEqual([
      'first',
      'second',
    ]);
    expect(workbook.getCellHyperlink('Sheet1', 'B1')?.target).toBe('https://example.com');
  });

  it('is not consulted when a getter pollutes it in the middle of the copy', () => {
    for (const [name, write] of ROW_WRITERS) {
      const workbook = new Workbook();
      const row: CellRow = ['first', 'second', 'third'];
      let uses = 0;

      Object.defineProperty(row, 0, {
        get() {
          Object.defineProperties(
            arrayPrototype,
            pollution(() => {
              uses += 1;
            }),
          );

          return 'first';
        },
      });

      try {
        write(workbook, row);
      } finally {
        for (const index of [0, 1, 2]) Reflect.deleteProperty(arrayPrototype, index);
      }

      expect(uses, name).toBe(0);
      expect(writtenRow(workbook), name).toEqual(['first', 'second', 'third']);
    }
  });
});

describe('a property that disappears during the copy', () => {
  it('is not replaced by an inherited formula', () => {
    let inheritedReads = 0;

    const value: FormulaValueInput = {
      get type(): 'formula' {
        Reflect.deleteProperty(this, 'formula');

        return 'formula';
      },
      formula: '1+1',
    };

    Object.setPrototypeOf(value, {
      get formula() {
        inheritedReads += 1;

        return '99+1';
      },
    });
    const workbook = new Workbook();

    expect(() => workbook.setCellValue('Sheet1', 'A1', value)).toThrow(
      'cell value objects must have own "type" and "formula" properties',
    );
    expect(inheritedReads).toBe(0);
    expect(workbook.getCellValue('Sheet1', 'A1')).toBeNull();
  });

  /** A value whose `type` getter deletes `key`, which is also inherited. */
  function vanishing(value: DateValueInput | FormulaValueInput, key: string, onRead: () => void) {
    const { type, ...rest } = value;
    const inherited = Object.entries(value).find(([name]) => name === key)?.[1];

    const copy = {
      get type() {
        Reflect.deleteProperty(this, key);

        return type;
      },
      ...rest,
    };

    Object.setPrototypeOf(copy, {
      get [key]() {
        onRead();

        return inherited;
      },
    });

    return copy;
  }

  const setters = VALUE_WRITERS.filter(([name]) => name !== 'fromJSON');

  it.each(setters)('%s rejects a value without its payload', (_name, write) => {
    for (const [value, key] of [
      [VALUES.date, 'serial'],
      [VALUES.formula, 'formula'],
      [VALUES['text result'], 'formula'],
      [VALUES['date result'], 'formula'],
    ] as const) {
      const workbook = new Workbook();
      let reads = 0;

      const cell = vanishing(value, key, () => {
        reads += 1;
      });

      // SAFETY: the literal holds the properties of `value`, with a getter for `type`.
      expect(() => write(workbook, cell as CellValueInput)).toThrow(
        `cell value objects must have own "type" and "${key}" properties`,
      );
      expect(reads).toBe(0);
      expect(workbook.getRows('Sheet1')).toEqual([]);
    }
  });

  it.each(setters)('%s omits a cached result that vanished', (_name, write) => {
    const workbook = new Workbook();
    const expected = new Workbook();
    let reads = 0;

    write(expected, VALUES.formula);

    // One object for each cell: the getter deletes the result only once.
    const cell = vanishing(VALUES['text result'], 'result', () => {
      reads += 1;
    });

    // SAFETY: as above.
    write(workbook, cell as CellValueInput);

    expect(reads).toBe(0);
    expect(savedCells(workbook)).toEqual(savedCells(expected));
  });

  it('is omitted from an option object', () => {
    const workbook = new Workbook();

    const run: JsRichTextRun = {
      get text(): string {
        Reflect.deleteProperty(this, 'bold');

        return 'plain';
      },
      bold: true,
    };

    Object.setPrototypeOf(run, { bold: true });
    workbook.setCellRichText('Sheet1', 'A1', [run]);

    expect(workbook.getCellRichText('Sheet1', 'A1')?.[0]?.bold).not.toBe(true);
  });

  it('is refused as an element of a row, whatever Array.prototype has', () => {
    for (const shorten of [
      (row: CellRow) => Reflect.deleteProperty(row, 1),
      (row: CellRow) => {
        row.length = 1;
      },
    ]) {
      for (const [name, write] of ROW_WRITERS) {
        const row: CellRow = ['first', 'second'];

        Object.defineProperty(row, 0, {
          get() {
            shorten(row);

            return 'first';
          },
        });
        const workbook = new Workbook();

        withPolluted(arrayPrototype, { 1: { value: 'inherited', configurable: true } }, () =>
          expect(captureError(() => write(workbook, row)).message, name).toContain(
            'has no element at index 1',
          ),
        );
      }
    }
  });
});

describe('objects that a snapshot keeps by reference', () => {
  const message = 'cell value objects must not be Date objects or buffers';

  const references = (): [string, object][] => [
    ['Date', new Date(0)],
    ['Uint8Array', new Uint8Array(1)],
    ['ArrayBuffer', new ArrayBuffer(1)],
    ['DataView', new DataView(new ArrayBuffer(1))],
  ];

  it.each(VALUE_WRITERS.filter(([name]) => name !== 'fromJSON'))(
    '%s refuses them as a cell value',
    (_name, write) => {
      for (const [kind, reference] of references()) {
        for (const value of [VALUES.date, VALUES.formula]) {
          const workbook = new Workbook();

          // SAFETY: the object has every property that the type declares.
          const cell = Object.assign(reference, value) as CellValueInput;

          expect(() => write(workbook, cell), kind).toThrow(message);
          expect(workbook.getRows('Sheet1'), kind).toEqual([]);
        }
      }
    },
  );

  it.each(VALUE_WRITERS.filter(([name]) => name !== 'fromJSON'))(
    '%s refuses them in a cached result',
    (_name, write) => {
      for (const [kind, reference] of references()) {
        const { date } = VALUES['date result'].result;
        const result = Object.assign(reference, VALUES['text result'].result);
        const [, other = reference] = references().find(([name]) => name === kind) ?? [];

        for (const value of [
          { type: 'formula' as const, formula: '1+1', result },
          {
            type: 'formula' as const,
            formula: '1+1',
            result: { valueType: 'date' as const, date: Object.assign(other, date) },
          },
        ]) {
          const workbook = new Workbook();

          expect(() => write(workbook, value), kind).toThrow(message);
          expect(workbook.getRows('Sheet1'), kind).toEqual([]);
        }
      }
    },
  );

  it('does not take a cached result from the prototype of an array', () => {
    const workbook = new Workbook();
    const value: FormulaValueInput = { type: 'formula', formula: '1+1' };

    Reflect.set(value, 'result', []);
    withPolluted(
      objectPrototype,
      {
        valueType: { value: 'string', configurable: true },
        value: { value: 'inherited', configurable: true },
      },
      () =>
        expect(captureError(() => workbook.setCellValue('Sheet1', 'A1', value))).toBeInstanceOf(
          Error,
        ),
    );

    expect(workbook.getRows('Sheet1')).toEqual([]);
  });
});
