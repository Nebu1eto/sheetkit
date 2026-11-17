import { describe, expect, it } from 'vitest';
import { isResourceLimitError, type ResourceLimitError, SheetData, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';
import { readZip, writeZip } from './helpers/zip.js';

const HINT =
  '; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted';

/**
 * The Display text of the Rust error for the same case; the binding's Rust
 * unit test entry_count_hint_matches_the_node_message asserts it too.
 */
const ENTRY_COUNT_MESSAGE =
  'resource limit exceeded: operation=workbook_open category=archive dimension=entry_count ' +
  'limit=4096 observed=4097 stage=inspect' +
  HINT;

/** A valid one-sheet package padded with small XML entries to the given total. */
function packageWithEntries(total: number): Buffer {
  const entries = readZip(new Workbook().writeBufferSync());

  const padding = Array.from({ length: total - entries.length }, (_, index) => ({
    name: `customXml/padding${index}.xml`,
    data: Buffer.from('<padding/>'),
  }));

  return writeZip([...entries, ...padding]);
}

function resourceError(action: () => void): ResourceLimitError {
  const error = captureError(action);

  expect(isResourceLimitError(error)).toBe(true);

  if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');

  return error;
}

describe('trust hint on resource limit errors', () => {
  const data = packageWithEntries(4_097);

  it('suggests trust when the default entry count is exceeded', () => {
    const error = resourceError(() => Workbook.openBufferSync(data));

    expect(error.dimension).toBe('entry_count');
    expect(error.limit).toBe(4_096n);
    expect(error.message).toBe(ENTRY_COUNT_MESSAGE);
  });

  it('suggests trust for an explicit limit equal to the untrusted default', () => {
    const error = resourceError(() => Workbook.openBufferSync(data, { maxZipEntries: 4_096 }));

    expect(error.message).toBe(ENTRY_COUNT_MESSAGE);

    // maxZipEntries is always explicit, so trust does not lift it.
    const trusted = resourceError(() =>
      Workbook.openBufferSync(data, { maxZipEntries: 4_096, trust: 'trusted' }),
    );

    expect(trusted.message).toBe(ENTRY_COUNT_MESSAGE);
  });

  it('does not suggest trust for a limit other than the default', () => {
    const error = resourceError(() => Workbook.openBufferSync(data, { maxZipEntries: 100 }));

    expect(error.limit).toBe(100n);
    expect(error.message).not.toContain(HINT);
    expect(error.message.endsWith('stage=inspect')).toBe(true);
  });

  it('opens the package when trusted without an explicit limit', () => {
    const workbook = Workbook.openBufferSync(data, { trust: 'trusted' });

    expect(workbook.trust).toBe('trusted');
    expect(workbook.sheetNames).toEqual(['Sheet1']);
  });

  it('suggests trust for the default positional decoding limit', () => {
    const workbook = new Workbook();

    // With A1 occupied, 611 rows ending in column XFD span 10,010,624
    // positional cells.
    workbook.setCellValue('Sheet1', 'A1', 0);

    for (let row = 1; row <= 611; row++) workbook.setCellValue('Sheet1', `XFD${row}`, row);

    const buffer = workbook.getRowsBufferV2('Sheet1');
    const error = resourceError(() => new SheetData(buffer).toArray());

    expect(error.dimension).toBe('cell_count');
    expect(error.limit).toBe(10_000_000n);
    expect(error.message).toBe(`resource limit exceeded during positional row decoding${HINT}`);

    const explicit = resourceError(() =>
      new SheetData(buffer, { maxPositionalCells: 1_000_000 }).toArray(),
    );

    expect(explicit.message).toBe('resource limit exceeded during positional row decoding');
    expect(new SheetData(buffer, { maxPositionalCells: Infinity }).toArray()).toHaveLength(611);
  });

  it('rejects an invalid positional limit', () => {
    for (const value of [0, -1, 1.5, Number.NaN]) {
      expect(() => new SheetData(null, { maxPositionalCells: value })).toThrow(
        'maxPositionalCells must be a positive safe integer or Infinity',
      );
    }
  });
});
