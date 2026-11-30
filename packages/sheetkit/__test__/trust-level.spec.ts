import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { isResourceLimitError, type OpenOptions, Workbook } from '../index.js';
import { isWasmBinding } from './helpers/binding.js';
import { withForeignField } from './helpers/contract-violation.js';
import { captureError, captureRejection } from './helpers/errors.js';
import { untrustedWorkbook } from './helpers/trust.js';

const PASSWORD = 'trust-level';
// The Display text of the Rust errors (Error::InvalidArgument).

const LOWERING_ERROR =
  'invalid argument: workbook trust cannot be lowered from trusted to untrusted';

const INVALID_TRUST_ERROR = 'invalid argument: trust must be trusted or untrusted';

/** The view of `setTrust` that untyped JavaScript callers have: any string. */
interface UntypedTrustSetter {
  setTrust(level: string): void;
}

let directory = '';
let plainPath = '';
let encryptedPath = '';
let plainBuffer = Buffer.alloc(0);
let encryptedBuffer = Buffer.alloc(0);

beforeAll(() => {
  directory = mkdtempSync(join(tmpdir(), 'sheetkit-trust-level-'));
  plainPath = join(directory, 'plain.xlsx');
  encryptedPath = join(directory, 'encrypted.xlsx');
  const source = new Workbook();
  source.setCellValue('Sheet1', 'A1', 'value');
  source.saveSync(plainPath);
  source.saveWithPasswordSync(encryptedPath, PASSWORD);
  plainBuffer = readFileSync(plainPath);
  encryptedBuffer = readFileSync(encryptedPath);
});

afterAll(() => {
  if (directory !== '') rmSync(directory, { recursive: true, force: true });
});

/** Every open function, each called with the given options. */
function openers(): Array<[string, (options?: OpenOptions) => Workbook | Promise<Workbook>]> {
  return [
    ['openSync', (options) => Workbook.openSync(plainPath, options)],
    ['open', (options) => Workbook.open(plainPath, options)],
    ['openBufferSync', (options) => Workbook.openBufferSync(plainBuffer, options)],
    ['openBuffer', (options) => Workbook.openBuffer(plainBuffer, options)],
    [
      'openWithPasswordSync',
      (options) => Workbook.openWithPasswordSync(encryptedPath, PASSWORD, options),
    ],
    ['openWithPassword', (options) => Workbook.openWithPassword(encryptedPath, PASSWORD, options)],
    [
      'openBufferWithPasswordSync',
      (options) => Workbook.openBufferWithPasswordSync(encryptedBuffer, PASSWORD, options),
    ],
    [
      'openBufferWithPassword',
      (options) => Workbook.openBufferWithPassword(encryptedBuffer, PASSWORD, options),
    ],
  ];
}

describe('workbook trust level', () => {
  it('is trusted for a new workbook', () => {
    expect(new Workbook().trust).toBe('trusted');
  });

  it('defaults to untrusted for every open function and honors trust: trusted', async () => {
    for (const [name, open] of openers()) {
      const untrusted = await open();
      expect(untrusted.trust, name).toBe('untrusted');
      expect(untrusted.getCellValue('Sheet1', 'A1'), name).toBe('value');

      expect((await open({ trust: 'untrusted' })).trust, name).toBe('untrusted');

      const trusted = await open({ trust: 'trusted' });
      expect(trusted.trust, name).toBe('trusted');
      expect(trusted.getCellValue('Sheet1', 'A1'), name).toBe('value');
    }
  });

  it('rejects an invalid trust option with the Rust error text', async () => {
    for (const [name, open] of openers()) {
      const invalid: OpenOptions = withForeignField({}, 'trust', 'Trusted');
      const error = await captureRejection(Promise.resolve().then(() => open(invalid)));

      expect(error.message, name).toBe(INVALID_TRUST_ERROR);
    }
  });

  it('raises an untrusted workbook and lifts its default limits', () => {
    const workbook = untrustedWorkbook();
    workbook.setCellValue('Sheet1', 'A1', 1);
    const aboveUntrustedCeiling = { limits: { maxCells: 100_000_001 } };

    expect(
      isResourceLimitError(
        captureError(() => workbook.getRowsBufferV2('Sheet1', aboveUntrustedCeiling)),
      ),
    ).toBe(true);

    workbook.setTrust('trusted');

    expect(workbook.trust).toBe('trusted');
    expect(workbook.getRowsBufferV2('Sheet1', aboveUntrustedCeiling).length).toBeGreaterThan(0);
  });

  it('keeps limits set explicitly at open after raising', () => {
    const source = new Workbook();

    for (let row = 1; row <= 512; row++) source.setCellValue('Sheet1', `A${row}`, row);

    const workbook = Workbook.openBufferSync(source.writeBufferSync(), {
      readMode: 'lazy',
      maxXmlPartBytes: 4_096,
    });

    workbook.setTrust('trusted');
    const error = captureError(() => workbook.getCellValue('Sheet1', 'A1'));

    expect(isResourceLimitError(error)).toBe(true);

    if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');
    expect(error.dimension).toBe('xml_bytes');
    expect(error.limit).toBe(4_096n);
  });

  it('treats the same level as a no-op', () => {
    const trusted = new Workbook();
    trusted.setTrust('trusted');
    expect(trusted.trust).toBe('trusted');

    const untrusted = untrustedWorkbook();
    untrusted.setTrust('untrusted');
    expect(untrusted.trust).toBe('untrusted');
  });

  it('refuses to lower trust and leaves the workbook unchanged', () => {
    const workbook = new Workbook();

    expect(() => workbook.setTrust('untrusted')).toThrow(LOWERING_ERROR);
    expect(captureError(() => workbook.setTrust('untrusted')).message).toBe(LOWERING_ERROR);
    expect(workbook.trust).toBe('trusted');
  });

  it('rejects an invalid level with the Rust error text', () => {
    const workbook = untrustedWorkbook();
    const untyped: UntypedTrustSetter = workbook;

    for (const level of ['Trusted', '', 'none']) {
      const error = captureError(() => untyped.setTrust(level));

      expect(error.message).toBe(INVALID_TRUST_ERROR);
    }

    expect(workbook.trust).toBe('untrusted');
  });

  // WebAssembly runs writeBuffer() to completion before it returns, so no save is ever pending.
  it.skipIf(isWasmBinding)('cannot change trust while an async save is in progress', async () => {
    const workbook = untrustedWorkbook();
    const pending = workbook.writeBuffer();

    // The pending save holds a native borrow, so every mutation is refused.
    expect(() => workbook.setTrust('trusted')).toThrow('cannot be borrowed mutably');
    expect(workbook.trust).toBe('untrusted');

    await pending;
    workbook.setTrust('trusted');
    expect(workbook.trust).toBe('trusted');
  });

  it('still enforces explicit per-call limits on a trusted workbook', () => {
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', 'a value longer than ten bytes');

    const error = captureError(() => workbook.toCSV('Sheet1', { limits: { maxOutputBytes: 10 } }));

    expect(isResourceLimitError(error)).toBe(true);

    if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');
    expect(error.dimension).toBe('output_bytes');
    expect(error.limit).toBe(10n);
    expect(error.message).not.toContain('trusted source');
  });
});
