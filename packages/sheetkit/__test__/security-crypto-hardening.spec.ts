import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';
import { captureError, captureRejection } from './helpers/errors.js';

const fixtureDirectory = join(
  dirname(fileURLToPath(import.meta.url)),
  '../../../crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0',
);

const fixturePassword = 'Password1234_';
const agileFixture = readFileSync(join(fixtureDirectory, 'agile-password.xlsx'));
const standardFixture = readFileSync(join(fixtureDirectory, 'standard-password.docx'));
const unpairedSurrogate = /unpaired UTF-16 surrogate/;
const standardRejected = /Standard Encryption has no integrity check/;

describe('password strings with unpaired surrogates', () => {
  let directory: string;

  beforeEach(() => {
    directory = mkdtempSync(join(tmpdir(), 'sheetkit-crypto-'));
  });

  afterEach(() => {
    rmSync(directory, { recursive: true, force: true });
  });

  it('rejects them on save instead of encrypting with U+FFFD', async () => {
    const workbook = new Workbook();
    const path = join(directory, 'lone.xlsx');

    for (const password of ['\uD800x', 'x\uDFFF', '\uDBFF']) {
      expect(captureError(() => workbook.saveWithPasswordSync(path, password)).message).toMatch(
        unpairedSurrogate,
      );
      expect((await captureRejection(workbook.saveWithPassword(path, password))).message).toMatch(
        unpairedSurrogate,
      );
    }
  });

  it('rejects them on every open entry point', async () => {
    const path = join(directory, 'agile.xlsx');
    new Workbook().saveWithPasswordSync(path, fixturePassword);
    const password = '\uD800x';

    for (const error of [
      captureError(() => Workbook.openWithPasswordSync(path, password)),
      captureError(() => Workbook.openBufferWithPasswordSync(agileFixture, password)),
      await captureRejection(Workbook.openWithPassword(path, password)),
      await captureRejection(Workbook.openBufferWithPassword(agileFixture, password)),
    ]) {
      expect(error.message).toMatch(unpairedSurrogate);
    }
  });

  it('keeps well-formed passwords outside the BMP distinct from U+FFFD', () => {
    const path = join(directory, 'pair.xlsx');
    const workbook = new Workbook();
    workbook.setCellValue('Sheet1', 'A1', 'pair');
    workbook.saveWithPasswordSync(path, '\uD83D\uDE00pw');

    expect(Workbook.openWithPasswordSync(path, '\uD83D\uDE00pw').getCellValue('Sheet1', 'A1')).toBe(
      'pair',
    );
    expect(captureError(() => Workbook.openWithPasswordSync(path, '\uFFFDpw')).message).toBe(
      'incorrect password',
    );
  });
});

describe('encryption scheme', () => {
  it('reports the scheme of the opened container', async () => {
    expect(Workbook.openBufferWithPasswordSync(agileFixture, fixturePassword).encryptionType).toBe(
      'agile',
    );
    expect(
      (await Workbook.openBufferWithPassword(agileFixture, fixturePassword)).encryptionType,
    ).toBe('agile');
    expect(new Workbook().encryptionType).toBeNull();
    const plain = new Workbook().writeBufferSync();
    expect(Workbook.openBufferSync(plain).encryptionType).toBeNull();
  });

  it('refuses Standard Encryption before password checks when required', async () => {
    const strict = { requireAuthenticatedEncryption: true };

    for (const password of [fixturePassword, 'wrong password']) {
      expect(
        captureError(() => Workbook.openBufferWithPasswordSync(standardFixture, password, strict))
          .message,
      ).toMatch(standardRejected);
      expect(
        (await captureRejection(Workbook.openBufferWithPassword(standardFixture, password, strict)))
          .message,
      ).toMatch(standardRejected);
    }

    expect(
      Workbook.openBufferWithPasswordSync(agileFixture, fixturePassword, strict).encryptionType,
    ).toBe('agile');
  });

  it('keeps accepting Standard Encryption by default', () => {
    // The Standard fixture is a .docx, so the default open decrypts it and
    // fails later while reading it as a workbook, not on the scheme check.
    const error = captureError(() =>
      Workbook.openBufferWithPasswordSync(standardFixture, fixturePassword),
    );

    expect(error.message).not.toMatch(standardRejected);
    expect(
      captureError(() => Workbook.openBufferWithPasswordSync(standardFixture, 'wrong password'))
        .message,
    ).toBe('incorrect password');
  });
});
