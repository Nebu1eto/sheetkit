import {
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { Workbook } from '../index.js';

function sampleWorkbook(): Workbook {
  const workbook = new Workbook();
  workbook.setCellValue('Sheet1', 'A1', 'saved');

  return workbook;
}

describe('save destinations', () => {
  let directory: string;

  beforeEach(() => {
    directory = mkdtempSync(join(tmpdir(), 'sheetkit-save-fs-'));
  });

  afterEach(() => {
    rmSync(directory, { recursive: true, force: true });
  });

  it.skipIf(process.platform === 'win32')(
    'refuses a link whose target is not a workbook of the same format',
    async () => {
      const settings = join(directory, 'settings.conf');
      writeFileSync(settings, 'important=1\n');
      const link = join(directory, 'report.xlsx');
      symlinkSync(settings, link);
      const dangling = join(directory, 'report2.xlsx');
      symlinkSync(join(directory, 'book.xlsm'), dangling);
      const workbook = sampleWorkbook();

      expect(() => workbook.saveSync(link)).toThrow(
        /whose extension is not of the same workbook format/,
      );
      await expect(workbook.save(dangling)).rejects.toThrow(/whose extension is not of the same/);
      expect(readFileSync(settings, 'utf8')).toBe('important=1\n');
      expect(readdirSync(directory).sort()).toEqual([
        'report.xlsx',
        'report2.xlsx',
        'settings.conf',
      ]);

      const real = join(directory, 'real.xlsx');
      const good = join(directory, 'good.xlsx');
      symlinkSync(real, good);
      await workbook.save(good);
      expect(Workbook.openSync(real).getCellValue('Sheet1', 'A1')).toBe('saved');
    },
  );

  it.skipIf(process.platform === 'win32')(
    'followSymlinks: false refuses any symbolic link destination',
    async () => {
      const real = join(directory, 'real.xlsx');
      writeFileSync(real, 'old');
      const link = join(directory, 'link.xlsx');
      symlinkSync(real, link);
      const workbook = sampleWorkbook();
      const options = { followSymlinks: false };

      expect(() => workbook.saveSync(link, undefined, options)).toThrow(/symbolic link/);
      await expect(workbook.save(link, undefined, options)).rejects.toThrow(/symbolic link/);
      expect(() => workbook.saveWithPasswordSync(link, 'secret', undefined, options)).toThrow(
        /symbolic link/,
      );
      await expect(workbook.saveWithPassword(link, 'secret', undefined, options)).rejects.toThrow(
        /symbolic link/,
      );
      expect(readFileSync(real, 'utf8')).toBe('old');

      const plain = join(directory, 'plain.xlsx');
      workbook.saveSync(plain, undefined, options);
      await workbook.save(plain, undefined, { followSymlinks: false, durable: true });
      expect(Workbook.openSync(plain).getCellValue('Sheet1', 'A1')).toBe('saved');
    },
  );

  it('refuses a destination that is not a regular file', async () => {
    const folder = join(directory, 'folder.xlsx');
    mkdirSync(folder);

    await expect(sampleWorkbook().save(folder)).rejects.toThrow(/is not a regular file/);
    expect(readdirSync(directory)).toEqual(['folder.xlsx']);
  });
});

describe('StreamWriter spool lifecycle', () => {
  let directory: string;
  let previousTmpdir: string | undefined;

  beforeEach(() => {
    directory = mkdtempSync(join(tmpdir(), 'sheetkit-spool-'));
    previousTmpdir = process.env.TMPDIR;
    process.env.TMPDIR = directory;
  });

  afterEach(() => {
    if (previousTmpdir === undefined) {
      delete process.env.TMPDIR;
    } else {
      process.env.TMPDIR = previousTmpdir;
    }

    rmSync(directory, { recursive: true, force: true });
  });

  it('keeps row spools out of the temporary directory', async () => {
    const workbook = new Workbook();
    const writer = workbook.newStreamWriter('Streamed');

    for (let row = 1; row <= 2000; row++) {
      writer.writeRow(row, ['some text ' + row, row]);
    }

    expect(readdirSync(directory)).toEqual([]);

    workbook.applyStreamWriter(writer);
    const output = join(directory, 'out.xlsx');
    await workbook.save(output);
    expect(readdirSync(directory)).toEqual(['out.xlsx']);
    const reopened = await Workbook.open(output);
    expect(reopened.getCellValue('Streamed', 'A2000')).toBe('some text 2000');
  });

  it('close and Symbol.dispose release a writer without applying it', () => {
    const workbook = new Workbook();
    const writer = workbook.newStreamWriter('Discarded');
    writer.writeRow(1, ['row']);

    writer.close();
    writer.close();
    expect(() => writer.writeRow(2, ['late'])).toThrow(/already consumed/);
    expect(() => workbook.applyStreamWriter(writer)).toThrow(/already consumed/);
    expect(workbook.sheetNames).toEqual(['Sheet1']);

    const disposed = workbook.newStreamWriter('Disposed');
    disposed.writeRow(1, ['row']);
    disposed[Symbol.dispose]();
    expect(() => disposed.sheetName).toThrow(/already consumed/);

    const applied = workbook.newStreamWriter('Applied');
    applied.writeRow(1, ['row']);
    workbook.applyStreamWriter(applied);
    applied.close();
    expect(workbook.sheetNames).toEqual(['Sheet1', 'Applied']);
  });
});
