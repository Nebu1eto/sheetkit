import { describe, expect, it } from 'vitest';
import { isResourceLimitError, Workbook } from '../index.js';
import { captureError } from './helpers/errors.js';
import { untrustedWorkbook } from './helpers/trust.js';

// 66 references to one 4 MiB payload copy it 65 extra times (260 MiB), above
// the 256 MiB repeated getter output budget that the Rust getters enforce.
const PAYLOAD_CHARS = 4 * 1024 * 1024;
const OVER_BUDGET_REFERENCES = 66;

function expectOutputBudgetError(error: Error) {
  expect(isResourceLimitError(error)).toBe(true);

  if (!isResourceLimitError(error)) throw new Error('Expected a resource limit error');

  expect(error.code).toBe('resource_limit_exceeded');
  expect(error.operation).toBe('data_traverse');
  expect(error.category).toBe('output');
  expect(error.dimension).toBe('output_bytes');
  expect(error.stage).toBe('read');
  expect(error.observed).toBeGreaterThan(error.limit);
}

describe('feature getter output budget', () => {
  it('rejects one long comment author shared by many comments when untrusted', () => {
    const author = 'A'.repeat(PAYLOAD_CHARS);
    const wb = untrustedWorkbook();

    for (let row = 1; row <= OVER_BUDGET_REFERENCES; row++) {
      wb.addComment('Sheet1', { cell: `A${row}`, author, text: 'x' });
    }

    expectOutputBudgetError(captureError(() => wb.getComments('Sheet1')));

    const small = untrustedWorkbook();

    for (let row = 1; row <= 3; row++) {
      small.addComment('Sheet1', { cell: `A${row}`, author, text: 'x' });
    }

    const comments = small.getComments('Sheet1');

    expect(comments).toHaveLength(3);
    expect(comments.every((comment) => comment.author === author)).toBe(true);
  });

  it('rejects one long person name shared by many threaded comments when untrusted', () => {
    const author = 'P'.repeat(PAYLOAD_CHARS);
    const wb = untrustedWorkbook();

    for (let row = 1; row <= OVER_BUDGET_REFERENCES; row++) {
      wb.addThreadedComment('Sheet1', `A${row}`, { author, text: 'x' });
    }

    expectOutputBudgetError(captureError(() => wb.getThreadedComments('Sheet1')));

    const one = wb.getThreadedCommentsByCell('Sheet1', 'A1');

    expect(one).toHaveLength(1);
    expect(one[0]?.author).toBe(author);
  });

  it('returns every shared comment author when trusted', () => {
    const author = 'A'.repeat(PAYLOAD_CHARS);
    const wb = new Workbook();

    for (let row = 1; row <= OVER_BUDGET_REFERENCES; row++) {
      wb.addComment('Sheet1', { cell: `A${row}`, author, text: 'x' });
    }

    const comments = wb.getComments('Sheet1');

    expect(comments).toHaveLength(OVER_BUDGET_REFERENCES);
    expect(comments.every((comment) => comment.author === author)).toBe(true);
  });

  it('returns every shared threaded comment person when trusted', () => {
    const author = 'P'.repeat(PAYLOAD_CHARS);
    const wb = new Workbook();

    for (let row = 1; row <= OVER_BUDGET_REFERENCES; row++) {
      wb.addThreadedComment('Sheet1', `A${row}`, { author, text: 'x' });
    }

    const threads = wb.getThreadedComments('Sheet1');

    expect(threads).toHaveLength(OVER_BUDGET_REFERENCES);
    expect(threads.every((thread) => thread.author === author)).toBe(true);
  });
});
