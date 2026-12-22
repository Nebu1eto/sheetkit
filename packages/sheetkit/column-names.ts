/**
 * Letters of the 1-based column number `n`; '' for 0 and below.
 *
 * @internal
 */
export function columnNumberToName(n: number): string {
  let name = '';
  let num = n;

  while (num > 0) {
    num--;
    name = String.fromCharCode(65 + (num % 26)) + name;
    num = Math.floor(num / 26);
  }

  return name;
}

/**
 * Column letters by 0-based column index, filled by {@link cachedColumnName}.
 * A hot loop may index it directly after one call for its last column.
 *
 * @internal
 */
export const columnNameCache: string[] = [];

/**
 * Like {@link columnNumberToName}, but keeps the letters of every column up to
 * `n`. Call it only with column numbers bounded by a validated row buffer.
 *
 * @internal
 */
export function cachedColumnName(n: number): string {
  if (n <= 0) return '';

  for (let next = columnNameCache.length + 1; next <= n; next++) {
    columnNameCache.push(columnNumberToName(next));
  }

  return columnNameCache[n - 1];
}
