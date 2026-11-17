import { Workbook } from '../../index.js';

/**
 * An empty workbook with one sheet "Sheet1", opened from a buffer with the
 * default options, so it is untrusted. `new Workbook()` is trusted.
 */
export function untrustedWorkbook(): Workbook {
  return Workbook.openBufferSync(new Workbook().writeBufferSync());
}
