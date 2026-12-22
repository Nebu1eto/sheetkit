import type { Workbook } from '../../index.js';

/** The two row-buffer formats: the magic number of each and the method that writes it. */
export const WIRE_FORMATS = [
  {
    name: 'v1',
    magic: 0x534b5244,
    read: (workbook: Workbook, sheet: string): Buffer => workbook.getRowsBuffer(sheet),
  },
  {
    name: 'v2',
    magic: 0x534b5232,
    read: (workbook: Workbook, sheet: string): Buffer => workbook.getRowsBufferV2(sheet),
  },
];
