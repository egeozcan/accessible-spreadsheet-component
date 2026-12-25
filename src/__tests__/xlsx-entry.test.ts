// @vitest-environment node
import { describe, expect, it } from 'vitest';
import * as xlsx from '../xlsx.js';

describe('the Excel entry (y11n-spreadsheet/xlsx)', () => {
  it('has a small public face', () => {
    expect(Object.keys(xlsx).sort()).toEqual(['XlsxError', 'readXlsx', 'writeXlsx']);
  });

  it('works without a DOM, from bytes, buffers and files', async () => {
    expect(typeof (globalThis as { document?: unknown }).document).toBe('undefined');
    const { bytes, report } = await xlsx.writeXlsx({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'Sheet1', rows: 5, cols: 5, cells: { '0:0': { rawValue: '2' }, '1:0': { rawValue: '=A1*2' } } }] });
    expect(report).toEqual([]);
    const { buffer } = bytes.slice();
    for (const input of [bytes, buffer as ArrayBuffer, new Blob([buffer as ArrayBuffer])]) {
      const { workbook, activeSheet } = await xlsx.readXlsx(input);
      expect(activeSheet).toBe('Sheet1');
      expect(workbook.sheets[0].cells).toEqual({ '0:0': { rawValue: '2' }, '1:0': { rawValue: '=A1*2' } });
    }
  });
});
