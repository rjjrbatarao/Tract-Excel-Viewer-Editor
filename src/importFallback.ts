import * as XLSX from 'xlsx';
import { LocaleType, type IWorkbookData } from '@univerjs/presets';

/** Values/formulas-only preview when the community converter rejects valid OOXML.
 * Never used for export: xlsx-populate remains the authoritative workbook.
 */
export async function basicSnapshot(blob: Blob, name: string): Promise<IWorkbookData> {
  const source = XLSX.read(await blob.arrayBuffer(), { type: 'array', cellFormula: true });
  const sheets: IWorkbookData['sheets'] = {};
  const sheetOrder: string[] = [];
  source.SheetNames.forEach((sheetName, index) => {
    const id = `fallback-sheet-${index}`;
    const ws = source.Sheets[sheetName];
    const cellData: Record<number, Record<number, any>> = {};
    let rows = 100, columns = 26;
    // Iterate actual cells, not !ref: formatted workbooks may claim an entire sheet.
    for (const address of Object.keys(ws)) {
      if (address.startsWith('!') || !/^[A-Z]+[1-9]\d*$/.test(address)) continue;
      const { r, c } = XLSX.utils.decode_cell(address);
      const cell = ws[address];
      if (!cell || (cell.v == null && !cell.f)) continue;
      rows = Math.max(rows, r + 1); columns = Math.max(columns, c + 1);
      const value = cell.t === 'e' ? (cell.w || '#ERROR!') : cell.v;
      (cellData[r] ||= {})[c] = {
        ...(value != null ? { v: value, t: typeof value === 'number' ? 2 : typeof value === 'boolean' ? 3 : 1 } : {}),
        ...(cell.f ? { f: `=${cell.f}` } : {}),
      };
    }
    sheets[id] = {
      id, name: sheetName, rowCount: rows, columnCount: columns, cellData,
      mergeData: (ws['!merges'] || []).map(range => ({ startRow: range.s.r, endRow: range.e.r, startColumn: range.s.c, endColumn: range.e.c })),
    };
    sheetOrder.push(id);
  });
  if (!sheetOrder.length) throw new Error('No worksheets could be read from this file.');
  return { id: `fallback-${crypto.randomUUID()}`, name, locale: LocaleType.EN_US, appVersion: '0.10.14', styles: {}, sheetOrder, sheets };
}
