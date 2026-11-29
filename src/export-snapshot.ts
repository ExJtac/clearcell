import type { FWorkbook } from '@univerjs/sheets/facade';
import type { ICellData, IRange, IWorkbookData } from '@univerjs/core';
import type { FormulaDataModel } from '@univerjs/engine-formula';
import { excelArrayMarker, setExcelArrayMarker } from './xlsx-arrays';

/** Resolve shared formulas through their owning engine before crossing into XLSX. */
export function exportSnapshot(book: FWorkbook, formulaData?: Pick<FormulaDataModel, 'getArrayFormulaRange' | 'getArrayFormulaCellData'>): IWorkbookData {
  const snapshot = structuredClone(book.save());
  const ranges = formulaData?.getArrayFormulaRange()[book.getId()];
  const values = formulaData?.getArrayFormulaCellData()[book.getId()];
  for (const id of snapshot.sheetOrder) {
    const sheet = book.getSheetBySheetId(id);
    if (!sheet) throw new Error('A worksheet disappeared during export. Try again.');
    const data = snapshot.sheets[id].cellData ??= {};
    for (const [r, row] of Object.entries(data)) {
      const entries = Object.entries(row as Record<string, ICellData>);
      for (const [c, cell] of entries) {
        const imported = excelArrayMarker(cell);
        if (formulaData && imported?.cache) {
          for (const [row, columns] of Object.entries(imported.cache)) {
            for (const column of Object.keys(columns)) {
              const retired = data[Number(row)]?.[Number(column)];
              if (retired?.v === '' && !retired.f && !retired.p && !retired.si) {
                delete retired.v;
                delete retired.t;
              }
            }
          }
        }
        if (formulaData && imported?.dynamic && cell.v === '#SPILL!') {
          const row = Number(r);
          const column = Number(c);
          setExcelArrayMarker(cell, { formula: imported.formula, dynamic: true,
            range: { startRow: row, endRow: row, startColumn: column, endColumn: column } });
        }
      }
      const shared = entries.filter(([, cell]) => cell?.si);
      if (!shared.length) continue;
      const columns = shared.map(([c]) => Number(c));
      const start = columns.reduce((a, b) => Math.min(a, b));
      const end = columns.reduce((a, b) => Math.max(a, b));
      const formulas = sheet.getRange(Number(r), start, 1, end - start + 1).getFormulas()[0];
      for (const [c, cell] of shared) {
        const formula = formulas[Number(c) - start];
        if (!formula) throw new Error(`A shared formula could not be resolved at row ${Number(r) + 1}. Save a .clearcell backup instead.`);
        cell.f = formula; delete cell.si;
      }
    }
    const sheetRanges = ranges?.[id] as Record<number, Record<number, IRange>> | undefined;
    for (const [row, columns] of Object.entries(sheetRanges ?? {})) {
      for (const [column, range] of Object.entries(columns)) {
        const anchor = data[Number(row)]?.[Number(column)];
        if (!anchor?.f || anchor.v === '#SPILL!') continue;
        const imported = excelArrayMarker(anchor);
        setExcelArrayMarker(anchor, { formula: anchor.f, dynamic: imported?.dynamic ?? true, range: { ...range } });
        for (let r = range.startRow; r <= range.endRow; r++) {
          const cached = values?.[id]?.[r];
          if (!cached) continue;
          for (const [key, item] of Object.entries(cached)) {
            const c = Number(key);
            if (item && c >= range.startColumn && c <= range.endColumn) {
              const rowData = data[r] ??= {};
              rowData[c] = { ...rowData[c], v: item.v, t: item.t };
            }
          }
        }
      }
    }
  }
  return snapshot;
}
