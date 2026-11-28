import type { FWorkbook } from '@univerjs/sheets/facade';
import type { ICellData, IWorkbookData } from '@univerjs/core';

/** Resolve shared formulas through their owning engine before crossing into XLSX. */
export function exportSnapshot(book: FWorkbook): IWorkbookData {
  const snapshot = structuredClone(book.save());
  for (const id of snapshot.sheetOrder) {
    const sheet = book.getSheetBySheetId(id);
    if (!sheet) throw new Error('A worksheet disappeared during export. Try again.');
    for (const [r, row] of Object.entries(snapshot.sheets[id].cellData ?? {})) {
      const shared = Object.entries(row as Record<string, ICellData>).filter(([, cell]) => cell?.si);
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
  }
  return snapshot;
}
