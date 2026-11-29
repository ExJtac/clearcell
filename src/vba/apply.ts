import { CellValueType } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { applyWorksheetWrites } from '../worksheet-writes';
import type { FWorksheet } from '@univerjs/sheets/facade';
import { runVba, type MacroSource } from './runtime';

export function runWorksheetMacro(api: FUniver, sheet: FWorksheet, source: MacroSource, procedure: string): number {
  const active = sheet.getActiveCell();
  const { writes, selection } = runVba(source, procedure, {
    activeCell: active ? { row: active.getRow(), column: active.getColumn() } : undefined,
    rows: sheet.getMaxRows(),
    columns: sheet.getMaxColumns(),
    read(row, column) {
      const range = sheet.getRange(row, column);
      const cell = range.getCellData();
      const value = range.getValue();
      const formula = cell?.f || cell?.si ? range.getFormula() : undefined;
      return { value: cell?.t === CellValueType.BOOLEAN && value !== null ? value === true || value === 1 : value, formula };
    },
  });
  if (!applyWorksheetWrites(api, sheet, writes)) throw new Error('The editor rejected the macro’s worksheet changes.');
  if (selection) {
    const [start, end] = selection;
    sheet.setActiveRange(sheet.getRange(start.row, start.column, end.row - start.row + 1, end.column - start.column + 1));
  }
  return writes.length;
}
