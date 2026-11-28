import { CellValueType, type ICellData } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesCommand, type ISetRangeValuesCommandParams } from '@univerjs/sheets';
import type { FWorksheet } from '@univerjs/sheets/facade';
import { runVba } from './runtime';

export function runWorksheetMacro(api: FUniver, sheet: FWorksheet, source: string, procedure: string): number {
  const writes = runVba(source, procedure, {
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
  if (!writes.length) return 0;

  const value: Record<number, Record<number, ICellData>> = {};
  const first = writes[0];
  const range = { startRow: first.row, endRow: first.row, startColumn: first.column, endColumn: first.column };
  for (const write of writes) {
    const { row, column } = write;
    range.startRow = Math.min(range.startRow, row);
    range.endRow = Math.max(range.endRow, row);
    range.startColumn = Math.min(range.startColumn, column);
    range.endColumn = Math.max(range.endColumn, column);
    const cell = write.kind === 'formula' ? { f: write.formula, v: null, t: null }
      : {
        f: null,
        v: write.value,
        t: typeof write.value === 'number' ? CellValueType.NUMBER
          : typeof write.value === 'boolean' ? CellValueType.BOOLEAN
          : typeof write.value === 'string' ? CellValueType.STRING : null,
      };
    (value[row] ??= {})[column] = { ...cell, p: null, si: null, ref: null, xf: null };
  }

  // The normal editor command performs permission checks and records one Undo entry.
  if (!api.syncExecuteCommand<ISetRangeValuesCommandParams>(SetRangeValuesCommand.id, {
    unitId: sheet.getWorkbook().getUnitId(),
    subUnitId: sheet.getSheetId(),
    range,
    value,
  })) throw new Error('The editor rejected the macro’s worksheet changes.');

  return writes.length;
}
