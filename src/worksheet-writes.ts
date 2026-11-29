import { CellValueType, type ICellData, type IRange } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesCommand, type ISetRangeValuesCommandParams } from '@univerjs/sheets';
import type { FWorksheet } from '@univerjs/sheets/facade';
import type { Scalar } from './analytics';

export type WorksheetWrite = { row: number; column: number } & ({ kind: 'value'; value: Scalar; custom?: ICellData['custom'] | null; numberFormat?: string | null } | { kind: 'formula'; formula: string });

export type WorksheetEdit = WorksheetWrite | { row: number; column: number; kind: 'custom'; custom: ICellData['custom'] };

export function scalarCellData(value: Scalar): Pick<ICellData, 'v' | 't'> {
  return {
    v: value,
    t: typeof value === 'number' ? CellValueType.NUMBER
      : typeof value === 'boolean' ? CellValueType.BOOLEAN
      : typeof value === 'string' ? CellValueType.STRING : null,
  };
}

export function applyWorksheetWrites(api: FUniver, sheet: FWorksheet, writes: WorksheetEdit[]): boolean {
  if (!writes.length) return true;

  const value: Record<number, Record<number, ICellData>> = {};
  const first = writes[0];
  const range = { startRow: first.row, endRow: first.row, startColumn: first.column, endColumn: first.column };
  for (const write of writes) {
    const { row, column } = write;
    range.startRow = Math.min(range.startRow, row);
    range.endRow = Math.max(range.endRow, row);
    range.startColumn = Math.min(range.startColumn, column);
    range.endColumn = Math.max(range.endColumn, column);
    if (write.kind === 'custom') {
      (value[row] ??= {})[column] = { custom: write.custom };
      continue;
    }
    const cell = write.kind === 'formula' ? { f: write.formula, v: null, t: null }
      : {
        ...(write.custom === undefined ? {} : { custom: write.custom }),
        ...(write.numberFormat === undefined ? {} : { s: { n: write.numberFormat === null ? null : { pattern: write.numberFormat } } }),
        f: null,
        ...scalarCellData(write.value),
      };
    (value[row] ??= {})[column] = { ...cell, p: null, si: null, ref: null, xf: null };
  }

  return applyWorksheetCells(api, sheet, range, value);
}

export function applyWorksheetCells(api: FUniver, sheet: FWorksheet, range: IRange, value: Record<number, Record<number, ICellData>>) {
  // The normal editor command performs permission checks and records one Undo entry.
  return api.syncExecuteCommand<ISetRangeValuesCommandParams>(SetRangeValuesCommand.id, {
    unitId: sheet.getWorkbook().getUnitId(),
    subUnitId: sheet.getSheetId(),
    range,
    value,
  });
}
