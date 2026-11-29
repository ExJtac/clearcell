import { CellValueType, type ICellData } from '@univerjs/core';
import { ERROR_TYPE_SET, ErrorType } from '@univerjs/engine-formula';
import type ExcelJS from 'exceljs';

const importedErrorKey = 'clearcellXlsxCellError';
const legacyPivotErrorKey = 'clearcellPivotPercentageError';
const excelErrors = new Set<string>([...ERROR_TYPE_SET].filter(value => value !== ErrorType.CYCLE && value !== ErrorType.ERROR));

export function excelTextCellType(value: string) {
  return ERROR_TYPE_SET.has(value as ErrorType) ? CellValueType.FORCE_STRING : CellValueType.STRING;
}

export function setExcelCellError(cell: ICellData, value: string) {
  cell.v = value;
  cell.t = CellValueType.STRING;
  if (!excelErrors.has(value)) cell.custom = { ...cell.custom, [importedErrorKey]: value };
}

export function excelCellError(cell: ICellData, value: unknown): ExcelJS.CellErrorValue | undefined {
  if (typeof value !== 'string' || cell.t === CellValueType.FORCE_STRING) return undefined;
  if ((cell.t === CellValueType.STRING && excelErrors.has(value)) || cell.custom?.[importedErrorKey] === value
    || (cell.custom?.[legacyPivotErrorKey] === true && (value === '#DIV/0!' || value === '#NUM!'))) {
    return { error: value as ExcelJS.CellErrorValue['error'] };
  }
  return undefined;
}
