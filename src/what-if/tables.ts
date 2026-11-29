import type { ICellData, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type { AnalysisCell, DataTableRequest } from './analysis';

const markerKey = 'clearcellDataTable';
const inputKey = 'clearcellDataTableInputs';
export const maxDataTableCells = 500;

export type DataTable = { id: string; request: DataTableRequest };

export function tableBody(range: IRange): IRange {
  return { ...range, startRow: range.startRow + 1, startColumn: range.startColumn + 1 };
}

function contains(range: IRange, { row, column }: { row: number; column: number }) {
  return row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn;
}

export function overlapsTable(range: IRange, table: DataTable) {
  const other = table.request.range;
  return range.startRow <= other.endRow && range.endRow >= other.startRow
    && range.startColumn <= other.endColumn && range.endColumn >= other.startColumn;
}

function isPosition(value: unknown): value is AnalysisCell {
  if (typeof value !== 'object' || value === null) return false;
  const { sheetId, row, column } = value as Partial<AnalysisCell>;
  return typeof sheetId === 'string' && typeof row === 'number' && Number.isSafeInteger(row)
    && typeof column === 'number' && Number.isSafeInteger(column);
}

export function supportsDataTable(sheet: Partial<IWorksheetData>, value: unknown): value is DataTableRequest {
  if (typeof value !== 'object' || value === null) return false;
  const { kind, sheetId, range, rowInput, columnInput } = value as Partial<DataTableRequest>;
  if (sheet.rowCount === undefined || sheet.columnCount === undefined || kind !== 'data-table' || sheetId !== sheet.id || !range || (!rowInput && !columnInput)) return false;
  const { startRow, endRow, startColumn, endColumn } = range;
  const rows = endRow - startRow;
  const columns = endColumn - startColumn;
  if (![startRow, endRow, startColumn, endColumn].every(Number.isSafeInteger)
    || startRow < 0 || startColumn < 0 || endRow >= sheet.rowCount || endColumn >= sheet.columnCount
    || rows < 1 || columns < 1 || rows * columns > maxDataTableCells) return false;
  for (const input of [rowInput, columnInput]) {
    if (input === undefined) continue;
    if (!isPosition(input) || sheetId !== input.sheetId || input.row < 0 || input.column < 0
      || input.row >= sheet.rowCount || input.column >= sheet.columnCount || contains(range, input)) return false;
  }
  return !(rowInput && columnInput && rowInput.row === columnInput.row && rowInput.column === columnInput.column);
}

function cellAt(sheet: Partial<IWorksheetData>, row: number, column: number): ICellData | undefined {
  return sheet.cellData?.[row]?.[column];
}

export function tableMarker(table: DataTable, cell: ICellData | undefined, row: number, column: number): ICellData['custom'] {
  const { startRow, startColumn } = tableBody(table.request.range);
  return {
    ...cell?.custom,
    [markerKey]: {
      id: table.id, row, column,
      ...(row === startRow && column === startColumn ? { request: table.request } : {}),
    },
  };
}

export function hasDataTableMarker(cell: ICellData | undefined | null) {
  return Boolean(cell?.custom?.[markerKey]);
}

export function tableInputs(request: DataTableRequest): AnalysisCell[] {
  return [request.rowInput, request.columnInput].filter((cell): cell is AnalysisCell => Boolean(cell));
}

export function tableInputMarker(table: DataTable, cell: ICellData | undefined, position: AnalysisCell): ICellData['custom'] {
  return { ...cell?.custom, [inputKey]: { ...cell?.custom?.[inputKey], [table.id]: position } };
}

export function withoutTableMarker(table: DataTable, cell: ICellData | undefined): ICellData['custom'] {
  const custom: Record<string, unknown> = { ...cell?.custom };
  if (cell?.custom?.[markerKey]?.id === table.id) delete custom[markerKey];
  if (Object.hasOwn(cell?.custom?.[inputKey] ?? {}, table.id)) {
    const inputs: Record<string, unknown> = { ...cell?.custom?.[inputKey] };
    delete inputs[table.id];
    if (Object.keys(inputs).length) custom[inputKey] = inputs;
    else delete custom[inputKey];
  }
  return Object.keys(custom).length ? custom : null;
}

export function bodyCells(range: IRange) {
  const body = tableBody(range);
  const cells: { row: number; column: number }[] = [];
  for (let row = body.startRow; row <= body.endRow; row++) {
    for (let column = body.startColumn; column <= body.endColumn; column++) cells.push({ row, column });
  }
  return cells;
}

export function dataTablesOn(sheet: Partial<IWorksheetData>): DataTable[] {
  const result: DataTable[] = [];
  for (const [r, row] of Object.entries(sheet.cellData ?? {})) {
    for (const [c, cell] of Object.entries(row as Record<string, ICellData | null>)) {
      const marker = cell?.custom?.[markerKey];
      if (typeof marker?.id !== 'string' || !supportsDataTable(sheet, marker.request)) continue;
      const request = marker.request;
      const { startRow, startColumn } = tableBody(request.range);
      if (+r !== startRow || +c !== startColumn) continue;
      if (tableInputs(request).some(input => {
        const tag: unknown = cellAt(sheet, input.row, input.column)?.custom?.[inputKey]?.[marker.id];
        return !isPosition(tag) || tag.sheetId !== sheet.id || tag.row !== input.row || tag.column !== input.column;
      })) continue;
      if (bodyCells(request.range).some(({ row, column }) => {
        const resultCell = cellAt(sheet, row, column);
        const item = resultCell?.custom?.[markerKey];
        return item?.id !== marker.id || item.row !== row || item.column !== column || Boolean(resultCell?.f || resultCell?.si);
      })) continue;
      result.push({ id: marker.id, request });
    }
  }
  return result;
}

export function workbookDataTables(workbook: IWorkbookData): DataTable[] {
  return workbook.sheetOrder.flatMap(id => dataTablesOn(workbook.sheets[id]));
}
