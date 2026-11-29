import type { ICellData, IRange } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import { SetRangeValuesCommand, type ISetRangeValuesMutationParams, type SheetInterceptorService } from '@univerjs/sheets';
import type { FWorksheet } from '@univerjs/sheets/facade';
import { maxQueryCells, type QueryLoad, type Scalar } from '../analytics';
import { ChangeWorkbookTables, type WorkbookTableService } from '../workbook-tables';
import { applyWorksheetWrites, type WorksheetWrite } from '../worksheet-writes';

export type QueryNumberFormat = (row: number, column: number) => string | undefined;
export type QueryOutput = { rows: Scalar[][]; numberFormat?: QueryNumberFormat };
export const queryNumberFormatKey = 'clearcellQueryNumberFormat';

type OutputSize = { height: number; width: number };
type Marker = OutputSize & { queryId: string };
export type QueryTableServices = { tables: WorkbookTableService; interceptors: SheetInterceptorService };

function validSize(height: number, width: number): boolean {
  return Number.isSafeInteger(height) && Number.isSafeInteger(width)
    && height >= 0 && width >= 0 && height <= maxQueryCells && width <= maxQueryCells && height * width <= maxQueryCells
    && (height === 0) === (width === 0);
}

function outputSize(values: readonly Scalar[][]): OutputSize {
  const width = values.reduce((max, row) => Math.max(max, row.length), 0);
  const height = width ? values.length : 0;
  if (!validSize(height, width)) throw new Error('The query result exceeds the 250,000-cell worksheet output limit.');
  return { height, width };
}

export function queryOutputMetadata(queryId: string, values: readonly Scalar[][]) {
  const marker: Marker = { queryId, ...outputSize(values) };
  return { clearcellQueryOutput: marker };
}

export function importedQueryOutputMetadata(queryId: string, range: IRange) {
  const height = range.endRow - range.startRow + 1;
  const width = range.endColumn - range.startColumn + 1;
  if (!validSize(height, width)) return undefined;
  return { clearcellQueryOutput: { queryId, height, width } };
}

function outputMarker(raw: unknown, queryId: string): Marker | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const { queryId: owner, height, width } = raw as Partial<Marker>;
  if (owner !== queryId || typeof height !== 'number' || typeof width !== 'number' || !validSize(height, width)) return undefined;
  return { queryId, height, width };
}

export function queryOutputRange(anchor: ICellData | null | undefined, load: QueryLoad, queryId: string) {
  const marker = outputMarker(anchor?.custom?.clearcellQueryOutput, queryId);
  if (!marker || !marker.height) return undefined;
  return {
    startRow: load.row, endRow: load.row + marker.height - 1,
    startColumn: load.column, endColumn: load.column + marker.width - 1,
  };
}

export function refreshQueryOutput(
  api: FUniver, sheet: FWorksheet, load: QueryLoad, queryId: string, values: Scalar[][],
  services?: QueryTableServices, numberFormat?: QueryNumberFormat,
) {
  const rawSheet = sheet.getSheet();
  const { row: startRow, column: startColumn } = load;
  const anchor = rawSheet.getCellRaw(startRow, startColumn);
  const previous = outputMarker(anchor?.custom?.clearcellQueryOutput, queryId);
  if (!previous) throw new Error('The query output moved or its anchor was cleared. Load the query to a new worksheet.');
  const next = outputSize(values);
  const height = Math.max(1, previous.height, next.height);
  const width = Math.max(1, previous.width, next.width);
  if (startRow + height > sheet.getMaxRows() || startColumn + width > sheet.getMaxColumns()) {
    throw new Error('Add rows or columns to the query output worksheet before refreshing.');
  }
  const merges = rawSheet.getMergeData();
  for (const area of [previous, next]) {
    if (merges.some(merge => merge.startRow < startRow + Math.max(1, area.height) && merge.endRow >= startRow
      && merge.startColumn < startColumn + Math.max(1, area.width) && merge.endColumn >= startColumn)) {
      throw new Error('Unmerge cells in the query output range before refreshing.');
    }
  }

  const writes: WorksheetWrite[] = [];
  const styles = sheet.getWorkbook().getStyles();
  for (let y = 0; y < height; y++) {
    const oldWidth = y < previous.height ? previous.width : 0;
    const newWidth = y < next.height ? next.width : 0;
    const row = startRow + y;
    for (let x = 0; x < Math.max(y === 0 ? 1 : 0, oldWidth, newWidth); x++) {
      const column = startColumn + x;
      const isAnchor = y === 0 && x === 0;
      const cell = rawSheet.getCellRaw(row, column);
      if (!isAnchor && x >= oldWidth) {
        if (cell?.v != null || cell?.f || cell?.si || cell?.p || cell?.custom) {
          throw new Error('The refreshed result would overwrite cells next to the query output.');
        }
      }
      const value = x < newWidth ? values[y][x] ?? null : null;
      const pattern = typeof value === 'number' ? numberFormat?.(y, x) : undefined;
      const previousPattern = cell?.custom?.[queryNumberFormatKey];
      const hasPriorFormat = typeof previousPattern === 'string';
      const custom = isAnchor || pattern || hasPriorFormat ? { ...cell?.custom } : undefined;
      if (custom) {
        if (pattern) custom[queryNumberFormatKey] = pattern;
        else delete custom[queryNumberFormatKey];
        if (isAnchor) custom.clearcellQueryOutput = { queryId, ...next };
      }
      const clearPattern = hasPriorFormat && cell && styles.getStyleByCell(cell)?.n?.pattern === previousPattern;
      writes.push({
        row, column, kind: 'value', value,
        ...(custom ? { custom: Object.keys(custom).length ? custom : null } : {}),
        numberFormat: pattern ?? (clearPattern ? null : undefined),
      });
    }
  }
  const unitId = sheet.getWorkbook().getUnitId();
  let tableChange;
  if (load.tableId) {
    if (!services) throw new Error('The worksheet table editor is unavailable.');
    const tables = services.tables.tables(unitId);
    const table = tables.find(table => table.id === load.tableId);
    if (!table || table.sheetId !== load.sheetId || table.range.startRow !== startRow || table.range.startColumn !== startColumn
      || table.range.endRow !== startRow + previous.height - 1 || table.range.endColumn !== startColumn + previous.width - 1) {
      throw new Error('The linked Excel table moved or was removed. Load the query to a new worksheet.');
    }
    const names = Array.from({ length: next.width }, (_, column) => values[0]?.[column]);
    if (!next.height || !names.every(name => typeof name === 'string' && name.trim() && name.length <= 255)
      || new Set(names.map(name => String(name).toLowerCase())).size !== names.length) {
      throw new Error('An Excel query table requires unique, nonempty text column names of at most 255 characters.');
    }
    const range = { startRow, startColumn, endRow: startRow + next.height - 1, endColumn: startColumn + next.width - 1 };
    if (tables.some(other => other !== table && other.sheetId === load.sheetId
      && other.range.startRow <= range.endRow && other.range.endRow >= range.startRow
      && other.range.startColumn <= range.endColumn && other.range.endColumn >= range.startColumn)) {
      throw new Error('The refreshed result would overlap another worksheet table.');
    }
    const columns = names.map(name => table.columns.find(column => column.name === name) ?? { name: String(name) });
    const filter = table.filter ? {
      ...table.filter, ref: range, cachedFilteredOut: undefined,
      filterColumns: table.filter.filterColumns?.flatMap(rule => {
        const colId = names.indexOf(table.columns[rule.colId]?.name);
        return colId < 0 ? [] : [{ ...rule, colId }];
      }),
    } : undefined;
    const updated = tables.map(item => item === table ? { ...table, range, columns, filter } : item);
    tableChange = services.interceptors.interceptCommand({
      getMutations(command) {
        const params = command.params as ISetRangeValuesMutationParams | undefined;
        if (command.id !== SetRangeValuesCommand.id || params?.unitId !== unitId || params.subUnitId !== load.sheetId
          || outputMarker(params.cellValue?.[startRow]?.[startColumn]?.custom?.clearcellQueryOutput, queryId) === undefined) {
          return { undos: [], redos: [] };
        }
        return {
          undos: [{ id: ChangeWorkbookTables.id, params: { unitId, tables } }],
          redos: [{ id: ChangeWorkbookTables.id, params: { unitId, tables: updated } }],
        };
      },
    });
  }
  try {
    if (!applyWorksheetWrites(api, sheet, writes)) throw new Error('The editor rejected the query output changes.');
  } finally {
    tableChange?.dispose();
  }
}
