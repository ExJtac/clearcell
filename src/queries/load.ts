import type { FUniver } from '@univerjs/core/facade';
import type { FWorksheet } from '@univerjs/sheets/facade';
import { maxQueryCells, type QueryLoad, type Scalar } from '../analytics';
import { applyWorksheetWrites, type WorksheetWrite } from '../worksheet-writes';

type OutputSize = { height: number; width: number };
type Marker = OutputSize & { queryId: string };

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

function outputMarker(raw: unknown, queryId: string): Marker | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const { queryId: owner, height, width } = raw as Partial<Marker>;
  if (owner !== queryId || typeof height !== 'number' || typeof width !== 'number' || !validSize(height, width)) return undefined;
  return { queryId, height, width };
}

export function refreshQueryOutput(api: FUniver, sheet: FWorksheet, load: QueryLoad, queryId: string, values: Scalar[][]) {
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
  for (let y = 0; y < height; y++) {
    const oldWidth = y < previous.height ? previous.width : 0;
    const newWidth = y < next.height ? next.width : 0;
    const row = startRow + y;
    for (let x = 0; x < Math.max(y === 0 ? 1 : 0, oldWidth, newWidth); x++) {
      const column = startColumn + x;
      const isAnchor = y === 0 && x === 0;
      if (!isAnchor && x >= oldWidth) {
        const cell = rawSheet.getCellRaw(row, column);
        if (cell?.v != null || cell?.f || cell?.si || cell?.p || cell?.custom) {
          throw new Error('The refreshed result would overwrite cells next to the query output.');
        }
      }
      writes.push({
        row, column, kind: 'value', value: x < newWidth ? values[y][x] ?? null : null,
        ...(isAnchor ? { custom: { ...anchor?.custom, clearcellQueryOutput: { queryId, ...next } } } : {}),
      });
    }
  }
  if (!applyWorksheetWrites(api, sheet, writes)) throw new Error('The editor rejected the query output changes.');
}
