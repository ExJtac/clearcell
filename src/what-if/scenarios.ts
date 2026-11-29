import { CellValueType, type ICellData, type IRange, type IWorksheetData } from '@univerjs/core';
import type { Scalar } from '../analytics';
import { cellReference, parseRange, reference } from '../xlsx-package';

export const scenarioCatalogKey = 'clearcellScenarios';
const scenarioCellKey = 'clearcellScenarioCell';
export const maxScenarioInputs = 32;
export const maxScenarioSummaryCells = 256;
type Position = { row: number; column: number };
export type ScenarioInput = Position & { cellId: string; value: Scalar; format?: number | string; deleted?: boolean };
export type Scenario = { id: string; name: string; comment?: string; author?: string; locked?: boolean; hidden?: boolean; inputs: ScenarioInput[] };
export type ScenarioCatalog = { scenarios: Scenario[]; currentId?: string; shownId?: string; resultRanges?: IRange[] };

const record = (value: unknown): value is Record<string, unknown> => Boolean(value && typeof value === 'object' && !Array.isArray(value));
const withLimit = (value: unknown, size: number): value is string => typeof value === 'string' && value.length <= size;
export const scenarioKey = (name: string) => name.toUpperCase();
export const positionKey = ({ row, column }: Position) => `${row}:${column}`;

function validRange(value: unknown) {
  if (!record(value)) return false;
  const { startRow, endRow, startColumn, endColumn } = value;
  return [startRow, endRow, startColumn, endColumn].every(part => Number.isSafeInteger(part) && Number(part) >= 0)
    && Number(startRow) <= Number(endRow) && Number(startColumn) <= Number(endColumn);
}

function isInput(value: unknown): value is ScenarioInput {
  if (!record(value)) return false;
  const { row, column, cellId, format, deleted } = value;
  return typeof cellId === 'string' && cellId.length > 0 && Number.isSafeInteger(row) && Number(row) >= 0
    && Number.isSafeInteger(column) && Number(column) >= 0
    && (value.value === null || withLimit(value.value, 255) || typeof value.value === 'boolean'
      || typeof value.value === 'number' && Number.isFinite(value.value))
    && (format === undefined || typeof format === 'string' && Boolean(format.length)
      || Number.isSafeInteger(format) && Number(format) >= 0 && Number(format) < 164)
    && (deleted === undefined || typeof deleted === 'boolean');
}

export function isScenario(value: unknown): value is Scenario {
  if (!record(value)) return false;
  const { id, name, comment, author, inputs, locked, hidden } = value;
  return typeof id === 'string' && id.length > 0 && withLimit(name, 255) && Boolean(name.trim())
    && (comment === undefined || withLimit(comment, 255))
    && (author === undefined || withLimit(author, 54) && author.length > 0)
    && (locked === undefined || typeof locked === 'boolean') && (hidden === undefined || typeof hidden === 'boolean')
    && Array.isArray(inputs) && inputs.length > 0 && inputs.length <= maxScenarioInputs
    && inputs.every(isInput) && new Set(inputs.map(input => input.cellId)).size === inputs.length
    && new Set(inputs.map(positionKey)).size === inputs.length;
}

export function isScenarioCatalog(value: unknown): value is ScenarioCatalog {
  if (!record(value)) return false;
  const { scenarios, currentId, shownId, resultRanges } = value;
  if (!Array.isArray(scenarios) || !scenarios.every(isScenario)) return false;
  const ids = new Set(scenarios.map(scenario => scenario.id));
  return ids.size === scenarios.length && new Set(scenarios.map(scenario => scenarioKey(scenario.name))).size === scenarios.length
    && (currentId === undefined || typeof currentId === 'string' && ids.has(currentId))
    && (shownId === undefined || typeof shownId === 'string' && ids.has(shownId))
    && (resultRanges === undefined || Array.isArray(resultRanges) && resultRanges.every(validRange));
}

export function scenarioCatalog(sheet: Partial<IWorksheetData>): ScenarioCatalog {
  const value: unknown = sheet.custom?.[scenarioCatalogKey];
  return isScenarioCatalog(value) ? value : { scenarios: [] };
}

export function parseScenarioValue(value: string): Scalar {
  if (!value.length) return null;
  if (value.startsWith("'")) return value.slice(1);
  const trimmed = value.trim();
  if (/^(TRUE|FALSE)$/i.test(trimmed)) return trimmed.toUpperCase() === 'TRUE';
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed) && Number.isFinite(Number(trimmed))) return Number(trimmed);
  return value;
}

export function scenarioValueText(value: Scalar) {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') return String(value);
  return parseScenarioValue(value) !== value || /^[=+\-@]/.test(value) ? "'" + value : value;
}

export function scenarioCellValue(cell: ICellData | null | undefined): Scalar {
  if (cell?.t === CellValueType.BOOLEAN) return cell.v === true || cell.v === 1;
  if (cell?.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '');
  return cell?.v ?? null;
}

export function scenarioRangeReference(range: IRange) {
  return range.startRow === range.endRow && range.startColumn === range.endColumn
    ? cellReference(range.startRow, range.startColumn) : reference(range);
}

export function parseCellRanges(text: string): IRange[] {
  if (!text.trim()) return [];
  return text.trim().split(/[,;\s]+/).map(value => {
    const range = parseRange(value);
    if (!range) throw new Error(`"${value}" is not a worksheet cell or range.`);
    return range;
  });
}

export function expandCellRanges(ranges: IRange[], limit: number, bounds?: { rowCount: number; columnCount: number }): Position[] {
  const seen = new Map<string, Position>();
  for (const range of ranges) {
    if (bounds && (range.endRow >= bounds.rowCount || range.endColumn >= bounds.columnCount)) {
      throw new Error('A cell reference is outside the worksheet.');
    }
    if ((range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1) > limit) {
      throw new Error(`Select up to ${limit} cells.`);
    }
    for (let row = range.startRow; row <= range.endRow; row++) {
      for (let column = range.startColumn; column <= range.endColumn; column++) {
        const position = { row, column };
        seen.set(positionKey(position), position);
        if (seen.size > limit) throw new Error(`Select up to ${limit} cells.`);
      }
    }
  }
  return [...seen.values()];
}

export function scenarioCellId(cell: ICellData | null | undefined): string | undefined {
  const value: unknown = cell?.custom?.[scenarioCellKey];
  return typeof value === 'string' && value.length ? value : undefined;
}

export function scenarioCellMetadata(cell: ICellData | null | undefined, cellId: string): ICellData['custom'] {
  return { ...cell?.custom, [scenarioCellKey]: cellId };
}

/** Duplicated markers can arise from pasting a cell. Refuse to infer which target is intended. */
export function scenarioPositions(sheet: Partial<IWorksheetData>): Map<string, Position | null> {
  const positions = new Map<string, Position | null>();
  for (const [row, cells] of Object.entries(sheet.cellData ?? {})) {
    for (const [column, cell] of Object.entries(cells as Record<string, ICellData | null>)) {
      const id = scenarioCellId(cell);
      if (!id) continue;
      positions.set(id, positions.has(id) ? null : { row: +row, column: +column });
    }
  }
  return positions;
}

export function resolveScenario(scenario: Scenario, positions: Map<string, Position | null>): ScenarioInput[] {
  return scenario.inputs.map(input => {
    const target = positions.get(input.cellId);
    if (!target) throw new Error(`The changing cell ${cellReference(input.row, input.column)} for "${scenario.name}" was deleted or copied. Edit the scenario to choose its cell again.`);
    return { ...input, ...target };
  });
}

export function assignScenarioInputs(sheet: Partial<IWorksheetData>, entries: (Position & { value: Scalar })[]) {
  const positions = scenarioPositions(sheet);
  const markers: Record<number, Record<number, ICellData>> = {};
  const inputs: ScenarioInput[] = entries.map(({ row, column, value }) => {
    const cell = sheet.cellData?.[row]?.[column];
    const existing = scenarioCellId(cell);
    if (existing && positions.get(existing)) return { row, column, value, cellId: existing };
    const cellId = crypto.randomUUID();
    (markers[row] ??= {})[column] = { custom: scenarioCellMetadata(cell, cellId) };
    return { row, column, value, cellId };
  });
  return { inputs, markers };
}
