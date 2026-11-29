import { LocaleType, RichTextValue, type IWorkbookData, type ICellData, type IRange } from '@univerjs/core';
import { isPivotLayout, type PivotSpec } from './pivot';
import { isPivotLookup } from './pivot-lookup';
import { isDataModel, type DataModel } from './data-model/spec';
import { isTransform, type QuerySpec } from './analytics';
import { isProcedureName } from './vba/parser';
import { isScenarioCatalog, scenarioCatalogKey } from './what-if/scenarios';
import { isVbaProject, type VbaProject } from './xlsx-vba';

import { chartTypes, legendPositions, type ChartSpec } from './charts';
export type Macro = { id: string; title: string; procedure: string; source: string };
export type Document = { format: 'clearcell'; version: 1; workbook: IWorkbookData; charts: ChartSpec[]; pivots?: PivotSpec[]; queries?: QuerySpec[]; dataModel?: DataModel; vba?: VbaProject; macros?: Macro[]; updatedAt: string; warnings: string[] };
export type Result<T> = { ok: true; value: T } | { ok: false; error: string };
export const uid = () => crypto.randomUUID();

export function blankWorkbook(name = 'Untitled workbook'): IWorkbookData {
  const sheetId = uid();
  return { id: uid(), name, appVersion: '1.6.2', locale: LocaleType.EN_US, styles: {}, sheetOrder: [sheetId], sheets: {
    [sheetId]: { id: sheetId, name: 'Sheet1', rowCount: 1000, columnCount: 52, cellData: {}, defaultColumnWidth: 110, defaultRowHeight: 25 },
  } };
}

export function documentFor(workbook: IWorkbookData): Document {
  return { format: 'clearcell', version: 1, workbook, charts: [], updatedAt: new Date().toISOString(), warnings: [] };
}

export function demoWorkbook(): IWorkbookData {
  const book = blankWorkbook('Quarterly operating plan');
  const sheet = book.sheets[book.sheetOrder[0]];
  sheet.name = 'Operating plan';
  sheet.columnData = { 0: { w: 240 }, 1: { w: 138 }, 2: { w: 138 }, 3: { w: 138 }, 4: { w: 150 }, 5: { w: 140 } };
  sheet.mergeData = [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 5 }, { startRow: 1, endRow: 1, startColumn: 0, endColumn: 5 }];
  sheet.rowData = { 0: { h: 44 }, 1: { h: 30 }, 3: { h: 32 } };
  sheet.freeze = { startRow: 4, startColumn: -1, xSplit: 0, ySplit: 4 };
  book.styles = {
    title: { fs: 22, bl: 1, cl: { rgb: '#176546' } },
    subtitle: { fs: 11, cl: { rgb: '#748078' } },
    header: { bl: 1, bg: { rgb: '#176546' }, cl: { rgb: '#ffffff' } },
    money: { n: { pattern: '"$"#,##0;[Red]("$"#,##0)' } },
    total: { bl: 1, bg: { rgb: '#e9f3ed' }, n: { pattern: '"$"#,##0;[Red]("$"#,##0)' } },
    percent: { n: { pattern: '0.0%' }, cl: { rgb: '#176546' } },
  };
  const rows: (string | number)[][] = [
    ['A little clarity. A lot of possibility.'],
    ['Q1 operating plan · Sample data · Edit any input to recalculate'], [],
    ['Revenue & expenses', 'January', 'February', 'March', 'Quarter total', 'Share of revenue'],
    ['Subscriptions', 28500, 31200, 34800, '=SUM(B5:D5)', '=E5/$E$8'],
    ['Services', 12500, 14800, 15200, '=SUM(B6:D6)', '=E6/$E$8'],
    ['Other revenue', 1800, 2400, 3100, '=SUM(B7:D7)', '=E7/$E$8'],
    ['Total revenue', '=SUM(B5:B7)', '=SUM(C5:C7)', '=SUM(D5:D7)', '=SUM(B8:D8)', '=SUM(F5:F7)'], [],
    ['Payroll', 21000, 21000, 22500, '=SUM(B10:D10)'],
    ['Tools & software', 2100, 2250, 2400, '=SUM(B11:D11)'],
    ['Marketing', 4500, 5200, 5800, '=SUM(B12:D12)'],
    ['Operations', 3200, 3200, 3400, '=SUM(B13:D13)'],
    ['Total expenses', '=SUM(B10:B13)', '=SUM(C10:C13)', '=SUM(D10:D13)', '=SUM(B14:D14)'], [],
    ['Operating profit', '=B8-B14', '=C8-C14', '=D8-D14', '=E8-E14'],
    ['Profit margin', '=IFERROR(B16/B8,0)', '=IFERROR(C16/C8,0)', '=IFERROR(D16/D8,0)', '=IFERROR(E16/E8,0)'], [],
    ['Make it yours', 'Try changing January subscriptions. Totals update automatically.'],
    ['Explore', 'Use the ribbon for formatting, filters, validation, and conditional formats.'],
    ['Keep your work', 'Autosaved on this device. Download a .clearcell file for a portable backup.'],
  ];
  sheet.cellData = {};
  rows.forEach((row, r) => row.forEach((value, c) => {
    const cell: ICellData = typeof value === 'string' && value.startsWith('=') ? { f: value } : { v: value };
    if (r === 0) cell.s = 'title';
    else if (r === 1 || r >= 18) cell.s = 'subtitle';
    else if (r === 3) cell.s = 'header';
    else if (r === 16 || c === 5) cell.s = 'percent';
    else if ([7, 13, 15].includes(r)) cell.s = 'total';
    else if (c > 0) cell.s = 'money';
    (sheet.cellData![r] ??= {})[c] = cell;
  }));
  return book;
}

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function validSheetRange(source: Record<string, unknown>, sheets: Record<string, unknown>): boolean {
  if (typeof source.sheetId !== 'string' || !Object.hasOwn(sheets, source.sheetId)) return false;
  const range = source.range;
  return record(range)
    && ['startRow', 'endRow', 'startColumn', 'endColumn'].every(key => Number.isSafeInteger(range[key]) && Number(range[key]) >= 0)
    && Number(range.endRow) >= Number(range.startRow)
    && Number(range.endColumn) >= Number(range.startColumn);
}

export function validPivotDestination(destination: unknown, sheets: Record<string, unknown>): destination is NonNullable<PivotSpec['destination']> {
  if (!record(destination) || !validSheetRange(destination, sheets)) return false;
  if (destination.linked !== undefined && destination.linked !== true) return false;
  const { range, filterRange, sheetId, lookup } = destination;
  if (lookup !== undefined && !isPivotLookup(lookup, range as IRange)) return false;
  return filterRange === undefined || record(range) && record(filterRange)
    && validSheetRange({ sheetId, range: filterRange }, sheets)
    && Number(filterRange.endRow) < Number(range.startRow);
}

function validRangeSource(source: Record<string, unknown>, sheets: Record<string, unknown>): boolean {
  return typeof source.id === 'string' && source.id.length > 0 && typeof source.title === 'string'
    && validSheetRange(source, sheets);
}

function validChart(source: unknown, sheets: Record<string, unknown>): boolean {
  if (!record(source) || typeof source.id !== 'string' || !source.id || typeof source.title !== 'string'
    || typeof source.sheetId !== 'string' || !Object.hasOwn(sheets, source.sheetId)
    || typeof source.type !== 'string' || !Object.hasOwn(chartTypes, source.type)) return false;
  if (source.legend !== undefined && !legendPositions.includes(source.legend as typeof legendPositions[number])) return false;
  if (source.showTitle !== undefined && typeof source.showTitle !== 'boolean') return false;
  if (source.titleRef !== undefined && (!record(source.titleRef) || !validSheetRange(source.titleRef, sheets))) return false;
  if (source.scatterStyle !== undefined && !['marker', 'line', 'lineMarker', 'smooth', 'smoothMarker'].includes(String(source.scatterStyle))) return false;
  if (source.grouping !== undefined && source.grouping !== 'standard' && source.grouping !== 'stacked') return false;
  if (source.anchor !== undefined) {
    if (!record(source.anchor) || ![source.anchor.from, source.anchor.to].every(marker => record(marker)
      && ['row', 'column', 'rowOffset', 'columnOffset'].every(key => Number.isSafeInteger(marker[key]) && Number(marker[key]) >= 0))) return false;
  }
  if (source.series === undefined) return validSheetRange(source, sheets);
  if (source.range !== undefined || !Array.isArray(source.series) || !source.series.length) return false;
  const reference = (vector: Record<string, unknown>) => validSheetRange(vector, sheets) && record(vector.range)
    && (vector.range.startRow === vector.range.endRow || vector.range.startColumn === vector.range.endColumn);
  const vector = (input: unknown) => record(input) && (Array.isArray(input.points)
    ? input.points.every(point => point === null || typeof point === 'string' || typeof point === 'number' && Number.isFinite(point))
    : reference(input));
  return source.series.every(item => record(item)
    && (item.title === undefined || typeof item.title === 'string')
    && (item.titleRef === undefined || record(item.titleRef) && reference(item.titleRef))
    && vector(item.values) && (item.categories === undefined || vector(item.categories)));
}

/** Validate the persisted boundary before passing a snapshot to the editor. Unknown plugin fields are retained. */
export function parseDocument(text: string): Result<Document> {
  try {
    const value: unknown = JSON.parse(text);
    if (!record(value) || value.format !== 'clearcell' || value.version !== 1 || !record(value.workbook)) throw new Error('This is not a supported Clearcell workbook.');
    const b = value.workbook;
    if (typeof b.id !== 'string' || !b.id || typeof b.name !== 'string' || typeof b.appVersion !== 'string' || typeof b.locale !== 'string' || !record(b.sheets) || !record(b.styles) || !Array.isArray(b.sheetOrder) || !b.sheetOrder.length || new Set(b.sheetOrder).size !== b.sheetOrder.length) throw new Error('Workbook structure is invalid.');
    for (const id of b.sheetOrder) {
      if (typeof id !== 'string' || !Object.hasOwn(b.sheets, id)) throw new Error('A worksheet is missing.');
      const sheet = b.sheets[id];
      if (!record(sheet) || sheet.id !== id || typeof sheet.name !== 'string' || !record(sheet.cellData)) throw new Error('Worksheet data is invalid.');
      if (!Number.isSafeInteger(sheet.rowCount) || Number(sheet.rowCount) < 1 || !Number.isSafeInteger(sheet.columnCount) || Number(sheet.columnCount) < 1) throw new Error('Worksheet dimensions are invalid.');
      if (record(sheet.custom) && sheet.custom[scenarioCatalogKey] !== undefined && !isScenarioCatalog(sheet.custom[scenarioCatalogKey])) throw new Error('Worksheet scenarios are invalid.');
      if (sheet.mergeData != null && (!Array.isArray(sheet.mergeData) || !sheet.mergeData.every(range => record(range) && ['startRow','endRow','startColumn','endColumn'].every(key => Number.isSafeInteger(range[key]) && Number(range[key]) >= 0) && Number(range.endRow) >= Number(range.startRow) && Number(range.endColumn) >= Number(range.startColumn) && Number(range.endRow) < Number(sheet.rowCount) && Number(range.endColumn) < Number(sheet.columnCount)))) throw new Error('Merged cell ranges are invalid.');
      for (const [r, row] of Object.entries(sheet.cellData)) {
        if (!/^\d+$/.test(r) || !Number.isSafeInteger(+r) || +r >= Number(sheet.rowCount) || !record(row)) throw new Error('Invalid cell row.');
        for (const [c, cell] of Object.entries(row)) {
          if (!/^\d+$/.test(c) || !Number.isSafeInteger(+c) || +c >= Number(sheet.columnCount) || (cell !== null && !record(cell))) throw new Error('Invalid cell data.');
          if (record(cell) && ((cell.f != null && typeof cell.f !== 'string') || (cell.v != null && !['string','number','boolean'].includes(typeof cell.v)))) throw new Error('Invalid cell value.');
        }
      }
    }
    if (!Array.isArray(value.charts) || !Array.isArray(value.warnings) || !value.warnings.every(w => typeof w === 'string') || typeof value.updatedAt !== 'string') throw new Error('Workbook metadata is invalid.');
    if (value.pivots !== undefined && !Array.isArray(value.pivots)) throw new Error('Pivot table data is invalid.');
    for (const chart of value.charts) {
      if (!validChart(chart, b.sheets)) {
        throw new Error('Chart data is invalid.');
      }
    }
    const pivotIds = new Set<string>();
    for (const pivot of value.pivots ?? []) {
      if (!record(pivot) || !validRangeSource(pivot, b.sheets) || !record(pivot.range)
        || !isPivotLayout(pivot, Number(pivot.range.endColumn) - Number(pivot.range.startColumn) + 1)
        || (pivot.destination !== undefined && !validPivotDestination(pivot.destination, b.sheets))
        || pivotIds.has(String(pivot.id))) throw new Error('Pivot table data is invalid.');
      pivotIds.add(String(pivot.id));
    }
    if (value.queries !== undefined && !Array.isArray(value.queries)) throw new Error('Query data is invalid.');
    const queryIds = new Set<string>();
    for (const query of value.queries ?? []) {
      if (!record(query) || !validRangeSource(query, b.sheets) || typeof query.hasHeader !== 'boolean'
        || queryIds.has(String(query.id))) throw new Error('Query data is invalid.');
      if (query.load !== undefined) {
        const destination = query.load;
        if (!record(destination) || typeof destination.sheetId !== 'string' || !Object.hasOwn(b.sheets, destination.sheetId)
          || !Number.isSafeInteger(destination.row) || Number(destination.row) < 0
          || !Number.isSafeInteger(destination.column) || Number(destination.column) < 0
          || destination.tableId !== undefined && (typeof destination.tableId !== 'string' || !destination.tableId)) {
          throw new Error('Query worksheet destination is invalid.');
        }
        const target = b.sheets[destination.sheetId];
        if (!record(target) || Number(destination.row) >= Number(target.rowCount) || Number(destination.column) >= Number(target.columnCount)) {
          throw new Error('Query worksheet destination is outside its worksheet.');
        }
      }
      if (query.language === 'm') {
        if (typeof query.source !== 'string' || !query.source.trim()) throw new Error('Power Query source is invalid.');
        if (query.excelMember !== undefined && (!record(query.excelMember) || typeof query.excelMember.group !== 'string'
          || !query.excelMember.group || typeof query.excelMember.name !== 'string' || !query.excelMember.name
          || query.excelMember.shared !== undefined && typeof query.excelMember.shared !== 'boolean')) {
          throw new Error('Excel Power Query section metadata is invalid.');
        }
      } else if (query.language !== undefined || !Array.isArray(query.steps) || !query.steps.length || !query.steps.every(isTransform)) {
        throw new Error('Query steps are invalid.');
      }
      queryIds.add(String(query.id));
    }
    if (value.macros !== undefined && !Array.isArray(value.macros)) throw new Error('Saved macros are invalid.');
    const macroIds = new Set<string>();
    for (const macro of value.macros ?? []) {
      if (!record(macro) || typeof macro.id !== 'string' || !macro.id || macroIds.has(macro.id)
        || typeof macro.title !== 'string' || !macro.title.trim()
        || typeof macro.procedure !== 'string' || !isProcedureName(macro.procedure)
        || typeof macro.source !== 'string' || !macro.source.trim() || macro.source.length > 65_536) {
        throw new Error('A saved macro is invalid.');
      }
      macroIds.add(macro.id);
    }
    if (value.dataModel !== undefined && !isDataModel(value.dataModel)) throw new Error('Workbook data model is invalid.');
    if (value.vba !== undefined && !isVbaProject(value.vba)) throw new Error('VBA project data is invalid.');
    return { ok: true, value: value as unknown as Document };
  } catch (error) { return { ok: false, error: error instanceof Error ? error.message : 'Cannot read workbook.' }; }
}

export function cellText(cell: ICellData | null | undefined): string | number | boolean {
  if (cell?.p?.body?.dataStream) return RichTextValue.create(cell.p).toPlainText();
  return cell?.v ?? '';
}
