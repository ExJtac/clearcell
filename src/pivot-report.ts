import { CellValueType, DateSystem, numfmt, type ICellData, type IRange, type IWorkbookData } from '@univerjs/core';
import type { Scalar } from './analytics';
import { excelCellError, excelTextCellType, setExcelCellError } from './formulas/xlsx-errors';
import { cellText, validPivotDestination } from './model';
import { insertAxisItem, pivotColumnFields, pivotRowFields, pivotSubtotalCaption, summarizePivot, type PivotSourceErrors, type PivotSpec } from './pivot';
import { pivotDateFieldFormats } from './pivot-dates';
import { isPivotLookup, type PivotLookup, type PivotLookupAxis, type PivotLookupValue } from './pivot-lookup';
import { isPivotResultError } from './pivot-values';
import { cellCount, maxColumns, maxRows, reference } from './xlsx-package';
import { maxPivotCells } from './xlsx-pivot/package';

type Worksheet = IWorkbookData['sheets'][string];

export type PivotPlan = {
  pivot: PivotSpec;
  name: string;
  headers: string[];
  sourceName: string;
  outputName: string;
  outputSheetId: string;
  formatCells: (string | undefined)[];
  destination: IRange;
  filterRange?: IRange;
  lookup?: PivotLookup;
  records: Scalar[][];
  errors: PivotSourceErrors;
  dateSystem: DateSystem;
  summary: ReturnType<typeof summarizePivot>;
};
type NumberFormat = (row: number, column: number) => string | undefined;
type GridBlock = { range: IRange; rows: Scalar[][]; numberFormat: NumberFormat };
type LiveReport = { pivotId: string; protectedRanges?: IRange[] };
type PivotDestination = NonNullable<PivotSpec['destination']>;
const reportMarker = 'clearcellPivotOutput';

const newGrid = { rowCount: 1000, columnCount: 52, defaultColumnWidth: 110, defaultRowHeight: 25 };
function nameForSheet(name: string, taken: Set<string>) {
  const cleaned = name.replace(/[:\\/?*\[\]\x00-\x1f]/g, ' ').trim().replace(/^'+|'+$/g, '').trim() || 'Pivot';
  for (let index = 1; ; index++) {
    const suffix = index === 1 ? '' : ` ${index}`;
    const candidate = cleaned.slice(0, 31 - suffix.length).replace(/'+$/, '') + suffix;
    if (!taken.has(candidate.toLowerCase())) {
      taken.add(candidate.toLowerCase());
      return candidate;
    }
  }
}

function nameForPivot(title: string, taken: Set<string>) {
  const base = title.trim().replace(/[\x00-\x1f]/g, ' ').slice(0, 220) || 'PivotTable';
  for (let index = 1; ; index++) {
    const name = index === 1 ? base : `${base} ${index}`;
    if (!taken.has(name.toLowerCase())) {
      taken.add(name.toLowerCase());
      return name;
    }
  }
}

function pivotSource(book: IWorkbookData, pivot: PivotSpec) {
  const sheet = book.sheets[pivot.sheetId];
  const range = pivot.range;
  if (!sheet || range.endRow >= (sheet.rowCount ?? maxRows) || range.endColumn >= (sheet.columnCount ?? maxColumns) || cellCount(range) > maxPivotCells) {
    throw new Error(`The source range of "${pivot.title}" is unavailable or too large.`);
  }
  const rows: Scalar[][] = [];
  const errors = new Map<Scalar[], Map<number, string>>();
  for (let r = range.startRow; r <= range.endRow; r++) {
    const row: Scalar[] = [];
    let rowErrors: Map<number, string> | undefined;
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = sheet.cellData?.[r]?.[c];
      const richText = Boolean(cell?.p?.body?.dataStream);
      const value = cell && richText ? cellText(cell) : cell?.v ?? null;
      if (cell && typeof value === 'string' && value.startsWith('#') && !richText) {
        const error = excelCellError(cell, value);
        if (error) (rowErrors ??= new Map()).set(c - range.startColumn, error.error);
      }
      row.push(cell?.t === CellValueType.BOOLEAN && value !== null ? value === true || value === 1 : value);
    }
    rows.push(row);
    if (rowErrors) errors.set(row, rowErrors);
  }
  return { rows, errors };
}

function contains(range: IRange, row: number, column: number) {
  return range.startRow <= row && row <= range.endRow && range.startColumn <= column && column <= range.endColumn;
}

function overlaps(a: IRange, b: IRange) {
  return a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
}

function placeAt(row: number, column: number, body: Scalar[][], filters: Scalar[][], bodyFormat: NumberFormat, filterFormats: (string | undefined)[]): GridBlock[] {
  const range = (startRow: number, startColumn: number, rows: Scalar[][]) => ({
    startRow, startColumn, endRow: startRow + rows.length - 1, endColumn: startColumn + rows[0].length - 1,
  });
  const blocks: GridBlock[] = [{ range: range(row, column, body), rows: body, numberFormat: bodyFormat }];
  if (filters.length) blocks.push({
    range: range(row - filters.length - 1, column, filters), rows: filters, numberFormat: (row, column) => column === 1 ? filterFormats[row] : undefined,
  });
  return blocks;
}

function fits(sheet: Worksheet | undefined, previous: IRange[], blocks: GridBlock[], protectedAreas: IRange[], live: boolean) {
  if (!sheet) return false;
  const blocked = [...protectedAreas, ...(sheet.mergeData ?? [])];
  const ranges = blocks.map(block => block.range);
  const rowCount = live ? sheet.rowCount ?? maxRows : maxRows;
  const columnCount = live ? sheet.columnCount ?? maxColumns : maxColumns;
  if ((live ? [...previous, ...ranges] : ranges).some(range => range.startRow < 0 || range.endRow >= rowCount || range.endColumn >= columnCount)
    || [...previous, ...ranges].some(range => blocked.some(area => overlaps(range, area)))) return false;

  return ranges.every(range => {
    for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = sheet.cellData?.[r]?.[c];
      if (!previous.some(area => contains(area, r, c)) && (cell?.v != null || cell?.f || cell?.si || cell?.p || live && cell?.custom)) return false;
    }
    return true;
  });
}

function place(sheet: Worksheet, blocks: GridBlock[], styles: IWorkbookData['styles'], preserveErrors: boolean, previous: IRange[] = []): Worksheet {
  const cellData = { ...sheet.cellData };
  const editedRows = new Set<number>();
  function editRow(row: number) {
    if (!editedRows.has(row)) {
      cellData[row] = { ...cellData[row] };
      editedRows.add(row);
    }
    return cellData[row];
  }
  if (previous.length) {
    for (const entry of Object.keys(cellData)) {
      const r = Number(entry);
      const intersecting = previous.filter(area => area.startRow <= r && r <= area.endRow);
      if (!intersecting.length) continue;
      for (const column of Object.keys(cellData[r])) {
        const c = Number(column);
        if (intersecting.some(area => contains(area, r, c)) && !blocks.some(block => contains(block.range, r, c))) delete editRow(r)[c];
      }
    }
  }
  for (const { range, rows, numberFormat } of blocks) rows.forEach((row, r) => row.forEach((value, c) => {
    const rowIndex = range.startRow + r;
    const columnIndex = range.startColumn + c;
    const target = editRow(rowIndex);
    const style = target[columnIndex]?.s;
    const styleData = typeof style === 'string' ? styles[style] : style;
    const pattern = numberFormat(r, c);
    // An ordinary measure can replace a previously exported percentage. Keep the
    // existing cell styling while removing the earlier percent scale.
    const applyFormat = typeof value === 'number' && pattern
      && (pattern !== 'General' || Boolean(styleData?.n?.pattern && numfmt.isPercentFormat(styleData.n.pattern)));
    const cell: ICellData = {
      v: value,
      t: value === null ? undefined : typeof value === 'boolean' ? CellValueType.BOOLEAN
        : typeof value === 'number' ? CellValueType.NUMBER
          : excelTextCellType(value),
      s: applyFormat ? { ...styleData, n: { pattern } }
        : style ?? (r === 0 ? { bl: 1 } : undefined),
    };
    if (preserveErrors && pattern && isPivotResultError(value)) setExcelCellError(cell, value);
    target[columnIndex] = cell;
  }));
  return {
    ...sheet, cellData,
    rowCount: Math.max(sheet.rowCount ?? newGrid.rowCount, ...blocks.map(block => block.range.endRow + 1)),
    columnCount: Math.max(sheet.columnCount ?? newGrid.columnCount, ...blocks.map(block => block.range.endColumn + 1)),
  };
}

function previousAreas(destination: PivotSpec['destination']): IRange[] {
  if (!destination) return [];
  return destination.filterRange ? [destination.range, destination.filterRange] : [destination.range];
}

export function pivotReportDestination(book: IWorkbookData, pivot: PivotSpec): PivotSpec['destination'] {
  const destination = pivot.destination;
  if (!destination || !Object.hasOwn(book.sheets, destination.sheetId)) return undefined;
  if (!destination.linked) return destination;
  const sheet = book.sheets[destination.sheetId];
  const { startRow, startColumn } = destination.range;
  const marked = pivotReportMarker(sheet.cellData?.[startRow]?.[startColumn], pivot);
  if (!marked || previousAreas(marked).some(range => range.endRow >= (sheet.rowCount ?? maxRows) ||
    range.endColumn >= (sheet.columnCount ?? maxColumns) || cellCount(range) > maxPivotCells)) return undefined;
  return marked;
}

export function pivotReportMarker(cell: ICellData | null | undefined, pivot: PivotSpec) {
  const location = pivot.destination;
  const marker = cell?.custom?.[reportMarker];
  if (!location || !marker || typeof marker !== 'object' || !('pivotId' in marker) || marker.pivotId !== pivot.id || !('destination' in marker)
    || !validPivotDestination(marker.destination, { [location.sheetId]: true }) || !marker.destination.linked
    || marker.destination.range.startRow !== location.range.startRow || marker.destination.range.startColumn !== location.range.startColumn) return undefined;
  return marker.destination;
}

export function markPivotReport(sheet: Worksheet, pivotId: string, destination: PivotDestination) {
  const { startRow, startColumn } = destination.range;
  const anchor = sheet.cellData![startRow][startColumn];
  anchor.custom = { ...anchor.custom, [reportMarker]: { pivotId, destination } };
}

export function pivotReportCells(previous: PivotDestination, next: PivotDestination, before: Worksheet, after: Worksheet) {
  const value: Record<number, Record<number, ICellData>> = {};
  const oldAreas = previousAreas(previous);
  const newAreas = previousAreas(next);
  const write = (row: number, column: number, cell?: ICellData) => {
    const custom = { ...before.cellData?.[row]?.[column]?.custom, ...cell?.custom };
    (value[row] ??= {})[column] = {
      v: null, t: null, f: null, p: null, si: null, ref: null, xf: null, ...cell,
      ...(Object.keys(custom).length ? { custom } : {}),
    };
  };
  for (const range of newAreas) {
    for (let row = range.startRow; row <= range.endRow; row++) for (let column = range.startColumn; column <= range.endColumn; column++) {
      write(row, column, after.cellData?.[row]?.[column]);
    }
  }
  for (const [rowKey, cells] of Object.entries(before.cellData ?? {})) {
    const row = Number(rowKey);
    const areas = oldAreas.filter(area => area.startRow <= row && row <= area.endRow);
    if (!areas.length) continue;
    for (const columnKey of Object.keys(cells)) {
      const column = Number(columnKey);
      if (!value[row]?.[column] && areas.some(area => contains(area, row, column))) write(row, column);
    }
  }
  const regions = [...oldAreas, ...newAreas];
  const range = {
    startRow: Math.min(...regions.map(area => area.startRow)), endRow: Math.max(...regions.map(area => area.endRow)),
    startColumn: Math.min(...regions.map(area => area.startColumn)), endColumn: Math.max(...regions.map(area => area.endColumn)),
  };
  return { range, value };
}

function sourceNumberFormat(book: IWorkbookData, pivot: PivotSpec, row: number, field: number) {
  const sheet = book.sheets[pivot.sheetId];
  const column = pivot.range.startColumn + field;
  const rowIndex = pivot.range.startRow + row;
  const resolve = (style: Worksheet['defaultStyle']) => typeof style === 'string' ? book.styles[style] : style;
  return resolve(sheet.cellData?.[rowIndex]?.[column]?.s)?.n?.pattern
    ?? resolve(sheet.rowData?.[rowIndex]?.s)?.n?.pattern
    ?? resolve(sheet.columnData?.[column]?.s)?.n?.pattern
    ?? resolve(sheet.defaultStyle)?.n?.pattern;
}

function filterNumberFormat(book: IWorkbookData, pivot: PivotSpec, sheetValues: Scalar[][], field: number, value: Scalar) {
  if (typeof value !== 'number') return undefined;
  const row = sheetValues.findIndex((row, index) => index > 0 && row[field] === value);
  return row < 1 ? undefined : sourceNumberFormat(book, pivot, row, field);
}

function reportLookup(pivot: PivotSpec, summary: PivotPlan['summary'], axisHeaders: string[], sourceHeaders: string[], range: IRange, dateSystem: DateSystem) {
  const item = (field: number, value: Scalar): PivotLookupValue => {
    const pattern = summary.dateFormats.get(field);
    return typeof value === 'number' && pattern ? { date: value, label: numfmt.format(pattern, value, { dateSystem, throws: false }) } : value;
  };
  const axis = (fields: number[], entries: PivotPlan['summary']['rowItems'], grand: boolean, measurePosition?: number): PivotLookupAxis => {
    const visible = entries.map(({ path, measure, subtotalAggregate, innerSubtotal }) => subtotalAggregate || innerSubtotal ? null
      : { values: path.map((value, index) => item(fields[index], value)), measure });
    if (grand) {
      for (const measure of measurePosition === undefined ? [undefined] : summary.measures.map((_, index) => index)) {
        visible.push({ values: [], measure });
      }
    }
    return { fields: fields.map(field => axisHeaders[field]), entries: visible };
  };
  const lookup = {
    dataRow: summary.headerRows, dataColumn: summary.rowHeadings.length,
    measures: summary.measures.map(({ field }, index) => ({ caption: summary.measureNames[index], source: sourceHeaders[field] })),
    rows: axis(pivotRowFields(pivot), summary.rowItems, summary.columnTotals, summary.rowMeasurePosition),
    columns: axis(pivotColumnFields(pivot), summary.columnItems, summary.rowTotals, summary.columnMeasurePosition),
    filters: (pivot.reportFilters ?? []).flatMap(({ field, selection }) => selection?.mode !== 'one' ? []
      : [{ field: axisHeaders[field], value: item(field, selection.value) }]),
  };
  return isPivotLookup(lookup, range) ? lookup : undefined;
}

export function preparePivotReports(book: IWorkbookData, pivots: PivotSpec[], live?: LiveReport) {
  if (!pivots.length) return { book, plans: [] as PivotPlan[] };
  const result = { ...book, sheets: { ...book.sheets }, sheetOrder: [...book.sheetOrder] };
  const sheetNames = new Set(book.sheetOrder.map(id => (book.sheets[id].name ?? '').toLowerCase()));
  const pivotNames = new Map<string, Set<string>>();
  const placed = new Map<string, IRange[]>();
  const plans: PivotPlan[] = [];
  const dateSystem = book.dateSystem ?? DateSystem.Date1900;
  const today = new Date();
  for (const pivot of pivots) {
    if (live && pivot.id !== live.pivotId) continue;
    const rowFields = pivotRowFields(pivot);
    const columnFields = pivotColumnFields(pivot);
    if (columnFields.some(field => rowFields.includes(field))) throw new Error(`Choose distinct row and column fields in "${pivot.title}".`);
    const { rows: source, errors } = pivotSource(book, pivot);
    const headers = source[0].map(cell => String(cell ?? '').trim());
    if (headers.some(name => !name || name.length > 255) || new Set(headers.map(header => header.toLowerCase())).size !== headers.length) {
      throw new Error(`"${pivot.title}" needs unique, nonempty source headers of at most 255 characters.`);
    }
    const dateGroups = pivot.dateGroups ?? [];
    const axisHeaders = [...headers, ...dateGroups.map(group => group.name)];
    if (new Set([...axisHeaders, ...(pivot.calculatedFields ?? []).map(field => field.name)].map(name => name.toLowerCase())).size
      !== axisHeaders.length + (pivot.calculatedFields?.length ?? 0)) throw new Error(`"${pivot.title}" needs unique source, date grouping, and calculated field names.`);
    const dateFields = [...rowFields, ...columnFields, ...(pivot.reportFilters ?? []).map(filter => filter.field), ...dateGroups.map(group => group.field)];
    const { displayed } = pivotDateFieldFormats(source, (row, field) => sourceNumberFormat(book, pivot, row, field), dateFields);
    const summary = summarizePivot(source, pivot, dateSystem, today, { dateFormats: displayed, errors });
    const rows = summary.output.map(row => [...row]);
    const columnMeasurePosition = summary.columnMeasurePosition;
    const columnLevels = insertAxisItem(columnFields, columnMeasurePosition, -2);
    if (summary.headerRows > 1) {
      const width = rows[0].length;
      const multiple = columnMeasurePosition !== undefined;
      const measureCount = multiple ? summary.measures.length : 1;
      const rowWidth = summary.rowHeadings.length;
      const caption = Array<Scalar>(width).fill(null);
      if (summary.measures.length === 1 && !summary.labelOnlyMeasure) caption[0] = summary.measureNames[0];
      if (!columnFields.length) caption[rowWidth] = 'Values';
      columnLevels.forEach((field, level) => {
        if (rowWidth + level >= width) return;
        if (field !== -2) caption[rowWidth + level] = axisHeaders[field];
        else if (level < columnFields.length) caption[rowWidth + level] = 'Values';
      });
      const rowHeadings = summary.labelOnlyMeasure ? [null]
        : insertAxisItem(rowFields.map(field => axisHeaders[field]), summary.rowMeasurePosition, 'Values');
      const axisCoordinates = summary.columnItems.map(({ path, measure }) =>
        insertAxisItem(columnFields.map((_, level) => path[level]), columnMeasurePosition, measure));
      const labels = columnLevels.map((field, level) => {
        const last = level === columnLevels.length - 1;
        const row = last ? rowHeadings : Array<null>(rowWidth).fill(null);
        const category = level - Number(columnMeasurePosition !== undefined && columnMeasurePosition < level);
        const values = summary.columnItems.map(({ path, subtotal, subtotalAggregate, measure }, column) => {
          const previous = summary.columnItems[column - 1];
          const sameSubtotal = subtotal === previous?.subtotal && subtotalAggregate === previous?.subtotalAggregate;
          const coordinates = axisCoordinates[column];
          const repeats = previous && sameSubtotal
            && coordinates.slice(0, level + 1).every((value, index) => value === axisCoordinates[column - 1][index]);
          if (field === -2) return last || !repeats ? summary.measureNames[measure!] : null;
          if (subtotal) {
            return category === path.length - 1 && (last || !repeats)
              ? pivotSubtotalCaption(summary.axisCaption(field, path[category]), subtotalAggregate) : null;
          }
          return last || !repeats ? path[category] ?? null : null;
        });
        let totals: Scalar[] = [];
        if (summary.rowTotals) {
          if (category === columnFields.length - 1 && field !== -2) {
            totals = multiple ? summary.measureNames.map(name => `Total ${name}`) : ['Grand Total'];
          } else totals = Array<null>(measureCount).fill(null);
        }
        return [...row, ...values, ...totals];
      });
      rows.splice(0, 1, caption, ...labels);
    }
    if (rows[0].length > maxColumns || rows.length > maxRows) throw new Error(`"${pivot.title}" exceeds Excel worksheet dimensions.`);
    // A pivot's on-sheet cache needs raw axis values. Excel labels blanks through its pivot items.
    summary.rowItems.forEach(({ path, subtotal }, index) => {
      path.forEach((value, level) => {
        if (subtotal && level === path.length - 1) return;
        const column = level + Number(summary.rowMeasurePosition !== undefined && level >= summary.rowMeasurePosition);
        rows[index + summary.headerRows][column] = value;
      });
    });

    const pages = pivot.reportFilters ?? [];
    const filters = pages.map(page => {
      const selection = page.selection;
      const label = selection?.mode === 'one' ? selection.value ?? '(blank)' : selection ? '(Multiple Items)' : '(All)';
      return [axisHeaders[page.field], label];
    });
    const formats = pages.map(page => page.selection?.mode === 'one' ? filterNumberFormat(book, pivot, source, page.field, page.selection.value) : undefined);
    const bodyFormat: NumberFormat = (row, column) => {
      const headerField = columnLevels[row - 1];
      if (headerField !== undefined && headerField !== -2 && column >= summary.rowHeadings.length && typeof rows[row][column] === 'number') {
        return summary.dateFormats.get(headerField);
      }
      const dataRow = row - summary.headerRows + 1;
      return summary.numberFormat(dataRow, column) ?? (summary.measureAt(dataRow, column) ? 'General' : undefined);
    };
    const prior = pivotReportDestination(book, pivot);
    if (live && pivot.destination && !prior) throw new Error('The PivotTable output moved or its anchor was cleared. Unlink it to load a new report.');
    const priorAreas = previousAreas(prior);
    const protectedAreas = prior ? [
      ...pivots.filter(item => item.sheetId === prior.sheetId).map(item => item.range),
      ...pivots.filter(item => item.id !== pivot.id).flatMap(item => {
        const destination = pivotReportDestination(book, item);
        return destination?.sheetId === prior.sheetId ? previousAreas(destination) : [];
      }),
      ...(live?.protectedRanges ?? []),
      ...(placed.get(prior.sheetId) ?? []),
    ] : [];
    const existing = prior && placeAt(prior.range.startRow, prior.range.startColumn, rows, filters, bodyFormat, formats);
    let blocks: GridBlock[];
    let outputName: string;
    let outputSheetId: string;
    if (prior && existing && fits(result.sheets[prior.sheetId], priorAreas, existing, protectedAreas, Boolean(live))) {
      blocks = existing;
      result.sheets[prior.sheetId] = place(result.sheets[prior.sheetId], blocks, result.styles, pivot.errorCaption === undefined, priorAreas);
      outputName = result.sheets[prior.sheetId].name ?? 'Sheet';
      outputSheetId = prior.sheetId;
      placed.set(prior.sheetId, [...(placed.get(prior.sheetId) ?? []), ...blocks.map(block => block.range)]);
    } else {
      if (prior && live) throw new Error('The PivotTable does not fit in its worksheet. Clear space around the report or unlink it to load a new sheet.');
      const name = nameForSheet(pivot.title, sheetNames);
      let id = `pivot-sheet-${result.sheetOrder.length + 1}`;
      while (Object.hasOwn(result.sheets, id)) id += '-';
      blocks = placeAt(pages.length ? pages.length + 1 : 0, 0, rows, filters, bodyFormat, formats);
      if (blocks.some(block => block.range.endRow >= maxRows || block.range.endColumn >= maxColumns)) {
        throw new Error(`"${pivot.title}" exceeds Excel worksheet dimensions.`);
      }
      result.sheets[id] = place({ ...newGrid, id, name, cellData: {} }, blocks, result.styles, pivot.errorCaption === undefined);
      result.sheetOrder.push(id);
      outputName = name;
      outputSheetId = id;
    }
    const destination = blocks[0].range;
    const records = source.slice(1).filter(row => row.some(value => value !== null && value !== ''));
    const formatCells = headers.map((_header, column) => {
      const offset = source.findIndex((row, index) => index > 0 && typeof row[column] === 'number');
      if (offset < 1) return undefined;
      const row = pivot.range.startRow + offset;
      const col = pivot.range.startColumn + column;
      return reference({ startRow: row, endRow: row, startColumn: col, endColumn: col }).split(':')[0];
    });
    const names = pivotNames.get(outputName) ?? new Set<string>();
    pivotNames.set(outputName, names);
    const lookup = live ? reportLookup(pivot, summary, axisHeaders, [...headers, ...(pivot.calculatedFields ?? []).map(field => field.name)], destination, dateSystem) : undefined;
    plans.push({ pivot, name: nameForPivot(pivot.title, names), headers, records, errors, formatCells, dateSystem, lookup,
      sourceName: book.sheets[pivot.sheetId].name ?? 'Sheet', outputName, outputSheetId, destination, filterRange: blocks[1]?.range, summary });
  }
  return { book: result, plans };
}
