import JSZip from 'jszip';
import { CellValueType, DateSystem, numfmt, type ICellData, type IRange, type IWorkbookData } from '@univerjs/core';
import type { Scalar } from '../analytics';
import { encodeExcelFormula } from '../formulas/excel-syntax';
import { pivotFormulaText } from '../pivot-calculations';
import { pivotDateGroupUnits } from '../pivot-date-groups';
import { cellText } from '../model';
import { hiddenPivotItems, insertAxisItem, pivotCategory, pivotColumnFields, pivotRowFields, pivotSubtotalCaption, pivotSubtotalFunctions, selectedPivotItems, summarizePivot, type PivotSourceErrors, type PivotSpec } from '../pivot';
import { isPivotDateSerial, pivotDateFieldFormats, pivotTimestampFormat } from '../pivot-dates';
import { writePivotFilters } from './advanced-filters';
import { excelPivotSubtotals } from './subtotals';
import { excelCellError, excelTextCellType, setExcelCellError } from '../formulas/xlsx-errors';
import { isExtendedPivotValueDisplay, isPivotResultError, pivotDisplayNumberFormat, pivotIndexFormat } from '../pivot-values';
import { addRootChildren, contentTypesPart, officeRelationshipNamespace, readPart, scanXml, workbookPart, xmlText, xstring } from '../xlsx-package';
import {
  addRelationship, cellCount, isPartTag, maxColumns, maxRows, reference, relationType, spreadsheetNamespace, target,
  workbookStructure, xmlDeclaration,
} from '../xlsx-package';
import { maxPivotCells, pivotDataFieldExtension, pivotRelativeBaseItems } from './package';

type Worksheet = IWorkbookData['sheets'][string];

type PivotPlan = {
  pivot: PivotSpec;
  name: string;
  headers: string[];
  sourceName: string;
  outputName: string;
  formatCells: (string | undefined)[];
  destination: IRange;
  records: Scalar[][];
  errors: PivotSourceErrors;
  dateSystem: DateSystem;
  summary: ReturnType<typeof summarizePivot>;
};
type NumberFormat = (row: number, column: number) => string | undefined;
type GridBlock = { range: IRange; rows: Scalar[][]; numberFormat: NumberFormat };

const newGrid = { rowCount: 1000, columnCount: 52, defaultColumnWidth: 110, defaultRowHeight: 25 };
const xmlBool = (value: boolean) => value ? '1' : '0';
const xmlNamespace = `xmlns="${spreadsheetNamespace}" xmlns:r="${officeRelationshipNamespace}"`;
const contentTypePrefix = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const cachedParts = ['pivotTable', 'pivotCacheDefinition', 'pivotCacheRecords'] as const;
const absentAxisItem = 1048832; // OOXML indexes a position with no pivot item using this value.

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

function fits(sheet: Worksheet | undefined, previous: IRange[], blocks: GridBlock[], protectedAreas: IRange[]) {
  if (!sheet) return false;
  const blocked = [...protectedAreas, ...(sheet.mergeData ?? [])];
  const ranges = blocks.map(block => block.range);
  if (ranges.some(range => range.startRow < 0 || range.endRow >= maxRows || range.endColumn >= maxColumns)
    || [...previous, ...ranges].some(range => blocked.some(area => overlaps(range, area)))) return false;

  return ranges.every(range => {
    for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = sheet.cellData?.[r]?.[c];
      if (!previous.some(area => contains(area, r, c)) && (cell?.v != null || cell?.f || cell?.p)) return false;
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

export function prepareExcelPivots(book: IWorkbookData, pivots: PivotSpec[]) {
  if (!pivots.length) return { book, plans: [] as PivotPlan[] };
  const result = { ...book, sheets: { ...book.sheets }, sheetOrder: [...book.sheetOrder] };
  const sheetNames = new Set(book.sheetOrder.map(id => (book.sheets[id].name ?? '').toLowerCase()));
  const pivotNames = new Map<string, Set<string>>();
  const placed = new Map<string, IRange[]>();
  const plans: PivotPlan[] = [];
  const dateSystem = book.dateSystem ?? DateSystem.Date1900;
  const today = new Date();
  for (const pivot of pivots) {
    const rowFields = pivotRowFields(pivot);
    const columnFields = pivotColumnFields(pivot);
    if (columnFields.some(field => rowFields.includes(field))) throw new Error(`Choose distinct row and column fields in "${pivot.title}" before exporting to Excel.`);
    const { rows: source, errors } = pivotSource(book, pivot);
    const headers = source[0].map(cell => String(cell ?? '').trim());
    if (headers.some(name => !name || name.length > 255) || new Set(headers.map(header => header.toLowerCase())).size !== headers.length) {
      throw new Error(`"${pivot.title}" needs unique, nonempty source headers of at most 255 characters for Excel export.`);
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
    const prior = pivot.destination;
    const priorAreas = previousAreas(prior);
    const protectedAreas = prior ? [
      ...pivots.filter(item => item.sheetId === prior.sheetId).map(item => item.range),
      ...pivots.filter(item => item.id !== pivot.id && item.destination?.sheetId === prior.sheetId).flatMap(item => previousAreas(item.destination)),
      ...(placed.get(prior.sheetId) ?? []),
    ] : [];
    const existing = prior && placeAt(prior.range.startRow, prior.range.startColumn, rows, filters, bodyFormat, formats);
    let blocks: GridBlock[];
    let outputName: string;
    if (prior && existing && fits(result.sheets[prior.sheetId], priorAreas, existing, protectedAreas)) {
      blocks = existing;
      result.sheets[prior.sheetId] = place(result.sheets[prior.sheetId], blocks, result.styles, pivot.errorCaption === undefined, priorAreas);
      outputName = result.sheets[prior.sheetId].name ?? 'Sheet';
      placed.set(prior.sheetId, [...(placed.get(prior.sheetId) ?? []), ...blocks.map(block => block.range)]);
    } else {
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
    plans.push({ pivot, name: nameForPivot(pivot.title, names), headers, records, errors, formatCells, dateSystem,
      sourceName: book.sheets[pivot.sheetId].name ?? 'Sheet', outputName, destination, summary });
  }
  return { book: result, plans };
}

function sharedElement(value: Scalar) {
  if (value === null) return '<m/>';
  if (typeof value === 'boolean') return `<b v="${xmlBool(value)}"/>`;
  if (typeof value === 'number') return `<n v="${value}"/>`;
  return `<s v="${xstring(value)}"/>`;
}

function cacheDate(value: Scalar, dateSystem: DateSystem) {
  if (!isPivotDateSerial(value)) return undefined;
  const day = Math.floor(value);
  // XML uses Gregorian dates. Keep Excel's two fictional calendar days as numbers.
  if (dateSystem === DateSystem.Date1900 ? day === 0 || day === 60 : day >= 2_957_004) return undefined;
  return numfmt.format(pivotTimestampFormat, value, { dateSystem, throws: false }).replace(' ', 'T').replace(/\.000$/, '');
}

function cacheXml(plan: PivotPlan, recordsId: string, formats: number[]) {
  const shared = plan.headers.map((): { value: Scalar; error?: string }[] => []);
  const plainIndexes = plan.headers.map(() => new Map<Scalar, number>());
  const errorIndexes: Map<Scalar, number>[] = [];
  const indexItem = (field: number, value: Scalar, error?: string) => {
    const indexes = error ? (errorIndexes[field] ??= new Map()) : plainIndexes[field];
    const existing = indexes.get(value);
    if (existing !== undefined) return existing;
    const index = shared[field].length;
    shared[field].push({ value, error });
    indexes.set(value, index);
    return index;
  };
  const records = plan.records.map(record => {
    const errors = plan.errors.get(record);
    const fields = record.map((cell, field) => `<x v="${indexItem(field, pivotCategory(cell), errors?.get(field))}"/>`);
    return `<r>${fields.join('')}</r>`;
  }).join('');
  const addMissingItem = (field: number, value: Scalar) => {
    if (field >= plan.headers.length) return;
    if (!plainIndexes[field].has(value) && !errorIndexes[field]?.has(value)) indexItem(field, value);
  };
  for (const page of plan.pivot.reportFilters ?? []) {
    const values = page.selection?.mode === 'one' ? [page.selection.value] : page.selection?.hidden ?? [];
    for (const value of values) addMissingItem(page.field, value);
  }
  for (const { field, items: values } of plan.pivot.hiddenSourceItems ?? []) {
    for (const value of values) addMissingItem(field, value);
  }
  for (const measure of plan.summary.measures) {
    if (measure.baseField !== undefined && typeof measure.baseItem === 'object') addMissingItem(measure.baseField, measure.baseItem.value);
  }
  const items = plainIndexes.map((ordinary, field) => {
    if (!errorIndexes[field]) return ordinary;
    const first = new Map<Scalar, number>();
    for (const [index, { value }] of shared[field].entries()) if (!first.has(value)) first.set(value, index);
    return first;
  });
  const groups = plan.pivot.dateGroups ?? [];
  const calculationCount = plan.pivot.calculatedFields?.length ?? 0;
  const priorities = Object.keys(pivotDateGroupUnits);
  const parents = new Map<number, { index: number; priority: number }>();
  groups.forEach(({ field, unit }, group) => {
    const priority = priorities.indexOf(unit);
    if (!parents.has(field) || priority < parents.get(field)!.priority) {
      parents.set(field, { index: plan.headers.length + calculationCount + group, priority });
    }
  });
  const names = plan.headers.map((header, index) => {
    const values = shared[index];
    const dateFormat = plan.summary.dateFormats.get(index);
    const kinds = new Set<string>();
    let containsBlank = false, containsFraction = false;
    let minDate: string | undefined, maxDate: string | undefined;
    const entries = values.map(({ value, error }) => {
      if (error) {
        kinds.add('error');
        return `<e v="${xstring(error)}"/>`;
      }
      const date = dateFormat && cacheDate(value, plan.dateSystem);
      if (date) {
        if (minDate === undefined || date < minDate) minDate = date;
        if (maxDate === undefined || date > maxDate) maxDate = date;
        kinds.add('date');
        return `<d v="${date}"/>`;
      }
      if (value === null) containsBlank = true;
      else kinds.add(typeof value);
      if (typeof value === 'number' && !Number.isInteger(value)) containsFraction = true;
      return sharedElement(value);
    });
    const containsDate = kinds.has('date'), containsNumber = kinds.has('number'), containsString = kinds.has('string');
    const fields = `count="${values.length}" containsString="${xmlBool(containsString)}" containsNumber="${xmlBool(containsNumber)}" containsInteger="${xmlBool(containsNumber && !containsFraction)}" containsBlank="${xmlBool(containsBlank)}" containsMixedTypes="${xmlBool(kinds.size > 1)}" containsSemiMixedTypes="${xmlBool(containsBlank || containsString || kinds.has('boolean') || kinds.has('error'))}"`;
    const dates = containsDate ? ` containsDate="1" containsNonDate="${xmlBool(kinds.size > 1)}" minDate="${minDate}" maxDate="${maxDate}"` : '';
    const format = formats[index] || (dateFormat === pivotTimestampFormat ? 22 : dateFormat ? 14 : 0);
    const parent = parents.get(index);
    const group = parent ? `<fieldGroup par="${parent.index}"/>` : '';
    return `<cacheField name="${xstring(header)}" numFmtId="${format}"><sharedItems ${fields}${dates}>${entries.join('')}</sharedItems>${group}</cacheField>`;
  }).join('');
  const calculations = (plan.pivot.calculatedFields ?? []).map(({ name, formula }) =>
    `<cacheField name="${xstring(name)}" numFmtId="0" databaseField="0" formula="${xstring(encodeExcelFormula(pivotFormulaText(formula)))}"/>`);
  const groupFields = groups.map(({ name, field, unit, range, interval }, index) => {
    const { start, end, items: entries } = plan.summary.dateGroupPlans[index];
    let first = cacheDate(start, plan.dateSystem), last = cacheDate(end, plan.dateSystem);
    if (!first || !last) throw new Error(`"${name}" needs grouping boundaries that Excel can store as calendar dates.`);
    if (first === last) {
      // Excel requires the two native boundaries to be distinct, even for a one-timestamp source.
      const millisecond = 1 / 86_400_000;
      const later = cacheDate(end + millisecond, plan.dateSystem);
      if (later) last = later;
      else first = cacheDate(start - millisecond, plan.dateSystem) ?? first;
    }
    const fixed = `${range?.fixedStart ? ' autoStart="0"' : ''}${range?.fixedEnd ? ' autoEnd="0"' : ''}`;
    const size = interval === undefined ? '' : ` groupInterval="${interval}"`;
    return `<cacheField name="${xstring(name)}" numFmtId="0" databaseField="0"><fieldGroup base="${field}">`
      + `<rangePr groupBy="${unit}" startDate="${first}" endDate="${last}"${fixed}${size}/>`
      + `<groupItems count="${entries.length}">${entries.map(sharedElement).join('')}</groupItems></fieldGroup></cacheField>`;
  });
  const groupItems = plan.summary.dateGroupPlans.map(group => new Map(group.items.map((value, index) => [value, index])));
  const source = `<cacheSource type="worksheet"><worksheetSource ref="${reference(plan.pivot.range)}" sheet="${xstring(plan.sourceName)}"/></cacheSource>`;
  const definition = xmlDeclaration + `<pivotCacheDefinition ${xmlNamespace} r:id="${recordsId}" createdVersion="6" refreshedVersion="${groups.length ? 8 : 6}" minRefreshableVersion="3" recordCount="${plan.records.length}">${source}<cacheFields count="${plan.headers.length + calculations.length + groupFields.length}">${names}${calculations.join('')}${groupFields.join('')}</cacheFields></pivotCacheDefinition>`;
  return { definition, records: xmlDeclaration + `<pivotCacheRecords ${xmlNamespace} count="${plan.records.length}">${records}</pivotCacheRecords>`,
    items: [...items, ...calculations.map(() => new Map<Scalar, number>()), ...groupItems] };
}

function definitionXml(plan: PivotPlan, cacheId: number, items: Map<Scalar, number>[], formats: number[]) {
  const { pivot, summary } = plan;
  const calculationCount = pivot.calculatedFields?.length ?? 0;
  const native = (field: number) => field < plan.headers.length ? field : field + calculationCount;
  const mapFields = <T extends { field: number }>(rules: T[] | undefined) => rules?.map(rule => ({ ...rule, field: native(rule.field) }));
  const rowFields = pivotRowFields(pivot).map(native);
  const columnFields = pivotColumnFields(pivot).map(native);
  const hiddenRows = hiddenPivotItems(rowFields[0] ?? null, pivot.hiddenRows, mapFields(pivot.hiddenRowItems));
  const hiddenColumns = hiddenPivotItems(columnFields[0] ?? null, pivot.hiddenColumns, mapFields(pivot.hiddenColumnItems));
  const hiddenSource = hiddenPivotItems(null, undefined, mapFields(pivot.hiddenSourceItems));
  const measureFilters = new Set(pivot.valueFilters?.map(({ field }) => native(field)));
  const sorts = new Map(pivot.measureSorts?.map(sort => [native(sort.field), sort]));
  const savedOrder = new Map(pivot.axisItemOrder?.map(({ field, items }) => [native(field), items]));
  const fieldItems = items.map((values, field) => {
    const order = savedOrder.get(field);
    if (!order) return values;
    const positions = new Map<Scalar, number>();
    for (const value of order) if (values.has(value) && !positions.has(value)) positions.set(value, positions.size);
    for (const value of values.keys()) if (!positions.has(value)) positions.set(value, positions.size);
    return positions;
  });
  const subtotals = new Map([...(pivot.rowSubtotals ?? []), ...(pivot.columnSubtotals ?? [])].map(subtotal => [native(subtotal.field), subtotal]));
  const pages = new Map((mapFields(pivot.reportFilters) ?? []).map(page => [page.field, page]));
  const measureFields = new Set(summary.measures.map(measure => measure.field));
  const namedBaseFields = new Set(summary.measures.flatMap(({ baseField, baseItem }) =>
    baseField !== undefined && typeof baseItem === 'object' ? [native(baseField)] : []));
  const fieldCount = items.length;
  const axes = Array.from({ length: fieldCount }, (_, index) => {
    const measure = measureFields.has(index) ? ' dataField="1"' : '';
    const format = formats[index] ? ` numFmtId="${formats[index]}"` : '';
    const page = pages.get(index);
    const axis = rowFields.includes(index) ? 'axisRow' : columnFields.includes(index) ? 'axisCol' : page ? 'axisPage' : null;
    if (!axis) {
      const hidden = hiddenSource.get(index);
      if (!hidden?.size && !namedBaseFields.has(index)) return `<pivotField${measure} showAll="0"/>`;
      const nodes = [...fieldItems[index].keys()].map(value =>
        `<item${hidden?.has(value) ? ' h="1"' : ''} x="${items[index].get(value)}"/>`);
      return `<pivotField${measure}${format} showAll="0"><items count="${nodes.length + 1}">${nodes.join('')}<item t="default"/></items></pivotField>`;
    }
    const multi = page?.selection?.mode === 'many';
    const includes = page && selectedPivotItems(page);
    const isHidden = multi && includes ? (value: Scalar) => !includes(value)
      : page ? () => false : (value: Scalar) => axis === 'axisRow'
        ? Boolean(hiddenRows.get(index)?.has(value)) : Boolean(hiddenColumns.get(index)?.has(value));
    const nodes = [...fieldItems[index].keys()].map(value => `<item${isHidden(value) ? ' h="1"' : ''} x="${items[index].get(value)}"/>`);
    const tabular = axis === 'axisRow' && summary.rowHeadings.length > 1 || axis === 'axisCol' && columnFields.length > 1;
    const subtotal = subtotals.get(index);
    const functions = subtotal?.functions;
    const custom = functions && pivotSubtotalFunctions.filter(aggregate => functions.includes(aggregate))
      .map(aggregate => excelPivotSubtotals[aggregate]);
    const top = subtotal?.position === 'before';
    const tabularLayout = tabular || custom ? ` compact="0" outline="${xmlBool(top)}"`
      + (custom ? custom.map(({ flag }) => ` ${flag}="1"`).join('') : ` defaultSubtotal="${xmlBool(Boolean(subtotal))}"`)
      + (subtotal ? ` subtotalTop="${xmlBool(top)}"` : '') : '';
    const subtotalItems = custom ? custom.map(({ item }) => `<item t="${item}"/>`)
      : !tabular || subtotal ? ['<item t="default"/>'] : [];
    const sort = sorts.get(index);
    const settings = (measureFilters.has(index) ? ' measureFilter="1"' : '') + (sort ? ` sortType="${sort.direction}"` : '');
    const scope = sort ? '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1">'
      + `<reference field="4294967294" count="1" selected="0"><x v="${sort.measure}"/></reference></references></pivotArea></autoSortScope>` : '';
    return `<pivotField axis="${axis}"${format}${measure}${multi ? ' multipleItemSelectionAllowed="1"' : ''}
      ${tabularLayout} showAll="0"${settings}><items count="${nodes.length + subtotalItems.length}">${nodes.join('')}${subtotalItems.join('')}</items>${scope}</pivotField>`;
  }).join('');
  const axisNodes = (prefix: 'row' | 'col', fields: number[], entries: typeof summary.rowItems, grand: boolean, measurePosition?: number) => {
    const layout = insertAxisItem(fields, measurePosition, -2);
    if (!layout.length) return `<${prefix}Items count="1"><i/></${prefix}Items>`;
    const identifier = (index: number | undefined) => index ? ` i="${index}"` : '';
    const nodes = entries.map(({ path, measure, subtotal, subtotalAggregate, innerSubtotal }) => {
      const references = path.map((value, level) => innerSubtotal && level < path.length - 1
        ? absentAxisItem : fieldItems[fields[level]].get(value)!);
      const entryPosition = measurePosition !== undefined && measurePosition <= path.length ? measurePosition : undefined;
      const coordinates = insertAxisItem(references, entryPosition, measure ?? 0);
      const subtotalType = subtotalAggregate ? excelPivotSubtotals[subtotalAggregate].item : 'default';
      return `<i${subtotal ? ` t="${subtotalType}"` : ''}${identifier(measure)}>${coordinates.map(index => `<x v="${index}"/>`).join('')}</i>`;
    });
    if (grand) {
      const measures = measurePosition === undefined ? [undefined] : summary.measures.map((_, index) => index);
      nodes.push(...measures.map(index => `<i t="grand"${identifier(index)}><x/></i>`));
    }
    return `<${prefix}Fields count="${layout.length}">${layout.map(field => `<field x="${field}"/>`).join('')}</${prefix}Fields>`
      + (nodes.length ? `<${prefix}Items count="${nodes.length}">${nodes.join('')}</${prefix}Items>` : '');
  };
  const row = axisNodes('row', rowFields, summary.rowItems, summary.columnTotals, summary.rowMeasurePosition);
  const column = summary.headerRows > 1
    ? axisNodes('col', columnFields, summary.columnItems, summary.rowTotals, summary.columnMeasurePosition)
    : '<colItems count="1"><i/></colItems>';
  const filterPart = pages.size ? `<pageFields count="${pages.size}">${[...pages.values()].map(page => {
    const index = page.selection?.mode === 'one' ? fieldItems[page.field].get(page.selection.value) : undefined;
    if (page.selection?.mode === 'one' && index === undefined) throw new Error(`A report filter in "${plan.name}" refers to an unavailable group.`);
    const selected = index === undefined ? '' : ` item="${index}"`;
    return `<pageField fld="${page.field}" hier="-1"${selected}/>`;
  }).join('')}</pageFields>` : '';
  const pageCounts = pages.size ? ` rowPageCount="${pages.size}" colPageCount="1"` : '';
  const measures = summary.measures.map(({ field, aggregate, display, baseField, baseItem, percentFormat }, index) => {
    const format = percentFormat ?? pivotDisplayNumberFormat(display);
    const numFmtId = format === pivotIndexFormat ? 4 : format === '0%' ? 9 : 10;
    const extended = isExtendedPivotValueDisplay(display);
    const base = baseField === undefined ? 0 : native(baseField);
    const baseItemIndex = typeof baseItem === 'object' ? fieldItems[base].get(baseItem.value) : baseItem ? pivotRelativeBaseItems[baseItem] : 0;
    if (baseItemIndex === undefined) throw new Error(`A value comparison in "${plan.name}" refers to an unavailable group.`);
    const attributes = `name="${xstring(summary.measureNames[index])}" fld="${field}" subtotal="${aggregate}"`
      + (display && !extended ? ` showDataAs="${display}"` : '')
      + (format ? ` numFmtId="${numFmtId}"` : '')
      + ` baseField="${base}" baseItem="${baseItemIndex}"`;
    if (!extended) return `<dataField ${attributes}/>`;
    const { uri, namespace } = pivotDataFieldExtension;
    return `<dataField ${attributes}><extLst><ext uri="${uri}"><x14:dataField xmlns:x14="${namespace}" pivotShowAs="${display}"/></ext></extLst></dataField>`;
  }).join('');
  const advancedFilters = writePivotFilters({ labelFilters: mapFields(pivot.labelFilters), dateFilters: pivot.dateFilters, valueFilters: mapFields(pivot.valueFilters) });
  const manualFilters = new Set([...hiddenRows.keys(), ...hiddenColumns.keys()]);
  const multipleFilters = [...(pivot.labelFilters ?? []), ...(pivot.dateFilters ?? [])]
      .some(rule => manualFilters.has(native(rule.field)) || measureFilters.has(native(rule.field)))
    || pivot.valueFilters?.some(rule => manualFilters.has(native(rule.field))) ? ' multipleFieldFilters="1"' : '';
  const valuePosition = summary.rowMeasurePosition !== undefined ? ` dataOnRows="1" dataPosition="${summary.rowMeasurePosition}"`
    : pivot.columnMeasurePosition !== undefined ? ` dataPosition="${pivot.columnMeasurePosition}"` : '';
  const errorDisplay = pivot.errorCaption === undefined ? '' : ` showError="1" errorCaption="${xstring(pivot.errorCaption)}"`;
  return xmlDeclaration + `<pivotTableDefinition ${xmlNamespace} name="${xstring(plan.name)}" cacheId="${cacheId}" dataCaption="Values"${valuePosition} createdVersion="6" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" compact="0" compactData="0" rowGrandTotals="${xmlBool(pivot.columnTotals ?? pivot.totals)}" colGrandTotals="${xmlBool(pivot.rowTotals ?? pivot.totals)}"${multipleFilters}${errorDisplay}>`
    + `<location ref="${reference(plan.destination)}" firstHeaderRow="1" firstDataRow="${summary.headerRows}" firstDataCol="${summary.rowHeadings.length}"${pageCounts}/>`
    + `<pivotFields count="${fieldCount}">${axes}</pivotFields>${row}${column}${filterPart}`
    + `<dataFields count="${summary.measures.length}">${measures}</dataFields>`
    + '<pivotTableStyleInfo name="PivotStyleMedium2" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
    + advancedFilters + '</pivotTableDefinition>';
}

async function pivotFormats(zip: JSZip, workbook: Awaited<ReturnType<typeof workbookStructure>>, plans: PivotPlan[]) {
  const styles = workbook.relations.find(item => relationType(item, 'styles'));
  const formats: number[] = [];
  if (styles) {
    let cellFormats = false;
    scanXml(await readPart(zip, target(workbookPart, styles)), entry => {
      if (!isPartTag(entry)) return;
      if (entry.depth === 1) cellFormats = entry.tag.local === 'cellXfs';
      if (entry.depth === 2 && cellFormats && entry.tag.local === 'xf') {
        formats.push(Number(entry.tag.attributes.numFmtId?.value ?? 0));
      }
    });
  }
  const sources = new Map<string, Set<string>>();
  for (const plan of plans) {
    const addresses = sources.get(plan.sourceName) ?? new Set<string>();
    for (const address of plan.formatCells) if (address) addresses.add(address);
    sources.set(plan.sourceName, addresses);
  }
  const maps = new Map<string, Map<string, number>>();
  for (const [name, addresses] of sources) {
    const sheet = workbook.relations.find(item => item.id === workbook.sheets.get(name) && relationType(item, 'worksheet'));
    if (!sheet || !addresses.size || !formats.length) continue;
    const result = new Map<string, number>();
    scanXml(await readPart(zip, target(workbookPart, sheet)), entry => {
      if (!isPartTag(entry) || entry.depth !== 3 || entry.tag.local !== 'c') return;
      const address = entry.tag.attributes.r?.value;
      if (address && addresses.has(address)) result.set(address, formats[Number(entry.tag.attributes.s?.value ?? 0)] ?? 0);
    });
    maps.set(name, result);
  }
  return (plan: PivotPlan) => plan.formatCells.map(address => address ? maps.get(plan.sourceName)?.get(address) ?? 0 : 0);
}

export async function writeExcelPivots(bytes: ArrayBuffer, plans: PivotPlan[]): Promise<ArrayBuffer> {
  if (!plans.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const workbook = await workbookStructure(zip);
  const formats = await pivotFormats(zip, workbook, plans);
  const caches: string[] = [];
  const overrides: string[] = [];
  for (const [index, plan] of plans.entries()) {
    const number = index + 1;
    const relation = workbook.relations.find(item => item.id === workbook.sheets.get(plan.outputName) && relationType(item, 'worksheet'));
    if (!relation) throw new Error('The workbook is missing an Excel PivotTable worksheet.');
    const sheetPath = target(workbookPart, relation);
    const pivotPath = `xl/pivotTables/pivotTable${number}.xml`;
    const cachePath = `xl/pivotCache/pivotCacheDefinition${number}.xml`;
    const recordsPath = `xl/pivotCache/pivotCacheRecords${number}.xml`;
    const recordsId = await addRelationship(zip, cachePath, 'pivotCacheRecords', `pivotCacheRecords${number}.xml`);
    const numFormats = formats(plan);
    const cache = cacheXml(plan, recordsId, numFormats);
    zip.file(cachePath, cache.definition);
    zip.file(recordsPath, cache.records);
    zip.file(pivotPath, definitionXml(plan, number, cache.items, numFormats));
    await addRelationship(zip, pivotPath, 'pivotCacheDefinition', `../pivotCache/pivotCacheDefinition${number}.xml`);
    await addRelationship(zip, sheetPath, 'pivotTable', `../pivotTables/pivotTable${number}.xml`);
    const cacheId = await addRelationship(zip, workbookPart, 'pivotCacheDefinition', `pivotCache/pivotCacheDefinition${number}.xml`);
    caches.push(`<pivotCache cacheId="${number}" r:id="${cacheId}"/>`);
    [pivotPath, cachePath, recordsPath].forEach((path, i) => overrides.push(`<Override PartName="/${path}" ContentType="${contentTypePrefix}${cachedParts[i]}+xml"/>`));
  }
  zip.file(workbookPart, addRootChildren(workbook.xml, 'workbook', `<pivotCaches xmlns:r="${officeRelationshipNamespace}">${caches.join('')}</pivotCaches>`));
  zip.file(contentTypesPart, addRootChildren(await readPart(zip, contentTypesPart), 'Types', overrides.join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
