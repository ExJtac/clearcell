import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import { CellValueType, DateSystem, type ICellData, type IStyleData, type IWorkbookData, type ISheetDataValidationRule } from '@univerjs/core';
import { readVbaProject, writeVbaProject, type VbaProject } from './xlsx-vba';
import type { ChartSpec } from './charts';
import type { PowerQuery } from './analytics';
import { workbookTables } from './workbook-tables';
import { loadExcelTables, writeExcelTables } from './xlsx-tables';
import { loadExcelQueryOutputs } from './xlsx-query-load';
import { loadChartSheetTabs, readExcelCharts } from './xlsx-charts/read';
import { writeExcelCharts } from './xlsx-charts/write';
import { loadExcelImages, writeExcelImages } from './xlsx-images';
import { loadExcelLinks, writeExcelLinks } from './xlsx-links';
import { readExcelQueries } from './xlsx-queries';
import { cellNote, extractExcelNotes, loadExcelNotes, writeExcelNoteAuthors } from './xlsx-notes';
import { cellProtection, cellProtectionKey, loadExcelProtection, writeExcelProtection } from './xlsx-protection';
import { loadExcelFilters, prepareExcelJsTables, supportsExcelFilter, workbookFilters, writeExcelFilters } from './xlsx-filters';
import { readExcelConditional, writeExcelConditional } from './xlsx-conditional';
import { readExcelPivots } from './xlsx-pivot/read';
import { writeExcelPivots } from './xlsx-pivot/write';
import { preparePivotReports } from './pivot-report';
import type { PivotSpec } from './pivot';
import { cellReference, readPart, sqrefRange, worksheetParts } from './xlsx-package';
import { applyExcelArrayCaches, excelArrayMarker, extractExcelArrays, loadExcelArrays, readExcelArrayMetadata, writeExcelArrayMetadata, type ExcelArray } from './xlsx-arrays';
import { extractExcelValidation, loadExcelValidation, prepareExcelValidation, writeExcelValidation } from './xlsx-validation';
import { isPrintName, loadPageSetup, loadPrintNames, writePageSetup } from './xlsx-print';
import { readExcelScenarios, writeExcelScenarios } from './xlsx-scenarios';
import { dataTablePlaceholder, extractDataTableFormulas, loadDataTables, writeDataTables, type ExcelTable } from './xlsx-data-tables';
import { tableBody, workbookDataTables } from './what-if/tables';
import { extractDefinedNames, loadDefinedNames, writeWorkbookNamesAndPrintOptions } from './xlsx-names';
import { blankWorkbook, cellText, documentFor, uid, type Document, type Result } from './model';
import { decodeExcelFormula, encodeExcelFormula } from './formulas/excel-syntax';
import { readNonNumericFormulaCaches } from './formulas/xlsx-cache';
import { excelCellError, excelTextCellType, setExcelCellError } from './formulas/xlsx-errors';

const borders = ['none', 'thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'] as const;
const importNotice = 'Excel compatibility is partial: cells, formulas, basic styles, merges, dimensions, hidden sheets, frozen panes, defined names, supported what-if data tables, scenarios, data validation rules, supported conditional formats, worksheet filters, structured tables, page setup, workbook and worksheet protection, hyperlinks, cell notes, embedded worksheet images, and supported charts are imported. Macro controls, unsupported query or connection data, external workbook links, and other metadata have compatibility limits. The original file is retained separately on this device.';
export const exportNotice = 'XLSX exports include cells, formulas, basic styles, merges, dimensions, frozen panes, and defined names. Supported dynamic arrays, worksheet PivotTables, and live what-if data tables export with their saved results. Scenarios, standard Excel validation rules, supported conditional formats, worksheet value and comparison filters, structured tables, page setup, workbook and worksheet protection, hyperlinks, cell notes, embedded PNG, JPEG, and GIF worksheet images, and supported charts are included. Power Query (M) definitions can be exported with their connections and supported linked worksheet tables. Clearcell step queries, the data model, multi-select and checkbox rules, filter-by-color settings, other image types and groups, and other plugin data require the .clearcell format. Excel will recalculate formulas when opened.';

function color(value: Partial<ExcelJS.Color> | undefined): string | undefined {
  return value?.argb ? `#${value.argb.slice(-6)}` : undefined;
}
function argb(value: string | null | undefined | void): string | undefined {
  if (!value) return undefined;
  const hex = /^#([\da-f]{6})$/i.exec(value);
  if (hex) return `FF${hex[1].toUpperCase()}`;
  const rgb = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(value);
  return rgb ? 'FF' + rgb.slice(1, 4).map(v => Number(v).toString(16).padStart(2, '0')).join('').toUpperCase() : undefined;
}
function importStyle(cell: ExcelJS.Cell): IStyleData {
  const f = cell.font; const a = cell.alignment; const style: IStyleData = {};
  if (f) {
    style.ff = f.name; style.fs = f.size; style.bl = f.bold ? 1 : 0; style.it = f.italic ? 1 : 0;
    if (color(f.color)) style.cl = { rgb: color(f.color) };
    if (f.underline) style.ul = { s: 1 };
    if (f.strike) style.st = { s: 1 };
  }
  if (cell.fill?.type === 'pattern' && cell.fill.pattern === 'solid' && color(cell.fill.fgColor)) style.bg = { rgb: color(cell.fill.fgColor) };
  if (cell.numFmt) style.n = { pattern: cell.numFmt };
  if (a) {
    style.ht = ({ left: 1, center: 2, right: 3, justify: 4, fill: 0, centerContinuous: 2, distributed: 6 } as const)[a.horizontal ?? 'left'];
    style.vt = ({ top: 1, middle: 2, bottom: 3, distributed: 2, justify: 2 } as const)[a.vertical ?? 'bottom'];
    style.tb = a.wrapText ? 3 : 1;
    if (typeof a.textRotation === 'number') style.tr = { a: a.textRotation };
  }
  if (cell.border) {
    style.bd = {};
    for (const [target, source] of [['t','top'],['b','bottom'],['l','left'],['r','right']] as const) {
      const edge = cell.border[source];
      if (edge?.style) style.bd[target] = { s: Math.max(0, borders.indexOf(edge.style)), cl: { rgb: color(edge.color) ?? '#000000' } };
    }
  }
  return style;
}

// ExcelJS maps a numeric date serial to UTC milliseconds when reading OOXML.
// Reverse that mapping without applying an additional leap-year correction.
function dateSerial(value: Date, date1904: boolean): number {
  return value.getTime() / 86_400_000 + (date1904 ? 24107 : 25569);
}

function readScalar(cell: ICellData, value: ExcelJS.CellValue, date1904: boolean): void {
  if (value instanceof Date) {
    const serial = dateSerial(value, date1904);
    if (!Number.isFinite(serial)) return;
    cell.v = serial;
    cell.t = CellValueType.NUMBER;
  } else if (typeof value === 'string') {
    cell.v = value;
    cell.t = excelTextCellType(value);
  } else if (typeof value === 'number') {
    if (!Number.isFinite(value)) return;
    cell.v = value;
    cell.t = CellValueType.NUMBER;
  } else if (typeof value === 'boolean') {
    cell.v = value;
    cell.t = CellValueType.BOOLEAN;
  } else if (value && 'error' in value) {
    setExcelCellError(cell, value.error);
  }
}

export async function importXlsx(bytes: ArrayBuffer, name: string): Promise<Result<Document>> {
  try {
    const excel = new ExcelJS.Workbook();
    const source = await extractDefinedNames(bytes);
    const arrayMetadata = await readExcelArrayMetadata(source.zip).catch(() => new Set<number>());
    const arrayFormulas = new Map<string, ExcelArray[]>();
    const formulaCaches = new Map<string, Map<string, ExcelJS.CellValue>>();
    const dataTables = new Map<string, ExcelTable[]>();
    const scenarioParts: { name: string; xml: string }[] = [];
    const validation = new Map<string, ISheetDataValidationRule[]>();
    const conditionalParts = new Map<string, string>();
    const filterParts = new Map<string, string>();
    let omittedValidation = 0;
    let patchedSheets = false;
    for (const { name, path } of await worksheetParts(source.zip)) {
      const original = await readPart(source.zip, path);
      const arrays = extractExcelArrays(original, arrayMetadata);
      if (arrays.length) arrayFormulas.set(name, arrays);
      const cached = readNonNumericFormulaCaches(original);
      if (cached.size) formulaCaches.set(name, cached);
      if (/<(?:[\w.-]+:)?conditionalFormatting[\s/>]/.test(original)) conditionalParts.set(name, original);
      if (/<(?:[\w.-]+:)?autoFilter[\s/>]/.test(original)) filterParts.set(name, original);
      const { entries, xml } = extractDataTableFormulas(original);
      if (/<(?:[\w.-]+:)?scenarios[\s/>]/.test(xml)) scenarioParts.push({ name, xml });
      if (entries.length) dataTables.set(name, entries);
      const checked = extractExcelValidation(xml);
      omittedValidation += checked.omitted;
      if (checked.rules.length) validation.set(name, checked.rules);
      if (checked.xml !== original) {
        source.zip.file(path, checked.xml);
        patchedSheets = true;
      }
    }
    const { omitted: omittedFilters, changed: patchedTables } = await prepareExcelJsTables(source.zip);
    const notes = await extractExcelNotes(source.zip);
    const readable = patchedSheets || patchedTables || notes.size ? await source.zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }) : source.bytes;
    await excel.xlsx.load(readable);
    const book = blankWorkbook(name.replace(/\.xls[xm]$/i, ''));
    book.sheetOrder = []; book.sheets = {};
    const date1904 = Boolean(excel.properties.date1904);
    book.dateSystem = date1904 ? DateSystem.Date1904 : DateSystem.Date1900;
    const warnings = [importNotice];
    if (omittedFilters) warnings.push(`${omittedFilters} advanced Excel table filter(s) were omitted.`);
    excel.eachSheet(ws => {
      const id = uid(); book.sheetOrder.push(id);
      const cached = formulaCaches.get(ws.name);
      const sheet = book.sheets[id] = {
        id, name: ws.name, rowCount: Math.max(1000, ws.rowCount + 20), columnCount: Math.max(52, ws.columnCount + 5),
        cellData: {} as NonNullable<IWorkbookData['sheets'][string]['cellData']>,
        rowData: {} as NonNullable<IWorkbookData['sheets'][string]['rowData']>,
        columnData: {} as NonNullable<IWorkbookData['sheets'][string]['columnData']>,
        mergeData: [] as NonNullable<IWorkbookData['sheets'][string]['mergeData']>,
        hidden: ws.state === 'veryHidden' ? 2 as const : ws.state === 'hidden' ? 1 as const : 0 as const,
        defaultColumnWidth: 110, defaultRowHeight: 25,
        freeze: { startRow: -1, startColumn: -1, xSplit: 0, ySplit: 0 },
      };
      ws.eachRow({ includeEmpty: false }, (row, rn) => {
        if (row.height || row.hidden) sheet.rowData[rn - 1] = { h: row.height ? row.height * 4 / 3 : undefined, hd: row.hidden ? 1 : 0 };
        row.eachCell({ includeEmpty: true }, (cell, cn) => {
          if (cell.isMerged && cell.master.address !== cell.address) return;
          const data: ICellData = { s: importStyle(cell) };
          if (cell.protection && (cell.protection.locked !== undefined || cell.protection.hidden !== undefined)) {
            data.custom = { [cellProtectionKey]: { locked: cell.protection.locked !== false, hidden: cell.protection.hidden === true } };
          }
          const value = cell.value;
          if (cell.formula) {
            data.f = '=' + decodeExcelFormula(cell.formula);
            readScalar(data, cached?.get(cell.address) ?? cell.result, date1904);
          } else if (value && typeof value === 'object' && 'richText' in value) {
            readScalar(data, value.richText.map(run => run.text).join(''), date1904);
          } else if (value && typeof value === 'object' && 'text' in value) {
            readScalar(data, value.text, date1904);
          } else {
            readScalar(data, value, date1904);
          }
          (sheet.cellData[rn - 1] ??= {})[cn - 1] = data;
        });
      });
      for (let row = 1; row <= ws.rowCount; row++) {
        const protection = ws.findRow(row)?.protection;
        if (!protection) continue;
        const data = sheet.rowData[row - 1] ??= {};
        data.custom = { [cellProtectionKey]: { locked: protection.locked !== false, hidden: protection.hidden === true } };
      }
      ws.columns?.forEach((column, c) => {
        const protection = column.style?.protection;
        if (!column.width && !column.hidden && !protection) return;
        sheet.columnData[c] = { w: column.width ? column.width * 7 + 5 : undefined, hd: column.hidden ? 1 : 0,
          ...(protection ? { custom: { [cellProtectionKey]: { locked: protection.locked !== false, hidden: protection.hidden === true } } } : {}) };
      });
      for (const address of ws.model.merges ?? []) {
        const [start, end = start] = address.split(':');
        const first = ws.getCell(start), last = ws.getCell(end);
        sheet.mergeData.push({ startRow: Number(first.row) - 1, endRow: Number(last.row) - 1, startColumn: Number(first.col) - 1, endColumn: Number(last.col) - 1 });
      }
      const view = ws.views?.find(v => v.state === 'frozen');
      loadPageSetup(ws, sheet);
      if (view?.state === 'frozen') sheet.freeze = { startRow: view.ySplit || -1, startColumn: view.xSplit || -1, xSplit: view.xSplit ?? 0, ySplit: view.ySplit ?? 0 };
      loadExcelArrays(sheet, arrayFormulas.get(ws.name) ?? []);
    });
    const chartTabs = await loadChartSheetTabs(source.zip, book);
    if (!book.sheetOrder.length) return { ok: false, error: 'This workbook has no worksheets or chart sheets.' };
    loadExcelValidation(book, validation);
    const omittedWorksheetFilters = loadExcelFilters(book, filterParts);
    if (omittedWorksheetFilters) warnings.push(`${omittedWorksheetFilters} worksheet filter setting(s) with unsupported criteria were omitted.`);
    const omittedConditional = await readExcelConditional(source.zip, book, conditionalParts);
    if (omittedConditional) warnings.push(`${omittedConditional} conditional formatting rule(s) with unsupported criteria or sources were omitted.`);
    if (omittedValidation) warnings.push(`${omittedValidation} incomplete or unsupported data validation rule(s) were omitted.`);
    const omittedTables = loadDataTables(book, dataTables);
    if (omittedTables) warnings.push(`${omittedTables} what-if data table(s) have unsupported inputs or layouts. Their saved results remain in the worksheet cells.`);
    const omittedScenarios = await readExcelScenarios(source.zip, book, scenarioParts);
    if (omittedScenarios) warnings.push(`${omittedScenarios} scenario(s) with unsupported input references or properties were omitted.`);
    loadPrintNames(book, source.names);
    await loadExcelProtection(source.zip, book);
    const omittedNames = loadDefinedNames(book, source.names.filter(name => !isPrintName(name)));
    if (omittedNames) warnings.push(`${omittedNames} defined name(s) with invalid or duplicate definitions were omitted.`);
    await loadExcelLinks(source.zip, book);
    loadExcelNotes(book, notes);
    if (book.sheetOrder.every(id => book.sheets[id].hidden)) book.sheets[book.sheetOrder[0]].hidden = 0;
    const vba = await readVbaProject(source.zip, book);
    if (vba) warnings.push('Clearcell preserves the embedded VBA project for XLSM export. Open VBA to inspect its modules and run supported worksheet procedures. Workbook controls and signature verification are outside the current support.');
    const { tables, queryTables, omitted: omittedStructuredTables, omittedFilters: omittedTableFilters } = await loadExcelTables(source.zip, book);
    if (omittedStructuredTables) warnings.push(`${omittedStructuredTables} worksheet table(s) with unsupported layouts were omitted.`);
    if (omittedTableFilters) warnings.push(`${omittedTableFilters} table filter setting(s) with unsupported criteria were omitted.`);
    const { pivots, omitted: omittedPivots } = await readExcelPivots(source.zip, book, tables);
    if (omittedPivots) warnings.push(`${omittedPivots} PivotTable(s) use an unsupported layout or source. Their saved results remain in the worksheet cells.`);
    const omittedImages = await loadExcelImages(source.zip, book);
    if (omittedImages) warnings.push(`${omittedImages} embedded image(s) use unsupported media or placement.`);
    const { charts, omitted: omittedCharts } = await readExcelCharts(source.zip, book, chartTabs);
    if (omittedCharts) warnings.push(`${omittedCharts} chart(s) with unsupported sources or layouts were omitted.`);
    const { queries, omitted: omittedQueries, hasUnsupportedMashup } = await readExcelQueries(source.zip, book);
    const omittedQueryOutputs = await loadExcelQueryOutputs(source.zip, book, queries, queryTables);
    if (queries.length) warnings.push(`${queries.length} Excel Power Query definition(s) are available in Queries. Supported M expressions run against local workbook data.`);
    if (omittedQueries || hasUnsupportedMashup) warnings.push('Some Power Query definitions could not be read.');
    if (omittedQueryOutputs) warnings.push(`${omittedQueryOutputs} Power Query worksheet destination(s) could not be mapped. Cached results remain in the workbook.`);
    return { ok: true, value: { ...documentFor(book), charts, warnings, ...(vba ? { vba } : {}),
      ...(pivots.length ? { pivots } : {}), ...(queries.length ? { queries } : {}) } };
  } catch (error) { return { ok: false, error: `Cannot open this XLSX workbook: ${error instanceof Error ? error.message : 'invalid file'}` }; }
}

function exportStyle(style: IStyleData, target: ExcelJS.Cell) {
  target.font = { name: style.ff ?? undefined, size: style.fs, bold: style.bl === 1, italic: style.it === 1, underline: style.ul?.s === 1, strike: style.st?.s === 1, ...(argb(style.cl?.rgb) ? { color: { argb: argb(style.cl?.rgb)! } } : {}) };
  if (argb(style.bg?.rgb)) target.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(style.bg?.rgb)! } };
  if (style.n?.pattern) target.numFmt = style.n.pattern;
  target.alignment = { horizontal: ({ 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 6: 'distributed' } as const)[style.ht as 1] ?? undefined, vertical: ({ 1: 'top', 2: 'middle', 3: 'bottom' } as const)[style.vt as 1] ?? undefined, wrapText: style.tb === 3, textRotation: style.tr?.a };
  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {};
    for (const [source, key] of [['t','top'],['b','bottom'],['l','left'],['r','right']] as const) {
      const edge = style.bd[source];
      if (edge?.s) border[key] = { style: borders[edge.s] as ExcelJS.BorderStyle, color: { argb: argb(edge.cl.rgb) ?? 'FF000000' } };
    }
    target.border = border;
  }
}

export async function exportXlsx(workbook: IWorkbookData, vba?: VbaProject, pivots: PivotSpec[] = [], charts: ChartSpec[] = [], queries: PowerQuery[] = []): Promise<ArrayBuffer> {
  const { book: pivotBook, plans } = preparePivotReports(applyExcelArrayCaches(workbook), pivots);
  const book = prepareExcelValidation(pivotBook);
  const queryTools = queries.length ? await import('./xlsx-query-export') : undefined;
  const queryPlan = await queryTools?.prepareExcelQueries(book, queries);
  const excel = new ExcelJS.Workbook();
  const filters = workbookFilters(book);
  const anchors = new Map<string, Set<string>>();
  const dynamicAnchors = new Map<string, Set<string>>();
  for (const { request } of workbookDataTables(book)) {
    const anchor = tableBody(request.range);
    const keys = anchors.get(request.sheetId) ?? new Set<string>();
    anchors.set(request.sheetId, keys);
    keys.add(`${anchor.startRow}:${anchor.startColumn}`);
  }
  excel.creator = 'Clearcell'; excel.calcProperties.fullCalcOnLoad = true; excel.properties.date1904 = book.dateSystem === DateSystem.Date1904;
  for (const id of book.sheetOrder) {
    const source = book.sheets[id];
    const ws = excel.addWorksheet(source.name ?? 'Sheet', { state: source.hidden === 2 ? 'veryHidden' : source.hidden ? 'hidden' : 'visible' });
    writePageSetup(source, ws);
    for (const [r, row] of Object.entries(source.cellData ?? {})) for (const [c, data] of Object.entries(row as Record<string, ICellData | null>)) {
      if (!data) continue;
      const target = ws.getCell(Number(r) + 1, Number(c) + 1);
      const value = data.p?.body?.dataStream ? cellText(data)
        : typeof data.v === 'number' && !Number.isFinite(data.v) ? null : data.v ?? null;
      const dataTable = anchors.get(id)?.has(`${r}:${c}`);
      const formula = dataTable ? dataTablePlaceholder : data.f && encodeExcelFormula(data.f.replace(/^=/, ''));
      const excelError = data.p?.body?.dataStream ? undefined : excelCellError(data, value);
      const result = excelError ?? (value !== null && data.t === CellValueType.BOOLEAN ? Boolean(value) : value);
      if (formula) {
        const array = dataTable ? undefined : excelArrayMarker(data);
        const payload: ExcelJS.CellFormulaValue & { shareType?: 'array'; ref?: string } = { formula, result: result ?? undefined };
        if (array && array.range.startRow === Number(r) && array.range.startColumn === Number(c)) {
          payload.shareType = 'array';
          payload.ref = sqrefRange(array.range);
          if (array.dynamic) {
            const cells = dynamicAnchors.get(ws.name) ?? new Set<string>();
            cells.add(cellReference(Number(r), Number(c)));
            dynamicAnchors.set(ws.name, cells);
          }
        }
        target.value = payload;
      } else target.value = result;
      const resolve = (s: IStyleData | string | null | undefined | void) => typeof s === 'string' ? book.styles[s] ?? {} : s ?? {};
      const style = { ...resolve(book.defaultStyle), ...resolve(source.defaultStyle), ...resolve(source.columnData?.[Number(c)]?.s), ...resolve(source.rowData?.[Number(r)]?.s), ...resolve(data.s) };
      exportStyle(style, target);
      const protection = cellProtection(data);
      if (protection) target.protection = protection;
      const note = cellNote(data);
      if (note) target.note = note.text;
    }
    for (const [r, data] of Object.entries(source.rowData ?? {})) {
      const row = ws.getRow(Number(r) + 1);
      if (data.h) row.height = data.h * 3 / 4;
      row.hidden = data.hd === 1;
      const protection = cellProtection(data);
      if (protection) row.protection = protection;
    }
    const filter = filters[id];
    if (filter) {
      ws.autoFilter = sqrefRange(filter.ref);
      if (supportsExcelFilter(filter)) {
        for (const row of filter.cachedFilteredOut ?? []) ws.getRow(row + 1).hidden = true;
      }
    }
    for (const [c, data] of Object.entries(source.columnData ?? {})) {
      const col = ws.getColumn(Number(c) + 1);
      if (data.w) col.width = Math.max(1, (data.w - 5) / 7);
      col.hidden = data.hd === 1;
      const protection = cellProtection(data);
      if (protection) col.style.protection = protection;
    }
    for (const range of source.mergeData ?? []) ws.mergeCells(range.startRow + 1, range.startColumn + 1, range.endRow + 1, range.endColumn + 1);
    if (source.freeze?.xSplit || source.freeze?.ySplit) ws.views = [{ state: 'frozen', xSplit: source.freeze.xSplit, ySplit: source.freeze.ySplit }];
  }
  const generated = await excel.xlsx.writeBuffer() as ArrayBuffer | Uint8Array;
  const initial = generated instanceof ArrayBuffer ? generated : new Uint8Array(generated).buffer;
  const withNames = await writeWorkbookNamesAndPrintOptions(initial, book, queryPlan?.names);
  const withPivots = await writeExcelPivots(withNames, plans);
  const withTables = await writeDataTables(withPivots, book);
  const withScenarios = await writeExcelScenarios(withTables, book);
  const withConditional = await writeExcelConditional(withScenarios, book);
  const withFilters = await writeExcelFilters(withConditional, book, filters);
  const withValidation = await writeExcelValidation(withFilters, book);
  const withStructures = await writeExcelTables(withValidation, book, queryPlan?.tables ?? workbookTables(book), queryPlan?.tableBindings);
  const withCharts = await writeExcelCharts(withStructures, book, charts, !vba);
  const withImages = await writeExcelImages(withCharts, book);
  const withProtection = await writeExcelProtection(withImages, book);
  const withLinks = await writeExcelLinks(withProtection, book);
  const bytes = await writeExcelNoteAuthors(withLinks, book);
  const withArrayMetadata = await writeExcelArrayMetadata(bytes, dynamicAnchors);
  const withMacros = vba ? await writeVbaProject(withArrayMetadata, book, vba) : withArrayMetadata;
  return queryTools && queryPlan ? queryTools.writeExcelQueries(withMacros, queryPlan) : withMacros;
}

export function importCsv(text: string, name: string): Result<Document> {
  const result = Papa.parse<string[]>(text, { skipEmptyLines: false });
  if (result.errors.some(e => e.code !== 'UndetectableDelimiter')) return { ok: false, error: result.errors.map(e => e.message).join('; ') };
  const book = blankWorkbook(name.replace(/\.(csv|tsv)$/i, ''));
  const sheet = book.sheets[book.sheetOrder[0]];
  const rows = result.data;
  if (rows.length && rows.at(-1)?.length === 1 && rows.at(-1)?.[0] === '') rows.pop();
  sheet.rowCount = Math.max(1000, rows.length + 20);
  sheet.columnCount = rows.reduce((width, row) => Math.max(width, row.length), 52);
  rows.forEach((row, r) => row.forEach((value, c) => {
    // Preserve identifiers, leading zeroes, formula-looking text, and large integers exactly.
    (sheet.cellData![r] ??= {})[c] = { v: value, t: excelTextCellType(value) };
  }));
  return { ok: true, value: documentFor(book) };
}

export function exportCsv(book: IWorkbookData, sheetId: string): string {
  const data = book.sheets[sheetId]?.cellData ?? {};
  let lastRow = -1, lastCol = -1;
  for (const [r, row] of Object.entries(data)) for (const [c, cell] of Object.entries(row as Record<string, ICellData | null>)) if (cellText(cell) !== '') { lastRow = Math.max(lastRow, +r); lastCol = Math.max(lastCol, +c); }
  const rows = Array.from({ length: lastRow + 1 }, (_, r) => Array.from({ length: lastCol + 1 }, (_, c) => cellText(data[r]?.[c])));
  return Papa.unparse(rows, { newline: '\r\n' });
}
