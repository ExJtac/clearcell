import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { CellValueType, CommandType, DataValidationErrorStyle, DateSystem, ICommandService, IResourceManagerService, IUndoRedoService, numfmt, Rectangle, type ICellData, type IRange, type IWorksheetData } from '@univerjs/core';
import { CalculationMode } from '@univerjs/sheets-formula';
import { deserializeRangeWithSheet, FormulaDataModel, isReferenceStringWithEffectiveColumn } from '@univerjs/engine-formula';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import CoreEn from '@univerjs/preset-sheets-core/locales/en-US';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import FilterEn from '@univerjs/preset-sheets-filter/locales/en-US';
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort';
import SortEn from '@univerjs/preset-sheets-sort/locales/en-US';
import { SheetDataValidationModel, UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation';
import ValidationEn from '@univerjs/preset-sheets-data-validation/locales/en-US';
import { SHEET_CONDITIONAL_FORMATTING_PLUGIN, UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
import ConditionalEn from '@univerjs/preset-sheets-conditional-formatting/locales/en-US';
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace';
import FindEn from '@univerjs/preset-sheets-find-replace/locales/en-US';
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link';
import LinkEn from '@univerjs/preset-sheets-hyper-link/locales/en-US';
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing';
import DrawingEn from '@univerjs/preset-sheets-drawing/locales/en-US';
import '@univerjs/preset-sheets-core/lib/index.css';
import '@univerjs/preset-sheets-filter/lib/index.css';
import '@univerjs/preset-sheets-sort/lib/index.css';
import '@univerjs/preset-sheets-data-validation/lib/index.css';
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css';
import '@univerjs/preset-sheets-find-replace/lib/index.css';
import '@univerjs/preset-sheets-hyper-link/lib/index.css';
import '@univerjs/preset-sheets-drawing/lib/index.css';
import { Chart, registerables, type ChartConfiguration } from 'chart.js';
import { chartSeries, chartSheetKey, chartSheets, chartTypes, legendPositions, type ChartLegend, type ChartPoint, type ChartSpec, type ChartType, type ChartVector } from './charts';
import { merge as mergeStreams } from 'rxjs';
import { INTERCEPTOR_POINT, SheetInterceptorService, SheetsSelectionsService } from '@univerjs/sheets';
import { blankWorkbook, demoWorkbook, documentFor, parseDocument, uid, type Document, type Macro } from './model';
import { getSource, listDocuments, loadLast, saveDocument, saveSource } from './storage';
import { exportCsv, exportNotice, exportXlsx, importCsv, importXlsx } from './exchange';
import { isCompoundFile } from './compound-file';
import { runExcelEncryption } from './excel-encryption-client';
import type { WorkbookQuerySource } from './power-query';
import { exportSnapshot } from './export-snapshot';
import { ClearcellSpillPlugin } from './formulas/spill';
import { ClearcellWorksheetFunctionsPlugin } from './formulas/worksheet-functions';
import { ClearcellGetPivotDataPlugin } from './formulas/getpivotdata';
import { watchDataTables } from './what-if/live';
import { isTransform, parseAutomation, runQuery, transforms, type PowerQuery, type QuerySpec, type Scalar, type StepQuery } from './analytics';
import { queryNumberFormatKey, queryOutputMetadata, refreshQueryOutput, type QueryOutput } from './queries/load';
import { bindPivotDateFilters, bindPivotFilters, bindPivotLabelFilters, bindPivotValueFilters } from './pivot-filters-ui';
import { maxPivotFormulaLength } from './pivot-calculations';
import { pivotDateFieldFormats } from './pivot-dates';
import { excelCellError, excelTextCellType, setExcelCellError } from './formulas/xlsx-errors';
import { aggregates, buildPivot, maxPivotMeasures, pivotColumnFields, pivotItems, pivotMeasureNames, pivotRowFields, pivotSubtotalFunctions, summarizePivot, type Aggregate, type PivotMeasure, type PivotSpec, type PivotSubtotal } from './pivot';
import { groupedPivotRows, isPivotDateGroupUnit, isPivotDayInterval, pivotDateGroupName, pivotDateGroupUnits, preparePivotDateGroups, type PivotDateGroup } from './pivot-date-groups';
import { markPivotReport, pivotReportCells, pivotReportDestination, pivotReportMarker, preparePivotReports } from './pivot-report';
import { hasPivotDisplayBaseField, isPivotComparisonDisplay, isPivotResultError, isPivotValueDisplay, pivotDisplayNumberFormat, pivotValueDisplays, type PivotBaseItem } from './pivot-values';
import { maxQueryFileBytes } from './queries/files';
import { isProcedureName, parseVba } from './vba/parser';
import type { EmbeddedModule } from './vba/project';
import type { MacroSource } from './vba/runtime';
import { ClearcellValidationPlugin } from './validation';
import { ChangeWorkbookTables, ClearcellTablesPlugin, WorkbookTableService, type WorkbookTable } from './workbook-tables';
import { showPrintSetup } from './print-ui';
import { cellNote, noteKey } from './xlsx-notes';
import { cellReference } from './xlsx-package';
import { protectionReason, showProtection } from './protection-ui';
import { applyWorksheetCells } from './worksheet-writes';
import './style.css';

Chart.register(...registerables);
const app = document.querySelector<HTMLDivElement>('#app')!;
app.innerHTML = `
  <header class="topbar">
    <a class="brand" href="#" aria-label="Clearcell home"><span class="brand-icon">▦</span><span>clearcell<span class="preview">PREVIEW</span></span></a>
    <span class="divider"></span><div class="document-heading"><input id="document-name" aria-label="Workbook name" value="Loading workbook…"><div id="save-state" role="status">Opening your workspace</div></div>
    <div class="top-actions"><button id="library" class="quiet">Workbooks</button><button id="open" class="quiet">Open file</button><button id="print" class="quiet">Print</button><button id="download" class="primary">↓ Download <span class="desktop-label">workbook</span></button></div>
  </header>
  <nav class="workspace-tools" aria-label="Workbook tools">
    <div class="tool-group"><button id="new">＋ New</button><button id="sample">Sample</button><span class="divider"></span><button id="tables">Tables</button><button id="chart">▥ Chart</button><button id="pivot">▦ Pivot tables</button><button id="transform">⇄ Queries</button><button id="data-model">Data model</button><button id="what-if">What-if</button><button id="automate">⌘ Automate</button><button id="macros">VBA</button><button id="protection">Protection</button><button id="cell-note">Note</button></div>
    <div class="tool-group"><span class="local-badge"><span></span>Local workspace</span><button id="help" aria-label="Help and compatibility">ⓘ Guide</button></div>
  </nav>
  <div id="notice" class="notice" hidden></div>
  <main class="workspace"><div id="editor" aria-label="Spreadsheet editor"></div><aside id="panel" hidden aria-label="Workbook panel"></aside><aside id="validation-prompt" role="status" hidden><strong></strong><div></div></aside></main>
  <input type="file" id="file" accept=".clearcell,.json,.xlsx,.xlsm,.xls,.xlsb,.csv,.tsv" hidden>
  <dialog id="dialog"><button type="button" class="dialog-close" aria-label="Close dialog">×</button><div id="dialog-content"></div></dialog>
  <div id="toast" role="status" hidden></div>
`;
const $ = <T extends HTMLElement = HTMLElement>(selector: string) => document.querySelector<T>(selector)!;
const nameInput = $<HTMLInputElement>('#document-name');
const panel = $('#panel');
const dialog = $<HTMLDialogElement>('#dialog');
const content = $('#dialog-content');
let modalSession: { controller: AbortController; workbookId?: string } | undefined;
dialog.querySelector('.dialog-close')!.addEventListener('click', () => dialog.close());
dialog.addEventListener('close', () => {
  // A close event can arrive after a new view has opened the shared dialog.
  if (dialog.open) return;
  modalSession?.controller.abort();
  modalSession = undefined;
});
let current: Document;
let openingDocument: Document | undefined;
const localQueryFiles = new Map<string, { name: string; bytes: Uint8Array }>();
let activeQueryRequest: AbortController | undefined;
let encryptedSource: File | undefined;
let dirty = false;
let timer: ReturnType<typeof setTimeout> | undefined;
let saveQueue: Promise<void> = Promise.resolve();
let version = 0;
let subscription: { dispose(): void } | undefined;
let validationSelection: { dispose(): void } | undefined;
let liveTables: ReturnType<typeof watchDataTables> | undefined;
let chartInstances: Chart[] = [];
let chartRefresh: ReturnType<typeof setTimeout> | undefined;
let loading = false;
let toastTimer: ReturnType<typeof setTimeout>;

function pivotFormulaReport(unitId: string, sheetId: string, anchor: IRange) {
  const document = openingDocument?.workbook.id === unitId ? openingDocument : current?.workbook.id === unitId ? current : undefined;
  const pivots = document?.pivots ?? [];
  for (let index = pivots.length - 1; index >= 0; index--) {
    const pivot = pivots[index];
    let destination = pivot.destination;
    if (destination?.sheetId !== sheetId) continue;
    if (destination.linked) {
      const sheet = univerAPI.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSheet();
      if (sheet) destination = pivotReportMarker(sheet.getCellRaw(destination.range.startRow, destination.range.startColumn) ?? null, pivot);
    }
    if (!destination?.lookup) continue;
    const { range, lookup } = destination;
    if (anchor.startRow <= range.endRow && anchor.endRow >= range.startRow && anchor.startColumn <= range.endColumn && anchor.endColumn >= range.startColumn) {
      return { range, lookup };
    }
  }
  return undefined;
}

const { univer, univerAPI } = createUniver({
  locale: LocaleType.EN_US,
  locales: { [LocaleType.EN_US]: mergeLocales(CoreEn, FilterEn, SortEn, ValidationEn, ConditionalEn, FindEn, LinkEn, DrawingEn, { clearcellValidation: { time: 'Time', timeCriterion: 'Enter a time, fractional day, or formula.' } }) },
  plugins: [ClearcellValidationPlugin, ClearcellTablesPlugin, ClearcellSpillPlugin, ClearcellWorksheetFunctionsPlugin, [ClearcellGetPivotDataPlugin, pivotFormulaReport]],
  presets: [UniverSheetsCorePreset({ container: 'editor', formula: { initialFormulaComputing: CalculationMode.FORCED } }), UniverSheetsFilterPreset(), UniverSheetsSortPreset(), UniverSheetsDataValidationPreset(), UniverSheetsConditionalFormattingPreset(), UniverSheetsFindReplacePreset(), UniverSheetsHyperLinkPreset(), UniverSheetsDrawingPreset()],
});
const workbook = () => {
  const book = current && univerAPI.getWorkbook(current.workbook.id);
  if (!book) throw new Error('No workbook is open.');
  return book;
};
function escape(value: unknown) { return String(value).replace(/[&<>"']/g, ch => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' })[ch]!); }
function toast(message: string) { $('#toast').textContent = message; $('#toast').hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => $('#toast').hidden = true, 6500); }
function error(reason: unknown) { toast(reason instanceof Error ? reason.message : String(reason)); }
function action(id: string, fn: () => void | Promise<void>) { $(id).addEventListener('click', () => { Promise.resolve().then(fn).catch(error); }); }
function modal(title: string, body: string, workbookId?: string): AbortSignal {
  modalSession?.controller.abort();
  const controller = new AbortController();
  content.innerHTML = `<div class="eyebrow">CLEARCELL WORKSPACE</div><h1>${title}</h1>${body}`;
  dialog.showModal();
  modalSession = { controller, workbookId };
  return controller.signal;
}
function snapshot(book = workbook()): Document {
  const data = book.save();
  return structuredClone({
    ...current,
    workbook: data,
    charts: current.charts.filter(chart => [...chartSheets(chart)].every(sheetId => Object.hasOwn(data.sheets, sheetId))),
    pivots: current.pivots?.filter(pivot => Object.hasOwn(data.sheets, pivot.sheetId)).map(pivot => {
      if (!pivot.destination) return pivot;
      if (!Object.hasOwn(data.sheets, pivot.destination.sheetId)) return { ...pivot, destination: undefined };
      return { ...pivot, destination: pivotReportDestination(data, pivot) ?? pivot.destination };
    }),
    queries: current.queries?.flatMap<QuerySpec>(query => {
      const source = Object.hasOwn(data.sheets, query.sheetId) ? query
        : query.language === 'm' && query.excelMember ? { ...query, sheetId: data.sheetOrder[0] } : undefined;
      if (!source) return [];
      return [source.load && !Object.hasOwn(data.sheets, source.load.sheetId) ? { ...source, load: undefined } : source];
    }),
    updatedAt: new Date().toISOString(),
  });
}

function markDirty() {
  if (loading) return;
  dirty = true;
  version++;
  if (encryptedSource) {
    $('#save-state').textContent = 'Unsaved · Download encrypted workbook';
    return;
  }
  $('#save-state').textContent = 'Saving on this device…';
  clearTimeout(timer); timer = setTimeout(() => { void flush().catch(error); }, 600);
}
async function flush() {
  clearTimeout(timer);
  if (!current || !dirty || encryptedSource) { await saveQueue; return; }
  const data = snapshot(); const revision = version;
  const task = saveQueue.catch(() => {}).then(() => saveDocument(data));
  saveQueue = task;
  try {
    await task;
    if (revision === version && current.workbook.id === data.workbook.id) { dirty = false; current = data; $('#save-state').textContent = 'Saved on this device'; }
  } catch (reason) { $('#save-state').textContent = 'Not saved · Download a backup'; throw reason; }
}
async function openDocument(document: Document, protectedSource?: File) {
  await flush();
  const old = current && univerAPI.getWorkbook(current.workbook.id);
  if (old?.getId() === document.workbook.id) { closePanel(); return true; }
  if (encryptedSource && dirty && !window.confirm('Discard the unsaved changes to the encrypted workbook?')) return false;
  loading = true;
  const data = document.workbook;
  // Univer clears its conditional-formatting calculation cache when any workbook closes.
  // Load these rules after closing the previous workbook so its cleanup keeps the new rules intact.
  const deferred = old ? data.resources?.find(item => item.name === SHEET_CONDITIONAL_FORMATTING_PLUGIN) : undefined;
  let book;
  try {
    openingDocument = document;
    book = univerAPI.createWorkbook(deferred ? { ...data, resources: data.resources?.filter(item => item !== deferred) } : data);
  } catch (reason) { loading = false; throw reason; }
  finally { openingDocument = undefined; }
  if (modalSession?.workbookId && modalSession.workbookId !== book.getId()) {
    modalSession.controller.abort();
    modalSession = undefined;
    dialog.close();
  }
  subscription?.dispose();
  liveTables?.dispose();
  validationSelection?.dispose();
  if (old) univerAPI.disposeUnit(old.getId());
  if (deferred) univer.__getInjector().get(IResourceManagerService).loadResources(book.getId(), [deferred]);
  current = document; encryptedSource = protectedSource; version++; dirty = false;
  localQueryFiles.clear();
  nameInput.value = document.workbook.name;
  $('#notice').hidden = !document.warnings.length;
  $('#notice').textContent = document.warnings.length ? 'Imported with compatibility limits. Open Guide to review them; your original file is retained.' : '';
  subscription = univerAPI.addEvent(univerAPI.Event.CommandExecuted, command => {
    if (command.type !== CommandType.MUTATION || (command.params as { unitId?: string } | undefined)?.unitId !== book.getId()) return;
    const recalculation = command.options?.applyFormulaCalculationResult || command.options?.clearcellDataTableRefresh;
    if (!encryptedSource || !recalculation) markDirty();
    if (panel.dataset.chartPanel === 'open') {
      clearTimeout(chartRefresh);
      chartRefresh = setTimeout(() => renderCharts(panel.dataset.chartTab), 150);
    }
  });
  const updateValidationPrompt = () => {
    const rule = book.getActiveSheet()?.getActiveCell()?.getDataValidation()?.rule;
    const prompt = $('#validation-prompt');
    prompt.hidden = !rule?.showInputMessage || !rule.promptTitle && !rule.prompt;
    prompt.querySelector('strong')!.textContent = rule?.promptTitle ?? '';
    prompt.querySelector('div')!.textContent = rule?.prompt ?? '';
  };
  const injector = univer.__getInjector();
  const selections = injector.get(SheetsSelectionsService);
  const validationModel = injector.get(SheetDataValidationModel);
  const promptUpdates = mergeStreams(selections.selectionMoveEnd$, selections.selectionSet$, validationModel.ruleChange$).subscribe(updateValidationPrompt);
  validationSelection = { dispose: () => promptUpdates.unsubscribe() };
  updateValidationPrompt();
  liveTables = watchDataTables(univerAPI, book, error);
  loading = false;
  closePanel();
  if (encryptedSource) $('#save-state').textContent = 'Encrypted workbook · Session only';
  else { markDirty(); await flush(); }
  const active = book.getActiveSheet()?.getSheetId();
  if (active && current.workbook.sheets[active]?.custom?.[chartSheetKey] === true) renderCharts(active);
  return true;
}
function download(data: BlobPart, filename: string, mime = 'application/octet-stream') {
  const blob = new Blob([data], { type: mime }); const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(url), 30000);
}
function filename(name: string, extension: string) { return `${name.replace(/[<>:"/\\|?*]/g, '_')}.${extension}`; }
function closePanel() {
  activeQueryRequest?.abort();
  activeQueryRequest = undefined;
  clearTimeout(chartRefresh);
  chartInstances.forEach(chart => chart.destroy());
  chartInstances = [];
  delete panel.dataset.chartTab;
  delete panel.dataset.chartPanel;
  panel.hidden = true;
  panel.innerHTML = '';
}
function openPanel(title: string, body: string) {
  closePanel(); panel.hidden = false;
  panel.innerHTML = `<div class="panel-heading"><div><div class="eyebrow">YOUR WORKBOOK</div><h2>${title}</h2></div><button id="close-panel" aria-label="Close panel">×</button></div>${body}`;
  action('#close-panel', closePanel);
}
function sourceLabel(sheetId: string, range: IRange): string {
  const sheet = workbook().getSheetBySheetId(sheetId);
  if (!sheet || range.endRow >= sheet.getMaxRows() || range.endColumn >= sheet.getMaxColumns()) {
    return 'Source range unavailable';
  }
  return `${sheet.getSheetName()} · ${sheet.getRange(range).getA1Notation()}`;
}

function sourceRange(sheetId: string, range: IRange) {
  const sheet = workbook().getSheetBySheetId(sheetId);
  if (!sheet || range.endRow >= sheet.getMaxRows() || range.endColumn >= sheet.getMaxColumns()) {
    throw new Error('The source range is no longer available.');
  }
  const cells = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
  if (cells > 250_000) throw new Error('Select a source range with at most 250,000 cells.');
  return sheet.getRange(range);
}
function rangeValues(sheetId: string, range: IRange): Scalar[][] {
  return sourceRange(sheetId, range).getValues().map(row => row.map(value => value ?? null));
}
function typedValues(source: ReturnType<typeof sourceRange>, errors?: Map<Scalar[], Map<number, string>>): Scalar[][] {
  const cells = source.getCellDatas();
  return source.getValues().map((row, r) => {
    let rowErrors: Map<number, string> | undefined;
    const values = row.map((value, c) => {
      const cell = cells[r][c];
      if (errors && cell && typeof value === 'string' && value.startsWith('#') && !cell.p?.body?.dataStream) {
        const error = excelCellError(cell, value);
        if (error) (rowErrors ??= new Map()).set(c, error.error);
      }
      return cell?.t === CellValueType.BOOLEAN && value !== null ? value === true || value === 1 : value ?? null;
    });
    if (rowErrors) errors?.set(values, rowErrors);
    return values;
  });
}

function typedRangeValues(sheetId: string, range: IRange): Scalar[][] {
  return typedValues(sourceRange(sheetId, range));
}

function pivotSourceData(pivot: PivotSpec, fields?: number[]) {
  const range = sourceRange(pivot.sheetId, pivot.range);
  const errors = new Map<Scalar[], Map<number, string>>();
  const rows = typedValues(range, errors);
  if (fields?.length === 0) return { rows, errors, displayed: new Map<number, string>(), dateFields: new Set<number>() };
  const numberFormats = range.getNumberFormats();
  return { rows, errors, ...pivotDateFieldFormats(rows, (row, column) => numberFormats[row]?.[column], fields) };
}

function selected() {
  const range = workbook().getActiveRange();
  if (!range) throw new Error('Select a range in the worksheet first.');
  const sheetId = workbook().getActiveSheet().getSheetId();
  return { range, values: rangeValues(sheetId, range.getRange()), sheetId };
}

type OutputOptions = { hasHeader?: boolean; linkedQueryId?: string; numberFormat?: QueryOutput['numberFormat'];
  writeTextCell?: (cell: ICellData, value: string, row: number, column: number) => void };
function addOutput(name: string, rows: Scalar[][], { hasHeader = true, linkedQueryId, numberFormat, writeTextCell }: OutputOptions = {}) {
  if (!rows.length || !rows[0].length) throw new Error('No output rows.');
  const book = workbook();
  const names = new Set(book.getSheets().map(sheet => sheet.getSheetName().toLowerCase()));
  let index = book.getSheets().length + 1;
  while (names.has(`${name.toLowerCase()} ${index}`)) index++;
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
  const columnData: IWorksheetData['columnData'] = {};
  const cellData: IWorksheetData['cellData'] = {};
  for (let c = 0; c < width; c++) columnData[c] = { w: 180 };
  rows.forEach((row, r) => {
    const cells: Record<number, ICellData> = {};
    row.forEach((value, c) => {
      if (value === null) return;
      const t = typeof value === 'number' ? CellValueType.NUMBER
        : typeof value === 'boolean' ? CellValueType.BOOLEAN : CellValueType.STRING;
      const format = typeof value === 'number' ? numberFormat?.(r, c) : undefined;
      const style = hasHeader && r === 0 ? { bl: 1 as const } : format ? { n: { pattern: format } } : undefined;
      cells[c] = {
        v: value, t,
        ...(style ? { s: style } : {}),
        ...(format && linkedQueryId ? { custom: { [queryNumberFormatKey]: format } } : {}),
      };
      if (typeof value === 'string') writeTextCell?.(cells[c], value, r, c);
    });
    cellData[r] = cells;
  });
  if (linkedQueryId) cellData[0][0] = { ...cellData[0][0], custom: queryOutputMetadata(linkedQueryId, rows) };
  const created = book.insertSheet(`${name} ${index}`, {
    sheet: { cellData, columnData, rowCount: Math.max(1000, rows.length), columnCount: Math.max(52, width) },
  });
  markDirty();
  return created;
}

action('#new', async () => {
  const previousWasEncrypted = Boolean(encryptedSource);
  if (await openDocument(documentFor(blankWorkbook()))) {
    toast(previousWasEncrypted ? 'New workbook created.' : 'New workbook created. Your previous workbook is in Workbooks.');
  }
});
action('#sample', async () => { if (await openDocument(documentFor(demoWorkbook()))) toast('Sample workbook created.'); });
action('.brand', async () => { $('#library').click(); });
action('#open', () => $<HTMLInputElement>('#file').click());
nameInput.addEventListener('change', () => { const name = nameInput.value.trim() || 'Untitled workbook'; nameInput.value = name; workbook().setName(name); markDirty(); });
nameInput.addEventListener('keydown', e => { if (e.key === 'Enter') nameInput.blur(); });
async function openWorkbookFile(file: File, plaintext?: ArrayBuffer, signal?: AbortSignal) {
  const result = /\.xlsb?$/i.test(file.name) ? await (await import('./binary-excel')).importBinaryExcel(plaintext ?? await file.arrayBuffer(), file.name)
    : /\.xls[xm]$/i.test(file.name) ? await importXlsx(plaintext ?? await file.arrayBuffer(), file.name)
    : /\.(csv|tsv)$/i.test(file.name) ? importCsv(await file.text(), file.name)
    : parseDocument(await file.text());
  signal?.throwIfAborted();
  if (!result.ok) throw new Error(result.error);
  const document = result.value;
  document.workbook.id = uid();
  if (!await openDocument(document, plaintext ? file : undefined)) return false;
  if (!plaintext) await saveSource(document.workbook.id, file);
  toast(`Opened ${file.name}${document.warnings.length ? ' with compatibility limits' : ''}.`);
  return true;
}

function unlockWorkbook(file: File) {
  const signal = modal('Open encrypted workbook', `
    <p>${escape(file.name)}</p>
    <p>Edits stay in this session. Download an encrypted copy to save them.</p>
    <form id="unlock-workbook">
      <label>Password<input type="password" maxlength="255" autocomplete="off" autofocus></label>
      <button class="primary full" type="submit">Unlock workbook</button>
      <p class="compatibility-note" role="status"></p>
    </form>
  `);
  const form = $<HTMLFormElement>('#unlock-workbook');
  const input = form.querySelector('input')!;
  const submit = form.querySelector('button')!;
  const status = form.querySelector('[role="status"]')!;
  signal.addEventListener('abort', () => { input.value = ''; }, { once: true });
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (submit.disabled) return;
    submit.disabled = true;
    status.textContent = 'Unlocking workbook…';
    const password = input.value;
    input.value = '';
    try {
      const plaintext = await runExcelEncryption({ kind: 'decrypt', file, password }, signal);
      if (await openWorkbookFile(file, plaintext, signal)) dialog.close();
      else status.textContent = '';
    } catch (reason) {
      if (!signal.aborted) {
        status.textContent = reason instanceof Error ? reason.message : String(reason);
        input.focus();
      }
    } finally {
      submit.disabled = false;
    }
  });
}

$<HTMLInputElement>('#file').addEventListener('change', async event => {
  const input = event.target as HTMLInputElement; const file = input.files?.[0]; input.value = ''; if (!file) return;
  try {
    if (/\.xls[xmb]$/i.test(file.name) && isCompoundFile(new Uint8Array(await file.slice(0, 8).arrayBuffer()))) {
      unlockWorkbook(file);
      return;
    }
    toast(`Opening ${file.name}…`);
    await openWorkbookFile(file);
  } catch (reason) { error(reason); }
});

action('#protection', () => showProtection(workbook(), dialog, modal, markDirty));

function editCellNote() {
  const cell = workbook().getActiveSheet().getActiveCell();
  if (!cell) throw new Error('Select a cell for the note.');
  const position = cellReference(cell.getRow(), cell.getColumn());
  const existing = cellNote(cell.getCellData());
  modal(`Note for ${position}`, `
    <label>Author<input id="note-author" placeholder="Clearcell" value="${escape(existing?.author ?? '')}"></label>
    <label>Note<textarea id="note-text" rows="6">${escape(existing?.text ?? '')}</textarea></label>
    <div class="pivot-actions"><button id="note-save" class="primary">Save note</button>
    ${existing ? '<button id="note-remove" class="quiet">Remove note</button>' : ''}</div>`);
  const apply = (note?: { text: string; author?: string }) => {
    const data = cell.getCellData() ?? {};
    const custom = { ...data.custom, [noteKey]: note ?? null };
    cell.setValue({ ...data, custom });
    const saved = cellNote(cell.getCellData());
    if (saved?.text === note?.text && saved?.author === note?.author) dialog.close();
  };
  action('#note-save', () => {
    const text = $<HTMLTextAreaElement>('#note-text').value;
    if (!text.trim()) throw new Error('Enter a note.');
    apply({ text, author: $<HTMLInputElement>('#note-author').value.trim() || undefined });
  });
  if (existing) action('#note-remove', () => apply());
}

action('#cell-note', editCellNote);


action('#print', async () => {
  await liveTables?.settle();
  showPrintSetup(workbook(), dialog, modal, markDirty);
});

action('#download', () => {
  const book = workbook();
  const tables = liveTables;
  const vba = current.vba;
  const protectedSession = Boolean(encryptedSource);
  const hasPivots = Boolean(current.pivots?.some(pivot => book.getSheetBySheetId(pivot.sheetId)));
  const queries = current.queries?.filter((query): query is PowerQuery => query.language === 'm' &&
    (Boolean(query.excelMember) || Boolean(book.getSheetBySheetId(query.sheetId)))) ?? [];
  const signal = modal('Download workbook', `
    ${protectedSession ? '<p>Save the changes from this session in a password-encrypted Excel workbook.</p>'
      : '<p>A Clearcell workbook retains the editor snapshot, charts, pivot definitions, data queries, the data model, saved VBA source, scenarios, and any imported VBA project.</p>'}
    ${protectedSession ? '' : '<label class="checkbox-label"><input id="encrypt-download" type="checkbox"> Encrypt the Excel download with a password</label>'}
    <section id="export-password-options" ${protectedSession ? '' : 'hidden'}>
      <label>Excel file password<input id="export-password" type="password" maxlength="255" autocomplete="new-password"></label>
      <label>Confirm Excel file password<input id="export-password-confirm" type="password" maxlength="255" autocomplete="new-password"></label>
    </section>
    <div class="format-options">
      ${protectedSession ? '' : '<button id="save-native"><strong>Clearcell workbook</strong><span>.clearcell · complete app data</span></button>'}
      <button id="save-xlsx"><strong>Excel workbook</strong><span>.xlsx · macro-free</span></button>
      ${vba ? '<button id="save-xlsm"><strong>Excel macro-enabled workbook</strong><span>.xlsm · includes the imported VBA project</span></button>' : ''}
      ${protectedSession ? '' : '<button id="save-csv"><strong>CSV data</strong><span>.csv · active sheet values only</span></button>'}
    </div>
    ${hasPivots ? '<label class="checkbox-label"><input id="save-pivots" type="checkbox" checked> Include editable PivotTables in Excel exports</label>' : ''}
    ${queries.length ? '<label class="checkbox-label"><input id="save-m-queries" type="checkbox" checked> Include Power Query definitions in Excel exports</label>' : ''}
    <p class="fineprint">${exportNotice}</p>
    <p id="save-excel-error" class="compatibility-note" role="alert" hidden></p>
  `, book.getId());
  const encryptDownload = document.querySelector<HTMLInputElement>('#encrypt-download');
  const passwordInput = $<HTMLInputElement>('#export-password');
  const passwordConfirm = $<HTMLInputElement>('#export-password-confirm');
  signal.addEventListener('abort', () => { passwordInput.value = ''; passwordConfirm.value = ''; }, { once: true });
  encryptDownload?.addEventListener('change', () => { $('#export-password-options').hidden = !encryptDownload.checked; });
  if (!protectedSession) {
    action('#save-native', async () => {
      await tables?.settle();
      if (signal.aborted) return;
      download(JSON.stringify(snapshot(book)), filename(book.getName(), 'clearcell'), 'application/json');
      dialog.close();
      toast('Workbook download started.');
    });
    action('#save-csv', () => {
      if (signal.aborted) return;
      download(exportCsv(snapshot(book).workbook, book.getActiveSheet().getSheetId()), filename(book.getName(), 'csv'), 'text/csv;charset=utf-8');
      dialog.close();
    });
  }
  const saveExcel = (format: 'xlsx' | 'xlsm') => {
    const selector = `#save-${format}`;
    action(selector, async () => {
      const button = $<HTMLButtonElement>(selector);
      const feedback = $('#save-excel-error');
      if (button.disabled) return;
      feedback.hidden = true;
      button.disabled = true;
      try {
        let password: string | undefined;
        if (protectedSession || encryptDownload?.checked) {
          password = passwordInput.value;
          if (!password) throw new Error('Enter a password for the Excel download.');
          if (password !== passwordConfirm.value) throw new Error('The Excel file passwords do not match.');
        }
        const name = filename(book.getName(), format);
        const pivots = $<HTMLInputElement>('#save-pivots')?.checked
          ? current.pivots?.filter(pivot => book.getSheetBySheetId(pivot.sheetId)) : undefined;
        const savedQueries = $<HTMLInputElement>('#save-m-queries')?.checked ? queries : [];
        await tables?.settle();
        signal.throwIfAborted();
        const data = exportSnapshot(book, univer.__getInjector().get(FormulaDataModel));
        const revision = version;
        const charts = current.charts.filter(chart => [...chartSheets(chart)].every(id => Object.hasOwn(data.sheets, id)));
        let bytes = await exportXlsx(data, format === 'xlsm' ? vba : undefined, pivots, charts, savedQueries);
        if (password !== undefined) {
          bytes = await runExcelEncryption({ kind: 'encrypt', bytes, password }, signal);
        }
        signal.throwIfAborted();
        const mime = format === 'xlsm' ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
        download(bytes, name, mime);
        if (protectedSession && version === revision) {
          dirty = false;
          $('#save-state').textContent = 'Encrypted download started · Session only';
        }
        dialog.close();
        toast(password === undefined ? 'Excel workbook download started.' : 'Encrypted Excel workbook download started.');
      } catch (reason) {
        if (!signal.aborted) {
          feedback.textContent = reason instanceof Error ? reason.message : String(reason);
          feedback.hidden = false;
        }
      } finally {
        button.disabled = false;
      }
    });
  };
  saveExcel('xlsx');
  if (vba) saveExcel('xlsm');
});
action('#library', async () => {
  await flush(); const docs = await listDocuments();
  openPanel('Your workbooks', `<p class="panel-description">Saved in this browser or desktop installation. Download a workbook to move it to another device.</p><div class="workbook-list">${docs.map((doc, i) => `<button data-book="${i}" class="workbook-card"><span class="file-icon">▦</span><span><strong>${escape(doc.workbook.name)}</strong><small>${doc.workbook.sheetOrder.length} sheet(s) · ${new Date(doc.updatedAt).toLocaleDateString()}</small></span>${doc.workbook.id === current.workbook.id ? '<i>Open</i>' : ''}</button>`).join('')}</div>`);
  panel.querySelectorAll<HTMLButtonElement>('[data-book]').forEach(button => button.onclick = () => { void openDocument(docs[Number(button.dataset.book)]).catch(error); });
});

function saveWorkbookTables(tables: WorkbookTable[]) {
  const injector = univer.__getInjector();
  const unitId = workbook().getId();
  const previous = injector.get(WorkbookTableService).tables(unitId);
  const mutation = (entries: WorkbookTable[]) => ({ id: ChangeWorkbookTables.id, params: { unitId, tables: entries } });
  const redo = mutation(tables);
  if (!injector.get(ICommandService).syncExecuteCommand(redo.id, redo.params)) throw new Error('The worksheet tables could not be saved.');
  injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [mutation(previous)], redoMutations: [redo] });
  markDirty();
}

function showWorkbookTables() {
  const book = workbook();
  const service = univer.__getInjector().get(WorkbookTableService);
  const tables = service.tables(book.getId()).filter(table => book.getSheetBySheetId(table.sheetId));
  openPanel('Worksheet tables', `
    <button id="table-new" class="primary full">＋ Table from selection</button>
    <div class="workbook-list">
      ${tables.map((table, index) => `<div class="sheet-table-card"><button class="workbook-card" data-table="${index}">
        <span><strong>${escape(table.name)}</strong><small>${escape(sourceLabel(table.sheetId, table.range))}</small></span>
      </button><button class="quiet" data-remove-table="${index}" aria-label="Remove ${escape(table.name)}">Remove</button></div>`).join('')}
    </div>
    ${tables.length ? '' : '<p class="panel-description">Select a range with a header row and at least one data row.</p>'}
  `);
  action('#table-new', () => {
    const { values, sheetId, range } = selected();
    if (values.length < 2) throw new Error('Select a header row and at least one data row.');
    const headers = values[0];
    const names = headers.map(value => typeof value === 'string' ? value : '');
    if (names.some(name => !name.trim() || name.length > 255) || new Set(names.map(name => name.toUpperCase())).size !== names.length) {
      throw new Error('The first row of a table needs unique text headers.');
    }
    const selection = range.getRange();
    if (tables.some(table => table.sheetId === sheetId && Rectangle.intersects(table.range, selection))) {
      throw new Error('Select cells outside existing tables.');
    }
    let n = 1;
    const used = new Set(tables.flatMap(table => [table.name.toUpperCase(), table.matchName?.toUpperCase()]));
    while (used.has(`TABLE${n}`)) n++;
    const table: WorkbookTable = { id: uid(), name: `Table${n}`, sheetId, range: selection,
      columns: names.map(name => ({ name })), showHeader: true, showTotals: false,
      style: { name: 'TableStyleMedium2', rowStripes: true }, filter: { ref: selection },
    };
    saveWorkbookTables([...tables, table]);
    showWorkbookTables();
  });
  panel.querySelectorAll<HTMLButtonElement>('[data-table]').forEach(button => {
    button.onclick = () => {
      const table = tables[Number(button.dataset.table)];
      const sheet = book.getSheetBySheetId(table.sheetId);
      if (!sheet) return;
      sheet.activate();
      sheet.getRange(table.range).activate();
    };
  });
  panel.querySelectorAll<HTMLButtonElement>('[data-remove-table]').forEach(button => {
    button.onclick = () => {
      const removed = tables[Number(button.dataset.removeTable)];
      saveWorkbookTables(tables.filter(table => table.id !== removed.id));
      showWorkbookTables();
    };
  });
}

action('#tables', showWorkbookTables);

function chartVector(vector: ChartVector, display: boolean): ChartPoint[] {
  if ('points' in vector) return vector.points;
  const source = sourceRange(vector.sheetId, vector.range);
  const values = display ? source.getDisplayValues() : source.getValues();
  return values.flat().map(value => typeof value === 'number' || typeof value === 'string' ? value : null);
}

function chartTitle(spec: ChartSpec) {
  return spec.titleRef ? String(chartVector(spec.titleRef, true)[0] || spec.title) : spec.title;
}

function chartConfiguration(spec: ChartSpec): ChartConfiguration {
  const scatter = spec.type === 'scatter';
  const horizontal = spec.type === 'horizontalBar';
  const area = spec.type === 'area';
  const round = spec.type === 'pie' || spec.type === 'doughnut';
  const stacked = spec.grouping === 'stacked' && !round && !scatter;
  const palette = ['#21835b','#5c8fd3','#ddab50','#9c79ba','#dc8670','#6db9b3'];
  const number = (value: ChartPoint | undefined) => typeof value === 'number' && Number.isFinite(value) ? value : null;
  const series = chartSeries(spec).map((item, index) => ({
    label: item.titleRef ? String(chartVector(item.titleRef, true)[0] || `Series ${index + 1}`) : item.title ?? `Series ${index + 1}`,
    values: chartVector(item.values, false),
    categories: item.categories ? chartVector(item.categories, !scatter) : [],
  }));
  const categoryLabels = series.find(item => item.categories.length)?.categories ?? [];
  const length = series.reduce((total, item) => Math.max(total, item.values.length), categoryLabels.length);
  const options = {
    responsive: true, maintainAspectRatio: false,
    plugins: { legend: { display: spec.legend !== 'none', position: spec.legend === 'none' ? 'bottom' as const : spec.legend ?? 'bottom' as const,
      labels: { boxWidth: 10, font: { size: 10 } } } },
  };
  if (scatter) return {
    type: 'scatter',
    data: { datasets: series.map((item, index) => ({
      label: item.label, backgroundColor: palette[index % palette.length], borderColor: palette[index % palette.length],
      showLine: spec.scatterStyle !== undefined && spec.scatterStyle !== 'marker',
      pointRadius: spec.scatterStyle === 'line' || spec.scatterStyle === 'smooth' ? 0 : 3,
      tension: spec.scatterStyle === 'smooth' || spec.scatterStyle === 'smoothMarker' ? 0.3 : 0,
      data: item.values.flatMap((y, point) => {
        const x = number(item.categories[point]);
        return x !== null && number(y) !== null ? [{ x, y: number(y)! }] : [];
      }),
    })) },
    options,
  };
  return {
    type: spec.type === 'area' ? 'line' : spec.type === 'horizontalBar' ? 'bar' : spec.type,
    data: {
      labels: Array.from({ length }, (_, index) => String(categoryLabels.length ? categoryLabels[index] ?? '' : index + 1)),
      datasets: series.map((item, index) => ({
        label: item.label, data: item.values.map(number),
        backgroundColor: round ? palette : area ? palette[index % palette.length] + '44' : palette[index % palette.length],
        borderColor: palette[index % palette.length], borderWidth: spec.type === 'line' || area ? 2 : 0,
        ...(area ? { fill: stacked ? '-1' : 'origin' } : {}),
      })),
    },
    options: { ...options, indexAxis: horizontal ? 'y' : 'x', ...(stacked ? { scales: { x: { stacked: true }, y: { stacked: true } } } : {}) },
  };
}

function renderCharts(chartTab?: string) {
  openPanel('Workbook charts', `<button id="chart-new" class="primary full">＋ Chart from selection</button><button id="chart-refresh" class="quiet full">Refresh charts</button><div id="charts"></div>`);
  action('#chart-new', () => editChart());
  action('#chart-refresh', () => renderCharts(chartTab));
  panel.dataset.chartPanel = 'open';
  if (chartTab) panel.dataset.chartTab = chartTab;
  const list = $('#charts');
  const specs = chartTab ? current.charts.filter(chart => chart.sheetId === chartTab) : current.charts;
  for (const spec of specs) {
    const sheet = workbook().getSheetBySheetId(spec.sheetId);
    if (!sheet) continue;
    let title = spec.title;
    try { title = chartTitle(spec); } catch { /* Keep the saved title when its source is unavailable. */ }
    const card = document.createElement('section');
    card.className = 'chart-card';
    card.innerHTML = `<div class="chart-heading"><h3>${escape(title)}</h3><button data-edit>Edit</button><button data-delete aria-label="Delete ${escape(title)}">×</button></div><div class="chart-canvas"><canvas role="img" aria-label="${escape(title)}"></canvas></div><small>${escape(sheet.getSheetName())} · ${chartTypes[spec.type]}</small>`;
    list.append(card);
    card.querySelector<HTMLButtonElement>('[data-edit]')!.onclick = () => {
      try { editChart(spec); } catch (reason) { error(reason); }
    };
    card.querySelector<HTMLButtonElement>('[data-delete]')!.onclick = () => {
      current.charts = current.charts.filter(chart => chart.id !== spec.id);
      markDirty();
      renderCharts(chartTab);
    };
    try { chartInstances.push(new Chart(card.querySelector('canvas')!, chartConfiguration(spec))); }
    catch (reason) { card.querySelector('.chart-canvas')!.textContent = reason instanceof Error ? reason.message : 'Chart data is unavailable.'; }
  }
  if (!specs.length) list.innerHTML = '<div class="empty"><p>Select a table with column headers, a category column, and at least one value column.</p></div>';
}

function editChart(existing?: ChartSpec) {
  let spec = existing;
  if (!spec) {
    const { range, values, sheetId } = selected();
    if (values.length < 2 || values[0].length < 2) throw new Error('Select at least two rows and two columns, including headers.');
    spec = { id: uid(), title: String(values[0][1] ?? 'New chart'), sheetId, type: 'bar', range: range.getRange() };
  }
  const chart = spec;
  const resolvedTitle = chartTitle(chart);
  modal(existing ? 'Edit chart' : 'Create a chart', `
    <form id="chart-form">
      <label>Chart title<input id="chart-title" value="${escape(resolvedTitle)}"></label>
      <label>Chart type<select id="chart-type">${Object.entries(chartTypes).map(([value, label]) =>
        `<option value="${value}" ${value === chart.type ? 'selected' : ''}>${label}</option>`).join('')}</select></label>
      <label>Legend<select id="chart-legend">${legendPositions.map(position =>
        `<option value="${position}" ${position === (chart.legend ?? 'bottom') ? 'selected' : ''}>${position[0].toUpperCase() + position.slice(1)}</option>`).join('')}</select></label>
      <label class="checkbox-label"><input id="chart-title-visible" type="checkbox" ${chart.showTitle !== false ? 'checked' : ''}> Show title in Excel</label>
      <label class="checkbox-label" id="chart-stack-option"><input id="chart-stacked" type="checkbox" ${chart.grouping === 'stacked' ? 'checked' : ''}> Stack series</label>
      <button class="primary full" type="submit">${existing ? 'Save chart' : 'Create chart'}</button>
    </form>`);
  const typeSelect = $<HTMLSelectElement>('#chart-type');
  const update = () => { $('#chart-stack-option').hidden = !['bar', 'horizontalBar', 'area', 'line'].includes(typeSelect.value); };
  typeSelect.addEventListener('change', update);
  update();
  $<HTMLFormElement>('#chart-form').addEventListener('submit', event => {
    event.preventDefault();
    try {
      const title = $<HTMLInputElement>('#chart-title').value.trim() || 'Chart';
      const type = typeSelect.value as ChartType;
      if (type === 'scatter' && chartSeries(chart).some(item => !item.categories)) {
        throw new Error('A scatter chart needs X values for every series.');
      }
      const edited = { ...chart, title, titleRef: title === resolvedTitle ? chart.titleRef : undefined, type,
        legend: $<HTMLSelectElement>('#chart-legend').value as ChartLegend,
        grouping: (!$('#chart-stack-option').hidden && $<HTMLInputElement>('#chart-stacked').checked ? 'stacked' : undefined) as ChartSpec['grouping'],
        showTitle: $<HTMLInputElement>('#chart-title-visible').checked,
      };
      current.charts = existing ? current.charts.map(item => item.id === chart.id ? edited : item) : [...current.charts, edited];
      markDirty();
      dialog.close();
      renderCharts(panel.dataset.chartTab);
    } catch (reason) { error(reason); }
  });
}
action('#chart', () => renderCharts());

function loadPivotReport(pivot: PivotSpec) {
  const book = workbook();
  const before = book.save();
  const sheetId = pivot.destination?.sheetId;
  const previous = sheetId && Object.hasOwn(before.sheets, sheetId) ? pivotReportDestination(before, pivot) : undefined;
  const target = sheetId && !Object.hasOwn(before.sheets, sheetId) ? { ...pivot, destination: undefined } : pivot;
  const pivots = (current.pivots ?? []).map(item => item.id === pivot.id ? target : item);
  const protectedRanges = sheetId ? univer.__getInjector().get(WorkbookTableService).tables(book.getId())
    .filter(table => table.sheetId === sheetId).map(table => table.range) : [];
  const { book: planned, plans: [plan] } = preparePivotReports(before, pivots, { pivotId: pivot.id, protectedRanges });
  if (!plan) throw new Error('This PivotTable is no longer in the active workbook.');
  const destination = { sheetId: plan.outputSheetId, range: plan.destination, filterRange: plan.filterRange, linked: true, lookup: plan.lookup } as const;
  const sheet = planned.sheets[plan.outputSheetId];
  markPivotReport(sheet, pivot.id, destination);
  if (previous) {
    const output = book.getSheetBySheetId(previous.sheetId);
    if (!output) throw new Error('The PivotTable worksheet is unavailable.');
    const { range, value } = pivotReportCells(previous, destination, before.sheets[previous.sheetId], sheet);
    if (!applyWorksheetCells(univerAPI, output, range, value)) throw new Error('The editor rejected the PivotTable refresh.');
  } else {
    book.insertSheet(plan.outputName, { sheet });
  }
  current.pivots = pivots.map(item => item.id === pivot.id ? { ...item, destination } : item);
  markDirty();
  showPivots(pivot.id);
  toast(previous ? 'PivotTable worksheet refreshed.' : 'PivotTable loaded to a linked worksheet.');
}

function showPivots(activeId?: string) {
  const pivots = current.pivots ?? [];
  const active = pivots.find(pivot => pivot.id === activeId) ?? pivots[0];
  const chooserLabel = (pivot: PivotSpec) => {
    if (!pivots.some(other => other.id !== pivot.id && other.title === pivot.title) || !pivot.destination) return pivot.title;
    const sheetName = workbook().getSheetBySheetId(pivot.destination.sheetId)?.getSheetName();
    return sheetName ? `${pivot.title} · ${sheetName}` : pivot.title;
  };
  openPanel('Pivot tables', `
    <button id="pivot-new" class="primary full">＋ Pivot from selection</button>
    ${pivots.length ? `
      <label>Saved pivot<select id="pivot-saved">${pivots.map(pivot =>
        `<option value="${escape(pivot.id)}"${pivot.id === active?.id ? ' selected' : ''}>${escape(chooserLabel(pivot))}</option>`
      ).join('')}</select></label>
      <p>${escape(sourceLabel(active.sheetId, active.range))}</p>
      <div id="pivot-preview"></div>
    ` : '<p>Select worksheet data with column headers to build a pivot table.</p>'}
  `);
  action('#pivot-new', () => {
    const { values, sheetId, range } = selected();
    if (values.length < 2) throw new Error('Select a header row and at least one data row.');
    editPivot({
      id: uid(),
      title: 'Pivot table',
      sheetId,
      range: range.getRange(),
      rowField: 0,
      columnField: null,
      valueField: Math.min(1, values[0].length - 1),
      aggregate: 'sum',
      totals: true,
    });
  });
  if (!active) return;
  const linkedSheet = active.destination && workbook().getSheetBySheetId(active.destination.sheetId);
  const saved = $<HTMLSelectElement>('#pivot-saved');
  saved.addEventListener('change', () => showPivots(saved.value));
  const preview = $('#pivot-preview');
  try {
    const formatFields = [...pivotRowFields(active), ...pivotColumnFields(active)];
    const { rows: source, displayed, errors } = pivotSourceData(active, formatFields);
    const dateSystem = workbook().getWorkbook().getDateSystem();
    const { output: rows, numberFormat } = summarizePivot(source, active, dateSystem, undefined, { dateFormats: displayed, errors });
    const cell = (tag: 'th' | 'td', value: Scalar) => `<${tag}>${escape(value ?? '')}</${tag}>`;
    const display = (value: Scalar, row: number, column: number) => {
      const format = numberFormat(row, column);
      return typeof value === 'number' && format ? numfmt.format(format, value, { dateSystem, throws: false }) : value;
    };
    preview.innerHTML = `
      ${active.reportFilters?.length ? `<p>Report filters: ${active.reportFilters.map(({ field }) => escape(source[0][field] ?? active.dateGroups?.[field - source[0].length]?.name)).join(', ')}</p>` : ''}
      <div class="pivot-scroll"><table aria-label="${escape(active.title)}">
        <thead><tr>${rows[0].slice(0, 12).map(value => cell('th', value)).join('')}</tr></thead>
        <tbody>${rows.slice(1, 31).map((row, r) => `<tr>${row.slice(0, 12).map((value, c) => cell('td', display(value, r + 1, c))).join('')}</tr>`).join('')}</tbody>
      </table></div>
      ${rows.length > 31 || rows[0].length > 12 ? '<p>Preview shows the first 30 results and 12 columns. Copy the complete result to a worksheet.</p>' : ''}
      <button id="pivot-copy" class="quiet full">Copy to new sheet</button>
      ${linkedSheet ? `<p>Linked worksheet ${escape(linkedSheet.getSheetName())}</p>` : '<button id="pivot-load" class="primary full">Load to worksheet</button>'}
    `;
    if (!linkedSheet) action('#pivot-load', () => loadPivotReport(active));
    action('#pivot-copy', () => {
      const { rows, displayed, errors } = pivotSourceData(active, formatFields);
      const { output, numberFormat, measureAt } = summarizePivot(rows, active, dateSystem, undefined, { dateFormats: displayed, errors });
      addOutput('Pivot', output, {
        numberFormat,
        writeTextCell: (cell, value, row, column) => {
          if (active.errorCaption === undefined && measureAt(row, column) && isPivotResultError(value)) setExcelCellError(cell, value);
          else cell.t = excelTextCellType(value);
        },
      });
      toast('Pivot results copied to a new worksheet.');
    });
  } catch (reason) {
    const message = document.createElement('p');
    message.textContent = reason instanceof Error ? reason.message : String(reason);
    preview.append(message);
  }
  preview.insertAdjacentHTML('beforeend', `
    <div class="pivot-actions">
      <button id="pivot-refresh" class="quiet">${linkedSheet ? 'Refresh worksheet' : 'Refresh'}</button>
      <button id="pivot-edit" class="quiet">Edit fields</button>
      <button id="pivot-remove" class="quiet">Remove</button>
      ${linkedSheet ? '<button id="pivot-output" class="quiet">Go to worksheet</button><button id="pivot-unlink" class="quiet">Unlink worksheet</button>' : ''}
    </div>
  `);
  action('#pivot-refresh', () => linkedSheet ? loadPivotReport(active) : showPivots(active.id));
  if (linkedSheet) {
    action('#pivot-output', () => { linkedSheet.activate(); });
    action('#pivot-unlink', () => {
      current.pivots = pivots.map(pivot => pivot.id === active.id ? { ...active, destination: undefined } : pivot);
      markDirty();
      showPivots(active.id);
      toast('PivotTable worksheet unlinked.');
    });
  }
  action('#pivot-edit', () => editPivot(active));
  action('#pivot-remove', () => {
    current.pivots = pivots.filter(pivot => pivot.id !== active.id);
    markDirty();
    showPivots();
  });
}

function editPivot(pivot: PivotSpec) {
  const { rows: data, displayed: sourceDateFormats, dateFields } = pivotSourceData(pivot);
  const dateSystem = workbook().getWorkbook().getDateSystem();
  for (const rule of pivot.dateFilters ?? []) dateFields.add(rule.field);
  const sourceLabels = data[0].map((name, index) => name === null || name === '' ? `Column ${index + 1}` : String(name));
  const dateGroups = [...(pivot.dateGroups ?? [])];
  const labels = [...sourceLabels, ...dateGroups.map(group => group.name)];
  const dateGroupPlans = preparePivotDateGroups(data, dateGroups, dateSystem);
  let categories = groupedPivotRows(data, dateGroups, dateGroupPlans);
  const optionsFor = (names: string[]) => names.map((name, index) => `<option value="${index}">${escape(name)}</option>`).join('');
  const valueFields = optionsFor(sourceLabels);
  const axisFieldOptions = () => optionsFor(labels);
  const calculations = (pivot.calculatedFields ?? []).map(field => ({ ...field }));
  const valueOptions = () => valueFields + calculations.map(({ name }, index) =>
    `<option value="${sourceLabels.length + index}">${escape(name || 'Calculated field')}</option>`).join('');
  const calculated = (field: number) => field >= sourceLabels.length;
  const aggregateOptions = Object.entries(aggregates).map(([key, title]) => `<option value="${key}">${title}</option>`).join('');
  const displayOptions = '<option value="">No calculation</option>'
    + Object.entries(pivotValueDisplays).map(([key, title]) => `<option value="${key}">${title}</option>`).join('');
  const baseFieldOptions = () => '<option value="">Choose a field</option>' + axisFieldOptions();
  const groupable = [...sourceDateFormats.keys()];
  modal('Pivot table fields', `
    <label>Name<input id="pivot-title" value="${escape(pivot.title)}" maxlength="100"></label>
    <details${groupable.length ? '' : ' hidden'}>
      <summary>Group dates</summary>
      <label>Date field<select id="pivot-group-source">${groupable.map(index => `<option value="${index}">${escape(sourceLabels[index])}</option>`).join('')}</select></label>
      <label>Group by<select id="pivot-group-unit">${Object.entries(pivotDateGroupUnits).map(([unit, title]) => `<option value="${unit}">${title}</option>`).join('')}</select></label>
      <div id="pivot-day-settings" hidden>
        <label>Days per group<input id="pivot-day-interval" type="number" min="2" max="32767" step="1" value="7"></label>
        <label>Starting at (optional)<input id="pivot-day-start" type="date"></label>
        <label>Ending at (optional)<input id="pivot-day-end" type="date"></label>
      </div>
      <button type="button" id="pivot-add-date-group" class="quiet">Add grouped field</button>
      <p id="pivot-date-group-status" role="status" hidden></p>
    </details>
    <label>Rows<select id="pivot-rows"><option value="">None</option>${axisFieldOptions()}</select></label>
    <div id="pivot-extra-rows"></div>
    <button id="pivot-add-row" class="quiet">Add row field</button>
    <div id="pivot-row-subtotals"></div>
    <label>Columns<select id="pivot-columns"><option value="">None</option>${axisFieldOptions()}</select></label>
    <div id="pivot-extra-columns"></div>
    <button id="pivot-add-column" class="quiet">Add column field</button>
    <div id="pivot-column-subtotals"></div>
    <details id="pivot-calculations"${calculations.length ? ' open' : ''}>
      <summary>Calculated fields</summary>
      <div id="pivot-formulas"></div>
      <button type="button" id="pivot-add-calculation" class="quiet">Add calculated field</button>
    </details>
    <label>Values<select id="pivot-values">${valueOptions()}</select></label>
    <label>Summarize by<select id="pivot-aggregate">${aggregateOptions}</select></label>
    <label>Show values as<select id="pivot-display">${displayOptions}</select></label>
    <label hidden>Base field<select id="pivot-base-field">${baseFieldOptions()}</select></label>
    <label hidden>Base item<select id="pivot-base-item"></select></label>
    <label>Value label (optional)<input id="pivot-value-label" maxlength="255" value="${escape(pivot.valueName ?? '')}"></label>
    <div id="pivot-extra-values"></div>
    <button id="pivot-add-value" class="quiet">Add value field</button>
    <label id="pivot-value-layout" hidden>Values position<select id="pivot-value-position"></select></label>
    <label class="checkbox-label"><input type="checkbox" id="pivot-row-totals"> Show the grand total column</label>
    <label class="checkbox-label"><input type="checkbox" id="pivot-column-totals"> Show the grand total row</label>
    <label class="checkbox-label"><input type="checkbox" id="pivot-show-error-caption"> Replace error values</label>
    <label hidden>Text to show for errors<input id="pivot-error-caption" maxlength="255"></label>
    ${(pivot.hiddenRows?.length || pivot.hiddenRowItems?.length || pivot.hiddenColumns?.length || pivot.hiddenColumnItems?.length || pivot.hiddenSourceItems?.length) ? '<label class="checkbox-label"><input type="checkbox" id="pivot-clear-filters"> Clear imported item filters</label>' : ''}
    <details id="pivot-label-filters"${pivot.labelFilters?.length ? ' open' : ''}>
      <summary>Label filters</summary>
      <div></div>
    </details>
    <details id="pivot-date-filters"${pivot.dateFilters?.length ? ' open' : ''}>
      <summary>Date filters</summary>
      <div></div>
    </details>
    <details id="pivot-value-filters"${pivot.valueFilters?.length || pivot.measureSorts?.length ? ' open' : ''}>
      <summary>Value filters and sorting</summary>
      <div></div>
    </details>
    <section id="pivot-report-filters"></section>
    <button id="pivot-save" class="primary full">Save pivot table</button>
    <p id="pivot-form-error" role="alert" class="compatibility-note" hidden></p>
  `);
  const field = (id: string) => $<HTMLSelectElement>(id);
  const rowField = field('#pivot-rows');
  rowField.value = pivot.rowField === null ? '' : String(pivot.rowField);
  field('#pivot-columns').value = pivot.columnField === null ? '' : String(pivot.columnField);
  field('#pivot-values').value = String(pivot.valueField);
  field('#pivot-aggregate').value = pivot.aggregate;
  field('#pivot-display').value = pivot.valueDisplay ?? '';
  $<HTMLInputElement>('#pivot-row-totals').checked = pivot.rowTotals ?? pivot.totals;
  $<HTMLInputElement>('#pivot-column-totals').checked = pivot.columnTotals ?? pivot.totals;
  const extraRows: (number | undefined)[] = [...(pivot.additionalRowFields ?? [])];
  const extraColumns: (number | undefined)[] = [...(pivot.additionalColumnFields ?? [])];
  const chosenFields = (fields: (number | undefined)[]) => fields.filter((index): index is number => index !== undefined);
  const columnField = field('#pivot-columns');
  const chosenAxis = (primary: HTMLSelectElement, extras: (number | undefined)[]) =>
    primary.value === '' ? [] : [Number(primary.value), ...chosenFields(extras)];
  const rowAxes = () => chosenAxis(rowField, extraRows);
  const columnAxes = () => chosenAxis(columnField, extraColumns);
  const axisFields = () => [...rowAxes(), ...columnAxes()];
  const valueField = field('#pivot-values');
  const primaryAggregate = field('#pivot-aggregate');
  const lockAggregate = (control: HTMLSelectElement, source: number) => {
    control.disabled = calculated(source);
    if (control.disabled) control.value = 'sum';
  };
  const syncPrimaryAggregate = () => lockAggregate(primaryAggregate, Number(valueField.value));
  syncPrimaryAggregate();
  valueField.addEventListener('change', syncPrimaryAggregate);
  const primaryDisplay = field('#pivot-display');
  const displayChoice = (select: HTMLSelectElement) => isPivotValueDisplay(select.value) ? select.value : undefined;
  const baseChoice = (display: HTMLSelectElement, base: HTMLSelectElement) => hasPivotDisplayBaseField(display.value) && base.value !== ''
    ? Number(base.value) : undefined;
  const baseItemsByField = new Map<number, Scalar[]>();
  const bindBaseFields = (display: HTMLSelectElement, base: HTMLSelectElement, item: HTMLSelectElement,
    initial: { baseField?: number; baseItem?: PivotBaseItem }, onChange?: (settings: { baseField?: number; baseItem?: PivotBaseItem }) => void) => {
    let values: Scalar[] = [];
    const getItem = (): PivotBaseItem | undefined => {
      if (item.value === 'previous' || item.value === 'next') return item.value;
      const selected = item.value ? values[Number(item.value)] : undefined;
      return selected === undefined ? undefined : { value: selected };
    };
    const read = () => ({ baseField: baseChoice(display, base), baseItem: isPivotComparisonDisplay(display.value) ? getItem() : undefined });
    const render = (selection?: PivotBaseItem) => {
      const needsBase = hasPivotDisplayBaseField(display.value);
      const needsItem = isPivotComparisonDisplay(display.value);
      base.parentElement!.hidden = !needsBase;
      item.parentElement!.hidden = !needsItem;
      if (needsBase && base.value === '') base.value = String(axisFields()[0] ?? '');
      if (!needsItem) return;
      const index = baseChoice(display, base);
      if (index !== undefined && !baseItemsByField.has(index)) baseItemsByField.set(index, pivotItems(categories, index));
      values = baseItemsByField.get(index ?? -1) ?? [];
      if (typeof selection === 'object' && !values.includes(selection.value)) values = [...values, selection.value];
      const format = sourceDateFormats.get(index ?? -1);
      const caption = (value: Scalar) => typeof value === 'number' && format ? numfmt.format(format, value, { dateSystem, throws: false }) : value;
      item.innerHTML = '<option value="previous">Previous item</option><option value="next">Next item</option>'
        + values.map((value, index) => `<option value="${index}">${escape(caption(value) ?? '(blank)')}</option>`).join('');
      item.value = typeof selection === 'object' ? String(values.indexOf(selection.value)) : selection ?? 'previous';
    };
    base.value = String(initial.baseField ?? '');
    render(initial.baseItem);
    display.addEventListener('change', () => { render(getItem()); onChange?.(read()); });
    base.addEventListener('change', () => {
      const selection = getItem();
      render(typeof selection === 'string' ? selection : undefined);
      onChange?.(read());
    });
    item.addEventListener('change', () => onChange?.(read()));
    return read;
  };
  const primaryBase = bindBaseFields(primaryDisplay, field('#pivot-base-field'), field('#pivot-base-item'),
    { baseField: pivot.valueBaseField, baseItem: pivot.valueBaseItem });
  const showErrorCaption = $<HTMLInputElement>('#pivot-show-error-caption');
  const errorCaption = $<HTMLInputElement>('#pivot-error-caption');
  const renderErrorCaption = () => { errorCaption.parentElement!.hidden = !showErrorCaption.checked; };
  showErrorCaption.checked = pivot.errorCaption !== undefined;
  errorCaption.value = pivot.errorCaption ?? '';
  showErrorCaption.addEventListener('change', renderErrorCaption);
  renderErrorCaption();
  const primaryPercentFormat = () => pivotDisplayNumberFormat(displayChoice(primaryDisplay)) === pivotDisplayNumberFormat(pivot.valueDisplay)
    ? pivot.valuePercentFormat : undefined;
  const valueLabel = $<HTMLInputElement>('#pivot-value-label');
  const measures: PivotMeasure[] = (pivot.additionalMeasures ?? []).map(measure => ({ ...measure }));
  const primaryMeasure = (): PivotMeasure => ({
    field: Number(valueField.value), aggregate: primaryAggregate.value as Aggregate, name: valueLabel.value.trim() || undefined,
    display: displayChoice(primaryDisplay),
    ...primaryBase(),
    percentFormat: primaryPercentFormat(),
  });
  const valuePosition = field('#pivot-value-position');
  let rowMeasurePosition = pivot.rowMeasurePosition;
  let columnMeasurePosition = pivot.columnMeasurePosition;
  const renderValuePosition = () => {
    const rowNames = rowAxes().map(index => labels[index]);
    const columnNames = columnAxes().map(index => labels[index]);
    const lastRow = rowNames.at(-1);
    const lastColumn = columnNames.at(-1);
    valuePosition.innerHTML = `<option value="">${lastColumn ? `Columns after ${escape(lastColumn)}` : 'Columns'}</option>`
      + columnNames.map((name, index) => `<option value="column:${index}">Columns before ${escape(name)}</option>`).join('')
      + rowNames.map((name, index) => `<option value="${index}">Rows before ${escape(name)}</option>`).join('')
      + `<option value="${rowNames.length}">${lastRow ? `Rows after ${escape(lastRow)}` : 'Rows'}</option>`;
    if (rowMeasurePosition !== undefined) valuePosition.value = String(Math.min(rowMeasurePosition, rowNames.length));
    else if (columnMeasurePosition !== undefined && columnMeasurePosition < columnNames.length) valuePosition.value = `column:${columnMeasurePosition}`;
    else valuePosition.value = '';
    $('#pivot-value-layout').hidden = !measures.length;
  };
  valuePosition.addEventListener('change', () => {
    const position = valuePosition.value;
    const onColumns = position.startsWith('column:');
    rowMeasurePosition = position && !onColumns ? Number(position) : undefined;
    columnMeasurePosition = onColumns ? Number(position.slice('column:'.length)) : undefined;
  });
  const reportFilters = bindPivotFilters({
    host: $('#pivot-report-filters'), data: () => categories, labels, filters: pivot.reportFilters ?? [], escape,
    occupiedFields: axisFields,
    displayNames: index => {
      if (index >= sourceLabels.length) return [];
      const column = pivot.range.startColumn + index;
      return sourceRange(pivot.sheetId, { ...pivot.range, startColumn: column, endColumn: column }).getDisplayValues();
    },
  });
  const labelFilters = bindPivotLabelFilters({
    host: $<HTMLDetailsElement>('#pivot-label-filters'), labels, filters: pivot.labelFilters ?? [], escape,
    axisFields,
  });
  const dateFilters = bindPivotDateFilters({
    host: $<HTMLDetailsElement>('#pivot-date-filters'), labels, filters: pivot.dateFilters ?? [], escape, dateSystem,
    axisFields: () => axisFields().filter(field => dateFields.has(field)),
  });
  const valueFilters = bindPivotValueFilters({
    host: $<HTMLDetailsElement>('#pivot-value-filters'), labels, filters: pivot.valueFilters ?? [], sorts: pivot.measureSorts ?? [], escape, axisFields,
    measureNames: () => pivotMeasureNames([primaryMeasure(), ...measures], [...data[0], ...calculations.map(field => field.name)]),
  });
  for (const select of [valueField, primaryAggregate]) select.addEventListener('change', valueFilters.render);
  valueLabel.addEventListener('input', valueFilters.render);
  const renderFilters = () => {
    reportFilters.render();
    labelFilters.render();
    dateFilters.render();
    valueFilters.render();
  };
  const bindAxis = (axis: 'row' | 'column', fields: (number | undefined)[], primary: HTMLSelectElement, subtotals: PivotSubtotal[] = []) => {
    const extra = $(`#pivot-extra-${axis === 'row' ? 'rows' : 'columns'}`);
    const add = $<HTMLButtonElement>(`#pivot-add-${axis}`);
    const subtotalControls = $(`#pivot-${axis}-subtotals`);
    const settings = new Map(subtotals.map(subtotal => [subtotal.field, subtotal]));
    const subtotalFields = () => [...new Set(chosenAxis(primary, fields))];
    const renderSubtotals = () => {
      const fields = subtotalFields();
      const inner = fields.at(-1);
      subtotalControls.innerHTML = fields.map(index => `<div data-subtotal-controls="${index}">
        <label${index === inner ? ' hidden' : ''}>${escape(labels[index])} subtotal
          <select data-subtotal-field="${index}"><option value="">None</option>
            <option value="before">Before details</option><option value="after">After details</option>
          </select>
        </label>
        <details${settings.get(index)?.functions ? ' open' : ''}><summary>Custom subtotals for ${escape(labels[index])}</summary>
          ${pivotSubtotalFunctions.map(aggregate => `<label class="checkbox-label"><input type="checkbox" value="${aggregate}">${aggregates[aggregate]}</label>`).join('')}
        </details>
      </div>`).join('');
      subtotalControls.querySelectorAll<HTMLElement>('[data-subtotal-controls]').forEach(controls => {
        const index = Number(controls.dataset.subtotalControls);
        const select = controls.querySelector('select')!;
        const before = select.querySelector<HTMLOptionElement>('option[value="before"]')!;
        const choices = [...controls.querySelectorAll<HTMLInputElement>('input')];
        const current = settings.get(index);
        select.value = current?.position ?? '';
        before.disabled = Boolean(current?.functions?.length);
        for (const choice of choices) choice.checked = current?.functions?.includes(choice.value as Aggregate) ?? false;
        const update = () => {
          const functions = choices.filter(choice => choice.checked).map(choice => choice.value as Aggregate);
          before.disabled = functions.length > 0;
          if (functions.length) select.value = 'after';
          const position = select.value;
          if ((position === 'before' || position === 'after') && (functions.length || index !== inner)) {
            settings.set(index, { field: index, position, functions: functions.length ? functions : undefined });
          } else settings.delete(index);
        };
        select.addEventListener('change', () => {
          if (!select.value) for (const choice of choices) choice.checked = false;
          update();
        });
        for (const choice of choices) choice.addEventListener('change', update);
      });
    };
    const render = () => {
      extra.innerHTML = fields.map((_, index) => `<div class="pivot-extra-row">
        <label>${axis === 'row' ? 'Row' : 'Column'} field ${index + 2}<select data-pivot-${axis}="${index}">
          <option value="">Select field</option>${axisFieldOptions()}
        </select></label>
        <button type="button" class="quiet" aria-label="Remove ${axis} field ${index + 2}">Remove</button>
      </div>`).join('');
      extra.querySelectorAll<HTMLSelectElement>('select').forEach((select, index) => {
        select.value = fields[index] === undefined ? '' : String(fields[index]);
        select.addEventListener('change', () => {
          fields[index] = select.value ? Number(select.value) : undefined;
          renderSubtotals();
          renderFilters();
          renderValuePosition();
        });
      });
      extra.querySelectorAll<HTMLButtonElement>('button').forEach((button, index) => {
        button.addEventListener('click', () => {
          fields.splice(index, 1);
          render();
          renderFilters();
          renderValuePosition();
        });
      });
      add.disabled = !primary.value || fields.length + 1 >= labels.length;
      renderSubtotals();
    };
    render();
    primary.addEventListener('change', () => {
      if (!primary.value) fields.length = 0;
      render();
      renderFilters();
      renderValuePosition();
    });
    action(`#pivot-add-${axis}`, () => {
      fields.push(undefined);
      render();
      [...extra.querySelectorAll<HTMLSelectElement>('select')].at(-1)?.focus();
    });
    const read = () => {
      const fields = subtotalFields();
      const selected = fields.flatMap(field => {
        const subtotal = settings.get(field);
        return subtotal && (subtotal.functions || field !== fields.at(-1)) ? [subtotal] : [];
      });
      return selected.length ? selected : undefined;
    };
    return { render, read };
  };
  const rowAxis = bindAxis('row', extraRows, rowField, pivot.rowSubtotals);
  const columnAxis = bindAxis('column', extraColumns, columnField, pivot.columnSubtotals);
  const extraValues = $('#pivot-extra-values');
  const addValue = $<HTMLButtonElement>('#pivot-add-value');
  const renderMeasures = () => {
    extraValues.innerHTML = measures.map((measure, index) => `<section aria-label="Value field ${index + 2}">
      <div class="pivot-extra-row">
        <label>Value field ${index + 2}<select data-value-field>${valueOptions()}</select></label>
        <button type="button" class="quiet" aria-label="Remove value field ${index + 2}">Remove</button>
      </div>
      <label>Summarize field ${index + 2} by<select data-value-aggregate>${aggregateOptions}</select></label>
      <label>Show field ${index + 2} values as<select data-value-display>${displayOptions}</select></label>
      <label hidden>Base field for value ${index + 2}<select data-value-base>${baseFieldOptions()}</select></label>
      <label hidden>Base item for value ${index + 2}<select data-value-base-item></select></label>
      <label>Value label ${index + 2} (optional)<input maxlength="255" value="${escape(measure.name ?? '')}"></label>
    </section>`).join('');
    extraValues.querySelectorAll('section').forEach((section, index) => {
      const measure = measures[index];
      const source = section.querySelector<HTMLSelectElement>('[data-value-field]')!;
      const aggregate = section.querySelector<HTMLSelectElement>('[data-value-aggregate]')!;
      const display = section.querySelector<HTMLSelectElement>('[data-value-display]')!;
      const base = section.querySelector<HTMLSelectElement>('[data-value-base]')!;
      const item = section.querySelector<HTMLSelectElement>('[data-value-base-item]')!;
      const label = section.querySelector('input')!;
      source.value = String(measure.field);
      aggregate.value = measure.aggregate;
      lockAggregate(aggregate, measure.field);
      display.value = measure.display ?? '';
      bindBaseFields(display, base, item, measure, settings => Object.assign(measure, settings));
      source.addEventListener('change', () => {
        measure.field = Number(source.value);
        lockAggregate(aggregate, measure.field);
        measure.aggregate = aggregate.value as Aggregate;
        valueFilters.render();
      });
      aggregate.addEventListener('change', () => { measure.aggregate = aggregate.value as Aggregate; valueFilters.render(); });
      display.addEventListener('change', () => {
        const choice = displayChoice(display);
        if (pivotDisplayNumberFormat(choice) !== pivotDisplayNumberFormat(measure.display)) measure.percentFormat = undefined;
        measure.display = choice;
      });
      label.addEventListener('input', () => { measure.name = label.value.trim() || undefined; valueFilters.render(); });
      section.querySelector('button')!.addEventListener('click', () => {
        measures.splice(index, 1);
        valueFilters.removeMeasure(index + 1);
        renderMeasures();
      });
    });
    addValue.disabled = measures.length + 1 >= maxPivotMeasures;
    renderValuePosition();
    valueFilters.render();
  };
  renderMeasures();
  const groupUnit = field('#pivot-group-unit');
  const dayInterval = $<HTMLInputElement>('#pivot-day-interval');
  groupUnit.addEventListener('change', () => { $('#pivot-day-settings').hidden = groupUnit.value !== 'days'; });
  action('#pivot-add-date-group', () => {
    const source = Number(field('#pivot-group-source').value);
    const unit = groupUnit.value;
    if (!groupable.includes(source) || !isPivotDateGroupUnit(unit)) return;
    const feedback = $('#pivot-date-group-status');
    feedback.hidden = false;
    const existing = dateGroups.find(group => group.field === source && group.unit === unit);
    if (existing) {
      feedback.textContent = `${existing.name} is already available in the field lists.`;
      return;
    }
    if (dateGroups.some(group => group.field === source && (group.unit === 'days' || unit === 'days'))) {
      feedback.textContent = 'Use a separate PivotTable to add day intervals for this date field.';
      return;
    }
    if (dateGroups.length >= maxPivotMeasures) throw new Error(`A PivotTable can have up to ${maxPivotMeasures} grouped date fields.`);
    const interval = unit === 'days' ? dayInterval.valueAsNumber : undefined;
    if (unit === 'days' && !isPivotDayInterval(interval)) {
      feedback.textContent = 'Enter a day interval between 2 and 32,767.';
      dayInterval.focus();
      return;
    }
    const used = new Set([...labels, ...calculations.map(group => group.name)].map(name => name.toLowerCase()));
    const title = interval === undefined ? pivotDateGroupUnits[unit] : `${interval} days`;
    const name = pivotDateGroupName(`${title} (${sourceLabels[source]})`, used);
    const group: PivotDateGroup = { field: source, name, unit, ...(interval === undefined ? {} : { interval }) };
    if (unit === 'days') {
      const first = $<HTMLInputElement>('#pivot-day-start').value;
      const last = $<HTMLInputElement>('#pivot-day-end').value;
      const start = first ? numfmt.parseDate(first, { dateSystem })?.v : undefined;
      const end = last ? numfmt.parseDate(last, { dateSystem })?.v : undefined;
      if (first && start === undefined || last && end === undefined || start !== undefined && end !== undefined && start > end) {
        feedback.textContent = 'Enter valid grouping dates in start-to-end order.';
        return;
      }
      if (start !== undefined || end !== undefined) group.range = {
        start: start ?? end!, end: end ?? start!, fixedStart: start === undefined ? undefined : true, fixedEnd: end === undefined ? undefined : true,
      };
    }
    const [plan] = preparePivotDateGroups(data, [group], dateSystem);
    const { start, end } = plan;
    dateGroups.push({ ...group, range: { ...group.range, start, end } });
    dateGroupPlans.push(plan);
    labels.push(name);
    categories = groupedPivotRows(data, dateGroups, dateGroupPlans);
    for (const select of [rowField, columnField, field('#pivot-base-field'), ...extraValues.querySelectorAll<HTMLSelectElement>('[data-value-base]')]) {
      select.add(new Option(name, String(labels.length - 1)));
    }
    rowAxis.render();
    columnAxis.render();
    renderFilters();
    feedback.textContent = `${name} added. Choose it in Rows, Columns, or Report filters.`;
  });
  action('#pivot-add-value', () => {
    const { field: source, aggregate } = primaryMeasure();
    measures.push({ field: source, aggregate: calculated(source) || aggregate === 'count' ? 'sum' : 'count' });
    renderMeasures();
    [...extraValues.querySelectorAll<HTMLSelectElement>('[data-value-field]')].at(-1)?.focus();
  });
  const formulas = $('#pivot-formulas');
  const addCalculation = $<HTMLButtonElement>('#pivot-add-calculation');
  const updateValueSources = () => {
    for (const select of [valueField, ...extraValues.querySelectorAll<HTMLSelectElement>('[data-value-field]')]) {
      const selected = select.value;
      select.innerHTML = valueOptions();
      select.value = selected;
    }
    valueFilters.render();
  };
  const renderCalculations = () => {
    formulas.innerHTML = calculations.map(({ name }, index) => `<section aria-label="Calculated field ${index + 1}">
      <div class="pivot-extra-row">
        <label>Name<input data-calculation-name maxlength="255" value="${escape(name)}"></label>
        <button type="button" class="quiet" aria-label="Remove calculated field ${index + 1}">Remove</button>
      </div>
      <label>Formula<textarea rows="2" maxlength="${maxPivotFormulaLength}"></textarea></label>
    </section>`).join('');
    for (const [index, section] of [...formulas.querySelectorAll('section')].entries()) {
      const name = section.querySelector('input')!;
      const formula = section.querySelector('textarea')!;
      formula.value = calculations[index].formula;
      name.addEventListener('input', () => { calculations[index].name = name.value; updateValueSources(); });
      formula.addEventListener('input', () => { calculations[index].formula = formula.value; });
      section.querySelector('button')!.addEventListener('click', () => {
        const removed = sourceLabels.length + index;
        const fallback = Math.min(1, sourceLabels.length - 1);
        const adjust = (field: number) => field === removed ? fallback : field > removed ? field - 1 : field;
        const primary = adjust(Number(valueField.value));
        calculations.splice(index, 1);
        valueField.innerHTML = valueOptions();
        valueField.value = String(primary);
        syncPrimaryAggregate();
        for (const measure of measures) measure.field = adjust(measure.field);
        renderCalculations();
        renderMeasures();
      });
    }
    addCalculation.disabled = calculations.length >= maxPivotMeasures;
  };
  renderCalculations();
  action('#pivot-add-calculation', () => {
    const names = new Set([...labels, ...calculations.map(field => field.name)].map(name => name.trim().toLowerCase()));
    let number = calculations.length + 1;
    while (names.has(`calculated ${number}`)) number++;
    calculations.push({ name: `Calculated ${number}`, formula: '=0' });
    updateValueSources();
    renderCalculations();
    [...formulas.querySelectorAll('input')].at(-1)?.select();
  });
  action('#pivot-save', () => {
    const feedback = $('#pivot-form-error');
    feedback.hidden = true;
    try {
      const column = columnField.value;
      const rows = chosenFields(extraRows);
      const columns = chosenFields(extraColumns);
      const occupied = [...rowAxes(), ...columnAxes()];
      if (new Set(occupied).size !== occupied.length) throw new Error('Choose distinct row and column fields.');
      const primary = primaryMeasure();
      if ([primary, ...measures].some(measure => hasPivotDisplayBaseField(measure.display) && measure.baseField === undefined)) {
        throw new Error('Choose a base field for each calculation that uses one.');
      }
      const updated: PivotSpec = {
        ...pivot,
        title: $<HTMLInputElement>('#pivot-title').value.trim() || 'Pivot table',
        rowField: rowField.value === '' ? null : Number(rowField.value),
        additionalRowFields: rows.length ? rows : undefined,
        columnField: column === '' ? null : Number(column),
        additionalColumnFields: columns.length ? columns : undefined,
        valueField: primary.field,
        aggregate: primary.aggregate,
        valueName: primary.name,
        valueDisplay: primary.display,
        valueBaseField: primary.baseField,
        valueBaseItem: primary.baseItem,
        valuePercentFormat: primary.percentFormat,
        additionalMeasures: measures.length ? measures : undefined,
        calculatedFields: calculations.length ? calculations.map(field => ({ name: field.name.trim(), formula: field.formula.trim() })) : undefined,
        dateGroups: dateGroups.length ? dateGroups : undefined,
        rowMeasurePosition: measures.length && rowMeasurePosition !== undefined ? Math.min(rowMeasurePosition, rowAxes().length) : undefined,
        columnMeasurePosition: measures.length && columnMeasurePosition !== undefined && columnMeasurePosition < columnAxes().length
          ? columnMeasurePosition : undefined,
        rowSubtotals: rowAxis.read(),
        columnSubtotals: columnAxis.read(),
        rowTotals: $<HTMLInputElement>('#pivot-row-totals').checked,
        columnTotals: $<HTMLInputElement>('#pivot-column-totals').checked,
        errorCaption: showErrorCaption.checked ? errorCaption.value : undefined,
        reportFilters: reportFilters.read(),
        labelFilters: labelFilters.read(),
        dateFilters: dateFilters.read(),
        ...valueFilters.read(),
      };
      const conflict = updated.dateFilters?.find(rule => updated.labelFilters?.some(label => label.field === rule.field));
      if (conflict) throw new Error(`Choose either a label filter or a date filter for ${labels[conflict.field]}.`);
      const clearFilters = $<HTMLInputElement>('#pivot-clear-filters')?.checked;
      if (clearFilters || updated.rowField !== pivot.rowField) updated.hiddenRows = undefined;
      if (clearFilters || updated.columnField !== pivot.columnField) updated.hiddenColumns = undefined;
      updated.hiddenRowItems = clearFilters ? undefined : pivot.hiddenRowItems?.filter(entry => updated.additionalRowFields?.includes(entry.field));
      updated.hiddenColumnItems = clearFilters ? undefined : pivot.hiddenColumnItems?.filter(entry => updated.additionalColumnFields?.includes(entry.field));
      updated.hiddenSourceItems = clearFilters ? undefined : pivot.hiddenSourceItems?.filter(entry =>
        !occupied.includes(entry.field) && !updated.reportFilters?.some(rule => rule.field === entry.field));
      updated.axisItemOrder = pivot.axisItemOrder?.filter(entry => occupied.includes(entry.field));
      buildPivot(typedRangeValues(updated.sheetId, updated.range), updated, dateSystem);
      const pivots = current.pivots ?? [];
      current.pivots = pivots.some(entry => entry.id === pivot.id)
        ? pivots.map(entry => entry.id === pivot.id ? updated : entry)
        : [...pivots, updated];
      markDirty();
      dialog.close();
      showPivots(updated.id);
    } catch (reason) {
      feedback.textContent = reason instanceof Error ? reason.message : String(reason);
      feedback.hidden = false;
    }
  });
}

action('#pivot', () => showPivots());
action('#data-model', async () => {
  const unit = workbook().getId();
  const { showDataModel } = await import('./data-model/ui');
  if (workbook().getId() !== unit) return;
  showDataModel({
    $, action, escape, uid, panel: openPanel, modal,
    closeModal: () => dialog.close(),
    get: () => current.dataModel,
    save: model => { current.dataModel = model; markDirty(); },
    newTable: () => {
      const range = workbook().getActiveRange();
      if (!range) throw new Error('Select a range in the worksheet first.');
      const sheet = workbook().getActiveSheet();
      return { id: uid(), title: sheet.getSheetName(), sheetId: sheet.getSheetId(), range: range.getRange() };
    },
    read: table => typedRangeValues(table.sheetId, table.range),
    sourceLabel: table => sourceLabel(table.sheetId, table.range),
    output: rows => { addOutput('Model report', rows); toast('Model report copied to a new worksheet.'); },
  });
});
function showQueries(activeId?: string) {
  const queries = current.queries ?? [];
  const active = queries.find(query => query.id === activeId) ?? queries[0];
  let load = active?.load;
  let outputSheet = load ? workbook().getSheetBySheetId(load.sheetId) : undefined;
  openPanel('Data queries', `
    <button id="query-new" class="primary full">＋ Query from selection</button>
    <button id="m-query-new" class="quiet full">＋ Power Query (M)</button>
    ${active ? `
      <label>Saved query<select id="query-saved">${queries.map(query =>
        `<option value="${escape(query.id)}"${query.id === active.id ? ' selected' : ''}>${escape(query.title)}</option>`
      ).join('')}</select></label>
      <p>${active.language === 'm' && active.excelMember ? 'Excel workbook sources' : escape(sourceLabel(active.sheetId, active.range))}</p>
      ${active.language === 'm' ? '<p>Power Query (M)</p>' : `<ol class="query-steps">${active.steps.map(step => `<li>${transforms[step]}</li>`).join('')}</ol>`}
      <p id="query-output"${outputSheet ? '' : ' hidden'}>${outputSheet ? `Output on ${escape(outputSheet.getSheetName())}` : ''}</p>
      <button id="query-load" class="primary full">${outputSheet ? 'Refresh output worksheet' : 'Load to worksheet'}</button>
      <button id="query-run" class="quiet full">Run and copy to new sheet</button>
      ${active.language === 'm' ? '<button id="query-local-files" class="quiet full">Local query files</button>' : ''}
      <div class="pivot-actions">
        <button id="query-edit" class="quiet">${active.language === 'm' ? 'Edit M code' : 'Edit steps'}</button>
        <button id="query-unlink" class="quiet"${outputSheet ? '' : ' hidden'}>Unlink output</button>
        <button id="query-remove" class="quiet">Remove</button>
      </div>
    ` : '<p>Select a worksheet range to save a sequence of transformations.</p>'}
  `);
  action('#query-new', () => {
    const { sheetId, range } = selected();
    editStepQuery({ id: uid(), title: 'Data cleanup', sheetId, range: range.getRange(), steps: ['trim'], hasHeader: true });
  });
  action('#m-query-new', () => {
    const { sheetId, range } = selected();
    editMQuery({
      id: uid(), title: 'Power Query', sheetId, range: range.getRange(), hasHeader: true,
      language: 'm', source: 'let\n    Result = Table.FirstN(Source, 10)\nin\n    Result',
    });
  });
  if (!active) return;
  const saved = $<HTMLSelectElement>('#query-saved');
  saved.addEventListener('change', () => showQueries(saved.value));
  const runButton = $<HTMLButtonElement>('#query-run');
  const loadButton = $<HTMLButtonElement>('#query-load');
  const outputStatus = $('#query-output');
  const unlink = $<HTMLButtonElement>('#query-unlink');
  let query = active;
  const setOutput = (link: QuerySpec['load']) => {
    query = { ...query, load: link };
    storeQuery(query);
    load = link;
    outputSheet = load ? workbook().getSheetBySheetId(load.sheetId) : undefined;
    outputStatus.textContent = outputSheet ? `Output on ${outputSheet.getSheetName()}` : '';
    outputStatus.hidden = unlink.hidden = !outputSheet;
    loadButton.textContent = outputSheet ? 'Refresh output worksheet' : 'Load to worksheet';
  };
  const execute = async (linked: boolean) => {
    if (runButton.disabled) return;
    const active = query;
    const bookId = workbook().getId();
    const request = new AbortController();
    activeQueryRequest = request;
    runButton.disabled = loadButton.disabled = true;
    try {
      const source = active.language === 'm' && active.excelMember ? [[null]] : rangeValues(active.sheetId, active.range);
      const isM = active.language === 'm';
      let result: QueryOutput;
      if (isM) {
        const { evaluatePowerQuery } = await import('./power-query');
        if (workbook().getId() !== bookId) throw new Error('The active workbook changed during the query.');
        const member = active.excelMember;
        const section = member ? { active: member.name, members: new Map(queries.flatMap(query =>
          query.language === 'm' && query.excelMember?.group === member.group
            ? [[query.excelMember.name, query.source] as const] : [])) } : undefined;
        const files = new Map([...localQueryFiles].map(([name, file]) => [name, file.bytes]));
        const date1904 = workbook().getWorkbook().getDateSystem() === DateSystem.Date1904;
        result = await evaluatePowerQuery(active.source, source, active.hasHeader, namedQuerySources(), section, files, { signal: request.signal, date1904 });
      } else {
        result = { rows: runQuery(source, active) };
      }
      const { rows, numberFormat } = result;
      if (request.signal.aborted || !runButton.isConnected) return;
      if (workbook().getId() !== bookId) throw new Error('The active workbook changed during the query.');
      if (!linked) {
        addOutput('Query', rows, { hasHeader: isM || active.hasHeader, numberFormat });
        toast('Query results copied to a new worksheet.');
      } else if (load && outputSheet) {
        const injector = univer.__getInjector();
        refreshQueryOutput(univerAPI, outputSheet, load, active.id, rows, {
          tables: injector.get(WorkbookTableService), interceptors: injector.get(SheetInterceptorService),
        }, numberFormat);
        markDirty();
        toast('Query output refreshed.');
      } else {
        const created = addOutput('Query', rows, { hasHeader: isM || active.hasHeader, linkedQueryId: active.id, numberFormat });
        setOutput({ sheetId: created.getSheetId(), row: 0, column: 0 });
        toast('Query output loaded to a worksheet.');
      }
    } catch (reason) {
      if (!request.signal.aborted) throw reason;
    } finally {
      if (activeQueryRequest === request) activeQueryRequest = undefined;
      runButton.disabled = loadButton.disabled = false;
    }
  };
  action('#query-run', () => execute(false));
  action('#query-load', () => execute(true));
  if (active.language === 'm') action('#query-local-files', editLocalQueryFiles);
  action('#query-unlink', () => {
    activeQueryRequest?.abort();
    setOutput(undefined);
  });
  action('#query-edit', () => {
    if (query.language === 'm') editMQuery(query);
    else editStepQuery(query);
  });
  action('#query-remove', () => {
    current.queries = (current.queries ?? []).filter(entry => entry.id !== query.id);
    markDirty();
    showQueries();
  });
}

function editStepQuery(query: StepQuery) {
  modal('Query steps', `
    <p>Steps run from top to bottom against the current source values.</p>
    <label>Name<input id="query-title" value="${escape(query.title)}" maxlength="100"></label>
    <label class="checkbox-label"><input type="checkbox" id="query-header"> First row is a header</label>
    <div id="query-step-list"></div>
    <button id="query-add" class="quiet full">Add step</button>
    <button id="query-save" class="primary full">Save query</button>
  `);
  const steps = [...query.steps];
  $<HTMLInputElement>('#query-header').checked = query.hasHeader;
  const list = $('#query-step-list');
  function renderSteps() {
    list.innerHTML = steps.map((step, index) => `
      <div class="query-step">
        <label>Step ${index + 1}<select data-step="${index}">${Object.entries(transforms).map(([key, title]) =>
          `<option value="${key}"${key === step ? ' selected' : ''}>${title}</option>`
        ).join('')}</select></label>
        <button data-remove="${index}" class="quiet" aria-label="Remove step ${index + 1}"${steps.length === 1 ? ' disabled' : ''}>×</button>
      </div>
    `).join('');
    for (const select of list.querySelectorAll<HTMLSelectElement>('select')) {
      select.addEventListener('change', () => {
        if (isTransform(select.value)) steps[Number(select.dataset.step)] = select.value;
      });
    }
    for (const button of list.querySelectorAll<HTMLButtonElement>('button')) {
      button.addEventListener('click', () => {
        steps.splice(Number(button.dataset.remove), 1);
        renderSteps();
      });
    }
  }
  renderSteps();
  action('#query-add', () => {
    steps.push('trim');
    renderSteps();
    list.querySelectorAll('select')[steps.length - 1].focus();
  });
  action('#query-save', () => {
    const updated: StepQuery = {
      ...query,
      title: $<HTMLInputElement>('#query-title').value.trim() || 'Data cleanup',
      hasHeader: $<HTMLInputElement>('#query-header').checked,
      steps,
    };
    saveQuery(updated);
  });
}

function storeQuery(updated: QuerySpec) {
  const queries = current.queries ?? [];
  current.queries = queries.some(entry => entry.id === updated.id)
    ? queries.map(entry => entry.id === updated.id ? updated : entry)
    : [...queries, updated];
  markDirty();
}

function saveQuery(updated: QuerySpec) {
  const existing = current.queries?.find(query => query.id === updated.id);
  storeQuery(existing ? { ...updated, load: existing.load } : updated);
  dialog.close();
  showQueries(updated.id);
}

function namedQuerySources(): ReadonlyMap<string, WorkbookQuerySource> {
  const book = workbook();
  const sources = new Map<string, WorkbookQuerySource>();
  for (const name of book.getDefinedNames()) {
    if (!name.isWorkbookScope() && name.getLocalSheetId()) continue;
    const reference = name.getFormulaOrRefString();
    if (!isReferenceStringWithEffectiveColumn(reference)) continue;
    const parsed = deserializeRangeWithSheet(reference);
    if (parsed.unitId && parsed.unitId !== book.getId()) continue;
    const sheet = book.getSheetByName(parsed.sheetName);
    if (!sheet) continue;
    const id = sheet.getSheetId();
    sources.set(name.getName(), { load: () => typedRangeValues(id, parsed.range), hasHeader: false });
  }
  const workbookTables = univer.__getInjector().get(WorkbookTableService).tables(book.getId());
  for (const table of workbookTables) {
    const data = { ...table.range, startRow: table.range.startRow + (table.showHeader ? 1 : 0),
      endRow: table.range.endRow - (table.showTotals ? 1 : 0) };
    sources.set(table.name, { hasHeader: true, load: () => [table.columns.map(column => column.name),
      ...(data.startRow <= data.endRow ? typedRangeValues(table.sheetId, data) : [])] });
  }
  return sources;
}

function editLocalQueryFiles() {
  const bookId = workbook().getId();
  const signal = modal('Local query files', `
    <p>Attach a file for <code>File.Contents</code>. Use the exact path in the M expression, or leave the path blank to use the file name. Attachments are available while this workbook is open.</p>
    <div id="query-local-file-list"></div>
    <form id="query-local-file-form">
      <label>M source path<input name="source" placeholder="sales.csv" spellcheck="false"></label>
      <label>Local file<input name="file" type="file" required></label>
      <button class="primary full" type="submit">Attach file</button>
      <p class="compatibility-note" role="alert" hidden></p>
    </form>
  `);
  const list = $('#query-local-file-list');
  const form = $<HTMLFormElement>('#query-local-file-form');
  const feedback = form.querySelector('[role="alert"]')! as HTMLElement;
  const submit = form.querySelector('button')!;
  const render = () => {
    const entries = [...localQueryFiles];
    list.innerHTML = entries.map(([path, file], index) => `<div class="pivot-actions">
      <span><code>${escape(path)}</code>${path === file.name ? '' : ` · ${escape(file.name)}`}</span>
      <button type="button" class="quiet" data-detach="${index}" aria-label="Detach ${escape(path)}">Detach</button>
    </div>`).join('');
    list.querySelectorAll('button').forEach((button, index) => {
      button.addEventListener('click', () => {
        localQueryFiles.delete(entries[index][0]);
        render();
      });
    });
  };
  render();
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (submit.disabled) return;
    feedback.hidden = true;
    const input = form.elements.namedItem('file') as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    const path = (form.elements.namedItem('source') as HTMLInputElement).value || file.name;
    submit.disabled = true;
    try {
      const attached = [...localQueryFiles].reduce((total, [name, data]) => total + (name === path ? 0 : data.bytes.byteLength), 0);
      if (file.size + attached > maxQueryFileBytes) throw new Error('Local query files may use up to 32 MiB per open workbook.');
      const bytes = new Uint8Array(await file.arrayBuffer());
      if (signal.aborted || workbook().getId() !== bookId) return;
      localQueryFiles.set(path, { name: file.name, bytes });
      form.reset();
      render();
    } catch (reason) {
      if (!signal.aborted) {
        feedback.textContent = reason instanceof Error ? reason.message : String(reason);
        feedback.hidden = false;
      }
    } finally {
      submit.disabled = false;
    }
  });
}

function editMQuery(query: PowerQuery) {
  modal('Power Query editor', `
    <p><code>Source</code> reads the selected range. <code>Excel.CurrentWorkbook()</code> reads workbook tables and named ranges. Use <code>Table.PromoteHeaders</code> to use a named range’s first row as column names.</p>
    <label>Name<input id="query-title" value="${escape(query.title)}" maxlength="100"></label>
    <label class="checkbox-label"><input type="checkbox" id="query-header"> First row of Source is a header</label>
    <label>M code<textarea id="m-query-source" rows="12" maxlength="65536" spellcheck="false">${escape(query.source)}</textarea></label>
    <p class="fineprint">Read attached files with <code>File.Contents</code>. Use <code>Csv.Document</code>, <code>Excel.Workbook</code>, or <code>Json.Document</code> for the corresponding file format. Read HTTP or HTTPS sources with <code>Web.Contents</code>.</p>
    <button id="query-save" class="primary full">Save query</button>
  `);
  $<HTMLInputElement>('#query-header').checked = query.hasHeader;
  action('#query-save', () => {
    const source = $<HTMLTextAreaElement>('#m-query-source').value;
    if (!source.trim()) throw new Error('Enter a Power Query expression.');
    saveQuery({
      ...query,
      title: $<HTMLInputElement>('#query-title').value.trim() || 'Power Query',
      hasHeader: $<HTMLInputElement>('#query-header').checked,
      source,
    });
  });
}

action('#transform', () => showQueries());
action('#automate', () => {
  const sample = [{ sheet: workbook().getActiveSheet().getSheetName(), range: 'A1', action: 'bold' }];
  modal('Repeat the useful parts', `<p>Run declarative workbook steps. Supported actions: <code>set</code>, <code>bold</code>, <code>currency</code>, and <code>percent</code>. Use VBA to write and run a Visual Basic macro.</p><label>Automation steps<textarea id="automation-code" spellcheck="false" rows="10">${escape(JSON.stringify(sample, null, 2))}</textarea></label><p class="fineprint">For set, add a values array, for example: [["Revenue", 250]]. All steps are checked before execution. Each step is undoable from the editor.</p><button id="automation-run" class="primary full">Run steps</button>`);
  action('#automation-run', () => {
    const steps = parseAutomation($<HTMLTextAreaElement>('#automation-code').value);
    const prepared = steps.map(step => {
      const sheet = workbook().getSheets().find(s => s.getSheetName() === step.sheet); if (!sheet) throw new Error(`Sheet not found: ${step.sheet}`);
      const range = sheet.getRange(step.range); const bounds = range.getRange();
      if (step.action === 'set' && (step.values.length !== bounds.endRow - bounds.startRow + 1 || step.values[0].length !== bounds.endColumn - bounds.startColumn + 1)) throw new Error(`Values do not match ${step.range}.`);
      return { step, range };
    });
    for (const { step, range } of prepared) {
      if (step.action === 'set') range.setValues(step.values);
      else if (step.action === 'bold') range.setFontWeight('bold');
      else range.setNumberFormat(step.action === 'currency' ? '"$"#,##0.00' : '0.00%');
    }
    dialog.close(); toast(`Ran ${steps.length} automation step(s).`);
  });
});
function showMacros(activeId?: string) {
  const macros = current.macros ?? [];
  const active = macros.find(macro => macro.id === activeId) ?? macros[0];
  openPanel('VBA macros', `
    <button id="macro-new" class="primary full">＋ New VBA macro</button>
    <button id="macro-import" class="quiet full">Open .bas module</button>
    <input id="macro-file" type="file" accept=".bas,text/plain" hidden>
    ${active ? `
      <label>Saved macro<select id="macro-saved">
        ${macros.map(macro => `<option value="${escape(macro.id)}"${macro.id === active.id ? ' selected' : ''}>${escape(macro.title)}</option>`).join('')}
      </select></label>
      <p>Run <code>${escape(active.procedure)}</code> on the active worksheet.</p>
      <button id="macro-run" class="primary full">Run macro</button>
      <div class="pivot-actions">
        <button id="macro-edit" class="quiet">Edit source</button>
        <button id="macro-download" class="quiet">Download .bas</button>
        <button id="macro-remove" class="quiet">Remove</button>
      </div>
    ` : '<p>Write a VBA procedure or paste source from an Excel module.</p>'}
    ${current.vba ? '<button id="macro-project" class="quiet full">Browse embedded VBA</button>' : ''}
  `);
  action('#macro-new', () => editMacro({
    id: uid(), title: 'New macro', procedure: 'AddTotal',
    source: 'Sub AddTotal()\n    Range("G4").Value = "January total"\n    Range("G5").Formula = "=SUM(B5:B7)"\nEnd Sub',
  }));
  const input = $<HTMLInputElement>('#macro-file');
  action('#macro-import', () => input.click());
  input.addEventListener('change', async () => {
    const file = input.files?.[0];
    input.value = '';
    if (!file) return;
    try {
      const id = workbook().getId();
      if (file.size > 262_148) throw new Error('VBA source must be at most 65,536 characters.');
      const bytes = new Uint8Array(await file.arrayBuffer());
      const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
        : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
      let source: string;
      try { source = new TextDecoder(encoding, { fatal: true }).decode(bytes); }
      catch (reason) {
        if (encoding !== 'utf-8') throw reason;
        source = new TextDecoder('windows-1252').decode(bytes);
      }
      if (id !== workbook().getId()) throw new Error('The active workbook changed while opening the VBA module.');
      if (source.length > 65_536) throw new Error('VBA source must be at most 65,536 characters.');
      const procedure = /^\s*(?:(?:Public|Private)\s+)?Sub\s+([a-z_][a-z\d_]*)\s*\(/im.exec(source)?.[1] ?? '';
      editMacro({ id: uid(), title: file.name.replace(/\.bas$/i, ''), procedure, source });
    } catch (reason) {
      error(reason);
    }
  });
  const project = current.vba;
  if (project) action('#macro-project', async () => {
    const button = $<HTMLButtonElement>('#macro-project');
    button.disabled = true;
    try {
      const { readEmbeddedModules } = await import('./vba/project');
      if (button.isConnected) showEmbeddedModules(readEmbeddedModules(project));
    } finally {
      button.disabled = false;
    }
  });
  if (!active) return;
  const saved = $<HTMLSelectElement>('#macro-saved');
  saved.addEventListener('change', () => showMacros(saved.value));
  action('#macro-edit', () => editMacro(active));
  action('#macro-download', () => {
    downloadVbaSource(active.title, active.source, 'bas');
  });
  action('#macro-remove', () => {
    current.macros = macros.filter(macro => macro.id !== active.id);
    markDirty();
    showMacros();
  });
  action('#macro-run', async () => { await runMacro($('#macro-run'), active.source, active.procedure); });
}

function downloadVbaSource(name: string, source: string, extension: 'bas' | 'txt') {
  const safeName = name.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
  download(source.replace(/\r\n|[\r\n]/g, '\r\n'), `${safeName}.${extension}`, 'text/plain;charset=utf-8');
}

async function runMacro(button: HTMLButtonElement, source: MacroSource, procedure: string) {
  const book = workbook();
  const sheet = book.getActiveSheet();
  button.disabled = true;
  try {
    const { runWorksheetMacro } = await import('./vba/apply');
    if (!button.isConnected) return;
    const activeBook = workbook();
    if (activeBook.getId() !== book.getId() || activeBook.getActiveSheet().getSheetId() !== sheet.getSheetId()) {
      throw new Error('The active worksheet changed before the macro ran.');
    }
    const count = runWorksheetMacro(univerAPI, sheet, source, procedure);
    toast(count ? `Macro updated ${count} cell(s) on ${sheet.getSheetName()}.` : 'Macro finished without worksheet changes.');
    return count;
  } finally {
    button.disabled = false;
  }
}

function showEmbeddedModules(modules: EmbeddedModule[]) {
  modal('Embedded VBA', modules.length ? `
    <label>Module<select id="embedded-module">
      ${modules.map((module, index) => `<option value="${index}">${escape(module.name)}${module.kind === 'object' ? ' · object module' : ''}</option>`).join('')}
    </select></label>
    <div id="embedded-source-detail"></div>
  ` : '<p>This workbook has no VBA modules.</p>');
  if (!modules.length) return;
  const selected = $<HTMLSelectElement>('#embedded-module');
  const detail = $('#embedded-source-detail');
  const renderSource = () => {
    const module = modules[Number(selected.value)];
    let source: string;
    try {
      source = module.readSource();
    } catch (reason) {
      detail.textContent = reason instanceof Error ? reason.message : String(reason);
      return;
    }

    let procedures: string[] = [];
    let status: string;
    if (module.kind === 'object') {
      status = 'Object module source is available for inspection. Workbook and worksheet events require Excel.';
    } else if (source.length > 65_536) {
      status = 'This module exceeds the 65,536-character limit for running VBA in Clearcell.';
    } else {
      try {
        procedures = [...parseVba(source).procedures].filter(([, procedure]) =>
          procedure.kind === 'sub' && procedure.parameters.every(parameter => parameter.optional))
          .map(([name]) => name);
        status = procedures.length ? `Runs against the active worksheet (${workbook().getActiveSheet().getSheetName()}). Use Undo to revert the cell changes.`
          : 'Choose an entry Sub in another module to call these procedures with arguments.';
      } catch (reason) {
        status = reason instanceof Error ? reason.message : String(reason);
      }
    }
    detail.innerHTML = `
      <label>VBA source<textarea id="embedded-source" rows="10" spellcheck="false" readonly></textarea></label>
      <p class="fineprint">${escape(status)}</p>
      ${procedures.length ? `<label>Sub to run<select id="embedded-procedure">
        ${procedures.map(name => `<option>${escape(name)}</option>`).join('')}
      </select></label>` : ''}
      <div class="pivot-actions">
        ${procedures.length ? '<button id="embedded-run" class="primary">Run macro</button>' : ''}
        ${module.kind === 'standard' && source.length <= 65_536 ? '<button id="embedded-copy" class="quiet">Copy to VBA editor</button>' : ''}
        <button id="embedded-download" class="quiet">${module.kind === 'standard' ? 'Download .bas' : 'Download source'}</button>
      </div>
      <p id="embedded-run-error" class="compatibility-note" role="alert" hidden></p>`;
    $<HTMLTextAreaElement>('#embedded-source').value = source;
    action('#embedded-download', () => downloadVbaSource(module.name, source, module.kind === 'standard' ? 'bas' : 'txt'));
    if (module.kind === 'standard' && source.length <= 65_536) action('#embedded-copy', () => {
      const procedure = procedures.length ? $<HTMLSelectElement>('#embedded-procedure').value : '';
      dialog.close();
      editMacro({ id: uid(), title: module.name, procedure, source });
    });
    if (procedures.length) action('#embedded-run', async () => {
      const status = $('#embedded-run-error');
      status.hidden = true;
      try {
        const project = {
          entry: module.name,
          modules: modules.filter(item => item.kind === 'standard')
            .map(item => item === module ? { name: item.name, readSource: () => source } : item),
        };
        const count = await runMacro($('#embedded-run'), project, $<HTMLSelectElement>('#embedded-procedure').value);
        if (count !== undefined && status.isConnected) dialog.close();
      } catch (reason) {
        status.textContent = reason instanceof Error ? reason.message : String(reason);
        status.hidden = false;
      }
    });
  };
  selected.addEventListener('change', renderSource);
  renderSource();
}

function editMacro(macro: Macro) {
  modal('VBA editor', `
    <label>Name<input id="macro-title" value="${escape(macro.title)}" maxlength="100"></label>
    <label>Sub to run<input id="macro-procedure" value="${escape(macro.procedure)}" maxlength="120"></label>
    <label>VBA source<textarea id="macro-source" rows="12" maxlength="65536" spellcheck="false">${escape(macro.source)}</textarea></label>
    <p class="fineprint">Supports worksheet reads and writes, typed variables, conditions, loops, and calls to Subs and Functions with scalar arguments. Runs against the active worksheet. Use Undo to revert the applied cell changes.</p>
    <button id="macro-save" class="primary full">Save macro</button>
  `);
  action('#macro-save', () => {
    const source = $<HTMLTextAreaElement>('#macro-source').value;
    const procedure = $<HTMLInputElement>('#macro-procedure').value.trim();
    if (!isProcedureName(procedure)) throw new Error('Enter a valid Sub name.');
    const entry = parseVba(source).procedures.get(procedure.toLowerCase());
    if (!entry || entry.kind !== 'sub') throw new Error(`Sub "${procedure}" was not found.`);
    if (entry.parameters.some(parameter => !parameter.optional)) {
      throw new Error('Choose a Sub that can run without supplying arguments.');
    }
    const updated = { ...macro, source, procedure, title: $<HTMLInputElement>('#macro-title').value.trim() || procedure };
    const macros = current.macros ?? [];
    current.macros = macros.some(item => item.id === macro.id)
      ? macros.map(item => item.id === macro.id ? updated : item)
      : [...macros, updated];
    markDirty();
    dialog.close();
    showMacros(updated.id);
  });
}

action('#macros', () => showMacros());
async function openWhatIf() {
  const unit = workbook().getId();
  const { showWhatIf } = await import('./what-if/ui');
  if (workbook().getId() !== unit) return;
  showWhatIf({
    api: univerAPI, workbook, refresh: async () => { await liveTables?.refresh(); }, revision: () => version,
    solver: async () => {
      const { showSolver } = await import('./what-if/solver/ui');
      if (workbook().getId() !== unit) return;
      showSolver({ api: univerAPI, workbook, revision: () => version, $, action, modal, dialog, toast, escape, changed: markDirty, output: addOutput });
    },
    scenarios: async () => {
      const { showScenarios } = await import('./what-if/scenario-ui');
      if (workbook().getId() !== unit) return;
      showScenarios({
        api: univerAPI, workbook, revision: () => version, $, action, panel: openPanel, modal, dialog, toast, escape,
        changed: markDirty, output: addOutput,
        pivotOutput: rows => {
          const layout = { rowField: 0, columnField: 1, valueField: 2, aggregate: 'sum', totals: false } as const;
          const output = buildPivot(rows, layout);
          const source = addOutput('Scenario results', rows);
          const result = addOutput('Scenario PivotTable', output);
          const pivot: PivotSpec = {
            ...layout, id: uid(), title: result.getSheetName(), sheetId: source.getSheetId(),
            range: { startRow: 0, endRow: rows.length - 1, startColumn: 0, endColumn: 2 },
            destination: { sheetId: result.getSheetId(), range: { startRow: 0, endRow: output.length - 1, startColumn: 0, endColumn: output[0].length - 1 } },
          };
          current.pivots = [...(current.pivots ?? []), pivot];
          markDirty();
          showPivots(pivot.id);
        },
        back: () => { void openWhatIf().catch(error); },
        savedWorkbooks: async () => (await listDocuments()).map(item => item.workbook),
      });
    },
    $, action, panel: openPanel, modal, dialog, toast, escape,
  });
}

action('#what-if', openWhatIf);

function editValidationMessages() {
  const cell = workbook().getActiveCell();
  const validation = cell?.getDataValidation();
  if (!validation) { toast('Select a cell with a validation rule first.'); return; }
  const rule = validation.rule;
  const styles = [
    [DataValidationErrorStyle.STOP, 'Stop'],
    [DataValidationErrorStyle.WARNING, 'Warning'],
    [DataValidationErrorStyle.INFO, 'Information'],
  ] as const;
  modal('Validation messages', `
    <form id="validation-message-form">
      <p class="fineprint">Edits apply to every cell covered by this rule.</p>
      <label class="checkbox-label"><input name="showPrompt" type="checkbox" ${rule.showInputMessage ? 'checked' : ''}> Show an input message</label>
      <label>Input title<input name="promptTitle" maxlength="32" value="${escape(rule.promptTitle ?? '')}"></label>
      <label>Input message<textarea name="prompt" maxlength="255" rows="2">${escape(rule.prompt ?? '')}</textarea></label>
      <label class="checkbox-label"><input name="showAlert" type="checkbox" ${rule.showErrorMessage ? 'checked' : ''}> Show an alert for invalid entries</label>
      <label>Alert style<select name="style">${styles.map(([value, label]) => `<option value="${value}" ${value === (rule.errorStyle ?? DataValidationErrorStyle.WARNING) ? 'selected' : ''}>${label}</option>`).join('')}</select></label>
      <label>Alert title<input name="errorTitle" maxlength="32" value="${escape(rule.errorTitle ?? '')}"></label>
      <label>Alert message<textarea name="error" maxlength="225" rows="2">${escape(rule.error ?? '')}</textarea></label>
      <div class="dialog-actions"><button class="primary" type="submit">Save messages</button></div>
    </form>
  `);
  $<HTMLFormElement>('#validation-message-form').addEventListener('submit', event => {
    event.preventDefault();
    const form = new FormData(event.currentTarget as HTMLFormElement);
    try {
      validation.setOptions({
        showInputMessage: form.has('showPrompt'), promptTitle: String(form.get('promptTitle')), prompt: String(form.get('prompt')),
        showErrorMessage: form.has('showAlert'), errorStyle: Number(form.get('style')),
        errorTitle: String(form.get('errorTitle')), error: String(form.get('error')),
      });
      dialog.close();
      toast('Validation messages saved.');
    } catch (reason) { error(reason); }
  });
}

action('#help', () => {
  modal('Room for every idea.', `<p>Clearcell is an independent spreadsheet application built on Univer. It is an early implementation, not a complete Microsoft Excel replacement.</p><div class="guide-grid"><section><h3>Make a workbook</h3><p>Double-click a cell to edit, or select it and type. Start a formula with =. Use the ribbon for formatting, filters, sorting, conditional formats, and validation. Use Data → Validation messages to edit an existing rule’s input prompt and alert. Right-click sheet tabs or row and column headers for more actions.</p></section><section><h3>Keep your work</h3><p>Changes autosave in this installation. Workbooks lists earlier files. Browser storage can be cleared, so download a .clearcell backup for durable portability.</p></section></div><h3>Compatibility</h3><p>Charts support column, line, and pie views. Pivot tables group a source selection by row and column fields, summarize values with functions including sum, count numbers, product, and variance, and can copy results to a worksheet. Data queries run saved transformation steps and copy the current results to a new sheet. Automation supports explicit workbook actions.</p><p>Still open: writing edited source back into Excel VBA projects, broader VBA language and Excel object model support, Excel add-ins, advanced M functions and connectors, importing and exporting Excel Power Pivot models, full DAX coverage, external data connections, advanced Excel PivotTable layouts and slicers, full Solver report and method parity, complete Excel file fidelity, collaboration, and comprehensive function parity certification.</p>${current.warnings.map(w => `<p class="compatibility-note">${escape(w)}</p>`).join('')}<p class="fineprint">${exportNotice}</p><button id="download-source" class="quiet">Download original imported file</button>`);
  action('#download-source', async () => { const source = encryptedSource ?? await getSource(current.workbook.id); if (!source) throw new Error('This workbook has no original imported file.'); download(source, source.name, source.type); });
});
window.addEventListener('beforeunload', event => { if (dirty) { event.preventDefault(); event.returnValue = ''; } });
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') void flush().catch(error); });
document.addEventListener('keydown', event => {
  if (!event.metaKey && !event.ctrlKey) return;
  const key = event.key.toLowerCase();
  if (key !== 's' && key !== 'p') return;
  event.preventDefault();
  if (!dialog.open) $(key === 's' ? '#download' : '#print').click();
});

async function start() {
  let initial: Document | undefined;
  try { initial = await loadLast(); } catch { toast('Device storage is unavailable. Download your workbook to keep changes.'); }
  await openDocument(initial ?? documentFor(demoWorkbook()));
  univer.__getInjector().get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    handler(cell, _context, next) {
      return next(cell && cellNote(cell) ? { ...cell, markers: { ...cell.markers,
        tr: cell.markers?.tr ?? { color: '#bb331f', size: 7 } } } : cell);
    },
  });
  univerAPI.addEvent(univerAPI.Event.BeforeCommandExecute, event => {
    if (loading || !current) return;
    const options = event.options as { clearcellDataTableRefresh?: boolean } | undefined;
    const reason = protectionReason(workbook(), event, options?.clearcellDataTableRefresh === true);
    if (reason) {
      event.cancel = true;
      toast(reason);
    }
  });
  univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, ({ workbook: active, activeSheet }) => {
    if (loading || active.getId() !== current.workbook.id) return;
    const id = activeSheet.getSheetId();
    if (current.workbook.sheets[id]?.custom?.[chartSheetKey] === true) renderCharts(id);
    else if (panel.dataset.chartTab) closePanel();
  });
  univerAPI.createMenu({
    id: 'clearcell.validation.messages', title: 'Validation messages', action: editValidationMessages,
  }).appendTo('ribbon.data.rules');
}
void start().catch(error);
