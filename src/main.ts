import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { CommandType } from '@univerjs/core';
import { CalculationMode } from '@univerjs/sheets-formula';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import CoreEn from '@univerjs/preset-sheets-core/locales/en-US';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import FilterEn from '@univerjs/preset-sheets-filter/locales/en-US';
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort';
import SortEn from '@univerjs/preset-sheets-sort/locales/en-US';
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation';
import ValidationEn from '@univerjs/preset-sheets-data-validation/locales/en-US';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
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
import { Chart, registerables } from 'chart.js';
import { blankWorkbook, demoWorkbook, documentFor, parseDocument, uid, type Document } from './model';
import { getSource, listDocuments, loadLast, saveDocument, saveSource } from './storage';
import { exportCsv, exportNotice, exportXlsx, importCsv, importXlsx } from './exchange';
import { exportSnapshot } from './export-snapshot';
import { parseAutomation, pivot, transform, type Aggregate, type Transform } from './analytics';
import './style.css';

Chart.register(...registerables);
const app = document.querySelector<HTMLDivElement>('#app')!;
app.innerHTML = `
  <header class="topbar">
    <a class="brand" href="#" aria-label="Clearcell home"><span class="brand-icon">▦</span><span>clearcell<span class="preview">PREVIEW</span></span></a>
    <span class="divider"></span><div class="document-heading"><input id="document-name" aria-label="Workbook name" value="Loading workbook…"><div id="save-state" role="status">Opening your workspace</div></div>
    <div class="top-actions"><button id="library" class="quiet">Workbooks</button><button id="open" class="quiet">Open file</button><button id="download" class="primary">↓ Download <span class="desktop-label">workbook</span></button></div>
  </header>
  <nav class="workspace-tools" aria-label="Workbook tools">
    <div class="tool-group"><button id="new">＋ New</button><button id="sample">Sample</button><span class="divider"></span><button id="chart">▥ Chart</button><button id="pivot">▦ Summarize</button><button id="transform">⇄ Transform</button><button id="automate">⌘ Automate</button></div>
    <div class="tool-group"><span class="local-badge"><span></span>Local workspace</span><button id="help" aria-label="Help and compatibility">ⓘ Guide</button></div>
  </nav>
  <div id="notice" class="notice" hidden></div>
  <main class="workspace"><div id="editor" aria-label="Spreadsheet editor"></div><aside id="panel" hidden aria-label="Workbook panel"></aside></main>
  <input type="file" id="file" accept=".clearcell,.json,.xlsx,.csv,.tsv" hidden>
  <dialog id="dialog"><form method="dialog"><button class="dialog-close" aria-label="Close dialog">×</button></form><div id="dialog-content"></div></dialog>
  <div id="toast" role="status" hidden></div>
`;
const $ = <T extends HTMLElement = HTMLElement>(selector: string) => document.querySelector<T>(selector)!;
const nameInput = $<HTMLInputElement>('#document-name');
const panel = $('#panel');
const dialog = $<HTMLDialogElement>('#dialog');
const content = $('#dialog-content');
let current: Document;
let dirty = false;
let timer: ReturnType<typeof setTimeout> | undefined;
let saveQueue: Promise<void> = Promise.resolve();
let version = 0;
let subscription: { dispose(): void } | undefined;
let chartInstances: Chart[] = [];
let loading = false;
let toastTimer: ReturnType<typeof setTimeout>;

const { univerAPI } = createUniver({
  locale: LocaleType.EN_US,
  locales: { [LocaleType.EN_US]: mergeLocales(CoreEn, FilterEn, SortEn, ValidationEn, ConditionalEn, FindEn, LinkEn, DrawingEn) },
  presets: [UniverSheetsCorePreset({ container: 'editor', formula: { initialFormulaComputing: CalculationMode.FORCED } }), UniverSheetsFilterPreset(), UniverSheetsSortPreset(), UniverSheetsDataValidationPreset(), UniverSheetsConditionalFormattingPreset(), UniverSheetsFindReplacePreset(), UniverSheetsHyperLinkPreset(), UniverSheetsDrawingPreset()],
});
const workbook = () => { const book = univerAPI.getActiveWorkbook(); if (!book) throw new Error('No workbook is open.'); return book; };
function escape(value: unknown) { return String(value).replace(/[&<>"']/g, ch => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' })[ch]!); }
function toast(message: string) { $('#toast').textContent = message; $('#toast').hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => $('#toast').hidden = true, 6500); }
function error(reason: unknown) { toast(reason instanceof Error ? reason.message : String(reason)); }
function action(id: string, fn: () => void | Promise<void>) { $(id).addEventListener('click', () => { Promise.resolve().then(fn).catch(error); }); }
function modal(title: string, body: string) { content.innerHTML = `<div class="eyebrow">CLEARCELL WORKSPACE</div><h1>${title}</h1>${body}`; dialog.showModal(); }
function snapshot(): Document {
  const data = workbook().save();
  return structuredClone({ ...current, workbook: data, charts: current.charts.filter(chart => data.sheets[chart.sheetId]), updatedAt: new Date().toISOString() });
}

function markDirty() {
  if (loading) return;
  dirty = true; version++; $('#save-state').textContent = 'Saving on this device…';
  clearTimeout(timer); timer = setTimeout(() => { void flush().catch(error); }, 600);
}
async function flush() {
  clearTimeout(timer);
  if (!current || !dirty) { await saveQueue; return; }
  const data = snapshot(); const revision = version;
  const task = saveQueue.catch(() => {}).then(() => saveDocument(data));
  saveQueue = task;
  try {
    await task;
    if (revision === version && current.workbook.id === data.workbook.id) { dirty = false; current = data; $('#save-state').textContent = 'Saved on this device'; }
  } catch (reason) { $('#save-state').textContent = 'Not saved · Download a backup'; throw reason; }
}
async function openDocument(document: Document) {
  await flush();
  const old = univerAPI.getActiveWorkbook();
  if (old?.getId() === document.workbook.id) { closePanel(); return; }
  loading = true;
  let book;
  try { book = univerAPI.createWorkbook(document.workbook); }
  catch (reason) { loading = false; throw reason; }
  subscription?.dispose();
  if (old) univerAPI.disposeUnit(old.getId());
  current = document; version++; dirty = false;
  nameInput.value = document.workbook.name;
  $('#notice').hidden = !document.warnings.length;
  $('#notice').textContent = document.warnings.length ? 'Imported with compatibility limits. Open Guide to review them; your original file is retained.' : '';
  subscription = book.onCommandExecuted(command => { if (command.type === CommandType.MUTATION) markDirty(); });
  loading = false; closePanel(); markDirty(); await flush();
}
function download(data: BlobPart, filename: string, mime = 'application/octet-stream') {
  const blob = new Blob([data], { type: mime }); const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(url), 30000);
}
function filename(extension: string) { return `${workbook().getName().replace(/[<>:"/\\|?*]/g, '_')}.${extension}`; }
function closePanel() { chartInstances.forEach(chart => chart.destroy()); chartInstances = []; panel.hidden = true; panel.innerHTML = ''; }
function openPanel(title: string, body: string) {
  closePanel(); panel.hidden = false;
  panel.innerHTML = `<div class="panel-heading"><div><div class="eyebrow">YOUR WORKBOOK</div><h2>${title}</h2></div><button id="close-panel" aria-label="Close panel">×</button></div>${body}`;
  action('#close-panel', closePanel);
}
function selected() {
  const range = workbook().getActiveRange();
  if (!range) throw new Error('Select a range in the worksheet first.');
  return { range, values: range.getValues().map(row => row.map(value => value ?? null)), sheetId: workbook().getActiveSheet().getSheetId() };
}
function addOutput(name: string, rows: (string | number | boolean | null)[][]) {
  if (!rows.length || !rows[0].length) throw new Error('No output rows.');
  const book = workbook(); const sheet = book.insertSheet(`${name} ${book.getSheets().length + 1}`);
  const width = rows.reduce((width, row) => Math.max(width, row.length), 0);
  sheet.getRange(0, 0, rows.length, width).setValues(rows.map(row => Array.from({ length: width }, (_, c) => ({ v: row[c] ?? '', t: typeof row[c] === 'number' ? 2 : typeof row[c] === 'boolean' ? 3 : 1 }))));
  sheet.getRange(0, 0, 1, width).setFontWeight('bold');
  sheet.setColumnWidths(0, width, 180);
  markDirty();
}

action('#new', async () => { await openDocument(documentFor(blankWorkbook())); toast('New workbook created. Your previous workbook is in Workbooks.'); });
action('#sample', async () => { await openDocument(documentFor(demoWorkbook())); toast('Sample workbook created.'); });
action('.brand', async () => { $('#library').click(); });
action('#open', () => $<HTMLInputElement>('#file').click());
nameInput.addEventListener('change', () => { const name = nameInput.value.trim() || 'Untitled workbook'; nameInput.value = name; workbook().setName(name); markDirty(); });
nameInput.addEventListener('keydown', e => { if (e.key === 'Enter') nameInput.blur(); });
$<HTMLInputElement>('#file').addEventListener('change', async event => {
  const input = event.target as HTMLInputElement; const file = input.files?.[0]; input.value = ''; if (!file) return;
  try {
    toast(`Opening ${file.name}…`);
    const result = /\.xlsx$/i.test(file.name) ? await importXlsx(await file.arrayBuffer(), file.name) : /\.(csv|tsv)$/i.test(file.name) ? importCsv(await file.text(), file.name) : parseDocument(await file.text());
    if (!result.ok) throw new Error(result.error);
    result.value.workbook.id = uid();
    await saveSource(result.value.workbook.id, file);
    await openDocument(result.value);
    toast(`Opened ${file.name}${result.value.warnings.length ? ' with compatibility limits' : ''}.`);
  } catch (reason) { error(reason); }
});

action('#download', () => {
  modal('Take your work with you.', `<p>Choose a format. A Clearcell workbook preserves the complete editor snapshot and your charts.</p><div class="format-options"><button id="save-native"><strong>Clearcell workbook</strong><span>.clearcell · complete app data</span></button><button id="save-xlsx"><strong>Excel workbook</strong><span>.xlsx · partial compatibility</span></button><button id="save-csv"><strong>CSV data</strong><span>.csv · active sheet values only</span></button></div><p class="fineprint">${exportNotice}</p>`);
  action('#save-native', () => { download(JSON.stringify(snapshot()), filename('clearcell'), 'application/json'); dialog.close(); toast('Workbook download started.'); });
  action('#save-xlsx', async () => { const button = $<HTMLButtonElement>('#save-xlsx'); button.disabled = true; try { download(await exportXlsx(exportSnapshot(workbook())), filename('xlsx'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); dialog.close(); toast('Excel workbook download started.'); } finally { button.disabled = false; } });
  action('#save-csv', () => { download(exportCsv(snapshot().workbook, workbook().getActiveSheet().getSheetId()), filename('csv'), 'text/csv;charset=utf-8'); dialog.close(); });
});
action('#library', async () => {
  await flush(); const docs = await listDocuments();
  openPanel('Your workbooks', `<p class="panel-description">Saved in this browser or desktop installation. Download a workbook to move it to another device.</p><div class="workbook-list">${docs.map((doc, i) => `<button data-book="${i}" class="workbook-card"><span class="file-icon">▦</span><span><strong>${escape(doc.workbook.name)}</strong><small>${doc.workbook.sheetOrder.length} sheet(s) · ${new Date(doc.updatedAt).toLocaleDateString()}</small></span>${doc.workbook.id === current.workbook.id ? '<i>Open</i>' : ''}</button>`).join('')}</div>`);
  panel.querySelectorAll<HTMLButtonElement>('[data-book]').forEach(button => button.onclick = () => { void openDocument(docs[Number(button.dataset.book)]).catch(error); });
});

function renderCharts() {
  openPanel('Workbook charts', `<p class="panel-description">Charts read their source range when this panel opens or when you press Refresh. Charts are saved in .clearcell files.</p><button id="chart-new" class="primary full">＋ Chart from selection</button><button id="chart-refresh" class="quiet full">Refresh charts</button><div id="charts"></div>`);
  action('#chart-new', createChart); action('#chart-refresh', renderCharts);
  const list = $('#charts');
  for (const spec of current.charts) {
    const sheet = workbook().getSheetBySheetId(spec.sheetId); if (!sheet) continue;
    const values = sheet.getRange(spec.range).getValues();
    const card = document.createElement('section'); card.className = 'chart-card';
    card.innerHTML = `<div class="chart-heading"><h3>${escape(spec.title)}</h3><button aria-label="Delete ${escape(spec.title)}">×</button></div><div class="chart-canvas"><canvas></canvas></div><small>${escape(sheet.getSheetName())}</small>`;
    list.append(card);
    card.querySelector('button')!.onclick = () => { current.charts = current.charts.filter(c => c.id !== spec.id); markDirty(); renderCharts(); };
    const palette = ['#21835b','#5c8fd3','#ddab50','#9c79ba','#dc8670','#6db9b3'];
    chartInstances.push(new Chart(card.querySelector('canvas')!, {
      type: spec.type,
      data: { labels: values.slice(1).map(row => String(row[0] ?? '')), datasets: Array.from({ length: Math.max(0, (values[0]?.length ?? 1) - 1) }, (_, c) => ({ label: String(values[0]?.[c + 1] ?? `Series ${c + 1}`), data: values.slice(1).map(row => typeof row[c + 1] === 'number' ? row[c + 1] as number : null), backgroundColor: spec.type === 'pie' ? palette : palette[c % palette.length], borderColor: palette[c % palette.length], borderWidth: spec.type === 'line' ? 2 : 0 })) },
      options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 10 } } } } },
    }));
  }
  if (!current.charts.length) list.innerHTML = '<div class="empty"><span>▥</span><h3>Let your numbers speak.</h3><p>Select a table with column headers and at least two columns, then create a chart.</p></div>';
}
function createChart() {
  const { range, values, sheetId } = selected();
  if (values.length < 2 || values[0].length < 2) throw new Error('Select at least two rows and two columns, including headers.');
  modal('Create a chart', `<p>Source: ${escape(range.getA1Notation())}. The first column supplies labels; remaining numeric columns supply series.</p><label>Chart title<input id="chart-title" value="${escape(values[0][1] ?? 'New chart')}"></label><label>Chart type<select id="chart-type"><option value="bar">Column</option><option value="line">Line</option><option value="pie">Pie</option></select></label><button id="chart-create" class="primary full">Create chart</button>`);
  action('#chart-create', () => { current.charts.push({ id: uid(), title: $<HTMLInputElement>('#chart-title').value || 'Chart', type: $<HTMLSelectElement>('#chart-type').value as 'bar' | 'line' | 'pie', sheetId, range: range.getRange() }); markDirty(); dialog.close(); renderCharts(); });
}
action('#chart', renderCharts);
action('#pivot', () => {
  const { values, range } = selected();
  if (values.length < 2) throw new Error('Select a table including its header row and data rows.');
  const options = values[0].map((v, i) => `<option value="${i}">${escape(v ?? `Column ${i + 1}`)}</option>`).join('');
  modal('Summarize your data', `<p>Create a grouped summary of ${escape(range.getA1Notation())} in a new sheet. This is a static summary; run it again after changing the source.</p><label>Group by<select id="pivot-group">${options}</select></label><label>Value column<select id="pivot-value">${options}</select></label><label>Aggregate<select id="pivot-aggregate"><option value="sum">Sum</option><option value="count">Count nonempty</option><option value="average">Average</option><option value="min">Minimum</option><option value="max">Maximum</option></select></label><button id="pivot-create" class="primary full">Create summary sheet</button>`);
  $<HTMLSelectElement>('#pivot-value').selectedIndex = Math.min(1, values[0].length - 1);
  action('#pivot-create', () => { addOutput('Summary', pivot(values, +$<HTMLSelectElement>('#pivot-group').value, +$<HTMLSelectElement>('#pivot-value').value, $<HTMLSelectElement>('#pivot-aggregate').value as Aggregate)); dialog.close(); toast('Summary created in a new sheet.'); });
});
action('#transform', () => {
  const { values, range } = selected();
  modal('Clean up your data', `<p>Transform ${escape(range.getA1Notation())} into a new sheet. The source stays available. Outputs contain values, not source formulas or formatting.</p><label>Transformation<select id="transform-operation"><option value="trim">Trim surrounding whitespace</option><option value="numbers">Convert numeric text to numbers</option><option value="deduplicate">Remove duplicate rows</option><option value="nonempty">Remove empty rows</option><option value="uppercase">Uppercase text</option><option value="lowercase">Lowercase text</option></select></label><button id="transform-run" class="primary full">Create transformed sheet</button>`);
  action('#transform-run', () => { addOutput('Transformed', transform(values, $<HTMLSelectElement>('#transform-operation').value as Transform)); dialog.close(); toast('Transformed data created in a new sheet.'); });
});
action('#automate', () => {
  const sample = [{ sheet: workbook().getActiveSheet().getSheetName(), range: 'A1', action: 'bold' }];
  modal('Repeat the useful parts', `<p>Run declarative workbook steps. Supported actions: <code>set</code>, <code>bold</code>, <code>currency</code>, and <code>percent</code>. These are Clearcell actions; VBA and Office Scripts are not executed.</p><label>Automation steps<textarea id="automation-code" spellcheck="false" rows="10">${escape(JSON.stringify(sample, null, 2))}</textarea></label><p class="fineprint">For set, add a values array, for example: [["Revenue", 250]]. All steps are checked before execution. Each step is undoable from the editor.</p><button id="automation-run" class="primary full">Run steps</button>`);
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
action('#help', () => {
  modal('Room for every idea.', `<p>Clearcell is an independent spreadsheet application built on Univer. It is an early implementation, not a complete Microsoft Excel replacement.</p><div class="guide-grid"><section><h3>Make a workbook</h3><p>Double-click a cell to edit, or select it and type. Start a formula with =. Use the ribbon for formatting, filters, sorting, conditional formats, and validation. Right-click sheet tabs or row and column headers for more actions.</p></section><section><h3>Keep your work</h3><p>Changes autosave in this installation. Workbooks lists earlier files. Browser storage can be cleared, so download a .clearcell backup for durable portability.</p></section></div><h3>Compatibility</h3><p>Charts support column, line, and pie views. Summaries group one field using common aggregates. Transforms create static output. Automation supports explicit workbook actions.</p><p>Not implemented: VBA, Excel add-ins, Power Query/M, Power Pivot/DAX, external data connections, full pivot tables and slicers, Solver, complete Excel file fidelity, collaboration, and comprehensive function parity certification.</p>${current.warnings.map(w => `<p class="compatibility-note">${escape(w)}</p>`).join('')}<p class="fineprint">${exportNotice}</p><button id="download-source" class="quiet">Download original imported file</button>`);
  action('#download-source', async () => { const source = await getSource(current.workbook.id); if (!source) throw new Error('This workbook has no original imported file.'); download(source, source.name, source.type); });
});
window.addEventListener('beforeunload', event => { if (dirty) { event.preventDefault(); event.returnValue = ''; } });
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') void flush().catch(error); });
document.addEventListener('keydown', event => { if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's') { event.preventDefault(); $('#download').click(); } });

async function start() {
  let initial: Document | undefined;
  try { initial = await loadLast(); } catch { toast('Device storage is unavailable. Download your workbook to keep changes.'); }
  await openDocument(initial ?? documentFor(demoWorkbook()));
}
void start().catch(error);
