import type { FWorkbook } from '@univerjs/sheets/facade';
import { renderPrintHtml } from './print-layout';
import { paperSizes, printSettings, printSettingsKey, type PrintSettings, type PrintSpan } from './print-settings';
import { cellReference, maxRows, parseRange, parseSqref, sqrefRange, xmlText } from './xlsx-package';

const checked = (value: boolean) => value ? ' checked' : '';
const col = (index: number) => cellReference(0, index).slice(0, -1);

function textSpan(span: PrintSpan | undefined, format: (index: number) => string) {
  return span ? `${format(span.start)}:${format(span.end)}` : '';
}

function parseRows(value: string): PrintSpan | undefined {
  if (!value) return undefined;
  const rows = /^(\d+)(?::(\d+))?$/.exec(value);
  if (!rows) throw new Error('Enter repeated rows in a format such as 1:2.');
  const start = Number(rows[1]);
  const end = Number(rows[2] ?? rows[1]);
  if (start < 1 || end < start || end > maxRows) throw new Error('The repeated rows are outside the worksheet limits.');
  return { start: start - 1, end: end - 1 };
}

function parseColumns(value: string): PrintSpan | undefined {
  if (!value) return undefined;
  const columns = /^([A-Z]+)(?::([A-Z]+))?$/i.exec(value);
  const range = columns ? parseRange(`${columns[1]}1:${columns[2] ?? columns[1]}1`) : undefined;
  if (!range) throw new Error('Enter repeated columns in a format such as A:B.');
  return { start: range.startColumn, end: range.endColumn };
}

function readForm(form: HTMLFormElement, initial: PrintSettings): PrintSettings {
  const values = new FormData(form);
  const string = (key: string) => String(values.get(key) ?? '').trim();
  const number = (key: string, min: number, max: number, integral = false) => {
    const value = Number(string(key));
    if (!string(key) || !Number.isFinite(value) || value < min || value > max || integral && !Number.isInteger(value)) {
      throw new Error('Use valid numbers for the print scaling and margins.');
    }
    return value;
  };
  const areaInput = string('areas').replace(/[;,]/g, ' ');
  const areas = areaInput ? parseSqref(areaInput) : [];
  if (!areas) throw new Error('Enter a print range such as A1:F20 or leave it blank for the used cells.');
  const scaling = string('scaling') === 'fit'
    ? { mode: 'fit' as const, width: number('fitWidth', 0, maxRows, true), height: number('fitHeight', 0, maxRows, true) }
    : { mode: 'percent' as const, percent: number('scale', 10, 400, true) };
  const marginKeys = ['left', 'right', 'top', 'bottom', 'header', 'footer'] as const;
  const margins = { ...initial.margins };
  for (const key of marginKeys) margins[key] = number(`margin-${key}`, 0, 30);
  const size = Number(string('paperSize'));
  const paperSize = paperSizes[size] ? size : initial.paperSize;
  return {
    paperSize, margins, areas, scaling, orientation: string('orientation') === 'landscape' ? 'landscape' : 'portrait',
    repeatRows: parseRows(string('repeatRows')), repeatColumns: parseColumns(string('repeatColumns')),
    gridlines: values.has('gridlines'), headings: values.has('headings'), monochrome: values.has('monochrome'),
    horizontalCentered: values.has('horizontalCentered'), verticalCentered: values.has('verticalCentered'),
    pageOrder: string('pageOrder') === 'overThenDown' ? 'overThenDown' : 'downThenOver',
    firstPageNumber: string('firstPageNumber') ? number('firstPageNumber', 1, maxRows, true) : undefined,
    header: string('header') || undefined, footer: string('footer') || undefined,
  };
}

export function showPrintSetup(book: FWorkbook, dialog: HTMLDialogElement, modal: (title: string, html: string) => void, changed: () => void) {
  const sheet = book.getActiveSheet();
  const sheetId = sheet.getSheetId();
  const initial = printSettings(book.save().sheets[sheetId]);
  const paper = Object.entries(paperSizes).map(([code, choice]) =>
    `<option value="${code}"${Number(code) === initial.paperSize ? ' selected' : ''}>${choice.label}</option>`).join('');
  const selectedPaper = Object.hasOwn(paperSizes, initial.paperSize) ? '' : `<option value="${xmlText(String(initial.paperSize))}" selected>Imported paper size</option>`;
  const text = (name: string, label: string, value: string, placeholder = '') =>
    `<label>${label}<input name="${name}" value="${xmlText(value)}" placeholder="${xmlText(placeholder)}"></label>`;
  const numeric = (name: string, label: string, value: number | string, step = '1') =>
    `<label>${label}<input type="number" step="${step}" name="${name}" value="${xmlText(String(value))}"></label>`;
  const checkbox = (name: keyof PrintSettings, label: string) =>
    `<label class="checkbox-label"><input type="checkbox" name="${name}"${checked(initial[name] === true)}>${label}</label>`;
  modal('Print worksheet', `<div class="print-workspace">
    <form id="print-settings">
      <div class="print-fields"><label>Paper<select name="paperSize">${paper}${selectedPaper}</select></label>
      <label>Orientation<select name="orientation"><option value="portrait">Portrait</option><option value="landscape"${initial.orientation === 'landscape' ? ' selected' : ''}>Landscape</option></select></label></div>
      ${text('areas', 'Print area', initial.areas.map(sqrefRange).join(', '), 'Used cells')}
      <div class="print-fields">${text('repeatRows', 'Repeat rows', textSpan(initial.repeatRows, row => String(row + 1)), '1:2')}
      ${text('repeatColumns', 'Repeat columns', textSpan(initial.repeatColumns, col), 'A:B')}</div>
      <label>Scaling<select name="scaling"><option value="percent">Percentage</option><option value="fit"${initial.scaling.mode === 'fit' ? ' selected' : ''}>Fit to pages</option></select></label>
      <div data-scale-percent>${numeric('scale', 'Scale (%)', initial.scaling.mode === 'percent' ? initial.scaling.percent : 100)}</div>
      <div class="print-fields" data-scale-fit>${numeric('fitWidth', 'Pages wide (0 = automatic)', initial.scaling.mode === 'fit' ? initial.scaling.width : 1)}
      ${numeric('fitHeight', 'Pages tall (0 = automatic)', initial.scaling.mode === 'fit' ? initial.scaling.height : 0)}</div>
      <details><summary>Margins and page options</summary>
        <div class="print-fields">${(['top', 'bottom', 'left', 'right', 'header', 'footer'] as const).map(key =>
          numeric(`margin-${key}`, `${key[0].toUpperCase() + key.slice(1)} margin (in)`, initial.margins[key], 'any')).join('')}</div>
        ${checkbox('gridlines', 'Print gridlines')}${checkbox('headings', 'Print row and column headings')}
        ${checkbox('horizontalCentered', 'Center horizontally')}${checkbox('verticalCentered', 'Center vertically')}${checkbox('monochrome', 'Black and white')}
        <label>Page order<select name="pageOrder"><option value="downThenOver">Down, then across</option><option value="overThenDown"${initial.pageOrder === 'overThenDown' ? ' selected' : ''}>Across, then down</option></select></label>
        ${numeric('firstPageNumber', 'First page number', initial.firstPageNumber ?? '')}
      </details>
      <details><summary>Header and footer</summary>
        ${text('header', 'Header', initial.header ?? '', '&A for sheet name')}
        ${text('footer', 'Footer', initial.footer ?? '', 'Page &P of &N')}
      </details>
      <p id="print-error" class="compatibility-note" role="alert" hidden></p>
      <div class="print-actions"><button type="button" id="print-save">Save setup</button><button type="button" id="print-refresh">Update preview</button>
        <button type="button" class="primary" id="print-start">Print / Save PDF</button></div>
    </form>
    <div class="print-result"><div id="print-pages" role="status"></div><iframe id="print-preview" title="Worksheet print preview" sandbox="allow-same-origin allow-modals"></iframe></div>
  </div>`);
  dialog.classList.add('print-dialog');
  dialog.addEventListener('close', () => dialog.classList.remove('print-dialog'), { once: true });
  const form = dialog.querySelector<HTMLFormElement>('#print-settings')!;
  const frame = dialog.querySelector<HTMLIFrameElement>('#print-preview')!;
  const feedback = dialog.querySelector<HTMLElement>('#print-error')!;
  const status = dialog.querySelector<HTMLElement>('#print-pages')!;
  const print = dialog.querySelector<HTMLButtonElement>('#print-start')!;
  const toggleScale = () => {
    const fit = new FormData(form).get('scaling') === 'fit';
    form.querySelector<HTMLElement>('[data-scale-fit]')!.hidden = !fit;
    form.querySelector<HTMLElement>('[data-scale-percent]')!.hidden = fit;
  };
  form.querySelector('[name=scaling]')?.addEventListener('change', toggleScale);
  toggleScale();
  const refresh = () => {
    const setup = readForm(form, initial);
    const snapshot = book.save();
    const cells = snapshot.sheets[sheetId].cellData;
    const data = new Map<string, string>();
    const valueOf = (row: number, column: number) => {
      if (!cells?.[row]?.[column]) return '';
      const key = `${row}:${column}`;
      let value = data.get(key);
      if (value === undefined) {
        value = sheet.getRange(row, column).getDisplayValue();
        data.set(key, value);
      }
      return value;
    };
    const preview = renderPrintHtml(snapshot, sheetId, setup, valueOf);
    if (frame.srcdoc !== preview.html) frame.srcdoc = preview.html;
    status.textContent = preview.pages === 1 ? '1 page' : `${preview.pages} pages`;
    print.disabled = preview.pages === 0;
    feedback.hidden = true;
    return { setup, preview };
  };
  const report = (reason: unknown) => {
    feedback.textContent = reason instanceof Error ? reason.message : String(reason);
    feedback.hidden = false;
  };
  dialog.querySelector('#print-refresh')!.addEventListener('click', () => {
    try { refresh(); } catch (reason) { report(reason); }
  });
  dialog.querySelector('#print-save')!.addEventListener('click', () => {
    try {
      const { setup } = refresh();
      sheet.setCustomMetadata({ ...sheet.getCustomMetadata(), [printSettingsKey]: setup });
      changed();
      status.textContent += ' · Setup saved';
    } catch (reason) { report(reason); }
  });
  print.addEventListener('click', () => {
    const prior = frame.srcdoc;
    try {
      refresh();
      const open = () => { frame.contentWindow?.focus(); frame.contentWindow?.print(); };
      if (frame.srcdoc === prior && frame.contentDocument?.readyState === 'complete') open();
      else frame.addEventListener('load', open, { once: true });
    } catch (reason) { report(reason); }
  });
  try { refresh(); } catch (reason) { print.disabled = true; report(reason); }
}
