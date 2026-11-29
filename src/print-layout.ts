import { CellValueType, ColorKit, type IRange, type IStyleData, type IWorkbookData, type IWorksheetData } from '@univerjs/core';
import { paperSizes, type PrintSettings, type PrintSpan } from './print-settings';
import { cellReference, xmlText } from './xlsx-package';
import { workbookFilters } from './xlsx-filters';

type Page = { rows: number[]; columns: number[]; scale: number };
type Binding = { width: number; height: number; pageWidth: number; pageHeight: number; row: (index: number) => number; column: (index: number) => number };
type PrintValue = (row: number, column: number) => string;

const pixels = (inches: number) => inches * 96;
const coordinate = (row: number, column: number) => `${row}:${column}`;

function sizing(sheet: Partial<IWorksheetData>, setup: PrintSettings): Binding {
  const paper = paperSizes[setup.paperSize] ?? paperSizes[1];
  const landscape = setup.orientation === 'landscape';
  const pageWidth = pixels(landscape ? paper.height : paper.width);
  const pageHeight = pixels(landscape ? paper.width : paper.height);
  const { left, top, right, bottom } = setup.margins;
  const width = pageWidth - pixels(left + right) - (setup.headings ? 35 : 0);
  const height = pageHeight - pixels(top + bottom) - (setup.headings ? 23 : 0);
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    throw new Error('The print margins leave no room on the page.');
  }
  return { width, height, pageWidth, pageHeight, row: index => sheet.rowData?.[index]?.h ?? sheet.defaultRowHeight ?? 25,
    column: index => sheet.columnData?.[index]?.w ?? sheet.defaultColumnWidth ?? 110 };
}

export function usedPrintRange(sheet: Partial<IWorksheetData>): IRange {
  let firstRow = Infinity;
  let firstColumn = Infinity;
  let endRow = 0;
  let endColumn = 0;
  for (const [r, row] of Object.entries(sheet.cellData ?? {})) {
    for (const [c, cell] of Object.entries(row)) {
      if (!cell) continue;
      firstRow = Math.min(firstRow, +r);
      firstColumn = Math.min(firstColumn, +c);
      endRow = Math.max(endRow, +r);
      endColumn = Math.max(endColumn, +c);
    }
  }
  for (const merge of sheet.mergeData ?? []) {
    firstRow = Math.min(firstRow, merge.startRow);
    firstColumn = Math.min(firstColumn, merge.startColumn);
    endRow = Math.max(endRow, merge.endRow);
    endColumn = Math.max(endColumn, merge.endColumn);
  }
  return { startRow: firstRow === Infinity ? 0 : firstRow, startColumn: firstColumn === Infinity ? 0 : firstColumn, endRow, endColumn };
}

function visible(span: PrintSpan, hidden: (index: number) => boolean) {
  const result: number[] = [];
  for (let index = span.start; index <= span.end; index++) if (!hidden(index)) result.push(index);
  return result;
}

function divide(items: number[], repeated: number[], size: (index: number) => number, max: number) {
  if (!items.length) return [];
  const alreadyRepeated = new Set(repeated);
  const repeatsInArea = repeated.every(index => index >= items[0] && index <= items[items.length - 1]);
  const pages: number[][] = [];
  let page = repeatsInArea ? [] : [...repeated];
  let occupied = page.reduce((sum, index) => sum + size(index), 0);
  let dataCount = 0;
  for (const item of items) {
    if ((pages.length || !repeatsInArea) && alreadyRepeated.has(item)) continue;
    const length = size(item);
    if (dataCount && occupied + length > max) {
      pages.push(page);
      page = [...repeated];
      occupied = page.reduce((sum, index) => sum + size(index), 0);
      dataCount = 0;
      if (alreadyRepeated.has(item)) continue;
    }
    page.push(item);
    occupied += length;
    dataCount++;
  }
  if (dataCount || (!pages.length && page.length)) pages.push(page);
  return pages;
}

function fitFactor(items: number[], repeat: number[], size: (index: number) => number, room: number, target: number) {
  if (target < 1) return 1;
  const repeated = new Set(repeat);
  const repeatingSize = repeat.reduce((sum, index) => sum + size(index), 0);
  const largest = items.reduce((width, index) => repeated.has(index) ? width : Math.max(width, size(index)), 0);
  let lower = 0;
  let upper = largest + repeatingSize > room ? room / (largest + repeatingSize) : 1;
  if (divide(items, repeat, size, room / upper).length <= target) return upper;
  for (let attempt = 0; attempt < 16; attempt++) {
    const scale = (lower + upper) / 2;
    if (divide(items, repeat, size, room / scale).length <= target) lower = scale;
    else upper = scale;
  }
  return lower || upper;
}

export function buildPrintPages(book: IWorkbookData, sheetId: string, setup: PrintSettings) {
  const sheet = book.sheets[sheetId];
  if (!sheet) throw new Error('The worksheet selected for printing is unavailable.');
  const layout = sizing(sheet, setup);
  const filtered = new Set(workbookFilters(book)[sheetId]?.cachedFilteredOut ?? []);
  const hiddenRow = (row: number) => sheet.rowData?.[row]?.hd === 1 || filtered.has(row);
  const hiddenColumn = (column: number) => sheet.columnData?.[column]?.hd === 1;
  const repeatedRows = setup.repeatRows ? visible(setup.repeatRows, hiddenRow) : [];
  const repeatedColumns = setup.repeatColumns ? visible(setup.repeatColumns, hiddenColumn) : [];
  const areas = setup.areas.length ? setup.areas : [usedPrintRange(sheet)];
  const pages: Page[] = [];
  for (const area of areas) {
    const rows = visible({ start: area.startRow, end: area.endRow }, hiddenRow);
    const columns = visible({ start: area.startColumn, end: area.endColumn }, hiddenColumn);
    const scale = setup.scaling.mode === 'percent' ? setup.scaling.percent / 100
      : Math.min(fitFactor(columns, repeatedColumns, layout.column, layout.width, setup.scaling.width),
        fitFactor(rows, repeatedRows, layout.row, layout.height, setup.scaling.height));
    if (!Number.isFinite(scale) || scale <= 0) throw new Error('The print scale is invalid.');
    const vertical = divide(rows, repeatedRows, layout.row, layout.height / scale);
    const horizontal = divide(columns, repeatedColumns, layout.column, layout.width / scale);
    if (setup.pageOrder === 'overThenDown') {
      for (const rows of vertical) for (const columns of horizontal) pages.push({ rows, columns, scale });
    } else {
      for (const columns of horizontal) for (const rows of vertical) pages.push({ rows, columns, scale });
    }
  }
  return { layout, pages };
}

function safeColor(value: string | undefined | null | void) {
  const color = value ? new ColorKit(value) : undefined;
  return color?.isValid ? color.toHexString() : undefined;
}

function cellCss(style: IStyleData, numeric: boolean, scale: number, monochrome: boolean) {
  const format = [];
  const ink = monochrome ? undefined : safeColor(style.cl?.rgb);
  const bg = monochrome ? undefined : safeColor(style.bg?.rgb);
  const font = style.ff?.replace(/[^\p{L}\p{N} ,._-]/gu, '').trim();
  if (ink) format.push(`color:${ink}`);
  if (bg) format.push(`background-color:${bg}`);
  if (font) format.push(`font-family:${font},sans-serif`);
  if (style.bl === 1) format.push('font-weight:bold');
  if (style.it === 1) format.push('font-style:italic');
  if (style.ul?.s === 1 || style.st?.s === 1) format.push(`text-decoration:${style.ul?.s === 1 ? 'underline' : ''} ${style.st?.s === 1 ? 'line-through' : ''}`);
  const align = style.ht === 2 ? 'center' : style.ht === 3 || !style.ht && numeric ? 'right' : style.ht === 4 ? 'justify' : 'left';
  const vertical = style.vt === 1 ? 'top' : style.vt === 3 ? 'bottom' : 'middle';
  const fontSize = (typeof style.fs === 'number' && style.fs > 0 ? style.fs : 10) * scale;
  format.push(`text-align:${align}`, `vertical-align:${vertical}`, `font-size:${fontSize}pt`);
  if (style.tb === 3) format.push('white-space:pre-wrap', 'overflow-wrap:anywhere');
  for (const [part, side] of [['l','left'], ['r','right'], ['t','top'], ['b','bottom']] as const) {
    const border = style.bd?.[part];
    if (border?.s) {
      const type = border.s === 7 ? 'double' : [3].includes(border.s) ? 'dotted' : [4,5,6,9,10,11,12].includes(border.s) ? 'dashed' : 'solid';
      const color = monochrome ? '#000000' : safeColor(border.cl?.rgb) ?? '#000000';
      format.push(`border-${side}:${border.s >= 8 ? 2 : 1}px ${type} ${color}`);
    }
  }
  return format.join(';');
}

function mergesOnPage(page: Page, merges: readonly IRange[]) {
  const combined = new Map<string, { rowSpan: number; columnSpan: number; row: number; column: number }>();
  const covered = new Set<string>();
  for (const merge of merges) {
    const rows = page.rows.filter(row => row >= merge.startRow && row <= merge.endRow);
    const columns = page.columns.filter(column => column >= merge.startColumn && column <= merge.endColumn);
    if (!rows.length || !columns.length) continue;
    const first = coordinate(rows[0], columns[0]);
    combined.set(first, { rowSpan: rows.length, columnSpan: columns.length, row: merge.startRow, column: merge.startColumn });
    for (const row of rows) for (const column of columns) {
      const key = coordinate(row, column);
      if (key !== first) covered.add(key);
    }
  }
  return { combined, covered };
}

function printLines(template: string | undefined, values: Record<string, string>) {
  if (!template) return '';
  const parts: Record<string, string> = { L: '', C: '', R: '' };
  let position = 'C';
  for (let index = 0; index < template.length; index++) {
    const char = template[index];
    if (char !== '&') { parts[position] += char; continue; }
    const code = template[++index];
    if (!code) break;
    if (code === 'L' || code === 'C' || code === 'R') position = code;
    else if (Object.hasOwn(values, code)) parts[position] += values[code];
    else if (code === '&') parts[position] += '&';
    else if (code === '"') {
      const end = template.indexOf('"', index + 1);
      if (end >= 0) index = end;
    } else if (/\d/.test(code)) {
      while (/\d/.test(template[index + 1] ?? '')) index++;
    }
  }
  return [parts.L, parts.C, parts.R].map(value => `<span>${xmlText(value)}</span>`).join('');
}

export function renderPrintHtml(book: IWorkbookData, sheetId: string, setup: PrintSettings, valueOf: PrintValue) {
  const sheet = book.sheets[sheetId];
  const { layout, pages } = buildPrintPages(book, sheetId, setup);
  const margins = setup.margins;
  const title = `${book.name} · ${sheet.name ?? 'Worksheet'}`;
  const clock = new Date();
  const resolveStyle = (style: string | IStyleData | null | void) => typeof style === 'string' ? book.styles[style] : style;
  const sections = pages.map((page, index) => {
    const { combined, covered } = mergesOnPage(page, sheet.mergeData ?? []);
    const labels = !setup.headings ? '' : `<tr class="heading" style="height:${23 * page.scale}px"><th></th>${page.columns.map(column => `<th>${cellReference(0, column).slice(0, -1)}</th>`).join('')}</tr>`;
    const cols = `<colgroup>${setup.headings ? `<col style="width:${35 * page.scale}px">` : ''}${page.columns.map(column => `<col style="width:${layout.column(column) * page.scale}px">`).join('')}</colgroup>`;
    const rows = page.rows.map(row => `<tr style="height:${layout.row(row) * page.scale}px">${setup.headings ? `<th class="row-heading">${row + 1}</th>` : ''}${page.columns.map(column => {
      const key = coordinate(row, column);
      if (covered.has(key)) return '';
      const merge = combined.get(key);
      const r = merge?.row ?? row;
      const c = merge?.column ?? column;
      const cell = sheet.cellData?.[r]?.[c];
      const style = { ...resolveStyle(book.defaultStyle), ...resolveStyle(sheet.defaultStyle), ...resolveStyle(sheet.columnData?.[c]?.s),
        ...resolveStyle(sheet.rowData?.[r]?.s), ...resolveStyle(cell?.s) };
      const spans = merge ? ` rowspan="${merge.rowSpan}" colspan="${merge.columnSpan}"` : '';
      const css = cellCss(style, typeof cell?.v === 'number' && cell.t !== CellValueType.BOOLEAN, page.scale, setup.monochrome);
      return `<td${spans} style="${xmlText(css)}">${xmlText(valueOf(r, c))}</td>`;
    }).join('')}</tr>`).join('');
    const values = { P: String((setup.firstPageNumber ?? 1) + index), N: String(pages.length), A: sheet.name ?? 'Worksheet', F: book.name,
      D: clock.toLocaleDateString(), T: clock.toLocaleTimeString() };
    const header = printLines(setup.header, values);
    const footer = printLines(setup.footer, values);
    const tableWidth = (page.columns.reduce((sum, column) => sum + layout.column(column), 0) + (setup.headings ? 35 : 0)) * page.scale;
    return `<section class="page" aria-label="Page ${index + 1}"><div class="page-content">
      ${header ? `<header>${header}</header>` : ''}<table style="width:${tableWidth}px" class="${setup.gridlines ? 'gridlines' : ''}">${cols}${labels}${rows}</table>
      ${footer ? `<footer>${footer}</footer>` : ''}</div></section>`;
  }).join('');
  return {
    pages: pages.length,
    html: `<!doctype html><html lang="en"><head><meta charset="utf-8">
      <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
      <title>${xmlText(title)}</title><style>
      *{box-sizing:border-box}body{margin:0;background:#e9eeeb;color:#101913;font:10pt Arial,sans-serif}
      .page{position:relative;background:#fff;margin:12px auto;width:${layout.pageWidth}px;height:${layout.pageHeight}px;
      padding:${margins.top}in ${margins.right}in ${margins.bottom}in ${margins.left}in;overflow:hidden}
      .page-content{height:100%;display:flex;flex-direction:column;align-items:${setup.horizontalCentered ? 'center' : 'flex-start'};
      justify-content:${setup.verticalCentered ? 'center' : 'flex-start'}}
      table{table-layout:fixed;width:max-content;border-collapse:collapse}
      td,th{white-space:pre;overflow:hidden;text-overflow:clip;padding:0 .25em;line-height:1.12}
      td{max-width:0}.heading th,.row-heading{background:#f2f4f2;text-align:center;font-weight:normal;color:#4b5750}
      .gridlines td,.gridlines th{border:1px solid #d4dad6}
      header,footer{position:absolute;left:${margins.left}in;right:${margins.right}in;display:grid;grid-template-columns:1fr 1fr 1fr;gap:.5em;font-size:9pt;white-space:pre-wrap}
      header{top:${margins.header}in}footer{bottom:${margins.footer}in}
      header span:nth-child(2),footer span:nth-child(2){text-align:center}header span:last-child,footer span:last-child{text-align:right}
      @page{size:${layout.pageWidth / 96}in ${layout.pageHeight / 96}in;margin:0}
      @media print{body{background:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}.page{margin:0;box-shadow:none;break-after:page}
      .page:last-child{break-after:auto}}
      </style></head><body>${sections}</body></html>`,
  };
}
