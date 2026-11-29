import type ExcelJS from 'exceljs';
import type JSZip from 'jszip';
import type { IWorkbookData, IWorksheetData } from '@univerjs/core';
import { defaultPrintSettings, printSettings, printSettingsKey, type PrintSettings } from './print-settings';
import type { ExcelName } from './xlsx-names';
import { cellReference, maxColumns, maxRows, parseRange, patchTag, readPart, scanXml, spreadsheetNamespaces, sqrefRange, worksheetParts, type XmlTag } from './xlsx-package';

const areaName = '_xlnm.Print_Area';
const repeatName = '_xlnm.Print_Titles';

export function isPrintName(entry: ExcelName) {
  return (entry.name.toLowerCase() === areaName.toLowerCase() || entry.name.toLowerCase() === repeatName.toLowerCase())
    && entry.localSheetId !== undefined && /^\d+$/.test(entry.localSheetId);
}

function referencedAreas(definition: string) {
  const terms: string[] = [];
  let from = 0;
  let quoted = false;
  for (let index = 0; index < definition.length; index++) {
    const char = definition[index];
    if (char === "'") {
      if (quoted && definition[index + 1] === "'") index++;
      else quoted = !quoted;
    }
    if (char === ',' && !quoted) {
      terms.push(definition.slice(from, index));
      from = index + 1;
    }
  }
  terms.push(definition.slice(from));
  return terms.map(term => {
    const separator = term.lastIndexOf('!');
    return term.slice(separator + 1).trim();
  });
}

export function loadPrintNames(book: IWorkbookData, names: ExcelName[]) {
  for (const name of names) {
    if (!isPrintName(name)) continue;
    const id = book.sheetOrder[Number(name.localSheetId)];
    if (!id) continue;
    const sheet = book.sheets[id];
    const settings = structuredClone(printSettings(sheet));
    const references = referencedAreas(name.definition);
    if (name.name.toLowerCase() === areaName.toLowerCase()) {
      settings.areas = references.flatMap(term => {
        const range = parseRange(term);
        return range ? [range] : [];
      });
    } else {
      for (const term of references) {
        const rows = /^\$?(\d+):\$?(\d+)$/.exec(term);
        const columns = /^(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})$/i.exec(term);
        if (rows && Number(rows[1]) >= 1 && Number(rows[1]) <= Number(rows[2]) && Number(rows[2]) <= maxRows) {
          settings.repeatRows = { start: Number(rows[1]) - 1, end: Number(rows[2]) - 1 };
        }
        const range = columns && parseRange(`${columns[1]}1:${columns[2]}1`);
        if (range) settings.repeatColumns = { start: range.startColumn, end: range.endColumn };
      }
    }
    (sheet.custom ??= {})[printSettingsKey] = settings;
  }
}

const absoluteRange = (range: string) => range.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
const absoluteColumn = (column: number) => '$' + cellReference(0, column).slice(0, -1);

export function printNames(book: IWorkbookData): ExcelName[] {
  return book.sheetOrder.flatMap((id, index) => {
    const sheet = book.sheets[id];
    const settings = printSettings(sheet);
    const names: ExcelName[] = [];
    const prefix = `'${(sheet.name ?? 'Sheet').replace(/'/g, "''")}'!`;
    const localSheetId = String(index);
    if (settings.areas.length) names.push({ name: areaName, localSheetId, definition: settings.areas
      .map(range => `${prefix}${absoluteRange(sqrefRange(range))}`).join(',') });
    const references: string[] = [];
    const { repeatRows: rows, repeatColumns: columns } = settings;
    if (columns && columns.start >= 0 && columns.end < maxColumns) references.push(`${prefix}${absoluteColumn(columns.start)}:${absoluteColumn(columns.end)}`);
    if (rows && rows.start >= 0 && rows.end < maxRows) references.push(`${prefix}$${rows.start + 1}:$${rows.end + 1}`);
    if (references.length) names.push({ name: repeatName, localSheetId, definition: references.join(',') });
    return names;
  });
}

export function loadPageSetup(source: ExcelJS.Worksheet, target: Partial<IWorksheetData>) {
  const { pageSetup: page, headerFooter } = source;
  const settings: PrintSettings = {
    ...defaultPrintSettings,
    paperSize: page.paperSize || 1,
    orientation: page.orientation === 'landscape' ? 'landscape' : 'portrait',
    margins: { ...defaultPrintSettings.margins, ...page.margins },
    scaling: page.fitToPage ? { mode: 'fit', width: page.fitToWidth ?? 1, height: page.fitToHeight ?? 1 }
      : { mode: 'percent', percent: page.scale ?? 100 },
    gridlines: Boolean(page.showGridLines),
    headings: Boolean(page.showRowColHeaders),
    monochrome: Boolean(page.blackAndWhite),
    horizontalCentered: Boolean(page.horizontalCentered),
    verticalCentered: Boolean(page.verticalCentered),
    pageOrder: page.pageOrder === 'overThenDown' ? 'overThenDown' : 'downThenOver',
    ...('useFirstPageNumber' in page && page.useFirstPageNumber === true && page.firstPageNumber ? { firstPageNumber: page.firstPageNumber } : {}),
    ...(headerFooter?.oddHeader ? { header: headerFooter.oddHeader } : {}),
    ...(headerFooter?.oddFooter ? { footer: headerFooter.oddFooter } : {}),
  };
  if (JSON.stringify(settings) !== JSON.stringify(defaultPrintSettings)) (target.custom ??= {})[printSettingsKey] = settings;
}

export function writePageSetup(source: Partial<IWorksheetData>, target: ExcelJS.Worksheet) {
  if (!source.custom?.[printSettingsKey]) return;
  const settings = printSettings(source);
  target.pageSetup = {
    ...target.pageSetup,
    margins: settings.margins,
    orientation: settings.orientation,
    paperSize: settings.paperSize as ExcelJS.PaperSize,
    ...(settings.scaling.mode === 'fit' ? { fitToPage: true, fitToWidth: settings.scaling.width, fitToHeight: settings.scaling.height }
      : { fitToPage: false, scale: settings.scaling.percent }),
    blackAndWhite: settings.monochrome,
    showGridLines: settings.gridlines,
    showRowColHeaders: settings.headings,
    pageOrder: settings.pageOrder,
    horizontalCentered: settings.horizontalCentered,
    verticalCentered: settings.verticalCentered,
    ...(settings.firstPageNumber !== undefined ? { firstPageNumber: settings.firstPageNumber } : {}),
  };
  target.headerFooter = { oddHeader: settings.header ?? '', oddFooter: settings.footer ?? '' };
}

export async function writePrintOptions(zip: JSZip, sheetNames: Set<string>) {
  if (!sheetNames.size) return;
  for (const part of await worksheetParts(zip)) {
    if (!sheetNames.has(part.name)) continue;
    const xml = await readPart(zip, part.path);
    let printOptions: XmlTag | undefined;
    scanXml(xml, entry => {
      if (entry.depth === 1 && entry.tag.local === 'printOptions' && spreadsheetNamespaces.has(entry.tag.uri)) printOptions = entry;
    });
    // ExcelJS writes gridLines with the user's setting, and Excel also requires gridLinesSet.
    if (printOptions) zip.file(part.path, patchTag(xml, printOptions, 'gridLinesSet', '1'));
  }
}
