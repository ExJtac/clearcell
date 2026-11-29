import type { IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import type { AnalysisCell, DataTableRequest } from './what-if/analysis';
import { bodyCells, overlapsTable, supportsDataTable, tableBody, tableInputMarker, tableInputs, tableMarker, workbookDataTables, type DataTable } from './what-if/tables';
import { cellReference, isPartTag, parseRange, readPart, reference, scanXml, worksheetParts, type XmlTag } from './xlsx-package';

// A temporary ordinary formula lets ExcelJS serialize the cached result with the correct XML type.
export const dataTablePlaceholder = '0';

type ExcelTable = { address: string; attributes: XmlTag['tag']['attributes'] };
type XmlEdit = { start: number; end: number; text: string };

function applyEdits(xml: string, edits: XmlEdit[]) {
  let start = 0;
  const parts: string[] = [];
  for (const edit of edits) {
    parts.push(xml.slice(start, edit.start), edit.text);
    start = edit.end;
  }
  return parts.join('') + xml.slice(start);
}

/** Visit cell formulas with their complete element bounds and owning cell address. */
function formulaElements(xml: string, handle: (entry: XmlTag, end: number, address: string) => void) {
  const path: string[] = [];
  let address = '';
  scanXml(xml, entry => {
    path.push(isPartTag(entry) ? entry.tag.local : '');
    if (entry.depth === 3 && path.join('/') === 'worksheet/sheetData/row/c') {
      address = entry.tag.attributes.r?.value ?? '';
    }
  }, (entry, end) => {
    if (entry.depth === 4 && path.join('/') === 'worksheet/sheetData/row/c/f') handle(entry, end, address);
    if (entry.depth === 3) address = '';
    path.pop();
  });
}

/** ExcelJS does not model native data table formulas. Remove those elements before it reads the cached values. */
export async function extractDataTables(bytes: ArrayBuffer, zip: JSZip) {
  const tables = new Map<string, ExcelTable[]>();
  for (const { name, path } of await worksheetParts(zip)) {
    const xml = await readPart(zip, path);
    if (!xml.includes('dataTable')) continue;
    const edits: XmlEdit[] = [];
    const entries: ExcelTable[] = [];
    formulaElements(xml, (entry, end, address) => {
      if (entry.tag.attributes.t?.value !== 'dataTable') return;
      entries.push({ address, attributes: entry.tag.attributes });
      edits.push({ start: entry.start, end, text: '' });
    });
    if (!entries.length) continue;
    tables.set(name, entries);
    zip.file(path, applyEdits(xml, edits));
  }
  return {
    tables,
    bytes: tables.size ? await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }) : bytes,
  };
}

const enabled = (value?: string) => value === '1' || value === 'true';
function position(sheetId: string, address?: string): AnalysisCell | undefined {
  const ref = parseRange(address);
  if (!ref || ref.startRow !== ref.endRow || ref.startColumn !== ref.endColumn) return undefined;
  return { sheetId, row: ref.startRow, column: ref.startColumn };
}

export function loadDataTables(book: IWorkbookData, bySheet: Map<string, ExcelTable[]>): number {
  let omitted = 0;
  for (const sheetId of book.sheetOrder) {
    const sheet = book.sheets[sheetId];
    const accepted: DataTable[] = [];
    for (const { address, attributes } of bySheet.get(sheet.name ?? '') ?? []) {
      const body = parseRange(attributes.ref?.value);
      const anchor = position(sheetId, address);
      const two = enabled(attributes.dt2D?.value);
      const row = two || enabled(attributes.dtr?.value);
      const first = position(sheetId, attributes.r1?.value);
      const second = two ? position(sheetId, attributes.r2?.value) : undefined;
      if (!body || !anchor || anchor.row !== body.startRow || anchor.column !== body.startColumn
        || !first || (two && !second) || enabled(attributes.del1?.value) || enabled(attributes.del2?.value)) {
        omitted++;
        continue;
      }
      const range = { ...body, startRow: body.startRow - 1, startColumn: body.startColumn - 1 };
      const request: DataTableRequest = {
        kind: 'data-table', sheetId, range, rowInput: row ? first : undefined, columnInput: row ? second : first,
      };
      if (!supportsDataTable(sheet, request) || accepted.some(table => overlapsTable(range, table))) {
        omitted++;
        continue;
      }
      const table = { id: crypto.randomUUID(), request };
      accepted.push(table);
      const data = sheet.cellData ??= {};
      for (const { row, column } of bodyCells(range)) {
        const cell = (data[row] ??= {})[column] ??= {};
        cell.custom = tableMarker(table, cell, row, column);
      }
      for (const input of tableInputs(request)) {
        const cell = (data[input.row] ??= {})[input.column] ??= {};
        cell.custom = tableInputMarker(table, cell, input);
      }
    }
  }
  return omitted;
}

export async function writeDataTables(bytes: ArrayBuffer, book: IWorkbookData): Promise<ArrayBuffer> {
  const tables = workbookDataTables(book);
  if (!tables.length) return bytes;
  const bySheet = new Map<string, Map<string, string>>();
  for (const { request } of tables) {
    const { range, rowInput, columnInput, sheetId } = request;
    const body = tableBody(range);
    const first = rowInput ?? columnInput!;
    const second = rowInput && columnInput ? columnInput : undefined;
    const address = cellReference(body.startRow, body.startColumn);
    const name = book.sheets[sheetId].name ?? 'Sheet';
    const formulas = bySheet.get(name) ?? new Map();
    bySheet.set(name, formulas);
    formulas.set(address, `<f t="dataTable" ref="${reference(body)}" dtr="${rowInput ? 1 : 0}" dt2D="${second ? 1 : 0}" r1="${cellReference(first.row, first.column)}"${second ? ` r2="${cellReference(second.row, second.column)}"` : ''}/>`);
  }

  const zip = await JSZip.loadAsync(bytes);
  for (const { name, path } of await worksheetParts(zip)) {
    const formulas = bySheet.get(name);
    if (!formulas) continue;
    const xml = await readPart(zip, path);
    const edits: XmlEdit[] = [];
    formulaElements(xml, (entry, end, address) => {
      const text = formulas.get(address);
      if (!text) return;
      if (xml.slice(entry.end, end) !== dataTablePlaceholder + '</f>') throw new Error(`Data table formula ${name}!${address} could not be exported.`);
      edits.push({ start: entry.start, end, text });
    });
    if (edits.length !== formulas.size) throw new Error(`Some data table formulas on "${name}" could not be exported.`);
    zip.file(path, applyEdits(xml, edits));
    bySheet.delete(name);
  }
  if (bySheet.size) throw new Error('Some data table worksheets could not be exported.');
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
