import type { ICellData, IRange, IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import { children, elements, sub } from './xlsx-elements';
import {
  addRelationship, addRootChildren, contentTypesPart, isPartTag, maxColumns, maxRows, openingTagWithAttribute, parseRange, readPart,
  relationships, relationType, scanXml, spreadsheetNamespace, spreadsheetNamespaces, target, workbookPart, worksheetParts, xmlDeclaration,
} from './xlsx-package';

const dynamicNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const dynamicExtension = '{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}';
const markerKey = 'clearcellExcelArray';
type ArrayCacheCell = Pick<ICellData, 'v' | 't'>;
type ArrayCache = Record<number, Record<number, ArrayCacheCell>>;
export type ExcelArray = { range: IRange; dynamic: boolean };
type ArrayMarker = ExcelArray & { formula: string; cache?: ArrayCache };
type ArrayWorksheet = IWorkbookData['sheets'][string];

export function excelArrayMarker(cell: ICellData | null | undefined): ArrayMarker | undefined {
  const marker = cell?.custom?.[markerKey] as Partial<ArrayMarker> | undefined;
  if (!cell?.f || !marker?.range || marker.formula !== cell.f || typeof marker.dynamic !== 'boolean') return undefined;
  const { startRow, startColumn, endRow, endColumn } = marker.range;
  if (![startRow, startColumn, endRow, endColumn].every(Number.isSafeInteger)
    || startRow < 0 || startColumn < 0 || startRow > endRow || startColumn > endColumn || endRow >= maxRows || endColumn >= maxColumns) return undefined;
  return { formula: cell.f, dynamic: marker.dynamic, range: marker.range, cache: marker.cache };
}

export function setExcelArrayMarker(cell: ICellData, marker: ArrayMarker) {
  cell.custom = { ...cell.custom, [markerKey]: marker };
}

export async function readExcelArrayMetadata(zip: JSZip): Promise<Set<number>> {
  const ids = new Set<number>();
  const relation = (await relationships(zip, workbookPart)).find(item => relationType(item, 'sheetMetadata'));
  if (!relation) return ids;
  const metadata = elements(await readPart(zip, target(workbookPart, relation)));
  if (metadata?.name !== 'metadata' || !spreadsheetNamespaces.has(metadata.namespace)) return ids;
  const types = sub(metadata, 'metadataTypes');
  const cellMetadata = sub(metadata, 'cellMetadata');
  if (!types || !cellMetadata) return ids;
  const xldapr = children(types, 'metadataType').findIndex(type => type.attributes.name === 'XLDAPR') + 1;
  const future = children(metadata, 'futureMetadata').find(type => type.attributes.name === 'XLDAPR');
  if (!xldapr || !future) return ids;
  const blocks = children(future, 'bk');
  const dynamic = blocks.map(block => {
    const extensions = sub(block, 'extLst');
    return extensions && children(extensions, 'ext').some(extension => {
      const properties = extension.children.find(child => child.name === 'dynamicArrayProperties' && child.namespace === dynamicNamespace);
      return properties && ['1', 'true'].includes(properties.attributes.fDynamic);
    });
  });
  children(cellMetadata, 'bk').forEach((block, index) => {
    if (children(block, 'rc').some(cell => Number(cell.attributes.t) === xldapr && dynamic[Number(cell.attributes.v)])) {
      ids.add(index + 1);
    }
  });
  return ids;
}

export function extractExcelArrays(xml: string, metadata: ReadonlySet<number>) {
  const entries: ExcelArray[] = [];
  if (!/\bt=["']array["']/.test(xml)) return entries;
  let anchor: IRange | undefined;
  let dynamic = false;
  scanXml(xml, entry => {
    if (!isPartTag(entry)) return;
    const { tag, depth } = entry;
    if (depth === 3 && tag.local === 'c') {
      anchor = parseRange(tag.attributes.r?.value);
      dynamic = metadata.has(Number(tag.attributes.cm?.value));
    }
    if (!anchor || depth !== 4 || tag.local !== 'f' || tag.attributes.t?.value !== 'array') return;
    const range = parseRange(tag.attributes.ref?.value);
    if (range && range.startRow === anchor.startRow && range.startColumn === anchor.startColumn) {
      entries.push({ range, dynamic });
    }
  });
  return entries;
}

export function applyExcelArrayCaches(book: IWorkbookData): IWorkbookData {
  const sheets = { ...book.sheets };
  for (const id of book.sheetOrder) {
    const sheet = book.sheets[id];
    let data: ArrayWorksheet['cellData'];
    const copiedRows = new Set<number>();
    for (const [r, cells] of Object.entries(sheet.cellData ?? {})) {
      for (const [c, cell] of Object.entries(cells as Record<string, ICellData | null>)) {
        const marker = excelArrayMarker(cell);
        if (!marker?.cache) continue;
        const { startRow, endRow, startColumn, endColumn } = marker.range;
        if (startRow !== Number(r) || startColumn !== Number(c)) continue;
        for (const [rowKey, cache] of Object.entries(marker.cache)) {
          const row = Number(rowKey);
          if (!Number.isSafeInteger(row) || row < startRow || row > endRow || !cache || typeof cache !== 'object') continue;
          for (const [columnKey, value] of Object.entries(cache)) {
            const column = Number(columnKey);
            if (!Number.isSafeInteger(column) || column < startColumn || column > endColumn || !value
              || !['number', 'string', 'boolean'].includes(typeof value.v)) continue;
            const actual = sheet.cellData?.[row]?.[column];
            if (actual?.v != null || actual?.f || actual?.si || actual?.p) continue;
            data ??= { ...sheet.cellData };
            if (!copiedRows.has(row)) {
              copiedRows.add(row);
              data[row] = { ...data[row] };
            }
            data[row][column] = { ...actual, v: value.v, t: value.t };
          }
        }
      }
    }
    if (data) sheets[id] = { ...sheet, cellData: data };
  }
  return { ...book, sheets };
}

export function loadExcelArrays(sheet: ArrayWorksheet, entries: ExcelArray[]) {
  const data = sheet.cellData ?? {};
  for (const entry of entries) {
    const { startRow, startColumn, endRow, endColumn } = entry.range;
    const anchor = data[startRow]?.[startColumn];
    if (!anchor?.f) continue;
    const cache: ArrayCache = {};
    let overlapsFormula = false;
    for (let row = startRow; row <= endRow; row++) {
      const source = data[row];
      if (!source) continue;
      for (const [key, cell] of Object.entries(source)) {
        const column = Number(key);
        if (!cell || column < startColumn || column > endColumn || row === startRow && column === startColumn) continue;
        if (cell.f || cell.si) overlapsFormula = true;
        if (cell.v !== undefined && cell.v !== null) (cache[row] ??= {})[column] = { v: cell.v, t: cell.t };
      }
    }
    if (overlapsFormula) continue;
    for (const [row, columns] of Object.entries(cache)) {
      for (const column of Object.keys(columns)) {
        const cell = data[Number(row)]?.[Number(column)];
        if (cell) { delete cell.v; delete cell.t; }
      }
    }
    setExcelArrayMarker(anchor, { ...entry, formula: anchor.f, cache });
  }
}

function metadataXml() {
  return xmlDeclaration + `<metadata xmlns="${spreadsheetNamespace}" xmlns:xda="${dynamicNamespace}">`
    + '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
    + `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="${dynamicExtension}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`
    + '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';
}

export async function writeExcelArrayMetadata(bytes: ArrayBuffer, anchors: ReadonlyMap<string, ReadonlySet<string>>) {
  if (!anchors.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const { name, path } of await worksheetParts(zip)) {
    const cells = anchors.get(name);
    if (!cells?.size) continue;
    const xml = await readPart(zip, path);
    const edits: { start: number; end: number; text: string }[] = [];
    scanXml(xml, entry => {
      if (entry.depth === 3 && isPartTag(entry) && entry.tag.local === 'c' && cells.has(entry.tag.attributes.r?.value ?? '')) {
        edits.push({ start: entry.start, end: entry.end, text: openingTagWithAttribute(entry, 'cm', '1') });
      }
    });
    if (edits.length !== cells.size) throw new Error('An Excel dynamic-array anchor was missing during export.');
    const output: string[] = [];
    let position = 0;
    for (const edit of edits) {
      output.push(xml.slice(position, edit.start), edit.text);
      position = edit.end;
    }
    output.push(xml.slice(position));
    zip.file(path, output.join(''));
  }
  zip.file('xl/metadata.xml', metadataXml());
  await addRelationship(zip, workbookPart, 'sheetMetadata', 'metadata.xml');
  const contentTypes = await readPart(zip, contentTypesPart);
  zip.file(contentTypesPart, addRootChildren(contentTypes, 'Types',
    '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>'));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
