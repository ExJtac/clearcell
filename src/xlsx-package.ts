import { RANGE_TYPE, type IRange } from '@univerjs/core';
import { SaxesParser, type SaxesTagNS } from 'saxes';
import type JSZip from 'jszip';

export const workbookPart = 'xl/workbook.xml';
export const contentTypesPart = '[Content_Types].xml';
export const relationshipNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const contentTypeNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const officeRelationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const strictOfficeRelationshipNamespace = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
export const spreadsheetNamespaces = new Set([
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://purl.oclc.org/ooxml/spreadsheetml/main',
]);

export const xmlText = (value: string) => value.replace(/[&<>"'\r\n\t]/g, c => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;',
  '\r': '&#13;', '\n': '&#10;', '\t': '&#9;',
})[c]!);

export function xstring(value: string) {
  return xmlText(value.replace(/_x[\da-f]{4}_/gi, match => '_x005F_' + match.slice(1))
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, character => `_x${character.charCodeAt(0).toString(16).padStart(4, '0')}_`));
}

export const decodeXstring = (value: string) => value.replace(/_x([\da-f]{4})_/gi, (_match, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)));

export async function readPart(zip: JSZip, path: string): Promise<string> {
  const part = zip.file(path);
  if (!part) throw new Error(`The Excel package is missing ${path}.`);
  return part.async('string');
}

export type XmlTag = { tag: SaxesTagNS; depth: number; start: number; end: number };

export function scanXml(xml: string, visitor: (entry: XmlTag) => void, close?: (entry: XmlTag, end: number) => void,
  content?: (entry: XmlTag, text: string) => void): void {
  const parser = new SaxesParser({ xmlns: true });
  let depth = 0;
  const elements: XmlTag[] = [];
  parser.on('doctype', () => { throw new Error('Excel XML must not contain a document type.'); });
  parser.on('opentag', tag => {
    const entry = { tag, depth: depth++, start: xml.lastIndexOf('<', parser.position - 1), end: parser.position };
    if (close || content) elements.push(entry);
    visitor(entry);
  });
  parser.on('closetag', () => {
    depth--;
    if (close || content) {
      const entry = elements.pop()!;
      close?.(entry, parser.position);
    }
  });
  if (content) {
    const emit = (text: string) => { if (elements.length) content(elements.at(-1)!, text); };
    parser.on('text', emit);
    parser.on('cdata', emit);
  }
  parser.write(xml).close();
}

export function openingTagWithAttribute(entry: XmlTag, name: string, value: string): string {
  // Use the parsed attribute names and values, including namespace declarations.
  const attrs: Record<string, string> = Object.fromEntries(Object.values(entry.tag.attributes).map(attr => [attr.name, attr.value]));
  attrs[name] = value;
  const attributes = Object.entries(attrs).map(([key, content]) => ` ${key}="${xmlText(content)}"`).join('');
  return `<${entry.tag.name}${attributes}${entry.tag.isSelfClosing ? '/' : ''}>`;
}

export function patchTag(xml: string, entry: XmlTag, name: string, value: string): string {
  return xml.slice(0, entry.start) + openingTagWithAttribute(entry, name, value) + xml.slice(entry.end);
}

export function relationshipPart(path: string): string {
  const split = path.lastIndexOf('/') + 1;
  return path.slice(0, split) + '_rels/' + path.slice(split) + '.rels';
}

export function resolvePart(path: string, target: string): string {
  if (!target || target.includes('\\') || target.startsWith('//') || /^[a-z][a-z\d+.-]*:/i.test(target) || /[?#]/.test(target)) {
    throw new Error('An Excel part has an invalid internal relationship target.');
  }
  const resolved = new URL(target, `https://clearcell.invalid/${path}`);
  const part = decodeURIComponent(resolved.pathname.slice(1));
  if (!part || part.split('/').some(segment => !segment || segment === '.' || segment === '..' || segment.includes('\\'))) {
    throw new Error('An Excel part has an invalid internal relationship target.');
  }
  return part;
}

export type Relationship = { id: string; type: string; target: string; mode?: string };

export function readRelationships(xml: string): Relationship[] {
  const relationships: Relationship[] = [];
  const ids = new Set<string>();
  scanXml(xml, ({ tag, depth }) => {
    if (depth !== 1 || tag.uri !== relationshipNamespace || tag.local !== 'Relationship') return;
    const { Id, Type, Target, TargetMode } = tag.attributes;
    if (!Id?.value || !Type?.value || !Target?.value || ids.has(Id.value)) {
      throw new Error('An Excel part has an invalid relationship.');
    }
    ids.add(Id.value);
    relationships.push({ id: Id.value, type: Type.value, target: Target.value, mode: TargetMode?.value });
  });
  return relationships;
}

export function addRootChildren(xml: string, root: string, children: string): string {
  let entry: XmlTag | undefined;
  scanXml(xml, tag => { if (tag.depth === 0 && tag.tag.local === root) entry = tag; });
  if (!entry) throw new Error(`The Excel package has an invalid ${root} part.`);
  if (entry.tag.isSelfClosing) {
    return xml.slice(0, entry.end - 2) + '>' + children + `</${entry.tag.name}>` + xml.slice(entry.end);
  }
  // Saxes already confirmed well-formed XML. Find the closing root after its opening tag.
  const close = xml.lastIndexOf(`</${entry.tag.name}`);
  if (close < entry.end) throw new Error(`The Excel package has an invalid ${root} part.`);
  return xml.slice(0, close) + children + xml.slice(close);
}

export const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const spreadsheetNamespace = [...spreadsheetNamespaces][0];
const officeNamespaces = [officeRelationshipNamespace, strictOfficeRelationshipNamespace];

export const isPartTag = (entry: XmlTag) => spreadsheetNamespaces.has(entry.tag.uri);
export const relationshipId = (entry: XmlTag) =>
  Object.values(entry.tag.attributes).find(attribute => attribute.local === 'id' && officeNamespaces.includes(attribute.uri))?.value;
export const relationType = (relation: Relationship, type: string) => officeNamespaces.some(namespace => relation.type === namespace + '/' + type);

export async function relationships(zip: JSZip, from: string): Promise<Relationship[]> {
  const part = zip.file(relationshipPart(from));
  return part ? readRelationships(await part.async('string')) : [];
}

export function target(from: string, relation: Relationship): string {
  if (relation.mode && relation.mode !== 'Internal') throw new Error('An Excel relationship points outside the workbook.');
  return resolvePart(from, relation.target);
}

export async function addRelationship(zip: JSZip, part: string, name: string, location: string, mode?: 'External') {
  const path = relationshipPart(part);
  const existing = zip.file(path);
  const xml = existing ? await existing.async('string') : xmlDeclaration + `<Relationships xmlns="${relationshipNamespace}"/>`;
  const ids = new Set(readRelationships(xml).map(relation => relation.id));
  let index = 1;
  while (ids.has(`rId${index}`)) index++;
  const id = `rId${index}`;
  zip.file(path, addRootChildren(xml, 'Relationships', `<Relationship Id="${id}" Type="${officeRelationshipNamespace}/${name}" Target="${xmlText(location)}"${mode ? ` TargetMode="${mode}"` : ''}/>`));
  return id;
}

export async function workbookStructure(zip: JSZip) {
  const xml = await readPart(zip, workbookPart);
  const sheets = new Map<string, string>();
  const caches = new Map<string, string>();
  scanXml(xml, entry => {
    if (!isPartTag(entry) || entry.depth !== 2) return;
    const id = relationshipId(entry);
    if (!id) return;
    if (entry.tag.local === 'sheet') {
      const name = entry.tag.attributes.name?.value;
      if (name) sheets.set(name, id);
    } else if (entry.tag.local === 'pivotCache') {
      const cacheId = entry.tag.attributes.cacheId?.value;
      if (cacheId !== undefined) caches.set(cacheId, id);
    }
  });
  return { sheets, caches, xml, relations: await relationships(zip, workbookPart) };
}

export async function worksheetParts(zip: JSZip) {
  const { sheets, relations } = await workbookStructure(zip);
  const worksheetRelations = new Map(relations.filter(relation => relationType(relation, 'worksheet')).map(relation => [relation.id, relation]));
  return [...sheets].flatMap(([name, id]) => {
    const relation = worksheetRelations.get(id);
    return relation ? [{ name, path: target(workbookPart, relation) }] : [];
  });
}

export const maxColumns = 16_384;
export const maxRows = 1_048_576;

export function parseRange(ref: string | undefined): IRange | undefined {
  const match = /^(\$?[A-Z]{1,3})(\$?[1-9]\d{0,6})(?::(\$?[A-Z]{1,3})(\$?[1-9]\d{0,6}))?$/i.exec(ref ?? '');
  if (!match) return undefined;
  const column = (part: string) => [...part.toUpperCase().replace('$', '')].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
  const row = (part: string) => Number(part.replace('$', '')) - 1;
  const startRow = row(match[2]);
  const endRow = row(match[4] ?? match[2]);
  const startColumn = column(match[1]);
  const endColumn = column(match[3] ?? match[1]);
  if (startRow > endRow || startColumn > endColumn || endRow >= maxRows || endColumn >= maxColumns) return undefined;
  return { startRow, endRow, startColumn, endColumn };
}

export function parseSqref(source: string | undefined): IRange[] | undefined {
  if (!source?.trim()) return undefined;
  const ranges: IRange[] = [];
  for (const token of source.trim().split(/\s+/)) {
    const range = parseRange(token);
    if (!range) return undefined;
    const allRows = range.startRow === 0 && range.endRow === maxRows - 1;
    const allColumns = range.startColumn === 0 && range.endColumn === maxColumns - 1;
    if (allRows || allColumns) range.rangeType = allRows && allColumns ? RANGE_TYPE.ALL : allRows ? RANGE_TYPE.COLUMN : RANGE_TYPE.ROW;
    ranges.push(range);
  }
  return ranges;
}

export function sqrefRange(range: IRange): string {
  const allRows = range.rangeType === RANGE_TYPE.COLUMN || range.rangeType === RANGE_TYPE.ALL;
  const allColumns = range.rangeType === RANGE_TYPE.ROW || range.rangeType === RANGE_TYPE.ALL;
  const startRow = allRows ? 0 : range.startRow;
  const endRow = allRows ? maxRows - 1 : range.endRow;
  const startColumn = allColumns ? 0 : range.startColumn;
  const endColumn = allColumns ? maxColumns - 1 : range.endColumn;
  if (![startRow, endRow, startColumn, endColumn].every(Number.isInteger)
    || startRow < 0 || startColumn < 0 || endRow < startRow || endColumn < startColumn
    || endRow >= maxRows || endColumn >= maxColumns) {
    throw new Error('A worksheet rule uses a range outside Excel’s worksheet limits.');
  }
  const first = cellReference(startRow, startColumn);
  return startRow === endRow && startColumn === endColumn ? first : first + ':' + cellReference(endRow, endColumn);
}

export function cellReference(row: number, column: number) {
  let number = column + 1;
  let name = '';
  while (number) {
    number--;
    name = String.fromCharCode(number % 26 + 65) + name;
    number = Math.floor(number / 26);
  }
  return name + (row + 1);
}

export function reference(range: IRange) {
  return `${cellReference(range.startRow, range.startColumn)}:${cellReference(range.endRow, range.endColumn)}`;
}

export const cellCount = (range: IRange) => (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
