import type { IRange } from '@univerjs/core';
import type JSZip from 'jszip';
import {
  addRootChildren, officeRelationshipNamespace, readPart, readRelationships, relationshipNamespace,
  relationshipPart, resolvePart, scanXml, spreadsheetNamespaces, strictOfficeRelationshipNamespace,
  workbookPart, xmlText, type Relationship, type XmlTag,
} from '../xlsx-package';

export const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const spreadsheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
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
  if (relation.mode && relation.mode !== 'Internal') throw new Error('An Excel pivot relationship points outside the workbook.');
  return resolvePart(from, relation.target);
}

export async function addRelationship(zip: JSZip, part: string, name: string, location: string) {
  const path = relationshipPart(part);
  const existing = zip.file(path);
  const xml = existing ? await existing.async('string') : xmlDeclaration + `<Relationships xmlns="${relationshipNamespace}"/>`;
  const ids = new Set(readRelationships(xml).map(relation => relation.id));
  let index = 1;
  while (ids.has(`rId${index}`)) index++;
  const id = `rId${index}`;
  zip.file(path, addRootChildren(xml, 'Relationships', `<Relationship Id="${id}" Type="${officeRelationshipNamespace}/${name}" Target="${xmlText(location)}"/>`));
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

export const maxColumns = 16_384;
export const maxRows = 1_048_576;
export const maxPivotCells = 250_000;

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

export function reference(range: IRange) {
  const column = (index: number) => {
    let number = index + 1;
    let name = '';
    while (number) {
      number--;
      name = String.fromCharCode(number % 26 + 65) + name;
      number = Math.floor(number / 26);
    }
    return name;
  };
  return `${column(range.startColumn)}${range.startRow + 1}:${column(range.endColumn)}${range.endRow + 1}`;
}

export const cellCount = (range: IRange) => (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
