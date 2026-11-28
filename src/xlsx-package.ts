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

export async function readPart(zip: JSZip, path: string): Promise<string> {
  const part = zip.file(path);
  if (!part) throw new Error(`The Excel package is missing ${path}.`);
  return part.async('string');
}

export type XmlTag = { tag: SaxesTagNS; depth: number; start: number; end: number };

export function scanXml(xml: string, visitor: (entry: XmlTag) => void): void {
  const parser = new SaxesParser({ xmlns: true });
  let depth = 0;
  parser.on('doctype', () => { throw new Error('Excel XML must not contain a document type.'); });
  parser.on('opentag', tag => {
    visitor({ tag, depth: depth++, start: xml.lastIndexOf('<', parser.position - 1), end: parser.position });
  });
  parser.on('closetag', () => { depth--; });
  parser.write(xml).close();
}

export function patchTag(xml: string, entry: XmlTag, name: string, value: string): string {
  // Use the parsed attribute names and values, including namespace declarations.
  const attrs: Record<string, string> = Object.fromEntries(Object.values(entry.tag.attributes).map(attr => [attr.name, attr.value]));
  attrs[name] = value;
  const attributes = Object.entries(attrs).map(([key, content]) => ` ${key}="${xmlText(content)}"`).join('');
  const openTag = `<${entry.tag.name}${attributes}${entry.tag.isSelfClosing ? '/' : ''}>`;
  return xml.slice(0, entry.start) + openTag + xml.slice(entry.end);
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
