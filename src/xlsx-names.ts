import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import type { IWorkbookData } from '@univerjs/core';
import { isReferenceStrings, type IDefinedNameMapItem } from '@univerjs/engine-formula';
import { SCOPE_WORKBOOK_VALUE_DEFINED_NAME } from '@univerjs/sheets';

const workbookPart = 'xl/workbook.xml';
// Univer owns this snapshot resource. Its serializer and loader use a map keyed by name ID.
export const namesResource = 'SHEET_DEFINED_NAME_PLUGIN';

type ExcelName = {
  name: string;
  definition: string;
  localSheetId?: string;
  comment?: string;
  hidden?: boolean;
};

type WorkbookXml = {
  names: ExcelName[];
  namesBlock?: { start: number; end: number };
  afterSheets?: number;
};

/** Read workbook children with namespace-aware XML parsing. Cell areas are never expanded. */
function readWorkbookXml(xml: string): WorkbookXml {
  const result: WorkbookXml = { names: [] };
  const parser = new SaxesParser({ xmlns: true });
  const spreadsheetNamespaces = new Set([
    'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'http://purl.oclc.org/ooxml/spreadsheetml/main',
  ]);
  const path: string[] = [];
  let namesStart: number | undefined;
  let name: ExcelName | undefined;

  parser.on('doctype', () => { throw new Error('Workbook XML must not contain a document type.'); });
  parser.on('opentag', tag => {
    path.push(spreadsheetNamespaces.has(tag.uri) ? tag.local : '');
    if (path.join('/') === 'workbook/definedNames') {
      if (result.namesBlock) throw new Error('Workbook has conflicting defined-name sections.');
      namesStart = xml.lastIndexOf('<', parser.position - 1);
    }
    if (path.join('/') === 'workbook/definedNames/definedName') {
      const attr = (key: string) => tag.attributes[key]?.value;
      name = {
        name: attr('name') ?? '',
        definition: '',
        localSheetId: attr('localSheetId'),
        comment: attr('comment'),
        hidden: attr('hidden') === '1' || attr('hidden') === 'true',
      };
    }
  });
  parser.on('text', text => { if (name) name.definition += text; });
  parser.on('cdata', text => { if (name) name.definition += text; });
  parser.on('closetag', () => {
    const current = path.join('/');
    if (current === 'workbook/definedNames/definedName' && name) {
      result.names.push(name);
      name = undefined;
    }
    if (current === 'workbook/definedNames' && namesStart !== undefined) {
      result.namesBlock = { start: namesStart, end: parser.position };
      namesStart = undefined;
    }
    if (current === 'workbook/sheets') result.afterSheets = parser.position;
    path.pop();
  });
  parser.write(xml).close();
  return result;
}

async function openWorkbookPart(bytes: ArrayBuffer) {
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file(workbookPart);
  if (!part) throw new Error('The XLSX workbook part is missing.');
  const xml = await part.async('string');
  return { zip, xml, parsed: readWorkbookXml(xml) };
}

/** ExcelJS expands defined cell ranges and discards formula definitions. Import this part separately. */
export async function extractDefinedNames(bytes: ArrayBuffer) {
  const { zip, xml, parsed } = await openWorkbookPart(bytes);
  if (!parsed.namesBlock) return { bytes, names: [] };
  const { start, end } = parsed.namesBlock;
  zip.file(workbookPart, xml.slice(0, start) + xml.slice(end));
  const workbookBytes = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return { bytes: workbookBytes, names: parsed.names };
}

export function loadDefinedNames(book: IWorkbookData, entries: ExcelName[]): number {
  const names: IDefinedNameMapItem = {};
  const seen = new Set<string>();
  let omitted = 0;

  for (const entry of entries) {
    const sheetIndex = entry.localSheetId;
    const localSheetId = sheetIndex === undefined ? SCOPE_WORKBOOK_VALUE_DEFINED_NAME
      : /^\d+$/.test(sheetIndex) ? book.sheetOrder[Number(sheetIndex)] : undefined;
    const definition = entry.definition.replace(/^=/, '');
    const key = JSON.stringify([localSheetId, entry.name.toUpperCase()]);
    if (!entry.name || !definition.trim() || !localSheetId || seen.has(key)) {
      omitted++;
      continue;
    }
    seen.add(key);
    const id = crypto.randomUUID();
    names[id] = {
      id,
      name: entry.name,
      formulaOrRefString: isReferenceStrings(definition) ? definition : `=${definition}`,
      localSheetId,
      comment: entry.comment,
      hidden: entry.hidden,
    };
  }
  if (Object.keys(names).length) {
    book.resources = [...(book.resources ?? []), { name: namesResource, data: JSON.stringify(names) }];
  }
  return omitted;
}

const xmlText = (value: string) => value.replace(/[&<>"'\r\n\t]/g, c => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;',
  '\r': '&#13;', '\n': '&#10;', '\t': '&#9;',
})[c]!);

function serializedNames(book: IWorkbookData): string {
  const resource = book.resources?.find(item => item.name === namesResource);
  if (!resource?.data) return '';
  // The editor owns this resource. Refuse an invalid snapshot instead of dropping names from export.
  const names: unknown = JSON.parse(resource.data);
  if (!names || typeof names !== 'object' || Array.isArray(names)) throw new Error('Workbook names could not be exported.');

  return Object.values(names).map(name => {
    if (!name || typeof name.name !== 'string' || typeof name.formulaOrRefString !== 'string') {
      throw new Error('Workbook names could not be exported.');
    }
    const local = name.localSheetId && name.localSheetId !== SCOPE_WORKBOOK_VALUE_DEFINED_NAME;
    const index = local ? book.sheetOrder.indexOf(name.localSheetId) : -1;
    if (local && index < 0) throw new Error(`The scope of the name "${name.name}" is no longer available.`);
    const scope = index >= 0 ? ` localSheetId="${index}"` : '';
    const hidden = name.hidden ? ' hidden="1"' : '';
    const comment = typeof name.comment === 'string' ? ` comment="${xmlText(name.comment)}"` : '';
    const formula = typeof name.formulaOrRefStringWithPrefix === 'string' && name.formulaOrRefStringWithPrefix
      ? name.formulaOrRefStringWithPrefix : name.formulaOrRefString;

    return `<definedName name="${xmlText(name.name)}"${scope}${hidden}${comment}>${xmlText(formula.replace(/^=/, ''))}</definedName>`;
  }).join('');
}

export async function writeDefinedNames(bytes: ArrayBuffer, book: IWorkbookData): Promise<ArrayBuffer> {
  const names = serializedNames(book);
  if (!names) return bytes;
  const { zip, xml, parsed } = await openWorkbookPart(bytes);
  if (parsed.namesBlock || parsed.afterSheets === undefined) {
    throw new Error('Workbook XML did not have the expected structure for exporting defined names.');
  }
  const offset = parsed.afterSheets;
  zip.file(workbookPart, xml.slice(0, offset) + '<definedNames>' + names + '</definedNames>' + xml.slice(offset));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
