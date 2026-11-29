import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import type { IWorkbookData } from '@univerjs/core';
import { isReferenceStrings, type IDefinedNameMapItem } from '@univerjs/engine-formula';
import { decodeExcelFormula, encodeExcelFormula } from './formulas/excel-syntax';
import { SCOPE_WORKBOOK_VALUE_DEFINED_NAME } from '@univerjs/sheets';

import { isPrintName, printNames, writePrintOptions } from './xlsx-print';
import { printSettings, printSettingsKey } from './print-settings';
import { readPart, spreadsheetNamespaces, workbookPart, xmlText } from './xlsx-package';
// Univer owns this snapshot resource. Its serializer and loader use a map keyed by name ID.
export const namesResource = 'SHEET_DEFINED_NAME_PLUGIN';

export type ExcelName = {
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
  const xml = await readPart(zip, workbookPart);
  return { zip, xml, parsed: readWorkbookXml(xml) };
}

/** ExcelJS expands defined cell ranges and discards formula definitions. Import this part separately. */
export async function extractDefinedNames(bytes: ArrayBuffer) {
  const { zip, xml, parsed } = await openWorkbookPart(bytes);
  if (!parsed.namesBlock) return { bytes, names: [], zip };
  const { start, end } = parsed.namesBlock;
  zip.file(workbookPart, xml.slice(0, start) + xml.slice(end));
  const workbookBytes = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return { bytes: workbookBytes, names: parsed.names, zip };
}

export function loadDefinedNames(book: IWorkbookData, entries: ExcelName[]): number {
  const names: IDefinedNameMapItem = {};
  const seen = new Set<string>();
  let omitted = 0;

  for (const entry of entries) {
    const sheetIndex = entry.localSheetId;
    const localSheetId = sheetIndex === undefined ? SCOPE_WORKBOOK_VALUE_DEFINED_NAME
      : /^\d+$/.test(sheetIndex) ? book.sheetOrder[Number(sheetIndex)] : undefined;
    const definition = decodeExcelFormula(entry.definition.replace(/^=/, ''));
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

export function definedNames(book: IWorkbookData) {
  const resource = book.resources?.find(item => item.name === namesResource);
  if (!resource?.data) return [];
  // The editor owns this resource. Refuse an invalid snapshot instead of dropping names from export.
  const names: unknown = JSON.parse(resource.data);
  if (!names || typeof names !== 'object' || Array.isArray(names)) throw new Error('Workbook names could not be exported.');

  const entries = Object.values(names);
  if (entries.some(name => !name || typeof name.name !== 'string' || typeof name.formulaOrRefString !== 'string')) {
    throw new Error('Workbook names could not be read.');
  }
  return entries as IDefinedNameMapItem[string][];
}

function serializedNames(book: IWorkbookData): string {
  return definedNames(book).flatMap(name => {
    const local = name.localSheetId === SCOPE_WORKBOOK_VALUE_DEFINED_NAME ? undefined : name.localSheetId;
    const index = local ? book.sheetOrder.indexOf(local) : -1;
    if (local && book.sheets[local]?.custom?.[printSettingsKey] && isPrintName({ name: name.name, definition: '', localSheetId: String(index) })) return [];
    if (local && index < 0) throw new Error(`The scope of the name "${name.name}" is no longer available.`);
    const scope = index >= 0 ? ` localSheetId="${index}"` : '';
    const hidden = name.hidden ? ' hidden="1"' : '';
    const comment = typeof name.comment === 'string' ? ` comment="${xmlText(name.comment)}"` : '';
    const formula = typeof name.formulaOrRefStringWithPrefix === 'string' && name.formulaOrRefStringWithPrefix
      ? name.formulaOrRefStringWithPrefix : name.formulaOrRefString;

    return `<definedName name="${xmlText(name.name)}"${scope}${hidden}${comment}>${xmlText(encodeExcelFormula(formula.replace(/^=/, '')))}</definedName>`;
  }).join('');
}

export async function writeWorkbookNamesAndPrintOptions(bytes: ArrayBuffer, book: IWorkbookData, queryNames: ExcelName[] = []): Promise<ArrayBuffer> {
  const pageNames = printNames(book).map(({ name, localSheetId, definition }) =>
    `<definedName name="${name}" localSheetId="${localSheetId}">${xmlText(definition)}</definedName>`).join('');
  const sources = queryNames.map(({ name, definition }) => `<definedName name="${xmlText(name)}">${xmlText(definition)}</definedName>`).join('');
  const names = serializedNames(book) + sources + pageNames;
  const gridlineSheets = new Set(book.sheetOrder.flatMap(id => {
    const sheet = book.sheets[id];
    return printSettings(sheet).gridlines ? [sheet.name ?? 'Sheet'] : [];
  }));
  if (!names && !gridlineSheets.size) return bytes;
  const { zip, xml, parsed } = await openWorkbookPart(bytes);
  if (names) {
    if (parsed.namesBlock || parsed.afterSheets === undefined) {
      throw new Error('Workbook XML did not have the expected structure for exporting defined names.');
    }
    const offset = parsed.afterSheets;
    zip.file(workbookPart, xml.slice(0, offset) + '<definedNames>' + names + '</definedNames>' + xml.slice(offset));
  }
  await writePrintOptions(zip, gridlineSheets);
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
