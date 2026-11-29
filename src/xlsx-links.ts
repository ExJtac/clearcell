import { CellValueType, CustomRangeType, RichTextBuilder, type ICellData, type IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import { cellText } from './model';
import { definedNames } from './xlsx-names';
import { addRelationship, addRootChildren, cellReference, isPartTag, officeRelationshipNamespace, parseRange, readPart, relationshipId,
  relationships, relationType, scanXml, sqrefRange, worksheetParts, xstring } from './xlsx-package';

const deferredLinkKey = 'clearcellUnresolvedExcelLink';
type ExcelLink = { target: string; location?: string; tooltip?: string; display?: string };

function webLink(address: string) {
  try {
    return ['http:', 'https:', 'mailto:'].includes(new URL(address).protocol);
  } catch {
    return false;
  }
}

function internalPayload(address: string, book: IWorkbookData, sourceId: string) {
  const at = address.lastIndexOf('!');
  if (at < 0 && !parseRange(address)) {
    const item = definedNames(book).find(name => name.name.toUpperCase() === address.toUpperCase()
      && (!name.localSheetId || name.localSheetId === sourceId || !book.sheets[name.localSheetId]));
    return item && '#' + new URLSearchParams({ rangeid: item.id }).toString();
  }
  const prefix = address.slice(0, at);
  const name = prefix.startsWith("'") && prefix.endsWith("'") ? prefix.slice(1, -1).replaceAll("''", "'") : prefix;
  const sheetId = at < 0 ? sourceId : book.sheetOrder.find(id => book.sheets[id].name?.toUpperCase() === name.toUpperCase());
  const range = parseRange(address.slice(at + 1));
  return sheetId && range ? '#' + new URLSearchParams({ gid: sheetId, range: sqrefRange(range) }).toString() : undefined;
}

function fromExcel(link: ExcelLink, cell: ICellData, book: IWorkbookData, id: string) {
  const inside = link.location && (!link.target || link.target === link.location || link.target === '#' + link.location)
    ? link.location : link.target.startsWith('#') ? link.target.slice(1) : undefined;
  const payload = inside ? internalPayload(inside, book, id) : webLink(link.target) ? link.target + (link.location ? '#' + link.location : '') : undefined;
  const text = String(cellText(cell) || link.display || inside || link.target);
  if (!payload || cell.f || !text) {
    (cell.custom ??= {})[deferredLinkKey] = link;
    return;
  }
  const body = RichTextBuilder.create().text(text).setLink(0, text.length, payload).getData();
  const range = body.body?.customRanges?.[0];
  if (range && link.tooltip) range.properties = { ...range.properties, tooltip: link.tooltip };
  cell.p = body;
  cell.v = text;
  cell.t = CellValueType.STRING;
}

export async function loadExcelLinks(zip: JSZip, book: IWorkbookData) {
  const sheets = new Map(book.sheetOrder.map(id => [book.sheets[id].name, id]));
  for (const { name, path } of await worksheetParts(zip)) {
    const id = sheets.get(name);
    if (!id) continue;
    const links = new Map((await relationships(zip, path)).filter(item => relationType(item, 'hyperlink')).map(item => [item.id, item.target]));
    const sheet = book.sheets[id];
    scanXml(await readPart(zip, path), entry => {
      if (entry.depth !== 2 || entry.tag.local !== 'hyperlink' || !isPartTag(entry)) return;
      const attrs = entry.tag.attributes;
      const range = parseRange(attrs.ref?.value);
      const linkId = relationshipId(entry);
      const target = linkId ? links.get(linkId) ?? '' : '';
      const location = attrs.location?.value;
      if (!range || !target && !location) return;
      const rows = (sheet.cellData ??= {});
      const row = (rows[range.startRow] ??= {});
      const cell = (row[range.startColumn] ??= {});
      fromExcel({ target, location, tooltip: attrs.tooltip?.value, display: attrs.display?.value }, cell, book, id);
      sheet.rowCount = Math.max(sheet.rowCount ?? 0, range.startRow + 1);
      sheet.columnCount = Math.max(sheet.columnCount ?? 0, range.startColumn + 1);
    });
  }
}

function toExcel(cell: ICellData, book: IWorkbookData): ExcelLink | undefined {
  const range = cell.p?.body?.customRanges?.find(item => item.rangeType === CustomRangeType.HYPERLINK);
  const props = range?.properties;
  const address = props?.url;
  if (typeof address === 'string') {
    const tooltip = typeof props?.tooltip === 'string' && props.tooltip ? props.tooltip : undefined;
    if (webLink(address)) return { target: address, tooltip };
    if (address.startsWith('#')) {
      const params = new URLSearchParams(address.slice(1));
      const nameId = params.get('rangeid');
      const name = nameId && definedNames(book).find(item => item.id === nameId)?.name;
      if (name) return { target: '', location: name, tooltip };
      const id = params.get('gid');
      const sheet = id && book.sheets[id];
      if (sheet && typeof sheet.name === 'string') {
        const raw = params.get('range');
        const ref = raw ? parseRange(raw) : undefined;
        if (!raw || ref) return { target: '', location: `'${sheet.name.replaceAll("'", "''")}'!${ref ? sqrefRange(ref) : 'A1'}`, tooltip };
      }
    }
    return undefined;
  }
  const link = cell.custom?.[deferredLinkKey] as Partial<ExcelLink> | undefined;
  if (link && typeof link.target === 'string' && [link.location, link.tooltip, link.display].every(value => value === undefined || typeof value === 'string')
    && (link.target || link.location) && !/^(?:javascript|data|vbscript):/i.test(link.target.trim())) return link as ExcelLink;
  return undefined;
}

const afterLinks = new Set(['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
  'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture',
  'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);

export async function writeExcelLinks(bytes: ArrayBuffer, book: IWorkbookData) {
  const bySheet = new Map<string, { ref: string; link: ExcelLink }[]>();
  for (const id of book.sheetOrder) {
    const sheet = book.sheets[id];
    const found = [];
    for (const [r, row] of Object.entries(sheet.cellData ?? {})) for (const [c, cell] of Object.entries(row)) {
      if (!cell) continue;
      const link = toExcel(cell, book);
      if (link) found.push({ ref: cellReference(Number(r), Number(c)), link });
    }
    if (found.length) bySheet.set(sheet.name ?? 'Sheet', found);
  }
  if (!bySheet.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const { name, path } of await worksheetParts(zip)) {
    const links = bySheet.get(name);
    if (!links) continue;
    const children = [];
    for (const { ref, link } of links) {
      const id = link.target ? await addRelationship(zip, path, 'hyperlink', link.target, 'External') : undefined;
      const attributes = ([['location', link.location], ['tooltip', link.tooltip], ['display', link.display]] as const)
        .flatMap(([name, value]) => value ? [` ${name}="${xstring(value)}"`] : []).join('');
      children.push(`<hyperlink ref="${ref}"${id ? ` r:id="${id}"` : ''}${attributes}/>`);
    }
    const tag = `<hyperlinks xmlns:r="${officeRelationshipNamespace}">${children.join('')}</hyperlinks>`;
    const xml = await readPart(zip, path);
    let following: number | undefined;
    scanXml(xml, entry => {
      if (entry.depth === 1 && isPartTag(entry) && afterLinks.has(entry.tag.local)) following ??= entry.start;
    });
    zip.file(path, following === undefined ? addRootChildren(xml, 'worksheet', tag)
      : xml.slice(0, following) + tag + xml.slice(following));
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
