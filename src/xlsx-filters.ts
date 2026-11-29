import { Styles, Worksheet, type IWorkbookData } from '@univerjs/core';
import { CustomFilterOperator, FilterModel, SHEET_FILTER_SNAPSHOT_ID, type IAutoFilter, type ICustomFilter, type IFilterColumn } from '@univerjs/preset-sheets-filter';
import JSZip from 'jszip';
import { children, elements, sub, type XmlElement } from './xlsx-elements';
import { decodeXstring, isPartTag, parseRange, patchTag, readPart, relationshipPart, relationships, relationType, scanXml, sqrefRange, target, worksheetParts, xstring, type XmlTag } from './xlsx-package';

type WorksheetFilters = Record<string, IAutoFilter>;
const operators = new Set<string>(Object.values(CustomFilterOperator));
const isNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const enabled = (value: string | undefined) => value === '1' || value === 'true';

// ExcelJS rejects valid table filter criteria it cannot model. The original package remains available
// to retrieve the filter. Keep the table range and filter button settings in the package it reads.
export async function prepareExcelJsTables(zip: JSZip) {
  let omitted = 0;
  let normalized = false;
  for (const { path } of await worksheetParts(zip)) {
    const targets = new Map((await relationships(zip, path)).filter(relation => relationType(relation, 'table') && relation.mode !== 'External')
      .flatMap(relation => {
        const part = target(path, relation);
        // ExcelJS indexes ordinary table parts by their worksheet-relative package paths.
        const name = /^xl\/tables\/([^/]+\.xml)$/.exec(part)?.[1];
        const relative = name && `../tables/${name}`;
        return relative && relation.target !== relative ? [[relation.id, relative] as const] : [];
      }));
    if (!targets.size) continue;
    const rels = relationshipPart(path);
    const xml = await readPart(zip, rels);
    const tags: [XmlTag, string][] = [];
    scanXml(xml, entry => {
      const replacement = entry.depth === 1 && targets.get(entry.tag.attributes.Id?.value);
      if (replacement) tags.push([entry, replacement]);
    });
    let readable = xml;
    for (const [entry, relative] of tags.reverse()) readable = patchTag(readable, entry, 'Target', relative);
    zip.file(rels, readable);
    normalized = true;
  }
  const criteria = new Set(['iconFilter', 'colorFilter', 'dynamicFilter', 'top10', 'sortState']);
  for (const path of Object.keys(zip.files).filter(name => /^xl\/tables\/table\d+\.xml$/.test(name))) {
    let xml = await readPart(zip, path);
    if (!/<(?:[\w.-]+:)?(?:iconFilter|colorFilter|dynamicFilter|top10|sortState)[\s/>]/.test(xml)) continue;
    const removals: { start: number; end: number }[] = [];
    let filter: XmlTag | undefined;
    let remove: XmlTag | undefined;
    scanXml(xml, entry => {
      if (!isPartTag(entry)) return;
      if (entry.depth === 1 && entry.tag.local === 'autoFilter') filter = entry;
      if (filter && entry.depth >= 2 && !remove && criteria.has(entry.tag.local)) remove = entry;
    }, (entry, end) => {
      if (entry === remove) {
        removals.push({ start: entry.start, end });
        remove = undefined;
      }
      if (entry === filter) filter = undefined;
    });
    for (const { start, end } of removals.reverse()) xml = xml.slice(0, start) + xml.slice(end);
    if (removals.length) zip.file(path, xml);
    omitted += removals.length;
  }
  return { omitted, changed: normalized || omitted > 0 };
}

function criterion(entry: XmlElement, colId: number): IFilterColumn | undefined {
  const values = sub(entry, 'filters');
  if (values && values.children.every(item => item.name === 'filter' && item.namespace === values.namespace && typeof item.attributes.val === 'string')) {
    return { colId, filters: {
      ...(enabled(values.attributes.blank) ? { blank: true } : {}),
      filters: children(values, 'filter').map(child => decodeXstring(child.attributes.val)),
    } };
  }
  const custom = sub(entry, 'customFilters');
  const list = custom && children(custom, 'customFilter');
  if (!list || list.length < 1 || list.length > 2) return undefined;
  const checked = list.map(item => {
    const { operator, val } = item.attributes;
    if (val === undefined || (operator !== undefined && !operators.has(operator))) return undefined;
    const text = decodeXstring(val);
    const parsed = isNumber.test(text) ? Number(text) : NaN;
    if (Number.isFinite(parsed)) return { val: parsed, operator: (operator ?? 'equal') as CustomFilterOperator };
    if (operator === undefined || operator === 'equal') return { val: text };
    return operator === 'notEqual' ? { val: text, operator: CustomFilterOperator.NOT_EQUALS } : undefined;
  });
  if (!checked[0] || (checked.length === 2 && !checked[1])) return undefined;
  const customFilters: [ICustomFilter] | [ICustomFilter, ICustomFilter] = checked[1] ? [checked[0], checked[1]] : [checked[0]];
  return { colId, customFilters: { ...(enabled(custom.attributes.and) ? { and: 1 } : {}), customFilters } };
}

export function readAutoFilter(filter: XmlElement | undefined): { options?: IAutoFilter; omitted: number } {
  if (!filter) return { omitted: 0 };
  const range = parseRange(filter.attributes.ref);
  if (!range) return { omitted: 1 };
  let omitted = 0;
  const filterColumns: IFilterColumn[] = [];
  const seen = new Set<number>();
  for (const entry of children(filter, 'filterColumn')) {
    if (entry.attributes.showButton === '0' || entry.attributes.showButton === 'false' || enabled(entry.attributes.hiddenButton)) omitted++;
    if (!entry.children.length) continue;
    const column = Number(entry.attributes.colId);
    const index = range.startColumn + column;
    const rule = Number.isInteger(column) && column >= 0 && index <= range.endColumn && !seen.has(index) ? criterion(entry, index) : undefined;
    if (rule) {
      seen.add(index);
      filterColumns.push(rule);
    } else omitted++;
  }
  return { options: { ref: range, filterColumns }, omitted };
}

export function loadExcelFilters(book: IWorkbookData, worksheetXml: Map<string, string>) {
  if (!worksheetXml.size) return 0;
  const filters: WorksheetFilters = {};
  const styles = new Styles(book.styles);
  let omitted = 0;
  for (const id of book.sheetOrder) {
    const sheet = book.sheets[id];
    const source = worksheetXml.get(sheet.name ?? 'Sheet');
    if (!source) continue;
    const filter = sub(elements(source, new Set(['autoFilter'])), 'autoFilter');
    if (!filter) continue;
    const { options, omitted: unsupported } = readAutoFilter(filter);
    omitted += unsupported;
    if (!options) continue;
    if (options.filterColumns?.length) {
      // Distinguish rows hidden by the imported criteria from rows hidden independently.
      // Use the same filter model as the editor so clearing a filter can reveal the right rows.
      const worksheet = new Worksheet(book.id, sheet, styles);
      const model = FilterModel.deserialize(book.id, id, worksheet, options);
      try {
        options.cachedFilteredOut = [...model.filteredOutRows].sort((a, b) => a - b);
        for (const row of options.cachedFilteredOut) {
          const metadata = sheet.rowData?.[row];
          if (metadata?.hd === 1) metadata.hd = 0;
        }
      } finally {
        model.dispose();
      }
    }
    filters[id] = options;
  }
  if (Object.keys(filters).length) (book.resources ??= []).push({ name: SHEET_FILTER_SNAPSHOT_ID, data: JSON.stringify(filters) });
  return omitted;
}

export function workbookFilters(book: IWorkbookData): WorksheetFilters {
  const resource = book.resources?.find(item => item.name === SHEET_FILTER_SNAPSHOT_ID);
  return resource?.data ? JSON.parse(resource.data) as WorksheetFilters : {};
}

export function supportsExcelFilter(filter: IAutoFilter) {
  return (filter.filterColumns ?? []).every(column => !column.colorFilters);
}

export function filterXml(filter: IAutoFilter, includeEmpty = false) {
  const { ref } = filter;
  const parts = (filter.filterColumns ?? []).flatMap(column => {
    const offset = column.colId - ref.startColumn;
    if (!Number.isInteger(offset) || offset < 0 || column.colId > ref.endColumn) return [];
    const flags = column.filters;
    const custom = column.customFilters;
    if (!flags && !custom) return [];
    const criteria = flags
      ? `<filters${flags.blank ? ' blank="1"' : ''}>${(flags.filters ?? []).map(value => `<filter val="${xstring(value)}"/>`).join('')}</filters>`
      : `<customFilters${custom?.and ? ' and="1"' : ''}>${custom?.customFilters.map(item => `<customFilter operator="${xstring(item.operator ?? 'equal')}" val="${xstring(String(item.val))}"/>`).join('') ?? ''}</customFilters>`;
    return [`<filterColumn colId="${offset}">${criteria}</filterColumn>`];
  });
  if (parts.length) return `<autoFilter ref="${sqrefRange(ref)}">${parts.join('')}</autoFilter>`;
  return includeEmpty ? `<autoFilter ref="${sqrefRange(ref)}"/>` : undefined;
}

export async function writeExcelFilters(bytes: ArrayBuffer, book: IWorkbookData, filters: WorksheetFilters) {
  const byName = new Map(book.sheetOrder.flatMap(id => {
    const filter = filters[id];
    const xml = filter && supportsExcelFilter(filter) && filterXml(filter);
    return xml ? [[book.sheets[id].name ?? 'Sheet', xml] as const] : [];
  }));
  if (!byName.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  for (const { name, path } of await worksheetParts(zip)) {
    const content = byName.get(name);
    if (!content) continue;
    const xml = await readPart(zip, path);
    let start: number | undefined;
    let end: number | undefined;
    scanXml(xml, entry => {
      if (entry.depth === 1 && entry.tag.local === 'autoFilter' && isPartTag(entry)) start = entry.start;
    }, (entry, close) => { if (entry.start === start) end = close; });
    if (start === undefined || end === undefined) throw new Error('The Excel worksheet is missing its filter range.');
    zip.file(path, xml.slice(0, start) + content + xml.slice(end));
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
