import type { IWorkbookData } from '@univerjs/core';
import type JSZip from 'jszip';
import { chartSheetKey, type ChartAnchor, type ChartLegend, type ChartMarker, type ChartPoint, type ChartReference, type ChartSeries, type ChartSpec, type ChartType, type ChartVector } from '../charts';
import { decodeXstring, isPartTag, maxColumns, maxRows, officeRelationshipNamespace, parseRange, readPart, relationshipId, relationships, relationType, scanXml, strictOfficeRelationshipNamespace, target, workbookPart, workbookStructure, worksheetParts } from '../xlsx-package';

export const chartNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const drawingNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const artNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const chartNamespaces = new Set([chartNamespace, 'http://purl.oclc.org/ooxml/drawingml/chart']);
const drawingNamespaces = new Set([drawingNamespace, 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing']);
const artNamespaces = new Set([artNamespace, 'http://purl.oclc.org/ooxml/drawingml/main']);
const relationNamespaces = new Set([officeRelationshipNamespace, strictOfficeRelationshipNamespace]);
type Element = { name: string; namespace: string; attributes: Record<string, string>; text: string; children: Element[]; relationship?: string };

function elements(xml: string): Element | undefined {
  let root: Element | undefined;
  const stack: Element[] = [];
  scanXml(xml, ({ tag }) => {
    const attributes = Object.fromEntries(Object.values(tag.attributes).filter(attr => !attr.uri).map(attr => [attr.local, attr.value]));
    const relationship = Object.values(tag.attributes).find(attr => attr.local === 'id' && relationNamespaces.has(attr.uri))?.value;
    const node = { name: tag.local, namespace: tag.uri, attributes, text: '', children: [], relationship };
    if (!stack.length) root = node;
    else stack.at(-1)!.children.push(node);
    stack.push(node);
  }, () => { stack.pop(); }, (_entry, text) => { stack.at(-1)!.text += text; });
  return root;
}

const sub = (node: Element | undefined, name: string) =>
  node?.children.find(child => child.name === name && child.namespace === node.namespace);
const children = (node: Element, name: string) => node.children.filter(item => item.name === name && item.namespace === node.namespace);
const code = (node: Element | undefined, name: string) => sub(node, name)?.attributes.val;
const descendants = (node: Element, names: Set<string>, name: string): Element[] => {
  const matches: Element[] = [];
  const pending = [node];
  while (pending.length) {
    const current = pending.pop()!;
    if (current.name === name && names.has(current.namespace)) matches.push(current);
    for (let index = current.children.length - 1; index >= 0; index--) pending.push(current.children[index]);
  }
  return matches;
};

function readReference(raw: string | undefined, sheetIds: Map<string, string>, fallbackId: string): ChartReference | undefined {
  if (!raw) return undefined;
  const source = raw.trim().replace(/^=/, '');
  const separator = source.lastIndexOf('!');
  let sheetId: string | undefined = fallbackId;
  if (separator >= 0) {
    const sheetText = source.slice(0, separator);
    const sheetName = sheetText.startsWith("'") && sheetText.endsWith("'") ? sheetText.slice(1, -1).replace(/''/g, "'") : sheetText;
    sheetId = sheetIds.get(sheetName.toUpperCase());
  }
  const range = parseRange(source.slice(separator + 1));
  if (!sheetId || !range || range.startRow !== range.endRow && range.startColumn !== range.endColumn) return undefined;
  return { sheetId, range };
}

function readPoints(node: Element, numeric: boolean): ChartPoint[] | undefined {
  const entries = children(node, 'pt');
  const countText = code(node, 'ptCount');
  const count = countText === undefined ? entries.length : Number(countText);
  if (!Number.isSafeInteger(count) || count < 0 || count > maxRows) return undefined;
  const points: ChartPoint[] = Array.from({ length: count }, () => null);
  for (const point of entries) {
    const index = Number(point.attributes.idx);
    if (!Number.isSafeInteger(index) || index < 0 || index >= count) return undefined;
    const value = sub(point, 'v')?.text;
    if (value === undefined || numeric && !value.trim()) continue;
    if (!numeric) points[index] = decodeXstring(value);
    else if (Number.isFinite(Number(value))) points[index] = Number(value);
  }
  return points;
}

function vector(node: Element | undefined, sheetIds: Map<string, string>, sheetId: string): ChartVector | undefined {
  if (!node) return undefined;
  const ref = sub(node, 'numRef') ?? sub(node, 'strRef');
  if (ref) return readReference(sub(ref, 'f')?.text, sheetIds, sheetId);
  const numbers = sub(node, 'numLit');
  const strings = sub(node, 'strLit');
  const source = numbers ?? strings;
  if (!source) return undefined;
  const points = readPoints(source, Boolean(numbers));
  return points && { points };
}

function textTitle(node: Element | undefined) {
  if (!node) return undefined;
  const ref = sub(node, 'strRef');
  const cached = sub(ref, 'strCache');
  return sub(node, 'v')?.text
    ?? (cached && readPoints(cached, false)?.find(point => typeof point === 'string'))
    ?? (descendants(node, artNamespaces, 't').map(text => text.text).join('') || undefined);
}

function readSeries(entry: Element, scatter: boolean, sheetIds: Map<string, string>, sheetId: string): ChartSeries | undefined {
  const values = vector(sub(entry, scatter ? 'yVal' : 'val'), sheetIds, sheetId);
  const cat = sub(entry, scatter ? 'xVal' : 'cat');
  const categories = vector(cat, sheetIds, sheetId);
  const title = sub(entry, 'tx');
  const titleRef = sub(title, 'strRef');
  const ref = readReference(sub(titleRef, 'f')?.text, sheetIds, sheetId);
  if (!values || (cat && !categories) || (titleRef && !ref) || (scatter && !categories)) return undefined;
  const name = textTitle(title);
  return { values, ...(categories ? { categories } : {}), ...(ref ? { titleRef: ref } : name !== undefined ? { title: name } : {}) };
}

const typeByTag: Record<string, ChartType> = { barChart: 'bar', lineChart: 'line', areaChart: 'area', pieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter' };
const legendByPosition: Record<string, ChartLegend> = { b: 'bottom', t: 'top', l: 'left', r: 'right', tr: 'right' };

function readChart(root: Element | undefined, name: string, sheetId: string, sheetIds: Map<string, string>, anchor: ChartAnchor | undefined): ChartSpec | undefined {
  if (!root || root.name !== 'chartSpace' || !chartNamespaces.has(root.namespace)) return undefined;
  const chart = sub(root, 'chart');
  const plot = sub(chart, 'plotArea');
  const layouts = plot?.children.filter(item => item.name.endsWith('Chart') && chartNamespaces.has(item.namespace));
  if (layouts?.length !== 1) return undefined;
  const layout = layouts[0];
  const type = layout.name === 'barChart' && code(layout, 'barDir') === 'bar' ? 'horizontalBar' : typeByTag[layout.name];
  if (!type) return undefined;
  const grouping = code(layout, 'grouping');
  if (grouping === 'percentStacked') return undefined;
  const series = children(layout, 'ser').map(item => readSeries(item, type === 'scatter', sheetIds, sheetId));
  if (!series.length || series.some(item => !item)) return undefined;
  const titleNode = sub(chart, 'title');
  const titleText = sub(titleNode, 'tx');
  const titleFormula = sub(titleText, 'strRef');
  const titleRef = readReference(sub(titleFormula, 'f')?.text, sheetIds, sheetId);
  if (titleFormula && !titleRef) return undefined;
  const title = textTitle(titleText) || name;
  const showTitle = Boolean(titleNode) && code(chart, 'autoTitleDeleted') !== '1';
  const legend = sub(chart, 'legend');
  const scatterStyle = code(layout, 'scatterStyle');
  const knownScatterStyle = scatterStyle === 'line' || scatterStyle === 'lineMarker' || scatterStyle === 'smooth' || scatterStyle === 'smoothMarker'
    ? scatterStyle : 'marker';
  return {
    id: crypto.randomUUID(), title, sheetId, type, showTitle, series: series as ChartSeries[],
    ...(titleRef ? { titleRef } : {}),
    ...(type === 'scatter' ? { scatterStyle: knownScatterStyle } : {}),
    legend: legend ? legendByPosition[code(legend, 'legendPos') ?? 'b'] ?? 'bottom' : 'none',
    ...(grouping === 'stacked' ? { grouping: 'stacked' } : {}),
    ...(anchor ? { anchor } : {}),
  };
}

function anchorMarker(anchor: Element, name: string): ChartMarker | undefined {
  const marker = sub(anchor, name);
  if (!marker) return undefined;
  const get = (field: string) => Number(sub(marker, field)?.text);
  const result = { row: get('row'), column: get('col'), rowOffset: get('rowOff'), columnOffset: get('colOff') };
  if (!Object.values(result).every(value => Number.isSafeInteger(value) && value >= 0)
    || result.row >= maxRows || result.column >= maxColumns) return undefined;
  return result;
}

type ChartTab = { name: string; path: string };

export async function loadChartSheetTabs(zip: JSZip, book: IWorkbookData): Promise<ChartTab[]> {
  const { sheets, relations } = await workbookStructure(zip);
  const chartRelations = new Map(relations.filter(relation => relationType(relation, 'chartsheet') && relation.mode !== 'External').map(relation => [relation.id, relation]));
  if (!chartRelations.size) return [];
  const names = new Map(book.sheetOrder.map(id => [book.sheets[id].name, id]));
  const tabs: ChartTab[] = [];
  const state = new Map<string, string>();
  scanXml(await readPart(zip, workbookPart), entry => {
    if (entry.depth === 2 && isPartTag(entry) && entry.tag.local === 'sheet') {
      state.set(entry.tag.attributes.name?.value ?? '', entry.tag.attributes.state?.value ?? '');
    }
  });
  const order: string[] = [];
  for (const [name, related] of sheets) {
    const relation = chartRelations.get(related);
    const existing = names.get(name);
    if (!relation) {
      if (existing) order.push(existing);
      continue;
    }
    const path = target(workbookPart, relation);
    if (!zip.file(path)) continue;
    const id = existing ?? crypto.randomUUID();
    const visibility = state.get(name);
    book.sheets[id] = {
      id, name, rowCount: 1000, columnCount: 52, cellData: {}, hidden: visibility === 'veryHidden' ? 2 : visibility === 'hidden' ? 1 : 0,
      custom: { [chartSheetKey]: true },
    };
    tabs.push({ name, path });
    order.push(id);
  }
  const loaded = new Set(order);
  book.sheetOrder = [...order, ...book.sheetOrder.filter(id => !loaded.has(id))];
  return tabs;
}

export async function readExcelCharts(zip: JSZip, book: IWorkbookData, chartTabs: ChartTab[]) {
  const charts: ChartSpec[] = [];
  let omitted = 0;
  const names = new Map(book.sheetOrder.map(id => [(book.sheets[id].name ?? '').toUpperCase(), id]));
  for (const { name, path } of [...await worksheetParts(zip), ...chartTabs]) {
    const sheetId = names.get(name.toUpperCase());
    if (!sheetId) continue;
    const relations = await relationships(zip, path);
    const drawings = relations.filter(relation => relationType(relation, 'drawing'));
    if (!drawings.length) continue;
    const attached = new Set<string>();
    scanXml(await readPart(zip, path), entry => {
      if (entry.depth === 1 && entry.tag.local === 'drawing' && isPartTag(entry)) {
        const id = relationshipId(entry);
        if (id) attached.add(id);
      }
    });
    for (const drawing of drawings.filter(relation => attached.has(relation.id))) {
      const part = target(path, drawing);
      const root = elements(await readPart(zip, part));
      if (!root || !drawingNamespaces.has(root.namespace)) continue;
      const byId = new Map((await relationships(zip, part)).filter(relation => relationType(relation, 'chart')).map(relation => [relation.id, relation]));
      for (const anchor of root.children) {
        if (!drawingNamespaces.has(anchor.namespace) || !anchor.name.endsWith('Anchor')) continue;
        const frame = sub(anchor, 'graphicFrame');
        if (!frame) continue;
        const reference = descendants(frame, chartNamespaces, 'chart')[0];
        if (!reference) continue;
        const relation = reference.relationship && byId.get(reference.relationship);
        if (!relation || relation.mode === 'External') { omitted++; continue; }
        try {
          const chartPart = target(part, relation);
          const userName = sub(sub(frame, 'nvGraphicFramePr'), 'cNvPr')?.attributes.name || 'Chart';
          const from = anchorMarker(anchor, 'from');
          const to = anchorMarker(anchor, 'to');
          const chart = readChart(elements(await readPart(zip, chartPart)), userName, sheetId, names, from && to ? { from, to } : undefined);
          if (chart) charts.push(chart);
          else omitted++;
        } catch {
          omitted++;
        }
      }
    }
  }
  return { charts, omitted };
}
