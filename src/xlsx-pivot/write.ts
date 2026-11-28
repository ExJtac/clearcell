import JSZip from 'jszip';
import { CellValueType, type ICellData, type IRange, type IWorkbookData } from '@univerjs/core';
import type { Scalar } from '../analytics';
import { cellText } from '../model';
import { pivotCategory, summarizePivot, type PivotSpec } from '../pivot';
import { addRootChildren, contentTypesPart, officeRelationshipNamespace, readPart, workbookPart, xmlText } from '../xlsx-package';
import {
  addRelationship, cellCount, maxColumns, maxPivotCells, maxRows, reference, relationType, spreadsheetNamespace, target,
  workbookStructure, xmlDeclaration,
} from './package';

type Worksheet = IWorkbookData['sheets'][string];

type PivotPlan = {
  pivot: PivotSpec;
  name: string;
  headers: string[];
  sourceName: string;
  outputName: string;
  destination: IRange;
  records: Scalar[][];
  summary: ReturnType<typeof summarizePivot>;
};

const newGrid = { rowCount: 1000, columnCount: 52, defaultColumnWidth: 110, defaultRowHeight: 25 };
const xmlBool = (value: boolean) => value ? '1' : '0';
const xmlNamespace = `xmlns="${spreadsheetNamespace}" xmlns:r="${officeRelationshipNamespace}"`;
const contentTypePrefix = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const cachedParts = ['pivotTable', 'pivotCacheDefinition', 'pivotCacheRecords'] as const;

function nameForSheet(name: string, taken: Set<string>) {
  const cleaned = name.replace(/[:\\/?*\[\]\x00-\x1f]/g, ' ').trim().replace(/^'+|'+$/g, '').trim() || 'Pivot';
  for (let index = 1; ; index++) {
    const suffix = index === 1 ? '' : ` ${index}`;
    const candidate = cleaned.slice(0, 31 - suffix.length).replace(/'+$/, '') + suffix;
    if (!taken.has(candidate.toLowerCase())) {
      taken.add(candidate.toLowerCase());
      return candidate;
    }
  }
}

function nameForPivot(title: string, taken: Set<string>) {
  const base = title.trim().replace(/[\x00-\x1f]/g, ' ').slice(0, 220) || 'PivotTable';
  for (let index = 1; ; index++) {
    const name = index === 1 ? base : `${base} ${index}`;
    if (!taken.has(name.toLowerCase())) {
      taken.add(name.toLowerCase());
      return name;
    }
  }
}

function values(book: IWorkbookData, pivot: PivotSpec): Scalar[][] {
  const sheet = book.sheets[pivot.sheetId];
  const range = pivot.range;
  if (!sheet || range.endRow >= (sheet.rowCount ?? maxRows) || range.endColumn >= (sheet.columnCount ?? maxColumns) || cellCount(range) > maxPivotCells) {
    throw new Error(`The source range of "${pivot.title}" is unavailable or too large.`);
  }
  const rows: Scalar[][] = [];
  for (let r = range.startRow; r <= range.endRow; r++) {
    const row: Scalar[] = [];
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = sheet.cellData?.[r]?.[c];
      const value = cell?.p?.body?.dataStream ? cellText(cell) : cell?.v ?? null;
      row.push(cell?.t === CellValueType.BOOLEAN && value !== null ? value === true || value === 1 : value);
    }
    rows.push(row);
  }
  return rows;
}

function contains(range: IRange, row: number, column: number) {
  return range.startRow <= row && row <= range.endRow && range.startColumn <= column && column <= range.endColumn;
}

function overlaps(a: IRange, b: IRange) {
  return a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
}

function position(sheet: Worksheet | undefined, previous: IRange, rows: Scalar[][], protectedAreas: IRange[]) {
  const range: IRange = { ...previous, endRow: previous.startRow + rows.length - 1, endColumn: previous.startColumn + rows[0].length - 1 };
  if (!sheet || range.endRow >= maxRows || range.endColumn >= maxColumns
    || [...protectedAreas, ...(sheet.mergeData ?? [])].some(area => overlaps(previous, area) || overlaps(range, area))) return;
  for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) {
    const cell = sheet.cellData?.[r]?.[c];
    if (!contains(previous, r, c) && (cell?.v != null || cell?.f || cell?.p)) return;
  }
  return range;
}

function place(sheet: Worksheet, destination: IRange, rows: Scalar[][], previous?: IRange): Worksheet {
  const cellData = { ...sheet.cellData };
  const editedRows = new Set<number>();
  function editRow(row: number) {
    if (!editedRows.has(row)) {
      cellData[row] = { ...cellData[row] };
      editedRows.add(row);
    }
    return cellData[row];
  }
  if (previous) {
    for (const entry of Object.keys(cellData)) {
      const r = Number(entry);
      if (r < previous.startRow || r > previous.endRow) continue;
      for (const column of Object.keys(cellData[r])) {
        const c = Number(column);
        if (contains(previous, r, c) && !contains(destination, r, c)) delete editRow(r)[c];
      }
    }
  }
  rows.forEach((row, r) => row.forEach((value, c) => {
    const rowIndex = destination.startRow + r;
    const columnIndex = destination.startColumn + c;
    const target = editRow(rowIndex);
    const style = target[columnIndex]?.s;
    const cell: ICellData = {
      v: value,
      t: value === null ? undefined : typeof value === 'boolean' ? CellValueType.BOOLEAN
        : typeof value === 'number' ? CellValueType.NUMBER : CellValueType.STRING,
      s: style ?? (r === 0 ? { bl: 1 } : undefined),
    };
    target[columnIndex] = cell;
  }));
  return { ...sheet, cellData, rowCount: Math.max(sheet.rowCount ?? newGrid.rowCount, destination.endRow + 1), columnCount: Math.max(sheet.columnCount ?? newGrid.columnCount, destination.endColumn + 1) };
}

export function prepareExcelPivots(book: IWorkbookData, pivots: PivotSpec[]) {
  if (!pivots.length) return { book, plans: [] as PivotPlan[] };
  const result = { ...book, sheets: { ...book.sheets }, sheetOrder: [...book.sheetOrder] };
  const sheetNames = new Set(book.sheetOrder.map(id => (book.sheets[id].name ?? '').toLowerCase()));
  const pivotNames = new Set<string>();
  const placed = new Map<string, IRange[]>();
  const plans: PivotPlan[] = [];
  for (const pivot of pivots) {
    if (pivot.columnField === pivot.rowField) throw new Error(`Choose distinct row and column fields in "${pivot.title}" before exporting to Excel.`);
    const source = values(book, pivot);
    const headers = source[0].map(cell => String(cell ?? '').trim());
    if (headers.some(name => !name || name.length > 255) || new Set(headers.map(header => header.toLowerCase())).size !== headers.length) {
      throw new Error(`"${pivot.title}" needs unique, nonempty source headers of at most 255 characters for Excel export.`);
    }
    const summary = summarizePivot(source, pivot);
    const rows = summary.output.map(row => [...row]);
    if (pivot.columnField !== null) {
      rows[0] = [headers[pivot.rowField], ...summary.columnKeys, ...(summary.rowTotals ? ['Grand Total'] : [])];
      rows.unshift(['Values', headers[pivot.columnField], ...Array<Scalar>(Math.max(0, rows[0].length - 2)).fill(null)]);
    }
    if (rows[0].length > maxColumns || rows.length > maxRows) throw new Error(`"${pivot.title}" exceeds Excel worksheet dimensions.`);
    // A pivot's on-sheet cache needs raw axis values. Excel labels blanks through its pivot items.
    summary.rowKeys.forEach((value, index) => { rows[index + (pivot.columnField === null ? 1 : 2)][0] = value; });

    const prior = pivot.destination;
    const protectedAreas = [
      ...pivots.filter(item => item.sheetId === prior?.sheetId).map(item => item.range),
      ...(prior ? placed.get(prior.sheetId) ?? [] : []),
    ];
    const existing = prior && position(result.sheets[prior.sheetId], prior.range, rows, protectedAreas);
    let destination: IRange;
    let outputName: string;
    if (prior && existing) {
      destination = existing;
      result.sheets[prior.sheetId] = place(result.sheets[prior.sheetId], existing, rows, prior.range);
      outputName = result.sheets[prior.sheetId].name ?? 'Sheet';
      placed.set(prior.sheetId, [...(placed.get(prior.sheetId) ?? []), destination]);
    } else {
      const name = nameForSheet(pivot.title, sheetNames);
      let id = `pivot-sheet-${result.sheetOrder.length + 1}`;
      while (Object.hasOwn(result.sheets, id)) id += '-';
      destination = { startRow: 0, endRow: rows.length - 1, startColumn: 0, endColumn: rows[0].length - 1 };
      result.sheets[id] = place({ ...newGrid, id, name, cellData: {} }, destination, rows);
      result.sheetOrder.push(id);
      outputName = name;
    }
    const records = source.slice(1).filter(row => row.some(value => value !== null && value !== ''));
    plans.push({ pivot, name: nameForPivot(pivot.title, pivotNames), headers, records, sourceName: book.sheets[pivot.sheetId].name ?? 'Sheet', outputName, destination, summary });
  }
  return { book: result, plans };
}

function xstring(value: string) {
  return xmlText(value.replace(/_x[\da-f]{4}_/gi, match => '_x005F_' + match.slice(1))
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, character => `_x${character.charCodeAt(0).toString(16).padStart(4, '0')}_`));
}

function sharedElement(value: Scalar) {
  if (value === null) return '<m/>';
  if (typeof value === 'boolean') return `<b v="${xmlBool(value)}"/>`;
  if (typeof value === 'number') return `<n v="${value}"/>`;
  return `<s v="${xstring(value)}"/>`;
}

function cacheXml(plan: PivotPlan, recordsId: string) {
  const items = plan.headers.map(() => new Map<Scalar, number>());
  const records = plan.records.map(record => '<r>' + record.map((cell, index) => {
    const value = pivotCategory(cell);
    const field = items[index];
    if (!field.has(value)) field.set(value, field.size);
    return `<x v="${field.get(value)}"/>`;
  }).join('') + '</r>').join('');
  const names = plan.headers.map((header, index) => {
    const values = [...items[index].keys()];
    const containsBlank = values.includes(null);
    const kinds = new Set(values.filter(value => value !== null).map(value => typeof value));
    const numbers = values.filter((value): value is number => typeof value === 'number');
    const fields = `count="${values.length}" containsString="${xmlBool(kinds.has('string'))}" containsNumber="${xmlBool(kinds.has('number'))}" containsInteger="${xmlBool(numbers.length > 0 && numbers.every(Number.isInteger))}" containsBlank="${xmlBool(containsBlank)}" containsMixedTypes="${xmlBool(kinds.size > 1)}" containsSemiMixedTypes="${xmlBool(containsBlank || kinds.has('string'))}"`;
    return `<cacheField name="${xstring(header)}" numFmtId="0"><sharedItems ${fields}>${values.map(sharedElement).join('')}</sharedItems></cacheField>`;
  }).join('');
  const source = `<cacheSource type="worksheet"><worksheetSource ref="${reference(plan.pivot.range)}" sheet="${xstring(plan.sourceName)}"/></cacheSource>`;
  const definition = xmlDeclaration + `<pivotCacheDefinition ${xmlNamespace} r:id="${recordsId}" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${plan.records.length}">${source}<cacheFields count="${plan.headers.length}">${names}</cacheFields></pivotCacheDefinition>`;
  return { definition, records: xmlDeclaration + `<pivotCacheRecords ${xmlNamespace} count="${plan.records.length}">${records}</pivotCacheRecords>`, items };
}

function definitionXml(plan: PivotPlan, cacheId: number, items: Map<Scalar, number>[]) {
  const { pivot, summary } = plan;
  const { rowField, columnField, valueField } = pivot;
  const hiddenRows = new Set(pivot.hiddenRows);
  const hiddenColumns = new Set(pivot.hiddenColumns);
  const axes = plan.headers.map((_heading, index) => {
    const measure = index === valueField ? ' dataField="1"' : '';
    const axis = index === rowField ? 'axisRow' : index === columnField ? 'axisCol' : null;
    if (!axis) return `<pivotField${measure} showAll="0"/>`;
    const hidden = index === rowField ? hiddenRows : hiddenColumns;
    const nodes = [...items[index]].map(([value, x]) => `<item${hidden.has(value) ? ' h="1"' : ''} x="${x}"/>`);
    return `<pivotField axis="${axis}"${measure} showAll="0"><items count="${nodes.length + 1}">${nodes.join('')}<item t="default"/></items></pivotField>`;
  }).join('');
  const axisNodes = (prefix: 'row' | 'col', index: number, keys: Scalar[], grand: boolean) => {
    const nodes = keys.map(value => `<i><x v="${items[index].get(value)}"/></i>`);
    if (grand) nodes.push('<i t="grand"><x/></i>');
    return `<${prefix}Fields count="1"><field x="${index}"/></${prefix}Fields>`
      + (nodes.length ? `<${prefix}Items count="${nodes.length}">${nodes.join('')}</${prefix}Items>` : '');
  };
  const row = axisNodes('row', rowField, summary.rowKeys, summary.columnTotals);
  const column = columnField === null ? '<colItems count="1"><i/></colItems>'
    : axisNodes('col', columnField, summary.columnKeys, summary.rowTotals);
  const title = xstring(String(summary.output[0][columnField === null ? 1 : 0]));
  const measure = columnField === null ? title : `${pivot.aggregate} of ${xstring(plan.headers[valueField])}`;
  return xmlDeclaration + `<pivotTableDefinition ${xmlNamespace} name="${xstring(plan.name)}" cacheId="${cacheId}" dataCaption="Values" createdVersion="6" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" compact="0" compactData="0" rowGrandTotals="${xmlBool(pivot.rowTotals ?? pivot.totals)}" colGrandTotals="${xmlBool(summary.columnTotals)}">`
    + `<location ref="${reference(plan.destination)}" firstHeaderRow="1" firstDataRow="${columnField === null ? 1 : 2}" firstDataCol="1"/>`
    + `<pivotFields count="${plan.headers.length}">${axes}</pivotFields>${row}${column}`
    + `<dataFields count="1"><dataField name="${measure}" fld="${valueField}" subtotal="${pivot.aggregate}" baseField="0" baseItem="0"/></dataFields>`
    + '<pivotTableStyleInfo name="PivotStyleMedium2" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>';
}

export async function writeExcelPivots(bytes: ArrayBuffer, plans: PivotPlan[]): Promise<ArrayBuffer> {
  if (!plans.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const workbook = await workbookStructure(zip);
  const caches: string[] = [];
  const overrides: string[] = [];
  for (const [index, plan] of plans.entries()) {
    const number = index + 1;
    const relation = workbook.relations.find(item => item.id === workbook.sheets.get(plan.outputName) && relationType(item, 'worksheet'));
    if (!relation) throw new Error('The workbook is missing an Excel PivotTable worksheet.');
    const sheetPath = target(workbookPart, relation);
    const pivotPath = `xl/pivotTables/pivotTable${number}.xml`;
    const cachePath = `xl/pivotCache/pivotCacheDefinition${number}.xml`;
    const recordsPath = `xl/pivotCache/pivotCacheRecords${number}.xml`;
    const recordsId = await addRelationship(zip, cachePath, 'pivotCacheRecords', `pivotCacheRecords${number}.xml`);
    const cache = cacheXml(plan, recordsId);
    zip.file(cachePath, cache.definition);
    zip.file(recordsPath, cache.records);
    zip.file(pivotPath, definitionXml(plan, number, cache.items));
    await addRelationship(zip, pivotPath, 'pivotCacheDefinition', `../pivotCache/pivotCacheDefinition${number}.xml`);
    await addRelationship(zip, sheetPath, 'pivotTable', `../pivotTables/pivotTable${number}.xml`);
    const cacheId = await addRelationship(zip, workbookPart, 'pivotCacheDefinition', `pivotCache/pivotCacheDefinition${number}.xml`);
    caches.push(`<pivotCache cacheId="${number}" r:id="${cacheId}"/>`);
    [pivotPath, cachePath, recordsPath].forEach((path, i) => overrides.push(`<Override PartName="/${path}" ContentType="${contentTypePrefix}${cachedParts[i]}+xml"/>`));
  }
  zip.file(workbookPart, addRootChildren(workbook.xml, 'workbook', `<pivotCaches xmlns:r="${officeRelationshipNamespace}">${caches.join('')}</pivotCaches>`));
  zip.file(contentTypesPart, addRootChildren(await readPart(zip, contentTypesPart), 'Types', overrides.join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
