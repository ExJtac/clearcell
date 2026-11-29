import { CellValueType, DateSystem, numfmt, type ICellData, type IStyleData, type IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import { chartSeries, chartSheetKey, type ChartAnchor, type ChartMarker, type ChartPoint, type ChartReference, type ChartSpec, type ChartVector } from '../charts';
import { cellText } from '../model';
import { addRelationship, addRootChildren, cellReference, contentTypesPart, isPartTag, maxColumns, maxRows, officeRelationshipNamespace, readPart, relationshipPart, scanXml, spreadsheetNamespace, workbookPart, workbookStructure, worksheetParts, xmlDeclaration, xmlText, xstring } from '../xlsx-package';
import { artNamespace, chartNamespace, drawingNamespace } from './read';

function assertReference(book: IWorkbookData, { sheetId, range }: ChartReference) {
  const { startRow, endRow, startColumn, endColumn } = range;
  const sheet = book.sheets[sheetId];
  if (!sheet || ![startRow, endRow, startColumn, endColumn].every(Number.isSafeInteger)
    || startRow < 0 || startColumn < 0 || endRow < startRow || endColumn < startColumn
    || endRow >= maxRows || endColumn >= maxColumns || startRow !== endRow && startColumn !== endColumn) {
    throw new Error('A chart uses an invalid worksheet source range.');
  }
  return sheet;
}

function writeReference(book: IWorkbookData, source: ChartReference) {
  const sheet = assertReference(book, source);
  const address = (row: number, column: number) => cellReference(row, column).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
  const { startRow, endRow, startColumn, endColumn } = source.range;
  const start = address(startRow, startColumn);
  const end = address(endRow, endColumn);
  const name = (sheet.name ?? 'Sheet').replace(/'/g, "''");
  return `'${name}'!${start}${start === end ? '' : ':' + end}`;
}

function values(book: IWorkbookData, source: ChartVector, numeric: boolean): ChartPoint[] {
  if ('points' in source) return source.points;
  const sheet = assertReference(book, source);
  const { startRow, endRow, startColumn, endColumn } = source.range;
  const resolve = (style: IStyleData | string | null | undefined | void) => typeof style === 'string' ? book.styles[style] : style;
  return Array.from({ length: Math.max(endRow - startRow, endColumn - startColumn) + 1 }, (_, index) => {
    const row = startRow === endRow ? startRow : startRow + index;
    const column = startColumn === endColumn ? startColumn : startColumn + index;
    const cell = sheet.cellData?.[row]?.[column];
    const value = cellText(cell);
    if (cell?.t === CellValueType.BOOLEAN || typeof value === 'boolean') return numeric ? null : value ? 'TRUE' : 'FALSE';
    if (typeof value !== 'number' || numeric) return value === '' ? null : value;
    const format = resolve(cell?.s)?.n?.pattern ?? resolve(sheet.columnData?.[column]?.s)?.n?.pattern
      ?? resolve(sheet.rowData?.[row]?.s)?.n?.pattern ?? resolve(sheet.defaultStyle)?.n?.pattern;
    return format ? numfmt.format(format, value, { throws: false, dateSystem: book.dateSystem }) : value;
  });
}

function vector(book: IWorkbookData, source: ChartVector, numeric: boolean) {
  const format = numeric ? 'num' : 'str';
  const points = values(book, source, numeric);
  const entries = points.flatMap((value, index) => {
    if (numeric ? typeof value !== 'number' || !Number.isFinite(value) : value === null) return [];
    return [`<c:pt idx="${index}"><c:v>${numeric ? value : xstring(String(value))}</c:v></c:pt>`];
  }).join('');
  const content = `${numeric ? '<c:formatCode>General</c:formatCode>' : ''}<c:ptCount val="${points.length}"/>${entries}`;
  if ('points' in source) return `<c:${format}Lit>${content}</c:${format}Lit>`;
  return `<c:${format}Ref><c:f>${xmlText(writeReference(book, source))}</c:f><c:${format}Cache>${content}</c:${format}Cache></c:${format}Ref>`;
}

function chartTitle(book: IWorkbookData, spec: ChartSpec) {
  if (spec.showTitle === false) return '<c:autoTitleDeleted val="1"/>';
  const text = spec.titleRef ? vector(book, spec.titleRef, false)
    : `<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xstring(spec.title)}</a:t></a:r></a:p></c:rich>`;
  return `<c:title><c:tx>${text}</c:tx><c:layout/><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`;
}

function chartAxes(horizontal: boolean, scatter: boolean) {
  const firstId = 400_001;
  const secondId = 400_002;
  const axis = (name: string, id: number, position: string, crossing: number, extra: string) => `<c:${name}>
    <c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling>
    <c:delete val="0"/><c:axPos val="${position}"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/>
    <c:tickLblPos val="nextTo"/><c:crossAx val="${crossing}"/><c:crosses val="autoZero"/>${extra}</c:${name}>`;
  return {
    ids: `<c:axId val="${firstId}"/><c:axId val="${secondId}"/>`,
    elements: axis(scatter ? 'valAx' : 'catAx', firstId, horizontal ? 'l' : 'b', secondId,
      scatter ? '' : '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>')
      + axis('valAx', secondId, horizontal ? 'b' : 'l', firstId, scatter ? '' : '<c:crossBetween val="between"/>'),
  };
}

function chartXml(book: IWorkbookData, spec: ChartSpec) {
  const series = chartSeries(spec);
  if (!series.length) throw new Error(`“${spec.title}” has no data series to export.`);
  const scatter = spec.type === 'scatter';
  const horizontal = spec.type === 'horizontalBar';
  const bar = spec.type === 'bar' || horizontal;
  const pie = spec.type === 'pie' || spec.type === 'doughnut';
  const stacked = spec.grouping === 'stacked';
  const group = bar ? 'barChart' : spec.type + 'Chart';
  const head = bar ? `<c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="${stacked ? 'stacked' : 'clustered'}"/>`
    : scatter ? `<c:scatterStyle val="${spec.scatterStyle ?? 'marker'}"/>` : pie ? '' : `<c:grouping val="${stacked ? 'stacked' : 'standard'}"/>`;
  const data = series.map((item, index) => {
    const { title, titleRef, categories } = item;
    const name = titleRef ? `<c:tx>${vector(book, titleRef, false)}</c:tx>`
      : title === undefined ? '' : `<c:tx><c:v>${xstring(title)}</c:v></c:tx>`;
    const labels = categories ? `<c:${scatter ? 'xVal' : 'cat'}>${vector(book, categories, scatter)}</c:${scatter ? 'xVal' : 'cat'}>` : '';
    if (scatter && !categories) throw new Error(`“${spec.title}” requires numeric X values for each scatter series.`);
    const valueTag = scatter ? 'yVal' : 'val';
    return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${name}${labels}<c:${valueTag}>${vector(book, item.values, true)}</c:${valueTag}></c:ser>`;
  }).join('');
  const tail = bar ? `<c:gapWidth val="150"/>${stacked ? '<c:overlap val="100"/>' : ''}`
    : spec.type === 'doughnut' ? '<c:holeSize val="50"/>' : '';
  const axes = pie ? { ids: '', elements: '' } : chartAxes(horizontal, scatter);
  const legendCode = { bottom: 'b', top: 't', left: 'l', right: 'r' };
  const legend = spec.legend === 'none' ? '' : `<c:legend><c:legendPos val="${legendCode[spec.legend ?? 'bottom']}"/><c:layout/><c:overlay val="0"/></c:legend>`;
  return xmlDeclaration + `<c:chartSpace xmlns:c="${chartNamespace}" xmlns:a="${artNamespace}">
    <c:date1904 val="${book.dateSystem === DateSystem.Date1904 ? 1 : 0}"/><c:lang val="en-US"/>
    <c:chart>${chartTitle(book, spec)}<c:plotArea><c:layout/><c:${group}>${head}<c:varyColors val="${pie ? 1 : 0}"/>${data}${tail}${axes.ids}</c:${group}>${axes.elements}</c:plotArea>
    ${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/><c:showDLblsOverMax val="0"/></c:chart></c:chartSpace>`;
}

function markers(spec: ChartSpec, index: number): ChartAnchor {
  if (spec.anchor) return spec.anchor;
  const row = Math.min((spec.range?.startRow ?? 1) + index * 16, maxRows - 16);
  const column = Math.min((spec.range?.endColumn ?? 3) + 2, maxColumns - 9);
  return { from: { row, column, rowOffset: 0, columnOffset: 0 }, to: { row: row + 14, column: column + 8, rowOffset: 0, columnOffset: 0 } };
}

function drawingAnchor(spec: ChartSpec, id: number, related: string, index: number, chartTab: boolean) {
  const { from, to } = markers(spec, index);
  const marker = (name: string, value: ChartMarker) => `<xdr:${name}><xdr:col>${value.column}</xdr:col><xdr:colOff>${value.columnOffset}</xdr:colOff>
      <xdr:row>${value.row}</xdr:row><xdr:rowOff>${value.rowOffset}</xdr:rowOff></xdr:${name}>`;
  const placement = chartTab ? '<xdr:pos x="0" y="0"/><xdr:ext cx="9144000" cy="5486400"/>' : marker('from', from) + marker('to', to);
  const element = chartTab ? 'absoluteAnchor' : 'twoCellAnchor';
  return `<xdr:${element}${chartTab ? '' : ' editAs="oneCell"'}>${placement}
    <xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${xstring(spec.title || `Chart ${id}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chartNamespace}">
    <c:chart xmlns:c="${chartNamespace}" xmlns:r="${officeRelationshipNamespace}" r:id="${related}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:${element}>`;
}

const afterDrawing = new Set(['legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);

function insertDrawing(xml: string, id: string) {
  let at: number | undefined;
  scanXml(xml, entry => {
    if (entry.depth === 1 && isPartTag(entry) && afterDrawing.has(entry.tag.local)) at ??= entry.start;
  });
  const element = `<drawing xmlns:r="${officeRelationshipNamespace}" r:id="${id}"/>`;
  return at === undefined ? addRootChildren(xml, 'worksheet', element) : xml.slice(0, at) + element + xml.slice(at);
}

export async function writeExcelCharts(bytes: ArrayBuffer, book: IWorkbookData, charts: ChartSpec[], allowChartTabs: boolean) {
  if (!charts.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const sheetNames = new Map(book.sheetOrder.map(id => [book.sheets[id].name ?? 'Sheet', id]));
  const bySheet = new Map<string, ChartSpec[]>();
  for (const chart of charts) {
    const group = bySheet.get(chart.sheetId) ?? [];
    group.push(chart);
    bySheet.set(chart.sheetId, group);
  }
  const overrides: string[] = [];
  const converted = new Map<string, { oldPart: string; newPart: string }>();
  const workbook = allowChartTabs ? await workbookStructure(zip) : undefined;
  let drawingNumber = 0;
  let chartNumber = 0;
  for (const { name, path } of await worksheetParts(zip)) {
    const sheet = book.sheets[sheetNames.get(name) ?? ''];
    const group = bySheet.get(sheet?.id ?? '');
    const chartTab = Boolean(workbook?.sheets.has(name) && sheet?.custom?.[chartSheetKey] === true && group?.length === 1
      && !Object.values(sheet.cellData ?? {}).some(row => Object.values(row as Record<number, ICellData | null>).some(cell => cell?.v != null || cell?.f || cell?.p)));
    if (!group?.length) continue;
    while (zip.file(`xl/drawings/drawing${++drawingNumber}.xml`)) { /* Find an available package part. */ }
    const drawingName = `drawing${drawingNumber}.xml`;
    const drawingPath = `xl/drawings/${drawingName}`;
    const anchors: string[] = [];
    for (const [index, chart] of group.entries()) {
      while (zip.file(`xl/charts/chart${++chartNumber}.xml`)) { /* Find an available package part. */ }
      const chartName = `chart${chartNumber}.xml`;
      const chartPath = `xl/charts/${chartName}`;
      zip.file(chartPath, chartXml(book, chart));
      const id = await addRelationship(zip, drawingPath, 'chart', `../charts/${chartName}`);
      anchors.push(drawingAnchor(chart, index + 1, id, index, chartTab));
      overrides.push(`<Override PartName="/${chartPath}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
    }
    zip.file(drawingPath, xmlDeclaration + `<xdr:wsDr xmlns:xdr="${drawingNamespace}" xmlns:a="${artNamespace}">${anchors.join('')}</xdr:wsDr>`);
    if (chartTab) {
      const sheetPath = `xl/chartsheets/sheet${drawingNumber}.xml`;
      const id = await addRelationship(zip, sheetPath, 'drawing', `../drawings/${drawingName}`);
      zip.file(sheetPath, xmlDeclaration + `<chartsheet xmlns="${spreadsheetNamespace}" xmlns:r="${officeRelationshipNamespace}">
        <sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="${id}"/></chartsheet>`);
      converted.set(workbook!.sheets.get(name)!, { oldPart: path, newPart: sheetPath });
      zip.remove(path);
      zip.remove(relationshipPart(path));
      overrides.push(`<Override PartName="/${sheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>`);
    } else {
      const id = await addRelationship(zip, path, 'drawing', `../drawings/${drawingName}`);
      zip.file(path, insertDrawing(await readPart(zip, path), id));
    }
    overrides.push(`<Override PartName="/${drawingPath}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
  }
  if (!overrides.length) return bytes;
  let types = await readPart(zip, contentTypesPart);
  if (converted.size) {
    const relPath = relationshipPart(workbookPart);
    const relXml = await readPart(zip, relPath);
    const removed = new Set([...converted.values()].map(({ oldPart }) => '/' + oldPart));
    const replace = (xml: string, parts: { start: number; end: number; text: string }[]) => {
      for (const { start, end, text } of parts.reverse()) xml = xml.slice(0, start) + text + xml.slice(end);
      return xml;
    };
    const rels: Parameters<typeof replace>[1] = [];
    const typeParts: Parameters<typeof replace>[1] = [];
    scanXml(relXml, entry => {
      const id = entry.tag.attributes.Id?.value;
      const chart = id && converted.get(id);
      if (entry.depth !== 1 || entry.tag.local !== 'Relationship' || !chart) return;
      rels.push({ start: entry.start, end: entry.end,
        text: `<Relationship Id="${xmlText(id)}" Type="${officeRelationshipNamespace}/chartsheet" Target="${chart.newPart.slice(3)}"/>` });
    });
    scanXml(types, entry => {
      if (entry.depth === 1 && entry.tag.local === 'Override' && removed.has(entry.tag.attributes.PartName?.value)) {
        typeParts.push({ start: entry.start, end: entry.end, text: '' });
      }
    });
    zip.file(relPath, replace(relXml, rels));
    types = replace(types, typeParts);
  }
  zip.file(contentTypesPart, addRootChildren(types, 'Types', overrides.join('')));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
