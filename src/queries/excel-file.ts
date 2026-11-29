import { CellValueType, type ICellData, type IRange, type IWorkbookData } from '@univerjs/core';
import { deserializeRangeWithSheet, isReferenceStringWithEffectiveColumn } from '@univerjs/engine-formula';
import JSZip from 'jszip';
import { maxQueryCells, type Scalar } from '../analytics';
import { chartSheetKey } from '../charts';
import { cellText } from '../model';
import { workbookTables } from '../workbook-tables';
import { applyExcelArrayCaches } from '../xlsx-arrays';
import { definedNames } from '../xlsx-names';
import { cellCount, isPartTag, parseRange, readPart, scanXml, workbookPart, worksheetParts } from '../xlsx-package';

type Sheet = IWorkbookData['sheets'][string];
export type QueryWorkbookItem = {
  name: string;
  kind: 'Sheet' | 'Table' | 'DefinedName';
  hidden: boolean;
  headers: boolean;
  load: () => Scalar[][];
};

function usedRange(sheet: Sheet): IRange | undefined {
  let top = Infinity, left = Infinity, bottom = -1, right = -1;
  for (const [row, cells] of Object.entries(sheet.cellData ?? {})) for (const [col, cell] of Object.entries(cells as Record<string, ICellData | null>)) {
    if (!cell || (cell.v == null && !cell.f && !cell.p)) continue;
    top = Math.min(top, Number(row));
    bottom = Math.max(bottom, Number(row));
    left = Math.min(left, Number(col));
    right = Math.max(right, Number(col));
  }
  return bottom < 0 ? undefined : { startRow: top, endRow: bottom, startColumn: left, endColumn: right };
}

function readRange(sheet: Sheet, range: IRange | undefined): Scalar[][] {
  if (!range || range.endRow < range.startRow) return [];
  if (cellCount(range) > maxQueryCells) throw new Error('The source workbook range exceeds the 250,000-cell query limit.');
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

async function dimensions(zip: JSZip) {
  const ranges = new Map<string, IRange>();
  for (const { name, path } of await worksheetParts(zip)) {
    scanXml(await readPart(zip, path), entry => {
      if (entry.depth !== 1 || entry.tag.local !== 'dimension' || !isPartTag(entry)) return;
      const range = parseRange(entry.tag.attributes.ref?.value);
      if (range && cellCount(range) > 1) ranges.set(name, range);
    });
  }
  return ranges;
}

export async function openQueryWorkbook(bytes: Uint8Array, path: string) {
  const data = bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    ? bytes.buffer : Uint8Array.from(bytes).buffer;
  const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
  const zip = isZip ? await JSZip.loadAsync(data) : undefined;
  const xmlWorkbook = !!zip?.file(workbookPart);
  const filename = path.split(/[\\/]/).at(-1) || 'workbook';
  const binaryName = filename.replace(/\.xls[xmb]?$/i, '') + (zip?.file('xl/workbook.bin') ? '.xlsb' : '.xls');
  const imported = xmlWorkbook ? await (await import('../exchange')).importXlsx(data, filename)
    : await (await import('../binary-excel')).importBinaryExcel(data, binaryName);
  if (!imported.ok) throw new Error(`Excel.Workbook could not open “${filename}”. ${imported.error}`);
  const book = applyExcelArrayCaches(imported.value.workbook);
  let declaredRanges: Promise<Map<string, IRange>> | undefined;
  const plainSheets = book.sheetOrder.map(id => book.sheets[id]).filter(sheet => !sheet.custom?.[chartSheetKey]);
  return async (infer: boolean): Promise<QueryWorkbookItem[]> => {
    if (infer && !xmlWorkbook) throw new Error('InferSheetDimensions requires an Open XML workbook.');
    const ranges = zip && xmlWorkbook && !infer ? await (declaredRanges ??= dimensions(zip)) : undefined;
    const sheets: QueryWorkbookItem[] = plainSheets.map(sheet => ({
      name: sheet.name ?? 'Sheet', kind: 'Sheet', hidden: !!sheet.hidden, headers: false,
      load: () => readRange(sheet, ranges?.get(sheet.name ?? '') ?? usedRange(sheet)),
    }));
    const tables: QueryWorkbookItem[] = workbookTables(book).map(table => ({
      name: table.matchName ?? table.name, kind: 'Table', hidden: false, headers: true,
      load: () => [table.columns.map(column => column.name), ...readRange(book.sheets[table.sheetId], {
        ...table.range, startRow: table.range.startRow + Number(table.showHeader), endRow: table.range.endRow - Number(table.showTotals),
      })],
    }));
    const names: QueryWorkbookItem[] = definedNames(book).flatMap(name => {
      const reference = name.formulaOrRefString;
      if (!isReferenceStringWithEffectiveColumn(reference)) return [];
      const { unitId, sheetName, range } = deserializeRangeWithSheet(reference);
      const sheet = sheetName ? plainSheets.find(item => item.name === sheetName) : plainSheets.find(item => item.id === name.localSheetId);
      if (!sheet || unitId) return [];
      const scope = plainSheets.find(item => item.id === name.localSheetId)?.name;
      return [{ name: scope ? `${scope}!${name.name}` : name.name, kind: 'DefinedName', hidden: !!name.hidden, headers: false,
        load: () => readRange(sheet, range) }];
    });
    return [...sheets, ...tables, ...names];
  };
}
