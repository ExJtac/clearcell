import { CellValueType, DateSystem, type ICellData, type IRange, type IStyleData, type IWorkbookData } from '@univerjs/core';
import { SHEET_FILTER_SNAPSHOT_ID, type IAutoFilter } from '@univerjs/preset-sheets-filter';
import type { CellObject, Range } from 'xlsx';
import { blankWorkbook, documentFor, uid, type Document, type Result } from './model';
import { loadDefinedNames, type ExcelName } from './xlsx-names';
import { maxColumns, maxRows, parseRange } from './xlsx-package';
import { isPrintName, loadPrintNames } from './xlsx-print';
import { decodeExcelFormula } from './formulas/excel-syntax';
import { excelTextCellType, setExcelCellError } from './formulas/xlsx-errors';

const binaryMagic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const supportedErrors = new Map([
  [0, '#NULL!'], [7, '#DIV/0!'], [15, '#VALUE!'], [23, '#REF!'], [29, '#NAME?'], [36, '#NUM!'], [42, '#N/A'], [43, '#GETTING_DATA'],
]);

function validMerge({ s, e }: Range): IRange | undefined {
  if (![s.r, s.c, e.r, e.c].every(Number.isSafeInteger) || s.r < 0 || s.c < 0 ||
      s.r > e.r || s.c > e.c || e.r >= maxRows || e.c >= maxColumns) return undefined;
  return { startRow: s.r, startColumn: s.c, endRow: e.r, endColumn: e.c };
}

function readCell(source: CellObject): ICellData | undefined {
  const cell: ICellData = {};
  if (typeof source.f === 'string' && source.f.trim()) cell.f = '=' + decodeExcelFormula(source.f.replace(/^=/, ''));
  if (source.t === 'e') {
    setExcelCellError(cell, supportedErrors.get(Number(source.v)) ?? source.w ?? '#VALUE!');
  } else if (typeof source.v === 'string') {
    cell.v = source.v;
    cell.t = excelTextCellType(source.v);
  } else if (typeof source.v === 'number' && Number.isFinite(source.v)) {
    cell.v = source.v;
    cell.t = CellValueType.NUMBER;
  } else if (typeof source.v === 'boolean') {
    cell.v = source.v;
    cell.t = CellValueType.BOOLEAN;
  }
  const style: IStyleData = {};
  if (typeof source.z === 'string' && source.z !== 'General') style.n = { pattern: source.z };
  const fill = source.s?.fgColor?.rgb;
  if (source.s?.patternType === 'solid' && typeof fill === 'string' && /^(?:[\da-f]{2})?[\da-f]{6}$/i.test(fill)) {
    style.bg = { rgb: '#' + fill.slice(-6) };
  }
  if (Object.keys(style).length) cell.s = style;
  return Object.keys(cell).length ? cell : undefined;
}

export async function importBinaryExcel(bytes: ArrayBuffer, filename: string): Promise<Result<Document>> {
  const binaryPackage = /\.xlsb$/i.test(filename);
  const format = binaryPackage ? 'XLSB' : 'XLS';
  try {
    const signature = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 8));
    const isOle = binaryMagic.every((byte, index) => signature[index] === byte);
    const isRawBiff = signature[0] === 0x09 && [0x00, 0x02, 0x04, 0x08].includes(signature[1]);
    const isZip = signature[0] === 0x50 && signature[1] === 0x4b && signature[2] === 0x03 && signature[3] === 0x04;
    if (binaryPackage ? !isZip : !isOle && !isRawBiff) return { ok: false, error: `This file does not have an ${format} workbook header.` };

    const engine = await import('xlsx');
    if (!binaryPackage) engine.set_cptable(await import('xlsx/dist/cpexcel.full.mjs'));
    const source = engine.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, sheetStubs: true, bookVBA: true });
    if (binaryPackage && source.bookType !== 'xlsb') return { ok: false, error: 'This Excel package is not an XLSB workbook.' };
    if (!source.SheetNames.length) return { ok: false, error: 'This workbook has no worksheets.' };
    const usedNames = new Set<string>();
    for (const name of source.SheetNames) {
      if (!name || name.length > 31 || /[\u0000-\u001f:[\]\\/?*]/.test(name) || usedNames.has(name.toUpperCase())) {
        return { ok: false, error: `This ${format} workbook has an invalid or duplicate worksheet name.` };
      }
      usedNames.add(name.toUpperCase());
    }

    const book = blankWorkbook(filename.replace(/\.xlsb?$/i, ''));
    book.sheetOrder = [];
    book.sheets = {};
    book.dateSystem = source.Workbook?.WBProps?.date1904 ? DateSystem.Date1904 : DateSystem.Date1900;
    const filters: Record<string, IAutoFilter> = {};
    for (const [index, name] of source.SheetNames.entries()) {
      const id = uid();
      const worksheet = source.Sheets[name] ?? {};
      const declared = parseRange(worksheet['!ref']);
      const sheet = book.sheets[id] = {
        id, name, hidden: source.Workbook?.Sheets?.[index]?.Hidden ?? 0,
        rowCount: Math.min(maxRows, Math.max(1000, (declared?.endRow ?? 0) + 21)),
        columnCount: Math.min(maxColumns, Math.max(52, (declared?.endColumn ?? 0) + 6)),
        defaultColumnWidth: 110, defaultRowHeight: 25,
        cellData: {} as NonNullable<IWorkbookData['sheets'][string]['cellData']>,
        rowData: {} as NonNullable<IWorkbookData['sheets'][string]['rowData']>,
        columnData: {} as NonNullable<IWorkbookData['sheets'][string]['columnData']>,
        mergeData: (worksheet['!merges'] ?? []).flatMap(range => {
          const merge = validMerge(range);
          return merge ? [merge] : [];
        }),
      };
      book.sheetOrder.push(id);
      for (const [address, entry] of Object.entries(worksheet)) {
        if (!entry || typeof entry !== 'object' || address.startsWith('!')) continue;
        const position = parseRange(address);
        const cell = position && readCell(entry as CellObject);
        if (!position || !cell) continue;
        (sheet.cellData[position.startRow] ??= {})[position.startColumn] = cell;
      }
      worksheet['!rows']?.forEach((row, index) => {
        if (row) sheet.rowData[index] = { h: row.hpx ?? (row.hpt !== undefined ? row.hpt * 4 / 3 : undefined), hd: row.hidden ? 1 : 0 };
      });
      worksheet['!cols']?.forEach((column, index) => {
        if (column) sheet.columnData[index] = { w: column.wpx ?? (column.width !== undefined ? column.width * 7 + 5 : undefined), hd: column.hidden ? 1 : 0 };
      });
      const ref = parseRange(worksheet['!autofilter']?.ref);
      if (ref) filters[id] = { ref, filterColumns: [] };
    }
    if (book.sheetOrder.every(id => book.sheets[id].hidden)) book.sheets[book.sheetOrder[0]].hidden = 0;
    if (Object.keys(filters).length) (book.resources ??= []).push({ name: SHEET_FILTER_SNAPSHOT_ID, data: JSON.stringify(filters) });
    const names: ExcelName[] = (source.Workbook?.Names ?? []).map(name => ({
      name: name.Name, definition: name.Ref, localSheetId: name.Sheet === undefined ? undefined : String(name.Sheet), comment: name.Comment,
    }));
    loadPrintNames(book, names);
    const omitted = loadDefinedNames(book, names.filter(name => !isPrintName(name)));
    const warnings = [`${format} import supports cells, formulas, number formats, merges, sheet visibility, dimensions, and defined names. Use Excel workbook to save changes as XLSX. Keep the original for advanced formatting, drawings, filters, and embedded workbook content.`];
    if (omitted) warnings.push(`${omitted} defined name(s) with invalid or duplicate definitions were omitted.`);
    if (source.vbaraw) warnings.push('The original file contains VBA. The source download retains the original workbook and its macros.');
    return { ok: true, value: { ...documentFor(book), warnings } };
  } catch (error) {
    return { ok: false, error: `Cannot open this ${format} workbook: ${error instanceof Error ? error.message : String(error)}` };
  }
}
