import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { CellValueType, DateSystem } from '@univerjs/core';
import { blankWorkbook, demoWorkbook, documentFor, parseDocument } from '../src/model';
import { exportCsv, exportXlsx, importCsv, importXlsx } from '../src/exchange';
import { parseAutomation, runQuery, transform } from '../src/analytics';
import { buildPivot, type PivotLayout } from '../src/pivot';
import { readNonNumericFormulaCaches } from '../src/formulas/xlsx-cache';

describe('portable workbook boundary', () => {
  it('retains styles, formulas, charts, and plugin resources in native files', () => {
    const doc = documentFor(demoWorkbook());
    doc.workbook.resources = [{ name: 'conditional-formatting', data: '{"rules":[1]}' }];
    doc.charts.push({ id: 'chart1', sheetId: doc.workbook.sheetOrder[0], title: 'Revenue', type: 'bar', range: { startRow: 3, endRow: 6, startColumn: 0, endColumn: 3 } });
    doc.pivots = [{ id: 'pivot1', title: 'Revenue', sheetId: doc.workbook.sheetOrder[0],
      range: { startRow: 3, endRow: 6, startColumn: 0, endColumn: 3 },
      rowField: 0, columnField: null, valueField: 1, aggregate: 'sum', totals: true }];
    doc.queries = [{ id: 'query1', title: 'Clean revenue', sheetId: doc.workbook.sheetOrder[0],
      range: { startRow: 3, endRow: 6, startColumn: 0, endColumn: 3 }, steps: ['trim', 'numbers'], hasHeader: true }];
    expect(parseDocument(JSON.stringify(doc))).toEqual({ ok: true, value: doc });
  });
  it.each(['null', '[]', '{', '{"format":"clearcell","version":2}', '{"format":"clearcell","version":1,"workbook":{}}'])('rejects malformed input: %s', text => expect(parseDocument(text).ok).toBe(false));
  it('rejects a pivot field outside its source range', () => {
    const doc = documentFor(demoWorkbook());
    doc.pivots = [{ id: 'pivot1', title: 'Revenue', sheetId: doc.workbook.sheetOrder[0],
      range: { startRow: 3, endRow: 6, startColumn: 0, endColumn: 3 },
      rowField: 0, columnField: 4, valueField: 1, aggregate: 'sum', totals: true }];
    expect(parseDocument(JSON.stringify(doc))).toEqual({ ok: false, error: 'Pivot table data is invalid.' });
  });
  it('rejects dangling sheets and invalid cells', () => {
    const doc = documentFor(demoWorkbook());
    doc.workbook.sheetOrder.push('missing');
    expect(parseDocument(JSON.stringify(doc)).ok).toBe(false);
    doc.workbook.sheetOrder.pop();
    doc.workbook.sheets[doc.workbook.sheetOrder[0]].cellData![0][0].v = {} as never;
    expect(parseDocument(JSON.stringify(doc)).ok).toBe(false);
  });
});

describe('Excel and CSV interchange', () => {
  it('round-trips real XLSX bytes through ExcelJS and the application adapter', async () => {
    const book = demoWorkbook();
    const bytes = await exportXlsx(book);
    const excel = new ExcelJS.Workbook(); await excel.xlsx.load(bytes);
    const sheet = excel.worksheets[0];
    expect(sheet.getCell('B5').value).toBe(28500);
    expect(sheet.getCell('E5').formula).toBe('SUM(B5:D5)');
    expect(sheet.getCell('A4').font.bold).toBe(true);
    expect(sheet.getCell('B5').numFmt).toContain('$');
    expect(sheet.getCell('B1').master.address).toBe('A1');
    expect(sheet.views[0]).toMatchObject({ state: 'frozen', ySplit: 4 });
    const result = await importXlsx(bytes, 'plan.xlsx');
    expect(result.ok).toBe(true);
    if (!result.ok) throw new Error(result.error);
    const imported = result.value.workbook.sheets[result.value.workbook.sheetOrder[0]];
    expect(imported.cellData![4][1].v).toBe(28500);
    expect(imported.cellData![4][4].f).toBe('=SUM(B5:D5)');
    expect(imported.mergeData).toEqual(book.sheets[book.sheetOrder[0]].mergeData);
    expect(result.value.warnings.length).toBeGreaterThan(0);
  });
  it.each([false, true])('preserves date systems and cross-sheet shared formulas (1904=%s)', async date1904 => {
    const excel = new ExcelJS.Workbook(); excel.properties.date1904 = date1904;
    const a = excel.addWorksheet('Data'); const b = excel.addWorksheet('Summary');
    a.getCell('A1').value = new Date('2024-01-01T00:00:00Z');
    a.getCell('A1').numFmt = 'yyyy-mm-dd'; a.getCell('B1').value = 10; a.getCell('B2').value = 20;
    b.fillFormula('A1:A2', 'Data!B1*2', [20, 40]);
    const result = await importXlsx(await excel.xlsx.writeBuffer() as unknown as ArrayBuffer, 'dates.xlsx');
    if (!result.ok) throw new Error(result.error);
    expect(result.value.workbook.dateSystem).toBe(date1904 ? DateSystem.Date1904 : DateSystem.Date1900);
    const data = result.value.workbook.sheets[result.value.workbook.sheetOrder[0]];
    expect(data.cellData![0][0].v).toBe(date1904 ? 43830 : 45292);
    const summary = result.value.workbook.sheets[result.value.workbook.sheetOrder[1]];
    expect(summary.cellData![1][0].f).toBe('=Data!B2*2');
    const roundTrip = new ExcelJS.Workbook(); await roundTrip.xlsx.load(await exportXlsx(result.value.workbook));
    expect(roundTrip.worksheets[0].getCell('A1').value).toEqual(new Date('2024-01-01T00:00:00Z'));
  });
  it('preserves Excel date serials around the 1900 leap-day boundary, including cached formulas', async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet('Calendar');
    const serials = [0, 1, 59, 60, 61, 61.5];
    for (const [r, serial] of serials.entries()) {
      sheet.getCell(r + 1, 1).value = serial;
      sheet.getCell(r + 1, 1).numFmt = 'yyyy-mm-dd hh:mm:ss';
      sheet.getCell(r + 1, 2).value = { formula: `A${r + 1}`, result: serial };
      sheet.getCell(r + 1, 2).numFmt = 'yyyy-mm-dd hh:mm:ss';
    }
    const result = await importXlsx(await excel.xlsx.writeBuffer() as unknown as ArrayBuffer, 'calendar.xlsx');
    if (!result.ok) throw new Error(result.error);
    const book = result.value.workbook;
    const data = book.sheets[book.sheetOrder[0]].cellData!;
    expect(serials.map((_, r) => [data[r][0].v, data[r][1].v])).toEqual(serials.map(serial => [serial, serial]));
    const second = await importXlsx(await exportXlsx(book), 'calendar-export.xlsx');
    if (!second.ok) throw new Error(second.error);
    const returned = second.value.workbook.sheets[second.value.workbook.sheetOrder[0]].cellData!;
    expect(serials.map((_, r) => [returned[r][0].v, returned[r][1].v])).toEqual(serials.map(serial => [serial, serial]));
  });
  it('keeps cached text and logical results in date-formatted formula cells', async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet('Typed results');
    const formulas = [
      { formula: '"2026_12 & west"', result: '2026_12 & west' },
      { formula: '1=2', result: false },
      { formula: '1=1', result: true },
      { formula: '""', result: '' },
    ];
    for (const [index, value] of formulas.entries()) {
      const cell = sheet.getCell(index + 1, 1);
      cell.value = value;
      cell.numFmt = 'yyyy-mm-dd';
    }
    const original = await importXlsx(await excel.xlsx.writeBuffer() as unknown as ArrayBuffer, 'typed-cache.xlsx');
    if (!original.ok) throw new Error(original.error);
    const again = await importXlsx(await exportXlsx(original.value.workbook), 'typed-cache-export.xlsx');
    if (!again.ok) throw new Error(again.error);
    for (const { workbook } of [original.value, again.value]) {
      const cells = workbook.sheets[workbook.sheetOrder[0]].cellData!;
      expect(formulas.map((_, index) => cells[index][0].v)).toEqual(formulas.map(cell => cell.result));
      expect(formulas.map((_, index) => cells[index][0].f)).toEqual(formulas.map(cell => '=' + cell.formula));
    }
  });
  it('round-trips Excel errors and error-looking text as different cell and formula result types', async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet('Error values');
    const standardError = { error: '#DIV/0!' } as const;
    // ExcelJS can write this newer error code even though its type predates it.
    const officeError = { error: '#BLOCKED!' } as unknown as ExcelJS.CellErrorValue;
    sheet.getCell('A1').value = standardError;
    sheet.getCell('A2').value = standardError.error;
    sheet.getCell('B1').value = { formula: '1/0', result: standardError };
    sheet.getCell('B2').value = { formula: '"#DIV/0!"', result: standardError.error };
    sheet.getCell('B1').numFmt = 'yyyy-mm-dd';
    sheet.getCell('B2').numFmt = 'yyyy-mm-dd';
    sheet.getCell('C1').value = officeError;
    sheet.getCell('C2').value = officeError.error;
    const input = await importXlsx(await excel.xlsx.writeBuffer() as unknown as ArrayBuffer, 'errors.xlsx');
    if (!input.ok) throw new Error(input.error);
    const { workbook } = input.value;
    const data = workbook.sheets[workbook.sheetOrder[0]].cellData!;
    expect([data[0][0].t, data[1][0].t, data[0][1].t, data[1][1].t]).toEqual([
      CellValueType.STRING, CellValueType.FORCE_STRING, CellValueType.STRING, CellValueType.FORCE_STRING,
    ]);
    const bytes = await exportXlsx(workbook);
    const roundTrip = new ExcelJS.Workbook();
    await roundTrip.xlsx.load(bytes);
    const reopened = roundTrip.getWorksheet('Error values')!;
    expect(reopened.getCell('A1').value).toEqual(standardError);
    expect(reopened.getCell('A2').value).toBe(standardError.error);
    // Read date-formatted formula caches from XML because ExcelJS coerces their result types.
    const zip = await JSZip.loadAsync(bytes);
    const cached = readNonNumericFormulaCaches(await zip.file('xl/worksheets/sheet1.xml')!.async('string'));
    expect(cached.get('B1')).toEqual(standardError);
    expect(cached.get('B2')).toBe(standardError.error);
    expect(reopened.getCell('C1').value).toEqual(officeError);
    expect(reopened.getCell('C2').value).toBe(officeError.error);

    const csv = importCsv('Text\n#DIV/0!', 'literal.csv');
    if (!csv.ok) throw new Error(csv.error);
    await roundTrip.xlsx.load(await exportXlsx(csv.value.workbook));
    expect(roundTrip.worksheets[0].getCell('A2').value).toBe('#DIV/0!');
  });
  it('keeps styled blank cells blank without converting literal empty text to blank', async () => {
    const book = blankWorkbook();
    book.sheets[book.sheetOrder[0]].cellData = { 0: { 0: { s: { bg: { rgb: '#113355' } } }, 1: { v: '' } } };
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(await exportXlsx(book));
    const sheet = excel.worksheets[0];
    expect(sheet.getCell('A1').value).toBeNull();
    expect(sheet.getCell('A1').fill).toMatchObject({ fgColor: { argb: 'FF113355' } });
    expect(sheet.getCell('B1').value).toBe('');
  });
  it('fails closed on non-XLSX bytes', async () => expect((await importXlsx(new Uint8Array([1, 2, 3]).buffer, 'bad.xlsx')).ok).toBe(false));
  it('preserves CSV quotes, newlines, identifiers, formula-like text, and Unicode', () => {
    const text = 'ID,Note,Formula\r\n0012,"hello,\nworld",=1+2\r\n9007199254740993,"He said ""hi""",λ';
    const result = importCsv(text, 'data.csv');
    if (!result.ok) throw new Error(result.error);
    expect(exportCsv(result.value.workbook, result.value.workbook.sheetOrder[0])).toBe(text);
    expect(result.value.workbook.sheets[result.value.workbook.sheetOrder[0]].cellData![1][2]).toEqual({ v: '=1+2', t: 1 });
  });
  it('exports an empty sheet without fabricated data', () => { const b = blankWorkbook(); expect(exportCsv(b, b.sheetOrder[0])).toBe(''); });
});

describe('analytics and automation', () => {
  const rows = [['Region', 'Product', 'Revenue'], ['West', 'A', 10], ['East', 'A', 5],
    ['West', 'A', 20], ['West', 'B', 60], ['East', 'B', null]];
  const layout: PivotLayout = { rowField: 0, columnField: 1, valueField: 2, aggregate: 'sum', totals: true };
  it('aggregates a cross-tab and calculates weighted grand averages from source rows', () => {
    expect(buildPivot(rows, layout)).toEqual([
      ['Region', 'A', 'B', 'Grand total'], ['West', 30, 60, 90], ['East', 5, 0, 5], ['Grand total', 35, 60, 95],
    ]);
    expect(buildPivot(rows, { ...layout, aggregate: 'average' })).toEqual([
      ['Region', 'A', 'B', 'Grand total'], ['West', 15, 60, 30], ['East', 5, null, 5],
      ['Grand total', 35 / 3, 60, 23.75],
    ]);
    expect(buildPivot(rows, { ...layout, columnField: null, aggregate: 'count', totals: false }))
      .toEqual([['Region', 'Count nonempty of Revenue'], ['West', 3], ['East', 1]]);
  });
  it('keeps category types distinct and separates missing intersections from zeroes', () => {
    expect(buildPivot([['Row', 'Column', 'Value'], [1, 'A', 0], ['1', 'B', 3], ['', 'B', 5]],
      { ...layout, totals: false })).toEqual([['Row', 'A', 'B'], [1, 0, null], ['1', null, 3], ['(blank)', null, 5]]);
  });
  it('transforms data without mutating the source', () => {
    const data = [[' a ', '20'], [' a ', '20'], ['', null]];
    expect(transform(data, 'trim')[0]).toEqual(['a', '20']);
    expect(transform(data, 'numbers')[0]).toEqual([' a ', 20]);
    expect(transform(data, 'deduplicate')).toHaveLength(2);
    expect(transform(data, 'nonempty')).toHaveLength(2);
    expect(data[0][0]).toBe(' a ');
  });
  it('reruns ordered queries on current values and keeps headers outside the transformation', () => {
    const source = [[' Item ', 'Amount'], [' alpha ', '02'], ['alpha', 2], [' ', null]];
    const query = { steps: ['trim', 'numbers', 'nonempty', 'deduplicate'] as const, hasHeader: true };
    expect(runQuery(source, { ...query, steps: [...query.steps] })).toEqual([[' Item ', 'Amount'], ['alpha', 2]]);
    source.push([' beta ', '5']);
    expect(runQuery(source, { ...query, steps: [...query.steps] })).toEqual([[' Item ', 'Amount'], ['alpha', 2], ['beta', 5]]);
    expect(runQuery(source, { ...query, steps: ['deduplicate', 'trim', 'numbers', 'nonempty'] })).toHaveLength(4);
  });
  it('validates all automation steps and rejects ragged data', () => {
    expect(parseAutomation('[{"sheet":"Sheet1","range":"A1:B1","action":"set","values":[[1,2]]}]')).toHaveLength(1);
    expect(() => parseAutomation('[{"sheet":"Sheet1","range":"A1:B2","action":"set","values":[[1,2],[3]]}]')).toThrow('rectangular');
    expect(() => parseAutomation('[{"sheet":"Sheet1","range":"A1","action":"eval"}]')).toThrow('supported action');
  });
});
