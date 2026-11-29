import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { workbookTables } from '../src/workbook-tables';
import { analyzeWorkbook } from '../src/what-if/analysis';

it('round-trips structured Excel tables and recalculates formulas against their column references', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Invoices');
  sheet.addTable({
    ref: 'B4', name: 'InvoicesTable', totalsRow: true,
    columns: [{ name: 'Client', totalsRowLabel: 'Total' }, { name: 'Amount', totalsRowFunction: 'sum' }],
    rows: [['North', 18], ['West', 25]], style: { theme: 'TableStyleMedium2', showRowStripes: true },
  });
  const totals = excel.addWorksheet('Summary');
  totals.getCell('A1').value = { formula: 'SUM(InvoicesTable[Amount])', result: 43 };
  const original = await importXlsx(await excel.xlsx.writeBuffer() as unknown as ArrayBuffer, 'invoices.xlsx');
  if (!original.ok) throw new Error(original.error);
  const { workbook } = original.value;
  const [invoices, summary] = workbook.sheetOrder;
  const tables = workbookTables(workbook);
  expect(tables).toMatchObject([{
    name: 'InvoicesTable', sheetId: invoices, range: { startRow: 3, startColumn: 1, endRow: 6, endColumn: 2 },
    showHeader: true, showTotals: true, columns: [{ name: 'Client', totalsLabel: 'Total' }, { name: 'Amount', totalsFunction: 'sum' }],
    style: { name: 'TableStyleMedium2', rowStripes: true },
  }]);
  const result = await analyzeWorkbook(workbook, {
    kind: 'scenario-summary', scenarios: [18, 30].map(value => [{ cell: { sheetId: invoices, row: 4, column: 2 }, value }]),
    results: [{ sheetId: summary, row: 0, column: 0 }],
  });
  expect(result).toMatchObject({ results: [[43], [43], [55]] });

  const bytes = await exportXlsx(workbook);
  const zip = await JSZip.loadAsync(bytes);
  const part = await zip.file('xl/tables/table1.xml')!.async('string');
  expect(part).toContain('displayName="InvoicesTable"');
  expect(part).toContain('ref="B4:C7"');
  expect(part).toContain('totalsRowFunction="sum"');
  expect(await zip.file('xl/worksheets/sheet2.xml')!.async('string')).toContain('<f>SUM(InvoicesTable[Amount])</f>');
  const reopened = await importXlsx(bytes, 'invoices-round-trip.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  expect(workbookTables(reopened.value.workbook)[0]).toMatchObject({
    name: 'InvoicesTable', range: tables[0].range, columns: tables[0].columns, showHeader: true, showTotals: true, style: tables[0].style,
  });
});
