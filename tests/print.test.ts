import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook } from '../src/model';
import { buildPrintPages, renderPrintHtml } from '../src/print-layout';
import { defaultPrintSettings, printSettings } from '../src/print-settings';
import { definedNames } from '../src/xlsx-names';

it('round-trips Excel page settings, a print area, and repeated titles without treating them as formula names', async () => {
  const excel = new ExcelJS.Workbook();
  const worksheet = excel.addWorksheet("Manager's report", { pageSetup: {
    orientation: 'landscape', paperSize: 9, showGridLines: true, horizontalCentered: true, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
    printArea: 'A2:D25', printTitlesRow: '2:3', printTitlesColumn: 'A:B',
    margins: { left: 0.45, right: 0.55, top: 0.6, bottom: 0.7, header: 0.25, footer: 0.25 },
  } });
  worksheet.getCell('B3').value = 15;
  worksheet.headerFooter.oddHeader = '&LReport&C&A';
  worksheet.headerFooter.oddFooter = '&RPage &P of &N';

  const fixture = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const workbookPart = fixture.file('xl/workbook.xml')!;
  // Excel uses a doubled apostrophe inside quoted sheet names.
  fixture.file(workbookPart.name, (await workbookPart.async('string')).replaceAll('&apos;Manager&apos;s report&apos;', '&apos;Manager&apos;&apos;s report&apos;'));
  const first = await importXlsx(await fixture.generateAsync({ type: 'arraybuffer' }), 'manager.xlsx');
  if (!first.ok) throw new Error(first.error);
  const workbook = first.value.workbook;
  const sheet = workbook.sheets[workbook.sheetOrder[0]];
  expect(definedNames(workbook)).toEqual([]);
  const setup = printSettings(sheet);
  expect(setup).toMatchObject({
    paperSize: 9, orientation: 'landscape', gridlines: true, horizontalCentered: true, scaling: { mode: 'fit', width: 1, height: 0 },
    margins: { left: 0.45, right: 0.55, top: 0.6, bottom: 0.7 },
    areas: [{ startRow: 1, endRow: 24, startColumn: 0, endColumn: 3 }],
    repeatRows: { start: 1, end: 2 }, repeatColumns: { start: 0, end: 1 }, header: '&LReport&C&A', footer: '&RPage &P of &N',
  });
  const exported = await exportXlsx(workbook);
  const zip = await JSZip.loadAsync(exported);
  const xml = await zip.file('xl/workbook.xml')!.async('string');
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  expect(sheetXml).toMatch(/<printOptions [^>]*gridLines="1"[^>]*gridLinesSet="1"/);
  expect(xml).toContain('_xlnm.Print_Area');
  expect(xml).toContain('_xlnm.Print_Titles');
  expect(xml).toContain('&apos;Manager&apos;&apos;s report&apos;!$A$2:$D$25');
  const reopened = await importXlsx(exported, 'manager-edited.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const copy = reopened.value.workbook;
  expect(printSettings(copy.sheets[copy.sheetOrder[0]])).toEqual(setup);
});

it('paginates filtered and merged worksheet cells with repeated headings and safe printable text', () => {
  const book = blankWorkbook('Report & budget');
  const [id] = book.sheetOrder;
  const sheet = book.sheets[id];
  sheet.name = 'Budget';
  sheet.defaultColumnWidth = 180;
  sheet.defaultRowHeight = 28;
  sheet.rowData = { 3: { hd: 1 } };
  sheet.mergeData = [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }];
  book.resources = [{ name: 'SHEET_FILTER_PLUGIN', data: JSON.stringify({ [id]: { cachedFilteredOut: [4] } }) }];
  const settings = { ...defaultPrintSettings, areas: [{ startRow: 0, endRow: 80, startColumn: 0, endColumn: 6 }],
    scaling: { mode: 'fit' as const, width: 1, height: 0 }, repeatRows: { start: 0, end: 0 }, footer: 'Page &P of &N' };
  const { pages } = buildPrintPages(book, id, settings);
  expect(pages.length).toBeGreaterThan(1);
  expect(pages.every(page => page.rows[0] === 0 && page.columns.length === 7)).toBe(true);
  expect(pages.flatMap(page => page.rows)).not.toContain(3);
  expect(pages.flatMap(page => page.rows)).not.toContain(4);
  const rendered = renderPrintHtml(book, id, settings, (row, column) => row === 0 && column === 0 ? '<Budget>' : '');
  expect(rendered.pages).toBe(pages.length);
  expect(rendered.html).toContain('colspan="3"');
  expect(rendered.html).toContain('&lt;Budget&gt;');
  expect(rendered.html).toContain(`Page 2 of ${pages.length}`);
  expect(rendered.html).toContain('default-src');
});

it('prints a small area that fits entirely inside the repeated titles', () => {
  const book = blankWorkbook('Report');
  const [id] = book.sheetOrder;
  const settings = { ...defaultPrintSettings, areas: [{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }],
    repeatRows: { start: 0, end: 1 }, repeatColumns: { start: 0, end: 1 } };
  expect(buildPrintPages(book, id, settings).pages).toEqual([{ rows: [0, 1], columns: [0, 1], scale: 1 }]);
});
