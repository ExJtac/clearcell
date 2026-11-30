import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { CellValueType, DateSystem } from '@univerjs/core';
import { chromium, firefox, webkit } from 'playwright';
import { preview } from 'vite';
import { vbaFixture } from './fixtures/vba-project.ts';

async function macroWorkbook(projectBytes) {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Sales').getCell('B2').value = 'Original';
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const relsPart = 'xl/_rels/workbook.xml.rels';
  const rels = await zip.file(relsPart).async('string');
  zip.file(relsPart, rels.replace('</Relationships>', '<Relationship Id="rIdMacro" Target="vbaProject.bin" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject"/></Relationships>'));
  const types = await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml', types
    .replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    .replace('</Types>', '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'));
  zip.file('xl/vbaProject.bin', projectBytes);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function arrayWorkbook() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Spills');
  sheet.getCell('A1').value = { formula: '_xlfn.SEQUENCE(3,2,10,2)', shareType: 'array', ref: 'A1:B3', result: 10 };
  sheet.getCell('B1').value = 12;
  sheet.getCell('A2').value = 14;
  sheet.getCell('B2').value = 16;
  sheet.getCell('A3').value = 18;
  sheet.getCell('B3').value = 20;
  sheet.getCell('D1').value = { formula: 'SUM(_xlfn.ANCHORARRAY(A1))', result: 0 };
  sheet.getCell('E1').value = { error: '#DIV/0!' };
  sheet.getCell('E2').value = '#DIV/0!';
  sheet.getCell('F1').value = { formula: 'ISERROR(E1)', result: 0 };
  sheet.getCell('F2').value = { formula: 'ISTEXT(E2)', result: 0 };
  sheet.getCell('H1').value = { formula: 'ROWS(_xlfn.TRIMRANGE(B1:B10))', result: 0 };
  sheet.getCell('H2').value = { formula: 'ROWS(_xlfn._TRO_TRAILING(B1:B10))', result: 0 };
  sheet.getCell('H3').value = { formula: '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,IF(_xlfn.ISOMITTED(_xlpm.y),"missing",_xlpm.x+_xlpm.y))(1,)', result: 'stale cache' };
  sheet.getCell('J2').value = 'East';
  sheet.getCell('K2').value = 'Q1';
  sheet.getCell('L2').value = 4;
  sheet.getCell('J3').value = 'West';
  sheet.getCell('K3').value = 'Q2';
  sheet.getCell('L3').value = 7;
  sheet.getCell('N1').value = { formula: '_xlfn.PIVOTBY(J2:J3,K2:K3,L2:L3,_xleta.SUM)', result: 'stale cache' };
  sheet.getCell('S1').value = { formula: 'INDEX(_xlfn.ANCHORARRAY(N1),4,4)', result: 0 };
  sheet.getCell('S2').value = { formula: 'DBCS("ﾊﾟﾝ")', result: 'stale cache' };
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

async function waitForCell(page, row, column, value, name, anySheet = false, format, type) {
  await page.waitForFunction(async ({ row, column, value, name, anySheet, format, type }) => {
    const database = await new Promise((resolve, reject) => {
      const request = indexedDB.open('clearcell');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    try {
      const workbooks = await new Promise((resolve, reject) => {
        const request = database.transaction('workbooks').objectStore('workbooks').getAll();
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      return workbooks.some(({ workbook }) => {
        const sheetIds = anySheet ? workbook.sheetOrder : workbook.sheetOrder.slice(0, 1);
        return (!name || workbook.name === name) && sheetIds.some(id => {
          const cell = workbook.sheets[id].cellData?.[row]?.[column];
          const style = typeof cell?.s === 'string' ? workbook.styles[cell.s] : cell?.s;
          return cell?.v === value && (format === undefined || (style?.n?.pattern ?? null) === format)
            && (type === undefined || cell?.t === type);
        });
      });
    } finally {
      database.close();
    }
  }, { row, column, value, name, anySheet, format, type });
}

async function testPivotFilter(page) {
  const rows = [['Area', 'Amount', 'Ordered'], ['East', 10, 43889], ['West', 14, 43890], ['Northeast', 12, 43889.75]];
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.map((v, c) => [c, {
    v, t: typeof v === 'number' ? 2 : 1, ...(r && c === 2 ? { s: 'orderedDate' } : {}),
  }]))]));
  const source = {
    format: 'clearcell', version: 1, updatedAt: new Date().toISOString(), warnings: [], charts: [],
    workbook: {
      id: 'pivot-browser', name: 'Pivot labels', appVersion: '1.6.2', locale: 'enUS', dateSystem: DateSystem.Date1904,
      styles: { orderedDate: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } } }, sheetOrder: ['sales'],
      sheets: { sales: { id: 'sales', name: 'Sales', rowCount: 1000, columnCount: 52, cellData } },
    },
    pivots: [{
      id: 'sales-pivot', title: 'Sales by area', sheetId: 'sales',
      range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 },
      rowField: 0, columnField: null, valueField: 1, aggregate: 'sum', totals: true,
    }],
  };
  source.pivots.push({ ...source.pivots[0], id: 'weekly-pivot', title: 'Weekly sales' });
  await page.locator('#file').setInputFiles({ name: 'Pivot labels.clearcell', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(source)) });
  await page.waitForFunction(() => document.querySelector('#document-name').value === 'Pivot labels');
  await waitForCell(page, 3, 1, 12, 'Pivot labels');
  await page.locator('#pivot').click();
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-label-filters summary').click();
  const rule = page.locator('[data-label-field="0"]');
  await rule.locator('select').selectOption('captionEndsWith');
  await rule.locator('input').first().fill('east');
  await page.locator('#pivot-save').click();
  const preview = page.locator('#pivot-preview table');
  await preview.getByRole('cell', { name: 'Northeast', exact: true }).waitFor();
  await preview.getByRole('cell', { name: '22', exact: true }).waitFor();
  assert.equal(await preview.getByRole('cell', { name: 'West', exact: true }).count(), 0);
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-value-filters summary').click();
  const rank = page.locator('[data-value-filter-field="0"]');
  await rank.locator('[data-condition]').selectOption('percent');
  await rank.locator('[data-amount]').fill('50');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 12' }).waitFor();
  assert.equal(await preview.getByRole('cell', { name: 'East', exact: true }).count(), 0);
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-display').selectOption('percentOfTotal');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 100.00%' }).waitFor();
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-display').selectOption('index');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 1.00' }).waitFor();

  await page.locator('#pivot-edit').click();
  assert.equal(await page.locator('#pivot-display').inputValue(), 'index');
  await page.locator('#pivot-display').selectOption('runTotal');
  const base = page.locator('#pivot-base-field');
  await base.selectOption('0');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast 12', exact: true }).waitFor();
  await preview.getByRole('row', { name: 'Grand total', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  assert.equal(await base.inputValue(), '0');
  await page.locator('#pivot-display').selectOption('rankDescending');
  assert.equal(await base.inputValue(), '0');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast 1', exact: true }).waitFor();
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-display').selectOption('percentOfRunningTotal');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast 100.00%', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-display').selectOption('percentOfParentRow');
  await base.waitFor({ state: 'hidden' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast 100.00%', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-display').selectOption('percent');
  const baseItem = page.locator('#pivot-base-item');
  await baseItem.selectOption({ label: 'Northeast' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast 100.00%', exact: true }).waitFor();
  await page.locator('#pivot-edit').click();
  assert.equal(await baseItem.locator('option:checked').textContent(), 'Northeast');
  await baseItem.selectOption({ label: 'East' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Northeast #N/A', exact: true }).waitFor();
  await page.locator('#pivot-copy').click();
  await waitForCell(page, 1, 1, '#N/A', 'Pivot labels', true, undefined, CellValueType.STRING);
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-show-error-caption').check();
  await page.locator('#pivot-error-caption').fill('#N/A');
  await page.locator('#pivot-save').click();
  await page.locator('#pivot-copy').click();
  await waitForCell(page, 1, 1, '#N/A', 'Pivot labels', true, undefined, CellValueType.FORCE_STRING);

  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-show-error-caption').uncheck();
  await page.locator('#pivot-rows').selectOption('2');
  await page.locator('#pivot-display').selectOption('');
  await page.locator('#pivot-date-filters summary').click();
  const dates = page.locator('[data-date-field="2"]');
  await dates.locator('select').selectOption('dateBetween');
  await dates.locator('[data-start]').fill('2024-02-29');
  await page.locator('#pivot-save').click();
  await page.getByText('Enter a valid date range for Ordered.', { exact: true }).waitFor();
  await dates.locator('[data-end]').fill('2024-02-29');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 22' }).waitFor();
  await preview.getByRole('cell', { name: '2024-02-29 18:00:00.000' }).waitFor();

  await page.locator('#pivot-edit').click();
  assert.equal(await dates.locator('[data-start]').inputValue(), '2024-02-29');
  await dates.locator('select').selectOption('dateEqual');
  await dates.locator('[data-whole-day]').uncheck();
  await dates.locator('[data-start]').fill('2024-02-29T18:00');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 12' }).waitFor();
  await page.locator('#pivot-copy').click();
  await waitForCell(page, 1, 0, 43889.75, 'Pivot labels', true, 'yyyy-mm-dd hh:mm:ss.000');

  await page.locator('#pivot-edit').click();
  await dates.locator('select').selectOption('M2');
  await dates.locator('[data-start]').waitFor({ state: 'hidden' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 22' }).waitFor();
  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-aggregate').selectOption('product');
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'Grand total 120' }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-add-row').click();
  await page.locator('[data-pivot-row="0"]').selectOption('0');
  const subtotal = page.locator('#pivot-row-subtotals [data-subtotal-controls="2"]');
  await subtotal.locator('summary').click();
  await subtotal.locator('[value="countNums"]').check();
  await subtotal.locator('[value="average"]').check();
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: /2024-02-29 18:00:00.000 Count Numbers\s+1/ }).waitFor();
  await preview.getByRole('row', { name: /2024-02-29 18:00:00.000 Average\s+12/ }).waitFor();

  await page.locator('#pivot-edit').click();
  const innerSubtotal = page.locator('#pivot-row-subtotals [data-subtotal-controls="0"]');
  await innerSubtotal.locator('summary').click();
  await innerSubtotal.locator('[value="countNums"]').check();
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: 'East Count Numbers 1', exact: true }).waitFor();
  await preview.getByRole('row', { name: 'Northeast Count Numbers 1', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.getByRole('button', { name: 'Remove row field 2', exact: true }).click();
  await page.locator('#pivot-columns').selectOption('0');
  await page.locator('#pivot-value-label').fill('Revenue');
  await page.locator('#pivot-add-value').click();
  await page.getByLabel('Value label 2 (optional)').fill('Records');
  const position = page.locator('#pivot-value-position');
  await position.selectOption({ label: 'Columns before Area' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Revenue / East', exact: true }).waitFor();
  const headers = await preview.getByRole('columnheader').allTextContents();
  assert.deepEqual(headers.slice(1, 5), ['Revenue / East', 'Revenue / Northeast', 'Records / East', 'Records / Northeast']);
  await page.locator('#pivot-edit').click();
  assert.equal(await position.inputValue(), 'column:0');
  await page.locator('#pivot-rows').selectOption('0');
  await page.locator('#pivot-columns').selectOption('2');
  await page.locator('[data-date-field="2"] select').selectOption('');
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Revenue / 2024-02-29 18:00:00', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.locator('#pivot-calculations summary').click();
  await page.locator('#pivot-add-calculation').click();
  const calculation = page.locator('#pivot-formulas section').first();
  await calculation.getByLabel('Name', { exact: true }).fill('Squared sales');
  await calculation.getByLabel('Formula', { exact: true }).fill('=Unknown');
  await page.locator('#pivot-value-label').fill('');
  await page.locator('#pivot-values').selectOption({ label: 'Squared sales' });
  assert.equal(await page.locator('#pivot-aggregate').isDisabled(), true);
  await page.locator('#pivot-save').click();
  await page.getByText('Unknown field "Unknown". Check the formula for "Squared sales".', { exact: true }).waitFor();
  await calculation.getByLabel('Formula', { exact: true }).fill('=IF(Amount>13,ROUND(Amount^2,0),MROUND(Amount^2,5))');
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Sum of Squared sales / 2024-02-29 00:00:00', exact: true }).waitFor();
  const east = preview.getByRole('row').filter({ has: page.getByRole('cell', { name: 'East', exact: true }) });
  assert.equal(await east.getByRole('cell').nth(1).textContent(), '100');

  await page.locator('#pivot-edit').click();
  await page.getByText('Group dates', { exact: true }).click();
  await page.locator('#pivot-group-unit').selectOption('years');
  await page.locator('#pivot-add-date-group').click();
  await page.getByRole('status').filter({ hasText: 'Years (Ordered) added.' }).waitFor();
  await page.locator('#pivot-group-unit').selectOption('months');
  await page.locator('#pivot-add-date-group').click();
  await page.locator('#pivot-rows').selectOption({ label: 'Years (Ordered)' });
  await page.locator('#pivot-columns').selectOption({ label: 'Months (Ordered)' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Sum of Squared sales / Feb', exact: true }).waitFor();
  const year = preview.getByRole('row').filter({ has: page.getByRole('cell', { name: '2024', exact: true }) });
  assert.equal(await year.getByRole('cell').nth(1).textContent(), '484');
  await page.locator('#pivot-edit').click();
  assert.equal(await page.locator('#pivot-rows option:checked').textContent(), 'Years (Ordered)');
  assert.equal(await page.locator('#pivot-columns option:checked').textContent(), 'Months (Ordered)');
  await page.locator('#pivot-columns').selectOption({ label: 'Ordered' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Sum of Squared sales / 2024-02-29 00:00:00', exact: true }).waitFor();

  await page.locator('#pivot-edit').click();
  await page.getByText('Group dates', { exact: true }).click();
  await page.locator('#pivot-group-unit').selectOption('hours');
  await page.locator('#pivot-add-date-group').click();
  await page.locator('#pivot-columns').selectOption({ label: 'Hours (Ordered)' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('columnheader', { name: 'Sum of Squared sales / 6 PM', exact: true }).waitFor();

  await page.locator('#pivot-saved').selectOption('weekly-pivot');
  await page.locator('#pivot-edit').click();
  await page.getByText('Group dates', { exact: true }).click();
  await page.locator('#pivot-group-unit').selectOption('days');
  await page.locator('#pivot-day-interval').fill('1');
  await page.locator('#pivot-add-date-group').click();
  await page.getByText('Enter a day interval between 2 and 32,767.', { exact: true }).waitFor();
  await page.locator('#pivot-day-interval').fill('7');
  await page.locator('#pivot-day-start').fill('2024-02-26');
  await page.locator('#pivot-day-end').fill('2024-03-03');
  await page.locator('#pivot-add-date-group').click();
  await page.locator('#pivot-rows').selectOption({ label: '7 days (Ordered)' });
  await page.locator('#pivot-save').click();
  await preview.getByRole('row', { name: '2/26/2024 - 3/3/2024 36', exact: true }).waitFor();
}

async function testPivotSourceErrors(page) {
  const rows = [['Group', 'Units', 'Price'], ['East', '#VALUE!', 10], ['East', '#VALUE!', '#DIV/0!'],
    ['East', 5, 20], ['West', 4, 8]];
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.map((v, c) => [c, {
    v, t: typeof v === 'number' ? CellValueType.NUMBER : r === 2 && c === 1 ? CellValueType.FORCE_STRING : CellValueType.STRING,
  }]))]));
  const source = {
    format: 'clearcell', version: 1, updatedAt: new Date().toISOString(), warnings: [], charts: [],
    workbook: {
      id: 'pivot-source-errors', name: 'Pivot errors', appVersion: '1.6.2', locale: 'enUS', sheetOrder: ['source'],
      styles: {}, sheets: { source: { id: 'source', name: 'Source', rowCount: 1000, columnCount: 52, cellData } },
    },
    pivots: [{ id: 'source-errors', title: 'Source errors', sheetId: 'source',
      range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 },
      rowField: 0, columnField: null, valueField: 1, aggregate: 'countNums', totals: true,
      additionalMeasures: [{ field: 1, aggregate: 'count' }, { field: 2, aggregate: 'average' }, { field: 1, aggregate: 'sum' }],
    }],
  };
  await page.locator('#file').setInputFiles({ name: 'Pivot-errors.clearcell', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(source)) });
  await page.waitForFunction(() => document.querySelector('#document-name').value === 'Pivot errors');
  await waitForCell(page, 1, 1, '#VALUE!', 'Pivot errors', false, undefined, CellValueType.STRING);
  await page.locator('#pivot').click();
  const preview = page.locator('#pivot-preview table');
  await preview.getByRole('row', { name: 'East 1 3 #DIV/0! #VALUE!', exact: true }).waitFor();
  await preview.getByRole('row', { name: 'Grand total #VALUE! #VALUE! #DIV/0! #VALUE!', exact: true }).waitFor();
  await page.locator('#pivot-copy').click();
  await waitForCell(page, 1, 3, '#DIV/0!', 'Pivot errors', true, undefined, CellValueType.STRING);
}

async function testLinkedPivotReport(page) {
  const rows = [['Area', 'Amount'], ['East', 4], ['East', 8], ['West', 6], ['West', 3]];
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.map((v, c) => [c, {
    v, t: typeof v === 'number' ? CellValueType.NUMBER : CellValueType.STRING,
  }]))]));
  const source = {
    format: 'clearcell', version: 1, updatedAt: new Date().toISOString(), warnings: [], charts: [],
    workbook: {
      id: 'pivot-linked-browser', name: 'Linked pivot', appVersion: '1.6.2', locale: 'enUS', styles: {}, sheetOrder: ['source'],
      sheets: { source: { id: 'source', name: 'Source data', rowCount: 1000, columnCount: 52, cellData } },
    },
    pivots: [{ id: 'linked-pivot', title: 'Sales report', sheetId: 'source',
      range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 }, rowField: 0, columnField: null,
      valueField: 1, aggregate: 'sum', totals: true }],
  };
  const write = async steps => {
    await page.locator('#automate').click();
    await page.locator('#automation-code').fill(JSON.stringify(steps));
    await page.locator('#automation-run').click();
    await page.locator('#dialog').waitFor({ state: 'hidden' });
  };
  await page.locator('#file').setInputFiles({ name: 'Linked pivot.clearcell', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(source)) });
  await waitForCell(page, 1, 1, 4, 'Linked pivot');
  await page.locator('#pivot').click();
  await page.locator('#pivot-load').click();
  await page.getByText('Linked worksheet Sales report', { exact: true }).waitFor();
  await waitForCell(page, 1, 1, 12, 'Linked pivot', true);

  await write([{ sheet: 'Source data', range: 'D2', action: 'set', values: [["=GETPIVOTDATA(\"Amount\",'Sales report'!B3,\"Area\",\"East\")"]] }]);
  await waitForCell(page, 1, 3, 12, 'Linked pivot');
  await write([{ sheet: 'Source data', range: 'B2', action: 'set', values: [[10]] }]);
  await page.locator('#pivot-refresh').click();
  await waitForCell(page, 1, 1, 18, 'Linked pivot', true);
  await waitForCell(page, 1, 3, 18, 'Linked pivot');

  await page.locator('#download').click();
  const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#save-xlsx').click()]);
  const chunks = [];
  for await (const chunk of await download.createReadStream()) chunks.push(chunk);
  const exported = Buffer.concat(chunks);
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(exported);
  assert.deepEqual(excel.worksheets.map(sheet => sheet.name), ['Source data', 'Sales report']);
  assert.equal(excel.getWorksheet('Sales report').getCell('B2').value, 18);
  const bundle = await JSZip.loadAsync(exported);
  assert.ok(bundle.file('xl/pivotTables/pivotTable1.xml'));
  await page.locator('#dialog').waitFor({ state: 'hidden' });

  await write([
    { sheet: 'Source data', range: 'A3', action: 'set', values: [['North']] },
    { sheet: 'Sales report', range: 'B5', action: 'set', values: [['Reserved']] },
  ]);
  await page.locator('#pivot-refresh').click();
  await page.locator('#toast').getByText('The PivotTable does not fit in its worksheet.', { exact: false }).waitFor();
  await waitForCell(page, 4, 1, 'Reserved', 'Linked pivot', true);
  await waitForCell(page, 1, 1, 18, 'Linked pivot', true);

  await page.locator('#file').setInputFiles({ name: 'Native pivot lookup.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: exported });
  await page.waitForFunction(() => document.querySelector('#document-name').value === 'Native pivot lookup');
  await write([
    { sheet: 'Source data', range: 'D3', action: 'set', values: [["=GETPIVOTDATA(\"Amount\",'Sales report'!B3,\"Area\",\"East\")"]] },
    { sheet: 'Source data', range: 'D4', action: 'set', values: [["=GETPIVOTDATA(\"Amount\",'Sales report'!A2:B3,\"Area\",\"East\")"]] },
  ]);
  await waitForCell(page, 2, 3, 18, 'Native pivot lookup');
  await waitForCell(page, 3, 3, 18, 'Native pivot lookup');

  await write([
    { sheet: 'Source data', range: 'F2:F4', action: 'set', values: [['East'], ['=NA()'], ['West']] },
    { sheet: 'Source data', range: 'H2', action: 'set', values: [["=GETPIVOTDATA(\"Amount\",'Sales report'!B3,\"Area\",F2:F4)"]] },
    { sheet: 'Source data', range: 'J2', action: 'set', values: [["=IFERROR(GETPIVOTDATA(\"Amount\",'Sales report'!B3,\"Area\",{\"West\",\"East\";\"Missing\",\"West\"}),0)"]] },
    { sheet: 'Source data', range: 'M2:Q2', action: 'set', values: [[
      '=SUM(J2#)', '=INDEX(H2#,2)', '=INDEX(H2#,3)', '=INDEX(J2#,1,2)', '=INDEX(J2#,2,1)',
    ]] },
  ]);
  await waitForCell(page, 1, 7, 18, 'Native pivot lookup');
  await waitForCell(page, 1, 12, 36, 'Native pivot lookup');
  await waitForCell(page, 1, 13, '#N/A', 'Native pivot lookup');
  await waitForCell(page, 1, 14, 9, 'Native pivot lookup');
  await waitForCell(page, 1, 15, 18, 'Native pivot lookup');
  await waitForCell(page, 1, 16, 0, 'Native pivot lookup');
}

async function openSpreadsheet(browser, url) {
  const page = await browser.newPage({ viewport: { width: 1440, height: 940 } });
  page.setDefaultTimeout(20_000);
  await page.goto(url);
  await page.locator('#editor canvas').first().waitFor();
  await page.locator('#save-state').getByText('Saved on this device', { exact: true }).waitFor();
  return page;
}

async function openNewQuery(page) {
  await page.locator('#m-query-new').click();
  const editor = page.locator('dialog[open] #m-query-source');
  try {
    await editor.waitFor();
  } catch (cause) {
    const toast = await page.locator('#toast').textContent();
    throw new Error(`The Power Query editor did not open. Last status: ${toast}`, { cause });
  }
  return editor;
}

async function testLocalQuery(page) {
  await page.locator('#transform').click();
  await (await openNewQuery(page)).fill(`let
    File = File.Contents("exports/orders.csv"),
    Csv = Csv.Document(File),
    Headers = Table.PromoteHeaders(Csv)
  in Table.TransformColumnTypes(Headers, {{"Quantity", Int64.Type}})`);
  await page.locator('#query-save').click();
  const attach = async (path, buffer, name, mimeType = 'text/csv') => {
    await page.locator('#query-local-files').click();
    await page.getByLabel('M source path').fill(path);
    await page.getByLabel('Local file', { exact: true }).setInputFiles({ name, mimeType, buffer: Buffer.from(buffer) });
    await page.getByRole('button', { name: 'Attach file' }).click();
    await page.locator('#query-local-file-list').getByText(name, { exact: false }).waitFor();
    await page.getByRole('button', { name: 'Close dialog' }).click();
    await page.locator('#dialog').waitFor({ state: 'hidden' });
  };
  await attach('exports/orders.csv', 'Product,Quantity\nViolet tulips,9\n', 'orders-first.csv');
  await page.locator('#query-load').click();
  await waitForCell(page, 1, 0, 'Violet tulips', undefined, true);
  await waitForCell(page, 1, 1, 9, undefined, true);
  await page.getByRole('button', { name: 'Refresh output worksheet' }).waitFor();
  await attach('exports/orders.csv', 'Product,Quantity\nViolet tulips,12\nDaffodils,4\n', 'orders-updated.csv');
  await page.locator('#query-load').click();
  await waitForCell(page, 1, 1, 12, undefined, true);
  await waitForCell(page, 2, 0, 'Daffodils', undefined, true);
  await page.locator('#save-state').getByText('Saved on this device', { exact: true }).waitFor();
  await page.reload();
  await page.locator('#save-state').getByText('Saved on this device', { exact: true }).waitFor();
  await page.locator('#transform').click();
  await page.locator('#query-run').click();
  await page.locator('#toast').getByText('Attach a file for “exports/orders.csv” in Local query files to run File.Contents.').waitFor();

  const excel = new ExcelJS.Workbook();
  excel.addWorksheet('Inventory').addRows([['Name', 'Count'], ['Hawthorn', 27]]);
  await (await openNewQuery(page)).fill('Excel.Workbook(File.Contents("exports/inventory.xlsx"), true){[Item="Inventory",Kind="Sheet"]}[Data]');
  await page.locator('#query-save').click();
  await attach('exports/inventory.xlsx', await excel.xlsx.writeBuffer(), 'inventory.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await page.locator('#query-load').click();
  await waitForCell(page, 1, 0, 'Hawthorn', undefined, true);
  await waitForCell(page, 1, 1, 27, undefined, true);

  await (await openNewQuery(page)).fill('Table.FromRecords(Json.Document(File.Contents("exports/pick.json"))[items])');
  await page.locator('#query-save').click();
  await attach('exports/pick.json', '{"items":[{"Product":"Wisteria","Quantity":16}]}', 'pick.json', 'application/json');
  await page.locator('#query-load').click();
  await waitForCell(page, 1, 0, 'Wisteria', undefined, true);
  await waitForCell(page, 1, 1, 16, undefined, true);
}

async function testWebQuery(page, endpoint) {
  await (await openNewQuery(page)).fill(`Table.FromRecords(Json.Document(Web.Contents("${endpoint}/api", [RelativePath="inventory", Query=[name="Lilac & Fern"]]))[items])`);
  await page.locator('#query-save').click();
  const matches = url => url.pathname === '/api/inventory' && url.searchParams.get('name') === 'Lilac & Fern';
  const response = Promise.withResolvers();
  await page.route(matches, async route => {
    await response.promise;
    await route.continue();
  }, { times: 1 });
  try {
    await Promise.all([page.waitForRequest(request => matches(new URL(request.url()))), page.locator('#query-load').click()]);
    const button = await page.locator('#m-query-new').elementHandle();
    const bounds = await button.boundingBox();
    assert.ok(bounds);
    await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
    await page.mouse.down();
    try {
      response.resolve();
      await page.getByRole('button', { name: 'Refresh output worksheet' }).waitFor();
      assert.equal(await button.evaluate(node => node.isConnected), true, 'Loading a worksheet must leave the pressed New Query button attached.');
    } finally {
      await page.mouse.up();
    }
  } finally {
    response.resolve();
  }
  await page.locator('dialog[open] #m-query-source').waitFor();
  await page.getByRole('button', { name: 'Close dialog' }).click();
  await page.locator('#dialog').waitFor({ state: 'hidden' });
  await waitForCell(page, 1, 0, 'Lilac & Fern', undefined, true);
  await waitForCell(page, 1, 1, 31, undefined, true);
  await page.locator('#query-edit').click();
  await page.locator('#m-query-source').fill(`try Table.FromRecords(Json.Document(Web.Contents("${endpoint}/missing"))[items])
    catch (problem) => #table({"Product","Quantity"}, {{problem[Reason], 42}})`);
  await page.locator('#query-save').click();
  await page.getByRole('button', { name: 'Refresh output worksheet' }).click();
  await waitForCell(page, 1, 0, 'DataSource.Error', undefined, true);
  await waitForCell(page, 1, 1, 42, undefined, true);
  await page.getByRole('button', { name: 'Unlink output' }).click();
  await page.getByRole('button', { name: 'Load to worksheet', exact: true }).waitFor();
  await waitForCell(page, 1, 1, 42, undefined, true);
}

async function testQueryDates(page) {
  await (await openNewQuery(page)).fill('Table.TransformColumnTypes(#table({"Due"}, {{"29/02/2024"}}), {{"Due",type date}}, "en-GB")');
  await page.locator('#query-save').click();
  await page.getByRole('button', { name: 'Load to worksheet' }).click();
  await waitForCell(page, 1, 0, 45351, undefined, true, 'yyyy-mm-dd');
  await page.locator('#query-edit').click();
  await page.locator('#m-query-source').fill('#table({"Count"}, {{7}})');
  await page.locator('#query-save').click();
  await page.getByRole('button', { name: 'Refresh output worksheet' }).click();
  await waitForCell(page, 1, 0, 7, undefined, true, null);
}

async function testQueryReshape(page) {
  await (await openNewQuery(page)).fill(`let
    Wide = #table({"Location", "January", "February"}, {{"North", 17, null}, {"North", 49, 29}}),
    Long = Table.UnpivotOtherColumns(Wide, {"Location"}, "Month", "Units"),
    Pivoted = Table.Pivot(Long, List.Distinct(Long[Month]), "Month", "Units", List.Sum),
    PlanSource = #table({"Location", "Budget"}, {{"North depot", 70}, {"South depot", 43}}),
    Plan = Table.ReplaceValue(PlanSource, " depot", "", Replacer.ReplaceText, {"Location"})
  in Table.Join(Pivoted, "Location", Plan, "Location", JoinKind.FullOuter)`);
  await page.locator('#query-save').click();
  await page.getByRole('button', { name: 'Load to worksheet' }).click();
  await waitForCell(page, 1, 0, 'North', undefined, true);
  await waitForCell(page, 1, 1, 66, undefined, true);
  await waitForCell(page, 1, 2, 29, undefined, true);
  await waitForCell(page, 2, 0, 'South', undefined, true);
  await waitForCell(page, 2, 3, 43, undefined, true);
}

async function testEncryptedDownload(page) {
  const password = 'Synthetic browser encryption test';
  await page.locator('#download').click();
  await page.locator('#encrypt-download').check();
  await page.locator('#export-password').fill(password);
  await page.locator('#export-password-confirm').fill(password);
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    page.locator('#save-xlsx').click(),
  ]);
  const chunks = [];
  for await (const chunk of await download.createReadStream()) chunks.push(chunk);
  const bytes = Buffer.concat(chunks);
  assert.equal(bytes.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  await page.locator('#file').setInputFiles({
    name: 'Encrypted browser workbook.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: bytes,
  });
  const unlock = page.locator('#unlock-workbook');
  await unlock.locator('input').fill('Incorrect test password');
  await unlock.getByRole('button', { name: 'Unlock workbook' }).click();
  await unlock.getByRole('status').getByText('The Excel file password is incorrect.', { exact: true }).waitFor();
  await unlock.locator('input').fill(password);
  await unlock.getByRole('button', { name: 'Unlock workbook' }).click();
  const state = page.locator('#save-state');
  try {
    await state.getByText('Encrypted workbook · Session only', { exact: true }).waitFor();
  } catch (cause) {
    const [saveStatus, toast, passwordStatus, name] = await Promise.all([
      state.textContent(), page.locator('#toast').textContent(), unlock.getByRole('status').textContent({ timeout: 3000 }).catch(() => ''),
      page.locator('#document-name').inputValue(),
    ]);
    throw new Error(`Encrypted workbook did not finish opening. ${JSON.stringify({ saveStatus, toast, passwordStatus, name })}`, { cause });
  }
  const workbookName = page.locator('#document-name');
  assert.equal(await workbookName.inputValue(), 'Encrypted browser workbook');
  await workbookName.fill('Encrypted browser draft');
  await workbookName.press('Enter');
  await state.getByText('Unsaved · Download encrypted workbook', { exact: true }).waitFor();
}

async function testDownloadDuringOpen(page) {
  const source = new ExcelJS.Workbook();
  source.addWorksheet('Replacement').getCell('A1').value = 'Replacement contents';
  await page.evaluate(bytes => {
    const input = document.querySelector('#file');
    const transfer = new DataTransfer();
    transfer.items.add(new File([Uint8Array.from(bytes)], 'Replacement-workbook.xlsx'));
    const ready = new Promise(resolve => document.addEventListener('release-workbook-fixture', resolve, { once: true }));
    const read = File.prototype.arrayBuffer;
    File.prototype.arrayBuffer = async function () {
      if (this.name === 'Replacement-workbook.xlsx') {
        File.prototype.arrayBuffer = read;
        input.dataset.fixtureReading = 'true';
        await ready;
      }
      return read.call(this);
    };
    input.files = transfer.files;
    input.dispatchEvent(new Event('change'));
  }, [...new Uint8Array(await source.xlsx.writeBuffer())]);
  await page.locator('#file[data-fixture-reading="true"]').waitFor({ state: 'attached' });
  assert.equal(await page.locator('#document-name').inputValue(), 'Dynamic arrays');
  await page.locator('#download').click();
  await page.locator('dialog[open] #save-xlsx').waitFor();
  await page.evaluate(() => document.dispatchEvent(new Event('release-workbook-fixture')));
  await waitForCell(page, 0, 0, 'Replacement contents', 'Replacement-workbook');
  await page.locator('dialog[open] #save-xlsx').waitFor({ state: 'hidden', timeout: 4_000 });

  await page.locator('#download').click();
  const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#save-xlsx').click()]);
  assert.equal(download.suggestedFilename(), 'Replacement-workbook.xlsx');
  const parts = [];
  for await (const chunk of await download.createReadStream()) parts.push(chunk);
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(Buffer.concat(parts));
  assert.deepEqual(result.worksheets.map(sheet => sheet.name), ['Replacement']);
  assert.equal(result.getWorksheet('Replacement').getCell('A1').value, 'Replacement contents');
}

async function testBrowser(browser, url, endpoint, source, arraySource, projectBytes) {
  const formulaPage = await openSpreadsheet(browser, url);
  await waitForCell(formulaPage, 7, 4, 144300);
  await formulaPage.locator('#file').setInputFiles({ name: 'Dynamic arrays.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: arraySource });
  await waitForCell(formulaPage, 0, 3, 90, 'Dynamic arrays');
  await waitForCell(formulaPage, 0, 5, 1, 'Dynamic arrays');
  await waitForCell(formulaPage, 1, 5, 1, 'Dynamic arrays');
  await waitForCell(formulaPage, 0, 7, 3, 'Dynamic arrays');
  await waitForCell(formulaPage, 1, 7, 3, 'Dynamic arrays');
  await waitForCell(formulaPage, 2, 7, 'missing', 'Dynamic arrays');
  await waitForCell(formulaPage, 0, 18, 11, 'Dynamic arrays');
  await waitForCell(formulaPage, 1, 18, 'パン', 'Dynamic arrays');
  await formulaPage.waitForFunction(() => document.querySelector('#document-name').value === 'Dynamic arrays');
  await testDownloadDuringOpen(formulaPage);
  await formulaPage.close();

  const pivotPage = await openSpreadsheet(browser, url);
  await testPivotFilter(pivotPage);
  await testPivotSourceErrors(pivotPage);
  await testLinkedPivotReport(pivotPage);
  await pivotPage.close();

  const queryPage = await openSpreadsheet(browser, url);
  await testLocalQuery(queryPage);
  await testWebQuery(queryPage, endpoint);
  await testQueryDates(queryPage);
  await testQueryReshape(queryPage);
  await queryPage.close();

  const encryptedPage = await openSpreadsheet(browser, url);
  await testEncryptedDownload(encryptedPage);
  await encryptedPage.close();

  const page = await openSpreadsheet(browser, url);
  await page.locator('#file').setInputFiles({ name: 'VBA workbook.xlsm', mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12', buffer: source });
  await page.waitForFunction(() => document.querySelector('#document-name').value === 'VBA workbook');
  await page.locator('#macros').click();
  await page.locator('#macro-project').click();
  assert.equal(await page.locator('#embedded-procedure').inputValue(), 'update');
  await page.locator('#embedded-run').click();
  await waitForCell(page, 1, 1, 'Café', 'VBA workbook');

  await page.locator('#download').click();
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    page.locator('#save-xlsm').click(),
  ]);
  const chunks = [];
  for await (const chunk of await download.createReadStream()) chunks.push(chunk);
  const exported = await JSZip.loadAsync(Buffer.concat(chunks));
  assert.deepEqual(await exported.file('xl/vbaProject.bin').async('nodebuffer'), projectBytes);
  const names = Object.keys(exported.files);
  const sheet = exported.file(names.find(name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name)));
  assert.ok(sheet, 'The exported workbook contains a worksheet');
  const strings = exported.file('xl/sharedStrings.xml') ?? sheet;
  assert.match(await strings.async('string'), /Café/);
}

const browsers = { chromium, firefox, webkit };
const requested = process.argv.slice(2);
const selected = requested.length ? requested : Object.keys(browsers);
for (const name of selected) {
  if (!Object.hasOwn(browsers, name)) throw new Error(`Unknown browser ${name}.`);
}

const projectBytes = vbaFixture();
const [source, arraySource] = await Promise.all([macroWorkbook(projectBytes), arrayWorkbook()]);
const server = await preview({ preview: { port: 0, host: '127.0.0.1' } });
const queryWeb = createServer((request, response) => {
  const url = new URL(request.url, 'http://127.0.0.1');
  const name = url.searchParams.get('name');
  response.setHeader('Access-Control-Allow-Origin', '*');
  if (request.method !== 'GET' || url.pathname !== '/api/inventory' || name !== 'Lilac & Fern') {
    response.writeHead(404).end();
    return;
  }
  response.writeHead(200, { 'Content-Type': 'application/json' });
  response.end(JSON.stringify({ items: [{ Product: name, Quantity: 31 }] }));
});
try {
  await new Promise((resolve, reject) => {
    queryWeb.once('error', reject);
    queryWeb.listen(0, '127.0.0.1', resolve);
  });
  const endpoint = `http://127.0.0.1:${queryWeb.address().port}`;
  const url = `http://127.0.0.1:${server.httpServer.address().port}/`;
  for (const name of selected) {
    const browser = await browsers[name].launch();
    try {
      await testBrowser(browser, url, endpoint, source, arraySource, projectBytes);
      console.log(`${name} ${browser.version()} passed formulas, spill references, autosave, workbook-switch downloads, PivotTable filters and value displays, Power Query file and web refresh, worksheet dates, and reshaping, XLSM import, embedded VBA, XLSM export, and encrypted Excel exchange.`);
    } finally {
      await browser.close();
    }
  }
} finally {
  queryWeb.closeAllConnections();
  if (queryWeb.listening) await new Promise(resolve => queryWeb.close(resolve));
  await new Promise((resolve, reject) => server.httpServer.close(error => error ? reject(error) : resolve()));
}
