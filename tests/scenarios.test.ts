import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { blankWorkbook, parseDocument } from '../src/model';
import { tableInputMarker, tableMarker } from '../src/what-if/tables';
import { analyzeWorkbook } from '../src/what-if/analysis';
import { resolveScenario, scenarioCatalog, scenarioCatalogKey, scenarioPositions } from '../src/what-if/scenarios';

it('restores original inputs between scenarios with different changing cells and recalculates real formula results', async () => {
  const workbook = blankWorkbook();
  const [sheetId] = workbook.sheetOrder;
  workbook.sheets[sheetId].cellData = {
    0: { 0: { v: 3 }, 1: { v: 5 }, 2: { f: '=A1*B1' }, 3: { v: 'Original' }, 4: { f: '=IF(D1=TRUE,999,LEN(D1))' } },
  };
  const before = structuredClone(workbook);
  const cell = (column: number) => ({ sheetId, row: 0, column });
  const summary = await analyzeWorkbook(workbook, {
    kind: 'scenario-summary',
    scenarios: [
      [{ cell: cell(0), value: 4 }, { cell: cell(3), value: true }],
      [{ cell: cell(1), value: 6 }],
      [{ cell: cell(3), value: null }],
    ],
    results: [cell(2), cell(4)],
  });
  expect(summary).toEqual({
    kind: 'scenario-summary', changing: [cell(0), cell(3), cell(1)],
    inputs: [[3, 'Original', 5], [4, true, 5], [3, 'Original', 6], [3, null, 5]],
    results: [[15, 8], [20, 999], [18, 8], [15, 0]],
  });
  expect(workbook).toEqual(before);
});

it('round-trips native sheet scenarios, including metadata, typed inputs and a far blank cell', async () => {
  const excel = new ExcelJS.Workbook();
  excel.addWorksheet('Model').getCell('A1').value = 10;
  excel.addWorksheet('Other').getCell('B2').value = 20;
  excel.addWorksheet('Empty');
  const initial = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const styles = 'xl/styles.xml';
  const styleXml = await initial.file(styles)!.async('string');
  initial.file(styles, styleXml.replace('<fonts ', '<numFmts count="1"><numFmt numFmtId="164" formatCode="[Blue]0.0000"/></numFmts><fonts '));
  const sheetPart = 'xl/worksheets/sheet1.xml';
  const xml = await initial.file(sheetPart)!.async('string');
  initial.file(sheetPart, xml.replace('</sheetData>', `</sheetData><scenarios current="1" show="0" sqref="D5:F5 G5">
    <scenario name="Case &amp; A" locked="1" count="3" user="Analyst" comment="Before_x000a_After">
      <inputCells r="A1" val="30" numFmtId="37"/>
      <inputCells r="B2" val="'002" numFmtId="164"/>
      <inputCells r="XFD4010" val=""/>
    </scenario>
    <scenario name="Case B" hidden="1" count="1" user="Analyst">
      <inputCells r="A1" val="TRUE" deleted="1"/>
    </scenario>
    <scenario name="Broken" count="1" user="Analyst"><inputCells r="A1:B2" val="20"/></scenario>
  </scenarios>`));
  const imported = await importXlsx(await initial.generateAsync({ type: 'arraybuffer' }), 'scenarios.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const book = imported.value.workbook;
  const id = book.sheetOrder[0];
  expect(book.sheetOrder.map(sheetId => book.sheets[sheetId].name)).toEqual(['Model', 'Other', 'Empty']);
  const target = book.sheets[id];
  const catalog = scenarioCatalog(target);
  const [first, second] = catalog.scenarios;
  expect(catalog).toMatchObject({ currentId: second.id, shownId: first.id, resultRanges: [{ startColumn: 3, endColumn: 5 }, { startColumn: 6, endColumn: 6 }] });
  expect(first).toMatchObject({ name: 'Case & A', locked: true, author: 'Analyst', comment: 'Before\nAfter', inputs: [
    { value: 30, format: 37 }, { value: '002', format: '[Blue]0.0000' }, { value: null, column: 16383, row: 4009 },
  ] });
  expect(second).toMatchObject({ name: 'Case B', hidden: true, inputs: [{ value: true, deleted: true }] });
  expect(first.inputs[0].cellId).toBe(second.inputs[0].cellId);
  expect(target.cellData?.[0][0]?.v).toBe(10);
  expect(imported.value.warnings).toContain('1 scenario(s) with unsupported input references or properties were omitted.');
  expect(parseDocument(JSON.stringify(imported.value))).toEqual(imported);
  expect(scenarioCatalog(book.sheets[book.sheetOrder[1]]).scenarios).toEqual([]);

  const output = await exportXlsx(book);
  const zip = await JSZip.loadAsync(output);
  const part = await zip.file(sheetPart)!.async('string');
  expect(part).toContain('</sheetData><scenarios current="1" show="0" sqref="D5:F5 G5">');
  expect(part).toContain('<inputCells r="A1" val="30" numFmtId="37"/>');
  expect(part).toContain('<inputCells r="B2" val="&apos;002" numFmtId="164"/>');
  expect(part).toContain('<inputCells r="A1" val="TRUE" deleted="1"/>');
  expect(await zip.file(styles)!.async('string')).toContain('<numFmt numFmtId="164" formatCode="[Blue]0.0000"/>');
  const reopened = await importXlsx(output, 'scenarios.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const sheet = reopened.value.workbook.sheets[reopened.value.workbook.sheetOrder[0]];
  const again = scenarioCatalog(sheet);
  expect(resolveScenario(again.scenarios[0], scenarioPositions(sheet)).map(input => input.value)).toEqual([30, '002', null]);
  expect(again.shownId).toBe(again.scenarios[0].id);

  const invalid = structuredClone(reopened.value);
  invalid.workbook.sheets[invalid.workbook.sheetOrder[0]].custom![scenarioCatalogKey].scenarios[0].inputs[0].value = { bad: true };
  expect(parseDocument(JSON.stringify(invalid))).toMatchObject({ ok: false });
});


it('recalculates a scenario result that depends on a live what-if table', async () => {
  const workbook = blankWorkbook();
  const [sheetId] = workbook.sheetOrder;
  const cell = (row: number, column: number) => ({ sheetId, row, column });
  const input = cell(0, 0);
  const table = {
    id: 'test-table',
    request: { kind: 'data-table' as const, sheetId, columnInput: input,
      range: { startRow: 1, startColumn: 0, endRow: 2, endColumn: 1 } },
  };
  workbook.sheets[sheetId].cellData = {
    0: { 0: { v: 3, custom: tableInputMarker(table, undefined, input) }, 1: { v: 6 }, 2: { f: '=B3+1' } },
    1: { 1: { f: '=A1*B1' } },
    2: { 0: { v: 10 }, 1: { v: 0, custom: tableMarker(table, undefined, 2, 1) } },
  };
  const summary = await analyzeWorkbook(workbook, {
    kind: 'scenario-summary', scenarios: [[{ cell: cell(0, 1), value: 8 }]], results: [cell(0, 2)],
  });
  expect(summary).toMatchObject({ results: [[61], [81]] });
  expect(workbook.sheets[sheetId].cellData?.[2][1]?.v).toBe(0);
});
