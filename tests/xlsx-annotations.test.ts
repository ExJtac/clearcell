import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportXlsx, importXlsx } from '../src/exchange';
import { cellText } from '../src/model';
import { cellNote, noteKey } from '../src/xlsx-notes';

it('preserves Excel cell notes and author names, including notes on an empty cell', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Review');
  sheet.getCell('A1').value = 42;
  sheet.getCell('A1').note = { texts: [{ text: 'First line\n' }, { text: 'Second line', font: { bold: true } }] };
  sheet.getCell('C5').note = 'A note on an empty cell';
  const original = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const part = 'xl/comments1.xml';
  const xml = await original.file(part)!.async('string');
  original.file('xl/comments/comment1.xml', xml.replace(/<author>[^<]*<\/author>/, '<author>Anna &amp; Priya</author>'));
  const relsPart = 'xl/worksheets/_rels/sheet1.xml.rels';
  const rels = await original.file(relsPart)!.async('string');
  original.file(relsPart, rels.replace('../comments1.xml', '/xl/comments/comment1.xml'));

  const loaded = await importXlsx(await original.generateAsync({ type: 'arraybuffer' }), 'review.xlsx');
  if (!loaded.ok) throw new Error(loaded.error);
  const { workbook } = loaded.value;
  const data = workbook.sheets[workbook.sheetOrder[0]].cellData!;
  expect(cellNote(data[0][0])).toEqual({ text: 'First line\nSecond line', author: 'Anna & Priya' });
  expect(cellNote(data[4][2])?.text).toBe('A note on an empty cell');
  data[4][2]!.custom![noteKey] = { text: 'Edited empty note', author: 'Priya' };
  const exported = await exportXlsx(workbook);
  const copy = await importXlsx(exported, 'review-edited.xlsx');
  if (!copy.ok) throw new Error(copy.error);
  const result = copy.value.workbook.sheets[copy.value.workbook.sheetOrder[0]].cellData!;
  expect(result[0][0]?.v).toBe(42);
  expect(cellNote(result[0][0])).toEqual({ text: 'First line\nSecond line', author: 'Anna & Priya' });
  expect(cellNote(result[4][2])).toEqual({ text: 'Edited empty note', author: 'Priya' });
});

it('maps web hyperlinks and sheet locations to editable links and writes standard OOXML targets', async () => {
  const excel = new ExcelJS.Workbook();
  const sheet = excel.addWorksheet('Start');
  excel.addWorksheet("Manager's figures").getCell('B3').value = 123;
  sheet.getCell('A1').value = { text: 'Documentation', hyperlink: 'https://example.com/guide?first=1&second=2', tooltip: 'Open the guide' };
  sheet.getCell('A2').value = 'Go to figures';
  const original = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
  const part = 'xl/worksheets/sheet1.xml';
  const xml = await original.file(part)!.async('string');
  original.file(part, xml.replace('</hyperlinks>', '<hyperlink ref="A2" location="&apos;Manager&apos;&apos;s figures&apos;!$B$3" tooltip="Local jump"/></hyperlinks>'));

  const imported = await importXlsx(await original.generateAsync({ type: 'arraybuffer' }), 'links.xlsx');
  if (!imported.ok) throw new Error(imported.error);
  const { workbook } = imported.value;
  const [start, target] = workbook.sheetOrder;
  const data = workbook.sheets[start].cellData!;
  expect(cellText(data[0][0])).toBe('Documentation');
  expect(data[0][0]?.p?.body?.customRanges?.[0]?.properties)
    .toMatchObject({ url: 'https://example.com/guide?first=1&second=2', tooltip: 'Open the guide' });
  expect(cellText(data[1][0])).toBe('Go to figures');
  expect(data[1][0]?.p?.body?.customRanges?.[0]?.properties)
    .toMatchObject({ url: `#gid=${target}&range=B3`, tooltip: 'Local jump' });

  workbook.sheets[target].name = 'Updated figures';
  const bytes = await exportXlsx(workbook);
  const archive = await JSZip.loadAsync(bytes);
  const saved = await archive.file(part)!.async('string');
  expect(saved).toContain('location="&apos;Updated figures&apos;!B3"');
  const rels = await archive.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string');
  expect(rels).toContain('Target="https://example.com/guide?first=1&amp;second=2" TargetMode="External"');
  const reopened = await importXlsx(bytes, 'links-export.xlsx');
  if (!reopened.ok) throw new Error(reopened.error);
  const copy = reopened.value.workbook;
  expect(copy.sheets[copy.sheetOrder[0]].cellData?.[1]?.[0]?.p?.body?.customRanges?.[0]?.properties?.url)
    .toBe(`#gid=${copy.sheetOrder[1]}&range=B3`);
});
