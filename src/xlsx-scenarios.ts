import type { IWorkbookData } from '@univerjs/core';
import JSZip from 'jszip';
import {
  assignScenarioInputs, isScenario, maxScenarioInputs, parseCellRanges, parseScenarioValue, resolveScenario, scenarioCatalog, scenarioCatalogKey,
  scenarioKey, scenarioPositions, scenarioRangeReference, scenarioValueText, type Scenario, type ScenarioCatalog,
} from './what-if/scenarios';
import {
  cellReference, decodeXstring, isPartTag, parseRange, patchTag, readPart, relationships, relationType,
  scanXml, target, workbookPart, worksheetParts, xstring, type XmlTag,
} from './xlsx-package';

const isTrue = (text?: string) => text === '1' || text === 'true';
const unsigned = (text?: string) => /^\d+$/.test(text ?? '') && Number.isSafeInteger(Number(text)) ? Number(text) : undefined;

export async function readExcelScenarios(zip: JSZip, book: IWorkbookData, parts: { name: string; xml: string }[]): Promise<number> {
  if (!parts.length) return 0;
  let omitted = 0;
  const styles = await scenarioStyles(zip);
  const sheets = new Map(book.sheetOrder.map(id => [book.sheets[id].name, book.sheets[id]]));
  for (const { name, xml } of parts) {
    const sheet = sheets.get(name);
    if (!sheet) continue;
    const catalog: ScenarioCatalog = { scenarios: [] };
    const originalIds: (string | undefined)[] = [];
    const names = new Set<string>();
    const stack: string[] = [];
    let current: number | undefined;
    let shown: number | undefined;
    let pending: Scenario | undefined;
    let malformed = false;

    scanXml(xml, entry => {
      stack.push(isPartTag(entry) ? entry.tag.local : '');
      const attr = (key: string) => entry.tag.attributes[key]?.value;
      switch (stack.join('/')) {
        case 'worksheet/scenarios':
          current = unsigned(attr('current'));
          shown = unsigned(attr('show'));
          try {
            const ranges = parseCellRanges(attr('sqref') ?? '');
            if (ranges.length) catalog.resultRanges = ranges;
          } catch { /* Invalid summary references do not invalidate otherwise usable scenarios. */ }
          break;
        case 'worksheet/scenarios/scenario':
          pending = {
            id: crypto.randomUUID(),
            name: decodeXstring(attr('name') ?? ''),
            comment: attr('comment') === undefined ? undefined : decodeXstring(attr('comment')!),
            author: attr('user') === undefined ? undefined : decodeXstring(attr('user')!),
            locked: isTrue(attr('locked')), hidden: isTrue(attr('hidden')), inputs: [],
          };
          malformed = false;
          break;
        case 'worksheet/scenarios/scenario/inputCells': {
          if (!pending || malformed) break;
          const range = parseRange(attr('r'));
          const val = decodeXstring(attr('val') ?? '');
          if (!range || range.startRow !== range.endRow || range.startColumn !== range.endColumn || val.length > 255
            || pending.inputs.length >= maxScenarioInputs) {
            malformed = true;
            break;
          }
          const numberFormatId = unsigned(attr('numFmtId'));
          pending.inputs.push({
            row: range.startRow, column: range.startColumn, cellId: String(pending.inputs.length), value: parseScenarioValue(val),
            format: numberFormatId === undefined || numberFormatId < 164 ? numberFormatId : styles?.formats.get(numberFormatId),
            deleted: attr('deleted') === undefined ? undefined : isTrue(attr('deleted')),
          });
          break;
        }
      }
    }, () => {
      const close = stack.join('/');
      if (close === 'worksheet/scenarios/scenario' && pending) {
        const key = scenarioKey(pending.name);
        if (!malformed && isScenario(pending) && !names.has(key)) {
          sheet.rowCount = Math.max(sheet.rowCount ?? 0, ...pending.inputs.map(input => input.row + 1));
          sheet.columnCount = Math.max(sheet.columnCount ?? 0, ...pending.inputs.map(input => input.column + 1));
          const { inputs, markers } = assignScenarioInputs(sheet, pending.inputs);
          const matrix = sheet.cellData ??= {};
          for (const [r, row] of Object.entries(markers)) for (const [c, marker] of Object.entries(row)) {
            const cell = ((matrix[+r] ??= {})[+c] ??= {});
            cell.custom = marker.custom;
          }
          pending.inputs = pending.inputs.map((input, i) => ({ ...input, cellId: inputs[i].cellId }));
          catalog.scenarios.push(pending);
          originalIds.push(pending.id);
          names.add(key);
        } else {
          originalIds.push(undefined);
          omitted++;
        }
        pending = undefined;
      }
      stack.pop();
    });
    if (!catalog.scenarios.length) continue;
    catalog.currentId = current === undefined ? undefined : originalIds[current];
    catalog.shownId = shown === undefined ? undefined : originalIds[shown];
    sheet.custom = { ...sheet.custom, [scenarioCatalogKey]: catalog };
  }
  return omitted;
}

async function scenarioStyles(zip: JSZip) {
  const relation = (await relationships(zip, workbookPart)).find(item => relationType(item, 'styles'));
  if (!relation) return undefined;
  const path = target(workbookPart, relation);
  const xml = await readPart(zip, path);
  const formats = new Map<number, string>();
  let root: XmlTag | undefined;
  let container: XmlTag | undefined;
  let containerClose = -1;
  scanXml(xml, entry => {
    if (!isPartTag(entry)) return;
    if (entry.depth === 0 && entry.tag.local === 'styleSheet') root = entry;
    if (entry.depth === 1 && entry.tag.local === 'numFmts') container = entry;
    if (entry.depth === 2 && entry.tag.local === 'numFmt') {
      const id = unsigned(entry.tag.attributes.numFmtId?.value);
      const code = entry.tag.attributes.formatCode?.value;
      if (id !== undefined && code !== undefined) formats.set(id, decodeXstring(code));
    }
  }, (entry, end) => {
    if (entry === container) containerClose = entry.tag.isSelfClosing ? end : xml.lastIndexOf('</', end - 1);
  });
  if (!root) throw new Error('Excel styles are invalid.');
  return { path, xml, formats, root, container, containerClose };
}

async function writeScenarioFormats(zip: JSZip, codes: Set<string>) {
  const ids = new Map<string, number>();
  if (!codes.size) return ids;
  const styles = await scenarioStyles(zip);
  if (!styles) throw new Error('The Excel styles part is missing.');
  const { path, xml, formats, root, container, containerClose } = styles;
  for (const [id, code] of formats) ids.set(code, id);
  let added = '';
  let count = 0;
  let id = 164;
  for (const code of codes) {
    if (ids.has(code)) continue;
    while (formats.has(id)) id++;
    ids.set(code, id);
    added += `<numFmt numFmtId="${id++}" formatCode="${xstring(code)}"/>`;
    count++;
  }
  if (!added) return ids;
  const total = formats.size + count;
  const block = `<numFmts count="${total}">${added}</numFmts>`;
  if (!container) {
    zip.file(path, xml.slice(0, root.end) + block + xml.slice(root.end));
  } else if (container.tag.isSelfClosing) {
    zip.file(path, xml.slice(0, container.start) + block + xml.slice(container.end));
  } else {
    const expanded = xml.slice(0, containerClose) + added + xml.slice(containerClose);
    zip.file(path, patchTag(expanded, container, 'count', String(total)));
  }
  return ids;
}

export async function writeExcelScenarios(bytes: ArrayBuffer, book: IWorkbookData): Promise<ArrayBuffer> {
  const catalogs = book.sheetOrder.map(id => ({ sheet: book.sheets[id], catalog: scenarioCatalog(book.sheets[id]) }))
    .filter(({ catalog }) => catalog.scenarios.length);
  if (!catalogs.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const codes = new Set<string>();
  for (const { catalog } of catalogs) {
    for (const scenario of catalog.scenarios) {
      for (const { format } of scenario.inputs) if (typeof format === 'string') codes.add(format);
    }
  }
  const formats = await writeScenarioFormats(zip, codes);
  const bySheet = new Map<string, string>();
  for (const { sheet, catalog } of catalogs) {
    const { scenarios, currentId, shownId, resultRanges } = catalog;
    const index = (id?: string) => id ? scenarios.findIndex(scenario => scenario.id === id) : -1;
    const current = index(currentId);
    const shown = index(shownId);
    const results = resultRanges?.length ? ` sqref="${resultRanges.map(scenarioRangeReference).join(' ')}"` : '';
    const positions = scenarioPositions(sheet);
    const entries = scenarios.map(scenario => {
      const cells = resolveScenario(scenario, positions).map(input => {
        const value = scenarioValueText(input.value);
        if (value.length > 255) throw new Error(`An input for "${scenario.name}" is too long for Excel.`);
        const formatId = typeof input.format === 'string' ? formats.get(input.format) : input.format;
        const numFmt = formatId === undefined ? '' : ` numFmtId="${formatId}"`;
        const deleted = input.deleted === undefined ? '' : ` deleted="${input.deleted ? 1 : 0}"`;
        return `<inputCells r="${cellReference(input.row, input.column)}" val="${xstring(value)}"${numFmt}${deleted}/>`;
      }).join('');
      const flags = (scenario.locked ? ' locked="1"' : '') + (scenario.hidden ? ' hidden="1"' : '');
      const comment = scenario.comment === undefined ? '' : ` comment="${xstring(scenario.comment)}"`;
      return `<scenario name="${xstring(scenario.name)}" count="${scenario.inputs.length}" user="${xstring(scenario.author ?? 'Clearcell')}"${flags}${comment}>${cells}</scenario>`;
    }).join('');
    bySheet.set(sheet.name ?? 'Sheet', `<scenarios${current >= 0 ? ` current="${current}"` : ''}${shown >= 0 ? ` show="${shown}"` : ''}${results}>${entries}</scenarios>`);
  }
  for (const { name, path } of await worksheetParts(zip)) {
    const scenarios = bySheet.get(name);
    if (!scenarios) continue;
    const xml = await readPart(zip, path);
    const previous = new Set(['sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges']);
    let insertion = -1;
    scanXml(xml, () => {}, (entry, end) => {
      if (isPartTag(entry) && entry.depth === 1 && previous.has(entry.tag.local)) insertion = end;
    });
    if (insertion < 0) throw new Error(`Excel scenarios could not be exported on "${name}".`);
    zip.file(path, xml.slice(0, insertion) + scenarios + xml.slice(insertion));
    bySheet.delete(name);
  }
  if (bySheet.size) throw new Error('Some scenario worksheets could not be exported.');
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
