import { CellValueType, numfmt, DataValidationErrorStyle, DataValidationImeMode, DataValidationOperator, DataValidationRenderMode, DataValidationType, RANGE_TYPE, type IRange, type ISheetDataValidationRule, type IWorkbookData } from '@univerjs/core';
import { deserializeListOptions, serializeListOptions } from '@univerjs/sheets';
import JSZip from 'jszip';
import { addRootChildren, cellReference, decodeXstring, isPartTag, maxColumns, maxRows, parseRange, readPart, reference, scanXml, worksheetParts, xmlText, xstring, type XmlTag } from './xlsx-package';

const resourceName = 'SHEET_DATA_VALIDATION_PLUGIN';
const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const xm = 'http://schemas.microsoft.com/office/excel/2006/main';
const x12ac = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
const validationExtension = '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}';
const { ANY, NONE, LIST, CUSTOM, WHOLE, DECIMAL, DATE, TIME, TEXT_LENGTH } = DataValidationType;
const excelTypes = new Set<string>([NONE, LIST, CUSTOM, WHOLE, DECIMAL, DATE, TIME, TEXT_LENGTH]);
const operators = new Set<string>(Object.values(DataValidationOperator));
const errorStyles = { stop: DataValidationErrorStyle.STOP, warning: DataValidationErrorStyle.WARNING, information: DataValidationErrorStyle.INFO };
const imeModes = {
  disabled: DataValidationImeMode.DISABLED, fullAlpha: DataValidationImeMode.FULL_ALPHA, fullHangul: DataValidationImeMode.FULL_HANGUL,
  fullKatakana: DataValidationImeMode.FULL_KATAKANA, halfAlpha: DataValidationImeMode.HALF_ALPHA, halfHangul: DataValidationImeMode.HALF_HANGUL,
  halfKatakana: DataValidationImeMode.HALF_KATAKANA, hiragana: DataValidationImeMode.HIRAGANA, noControl: DataValidationImeMode.NO_CONTROL,
  off: DataValidationImeMode.OFF, on: DataValidationImeMode.ON,
};
const messageFields = ['promptTitle', 'prompt', 'errorTitle', 'error'] as const;
const numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const between = (operator: string | undefined) => operator === DataValidationOperator.BETWEEN || operator === DataValidationOperator.NOT_BETWEEN;
type Rules = Record<string, ISheetDataValidationRule[]>;
type ExcelRule = { attributes: Record<string, string>; formula1?: string; formula2?: string; sqref?: string; list?: string };

function validationRange(token: string): IRange | undefined {
  const range = parseRange(token);
  if (!range) return undefined;
  const allRows = range.startRow === 0 && range.endRow === maxRows - 1;
  const allColumns = range.startColumn === 0 && range.endColumn === maxColumns - 1;
  if (allRows || allColumns) range.rangeType = allRows && allColumns ? RANGE_TYPE.ALL : allRows ? RANGE_TYPE.COLUMN : RANGE_TYPE.ROW;
  return range;
}

function editorFormula(formula: string | undefined, type: string) {
  const content = formula?.trim();
  if (!content) return undefined;
  if (type === LIST && content.startsWith('"') && content.endsWith('"')) {
    return serializeListOptions(content.slice(1, -1).replace(/""/g, '"').split(','));
  }
  if (type !== LIST && type !== CUSTOM && numeric.test(content)) return content;
  return content.startsWith('=') ? content : `=${content}`;
}

function editorRule({ attributes, sqref, formula1, formula2, list }: ExcelRule): ISheetDataValidationRule | undefined {
  const type = attributes.type ?? NONE;
  const operator = attributes.operator ?? DataValidationOperator.BETWEEN;
  const usesOperator = type !== NONE && type !== LIST && type !== CUSTOM;
  if (!excelTypes.has(type) || (usesOperator && !operators.has(operator))) return undefined;
  const ranges = sqref?.trim().split(/\s+/).map(validationRange);
  if (!ranges?.length || ranges.some(range => !range)) return undefined;
  const flag = (name: string) => attributes[name] === '1' || attributes[name] === 'true';
  const first = type === LIST && list !== undefined ? editorFormula(list, type) ?? editorFormula(formula1, type) : editorFormula(formula1, type);
  const second = usesOperator && between(operator) ? editorFormula(formula2, type) : undefined;
  if ((type !== NONE && !first) || (usesOperator && between(operator) && !second)) return undefined;
  const mode = Object.hasOwn(imeModes, attributes.imeMode) ? imeModes[attributes.imeMode as keyof typeof imeModes] : undefined;
  return {
    uid: crypto.randomUUID(), type: type === NONE ? ANY : type, ranges: ranges as IRange[],
    ...(usesOperator ? { operator: operator as DataValidationOperator } : {}),
    ...(first && type !== NONE ? { formula1: first } : {}), ...(second ? { formula2: second } : {}),
    allowBlank: flag('allowBlank'), showInputMessage: flag('showInputMessage'), showErrorMessage: flag('showErrorMessage'),
    errorStyle: Object.hasOwn(errorStyles, attributes.errorStyle) ? errorStyles[attributes.errorStyle as keyof typeof errorStyles] : DataValidationErrorStyle.STOP,
    ...(mode === undefined ? {} : { imeMode: mode }),
    ...(type === LIST ? { showDropDown: !flag('showDropDown'), renderMode: flag('showDropDown') ? DataValidationRenderMode.TEXT : DataValidationRenderMode.ARROW } : {}),
    ...Object.fromEntries(messageFields.flatMap(field => attributes[field] === undefined ? [] : [[field, decodeXstring(attributes[field])]])),
  };
}

/** Remove standard rules before ExcelJS can expand large ranges into individual cells. */
export function extractExcelValidation(xml: string) {
  const rules: ISheetDataValidationRule[] = [];
  let omitted = 0;
  if (!/<(?:[\w.-]+:)?dataValidations[\s/>]/.test(xml)) return { xml, rules, omitted };
  const removals: { start: number; end: number }[] = [];
  let container: XmlTag | undefined;
  let pending: { entry: XmlTag; rule: ExcelRule } | undefined;
  let field: { entry: XmlTag; key: 'formula1' | 'formula2' | 'sqref' | 'list'; text: string } | undefined;
  scanXml(xml, entry => {
    const { tag, depth } = entry;
    if (tag.local === 'dataValidations' && (depth === 1 && isPartTag(entry) || depth === 3 && tag.uri === x14)) {
      container = entry;
    } else if (container && depth === container.depth + 1 && tag.local === 'dataValidation' && tag.uri === container.tag.uri) {
      const attributes = Object.fromEntries(Object.values(tag.attributes).filter(attr => !attr.uri).map(attr => [attr.local, attr.value]));
      pending = { entry, rule: { attributes, sqref: attributes.sqref } };
    } else if (pending && depth === pending.entry.depth + 1) {
      const { local, uri } = tag;
      if (uri === pending.entry.tag.uri && (local === 'formula1' || local === 'formula2') ||
        uri === xm && local === 'sqref' || uri === x12ac && local === 'list') {
        field = { entry, key: local, text: '' };
      }
    }
  }, (entry, end) => {
    if (field?.entry === entry && pending) {
      pending.rule[field.key] = field.key === 'list' ? decodeXstring(field.text) : field.text;
      field = undefined;
    }
    if (pending?.entry === entry) {
      const rule = editorRule(pending.rule);
      if (rule) rules.push(rule);
      else omitted++;
      pending = undefined;
    }
    if (container === entry) {
      if (entry.depth === 1) removals.push({ start: entry.start, end });
      container = undefined;
    }
  }, (entry, content) => {
    if (field && (entry === field.entry || entry.depth === field.entry.depth + 1 && entry.tag.local === 'f' && entry.tag.uri === xm)) field.text += content;
  });
  for (const { start, end } of removals.reverse()) xml = xml.slice(0, start) + xml.slice(end);
  return { xml, rules, omitted };
}

export function loadExcelValidation(book: IWorkbookData, byName: Map<string, ISheetDataValidationRule[]>) {
  const rules: Rules = {};
  for (const id of book.sheetOrder) {
    const entries = byName.get(book.sheets[id].name ?? 'Sheet');
    if (entries?.length) rules[id] = entries;
  }
  if (Object.keys(rules).length) (book.resources ??= []).push({ name: resourceName, data: JSON.stringify(rules) });
}

function validationRules(book: IWorkbookData): Rules {
  const resource = book.resources?.find(item => item.name === resourceName);
  return resource ? JSON.parse(resource.data) as Rules : {};
}

/** Materialize literal list options which Excel cannot represent in its inline CSV formula. */
export function prepareExcelValidation(book: IWorkbookData): IWorkbookData {
  const rules = validationRules(book);
  const usedNames = new Set(Object.values(book.sheets).map(sheet => (sheet.name ?? 'Sheet').toUpperCase()));
  let name = 'Validation lists';
  for (let i = 2; usedNames.has(name.toUpperCase()); i++) name = `Validation lists ${i}`;
  const sheets = { ...book.sheets };
  const sheetOrder = [...book.sheetOrder];
  const listRanges = new Map<string, string>();
  let listSheet: IWorkbookData['sheets'][string] | undefined;
  let column = 0;
  for (const entries of Object.values(rules)) {
    for (const rule of entries) {
      if (rule.type !== LIST || !rule.formula1 || rule.formula1.startsWith('=')) continue;
      const items = deserializeListOptions(rule.formula1);
      const inline = items.join(',');
      if (inline.length <= 255 && items.every(item => !/[,"\r\n]/.test(item))) continue;
      const key = JSON.stringify(items);
      const existing = listRanges.get(key);
      if (existing) {
        rule.formula1 = existing;
        continue;
      }
      if (items.length > maxRows) throw new Error('A validation list exceeds the Excel worksheet row limit.');
      if (!listSheet || column === maxColumns) {
        const id = crypto.randomUUID();
        listSheet = { id, name, hidden: 2, cellData: {}, rowCount: items.length, columnCount: 0 };
        sheets[id] = listSheet;
        sheetOrder.push(id);
        usedNames.add(name.toUpperCase());
        for (let i = 2; usedNames.has(name.toUpperCase()); i++) name = `Validation lists ${i}`;
        column = 0;
      }
      listSheet.rowCount = Math.max(listSheet.rowCount ?? 0, items.length);
      listSheet.columnCount = column + 1;
      items.forEach((value, index) => { (listSheet!.cellData![index] ??= {})[column] = { v: value, t: CellValueType.STRING }; });
      const col = cellReference(0, column).slice(0, -1);
      const formula = `='${listSheet.name}'!$${col}$1:$${col}$${items.length}`;
      listRanges.set(key, formula);
      rule.formula1 = formula;
      column++;
    }
  }
  if (!listSheet) return book;
  return { ...book, sheets, sheetOrder, resources: book.resources?.map(item => item.name === resourceName ? { ...item, data: JSON.stringify(rules) } : item) };
}

function excelRange(range: IRange) {
  const cols = range.rangeType === RANGE_TYPE.COLUMN || range.rangeType === RANGE_TYPE.ALL;
  const rows = range.rangeType === RANGE_TYPE.ROW || range.rangeType === RANGE_TYPE.ALL;
  const startRow = cols ? 0 : range.startRow;
  const endRow = cols ? maxRows - 1 : range.endRow;
  const startColumn = rows ? 0 : range.startColumn;
  const endColumn = rows ? maxColumns - 1 : range.endColumn;
  if (![startRow, endRow, startColumn, endColumn].every(Number.isInteger)
    || startRow < 0 || startColumn < 0 || endRow < startRow || endColumn < startColumn
    || endRow >= maxRows || endColumn >= maxColumns) {
    throw new Error('A data validation rule uses a range outside Excel’s worksheet limits.');
  }
  const addresses = reference({ startRow, endRow, startColumn, endColumn }).split(':');
  return addresses[0] === addresses[1] ? addresses[0] : addresses.join(':');
}

function excelFormula(value: string | undefined, type: string, dateSystem: IWorkbookData['dateSystem']) {
  if (!value) return undefined;
  if (value.startsWith('=')) return value.slice(1);
  if (type === LIST) return `"${deserializeListOptions(value).join(',')}"`;
  if (type === DATE && !numeric.test(value)) {
    const parsed = numfmt.parseDate(value, { dateSystem })?.v;
    if (parsed === undefined) throw new Error('A date validation rule has an invalid date criterion.');
    return String(parsed);
  }
  return value;
}

function serializeRule(rule: ISheetDataValidationRule, dateSystem: IWorkbookData['dateSystem']) {
  const type = rule.type === ANY ? NONE : rule.type;
  if (!excelTypes.has(type) || !rule.ranges.length) return undefined;
  const usesOperator = type !== NONE && type !== LIST && type !== CUSTOM;
  const operator = usesOperator ? rule.operator ?? DataValidationOperator.GREATER_THAN_OR_EQUAL : undefined;
  const f1 = type === NONE ? undefined : usesOperator && !rule.operator
    ? type === WHOLE || type === DECIMAL ? '-9.99999999999999E+307' : '0'
    : excelFormula(rule.formula1, type, dateSystem);
  const f2 = between(operator) ? excelFormula(rule.formula2, type, dateSystem) : undefined;
  const sqref = rule.ranges.map(excelRange).join(' ');
  if ((type !== NONE && !f1) || (between(operator) && !f2)) {
    throw new Error(`Complete the validation criteria for ${sqref} before exporting to Excel.`);
  }
  // Double-quoted text in a formula (including a literal list) is distinct from a sheet reference.
  const extended = [f1, f2].some(formula => formula?.replace(/"(?:[^"]|"")*"/g, '').includes('!'));
  const attributes: Record<string, string | undefined> = {
    type, operator, allowBlank: rule.allowBlank ? '1' : undefined,
    showDropDown: type === LIST && (rule.renderMode === DataValidationRenderMode.TEXT || rule.renderMode === undefined && rule.showDropDown === false) ? '1' : undefined,
    showInputMessage: rule.showInputMessage ? '1' : undefined,
    showErrorMessage: rule.showErrorMessage || rule.showErrorMessage === undefined && rule.errorStyle === DataValidationErrorStyle.STOP ? '1' : undefined,
    errorStyle: Object.entries(errorStyles).find(([, style]) => style === (rule.errorStyle ?? DataValidationErrorStyle.WARNING))?.[0],
    imeMode: Object.entries(imeModes).find(([, mode]) => mode === rule.imeMode)?.[0],
    ...Object.fromEntries(messageFields.map(field => [field, rule[field]])),
    sqref: extended ? undefined : sqref,
  };
  const attrs = Object.entries(attributes).flatMap(([key, value]) => value === undefined ? [] : [` ${key}="${xstring(value)}"`]).join('');
  const makeFormula = (key: string, value: string | undefined) => value === undefined ? '' : extended
    ? `<x14:${key}><xm:f>${xmlText(value)}</xm:f></x14:${key}>`
    : `<${key}>${xmlText(value)}</${key}>`;
  const formulas = makeFormula('formula1', f1) + makeFormula('formula2', f2);
  return { extended, xml: extended
    ? `<x14:dataValidation${attrs}>${formulas}<xm:sqref>${sqref}</xm:sqref></x14:dataValidation>`
    : `<dataValidation${attrs}>${formulas}</dataValidation>` };
}

// OOXML worksheet children which may precede dataValidations. Insert before the first following child.
const preceding = new Set(['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
  'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting']);

function appendValidation(xml: string, legacy: string[], extended: string[]) {
  let ordinaryAt: number | undefined;
  let worksheetEnd: number | undefined;
  let extensionList: XmlTag | undefined;
  let extensionEnd: number | undefined;
  scanXml(xml, entry => {
    if (entry.depth !== 1 || !isPartTag(entry)) return;
    if (ordinaryAt === undefined && !preceding.has(entry.tag.local)) ordinaryAt = entry.start;
    if (entry.tag.local === 'extLst') extensionList = entry;
  }, (entry, end) => {
    if (entry.depth === 0 && entry.tag.local === 'worksheet') worksheetEnd = xml.lastIndexOf('</', end - 1);
    if (entry === extensionList && !entry.tag.isSelfClosing) extensionEnd = xml.lastIndexOf('</', end - 1);
  });
  if (extended.length) {
    const extension = `<ext uri="${validationExtension}" xmlns:x14="${x14}"><x14:dataValidations xmlns:xm="${xm}" count="${extended.length}">${extended.join('')}</x14:dataValidations></ext>`;
    if (extensionEnd !== undefined) xml = xml.slice(0, extensionEnd) + extension + xml.slice(extensionEnd);
    else if (extensionList) {
      xml = xml.slice(0, extensionList.start) + `<extLst>${extension}</extLst>` + xml.slice(extensionList.end);
    } else xml = addRootChildren(xml, 'worksheet', `<extLst>${extension}</extLst>`);
  }
  if (!legacy.length) return xml;
  const block = `<dataValidations count="${legacy.length}">${legacy.join('')}</dataValidations>`;
  const at = ordinaryAt ?? worksheetEnd;
  if (at === undefined) throw new Error('The worksheet is missing its closing element.');
  return xml.slice(0, at) + block + xml.slice(at);
}

export async function writeExcelValidation(bytes: ArrayBuffer, book: IWorkbookData) {
  const bySheet = validationRules(book);
  const byName = new Map(book.sheetOrder.flatMap(id => bySheet[id]?.length ? [[book.sheets[id].name ?? 'Sheet', bySheet[id]] as const] : []));
  if (!byName.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  let changed = false;
  for (const { name, path } of await worksheetParts(zip)) {
    const legacy: string[] = [];
    const extended: string[] = [];
    for (const rule of byName.get(name) ?? []) {
      const serialized = serializeRule(rule, book.dateSystem);
      if (serialized) (serialized.extended ? extended : legacy).push(serialized.xml);
    }
    if (!legacy.length && !extended.length) continue;
    zip.file(path, appendValidation(await readPart(zip, path), legacy, extended));
    changed = true;
  }
  return changed ? zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }) : bytes;
}
