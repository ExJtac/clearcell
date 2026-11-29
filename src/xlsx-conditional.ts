import { ColorKit, type IRange, type IStyleBase, type IWorkbookData } from '@univerjs/core';
import { CFNumberOperator, CFRuleType, CFSubRuleType, CFTextOperator, CFTimePeriodOperator, CFValueType, IIconSetType, SHEET_CONDITIONAL_FORMATTING_PLUGIN, iconMap, type IConditionFormattingRule, type IConditionalFormattingRuleConfig, type IValueConfig } from '@univerjs/preset-sheets-conditional-formatting';
import JSZip from 'jszip';
import { children, descendants, elements, sub, type XmlElement } from './xlsx-elements';
import { addRootChildren, cellReference, decodeXstring, isPartTag, parseSqref, readPart, relationships, relationType, scanXml, sqrefRange, spreadsheetNamespaces, target, workbookPart, worksheetParts, xmlText, xstring } from './xlsx-package';

const resourceName = SHEET_CONDITIONAL_FORMATTING_PLUGIN;
const x14Namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const xmNamespace = 'http://schemas.microsoft.com/office/excel/2006/main';
const extensionNamespaces = new Set([x14Namespace, xmNamespace]);
const drawingNamespaces = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const defaultTheme = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
const themeKeys = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const indexedColors = ('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '
  + '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF '
  + '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 '
  + '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333').split(' ');
const borders = ['none', 'thin', 'hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'thick'] as const;
const borderKeys = [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']] as const;
const valueTypes = new Set<string>(Object.values(CFValueType));
const numberOperators = new Set<string>(Object.values(CFNumberOperator));
const textTypes = new Set<string>(Object.values(CFTextOperator).filter(value => value !== 'equal' && value !== 'notEqual'));
const dateTypes = new Set<string>(Object.values(CFTimePeriodOperator));
const matchNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
type Rules = Record<string, IConditionFormattingRule[]>;
type ColorResolver = (node: XmlElement | undefined) => string | undefined;
type StyleConfig = Extract<IConditionalFormattingRuleConfig, { type: CFRuleType.highlightCell }>;

function flags(value: string | undefined, fallback = false) {
  return value === undefined ? fallback : value === '1' || value === 'true';
}

function resolveColors(palette: string[], theme: string[]): ColorResolver {
  return node => {
    if (!node) return undefined;
    const { rgb, indexed, theme: themeIndex, tint, auto } = node.attributes;
    const raw = rgb ?? (themeIndex === undefined ? undefined : theme[Number(themeIndex)])
      ?? (indexed === undefined ? undefined : (Number(indexed) === 64 ? '000000' : Number(indexed) === 65 ? 'FFFFFF' : palette[Number(indexed)]))
      ?? (flags(auto) ? '000000' : undefined);
    if (!raw || !/^(?:[\da-f]{6}|[\da-f]{8})$/i.test(raw)) return undefined;
    const color = '#' + raw.slice(-6).toUpperCase();
    const amount = Number(tint);
    if (!Number.isFinite(amount) || !amount) return color;
    const hsl = new ColorKit(color).toHsl();
    hsl.l = amount < 0 ? hsl.l * (1 + amount) : hsl.l * (1 - amount) + amount;
    return new ColorKit(hsl).toHexString().toUpperCase();
  };
}

function differentialStyle(node: XmlElement | undefined, color: ColorResolver): IStyleBase {
  if (!node) return {};
  const style: IStyleBase = {};
  const font = sub(node, 'font');
  const switches = [['b','bl'], ['i','it'], ['strike','st'], ['u','ul']] as const;
  for (const [tag, key] of switches) {
    const element = sub(font, tag);
    if (!element) continue;
    const enabled = flags(element.attributes.val, true) || tag === 'u' && element.attributes.val !== 'none';
    if (key === 'bl' || key === 'it') style[key] = enabled ? 1 : 0;
    else style[key] = { s: enabled ? 1 : 0, ...(tag === 'u' && element.attributes.val === 'double' ? { t: 2 } : {}) };
  }
  const family = sub(font, 'name')?.attributes.val;
  if (family) style.ff = family;
  const size = Number(sub(font, 'sz')?.attributes.val);
  if (Number.isFinite(size) && size > 0) style.fs = size;
  const ink = color(sub(font, 'color'));
  if (ink) style.cl = { rgb: ink };
  const pattern = sub(sub(node, 'fill'), 'patternFill');
  const fill = pattern?.attributes.patternType === 'solid'
    ? color(sub(pattern, 'fgColor')) ?? color(sub(pattern, 'bgColor'))
    : pattern?.attributes.patternType === undefined ? color(sub(pattern, 'bgColor')) ?? color(sub(pattern, 'fgColor')) : undefined;
  if (fill) style.bg = { rgb: fill };
  const border = sub(node, 'border');
  for (const [tag, key] of borderKeys) {
    const line = sub(border, tag);
    if (!line) continue;
    const edge = borders.indexOf((line.attributes.style ?? 'none') as typeof borders[number]);
    if (edge < 0) continue;
    (style.bd ??= {})[key] = { s: edge, cl: { rgb: color(sub(line, 'color')) ?? '#000000' } };
  }
  const format = sub(node, 'numFmt')?.attributes.formatCode;
  if (format) style.n = { pattern: decodeXstring(format) };
  return style;
}

const formulaText = (source: string) => '=' + source.trim().replace(/^=/, '');
function valueConfig(node: XmlElement): IValueConfig | undefined {
  const raw = node.attributes.type;
  const type = raw === 'autoMin' ? CFValueType.min : raw === 'autoMax' ? CFValueType.max : raw as CFValueType;
  if (!valueTypes.has(type)) return undefined;
  if (type === CFValueType.min || type === CFValueType.max) return { type };
  const value = node.attributes.val ?? descendants(node, extensionNamespaces, 'f')[0]?.text.trim();
  if (type === CFValueType.formula) return value ? { type, value: formulaText(value) } : undefined;
  const number = Number(value);
  return Number.isFinite(number) ? { type, value: number } : undefined;
}

function readVisual(rule: XmlElement, color: ColorResolver, fallback?: XmlElement): IConditionalFormattingRuleConfig | undefined {
  const type = rule.attributes.type;
  const node = sub(rule, type);
  if (!node) return undefined;
  const entries = children(node, 'cfvo');
  const values = entries.map(valueConfig);
  if (values.some(value => !value)) return undefined;
  const limits = values as IValueConfig[];
  switch (type) {
    case 'colorScale': {
      const colors = children(node, 'color').map(color);
      if (colors.length !== limits.length || colors.length < 2 || colors.length > 3 || colors.some(item => !item)) return undefined;
      return { type: CFRuleType.colorScale, config: limits.map((value, index) => ({ index, color: colors[index]!, value })) };
    }
    case 'dataBar': {
      const legacy = sub(fallback, 'dataBar');
      const positiveColor = color(sub(node, 'color') ?? sub(node, 'fillColor') ?? sub(legacy, 'color'));
      const nativeColor = color(sub(node, 'negativeFillColor')) ?? (flags(node.attributes.negativeBarColorSameAsPositive) ? positiveColor : '#FF555A');
      if (!positiveColor || !nativeColor || limits.length !== 2) return undefined;
      return { type: CFRuleType.dataBar, isShowValue: flags(node.attributes.showValue ?? legacy?.attributes.showValue, true), config: {
        min: limits[0], max: limits[1], isGradient: flags(node.attributes.gradient, true), positiveColor, nativeColor,
      } };
    }
    case 'iconSet': {
      const iconType = (node.attributes.iconSet ?? '3TrafficLights1') as IIconSetType;
      const ids = Object.hasOwn(iconMap, iconType) ? iconMap[iconType] : undefined;
      const ascending = !ids ? [] : flags(node.attributes.reverse) ? ids : [...ids].reverse();
      const custom = children(node, 'cfIcon');
      const designs = flags(node.attributes.custom) ? custom.map(item => {
        if (item.attributes.iconSet === 'NoIcons') return { iconType: IIconSetType.empty, iconId: iconMap[IIconSetType.empty][0] };
        const iconType = item.attributes.iconSet as IIconSetType;
        if (!Object.hasOwn(iconMap, iconType)) return undefined;
        const palette = iconMap[iconType];
        const iconId = palette[palette.length - Number(item.attributes.iconId) - 1];
        return iconId ? { iconType, iconId } : undefined;
      }) : ascending.map(iconId => ({ iconType, iconId }));
      if (designs.length !== limits.length || designs.some(design => !design)) return undefined;
      return {
        type: CFRuleType.iconSet, isShowValue: flags(node.attributes.showValue, true),
        config: limits.map((value, index) => ({ value, ...designs[index]!,
          operator: flags(entries[index].attributes.gte, true) ? CFNumberOperator.greaterThanOrEqual : CFNumberOperator.greaterThan })).reverse(),
      };
    }
    default: return undefined;
  }
}

function readHighlight(node: XmlElement, style: IStyleBase, start: IRange): StyleConfig | undefined {
  const { type, operator, timePeriod, rank, bottom, percent, aboveAverage, equalAverage, stdDev, text } = node.attributes;
  const base = { type: CFRuleType.highlightCell, style } as const;
  const formulas = node.children.filter(formula => formula.name === 'formula' && spreadsheetNamespaces.has(formula.namespace)
    || formula.name === 'f' && extensionNamespaces.has(formula.namespace)).map(formula => formula.text.trim().replace(/^=/, ''));
  if (type === 'expression' && formulas[0]) return { ...base, subType: CFSubRuleType.formula, value: formulaText(formulas[0]) };
  if (type === 'duplicateValues' || type === 'uniqueValues') return {
    ...base, subType: type === 'duplicateValues' ? CFSubRuleType.duplicateValues : CFSubRuleType.uniqueValues,
  };
  if (textTypes.has(type)) return { ...base, subType: CFSubRuleType.text, operator: type as CFTextOperator, ...(text !== undefined ? { value: decodeXstring(text) } : {}) };
  if (type === 'timePeriod' && dateTypes.has(timePeriod)) return { ...base, subType: CFSubRuleType.timePeriod, operator: timePeriod as CFTimePeriodOperator };
  const rankSize = Number(rank ?? '10');
  if (type === 'top10' && Number.isSafeInteger(rankSize) && rankSize > 0) return {
    ...base, subType: CFSubRuleType.rank, value: rankSize, isBottom: flags(bottom), isPercent: flags(percent),
  };
  if (type === 'aboveAverage' && !(Number(stdDev) > 0)) {
    const above = flags(aboveAverage, true);
    const equal = flags(equalAverage);
    const comparator = above ? equal ? CFNumberOperator.greaterThanOrEqual : CFNumberOperator.greaterThan
      : equal ? CFNumberOperator.lessThanOrEqual : CFNumberOperator.lessThan;
    return { ...base, subType: CFSubRuleType.average, operator: comparator };
  }
  if (type !== 'cellIs' || !numberOperators.has(operator) || !formulas[0]) return undefined;
  const op = operator as CFNumberOperator;
  const n = formulas.map(formula => matchNumber.test(formula) ? Number(formula) : NaN);
  if (op === CFNumberOperator.between || op === CFNumberOperator.notBetween) {
    if (Number.isFinite(n[0]) && Number.isFinite(n[1])) return { ...base, subType: CFSubRuleType.number, operator: op, value: [n[0], n[1]] };
    if (!formulas[1]) return undefined;
    const anchor = cellReference(start.startRow, start.startColumn);
    const value = op === CFNumberOperator.between
      ? `=AND(${anchor}>=(${formulas[0]}),${anchor}<=(${formulas[1]}))`
      : `=OR(${anchor}<(${formulas[0]}),${anchor}>(${formulas[1]}))`;
    return { ...base, subType: CFSubRuleType.formula, value };
  }
  if (Number.isFinite(n[0])) return { ...base, subType: CFSubRuleType.number, operator: op, value: n[0] };
  const token = { equal: '=', notEqual: '<>', greaterThan: '>', greaterThanOrEqual: '>=', lessThan: '<', lessThanOrEqual: '<=' }[op];
  return { ...base, subType: CFSubRuleType.formula, value: `=${cellReference(start.startRow, start.startColumn)}${token}(${formulas[0]})` };
}

export async function readExcelConditional(zip: JSZip, book: IWorkbookData, worksheetXml: Map<string, string>) {
  if (!worksheetXml.size) return 0;
  const related = await relationships(zip, workbookPart);
  const styleRel = related.find(relation => relationType(relation, 'styles'));
  const themeRel = related.find(relation => relationType(relation, 'theme'));
  const styles = styleRel && elements(await readPart(zip, target(workbookPart, styleRel)), new Set(['dxfs', 'colors']));
  const dxfs = sub(styles || undefined, 'dxfs')?.children ?? [];
  const palette = sub(sub(styles || undefined, 'colors'), 'indexedColors')?.children.map(item => item.attributes.rgb) ?? indexedColors;
  const theme = themeRel && elements(await readPart(zip, target(workbookPart, themeRel)), new Set(['themeElements']));
  const scheme = theme && descendants(theme, drawingNamespaces, 'clrScheme')[0];
  const themedColors = themeKeys.map((key, index) => {
    const color = sub(scheme || undefined, key)?.children[0];
    return color?.attributes.lastClr ?? color?.attributes.val ?? defaultTheme[index];
  });
  const color = resolveColors(palette, themedColors);
  const differential = dxfs.map(node => differentialStyle(node, color));
  const bySheet: Rules = {};
  let omitted = 0;
  for (const id of book.sheetOrder) {
    const xml = worksheetXml.get(book.sheets[id].name ?? 'Sheet');
    if (!xml) continue;
    const sheet = elements(xml, new Set(['conditionalFormatting', 'extLst']));
    if (!sheet) continue;
    const ordered: { priority: number; rule: IConditionFormattingRule }[] = [];
    const extensions = sub(sheet, 'extLst');
    const extra = extensions ? descendants(extensions, new Set([x14Namespace]), 'conditionalFormatting') : [];
    const extensionRuleIds = new Map<string, { priority: number; rule: IConditionFormattingRule }>();
    const classic = children(sheet, 'conditionalFormatting');
    const relatedRuleId = (entry: XmlElement) => {
      const extensions = sub(entry, 'extLst');
      return extensions && descendants(extensions, new Set([x14Namespace]), 'id')[0]?.text.trim().toUpperCase();
    };
    const fallbacks = new Map(classic.flatMap(scope => children(scope, 'cfRule').flatMap(rule => {
      const linked = relatedRuleId(rule);
      return linked ? [[linked, rule] as const] : [];
    })));
    const add = (scope: XmlElement, entries: XmlElement[], extended: boolean) => {
      const sqref = scope.attributes.sqref ?? descendants(scope, new Set([xmNamespace]), 'sqref')[0]?.text;
      const ranges = parseSqref(sqref);
      for (const entry of entries) {
        if (!ranges || flags(scope.attributes.pivot)) { omitted++; continue; }
        const linkedId = relatedRuleId(entry);
        const suppliedPriority = Number(entry.attributes.priority);
        const priority = Number.isFinite(suppliedPriority) && suppliedPriority > 0 ? suppliedPriority : Number.MAX_SAFE_INTEGER;
        const linked = linkedId ? extensionRuleIds.get(linkedId) : undefined;
        if (linked) {
          if (linked.priority === Number.MAX_SAFE_INTEGER) linked.priority = priority;
          if (flags(entry.attributes.stopIfTrue)) linked.rule.stopIfTrue = true;
          continue;
        }
        const inline = entry.children.find(item => item.name === 'dxf' && (spreadsheetNamespaces.has(item.namespace) || item.namespace === x14Namespace));
        const index = Number(entry.attributes.dxfId);
        const resolved = inline ? differentialStyle(inline, color) : differential[index] ?? {};
        const visual = ['dataBar','colorScale','iconSet'].includes(entry.attributes.type);
        const rule = visual ? readVisual(entry, color, entry.attributes.id ? fallbacks.get(entry.attributes.id.toUpperCase()) : undefined) : readHighlight(entry, resolved, ranges[0]);
        if (!rule) { omitted++; continue; }
        const mapped = { priority, rule: { cfId: crypto.randomUUID(), ranges, stopIfTrue: flags(entry.attributes.stopIfTrue), rule } };
        ordered.push(mapped);
        if (extended && entry.attributes.id) extensionRuleIds.set(entry.attributes.id.toUpperCase(), mapped);
      }
    };
    extra.forEach(scope => add(scope, children(scope, 'cfRule'), true));
    classic.forEach(scope => add(scope, children(scope, 'cfRule'), false));
    if (ordered.length) bySheet[id] = ordered.sort((a, b) => a.priority - b.priority).map(item => item.rule);
  }
  if (Object.keys(bySheet).length) (book.resources ??= []).push({ name: resourceName, data: JSON.stringify(bySheet) });
  return omitted;
}

function colorArgb(color: string | undefined | null | void) {
  if (!color) return undefined;
  const value = new ColorKit(color);
  return value.isValid ? 'FF' + value.toHexString().slice(1).toUpperCase() : undefined;
}

const attribute = (key: string, value: string | number | boolean | undefined) =>
  value === undefined ? '' : ` ${key}="${xstring(typeof value === 'boolean' ? value ? '1' : '0' : String(value))}"`;

function writeDxf(style: IStyleBase, numFmtId: (pattern: string) => number) {
  const flag = (name: string, value: number | null | undefined) => value == null ? '' : `<${name} val="${value ? 1 : 0}"/>`;
  const ink = colorArgb(style.cl?.rgb);
  const font = flag('b', style.bl) + flag('i', style.it) + flag('strike', style.st?.s)
    + (style.ul?.s == null ? '' : `<u val="${style.ul.s ? style.ul.t === 2 ? 'double' : 'single' : 'none'}"/>`)
    + (style.ff ? `<name val="${xstring(style.ff)}"/>` : '')
    + (style.fs ? `<sz val="${style.fs}"/>` : '')
    + (ink ? `<color rgb="${ink}"/>` : '');
  const fill = colorArgb(style.bg?.rgb);
  const number = style.n?.pattern;
  const border = borderKeys.flatMap(([name, key]) => {
    const edge = style.bd?.[key];
    if (!edge) return [];
    const ink = colorArgb(edge.cl?.rgb);
    return [`<${name} style="${borders[edge.s] ?? 'none'}">${ink ? `<color rgb="${ink}"/>` : ''}</${name}>`];
  }).join('');
  return `<dxf>${font ? `<font>${font}</font>` : ''}${number ? `<numFmt numFmtId="${numFmtId(number)}" formatCode="${xstring(number)}"/>` : ''}${fill ? `<fill><patternFill><bgColor rgb="${fill}"/></patternFill></fill>` : ''}${border ? `<border>${border}</border>` : ''}</dxf>`;
}

const textConstant = (value: string) => '"' + value.replace(/"/g, '""') + '"';
function highlightRule(rule: StyleConfig, anchor: string) {
  switch (rule.subType) {
    case CFSubRuleType.uniqueValues:
    case CFSubRuleType.duplicateValues:
      return { type: (rule.subType === CFSubRuleType.uniqueValues ? 'uniqueValues' : 'duplicateValues') as string };
    case CFSubRuleType.formula:
      return { type: 'expression', formulas: [rule.value.replace(/^=/, '')] };
    case CFSubRuleType.number:
      return { type: 'cellIs', attrs: attribute('operator', rule.operator), formulas: Array.isArray(rule.value) ? rule.value.map(String) : rule.value === undefined ? undefined : [String(rule.value)] };
    case CFSubRuleType.average: {
      const below = rule.operator === CFNumberOperator.lessThan || rule.operator === CFNumberOperator.lessThanOrEqual;
      const equal = rule.operator === CFNumberOperator.greaterThanOrEqual || rule.operator === CFNumberOperator.lessThanOrEqual;
      if (rule.operator === CFNumberOperator.equal || rule.operator === CFNumberOperator.notEqual) return undefined;
      return { type: 'aboveAverage', attrs: attribute('aboveAverage', !below) + attribute('equalAverage', equal) };
    }
    case CFSubRuleType.rank:
      return { type: 'top10', attrs: attribute('rank', rule.value) + attribute('bottom', rule.isBottom) + attribute('percent', rule.isPercent) };
    case CFSubRuleType.timePeriod: {
      const value = anchor;
      const day = `INT(${value})`;
      const today = 'TODAY()';
      const sunday = 'TODAY()-WEEKDAY(TODAY())+1';
      const search = {
        today: `${day}=${today}`, yesterday: `${day}=${today}-1`, tomorrow: `${day}=${today}+1`,
        last7Days: `AND(${day}>=${today}-6,${day}<=${today})`,
        thisMonth: `AND(${day}>EOMONTH(${today},-1),${day}<=EOMONTH(${today},0))`,
        lastMonth: `AND(${day}>EOMONTH(${today},-2),${day}<=EOMONTH(${today},-1))`,
        nextMonth: `AND(${day}>EOMONTH(${today},0),${day}<=EOMONTH(${today},1))`,
        thisWeek: `AND(${day}>=${sunday},${day}<${sunday}+7)`,
        lastWeek: `AND(${day}>=${sunday}-7,${day}<${sunday})`,
        nextWeek: `AND(${day}>=${sunday}+7,${day}<${sunday}+14)`,
      }[rule.operator];
      return { type: 'timePeriod', attrs: attribute('timePeriod', rule.operator), formulas: [search] };
    }
    case CFSubRuleType.text: {
      const text = rule.value ?? '';
      const find = textConstant(text);
      const descriptors = {
        beginsWith: `LEFT(${anchor},LEN(${find}))=${find}`, endsWith: `RIGHT(${anchor},LEN(${find}))=${find}`,
        containsText: `ISNUMBER(SEARCH(${find},${anchor}))`, notContainsText: `ISERROR(SEARCH(${find},${anchor}))`,
        equal: `${anchor}=${find}`, notEqual: `${anchor}<>${find}`,
        containsBlanks: `LEN(TRIM(${anchor}))=0`, notContainsBlanks: `LEN(TRIM(${anchor}))>0`,
        containsErrors: `ISERROR(${anchor})`, notContainsErrors: `NOT(ISERROR(${anchor}))`,
      };
      const specifiedText = [CFTextOperator.beginsWith, CFTextOperator.endsWith, CFTextOperator.containsText, CFTextOperator.notContainsText];
      const textMatch = specifiedText.includes(rule.operator);
      return { type: rule.operator === CFTextOperator.equal || rule.operator === CFTextOperator.notEqual ? 'expression' : rule.operator,
        attrs: textMatch ? attribute('operator', rule.operator) + attribute('text', text) : '',
        formulas: [descriptors[rule.operator]] };
    }
  }
}

function writeThreshold(config: IValueConfig, gte?: boolean, extended = false) {
  const source = config.value === undefined ? undefined : String(config.value).replace(/^=/, '');
  if (!extended) return `<cfvo type="${config.type}"${attribute('val', source)}${attribute('gte', gte === false ? false : undefined)}/>`;
  const type = config.type === CFValueType.min ? 'autoMin' : config.type === CFValueType.max ? 'autoMax' : config.type;
  return `<x14:cfvo type="${type}"${attribute('gte', gte === false ? false : undefined)}>${source !== undefined ? `<xm:f>${xmlText(source)}</xm:f>` : ''}</x14:cfvo>`;
}

const barExtension = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const sheetExtension = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';

function writeRule(entry: IConditionFormattingRule, priority: number, registerStyle: (style: IStyleBase) => number) {
  if (!entry.ranges.length) return undefined;
  const ranges = entry.ranges.map(sqrefRange);
  const sqref = ranges.join(' ');
  const main = attribute('priority', priority) + attribute('stopIfTrue', entry.stopIfTrue ? true : undefined);
  const wrap = (type: string, details: string, inner: string) =>
    `<conditionalFormatting sqref="${sqref}"><cfRule type="${type}"${main}${details}>${inner}</cfRule></conditionalFormatting>`;
  const rule = entry.rule;
  if (rule.type === CFRuleType.highlightCell) {
    const result = highlightRule(rule, ranges[0].split(':')[0]);
    if (!result || result.formulas?.some(formula => !formula)) return undefined;
    const formatted = (result.formulas ?? []).map(formula => `<formula>${xmlText(formula)}</formula>`).join('');
    return { classic: wrap(result.type, (result.attrs ?? '') + attribute('dxfId', registerStyle(rule.style)), formatted) };
  }
  if (rule.type === CFRuleType.colorScale) {
    const sorted = [...rule.config].sort((a, b) => a.index - b.index);
    const mapped = sorted.map(item => colorArgb(item.color));
    if (mapped.some(item => !item)) return undefined;
    return { classic: wrap('colorScale', '', `<colorScale>${sorted.map(item => writeThreshold(item.value)).join('')}${mapped.map(item => `<color rgb="${item}"/>`).join('')}</colorScale>`) };
  }
  if (rule.type === CFRuleType.dataBar) {
    const { min, max, isGradient, positiveColor, nativeColor } = rule.config;
    const positive = colorArgb(positiveColor);
    const negative = colorArgb(nativeColor);
    if (!positive) return undefined;
    const bar = `<dataBar showValue="${rule.isShowValue ? 1 : 0}">${writeThreshold(min)}${writeThreshold(max)}<color rgb="${positive}"/></dataBar>`;
    const id = '{' + crypto.randomUUID().toUpperCase() + '}';
    const link = `<extLst><ext uri="${barExtension}" xmlns:x14="${x14Namespace}"><x14:id>${id}</x14:id></ext></extLst>`;
    const extra = `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" gradient="${isGradient ? 1 : 0}" showValue="${rule.isShowValue ? 1 : 0}">
      ${writeThreshold(min, undefined, true)}${writeThreshold(max, undefined, true)}<x14:fillColor rgb="${positive}"/>${negative ? `<x14:negativeFillColor rgb="${negative}"/>` : ''}</x14:dataBar></x14:cfRule>`;
    return { classic: wrap('dataBar', '', bar + link), extended: `<x14:conditionalFormatting>${extra}<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>` };
  }
  if (rule.type === CFRuleType.iconSet) {
    const ordered = [...rule.config].reverse();
    const kind = ordered[0]?.iconType;
    if (!kind || !Object.hasOwn(iconMap, kind) || ordered.length < 3 || ordered.length > 5) return undefined;
    const presets = iconMap[kind];
    const reverse = ordered.every((item, index) => item.iconType === kind && item.iconId === presets[index]);
    const normal = ordered.every((item, index) => item.iconType === kind && item.iconId === presets[presets.length - index - 1]);
    const custom = ordered.length !== presets.length || !reverse && !normal;
    const extraKinds = new Set<string>(['3Stars', '3Triangles', '5Boxes']);
    if (!custom && !extraKinds.has(kind) && kind !== IIconSetType.empty && kind !== IIconSetType.fiveFelling) {
      const values = ordered.map(item => writeThreshold(item.value, item.operator !== CFNumberOperator.greaterThan)).join('');
      return { classic: wrap('iconSet', '', `<iconSet iconSet="${kind}" showValue="${rule.isShowValue ? 1 : 0}" reverse="${reverse ? 1 : 0}">${values}</iconSet>`) };
    }
    const codes = ordered.map(item => {
      if (item.iconType === IIconSetType.empty) return '<x14:cfIcon iconSet="NoIcons" iconId="0"/>';
      if (item.iconType === IIconSetType.fiveFelling || !Object.hasOwn(iconMap, item.iconType)) return undefined;
      const known = iconMap[item.iconType];
      const at = known.indexOf(item.iconId);
      return at < 0 ? undefined : `<x14:cfIcon iconSet="${item.iconType}" iconId="${known.length - at - 1}"/>`;
    });
    if (codes.some(code => !code)) return undefined;
    const name = custom || kind === IIconSetType.empty ? `${ordered.length}Arrows` : kind;
    const values = ordered.map(item => writeThreshold(item.value, item.operator !== CFNumberOperator.greaterThan, true)).join('');
    const id = '{' + crypto.randomUUID().toUpperCase() + '}';
    const icons = `<x14:iconSet iconSet="${name}" showValue="${rule.isShowValue ? 1 : 0}" reverse="${!custom && reverse ? 1 : 0}" custom="${custom ? 1 : 0}">${values}${custom ? codes.join('') : ''}</x14:iconSet>`;
    return { extended: `<x14:conditionalFormatting><x14:cfRule type="iconSet" id="${id}"${main}>${icons}</x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>` };
  }
  return undefined;
}

function writeBlocks(xml: string, format: string[], extensions: string[]) {
  const following = new Set(['dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties',
    'cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst']);
  let customAt: number | undefined;
  let extension: { start: number; end: number; close: number | undefined } | undefined;
  let rootEnd: number | undefined;
  scanXml(xml, entry => {
    if (entry.depth !== 1 || !isPartTag(entry)) return;
    if (following.has(entry.tag.local)) customAt ??= entry.start;
    if (entry.tag.local === 'extLst') extension = { start: entry.start, end: entry.end, close: undefined };
  }, (entry, end) => {
    if (entry.depth === 0) rootEnd = xml.lastIndexOf('</', end - 1);
    if (entry.start === extension?.start && !entry.tag.isSelfClosing) extension.close = xml.lastIndexOf('</', end - 1);
  });
  if (extensions.length) {
    const block = `<ext uri="${sheetExtension}" xmlns:x14="${x14Namespace}" xmlns:xm="${xmNamespace}"><x14:conditionalFormattings>${extensions.join('')}</x14:conditionalFormattings></ext>`;
    if (extension?.close !== undefined) xml = xml.slice(0, extension.close) + block + xml.slice(extension.close);
    else if (extension) xml = xml.slice(0, extension.start) + `<extLst>${block}</extLst>` + xml.slice(extension.end);
    else xml = addRootChildren(xml, 'worksheet', `<extLst>${block}</extLst>`);
  }
  const at = customAt ?? rootEnd;
  if (at === undefined) throw new Error('The worksheet is missing its closing element.');
  return xml.slice(0, at) + format.join('') + xml.slice(at);
}

export async function writeExcelConditional(bytes: ArrayBuffer, book: IWorkbookData) {
  const resource = book.resources?.find(item => item.name === resourceName);
  const bySheet = resource?.data ? JSON.parse(resource.data) as Rules : {};
  const rules = new Map(book.sheetOrder.filter(id => bySheet[id]?.length).map(id => [book.sheets[id].name ?? 'Sheet', bySheet[id]]));
  if (!rules.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const styles = (await relationships(zip, workbookPart)).find(relation => relationType(relation, 'styles'));
  if (!styles) throw new Error('The Excel package is missing its cell styles.');
  const stylePath = target(workbookPart, styles);
  let styleXml = await readPart(zip, stylePath);
  const dxfs: string[] = [];
  const memo = new Map<string, number>();
  const numberFormats = new Map<string, number>();
  let nextNumFmt = 164;
  let styleBlock: { start: number; end: number; close?: number } | undefined;
  let existingDxf = 0;
  let insertion: number | undefined;
  scanXml(styleXml, entry => {
    if (!isPartTag(entry)) return;
    const { tag, depth } = entry;
    if (tag.local === 'numFmt' && tag.attributes.formatCode?.value) {
      const id = Number(tag.attributes.numFmtId?.value);
      if (Number.isSafeInteger(id)) {
        nextNumFmt = Math.max(nextNumFmt, id + 1);
        numberFormats.set(tag.attributes.formatCode.value, id);
      }
    }
    if (depth === 1 && tag.local === 'dxfs') styleBlock = { start: entry.start, end: entry.end };
    if (depth === 2 && tag.local === 'dxf') existingDxf++;
    if (depth === 1 && ['tableStyles','colors','extLst'].includes(tag.local)) insertion ??= entry.start;
  }, (entry, end) => {
    if (entry.depth === 0) insertion ??= styleXml.lastIndexOf('</', end - 1);
    if (entry.start === styleBlock?.start) {
      if (!entry.tag.isSelfClosing) styleBlock.close = styleXml.lastIndexOf('</', end - 1);
    }
  });
  const registerStyle = (style: IStyleBase) => {
    const block = writeDxf(style, pattern => {
      const existing = numberFormats.get(pattern);
      if (existing !== undefined) return existing;
      const id = nextNumFmt++;
      numberFormats.set(pattern, id);
      return id;
    });
    const existing = memo.get(block);
    if (existing !== undefined) return existing;
    const index = existingDxf + dxfs.length;
    dxfs.push(block);
    memo.set(block, index);
    return index;
  };
  let changed = false;
  for (const { name, path } of await worksheetParts(zip)) {
    const classical: string[] = [];
    const extended: string[] = [];
    let priority = 1;
    for (const entry of rules.get(name) ?? []) {
      const rule = writeRule(entry, priority, registerStyle);
      if (!rule) continue;
      if (rule.classic) classical.push(rule.classic);
      if (rule.extended) extended.push(rule.extended);
      priority++;
    }
    if (!classical.length && !extended.length) continue;
    zip.file(path, writeBlocks(await readPart(zip, path), classical, extended));
    changed = true;
  }
  if (!changed) return bytes;
  if (dxfs.length) {
    const count = existingDxf + dxfs.length;
    const inner = dxfs.join('');
    if (styleBlock) {
      const existing = styleBlock.close === undefined ? '' : styleXml.slice(styleBlock.end, styleBlock.close);
      const after = styleBlock.close === undefined ? styleBlock.end : styleXml.indexOf('>', styleBlock.close) + 1;
      styleXml = styleXml.slice(0, styleBlock.start) + `<dxfs count="${count}">${existing}${inner}</dxfs>` + styleXml.slice(after);
    } else {
      if (insertion === undefined) throw new Error('The Excel styles part is missing its closing element.');
      styleXml = styleXml.slice(0, insertion) + `<dxfs count="${count}">${inner}</dxfs>` + styleXml.slice(insertion);
    }
    zip.file(stylePath, styleXml);
  }
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
