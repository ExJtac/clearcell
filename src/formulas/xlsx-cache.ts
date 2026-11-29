import type ExcelJS from 'exceljs';
import { decodeXstring, isPartTag, scanXml } from '../xlsx-package';

// ExcelJS converts even text, logical values, and errors to Dates when a
// formula's cell has a date format. Read the typed cache from the worksheet.
export function readNonNumericFormulaCaches(xml: string) {
  const cached = new Map<string, ExcelJS.CellValue>();
  if (!/\bt=["'](?:str|b|e)["']/.test(xml) || !/<(?:[\w.-]+:)?f[\s/>]/.test(xml)) return cached;
  let cell: { address: string; type: string; formula: boolean; value?: string } | undefined;
  scanXml(xml, entry => {
    if (!isPartTag(entry)) return;
    const { tag, depth } = entry;
    if (depth === 3 && tag.local === 'c') {
      const address = tag.attributes.r?.value;
      const type = tag.attributes.t?.value;
      cell = address && type && ['str', 'b', 'e'].includes(type) ? { address, type, formula: false } : undefined;
    } else if (cell && depth === 4) {
      if (tag.local === 'f') cell.formula = true;
      else if (tag.local === 'v') cell.value = '';
    }
  }, entry => {
    if (!cell || !isPartTag(entry) || entry.depth !== 3 || entry.tag.local !== 'c') return;
    const { address, type, formula, value } = cell;
    cell = undefined;
    if (!formula || value === undefined) return;
    if (type === 'str') cached.set(address, decodeXstring(value));
    else if (type === 'e' && value) cached.set(address, { error: value as ExcelJS.CellErrorValue['error'] });
    else if (type === 'b') {
      if (value === '0' || value === 'false') cached.set(address, false);
      else if (value === '1' || value === 'true') cached.set(address, true);
    }
  }, (entry, text) => {
    if (cell?.value !== undefined && isPartTag(entry) && entry.depth === 4 && entry.tag.local === 'v') cell.value += text;
  });
  return cached;
}
