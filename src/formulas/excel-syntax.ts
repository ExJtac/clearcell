import { NEW_EXCEL_FUNCTIONS } from '@univerjs/engine-formula';

const excelPrefix = /^_xlfn\.(?:_xlws\.)?/i;
const worksheetFunctions = new Set(['FILTER', 'SORT']);
const specialFunctions = new Set(['ANCHORARRAY', 'SINGLE', 'LET', 'LAMBDA']);
const hasExcelPrefix = (name: string) => NEW_EXCEL_FUNCTIONS.has(name) || specialFunctions.has(name);

function transformFormula(formula: string, transform: (name: string) => string, convertSpillOperator = false) {
  const names = /[a-z_][a-z\d_.]*/iy;
  const spill = /((?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?\$?[a-z]{1,3}\$?[1-9]\d*)#(?=[^\w.!]|$)/iyu;
  const output: string[] = [];
  let brackets = 0;
  for (let index = 0; index < formula.length;) {
    const character = formula[index];
    const boundary = !/[\w.$!]/.test(formula[index - 1] ?? '');
    if (convertSpillOperator && !brackets && boundary) {
      spill.lastIndex = index;
      const match = spill.exec(formula);
      if (match) {
        output.push(`ANCHORARRAY(${match[1]})`);
        index = spill.lastIndex;
        continue;
      }
    }
    if (brackets && character === "'" && /[\[\]#'@]/.test(formula[index + 1] ?? '')) {
      output.push(formula.slice(index, index + 2));
      index += 2;
      continue;
    }
    if (!brackets && (character === '"' || character === "'")) {
      const start = index++;
      while (index < formula.length) {
        if (formula[index++] !== character) continue;
        if (formula[index] !== character) break;
        index++;
      }
      output.push(formula.slice(start, index));
      continue;
    }
    if (!brackets) {
      names.lastIndex = index;
      const match = boundary ? names.exec(formula) : null;
      if (match) {
        const end = names.lastIndex;
        let separator = end;
        while (separator < formula.length && /\s/.test(formula[separator])) separator++;
        output.push(formula[separator] === '(' ? transform(match[0]) : match[0]);
        index = end;
        continue;
      }
    }
    if (character === '[') brackets++;
    if (character === ']' && brackets) brackets--;
    output.push(character);
    index++;
  }
  return output.join('');
}

export function decodeExcelFormula(formula: string) {
  return transformFormula(formula, name => {
    const base = name.replace(excelPrefix, '');
    return hasExcelPrefix(base.toUpperCase()) ? base : name;
  }, true);
}

export function encodeExcelFormula(formula: string) {
  return transformFormula(formula, name => {
    const canonical = name.replace(excelPrefix, '').toUpperCase();
    if (worksheetFunctions.has(canonical)) return `_xlfn._xlws.${canonical}`;
    if (hasExcelPrefix(canonical)) return `_xlfn.${canonical}`;
    return name;
  });
}
