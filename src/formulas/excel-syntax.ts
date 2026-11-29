import { NEW_EXCEL_FUNCTIONS } from '@univerjs/engine-formula';

const excelPrefix = /^_xlfn\.(?:_xlws\.)?/i;
const worksheetFunctions = new Set(['FILTER', 'SORT']);
const trimOperators = { '.:': '_TRO_LEADING', ':.': '_TRO_TRAILING', '.:.': '_TRO_ALL' } as const;
const specialFunctions = new Set(['ANCHORARRAY', 'SINGLE', 'LET', 'LAMBDA', 'ISOMITTED', 'TRIMRANGE', ...Object.values(trimOperators)]);
const hasExcelPrefix = (name: string) => NEW_EXCEL_FUNCTIONS.has(name) || specialFunctions.has(name);
const referenceKind = (address: string) => /[a-z]/i.test(address) ? (/\d/.test(address) ? 'cell' : 'column') : 'row';

function transformFormula(formula: string, transform: (name: string) => string, decodeReferences = false) {
  const names = /[a-z_][a-z\d_.]*/iy;
  const spill = /((?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?\$?[a-z]{1,3}\$?[1-9]\d*)#(?=[^\w.!]|$)/iyu;
  const trimReference = /((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?(\$?[a-z]{1,3}(?:\$?[1-9]\d*)?|\$?[1-9]\d*)(\.:\.?|:\.)(\$?[a-z]{1,3}(?:\$?[1-9]\d*)?|\$?[1-9]\d*)(?=[^\p{L}\d_.$!]|$)/iyu;
  const output: string[] = [];
  let brackets = 0;
  for (let index = 0; index < formula.length;) {
    const character = formula[index];
    const boundary = !/[\w.$!]/.test(formula[index - 1] ?? '');
    if (decodeReferences && !brackets && boundary) {
      trimReference.lastIndex = index;
      const trimmed = trimReference.exec(formula);
      if (trimmed && referenceKind(trimmed[2]) === referenceKind(trimmed[4])) {
        const [, sheet = '', start, operator, end] = trimmed;
        output.push(`${trimOperators[operator as keyof typeof trimOperators]}(${sheet}${start}:${end})`);
        index = trimReference.lastIndex;
        continue;
      }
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
