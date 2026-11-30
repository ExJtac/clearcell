import { NEW_EXCEL_FUNCTIONS } from '@univerjs/engine-formula';

const excelPrefix = /^_xlfn\.(?:_xlws\.)?/i;
const worksheetFunctions = new Set(['FILTER', 'SORT']);
const trimOperators = { '.:': '_TRO_LEADING', ':.': '_TRO_TRAILING', '.:.': '_TRO_ALL' } as const;
const specialFunctions = new Set(['ANCHORARRAY', 'SINGLE', 'LET', 'LAMBDA', 'ISOMITTED', 'TRIMRANGE', 'PIVOTBY', ...Object.values(trimOperators)]);
export const pivotReducerNames = new Set([
  'SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'MEDIAN', 'PRODUCT', 'SUMSQ',
  'STDEV.P', 'STDEV.S', 'VAR.P', 'VAR.S', 'AND', 'OR', 'CONCAT', 'ARRAYTOTEXT', 'PERCENTOF',
]);
const hasExcelPrefix = (name: string) => NEW_EXCEL_FUNCTIONS.has(name) || specialFunctions.has(name);
const referenceKind = (address: string) => /[a-z]/i.test(address) ? (/\d/.test(address) ? 'cell' : 'column') : 'row';

function transformFormula(formula: string, transform: (name: string) => string, direction: 'decode' | 'encode') {
  const names = /[a-z_][a-z\d_.]*/iy;
  const spill = /((?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?\$?[a-z]{1,3}\$?[1-9]\d*)#(?=[^\w.!]|$)/iyu;
  const trimReference = /((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?(\$?[a-z]{1,3}(?:\$?[1-9]\d*)?|\$?[1-9]\d*)(\.:\.?|:\.)(\$?[a-z]{1,3}(?:\$?[1-9]\d*)?|\$?[1-9]\d*)(?=[^\p{L}\d_.$!]|$)/iyu;
  const output: string[] = [];
  const calls: { name?: string; vector: boolean; position: number; start: number; arrayDepth: number }[] = [];
  const trackReducers = direction === 'encode' && /\bPIVOTBY\s*\(/i.test(formula);
  let nextCall: { index: number; name: string; vector: boolean } | undefined;
  let arrayDepth = 0;
  let brackets = 0;
  for (let index = 0; index < formula.length;) {
    const character = formula[index];
    const boundary = !/[\w.$!]/.test(formula[index - 1] ?? '');
    if (direction === 'decode' && !brackets && boundary) {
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
        const name = match[0].replace(excelPrefix, '').toUpperCase();
        const scope = calls.at(-1);
        const reducer = scope && (scope.name === 'PIVOTBY' && scope.position === 3 || scope.vector)
          && scope.arrayDepth === arrayDepth && !formula.slice(scope.start, index).trim();
        if (formula[separator] === '(') {
          if (trackReducers) nextCall = { index: separator, name, vector: Boolean(reducer && (name === 'HSTACK' || name === 'VSTACK')) };
          output.push(transform(match[0]));
        } else {
          output.push(reducer && /[,)]/.test(formula[separator] ?? '') && pivotReducerNames.has(name) ? '_xleta.' + name : match[0]);
        }
        index = end;
        continue;
      }
    }
    if (character === '[') brackets++;
    if (character === ']' && brackets) brackets--;
    if (trackReducers && !brackets) {
      if (character === '(') {
        const call = nextCall?.index === index ? nextCall : undefined;
        calls.push({ name: call?.name, vector: call?.vector ?? false, position: 0, start: index + 1, arrayDepth });
      } else if (character === ')') calls.pop();
      else if (character === '{') arrayDepth++;
      else if (character === '}') arrayDepth--;
      else if (character === ',') {
        const call = calls.at(-1);
        if (call?.arrayDepth === arrayDepth) { call.position++; call.start = index + 1; }
      }
    }
    output.push(character);
    index++;
  }
  return output.join('');
}

export function decodeExcelFormula(formula: string) {
  return transformFormula(formula, name => {
    const base = name.replace(excelPrefix, '');
    return hasExcelPrefix(base.toUpperCase()) ? base : name;
  }, 'decode');
}

export function encodeExcelFormula(formula: string) {
  return transformFormula(formula, name => {
    const canonical = name.replace(excelPrefix, '').toUpperCase();
    if (canonical === 'JIS') return 'DBCS';
    if (worksheetFunctions.has(canonical)) return `_xlfn._xlws.${canonical}`;
    if (hasExcelPrefix(canonical)) return `_xlfn.${canonical}`;
    return name;
  }, 'encode');
}
