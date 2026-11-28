// Translate worksheet references while leaving literals and table selectors intact.
export function translateR1C1(formula: string, row: number, column: number) {
  const tokens = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\w.])(?:R(\[-?\d+\]|\d*)C(\[-?\d+\]|\d*)|R(\[-?\d+\]|\d+)|C(\[-?\d+\]|\d+))(?![\w.(!])/gi;
  return formula.replace(tokens, (ref, cellRow: string | undefined, cellColumn: string | undefined, wholeRow: string | undefined, wholeColumn: string | undefined, offset: number) => {
    const rowSpec = cellRow ?? wholeRow;
    const columnSpec = cellColumn ?? wholeColumn;
    if (rowSpec === undefined && columnSpec === undefined) return ref;
    const targetRow = rowSpec === undefined ? undefined : index(rowSpec, row);
    const targetColumn = columnSpec === undefined ? undefined : index(columnSpec, column);
    if ((targetRow !== undefined && (targetRow < 1 || targetRow > 1_048_576))
      || (targetColumn !== undefined && (targetColumn < 1 || targetColumn > 16_384))) return '#REF!';

    const rowLabel = targetRow === undefined ? '' : absolute(rowSpec!) + targetRow;
    const columnLabel = targetColumn === undefined ? '' : absolute(columnSpec!) + columnName(targetColumn);
    const label = columnLabel + rowLabel;
    const inRange = /:\s*$/.test(formula.slice(0, offset)) || /^\s*:/.test(formula.slice(offset + ref.length));
    return (targetRow === undefined || targetColumn === undefined) && !inRange ? `${label}:${label}` : label;
  });
}

function absolute(part: string) {
  return part && !part.startsWith('[') ? '$' : '';
}

function index(part: string, origin: number) {
  return absolute(part) ? Number(part) : origin + Number(part.slice(1, -1)) + 1;
}

function columnName(index: number) {
  let letters = '';
  while (index > 0) {
    index--;
    letters = String.fromCharCode(65 + index % 26) + letters;
    index = Math.floor(index / 26);
  }
  return letters;
}
