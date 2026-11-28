import type { Scalar } from '../analytics';

export type DaxExpression =
  | { kind: 'value'; value: Scalar }
  | { kind: 'table'; name: string }
  | { kind: 'field'; table?: string; name: string }
  | { kind: 'call'; name: string; args: DaxExpression[] }
  | { kind: 'unary'; operator: string; value: DaxExpression }
  | { kind: 'binary'; operator: string; left: DaxExpression; right: DaxExpression };

type Token = { kind: 'word' | 'table' | 'field' | 'string' | 'number' | 'symbol' | 'end'; text: string; offset: number };
const precedence: Readonly<Record<string, number>> = {
  '||': 1, '&&': 2, '=': 3, '==': 3, '<>': 3, '<': 3, '<=': 3, '>': 3, '>=': 3,
  '&': 4, '+': 5, '-': 5, '*': 6, '/': 6, '^': 7,
};

export function parseDax(source: string): DaxExpression {
  if (source.length > 8_192) throw new Error('A DAX measure must be at most 8,192 characters.');
  const pattern = /\s+|\/\/[^\r\n]*|--[^\r\n]*|\/\*[\s\S]*?\*\/|"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:[^\]]|\]\])*\]|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|[\p{L}_][\p{L}\p{N}_]*|&&|\|\||==|<>|<=|>=|[+=<>*/^&!(),-]/iyu;
  const tokens: Token[] = [];
  for (let offset = 0; offset < source.length;) {
    pattern.lastIndex = offset;
    const match = pattern.exec(source);
    if (!match) throw new Error(`DAX character ${offset + 1}: Unexpected "${source[offset]}".`);
    const text = match[0];
    const start = offset;
    offset = pattern.lastIndex;
    if (/^(?:\s|\/\/|--|\/\*)/.test(text)) continue;
    if (text.startsWith('"')) tokens.push({ kind: 'string', text: text.slice(1, -1).replace(/""/g, '"'), offset: start });
    else if (text.startsWith("'")) tokens.push({ kind: 'table', text: text.slice(1, -1).replace(/''/g, "'"), offset: start });
    else if (text.startsWith('[')) tokens.push({ kind: 'field', text: text.slice(1, -1).replace(/\]\]/g, ']'), offset: start });
    else if (/^(\d|\.\d)/.test(text)) tokens.push({ kind: 'number', text, offset: start });
    else if (/^[\p{L}_]/u.test(text)) tokens.push({ kind: 'word', text, offset: start });
    else tokens.push({ kind: 'symbol', text, offset: start });
  }
  tokens.push({ kind: 'end', text: '', offset: source.length });
  let cursor = 0;
  let depth = 0;
  const fail = (message: string): never => { throw new Error(`DAX character ${tokens[cursor].offset + 1}: ${message}`); };
  const match = (symbol: string) => {
    if (tokens[cursor].kind !== 'symbol' || tokens[cursor].text !== symbol) return false;
    cursor++;
    return true;
  };
  const expect = (symbol: string) => { if (!match(symbol)) fail(`Expected "${symbol}".`); };

  function factor(): DaxExpression {
    const token = tokens[cursor];
    if (match('(')) {
      const value = expression();
      expect(')');
      return value;
    }
    if (token.kind === 'symbol' && ['+', '-', '!'].includes(token.text)) {
      cursor++;
      return { kind: 'unary', operator: token.text, value: expression(8) };
    }
    if (token.kind === 'end' || token.kind === 'symbol') fail('Expected an expression.');
    cursor++;
    if (token.kind === 'string') return { kind: 'value', value: token.text };
    if (token.kind === 'number') {
      const value = Number(token.text);
      if (!Number.isFinite(value)) fail('Number is out of range.');
      return { kind: 'value', value };
    }
    if (token.kind === 'field') return { kind: 'field', name: token.text };
    if (tokens[cursor].kind === 'field') return { kind: 'field', table: token.text, name: tokens[cursor++].text };
    if (token.kind === 'word' && match('(')) {
      const args: DaxExpression[] = [];
      if (!match(')')) {
        do { args.push(expression()); } while (match(','));
        expect(')');
      }
      return { kind: 'call', name: token.text.toUpperCase(), args };
    }
    if (token.kind === 'word' && /^true$|^false$/i.test(token.text)) return { kind: 'value', value: /^true$/i.test(token.text) };
    return { kind: 'table', name: token.text };
  }

  function expression(minimum = 1): DaxExpression {
    if (++depth > 64) fail('Expression nesting exceeds 64 levels.');
    let left = factor();
    while (tokens[cursor].kind === 'symbol') {
      const operator = tokens[cursor].text;
      const priority = precedence[operator];
      if (!priority || priority < minimum) break;
      cursor++;
      const right = expression(priority + 1);
      left = { kind: 'binary', operator, left, right };
    }
    depth--;
    return left;
  }

  match('=');
  const root = expression();
  if (tokens[cursor].kind !== 'end') fail('Expected the end of the measure.');
  return root;
}
