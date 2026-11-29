export type Value = number | string | boolean | null;
export type ScalarType = 'variant' | 'string' | 'integer' | 'long' | 'double' | 'single' | 'boolean';
export type CellProperty = 'value' | 'value2' | 'formula' | 'formular1c1';
export type CellRef = { kind: 'cell'; addressType: 'cells' | 'range' | 'activecell'; args: Expression[]; property: CellProperty };
type Variable = { kind: 'variable'; name: string };
export type Expression = CellRef | Variable
  | { kind: 'literal'; value: Value }
  | { kind: 'group'; value: Expression }
  | { kind: 'unary'; operator: string; value: Expression }
  | { kind: 'binary'; operator: string; left: Expression; right: Expression }
  | { kind: 'function'; name: string; module?: string; args: CallArgument[] };

type Test = { mode: 'while' | 'until'; value: Expression };
export type CallArgument = { name?: string; value?: Expression };
export type Parameter = { name: string; type: ScalarType; byRef: boolean; optional: boolean; defaultValue?: Value };
export type Statement = { line: number } & (
  | { kind: 'dim'; variables: { name: string; type: ScalarType }[] }
  | { kind: 'assign'; target: CellRef | Variable; value: Expression }
  | { kind: 'clear' | 'select'; target: CellRef }
  | { kind: 'if'; branches: { test: Expression; body: Statement[] }[]; fallback: Statement[] }
  | { kind: 'for'; name: string; start: Expression; end: Expression; step?: Expression; body: Statement[] }
  | { kind: 'do'; before?: Test; after?: Test; body: Statement[] }
  | { kind: 'exit'; scope: 'sub' | 'function' | 'for' | 'do' }
  | { kind: 'call'; name: string; module?: string; args: CallArgument[] }
);
type Procedure = { private: boolean; parameters: Parameter[]; body: Statement[] }
  & ({ kind: 'sub' } | { kind: 'function'; returnType: ScalarType });
export type Program = { explicit: boolean; procedures: Map<string, Procedure> };

type Token = { kind: 'word' | 'number' | 'text' | 'symbol' | 'end' | 'eof'; text: string; line: number };

function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  const pattern = /[ \t]+|\r\n|[\r\n]|_\s*\r?\n|"(?:""|[^"\r\n])*"|'[^\r\n]*|\d+(?:\.\d*)?(?:e[+-]?\d+)?|\.\d+(?:e[+-]?\d+)?|[a-z_][a-z\d_]*|<>|<=|>=|:=|[=<>+\-*/\\^&:(),.]/iy;
  let line = 1;
  let position = 0;
  while (position < source.length) {
    if (!tokens.length || tokens.at(-1)?.kind === 'end') {
      const comment = /[ \t]*rem(?=[ \t\r\n]|$)[^\r\n]*/iy;
      comment.lastIndex = position;
      if (comment.exec(source)) {
        position = comment.lastIndex;
        continue;
      }
    }
    pattern.lastIndex = position;
    const match = pattern.exec(source);
    if (!match) throw new Error(`Line ${line}: unsupported character "${source[position]}".`);
    const lexeme = match[0];
    position = pattern.lastIndex;
    if (lexeme.startsWith("'") || /^[ \t]+$/.test(lexeme)) continue;
    if (lexeme[0] === '_' && /\r?\n$/.test(lexeme)) { line++; continue; }
    if (/^[\r\n]/.test(lexeme)) {
      tokens.push({ kind: 'end', text: '', line: line++ });
    } else if (lexeme === ':') {
      tokens.push({ kind: 'end', text: ':', line });
    } else if (lexeme.startsWith('"')) {
      tokens.push({ kind: 'text', text: lexeme.slice(1, -1).replace(/""/g, '"'), line });
    } else if (/^(\d|\.\d)/.test(lexeme)) {
      tokens.push({ kind: 'number', text: lexeme, line });
    } else if (/^[a-z_]/i.test(lexeme)) {
      tokens.push({ kind: 'word', text: lexeme.toLowerCase(), line });
    } else {
      tokens.push({ kind: 'symbol', text: lexeme, line });
    }
  }
  tokens.push({ kind: 'eof', text: '', line });
  return tokens;
}

const precedence: Readonly<Record<string, number>> = {
  or: 1, and: 2, '=': 3, '<>': 3, '<': 3, '<=': 3, '>': 3, '>=': 3,
  '&': 4, '+': 5, '-': 5, mod: 6, '\\': 7, '*': 8, '/': 8, '^': 10,
};
const scalarTypes = new Set<string>(['variant', 'string', 'integer', 'long', 'double', 'single', 'boolean']);

class Parser {
  private cursor = 0;
  private depth = 0;
  private readonly forVariables: string[] = [];
  private doDepth = 0;
  private procedureScope: Procedure['kind'] = 'sub';

  constructor(private readonly tokens: Token[]) {}

  parse(): Program {
    const procedures = new Map<string, Procedure>();
    this.separators();
    let explicit = false;
    while (this.at('attribute', 'option')) {
      if (this.match('attribute')) { this.attribute(); continue; }
      this.expect('option');
      if (this.match('explicit')) explicit = true;
      else { this.expect('private'); this.expect('module'); }
      this.end();
    }
    while (this.peek().kind !== 'eof') {
      if (this.match('attribute')) { this.attribute(); continue; }
      const privateScope = this.match('private');
      if (!privateScope) this.match('public');
      const kind = this.match('function') ? 'function' : (this.expect('sub'), 'sub');
      this.procedureScope = kind;
      const name = this.word();
      const parameters = this.parameters();
      const declaration = kind === 'function' ? { kind, returnType: this.scalarType() } as const : { kind } as const;
      this.end();
      const body = this.block('end');
      this.expect('end');
      this.expect(kind);
      this.end();
      if (procedures.has(name)) this.fail(`Duplicate procedure "${name}".`);
      procedures.set(name, { ...declaration, private: privateScope, parameters, body });
    }
    if (!procedures.size) this.fail('Enter a Sub or Function procedure.');
    return { explicit, procedures };
  }

  private scalarType(): ScalarType {
    const type = this.match('as') ? this.word() : 'variant';
    if (!scalarTypes.has(type)) this.fail(`Unsupported variable type "${type}".`);
    return type as ScalarType;
  }

  private parameters(): Parameter[] {
    const parameters: Parameter[] = [];
    if (!this.match('(') || this.match(')')) return parameters;
    const names = new Set<string>();
    do {
      const optional = this.match('optional');
      if (!optional && parameters.at(-1)?.optional) this.fail('Required parameters must come before optional parameters.');
      const byRef = !this.match('byval');
      if (byRef) this.match('byref');
      const name = this.word();
      if (names.has(name)) this.fail(`Duplicate parameter "${name}".`);
      names.add(name);
      const type = this.scalarType();
      let defaultValue: Value | undefined;
      if (optional && this.match('=')) {
        const expression = this.expression();
        if (expression.kind === 'literal') defaultValue = expression.value;
        else if (expression.kind === 'unary' && ['+', '-'].includes(expression.operator)
          && expression.value.kind === 'literal' && typeof expression.value.value === 'number') {
          defaultValue = expression.value.value * (expression.operator === '-' ? -1 : 1);
        } else this.fail('Use a constant value for an optional argument.');
      }
      parameters.push({ name, type, optional, byRef, defaultValue });
    } while (this.match(','));
    this.expect(')');
    return parameters;
  }

  private attribute() {
    this.word();
    while (this.match('.')) this.word();
    this.expect('=');
    if (!['text', 'number'].includes(this.peek().kind) && !this.at('true', 'false')) {
      this.fail('Expected a VBA module attribute value.');
    }
    this.cursor++;
    this.end();
  }

  private peek() { return this.tokens[this.cursor]; }
  private at(...words: string[]) {
    const token = this.peek();
    return (token.kind === 'word' || token.kind === 'symbol') && words.includes(token.text);
  }
  private match(...words: string[]) {
    if (!this.at(...words)) return false;
    this.cursor++;
    return true;
  }
  private expect(word: string) {
    if (!this.match(word)) this.fail(`Expected "${word}".`);
  }
  private word() {
    const token = this.peek();
    if (token.kind !== 'word') this.fail('Expected a name.');
    this.cursor++;
    return token.text;
  }
  private fail(message: string): never { throw new Error(`Line ${this.peek().line}: ${message}`); }
  private separators() { while (this.peek().kind === 'end') this.cursor++; }
  private end() {
    if (this.peek().kind !== 'eof' && this.peek().kind !== 'end') this.fail('Expected the end of the statement.');
    this.separators();
  }
  private block(...stop: string[]): Statement[] {
    this.enter();
    try {
      const body: Statement[] = [];
      while (!this.at(...stop) && this.peek().kind !== 'eof') {
        if (this.match('attribute')) this.attribute();
        else {
          body.push(this.statement());
          this.end();
        }
      }
      return body;
    } finally {
      this.depth--;
    }
  }
  private enter() {
    if (this.depth >= 100) this.fail('Macro nesting exceeds 100 levels.');
    this.depth++;
  }
  private test(): Test | undefined {
    if (!this.at('while', 'until')) return undefined;
    const mode = this.match('while') ? 'while' : (this.expect('until'), 'until');
    return { mode, value: this.expression() };
  }

  private statement(): Statement {
    const { line } = this.peek();
    if (this.match('dim')) {
      const variables: { name: string; type: ScalarType }[] = [];
      do {
        const name = this.word();
        variables.push({ name, type: this.scalarType() });
      } while (this.match(','));
      return { line, kind: 'dim', variables };
    }
    if (this.match('if')) {
      const test = this.expression();
      this.expect('then');
      if (this.peek().kind !== 'end') {
        const body = [this.simpleStatement()];
        const fallback = this.match('else') ? [this.simpleStatement()] : [];
        return { line, kind: 'if', branches: [{ test, body }], fallback };
      }
      this.end();
      const branches = [{ test, body: this.block('elseif', 'else', 'end') }];
      while (this.match('elseif')) {
        const test = this.expression();
        this.expect('then');
        this.end();
        branches.push({ test, body: this.block('elseif', 'else', 'end') });
      }
      let fallback: Statement[] = [];
      if (this.match('else')) { this.end(); fallback = this.block('end'); }
      this.expect('end');
      this.expect('if');
      return { line, kind: 'if', branches, fallback };
    }
    if (this.match('for')) {
      const name = this.word();
      this.expect('=');
      const start = this.expression();
      this.expect('to');
      const end = this.expression();
      const step = this.match('step') ? this.expression() : undefined;
      this.end();
      this.forVariables.push(name);
      let body: Statement[];
      try { body = this.block('next'); } finally { this.forVariables.pop(); }
      this.expect('next');
      if (this.peek().kind === 'word' && this.word() !== name) this.fail('Next names a different counter.');
      return { line, kind: 'for', name, start, end, step, body };
    }
    if (this.match('do')) {
      const before = this.test();
      this.end();
      this.doDepth++;
      let body: Statement[];
      try { body = this.block('loop'); } finally { this.doDepth--; }
      this.expect('loop');
      const after = this.test();
      if (before && after) this.fail('Do and Loop cannot both have a condition.');
      return { line, kind: 'do', before, after, body };
    }
    return this.simpleStatement();
  }

  private simpleStatement(): Statement {
    const { line } = this.peek();
    if (this.match('exit')) {
      const scope = this.word();
      if (scope === this.procedureScope || scope === 'for' || scope === 'do') {
        if (scope === this.procedureScope || (scope === 'for' ? this.forVariables.length : this.doDepth)) return { line, kind: 'exit', scope };
      }
      this.fail(`Exit ${scope} has no matching block.`);
    }
    if (this.match('call')) return this.call(line, this.word(), true);
    this.match('let');
    const name = this.word();
    let target: Variable | CellRef = { kind: 'variable', name };
    if (name !== 'cells' && name !== 'range' && name !== 'activecell' && !this.at('=')) {
      const call = this.call(line, name, false);
      if (this.peek().kind === 'end' || this.peek().kind === 'eof' || this.at('else')) {
        return call;
      }
      this.fail('Expected an assignment or a Sub call.');
    }
    if (name === 'cells' || name === 'range' || name === 'activecell') {
      target = this.cell(name);
      if (this.match('.')) {
        const method = this.word();
        if (method !== 'select' && method !== 'clearcontents') this.fail(`Unsupported range method "${method}".`);
        if (this.match('(')) this.expect(')');
        return { line, kind: method === 'select' ? 'select' : 'clear', target };
      }
    }
    this.expect('=');
    return { line, kind: 'assign', target, value: this.expression() };
  }

  private call(line: number, first: string, keyword: boolean): Statement {
    const qualified = this.match('.');
    const name = qualified ? this.word() : first;
    const parenthesized = keyword && this.match('(');
    const atEnd = () => parenthesized ? this.at(')') : this.peek().kind === 'end' || this.peek().kind === 'eof' || this.at('else');
    let args: CallArgument[] = [];
    if (!keyword && this.at('(') && this.tokens[this.cursor + 1].text === ')') this.cursor += 2;
    else if (parenthesized || !keyword) args = this.callArguments(atEnd);
    if (parenthesized) this.expect(')');
    return { line, kind: 'call', name, module: qualified ? first : undefined, args };
  }

  private callArguments(atEnd: () => boolean) {
    const args: CallArgument[] = [];
    if (!atEnd()) {
      do {
        if (atEnd() || this.at(',')) { args.push({}); continue; }
        let name: string | undefined;
        if (this.peek().kind === 'word' && this.tokens[this.cursor + 1].text === ':=') {
          name = this.word();
          this.expect(':=');
        }
        args.push({ name, value: this.expression() });
      } while (this.match(','));
    }
    return args;
  }

  private arguments() {
    this.expect('(');
    const args: Expression[] = [];
    if (!this.at(')')) {
      do { args.push(this.expression()); } while (this.match(','));
    }
    this.expect(')');
    return args;
  }
  private cell(addressType: CellRef['addressType']): CellRef {
    const args = addressType === 'activecell' ? [] : this.arguments();
    if (args.length !== (addressType === 'cells' ? 2 : addressType === 'range' ? 1 : 0)) this.fail(`Invalid ${addressType} argument count.`);
    let property: CellProperty = 'value';
    if (this.at('.')) {
      const next = this.tokens[this.cursor + 1].text;
      if (next === 'value' || next === 'value2' || next === 'formula' || next === 'formular1c1') {
        this.cursor += 2;
        property = next;
      }
    }
    return { kind: 'cell', addressType, args, property };
  }

  private expression(minimum = 1): Expression {
    this.enter();
    try {
      let left = this.factor();
      while (this.at(this.peek().text) && Object.hasOwn(precedence, this.peek().text) && precedence[this.peek().text] >= minimum) {
        const operator = this.tokens[this.cursor++].text;
        left = { kind: 'binary', operator, left, right: this.expression(precedence[operator] + 1) };
      }
      return left;
    } finally {
      this.depth--;
    }
  }

  private factor(): Expression {
    const token = this.peek();
    if (this.match('not', '+', '-')) {
      return { kind: 'unary', operator: token.text, value: this.expression(token.text === 'not' ? 3 : 9) };
    }
    if (this.match('(')) {
      const value = this.expression();
      this.expect(')');
      return { kind: 'group', value };
    }
    if (token.kind === 'text' || token.kind === 'number') {
      this.cursor++;
      const value = token.kind === 'number' ? Number(token.text) : token.text;
      if (typeof value === 'number' && !Number.isFinite(value)) this.fail('Number is outside the supported range.');
      return { kind: 'literal', value };
    }
    const name = this.word();
    if (name === 'true' || name === 'false') return { kind: 'literal', value: name === 'true' };
    if (name === 'empty') return { kind: 'literal', value: null };
    if (name === 'cells' || name === 'range' || name === 'activecell') return this.cell(name);
    const module = this.match('.') ? name : undefined;
    const member = module ? this.word() : name;
    if (module || this.at('(')) {
      this.expect('(');
      const args = this.callArguments(() => this.at(')'));
      this.expect(')');
      return { kind: 'function', name: member, module, args };
    }
    return { kind: 'variable', name };
  }
}

export function parseVba(source: string): Program {
  if (source.length > 65_536) throw new Error('VBA source must be at most 65,536 characters.');
  return new Parser(tokenize(source)).parse();
}

export function publicProcedureNames(source: string): Set<string> {
  // Discover declarations without parsing unrelated VBA statements.
  const headers = /^[ \t]*(?:public[ \t]+)?(?:static[ \t]+)?(?:sub|function)[ \t]+([a-z_][a-z\d_]*)\b/gim;
  return new Set(Array.from(source.matchAll(headers), ([, name]) => name.toLowerCase()));
}

export function isProcedureName(name: string): boolean {
  return /^[a-z_][a-z\d_]*$/i.test(name);
}
