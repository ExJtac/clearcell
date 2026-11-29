import { parseVba, publicProcedureNames, type CallArgument, type CellRef, type Expression, type Parameter, type Program, type ScalarType, type Statement, type Value } from './parser';
import { translateR1C1 } from './r1c1';

import type { WorksheetWrite as MacroWrite } from '../worksheet-writes';

type Cell = { row: number; column: number };
export type SheetInput = {
  rows: number;
  columns: number;
  activeCell?: Cell;
  read: (row: number, column: number) => { value: Value; formula?: string };
};
type Local = { type: ScalarType; value: Value; missing?: boolean };
type MacroModule = { name: string; readSource: () => string };
export type MacroSource = string | { entry: string; modules: readonly MacroModule[] };
type LoadedModule = { definition: MacroModule; source?: string; publicProcedures?: Set<string>; program?: Program };
type Exit = 'sub' | 'function' | 'for' | 'do';
const maxWork = 30_000;
const maxWrites = 10_000;
const numberText = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;

function numeric(value: Value): number {
  if (value === null) return 0;
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? -1 : 0;
  if (numberText.test(value.trim())) {
    const parsed = Number(value);
    if (Number.isFinite(parsed)) return parsed;
  }
  throw new Error('Type mismatch: expected a number.');
}

function logical(value: Value): boolean {
  if (typeof value === 'string' && /^(true|false)$/i.test(value)) return value.toLowerCase() === 'true';
  return numeric(value) !== 0;
}

function display(value: Value): string {
  if (value === null) return '';
  if (value === true || value === false) return value ? 'True' : 'False';
  return String(value);
}

function roundEven(value: number): number {
  const floor = Math.floor(value);
  return value - floor === 0.5 ? (floor % 2 === 0 ? floor : floor + 1) : Math.round(value);
}

function checkedInteger(value: Value, min: number, max: number): number {
  const number = roundEven(numeric(value));
  if (number < min || number > max || !Number.isInteger(number)) throw new Error('Integer overflow.');
  return number;
}

function coerce(type: ScalarType, value: Value): Value {
  switch (type) {
    case 'variant': return value;
    case 'string': return display(value);
    case 'double': return numeric(value);
    case 'single': return finite(Math.fround(numeric(value)));
    case 'integer': return checkedInteger(value, -32_768, 32_767);
    case 'long': return checkedInteger(value, -2_147_483_648, 2_147_483_647);
    case 'boolean': return logical(value);
  }
}

function finite(value: number): number {
  if (!Number.isFinite(value)) throw new Error('Numeric overflow.');
  return value;
}

function vbaCompare(left: Value, right: Value) {
  // Empty assumes the type of the other value. Variant strings sort after numbers.
  const a = left === null ? typeof right === 'string' ? '' : 0 : left;
  const b = right === null ? typeof a === 'string' ? '' : 0 : right;
  if (typeof a === 'string' && typeof b === 'string') return a === b ? 0 : a < b ? -1 : 1;
  if (typeof a === 'string' || typeof b === 'string') return typeof a === 'string' ? 1 : -1;
  return Math.sign(numeric(a) - numeric(b));
}

function binary(operator: string, a: Value, b: Value): Value {
  switch (operator) {
    case '&': return display(a) + display(b);
    case '+': return typeof a === 'string' && typeof b === 'string' ? a + b : finite(numeric(a) + numeric(b));
    case '-': return finite(numeric(a) - numeric(b));
    case '*': return finite(numeric(a) * numeric(b));
    case '^': return finite(numeric(a) ** numeric(b));
    case '/': {
      const divisor = numeric(b);
      if (!divisor) throw new Error('Division by zero.');
      return finite(numeric(a) / divisor);
    }
    case '\\': case 'mod': {
      const divisor = checkedInteger(b, -2_147_483_648, 2_147_483_647);
      if (!divisor) throw new Error('Division by zero.');
      const dividend = checkedInteger(a, -2_147_483_648, 2_147_483_647);
      return operator === '\\' ? Math.trunc(dividend / divisor) : dividend % divisor;
    }
    case 'and': case 'or': {
      if (typeof a === 'boolean' && typeof b === 'boolean') return operator === 'and' ? a && b : a || b;
      const x = checkedInteger(a, -2_147_483_648, 2_147_483_647);
      const y = checkedInteger(b, -2_147_483_648, 2_147_483_647);
      return operator === 'and' ? x & y : x | y;
    }
    case '=': return vbaCompare(a, b) === 0;
    case '<>': return vbaCompare(a, b) !== 0;
    case '<': return vbaCompare(a, b) < 0;
    case '>': return vbaCompare(a, b) > 0;
    case '<=': return vbaCompare(a, b) <= 0;
    case '>=': return vbaCompare(a, b) >= 0;
    default: throw new Error(`Unsupported operator "${operator}".`);
  }
}

const builtins: Record<string, (value: Value, digits?: Value) => Value> = {
  abs: value => Math.abs(numeric(value)),
  cbool: logical,
  cdbl: numeric,
  cint: value => coerce('integer', value),
  clng: value => coerce('long', value),
  cstr: display,
  isempty: value => value === null,
  isnumeric(value) {
    if (value === null || typeof value === 'boolean') return false;
    try { numeric(value); return true; } catch { return false; }
  },
  lcase: value => display(value).toLowerCase(),
  len: value => display(value).length,
  round(value, digits) {
    const places = digits === undefined ? 0 : checkedInteger(digits, 0, 15);
    const exponent = 10 ** places;
    return finite(roundEven(numeric(value) * exponent) / exponent);
  },
  trim: value => display(value).replace(/^ +| +$/g, ''),
  ucase: value => display(value).toUpperCase(),
};

function parseAddress(address: string): Cell {
  const match = /^\$?([a-z]{1,3})\$?([1-9]\d{0,6})$/i.exec(address);
  if (!match) throw new Error(`Invalid cell address "${address}".`);
  const column = [...match[1].toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
  return { row: Number(match[2]) - 1, column: column - 1 };
}

export function runVba(source: MacroSource, procedure: string, sheet: SheetInput) {
  const definitions = typeof source === 'string' ? [{ name: '', readSource: () => source }] : source.modules;
  const modules = new Map<string, LoadedModule>();
  for (const definition of definitions) {
    const key = definition.name.toLowerCase();
    if (modules.has(key)) throw new Error(`Duplicate VBA module "${definition.name}".`);
    modules.set(key, { definition });
  }
  function requireModule(name: string): LoadedModule {
    const module = modules.get(name.toLowerCase());
    if (!module) throw new Error(`VBA module "${name}" was not found.`);
    return module;
  }
  const entry = requireModule(typeof source === 'string' ? '' : source.entry);

  const writes = new Map<string, MacroWrite>();
  const callStack: { name: string; module: LoadedModule; program: Program }[] = [];
  let remaining = maxWork;
  let selection: [Cell, Cell] | undefined;

  function tick(amount = 1) {
    remaining -= amount;
    if (remaining < 0) throw new Error(`Macro exceeded its ${maxWork.toLocaleString('en-US')}-operation limit.`);
  }

  function validate(cell: Cell) {
    if (!Number.isSafeInteger(cell.row) || cell.row < 0 || cell.row >= sheet.rows
      || !Number.isSafeInteger(cell.column) || cell.column < 0 || cell.column >= sheet.columns) {
      throw new Error('Cell address is outside the active worksheet.');
    }
    return cell;
  }

  function cells(ref: CellRef, locals: Map<string, Local>): [Cell, Cell] {
    if (ref.addressType === 'activecell') {
      const cell = validate(selection?.[0] ?? sheet.activeCell ?? { row: 0, column: 0 });
      return [cell, cell];
    }
    if (ref.addressType === 'cells') {
      const [row, column] = ref.args.map(arg => numeric(evaluate(arg, locals)) - 1);
      const cell = validate({ row, column });
      return [cell, cell];
    }
    const address = evaluate(ref.args[0], locals);
    if (typeof address !== 'string') throw new Error('Range requires an A1 address.');
    const parts = address.trim().split(':');
    if (parts.length > 2) throw new Error('Only a contiguous Range is supported.');
    const a = validate(parseAddress(parts[0]));
    const b = parts.length === 2 ? validate(parseAddress(parts[1])) : a;
    return [{ row: Math.min(a.row, b.row), column: Math.min(a.column, b.column) },
      { row: Math.max(a.row, b.row), column: Math.max(a.column, b.column) }];
  }

  function localValue(locals: Map<string, Local>, name: string): Local {
    const found = locals.get(name);
    if (found) return found;
    if (callStack.at(-1)?.program.explicit) throw new Error(`Variable "${name}" is undeclared.`);
    const local: Local = { type: 'variant', value: null };
    locals.set(name, local);
    return local;
  }

  function evaluate(expression: Expression, locals: Map<string, Local>): Value {
    tick();
    switch (expression.kind) {
      case 'literal': return expression.value;
      case 'group': return evaluate(expression.value, locals);
      case 'variable': return localValue(locals, expression.name).value;
      case 'function': {
        const { name, module, args } = expression;
        const localProcedure = callStack.at(-1)?.program.procedures.has(name);
        if (module || localProcedure || !Object.hasOwn(builtins, name) && name !== 'ismissing') return run(name, module, args, locals, 'function');
        if ((args.length !== 1 && !(name === 'round' && args.length === 2)) || args.some(arg => arg.name || !arg.value)) {
          throw new Error(`Invalid arguments for "${name}".`);
        }
        const first = args[0].value!;
        if (name === 'ismissing') return first.kind === 'variable' && localValue(locals, first.name).missing === true;
        const second = args[1]?.value;
        return builtins[name](evaluate(first, locals), second === undefined ? undefined : evaluate(second, locals));
      }
      case 'binary': return binary(expression.operator, evaluate(expression.left, locals), evaluate(expression.right, locals));
      case 'unary': {
        const value = evaluate(expression.value, locals);
        if (expression.operator === 'not') {
          return typeof value === 'boolean' ? !value : ~checkedInteger(value, -2_147_483_648, 2_147_483_647);
        }
        return (expression.operator === '-' ? -1 : 1) * numeric(value);
      }
      case 'cell': {
        if (expression.property === 'formular1c1') throw new Error('Reading FormulaR1C1 is unsupported.');
        const [a, b] = cells(expression, locals);
        if (a.row !== b.row || a.column !== b.column) throw new Error('Reading a multi-cell Range as a scalar is unsupported.');
        const staged = writes.get(`${a.row}:${a.column}`);
        if (staged) {
          if (staged.kind === 'value') return staged.value;
          if (expression.property === 'formula') return staged.formula;
          throw new Error('A newly assigned formula has not been calculated yet.');
        }
        const cell = sheet.read(a.row, a.column);
        return expression.property === 'formula' ? cell.formula ?? cell.value : cell.value;
      }
    }
  }

  function write(target: CellRef, value: Value, locals: Map<string, Local>) {
    const [first, last] = cells(target, locals);
    const count = (last.row - first.row + 1) * (last.column - first.column + 1);
    if (count > maxWrites) throw new Error(`A macro can change at most ${maxWrites.toLocaleString('en-US')} cells.`);
    tick(count);
    if (typeof value === 'string' && value.length > 32_767) throw new Error('A cell can contain at most 32,767 characters.');
    for (let row = first.row; row <= last.row; row++) {
      for (let column = first.column; column <= last.column; column++) {
        let change: MacroWrite = { row, column, kind: 'value', value };
        if ((target.property === 'formula' || target.property === 'formular1c1') && typeof value === 'string') {
          if (value.startsWith('=')) {
            const formula = target.property === 'formular1c1' ? translateR1C1(value, row, column) : value;
            change = { row, column, kind: 'formula', formula };
          } else if (numberText.test(value.trim()) && Number.isFinite(Number(value))) {
            change.value = Number(value);
          }
        }
        writes.set(`${row}:${column}`, change);
        if (writes.size > maxWrites) throw new Error(`A macro can change at most ${maxWrites.toLocaleString('en-US')} cells.`);
      }
    }
  }

  function execute(body: Statement[], locals: Map<string, Local>): Exit | undefined {
    for (const statement of body) {
      try {
        const result = executeStatement(statement, locals);
        if (result) return result;
      } catch (error) {
        if (error instanceof Error && /^Line \d+:/.test(error.message)) throw error;
        throw new Error(`Line ${statement.line}: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
    return undefined;
  }

  function executeStatement(statement: Statement, locals: Map<string, Local>): Exit | undefined {
    tick();
    const value = (expression: Expression) => evaluate(expression, locals);
    switch (statement.kind) {
      case 'dim':
        // Declarations are processed at procedure entry, including those inside control blocks.
        return;
      case 'assign': {
        const evaluated = value(statement.value);
        if (statement.target.kind === 'cell') write(statement.target, evaluated, locals);
        else {
          const local = localValue(locals, statement.target.name);
          local.value = coerce(local.type, evaluated);
          local.missing = false;
        }
        return;
      }
      case 'clear': write(statement.target, null, locals); return;
      case 'select': selection = cells(statement.target, locals); return;
      case 'exit': return statement.scope;
      case 'call': run(statement.name, statement.module, statement.args, locals); return;
      case 'if': {
        const chosen = statement.branches.find(branch => logical(value(branch.test)));
        return execute(chosen?.body ?? statement.fallback, locals);
      }
      case 'for': {
        const counter = localValue(locals, statement.name);
        const start = numeric(value(statement.start));
        const end = numeric(value(statement.end));
        const step = statement.step === undefined ? 1 : numeric(value(statement.step));
        if (!step) throw new Error('For Step must be nonzero.');
        counter.value = coerce(counter.type, start);
        counter.missing = false;
        const within = () => step > 0 ? numeric(counter.value) <= end : numeric(counter.value) >= end;
        while (within()) {
          tick();
          const exit = execute(statement.body, locals);
          if (exit === 'for') break;
          if (exit) return exit;
          const previous = numeric(counter.value);
          const next = coerce(counter.type, finite(previous + step));
          if (numeric(next) === previous) throw new Error('For counter did not advance.');
          counter.value = next;
        }
        return;
      }
      case 'do': {
        const passes = (check: NonNullable<typeof statement.before>) => logical(value(check.value)) === (check.mode === 'while');
        while (!statement.before || passes(statement.before)) {
          tick();
          const exit = execute(statement.body, locals);
          if (exit === 'do') break;
          if (exit) return exit;
          if (statement.after && !passes(statement.after)) break;
        }
        return;
      }
    }
  }

  function declare(body: Statement[], locals: Map<string, Local>) {
    for (const statement of body) {
      if (statement.kind === 'dim') {
        for (const variable of statement.variables) {
          if (locals.has(variable.name)) throw new Error(`Line ${statement.line}: duplicate declaration "${variable.name}".`);
          locals.set(variable.name, { type: variable.type, value: coerce(variable.type, null) });
        }
      } else if (statement.kind === 'if') {
        statement.branches.forEach(branch => declare(branch.body, locals));
        declare(statement.fallback, locals);
      } else if (statement.kind === 'for' || statement.kind === 'do') {
        declare(statement.body, locals);
      }
    }
  }

  function read(module: LoadedModule): string {
    return module.source ??= module.definition.readSource();
  }

  function compile(module: LoadedModule): Program {
    return module.program ??= parseVba(read(module));
  }

  function resolve(name: string, caller: LoadedModule, qualifier: string | undefined, kind: 'sub' | 'function'): LoadedModule {
    if (qualifier) return requireModule(qualifier);
    if (compile(caller).procedures.has(name)) return caller;
    let match: LoadedModule | undefined;
    for (const candidate of modules.values()) {
      if (candidate === caller) continue;
      const exported = candidate.publicProcedures ??= publicProcedureNames(read(candidate));
      if (!exported.has(name)) continue;
      if (match) throw new Error(`${kind === 'function' ? 'Function' : 'Sub'} "${name}" is ambiguous. Specify its module name.`);
      match = candidate;
    }
    return match ?? caller;
  }

  function bindParameters(heading: string, parameters: Parameter[], args: CallArgument[], callerLocals: Map<string, Local>) {
    const bound = new Map<string, Local>();
    const supplied = new Set<string>();
    let named = false;
    let position = 0;
    for (const argument of args) {
      if (!argument.name && named) throw new Error('Positional arguments must come before named arguments.');
      const parameter = argument.name
        ? parameters.find(param => param.name === argument.name)
        : parameters[position++];
      if (!parameter) throw new Error(argument.name ? `${heading} has no parameter "${argument.name}".` : `${heading} received too many arguments.`);
      if (supplied.has(parameter.name)) throw new Error(`Parameter "${parameter.name}" was supplied more than once.`);
      supplied.add(parameter.name);
      named ||= Boolean(argument.name);
      const expression = argument.value;
      if (!expression) continue;
      if (parameter.byRef && expression.kind === 'variable') {
        const local = localValue(callerLocals, expression.name);
        if (local.type !== parameter.type) throw new Error(`ByRef argument "${parameter.name}" must have type ${parameter.type}.`);
        bound.set(parameter.name, local);
      } else {
        bound.set(parameter.name, { type: parameter.type, value: coerce(parameter.type, evaluate(expression, callerLocals)) });
      }
    }
    for (const parameter of parameters) {
      if (bound.has(parameter.name)) continue;
      if (!parameter.optional) throw new Error(`${heading} requires argument "${parameter.name}".`);
      bound.set(parameter.name, {
        type: parameter.type, value: coerce(parameter.type, parameter.defaultValue ?? null),
        missing: parameter.type === 'variant' && parameter.defaultValue === undefined,
      });
    }
    return bound;
  }

  function run(name: string, qualifier?: string, args: CallArgument[] = [], callerLocals = new Map<string, Local>(), kind: 'sub' | 'function' = 'sub'): Value {
    const key = name.toLowerCase();
    const caller = callStack.at(-1)?.module;
    const module = caller ? resolve(key, caller, qualifier, kind) : entry;
    try {
      const program = compile(module);
      const procedure = program.procedures.get(key);
      if (!procedure) throw new Error(kind === 'function' ? `Unsupported VBA function "${name}".` : `Sub "${name}" was not found.`);
      const heading = `${procedure.kind === 'function' ? 'Function' : 'Sub'} "${name}"`;
      if (kind === 'function' && procedure.kind !== 'function') throw new Error(`${heading} has no return value.`);
      if (!caller && procedure.kind !== 'sub') throw new Error('Choose a Sub as the macro entry point.');
      if (procedure.private && caller && module !== caller) throw new Error(`${heading} is private to its module.`);
      if (callStack.length >= 50 || callStack.some(frame => frame.module === module && frame.name === key)) {
        throw new Error('Recursive or excessively nested VBA calls are unsupported.');
      }
      const locals = bindParameters(heading, procedure.parameters, args, callerLocals);
      const result = procedure.kind === 'function' ? { type: procedure.returnType, value: coerce(procedure.returnType, null) } : undefined;
      if (result) {
        if (locals.has(key)) throw new Error(`The return variable "${name}" duplicates a parameter name.`);
        locals.set(key, result);
      }
      callStack.push({ name: key, module, program });
      try {
        declare(procedure.body, locals);
        execute(procedure.body, locals);
        return result?.value ?? null;
      } finally {
        callStack.pop();
      }
    } catch (reason) {
      if (module === caller || !module.definition.name || !(reason instanceof Error)) throw reason;
      if (reason.message.includes(' [VBA module ')) throw reason;
      throw new Error(`${reason.message} [VBA module ${module.definition.name}]`, { cause: reason });
    }
  }

  run(procedure);
  return { writes: [...writes.values()], selection };
}
