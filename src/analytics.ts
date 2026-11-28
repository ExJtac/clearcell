export type Scalar = string | number | boolean | null;
export type Aggregate = 'sum' | 'count' | 'average' | 'min' | 'max';

/** Values retain their types in grouping keys: the number 1 is not the text "1". */
export function pivot(rows: Scalar[][], groupColumn: number, valueColumn: number, aggregate: Aggregate): (string | number | boolean)[][] {
  if (!rows.length || groupColumn < 0 || valueColumn < 0 || groupColumn >= rows[0].length || valueColumn >= rows[0].length) throw new Error('Choose valid columns.');
  const groups = new Map<string, { label: Scalar; count: number; values: number[] }>();
  for (const row of rows.slice(1)) {
    const label = row[groupColumn] ?? null;
    const key = JSON.stringify([typeof label, label]);
    const group = groups.get(key) ?? { label, count: 0, values: [] };
    const value = row[valueColumn];
    if (value != null && value !== '') group.count++;
    if (typeof value === 'number' && Number.isFinite(value)) group.values.push(value);
    groups.set(key, group);
  }
  return [[String(rows[0][groupColumn] ?? 'Group'), `${aggregate.toUpperCase()} of ${rows[0][valueColumn] ?? 'Value'}`], ...Array.from(groups.values(), group => {
    const n = group.values;
    let result: number | string = '';
    if (aggregate === 'count') result = group.count;
    else if (aggregate === 'sum') result = n.reduce((a, b) => a + b, 0);
    else if (n.length && aggregate === 'average') result = n.reduce((a, b) => a + b, 0) / n.length;
    else if (n.length) result = n.reduce((a, b) => aggregate === 'min' ? Math.min(a, b) : Math.max(a, b));
    return [group.label ?? '(blank)', result];
  })];
}

export type Transform = 'trim' | 'uppercase' | 'lowercase' | 'numbers' | 'deduplicate' | 'nonempty';
export function transform(rows: Scalar[][], operation: Transform): Scalar[][] {
  if (operation === 'deduplicate') {
    const seen = new Set<string>();
    return rows.filter(row => { const key = JSON.stringify(row); if (seen.has(key)) return false; seen.add(key); return true; });
  }
  if (operation === 'nonempty') return rows.filter(row => row.some(cell => cell !== null && cell !== ''));
  return rows.map(row => row.map(value => {
    if (typeof value !== 'string') return value;
    if (operation === 'trim') return value.trim();
    if (operation === 'uppercase') return value.toUpperCase();
    if (operation === 'lowercase') return value.toLowerCase();
    if (operation === 'numbers' && value.trim() && Number.isFinite(Number(value))) return Number(value);
    return value;
  }));
}

export type AutomationStep = { sheet: string; range: string; action: 'set'; values: (string | number | boolean)[][] } | { sheet: string; range: string; action: 'bold' | 'currency' | 'percent' };
export function parseAutomation(text: string): AutomationStep[] {
  const input: unknown = JSON.parse(text);
  if (!Array.isArray(input) || !input.length) throw new Error('Provide an array of automation steps.');
  for (const step of input) {
    if (!step || typeof step !== 'object' || typeof step.sheet !== 'string' || typeof step.range !== 'string' || !/^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?$/i.test(step.range) || !['set','bold','currency','percent'].includes(step.action)) throw new Error('Each step needs a sheet name, an A1 range, and a supported action.');
    if (step.action === 'set' && (!Array.isArray(step.values) || !step.values.length || !step.values.every((row: unknown) => Array.isArray(row) && row.length && row.every(v => ['string','number','boolean'].includes(typeof v))))) throw new Error('Set steps require a rectangular array of text, numbers, or booleans.');
    if (step.action === 'set' && step.values.some((row: unknown[]) => row.length !== step.values[0].length)) throw new Error('Set values must be rectangular.');
  }
  return input;
}
