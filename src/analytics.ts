export type Scalar = string | number | boolean | null;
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
