import type { Measured, SolverSetup } from './model';
import type { Bound, Candidate } from './linear';

type Trial = { values: number[]; violation: number; feasible: boolean; cost: number };

export function constraintViolation({ left, right, relation }: Measured['activities'][number]) {
  const difference = left - right;
  return relation === '<=' ? Math.max(0, difference) : relation === '>=' ? Math.max(0, -difference) : Math.abs(difference);
}

export function score(setup: SolverSetup, result: Measured) {
  const errors = result.activities.map(constraintViolation);
  if (setup.direction === 'target') errors.push(Math.abs(result.objective - setup.target));
  return {
    violation: errors.reduce((sum, error) => sum + error, 0),
    feasible: errors.every(error => error <= setup.tolerance),
    cost: setup.direction === 'target' ? 0 : setup.direction === 'max' ? -result.objective : result.objective,
  };
}
const better = (candidate: Trial, prior: Trial) => candidate.feasible !== prior.feasible ? candidate.feasible
  : !candidate.feasible && candidate.violation !== prior.violation ? candidate.violation < prior.violation
    : candidate.cost < prior.cost;

export async function searchSolver(
  setup: SolverSetup,
  original: number[],
  domains: Bound[],
  groups: number[][],
  evaluate: (values: number[]) => Promise<Measured | null>,
): Promise<Candidate> {
  if (domains.some(bound => (bound.integer ? Math.ceil(bound.lower) : bound.lower) > (bound.integer ? Math.floor(bound.upper) : bound.upper))) {
    return { status: 'infeasible' };
  }
  const end = performance.now() + setup.seconds * 1000;
  const seed = 4_396_375;
  let state = seed;
  const random = () => { state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0; return state / 4_294_967_296; };
  const size = original.length;
  const widths = domains.map(({ lower, upper }, i) => Number.isFinite(upper - lower)
    ? Math.max(1, (upper - lower) / 4) : Math.max(1, Math.abs(original[i]) / 2));
  const cache = new Map<string, Trial>();
  let best: Trial | undefined;

  function project(point: number[]) {
    const values = point.map((value, i) => {
      const { integer, lower, upper } = domains[i];
      return integer ? Math.max(Math.ceil(lower), Math.min(Math.floor(upper), Math.round(value)))
        : Math.max(lower, Math.min(upper, value));
    });
    // Preserve stable rank for ties so a trial with a permutation constraint is repeatable.
    for (const group of groups) {
      const sorted = [...group].sort((a, b) => values[a] - values[b]);
      sorted.forEach((index, i) => { values[index] = i + 1; });
    }
    return values;
  }

  async function trial(point: number[]): Promise<Trial> {
    const values = project(point);
    const key = JSON.stringify(values);
    const previous = cache.get(key);
    if (previous) return previous;
    if (!values.every(Number.isFinite)) return { values, feasible: false, violation: Infinity, cost: Infinity };
    const result = await evaluate(values);
    const measured = { values, ...(result ? score(setup, result) : { feasible: false, violation: Infinity, cost: Infinity }) };
    // Overlapping permutation groups and bounds can conflict. Always verify the projected values.
    const domainsOk = values.every((value, index) => value >= domains[index].lower && value <= domains[index].upper);
    const groupsOk = groups.every(group => new Set(group.map(index => values[index])).size === group.length
      && group.every(index => values[index] >= 1 && values[index] <= group.length));
    if (!domainsOk || !groupsOk) { measured.feasible = false; measured.violation = Infinity; }
    cache.set(key, measured);
    if (!best || better(measured, best)) best = measured;
    return measured;
  }

  const available = () => performance.now() < end && cache.size < 1600;
  const reached = () => setup.direction === 'target' && best?.feasible;
  const start = await trial(original);
  const center = original.map((value, i) => {
    const { lower, upper } = domains[i];
    return Number.isFinite(lower) && Number.isFinite(upper) ? lower / 2 + upper / 2 : value + widths[i];
  });
  if (!reached()) await trial(center);

  if (setup.method === 'evolutionary' && !reached()) {
    const population = [start, best ?? start];
    const count = Math.max(10, Math.min(48, size * 4));
    while (population.length < count && available()) {
      population.push(await trial(original.map((value, i) => {
        const { lower, upper } = domains[i];
        return Number.isFinite(lower) && Number.isFinite(upper) ? lower + random() * (upper - lower)
          : value + (2 * random() - 1) * widths[i] * 8;
      })));
    }
    let stableGenerations = 0;
    for (let generation = 0; generation < 80 && stableGenerations < 12 && available() && !reached(); generation++) {
      const before = best;
      for (const [i, member] of population.entries()) {
        if (!available() || reached()) break;
        const pick = () => population[Math.floor(random() * population.length)].values;
        const a = pick(), b = pick(), c = pick();
        const forced = Math.floor(random() * size);
        const child = await trial(member.values.map((value, j) => random() < 0.8 || j === forced ? a[j] + 0.75 * (b[j] - c[j]) : value));
        if (better(child, member)) population[i] = child;
      }
      stableGenerations = best?.feasible && before?.feasible && Math.abs(before.cost - best.cost) <= setup.tolerance
        ? stableGenerations + 1 : 0;
    }
  }

  // Refine locally in coordinate directions and paired directions for equality-constrained problems.
  let step = 1;
  for (let iteration = 0; iteration < 120 && available() && !reached(); iteration++) {
    const previous = best ?? start;
    let moved = false;
    const directions = size <= 8 ? [...domains.keys()] : [iteration % size, (iteration + 1) % size];
    for (const i of directions) {
      if (!available() || reached()) break;
      const base = best ?? start;
      for (const sign of [1, -1]) {
        const point = [...base.values];
        const change = domains[i].integer ? Math.max(1, Math.round(step * widths[i])) : step * widths[i];
        point[i] += sign * change;
        if (better(await trial(point), base)) { moved = true; break; }
      }
    }
    if (!moved && size > 1 && size <= 12) {
      const base = best ?? start;
      for (const i of directions) for (let j = i + 1; j < size && !moved && available(); j++) {
        for (const [a, b] of [[1, -1], [-1, 1], [1, 1], [-1, -1]]) {
          const point = [...base.values];
          point[i] += a * step * widths[i];
          point[j] += b * step * widths[j];
          if (better(await trial(point), base)) { moved = true; break; }
        }
      }
    }
    if ((best ?? start) !== previous) {
      step = Math.min(step * 1.2, 64);
    } else {
      step *= 0.5;
      if (step * Math.max(...widths) <= setup.tolerance / 2) break;
    }
  }
  return best?.feasible ? { status: 'feasible', values: best.values } : { status: 'limit' };
}
