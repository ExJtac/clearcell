type Sample = { input: number; value: number; error: number };
export type GoalSeekResult = { kind: 'goal-seek'; converged: boolean; best: Sample | null; evaluations: number };

export async function goalSeek(start: number, target: number, evaluate: (input: number) => Promise<number | null>): Promise<GoalSeekResult> {
  if (!Number.isFinite(target) || !Number.isFinite(start)) throw new Error('Goal Seek needs finite numbers.');
  const tolerance = Math.max(1e-10, Math.abs(target) * 1e-10);
  const samples = new Map<number, Sample | null>();
  let best: Sample | null = null;
  let converged = false;
  const finish = (): GoalSeekResult => ({ kind: 'goal-seek', converged, best, evaluations: samples.size });

  async function sample(input: number) {
    if (!Number.isFinite(input) || samples.size >= 85) return null;
    if (samples.has(input)) return samples.get(input)!;
    const value = await evaluate(input);
    const candidate = value !== null && Number.isFinite(value) ? { input, value, error: value - target } : null;
    samples.set(input, candidate);
    if (candidate && (!best || Math.abs(candidate.error) < Math.abs(best.error))) {
      best = candidate;
      converged = Math.abs(candidate.error) <= tolerance;
    }
    return candidate;
  }

  function bracket() {
    const points = [...samples.values()].filter((point): point is Sample => point !== null).sort((a, b) => a.input - b.input);
    let closest: [Sample, Sample] | undefined;
    for (let i = 1; i < points.length; i++) {
      const [left, right] = [points[i - 1], points[i]];
      if ((left.error < 0) === (right.error < 0)) continue;
      if (!closest || Math.abs((left.input + right.input) / 2 - start) < Math.abs((closest[0].input + closest[1].input) / 2 - start)) {
        closest = [left, right];
      }
    }
    return closest;
  }

  async function narrow([initialLeft, initialRight]: [Sample, Sample]) {
    let left = initialLeft;
    let right = initialRight;
    for (let i = 0; i < 55 && !converged && samples.size < 85; i++) {
      const width = right.input - left.input;
      const midpoint = left.input / 2 + right.input / 2;
      const secant = left.input - left.error / (right.error - left.error) * width;
      const input = secant > left.input + width * 0.1 && secant < right.input - width * 0.1 ? secant : midpoint;
      if (input === left.input || input === right.input) break;
      const next = await sample(input) ?? (input !== midpoint ? await sample(midpoint) : null);
      if (!next) break;
      if ((next.error < 0) === (left.error < 0)) left = next;
      else right = next;
    }
  }

  const initial = await sample(start);
  if (converged) return finish();
  const step = Math.max(Math.abs(start) * 0.01, 0.001);
  for (let i = 0; i < 23 && !converged; i++) {
    const offset = step * 4 ** i;
    const forward = await sample(start + offset);
    if (converged) break;
    const backward = await sample(start - offset);
    if (converged) break;
    const bounds = bracket();
    if (bounds) {
      await narrow(bounds);
      return finish();
    }

    const seed = [forward, backward].filter((point): point is Sample => point !== null)
      .sort((a, b) => Math.abs(a.error) - Math.abs(b.error))[0];
    let a = initial;
    let b = seed;
    if (!a || !b || a.error === b.error) continue;
    // Secant steps also approach roots that touch the target without crossing it.
    for (let j = 0; j < 36 && !converged; j++) {
      const input = b.input - b.error * ((b.input - a.input) / (b.error - a.error));
      if (samples.has(input)) break;
      const next = await sample(input);
      if (!next || Math.abs(next.error) > Math.abs(b.error) || next.error === b.error) break;
      const crossing = bracket();
      if (crossing && !converged) { await narrow(crossing); return finish(); }
      a = b;
      b = next;
    }
  }
  return finish();
}
