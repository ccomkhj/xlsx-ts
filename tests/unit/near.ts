import { expect } from 'vitest';

/** Deep comparison with a relative tolerance for numbers. */
export function near(got: unknown, want: unknown, tol = 1e-12): void {
  if (Array.isArray(want)) {
    expect(got).toHaveLength(want.length);
    want.forEach((w, i) => near((got as unknown[])[i], w, tol));
  } else if (typeof want === 'number' && typeof got === 'number') {
    // documented values are printed with up to 15 significant digits
    const ok = Math.abs(got - want) <= Math.max(tol * Math.abs(want), 1e-300) || (want === 0 && Math.abs(got) < 1e-12);
    if (!ok) expect(got).toBe(want);
  } else expect(got).toEqual(want);
}
