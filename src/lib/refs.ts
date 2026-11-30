import type { Range4 } from '../types';

export const HW = 46; // largura do cabeçalho das linhas
export const HH = 22; // altura do cabeçalho das colunas

export const colL = (n: number): string => {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = ((n - m - 1) / 26) | 0;
  }
  return s;
};

export const colN = (s: string): number => {
  let n = 0;
  for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
};

export function pRef(a: string): [number, number] | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a);
  return m ? [colN(m[1]), +m[2]] : null;
}

export function pRange(a: string): Range4 | null {
  const p = a.split(':');
  const A = pRef(p[0]);
  const B = pRef(p[1] || p[0]);
  if (A && B) return [Math.min(A[0], B[0]), Math.min(A[1], B[1]), Math.max(A[0], B[0]), Math.max(A[1], B[1])];
  const m = /^\$?([A-Z]+):\$?([A-Z]+)$/.exec(a);
  return m ? [colN(m[1]), 1, colN(m[2]), 1048576] : null;
}

/** Busca binária: maior índice i (1..n) tal que A[i] <= v */
export function bs(A: number[], v: number, n: number): number {
  let lo = 1;
  let hi = n;
  while (lo < hi) {
    const m = (lo + hi + 1) >> 1;
    if (A[m] <= v) lo = m;
    else hi = m - 1;
  }
  return lo;
}
