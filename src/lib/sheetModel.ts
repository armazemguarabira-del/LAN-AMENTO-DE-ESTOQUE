import type { CellTuple, Sheet, SheetRaw } from '../types';
import { pRange, pRef } from './refs';

export const cellKey = (r: number, c: number) => r + ',' + c;

/** Recalcula os eixos acumulados (posição X das colunas / Y das linhas). */
export function axes(s: Sheet, fromC: number, fromR: number): void {
  const cw = (c: number) => {
    const d = s.cw[c];
    return d ? (d[1] ? 0 : d[0] || s.dcw) : s.dcw;
  };
  const rh = (r: number) => {
    const d = s.rh[r];
    return d ? (d[1] ? 0 : d[0] || s.drh) : s.drh;
  };
  if (fromC === 1) s.X = [0, 0];
  for (let c = Math.max(fromC, 1); c <= s.nc; c++) s.X[c + 1] = s.X[c] + cw(c);
  if (fromR === 1) s.Y = [0, 0];
  for (let r = Math.max(fromR, 1); r <= s.nr; r++) s.Y[r + 1] = s.Y[r] + rh(r);
}

/** Transforma o JSON bruto de uma aba em uma aba pronta para desenhar. */
export function prepareSheet(raw: SheetRaw, i: number): Sheet {
  const s = raw as unknown as Sheet;
  s.i = i;
  s.R = [];
  for (const r in s.cells) {
    const a: CellTuple[] = [];
    for (const t of s.cells[r]) a[t[0]] = t;
    s.R[+r] = a;
  }
  let maxCol = s.maxc || 0;
  let maxRow = s.maxr || 0;
  for (const d of s.dr || []) {
    if (d.f) {
      maxCol = Math.max(maxCol, (d.f[0] || 0) + 1);
      maxRow = Math.max(maxRow, (d.f[2] || 0) + 1);
    }
    if (d.t) {
      maxCol = Math.max(maxCol, (d.t[0] || 0) + 1);
      maxRow = Math.max(maxRow, (d.t[2] || 0) + 1);
    }
  }
  s.nc = Math.max(maxCol + 3, 26);
  s.nr = Math.max(maxRow + 30, 100);
  s.drh = Math.max(s.drh, 20);
  axes(s, 1, 1);

  s.M = new Map();
  s.MC = new Set();
  s.ML = [];
  for (const m of s.mg) {
    const g = pRange(m);
    if (!g) continue;
    const o = { c1: g[0], r1: g[1], c2: g[2], r2: g[3] };
    s.ML.push(o);
    s.M.set(g[1] * 100000 + g[0], o);
    for (let r = g[1]; r <= g[3]; r++) {
      for (let c = g[0]; c <= g[2]; c++) if (r !== g[1] || c !== g[0]) s.MC.add(r * 100000 + c);
    }
  }

  s.fr = 0;
  s.fc = 0;
  if (s.fz) {
    const f = pRef(s.fz);
    if (f) {
      s.fc = f[0] - 1;
      s.fr = f[1] <= 60 ? f[1] - 1 : 0;
    }
  }

  (s as any).cfr = ((raw as any).cf as SheetRaw['cf'])
    .map((d) => ({
      ...d,
      G: d.rg
        .map(pRange)
        .filter((x): x is NonNullable<typeof x> => Boolean(x))
        .map((g) => [g[0], g[1], g[2], Math.min(g[3], s.nr)]),
      cache: null,
    }))
    .sort((a, b) => a.p - b.p);
  return s;
}

/** Amplia a aba quando uma célula fora dos limites é usada. Retorna true se mudou o tamanho. */
export function ensureSize(s: Sheet, r: number, c: number): boolean {
  let changed = false;
  if (c > s.nc) {
    const o = s.nc;
    s.nc = c + 3;
    axes(s, o + 1, Infinity);
    changed = true;
  }
  if (r > s.nr) {
    const o = s.nr;
    s.nr = r + 30;
    axes(s, Infinity, o + 1);
    changed = true;
  }
  return changed;
}

/** Converte o texto digitado em fórmula no formato do HyperFormula. */
export function toFormula(t: string): string {
  t = t.replace(/_xlfn\./gi, '');
  let semi = false;
  let q = false;
  for (const ch of t) {
    if (ch === '"') q = !q;
    if (ch === ';' && !q) {
      semi = true;
      break;
    }
  }
  let o = '';
  q = false;
  for (const ch of t) {
    if (ch === '"') q = !q;
    o += !q && !semi && ch === ',' ? ';' : ch;
  }
  return o.replace(/\b(TRUE|FALSE)\b(?!\()/g, '$1()');
}

/** Converte o texto digitado em valor (número, data, %, booleano ou texto). */
export function parseInput(t: string): string | number | boolean | null {
  if (t === '') return null;
  const u = t.trim();
  if (/^-?\d+([.,]\d+)?$/.test(u)) return +u.replace(',', '.');
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(u)) return +u.replace(/\./g, '').replace(',', '.');
  let m = /^(-?\d+(?:[.,]\d+)?)%$/.exec(u);
  if (m) return +m[1].replace(',', '.') / 100;
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(u);
  if (m) return Math.round(Date.UTC(+m[3], +m[2] - 1, +m[1]) / 864e5) + 25569;
  if (/^verdadeiro$/i.test(u)) return true;
  if (/^falso$/i.test(u)) return false;
  return t;
}
