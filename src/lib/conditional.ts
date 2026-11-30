import type { CellValue, Range4, Sheet } from '../types';

export interface CfResult {
  bg?: string;
  fc?: string;
  b?: boolean;
}

export type RawGetter = (s: Sheet, r: number, c: number) => CellValue;

export function inG(G: Range4[], r: number, c: number): boolean {
  for (const g of G) if (c >= g[0] && c <= g[2] && r >= g[1] && r <= g[3]) return true;
  return false;
}

/** Formatação condicional: devolve o estilo da primeira regra que casa. */
export function cfx(s: Sheet, r: number, c: number, v: CellValue, raw: RawGetter): CfResult | null {
  for (const rl of s.cfr) {
    if (!inG(rl.G, r, c)) continue;

    if (rl.t === 'cellIs' && rl.op === 'equal') {
      let f: string | number = rl.f[0];
      f = /^"(.*)"$/.test(f) ? f.slice(1, -1) : +f;
      if (v != null && v !== '' && (typeof v === 'string' ? String(f).toLowerCase() === v.toLowerCase() : v === f)) {
        return { bg: rl.bg, fc: rl.fc, b: rl.b };
      }
    } else if (rl.t === 'duplicateValues') {
      if (v == null || v === '') continue;
      if (!rl.cache) {
        const m = new Map<string, number>();
        for (const g of rl.G) {
          for (let rr = g[1]; rr <= Math.min(g[3], s.maxr); rr++) {
            const R = s.R[rr];
            if (!R) continue;
            for (let cc = g[0]; cc <= g[2]; cc++) {
              const x = R[cc];
              if (x) {
                const val = raw(s, rr, cc);
                if (val != null && val !== '') {
                  const k = typeof val + ':' + (typeof val === 'string' ? val.toLowerCase() : val);
                  m.set(k, (m.get(k) || 0) + 1);
                }
              }
            }
          }
        }
        rl.cache = m;
      }
      const key = typeof v + ':' + (typeof v === 'string' ? v.toLowerCase() : v);
      if ((rl.cache.get(key) || 0) > 1) return { bg: rl.bg, fc: rl.fc, b: rl.b };
    } else if (rl.t === 'colorScale' && typeof v === 'number' && rl.cs && rl.cs.c.every(Boolean)) {
      if (!rl.cache) {
        const a: number[] = [];
        for (const g of rl.G) {
          for (let rr = g[1]; rr <= Math.min(g[3], s.maxr); rr++) {
            for (let cc = g[0]; cc <= g[2]; cc++) {
              const x = raw(s, rr, cc);
              if (typeof x === 'number') a.push(x);
            }
          }
        }
        a.sort((p, q) => p - q);
        rl.cache = { a };
      }
      const a: number[] = rl.cache.a;
      if (!a.length) continue;
      const pts = rl.cs.v.map(([t, val]) =>
        t === 'min' ? a[0] : t === 'max' ? a[a.length - 1] : t === 'percentile' ? a[Math.min(a.length - 1, Math.floor((a.length * val) / 100))] : +val,
      );
      const cols = rl.cs.c.map((h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16)));
      let k = 0;
      while (k < pts.length - 2 && v > pts[k + 1]) k++;
      const lo = pts[k];
      const hi = pts[k + 1];
      const t = hi === lo ? 0 : Math.min(1, Math.max(0, (v - lo) / (hi - lo)));
      const A = cols[k];
      const B = cols[k + 1];
      return { bg: 'rgb(' + A.map((x, i) => Math.round(x + (B[i] - x) * t)).join(',') + ')' };
    }
  }
  return null;
}
