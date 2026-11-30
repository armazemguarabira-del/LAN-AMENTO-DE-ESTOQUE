/** Formatação de números/datas no padrão do Excel (pt-BR). */

const MES = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
const DIA = ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'];

type Formatter = (v: number) => string;
const cache: Record<string, Formatter> = {};

export function gen(v: number): string {
  if (Number.isInteger(v)) return String(v);
  let t = (+v.toPrecision(10)).toString();
  if (/e/.test(t)) t = v.toExponential(5);
  return t.replace('.', ',');
}

export function fmt(v: unknown, code?: string): string {
  if (v == null || v === '') return '';
  if (typeof v === 'boolean') return v ? 'VERDADEIRO' : 'FALSO';
  if (typeof v === 'string') return v;
  if (typeof v !== 'number') return String(v);
  if (!code) return gen(v);
  return (cache[code] || (cache[code] = compile(code)))(v);
}

interface Tok {
  l?: string;
  t?: string;
}

function compile(code: string): Formatter {
  if (code === 'mm-dd-yy') code = 'dd/mm/yyyy';

  // separa as seções (positivo;negativo;zero;texto) respeitando aspas e escapes
  const secs: string[] = [];
  {
    let q = false;
    let cur = '';
    for (let i = 0; i < code.length; i++) {
      const ch = code[i];
      if (ch === '"') q = !q;
      if (ch === '\\') {
        cur += ch + (code[++i] || '');
        continue;
      }
      if (ch === ';' && !q) {
        secs.push(cur);
        cur = '';
      } else cur += ch;
    }
    secs.push(cur);
  }

  const clean = (x: string) => x.replace(/\[[^\]]*\]/g, '');
  const isDate = /[dmyhs]/i.test(
    clean(secs[0])
      .replace(/"[^"]*"/g, '')
      .replace(/\\./g, '')
      .replace(/_./g, ''),
  );

  if (isDate) {
    const toks: Tok[] = [];
    const src = clean(secs[0]);
    const re = /"([^"]*)"|\\(.)|(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)|(.)/gi;
    for (const m of src.matchAll(re)) {
      const [, q, e, t, o] = m;
      toks.push(q != null ? { l: q } : e != null ? { l: e } : t ? { t: t.toLowerCase() } : { l: o });
    }
    return (v) => {
      const d = new Date(Math.round((v - 25569) * 864e5));
      const Y = d.getUTCFullYear();
      const M = d.getUTCMonth();
      const Dd = d.getUTCDate();
      const wd = d.getUTCDay();
      const h = d.getUTCHours();
      const mi = d.getUTCMinutes();
      const se = d.getUTCSeconds();
      const p = (n: number) => String(n).padStart(2, '0');
      return toks
        .map((k, i) => {
          if (k.l != null) return k.l;
          switch (k.t) {
            case 'yyyy':
              return Y;
            case 'yy':
              return p(Y % 100);
            case 'mmmm':
              return MES[M];
            case 'mmm':
              return MES[M].slice(0, 3);
            case 'mm':
            case 'm': {
              const prevH = toks.slice(0, i).reverse().find((x) => x.t)?.t?.[0] === 'h';
              const nextS = toks.slice(i + 1).find((x) => x.t)?.t?.[0] === 's';
              if (prevH || nextS) return k.t === 'mm' ? p(mi) : mi;
              return k.t === 'mm' ? p(M + 1) : M + 1;
            }
            case 'dddd':
              return DIA[wd];
            case 'ddd':
              return DIA[wd].slice(0, 3);
            case 'dd':
              return p(Dd);
            case 'd':
              return Dd;
            case 'hh':
              return p(h);
            case 'h':
              return h;
            case 'ss':
              return p(se);
            case 's':
              return se;
          }
          return '';
        })
        .join('');
    };
  }

  return (v) => {
    let sec = secs[0];
    let n = v;
    if (v < 0 && secs.length > 1) {
      sec = secs[1];
      n = -v;
    } else if (v === 0 && secs.length > 2) sec = secs[2];
    else if (v < 0) n = -v;
    const neg = v < 0 && secs.length < 2;
    let s = clean(sec).replace(/_./g, '').replace(/\*./g, '');
    const lits: string[] = [];
    s = s.replace(/"([^"]*)"|\\(.)/g, (_m, q, e) => {
      lits.push(q != null ? q : e);
      return '\u0001' + (lits.length - 1) + '\u0002';
    });
    if (s.includes('@')) return s.replace('@', gen(v));
    const pct = s.includes('%');
    if (pct) n *= 100;
    const m = /[#0?][#0?,]*(?:\.[#0?]*)?/.exec(s);
    let body = '';
    if (m) {
      const pat = m[0];
      const dec = (pat.split('.')[1] || '').length;
      const onlyQ = !/[#0]/.test(pat);
      body =
        onlyQ && n === 0
          ? ''
          : new Intl.NumberFormat('pt-BR', {
              minimumFractionDigits: (pat.split('.')[1] || '').replace(/[#?]/g, '').length,
              maximumFractionDigits: dec,
              useGrouping: pat.includes(','),
            }).format(n);
      s = s.slice(0, m.index) + body + s.slice(m.index + pat.length);
    }
    s = s.replace(/\u0001(\d+)\u0002/g, (_a, i) => lits[+i]);
    return (neg ? '-' : '') + s.replace(/\?/g, '');
  };
}
