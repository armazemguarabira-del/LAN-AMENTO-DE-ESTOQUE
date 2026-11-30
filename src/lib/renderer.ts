import type { CellStyle, CellTuple, CellValue, MergeInfo, Sheet } from '../types';
import { cfx, type CfResult } from './conditional';
import { fmt } from './format';
import { HH, HW, bs, colL } from './refs';
import type { SpreadsheetController } from './controller';

const ERR = /^#(REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|ERR)$/;

interface Item {
  r: number;
  c: number;
  t: CellTuple;
  x: number;
  y: number;
  w: number;
  h: number;
  m?: MergeInfo;
  v?: CellValue;
  st?: CellStyle;
  cf?: CfResult | null;
}

type Pane = [number, number, number, number, number, number, number, number];

/** Desenha a planilha inteira (células, seleção e cabeçalhos) no canvas. */
export function paintSheet(ctx: CanvasRenderingContext2D, k: SpreadsheetController): void {
  const s = k.cur;
  const { W, H, dpr, sx, sy } = k;
  if (!s || !W) return;
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, W, H);

  const fw = s.X[s.fc + 1];
  const fh = s.Y[s.fr + 1];
  const c1 = Math.max(s.fc + 1, bs(s.X, sx + fw, s.nc));
  const c2 = bs(s.X, sx + fw + W - HW - fw, s.nc);
  const r1 = Math.max(s.fr + 1, bs(s.Y, sy + fh, s.nr));
  const r2 = bs(s.Y, sy + fh + H - HH - fh, s.nr);

  const panes: Pane[] = [[r1, r2, c1, c2, HW + fw, HH + fh, W - HW - fw, H - HH - fh]];
  if (s.fr && s.fc) panes.push([1, s.fr, 1, s.fc, HW, HH, fw, fh]);
  if (s.fr) panes.push([1, s.fr, c1, c2, HW + fw, HH, W - HW - fw, fh]);
  if (s.fc) panes.push([r1, r2, 1, s.fc, HW, HH + fh, fw, H - HH - fh]);

  for (const p of panes) pane(ctx, k, s, p);
  drawSelection(ctx, k, s);
  drawHeaders(ctx, k, s, c1, c2, r1, r2);
}

function pane(ctx: CanvasRenderingContext2D, k: SpreadsheetController, s: Sheet, [r1, r2, c1, c2, x0, y0, w, h]: Pane): void {
  ctx.save();
  ctx.beginPath();
  ctx.rect(x0, y0, Math.max(0, w), Math.max(0, h));
  ctx.clip();

  if (s.grid) {
    ctx.strokeStyle = '#e1e1e1';
    ctx.lineWidth = 1;
    ctx.beginPath();
    for (let c = c1; c <= c2 + 1; c++) {
      const x = Math.round(k.cx(s, c)) - 0.5;
      ctx.moveTo(x, y0);
      ctx.lineTo(x, y0 + h);
    }
    for (let r = r1; r <= r2 + 1; r++) {
      const y = Math.round(k.cy(s, r)) - 0.5;
      ctx.moveTo(x0, y);
      ctx.lineTo(x0 + w, y);
    }
    ctx.stroke();
  }

  const items: Item[] = [];
  for (let r = r1; r <= r2; r++) {
    const R = s.R[r];
    if (!R) continue;
    for (let c = c1; c <= c2; c++) {
      const t = R[c];
      if (!t || s.MC.has(r * 100000 + c) || s.M.has(r * 100000 + c)) continue;
      items.push({ r, c, t, x: k.cx(s, c), y: k.cy(s, r), w: s.X[c + 1] - s.X[c], h: s.Y[r + 1] - s.Y[r] });
    }
  }
  for (const m of s.ML) {
    if (m.r2 < r1 || m.r1 > r2 || m.c2 < c1 || m.c1 > c2) continue;
    const t: CellTuple = (s.R[m.r1] && s.R[m.r1]![m.c1]) || [m.c1, null, 0];
    items.push({
      r: m.r1,
      c: m.c1,
      t,
      x: k.cx(s, m.c1),
      y: k.cy(s, m.r1),
      w: s.X[m.c2 + 1] - s.X[m.c1],
      h: s.Y[m.r2 + 1] - s.Y[m.r1],
      m,
    });
  }

  const styles = k.data.styles;
  const getRaw = k.raw;
  for (const o of items) {
    const v = getRaw(s, o.r, o.c);
    o.v = v;
    o.st = styles[o.t[2]] || {};
    o.cf = s.cfr.length ? cfx(s, o.r, o.c, v, getRaw) : null;
    const bg = (o.cf && o.cf.bg) || o.st.bg;
    if (bg) {
      ctx.fillStyle = bg;
      ctx.fillRect(o.x, o.y, o.w, o.h);
    }
  }
  for (const o of items) drawText(ctx, k, s, o);

  const sides: [keyof CellStyle, number, number, number, number][] = [
    ['bt', 0, 0, 1, 0],
    ['bb', 0, 1, 1, 1],
    ['bl', 0, 0, 0, 1],
    ['br', 1, 0, 1, 1],
  ];
  for (const o of items) {
    const st = o.st!;
    for (const [key, xa, ya, xb, yb] of sides) {
      const b = st[key] as [string, string] | undefined;
      if (!b) continue;
      ctx.strokeStyle = b[1];
      ctx.lineWidth = b[0] === 'thick' ? 3 : b[0] === 'medium' ? 2 : 1;
      ctx.setLineDash(/dash|dot/i.test(b[0]) ? [3, 2] : []);
      ctx.beginPath();
      ctx.moveTo(Math.round(o.x + xa * o.w) - 0.5, Math.round(o.y + ya * o.h) - 0.5);
      ctx.lineTo(Math.round(o.x + xb * o.w) - 0.5, Math.round(o.y + yb * o.h) - 0.5);
      ctx.stroke();
    }
  }
  ctx.setLineDash([]);
  ctx.restore();
}

function drawText(ctx: CanvasRenderingContext2D, k: SpreadsheetController, s: Sheet, o: Item): void {
  const { v, st, t, cf } = o;
  if (!st || v == null || v === '') return;
  const txt = fmt(v, st.nf);
  if (txt === '') return;

  const isErr = typeof v === 'string' && ERR.test(v);
  const isNum = typeof v === 'number';
  const isBool = typeof v === 'boolean';
  const fs = ((st.fs || 11) * 4) / 3;
  const bold = (cf && cf.b) || st.b;
  ctx.font = (st.i ? 'italic ' : '') + (bold ? 'bold ' : '') + fs + 'px ' + (st.fn ? '"' + st.fn + '",' : '') + 'Calibri,"Segoe UI",Arial,sans-serif';
  ctx.fillStyle = (cf && cf.fc) || st.fc || '#000';
  const h = st.h || (isNum ? 'right' : isErr || isBool ? 'center' : 'left');
  const pad = 3 + (st.in || 0) * 9;
  const { x, y, w, h: hh } = o;
  ctx.save();

  if (st.rot === 90 || st.rot === 255) {
    ctx.beginPath();
    ctx.rect(x, y, w, hh);
    ctx.clip();
    ctx.translate(x + w / 2, y + hh / 2);
    ctx.rotate(st.rot === 90 ? -Math.PI / 2 : 0);
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(txt, 0, 0);
    ctx.restore();
    return;
  }

  // texto alinhado à esquerda transborda para as células vazias vizinhas
  let ext = w;
  if (!st.w && h === 'left' && !o.m) {
    let c = o.c + 1;
    const R = s.R[o.r];
    while (
      ext < k.W &&
      c <= s.nc &&
      !(R && R[c] && R[c][1] != null && R[c][1] !== '') &&
      !(R && R[c] && R[c][3] === 'f' && k.raw(s, o.r, c) !== '')
    ) {
      ext += s.X[c + 1] - s.X[c];
      c++;
    }
  }
  ctx.beginPath();
  ctx.rect(x, y, ext, hh);
  ctx.clip();
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';

  let lines = [txt];
  if (st.w) {
    lines = [];
    for (const para of txt.split('\n')) {
      let line = '';
      for (const wd of para.split(' ')) {
        const tt = line ? line + ' ' + wd : wd;
        if (ctx.measureText(tt).width > w - 2 * pad && line) {
          lines.push(line);
          line = wd;
        } else line = tt;
      }
      lines.push(line);
    }
  }
  const lh = fs * 1.2;
  const tot = lines.length * lh;
  const v0 = st.v || 'bottom';
  let ty = v0 === 'top' ? y + 2 : v0 === 'center' ? y + (hh - tot) / 2 : y + hh - tot - 2;
  for (const ln of lines) {
    const tw = ctx.measureText(ln).width;
    const tx = h === 'right' ? x + w - pad - tw : h === 'center' || h === 'centerContinuous' ? x + (w - tw) / 2 : x + pad;
    ctx.fillText(ln, tx, ty + fs * 0.85);
    if (st.u) ctx.fillRect(tx, ty + fs * 0.95, tw, 1);
    if (st.st) ctx.fillRect(tx, ty + fs * 0.5, tw, 1);
    ty += lh;
  }
  void t;
  ctx.restore();
}

function drawSelection(ctx: CanvasRenderingContext2D, k: SpreadsheetController, s: Sheet): void {
  const r1 = Math.min(k.ar, k.er);
  const r2 = Math.max(k.ar, k.er);
  const c1 = Math.min(k.ac, k.ec);
  const c2 = Math.max(k.ac, k.ec);
  ctx.save();
  ctx.beginPath();
  ctx.rect(HW, HH, k.W - HW, k.H - HH);
  ctx.clip();
  const x1 = k.cx(s, c1);
  const y1 = k.cy(s, r1);
  const x2 = k.cx(s, c2 + 1);
  const y2 = k.cy(s, r2 + 1);
  if (r1 !== r2 || c1 !== c2) {
    ctx.fillStyle = 'rgba(33,115,70,.13)';
    ctx.fillRect(x1, y1, x2 - x1, y2 - y1);
  }
  ctx.strokeStyle = '#217346';
  ctx.lineWidth = 2;
  ctx.strokeRect(x1, y1, x2 - x1, y2 - y1);
  ctx.restore();
}

function drawHeaders(ctx: CanvasRenderingContext2D, k: SpreadsheetController, s: Sheet, c1: number, c2: number, r1: number, r2: number): void {
  const { W, H } = k;
  const sr1 = Math.min(k.ar, k.er);
  const sr2 = Math.max(k.ar, k.er);
  const sc1 = Math.min(k.ac, k.ec);
  const sc2 = Math.max(k.ac, k.ec);
  ctx.fillStyle = '#f0f0f0';
  ctx.fillRect(0, 0, W, HH);
  ctx.fillRect(0, 0, HW, H);
  ctx.font = '12px Calibri,Arial,sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.strokeStyle = '#c8c8c8';
  ctx.lineWidth = 1;

  const cols: number[] = [];
  for (let c = 1; c <= s.fc; c++) cols.push(c);
  for (let c = c1; c <= c2; c++) cols.push(c);
  for (const c of cols) {
    const x = k.cx(s, c);
    const w = s.X[c + 1] - s.X[c];
    if (x + w < HW || x > W || w === 0) continue;
    const on = c >= sc1 && c <= sc2;
    ctx.fillStyle = on ? '#d3e5da' : '#f0f0f0';
    ctx.fillRect(x, 0, w, HH);
    ctx.strokeRect(x - 0.5, -0.5, w, HH);
    ctx.fillStyle = on ? '#0e5a2a' : '#444';
    ctx.fillText(colL(c), x + w / 2, HH / 2);
  }

  const rows: number[] = [];
  for (let r = 1; r <= s.fr; r++) rows.push(r);
  for (let r = r1; r <= r2; r++) rows.push(r);
  for (const r of rows) {
    const y = k.cy(s, r);
    const h = s.Y[r + 1] - s.Y[r];
    if (y + h < HH || y > H || h === 0) continue;
    const on = r >= sr1 && r <= sr2;
    ctx.fillStyle = on ? '#d3e5da' : '#f0f0f0';
    ctx.fillRect(0, y, HW, h);
    ctx.strokeRect(-0.5, y - 0.5, HW, h);
    ctx.fillStyle = on ? '#0e5a2a' : '#444';
    ctx.fillText(String(r), HW / 2, y + h / 2);
  }

  ctx.fillStyle = '#f0f0f0';
  ctx.fillRect(0, 0, HW, HH);
  ctx.strokeRect(-0.5, -0.5, HW, HH);
  ctx.textAlign = 'left';
}
