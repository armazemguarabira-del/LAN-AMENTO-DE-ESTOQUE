import type { ExportItem } from '../data/exportacaoMasterData';
import { displayDias } from './exportacaoSheet';
import { destoqueBgColor, EXPORT_SECTIONS, sortExportItemsByStandardOrder } from './exportSections';
import type { DailyReportSection } from './faltaRisco';

export interface MobileRow {
  g: string; // grupo
  s: string; // seção / embalagem
  c: string; // código
  n: string; // nome principal
  d: string; // descrição completa
  e: number; // estoque
  v: number; // vm diaria
  di: number; // dias
  db: string; // cor de fundo dias
  st: 'OK' | 'RISCO' | 'FALTA';
  m: string; // max pdv
}

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function normalizeStatus(status: string): 'OK' | 'RISCO' | 'FALTA' {
  const s = String(status || '').toUpperCase();
  if (s === 'FALTA') return 'FALTA';
  if (s.includes('RISCO')) return 'RISCO';
  return 'OK';
}

function buildStandaloneHtml(title: string, subtitle: string, rows: MobileRow[]): string {
  const nowStr = new Date().toLocaleString('pt-BR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
  const payload = JSON.stringify(rows).replace(/</g, '\\u003c');

  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0" />
<title>${escapeHtml(title)}</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif; background: #f1f5f9; color: #0f172a; }
  .sticky-top { position: sticky; top: 0; z-index: 20; background: #0f172a; color: #fff; padding: 10px 12px 10px; box-shadow: 0 2px 8px rgba(0,0,0,.18); }
  .hdr { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; margin-bottom: 8px; }
  .hdr h1 { margin: 0; font-size: 15px; font-weight: 700; }
  .hdr span { font-size: 11px; color: #cbd5e1; white-space: nowrap; }
  .search-wrap { position: relative; margin-bottom: 8px; }
  .search-input { width: 100%; padding: 9px 34px 9px 11px; border: 0; border-radius: 6px; font-size: 14px; background: #ffffff; color: #0f172a; outline: none; }
  .clear-btn { position: absolute; right: 6px; top: 50%; transform: translateY(-50%); border: 0; background: #e2e8f0; color: #334155; border-radius: 50%; width: 22px; height: 22px; font-weight: 700; cursor: pointer; display: none; }
  .filters { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 2px; -webkit-overflow-scrolling: touch; }
  .filters::-webkit-scrollbar { display: none; }
  .chip { border: 1px solid rgba(255,255,255,.25); background: rgba(255,255,255,.08); color: #e2e8f0; border-radius: 5px; padding: 5px 9px; font-size: 12px; font-weight: 600; white-space: nowrap; cursor: pointer; }
  .chip.on { background: #2563eb; border-color: #3b82f6; color: #fff; }
  .chip.on-ok { background: #15803d; border-color: #22c55e; color: #fff; }
  .chip.on-risco { background: #b45309; border-color: #f59e0b; color: #fff; }
  .chip.on-falta { background: #b91c1c; border-color: #ef4444; color: #fff; }
  .subbar { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; justify-content: space-between; padding: 8px 12px; background: #fff; border-bottom: 1px solid #cbd5e1; font-size: 12px; color: #334155; }
  .legend { display: flex; flex-wrap: wrap; gap: 10px; font-size: 11px; }
  .list { padding: 8px 10px 28px; display: flex; flex-direction: column; gap: 6px; }
  .sec-title { margin-top: 8px; padding: 6px 10px; background: #1e293b; color: #fff; border-radius: 5px; font-size: 12px; font-weight: 700; display: flex; justify-content: space-between; }
  .card { background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px 10px; display: flex; flex-direction: column; gap: 5px; }
  .card-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; }
  .prod-name { font-size: 13px; font-weight: 700; color: #0f172a; line-height: 1.25; }
  .prod-sub { font-size: 11px; color: #64748b; margin-top: 2px; }
  .st-tag { font-size: 11px; font-weight: 700; padding: 3px 7px; border-radius: 4px; white-space: nowrap; }
  .st-OK { background: #dcfce7; color: #166534; }
  .st-RISCO { background: #fef3c7; color: #92400e; }
  .st-FALTA { background: #fee2e2; color: #991b1b; }
  .metrics { display: grid; grid-template-columns: repeat(4, 1fr); gap: 5px; font-variant-numeric: tabular-nums; }
  .m-box { border: 1px solid #e2e8f0; border-radius: 4px; padding: 4px 6px; text-align: center; background: #f8fafc; }
  .m-lbl { font-size: 10px; color: #64748b; display: block; }
  .m-val { font-size: 13px; font-weight: 700; color: #0f172a; }
  .m-est { background: #ffd966; border-color: #eab308; }
  .empty { text-align: center; padding: 36px 16px; color: #64748b; font-size: 14px; }
</style>
</head>
<body>
  <div class="sticky-top">
    <div class="hdr">
      <h1>${escapeHtml(title)}</h1>
      <span>${escapeHtml(nowStr)}</span>
    </div>
    <div class="search-wrap">
      <input id="q" class="search-input" type="search" placeholder="Buscar por produto, código, grupo ou embalagem..." autocomplete="off" />
      <button id="clr" class="clear-btn" type="button" aria-label="Limpar busca">×</button>
    </div>
    <div class="filters" id="statusBar">
      <button class="chip on" data-st="">Todos</button>
      <button class="chip" data-st="FALTA">❌ Falta</button>
      <button class="chip" data-st="RISCO">⚠️ Risco</button>
      <button class="chip" data-st="OK">✅ OK</button>
    </div>
    <div class="filters" id="groupBar" style="margin-top:6px;"></div>
  </div>

  <div class="subbar">
    <div id="stats"></div>
    <div class="legend">
      <span>✅ Estoque ok</span>
      <span>⚠️ Risco de falta</span>
      <span>❌ Falta</span>
      ${subtitle ? `<span>· ${escapeHtml(subtitle)}</span>` : ''}
    </div>
  </div>

  <div class="list" id="list"></div>

<script>
(function(){
  var DATA = ${payload};
  var stFilter = '';
  var gFilter = '';
  var qEl = document.getElementById('q');
  var clrEl = document.getElementById('clr');
  var listEl = document.getElementById('list');
  var statsEl = document.getElementById('stats');
  var groupBar = document.getElementById('groupBar');
  var statusBar = document.getElementById('statusBar');

  var groups = [];
  var gSet = {};
  DATA.forEach(function(r){
    if (!gSet[r.g]) { gSet[r.g] = true; groups.push(r.g); }
  });

  function makeChip(label, val, active) {
    var b = document.createElement('button');
    b.className = 'chip' + (active ? ' on' : '');
    b.textContent = label;
    b.setAttribute('data-g', val);
    return b;
  }

  groupBar.appendChild(makeChip('Todos Grupos', '', true));
  groups.forEach(function(g){ groupBar.appendChild(makeChip(g, g, false)); });

  groupBar.addEventListener('click', function(e){
    var t = e.target;
    if (!t || !t.hasAttribute('data-g')) return;
    gFilter = t.getAttribute('data-g') || '';
    Array.prototype.forEach.call(groupBar.children, function(c){
      c.className = 'chip' + ((c.getAttribute('data-g') || '') === gFilter ? ' on' : '');
    });
    render();
  });

  statusBar.addEventListener('click', function(e){
    var t = e.target;
    if (!t || !t.hasAttribute('data-st')) return;
    stFilter = t.getAttribute('data-st') || '';
    Array.prototype.forEach.call(statusBar.children, function(c){
      var v = c.getAttribute('data-st') || '';
      var cls = 'chip';
      if (v === stFilter) {
        cls += v === 'OK' ? ' on-ok' : v === 'RISCO' ? ' on-risco' : v === 'FALTA' ? ' on-falta' : ' on';
      }
      c.className = cls;
    });
    render();
  });

  function norm(s){
    return String(s || '').toLowerCase().normalize('NFD').replace(/[\\u0300-\\u036f]/g, '');
  }

  qEl.addEventListener('input', function(){
    clrEl.style.display = qEl.value ? 'block' : 'none';
    render();
  });
  clrEl.addEventListener('click', function(){
    qEl.value = '';
    clrEl.style.display = 'none';
    qEl.focus();
    render();
  });

  function render(){
    var q = norm(qEl.value.trim());
    var filtered = DATA.filter(function(r){
      if (gFilter && r.g !== gFilter) return false;
      if (stFilter && r.st !== stFilter) return false;
      if (q) {
        var hay = norm(r.c + ' ' + r.n + ' ' + r.d + ' ' + r.g + ' ' + r.s);
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    var ok = 0, risco = 0, falta = 0;
    filtered.forEach(function(r){
      if (r.st === 'OK') ok++;
      else if (r.st === 'RISCO') risco++;
      else falta++;
    });
    statsEl.textContent = filtered.length + ' itens · ✅ ' + ok + ' · ⚠️ ' + risco + ' · ❌ ' + falta;

    listEl.innerHTML = '';
    if (filtered.length === 0) {
      var emp = document.createElement('div');
      emp.className = 'empty';
      emp.textContent = 'Nenhum produto encontrado para esta busca.';
      listEl.appendChild(emp);
      return;
    }

    var lastKey = '';
    filtered.forEach(function(r){
      var key = r.g + ' · ' + r.s;
      if (key !== lastKey) {
        lastKey = key;
        var sec = document.createElement('div');
        sec.className = 'sec-title';
        var sLeft = document.createElement('span');
        sLeft.textContent = key;
        sec.appendChild(sLeft);
        listEl.appendChild(sec);
      }

      var card = document.createElement('div');
      card.className = 'card';

      var top = document.createElement('div');
      top.className = 'card-top';

      var left = document.createElement('div');
      var pname = document.createElement('div');
      pname.className = 'prod-name';
      pname.textContent = '[' + r.c + '] ' + r.n;
      left.appendChild(pname);
      if (r.d && r.d !== r.n) {
        var psub = document.createElement('div');
        psub.className = 'prod-sub';
        psub.textContent = r.d;
        left.appendChild(psub);
      }
      top.appendChild(left);

      var st = document.createElement('span');
      st.className = 'st-tag st-' + r.st;
      st.textContent = r.st === 'OK' ? '✅ OK' : r.st === 'RISCO' ? '⚠️ RISCO' : '❌ FALTA';
      top.appendChild(st);
      card.appendChild(top);

      var metrics = document.createElement('div');
      metrics.className = 'metrics';

      function addBox(lbl, val, extraClass, bg){
        var b = document.createElement('div');
        b.className = 'm-box' + (extraClass ? ' ' + extraClass : '');
        if (bg) b.style.background = bg;
        var l = document.createElement('span');
        l.className = 'm-lbl';
        l.textContent = lbl;
        var v = document.createElement('span');
        v.className = 'm-val';
        v.textContent = val;
        b.appendChild(l);
        b.appendChild(v);
        metrics.appendChild(b);
      }

      addBox('Estoque', r.e.toLocaleString('pt-BR'), 'm-est');
      addBox('V.M Dia', r.v.toLocaleString('pt-BR'));
      addBox('D.Est.', String(r.di), '', r.db);
      addBox('Máx. PDV', r.m ? r.m + ' cxs' : '—');
      card.appendChild(metrics);

      listEl.appendChild(card);
    });
  }

  render();
})();
</script>
</body>
</html>`;
}

function downloadHtmlFile(html: string, fileName: string): void {
  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

export function exportFaltaRiscoToMobileHtml(options: {
  sections: DailyReportSection[];
  title?: string;
  subtitle?: string;
  fileName?: string;
}): void {
  const {
    sections,
    title = 'Estoque do Dia — Busca Celular',
    subtitle = '',
    fileName = 'Busca_Estoque_Celular.html',
  } = options;
  const rows: MobileRow[] = [];

  for (const sec of sections) {
    for (const r of sec.rows) {
      if (!r.included) continue;
      rows.push({
        g: r.grupo,
        s: sec.title,
        c: r.codigo,
        n: r.label,
        d: r.descricao,
        e: r.estoque,
        v: r.vmDiaria,
        di: displayDias(r.dEstoque),
        db: destoqueBgColor(r.dEstoque),
        st: r.effectiveStatus,
        m: r.effectiveStatus !== 'OK' ? r.maxPdvText.trim() : '',
      });
    }
  }

  downloadHtmlFile(buildStandaloneHtml(title, subtitle, rows), fileName);
}

export function exportExportacaoToMobileHtml(options: {
  items: ExportItem[];
  title?: string;
  subtitle?: string;
  fileName?: string;
}): void {
  const {
    items,
    title = 'Estoque Exportação — Busca Celular',
    subtitle = '',
    fileName = 'Busca_Exportacao_Celular.html',
  } = options;
  const ordered = sortExportItemsByStandardOrder(
    items.filter((it) => String(it.codigo).trim() !== '6185'),
  );
  const rows: MobileRow[] = ordered.map((it) => {
    let secLabel = it.embalagem;
    for (const sec of EXPORT_SECTIONS) {
      if (sec.match(it)) {
        secLabel = sec.label;
        break;
      }
    }
    return {
      g: it.grupo,
      s: secLabel,
      c: String(it.codigo),
      n: it.descricao,
      d: it.descricao,
      e: it.estoque,
      v: it.vmDiaria,
      di: displayDias(it.dEstoque),
      db: destoqueBgColor(it.dEstoque),
      st: normalizeStatus(it.status),
      m: '',
    };
  });

  downloadHtmlFile(buildStandaloneHtml(title, subtitle, rows), fileName);
}
