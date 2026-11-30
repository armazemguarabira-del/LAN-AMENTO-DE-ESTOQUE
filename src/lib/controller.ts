import { HyperFormula } from 'hyperformula';
import * as XLSX from 'xlsx';
import type { CellTuple, CellValue, Sheet, UiState, WorkbookData } from '../types';
import { gen, fmt } from './format';
import { loadWorkbookData } from './loadData';
import { HH, HW, bs, colL, pRange } from './refs';
import { axes, cellKey, ensureSize, parseInput, prepareSheet, toFormula } from './sheetModel';
import { EditStore } from './storage';
import { initProductCatalog, recalcPuxadaSheet, handleGenericSheetCodeLookup } from './catalog';
import { ESTOQUE_GRUPO_ITEMS } from '../data/estoqueGrupoData';

import { EXPORTACAO_MASTER_ITEMS, type ExportItem } from '../data/exportacaoMasterData';
import { rebuild0205PorGrupoSheet } from './porGrupoSheet';
import {
  buildExportacaoSheet,
  syncItemsWith020502,
  computeExportMetrics,
  destoqueStyleFor,
  displayDias,
  type ExportAuxSheets,
  exportToExcelFile,
  exportToCsvFile,
  parseStockNumber,
  getRegisteredExportStyles,
  type ExportFilterState,
} from './exportacaoSheet';
import {
  findExportSection,
  sortByDescricaoAsc,
  sortExportItemsByStandardOrder,
} from './exportSections';

/** Aba grande cujas colunas além de LIM são carregadas aos poucos, para não travar a abertura. */
const BIG_SHEET = '01.11';
const LIM = 17;

export interface GridHooks {
  paint: () => void;
  /** Reaplica o tamanho da área de rolagem. */
  layout: () => void;
  scrollTo: (left: number | null, top: number | null) => void;
  resetScroll: () => void;
  focusGrid: () => void;
  getEditValue?: () => string;
}

const noop = () => {};

/**
 * Controlador da planilha: guarda o estado mutável (células, seleção, rolagem, motor de fórmulas)
 * e expõe um estado de interface (UiState) para o React através de subscribe/getSnapshot.
 */
export class SpreadsheetController {
  data!: WorkbookData;
  sheets: Sheet[] = [];
  cur: Sheet | null = null;
  hf: HyperFormula | null = null;
  eng = false;

  // seleção (linha/coluna de âncora e de extremidade)
  ar = 1;
  ac = 1;
  er = 1;
  ec = 1;
  // rolagem e viewport
  sx = 0;
  sy = 0;
  W = 0;
  H = 0;
  dpr = 1;

  hooks: GridHooks = { paint: noop, layout: noop, scrollTo: noop, resetScroll: noop, focusGrid: noop };

  exportItems: ExportItem[] = [];
  exportFilter: ExportFilterState = { secao: '', grupo: '', embalagem: '', status: '', search: '' };
  exportTableView = false;

  customGroups: string[] = [];
  customEmbalagens: string[] = [];
  mergedProducts: Array<{
    targetCode: string;
    sourceCodes: string[];
    customDesc?: string;
    sumMetrics: boolean;
  }> = [];
  private categoryHistory: Array<{
    overrides: Record<string, { grupo: string; embalagem: string }>;
    customGroups: string[];
    customEmbalagens: string[];
    mergedProducts: Array<{
      targetCode: string;
      sourceCodes: string[];
      customDesc?: string;
      sumMetrics: boolean;
    }>;
  }> = [];

  private started = false;
  private raf = 0;
  private editNonce = 0;
  private recalculating = false;
  private isUndoing = false;
  private porGrupoLocallyEdited = false;
  private lastAutoDateKey = '';
  private undoStack: Array<{
    sheetName: string;
    prevMaxr: number;
    prevMaxc: number;
    wasClearedFlag?: boolean;
    sel: { ar: number; ac: number; er: number; ec: number };
    changes: Map<string, { r: number; c: number; prevText: string }>;
  }> = [];
  private activeUndoTx: {
    sheetName: string;
    prevMaxr: number;
    prevMaxc: number;
    wasClearedFlag?: boolean;
    sel: { ar: number; ac: number; er: number; ec: number };
    changes: Map<string, { r: number; c: number; prevText: string }>;
  } | null = null;
  private listeners = new Set<() => void>();
  private store = new EditStore(
    () => {
      this.ui = { ...this.ui, hasUnsaved: false, saving: false };
      this.setBadge('✔ alterações salvas neste dispositivo', true);
    },
    (msg) => {
      this.ui = { ...this.ui, saving: false };
      this.setBadge('⚠ não foi possível salvar: ' + msg, false);
    },
    () => {
      if (!this.ui.hasUnsaved) {
        this.setUi({ hasUnsaved: true });
      }
    },
  );

  private ui: UiState = {
    loaded: false,
    badge: { text: '⏳ carregando planilha…', ok: false },
    nb: 'A1',
    fx: '',
    st1: '',
    st2: '',
    tabs: [],
    showHid: false,
    curIndex: -1,
    edit: null,
    canUndo: false,
    hasUnsaved: false,
    saving: false,
  };

  // ---------- integração com o React ----------
  subscribe = (l: () => void) => {
    this.listeners.add(l);
    return () => {
      this.listeners.delete(l);
    };
  };
  getSnapshot = () => this.ui;

  private setUi(p: Partial<UiState>) {
    this.ui = { ...this.ui, ...p };
    this.listeners.forEach((l) => l());
  }

  setBadge(text: string, ok: boolean) {
    this.setUi({ badge: { text, ok } });
  }

  // ---------- geometria ----------
  cx = (s: Sheet, c: number) => HW + s.X[c] - (c > s.fc ? this.sx : 0);
  cy = (s: Sheet, r: number) => HH + s.Y[r] - (r > s.fr ? this.sy : 0);

  /** Largura/altura total da área de rolagem. */
  scrollSize(): [number, number] {
    const s = this.cur;
    if (!s) return [1, 1];
    const fw = s.X[s.fc + 1];
    const fh = s.Y[s.fr + 1];
    return [s.X[s.nc + 1] - fw + this.W, s.Y[s.nr + 1] - fh + this.H];
  }

  setViewport(W: number, H: number, dpr: number) {
    this.W = W;
    this.H = H;
    this.dpr = dpr;
    this.hooks.layout();
    this.draw();
  }

  setScroll(x: number, y: number) {
    this.sx = x;
    this.sy = y;
    this.draw();
  }

  draw() {
    if (this.raf) return;
    this.raf = requestAnimationFrame(() => {
      this.raf = 0;
      this.hooks.paint();
    });
  }

  // ---------- carga ----------
  async init() {
    if (this.started) return;
    this.started = true;
    try {
      this.data = await loadWorkbookData();
    } catch (e) {
      this.setBadge('erro ao carregar: ' + (e as Error).message, false);
      return;
    }
    this.sheets = this.data.sheets.map((raw, i) => prepareSheet(raw, i));

    // Aplica estado de abas que foram apagadas pelo usuário anteriormente
    this.sheets.forEach((s) => {
      try {
        if (localStorage.getItem('cleared_sheet_' + s.name) === 'true') {
          s.R = [undefined as any, s.R[1]];
          const cell1 = s.cells[1] || s.cells['1'] || [];
          s.cells = { '1': cell1 };
          if (s.f) {
            for (const key of Object.keys(s.f)) {
              if (Number(key.split(',')[0]) >= 2) delete s.f[key];
            }
          }
          s.maxr = 1;
          s.nr = Math.max(30, s.fr + 10);
          axes(s, 1, 1);
        }
      } catch {}
    });

    this.store.enabled = false;
    const saved = await this.store.readAll();
    const porGrupoEditedCodes = new Set<string>();
    const s0205GrpInit = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const porGrupoCodCol = s0205GrpInit ? this.getPorGrupoCodCol(s0205GrpInit) : 4;
    for (const item of saved) {
      const sh = this.sheets.find((x) => x.name === item.sheet);
      if (sh) {
        if (sh.name === '02.05.02 POR GRUPO' && item.r >= 2) {
          const prevCod = sh.R[item.r]?.[porGrupoCodCol]?.[1];
          if (prevCod != null && String(prevCod).trim()) {
            porGrupoEditedCodes.add(String(prevCod).trim());
          }
        }
        this.put(sh, item.r, item.c, item.value, true);
        if (sh.name === '02.05.02 POR GRUPO' && item.r >= 2) {
          const nextCod = sh.R[item.r]?.[porGrupoCodCol]?.[1];
          if (nextCod != null && String(nextCod).trim()) {
            porGrupoEditedCodes.add(String(nextCod).trim());
          }
        }
      }
    }

    // Reaplica cortes/limpezas salvos por aba (ex.: importação menor ou aba apagada)
    this.sheets.forEach((s) => {
      try {
        if (localStorage.getItem('cleared_sheet_' + s.name) === 'true') {
          const row1 = s.R[1];
          s.R = [undefined as any, row1];
          const cell1 = s.cells[1] || s.cells['1'] || [];
          s.cells = { '1': cell1 };
          if (s.f) {
            for (const key of Object.keys(s.f)) {
              if (Number(key.split(',')[0]) >= 2) delete s.f[key];
            }
          }
          s.maxr = 1;
          s.nr = Math.max(30, s.fr + 10);
          axes(s, 1, 1);
          return;
        }
        const maxrStr = localStorage.getItem('sheet_maxr_' + s.name);
        if (maxrStr) {
          const savedMaxr = Math.max(1, parseInt(maxrStr, 10) || 1);
          if (s.maxr > savedMaxr) {
            for (let r = savedMaxr + 1; r <= s.maxr; r++) {
              delete s.R[r];
              delete s.cells[r];
              delete s.cells[String(r)];
            }
            s.R.length = savedMaxr + 1;
            if (s.f) {
              for (const key of Object.keys(s.f)) {
                if (Number(key.split(',')[0]) > savedMaxr) delete s.f[key];
              }
            }
            s.maxr = savedMaxr;
            s.nr = Math.max(s.maxr + 30, 100);
            axes(s, 1, 1);
          }
        }
      } catch {}
    });

    this.ensureApoioAutoDates();

    initProductCatalog(this.sheets);

    const puxada = this.sheets.find((x) => x.name === 'PUXADA');
    if (puxada) recalcPuxadaSheet(puxada);

    try {
      this.ensureMissingMasterItemsIn020502();
      if (
        localStorage.getItem('sync_por_grupo_from_0205') === 'true' ||
        localStorage.getItem('cleared_sheet_02.05.02') === 'true'
      ) {
        this.rebuild0205PorGrupo();
      } else {
        this.ensureMissingMasterItemsInPorGrupo();
      }
    } catch {}

    // Constrói e anexa a aba EXPORTAÇÃO integrada ao modelo (usando os grupos de 02.05.02 POR GRUPO como base)
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const savedManualVm = this.loadManualVmMap();
    this.exportItems = syncItemsWith020502(
      this.getBaselineExportItems(savedManualVm),
      s0205,
      s0205Grp,
      this.getExportAuxSheets(),
    );
    try {
      if (localStorage.getItem('cleared_sheet_02.05.02 POR GRUPO') === 'true') {
        this.clearCategoryOverridesForCodes();
      } else if (porGrupoEditedCodes.size > 0) {
        this.clearCategoryOverridesForCodes(porGrupoEditedCodes);
      }
    } catch {}
    this.applyCategoryOverrides();
    this.applyMergedProducts();
    const it10530 = this.exportItems.find((it) => String(it.codigo) === '10530');
    if (it10530 && it10530.estoque >= 1000) {
      it10530.estoque = 0;
      it10530.dEstoque = 0;
      it10530.status = 'FALTA';
    }
    const expSheet = buildExportacaoSheet(this.getFilteredExportItems(), this.data.styles, this.sheets.length);
    this.sheets.push(expSheet);

    const faltaSheet = prepareSheet(
      {
        name: 'FALTA / RISCO',
        tab: 'ffdc2626',
        cells: { '1': [[1, 'ESTOQUE DO DIA — FALTA / RISCO', 0]] },
        f: {},
        maxr: 1,
        maxc: 1,
        drh: 22,
        dcw: 110,
        cw: {},
        rh: {},
        mg: [],
        cf: [],
        grid: false,
      },
      this.sheets.length,
    );
    this.sheets.push(faltaSheet);

    this.sheets.forEach((s, idx) => {
      s.i = idx;
    });

    this.store.enabled = true;
    this.setupAutoDateRefresh();

    this.setUi({ loaded: true });
    this.pick(this.sheets.find((s) => !s.hidden) || this.sheets[0]);
    this.setBadge('⏳ iniciando motor de cálculo…', false);
    setTimeout(() => setTimeout(() => this.startEngine(), 30), 30);
  }

  private getLocalDateKey(now = new Date()): string {
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  /**
   * Garante que APOIO!B1:B5 tenham fórmulas automáticas e valores em cache atualizados
   * para a data atual antes mesmo de o motor HyperFormula iniciar.
   */
  private ensureApoioAutoDates(): void {
    const apoio = this.sheets.find((x) => x.name === 'APOIO');
    if (!apoio) return;

    const now = new Date();
    this.lastAutoDateKey = this.getLocalDateKey(now);
    const y = now.getFullYear();
    const m = now.getMonth();
    const d = now.getDate();
    const toSerial = (yy: number, mm0: number, dd: number) => Math.round(Date.UTC(yy, mm0, dd) / 864e5) + 25569;
    const countWeekdays = (yy: number, mm0: number, dStart: number, dEnd: number) => {
      let cnt = 0;
      for (let day = dStart; day <= dEnd; day++) {
        const dow = new Date(Date.UTC(yy, mm0, day)).getUTCDay();
        if (dow !== 0 && dow !== 6) cnt++;
      }
      return cnt;
    };

    const setFormulaCell = (r: number, formula: string, cachedVal: number, defaultStyle: number) => {
      const k = cellKey(r, 2);
      const row = (apoio.R[r] = apoio.R[r] || []);
      let t = row[2];
      if (!t) {
        t = [2, cachedVal, defaultStyle, 'f'] as CellTuple;
        row[2] = t;
        apoio.cells[r] = apoio.cells[r] || [];
        apoio.cells[r].push(t);
        apoio.f[k] = formula;
        return;
      }
      if (t[3] === 'f') {
        if (!apoio.f[k]) apoio.f[k] = formula;
        if (apoio.f[k].toUpperCase() === formula.toUpperCase() || t[1] == null) {
          t[1] = cachedVal;
        }
      }
    };

    const b3Tuple = apoio.R[3]?.[2];
    const b3Formula = (apoio.f['3,2'] || '').toUpperCase();
    const b3IsAutoToday = !b3Tuple || (b3Tuple[3] === 'f' && b3Formula.includes('TODAY'));
    const refDate = b3IsAutoToday
      ? new Date(Date.UTC(y, m, d))
      : typeof b3Tuple?.[1] === 'number'
        ? new Date(Math.round((b3Tuple[1] - 25569) * 864e5))
        : new Date(Date.UTC(y, m, d));

    const ry = refDate.getUTCFullYear();
    const rm = refDate.getUTCMonth();
    const rd = refDate.getUTCDate();
    const lastDay = new Date(Date.UTC(ry, rm + 1, 0)).getUTCDate();

    setFormulaCell(1, '=DATE(YEAR(B3);MONTH(B3);1)', toSerial(ry, rm, 1), 67);
    setFormulaCell(2, '=EOMONTH(B3;0)', toSerial(ry, rm, lastDay), 69);
    if (b3IsAutoToday) {
      setFormulaCell(3, '=TODAY()', toSerial(y, m, d), 72);
    }
    setFormulaCell(4, '=NETWORKDAYS($B$1;B2)', countWeekdays(ry, rm, 1, lastDay), 73);
    setFormulaCell(5, '=NETWORKDAYS.INTL(B1;B3;1)', countWeekdays(ry, rm, 1, rd), 73);
  }

  /** Sincroniza valores avaliados pelo HyperFormula para APOIO!B1:B5 no cache t[1] e retorna se B4 mudou. */
  private syncApoioFromEngine(): boolean {
    const apoio = this.sheets.find((x) => x.name === 'APOIO');
    if (!apoio || !this.eng || !this.hf || apoio.id == null) return false;

    const prevDias = apoio.R[4]?.[2]?.[1];
    for (let r = 1; r <= 5; r++) {
      const t = apoio.R[r]?.[2];
      if (!t || t[3] !== 'f') continue;
      const v: any = this.hf.getCellValue({ sheet: apoio.id, row: r - 1, col: 1 });
      const val = v != null && typeof v === 'object' ? v.value : v;
      if (typeof val === 'number' && Number.isFinite(val)) {
        t[1] = val;
      }
    }
    const nextDias = apoio.R[4]?.[2]?.[1];
    return prevDias !== nextDias;
  }

  private refreshSheetsDependentOnApoio(): void {
    try {
      if (
        localStorage.getItem('sync_por_grupo_from_0205') === 'true' ||
        localStorage.getItem('cleared_sheet_02.05.02') === 'true'
      ) {
        this.rebuild0205PorGrupo();
      }
    } catch {}
    this.syncExportacao(false);
  }

  private setupAutoDateRefresh(): void {
    const onCheckDate = () => {
      if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
      const todayKey = this.getLocalDateKey();
      if (todayKey === this.lastAutoDateKey) return;
      this.lastAutoDateKey = todayKey;

      const apoio = this.sheets.find((x) => x.name === 'APOIO');
      if (!apoio) return;
      const b3Formula = (apoio.f['3,2'] || '').toUpperCase();
      if (apoio.R[3]?.[2]?.[3] === 'f' && b3Formula.includes('TODAY')) {
        if (this.eng && this.hf && apoio.id != null) {
          try {
            this.hf.setCellContents({ sheet: apoio.id, row: 2, col: 1 }, [[apoio.f['3,2'] as any]]);
          } catch {}
          if (this.syncApoioFromEngine()) {
            this.refreshSheetsDependentOnApoio();
          }
        } else {
          this.ensureApoioAutoDates();
          this.refreshSheetsDependentOnApoio();
        }
        this.updFx();
        this.draw();
      }
    };

    if (typeof window !== 'undefined') {
      window.addEventListener('focus', onCheckDate);
    }
    if (typeof document !== 'undefined') {
      document.addEventListener('visibilitychange', onCheckDate);
    }
  }

  // ---------- motor de fórmulas ----------
  private startEngine() {
    try {
      const sh: Record<string, CellValue[][]> = {};
      for (const s of this.sheets) {
        const lim = s.name === BIG_SHEET ? LIM : s.maxc;
        const a: CellValue[][] = [];
        for (let r = 1; r <= s.maxr; r++) {
          const row: CellValue[] = new Array(lim).fill(null);
          const R = s.R[r];
          if (R) {
            for (let c = 1; c <= lim; c++) {
              const t = R[c];
              if (t) row[c - 1] = t[3] === 'f' ? s.f[r + ',' + c] : t[1];
            }
          }
          a.push(row);
        }
        sh[s.name] = a;
      }
      this.hf = HyperFormula.buildFromSheets(sh as any, {
        licenseKey: 'gpl-v3',
        useColumnIndex: true,
        accentSensitive: true,
        caseSensitive: false,
        decimalSeparator: ',',
        thousandSeparator: '.',
        functionArgSeparator: ';',
        arrayColumnSeparator: ',',
        arrayRowSeparator: ';',
        nullDate: { year: 1899, month: 12, day: 30 },
        maxRows: 100000,
      });
      for (const s of this.sheets) s.id = this.hf.getSheetId(s.name);
      this.eng = true;
      if (this.syncApoioFromEngine()) {
        this.refreshSheetsDependentOnApoio();
      }
      this.sheets.forEach((s) => s.cfr.forEach((r) => (r.cache = null)));
      this.setBadge('✔ fórmulas ativas', true);
      this.draw();
      this.updFx();

      // carrega o restante das colunas da aba grande em blocos de 100 linhas
      const big = this.sheets.find((s) => s.name === BIG_SHEET);
      if (!big) return;
      let r0 = 1;
      const step = () => {
        if (r0 > big.maxr || !this.hf) return;
        const r1 = Math.min(r0 + 99, big.maxr);
        const blk: CellValue[][] = [];
        for (let r = r0; r <= r1; r++) {
          const row: CellValue[] = new Array(big.maxc - LIM).fill(null);
          const R = big.R[r];
          if (R) for (let c = LIM + 1; c <= big.maxc; c++) {
            const t = R[c];
            if (t) row[c - LIM - 1] = t[1];
          }
          blk.push(row);
        }
        this.hf.setCellContents({ sheet: big.id!, row: r0 - 1, col: LIM }, blk as any);
        r0 = r1 + 1;
        if (r0 > big.maxr) this.setBadge('✔ fórmulas ativas', true);
        else this.setBadge('✔ fórmulas ativas · carregando ' + BIG_SHEET + ' ' + Math.round((r0 / big.maxr) * 100) + '%', true);
        setTimeout(step, 25);
      };
      setTimeout(step, 300);
    } catch (e) {
      console.error(e);
      this.setBadge('motor indisponível: ' + (e as Error).message, false);
    }
  }

  /** Valor atual da célula (calculado pelo motor quando for fórmula). */
  raw = (s: Sheet, r: number, c: number): CellValue => {
    const R = s.R[r];
    const t = R && R[c];
    if (!t) return null;
    if (t[3] === 'f' && this.eng && this.hf && s.id != null) {
      const v: any = this.hf.getCellValue({ sheet: s.id, row: r - 1, col: c - 1 });
      if (v != null && typeof v !== 'object') return v;
      if (v && typeof v === 'object' && v.value != null && v.value !== '#ERR') return v.value;
      if (t[1] != null) return t[1];
      return v && typeof v === 'object' ? v.value || '#ERR' : v;
    }
    return t[1];
  };

  rawText(s: Sheet, r: number, c: number): string {
    const t = s.R[r] && s.R[r]![c];
    if (!t) return '';
    if (t[3] === 'f') return '=' + String(s.f[cellKey(r, c)] || '').replace(/^=/, '').replace(/\b(TRUE|FALSE)\(\)/g, '$1');
    if (t[3] === 'x') {
      if (t[1] != null && t[1] !== '') {
        return typeof t[1] === 'number' ? String(t[1]).replace('.', ',') : String(t[1]);
      }
      return t[4] || '';
    }
    const v = t[1];
    return v == null ? '' : typeof v === 'number' ? String(v).replace('.', ',') : String(v);
  }

  // ---------- abas ----------
  private buildTabs() {
    const tabs = this.sheets
      .filter((s) => !s.hidden || this.ui.showHid)
      .map((s) => ({ index: s.i, name: s.name, hidden: !!s.hidden, color: s.tab ? '#' + s.tab.slice(2) : undefined }));
    this.setUi({ tabs, curIndex: this.cur ? this.cur.i : -1, curSheetName: this.cur ? this.cur.name : '' });
  }

  toggleHidden() {
    this.ui = { ...this.ui, showHid: !this.ui.showHid };
    this.buildTabs();
  }

  pickIndex(i: number) {
    this.pick(this.sheets[i]);
  }

  pick(s: Sheet) {
    this.commit(this.hooks.getEditValue?.());
    this.cur = s;
    this.ar = this.ac = this.er = this.ec = 1;
    this.sx = this.sy = 0;
    this.hooks.resetScroll();
    this.buildTabs();
    this.setUi({
      curIndex: this.cur ? this.cur.i : -1,
      curSheetName: this.cur ? this.cur.name : '',
      isExportSheet: this.cur ? this.cur.name === 'EXPORTAÇÃO' : false,
      isFaltaRiscoSheet: this.cur ? this.cur.name === 'FALTA / RISCO' : false,
      exportTableView: this.exportTableView,
    });
    this.hooks.layout();
    this.updFx();
    this.draw();
  }


  // ---------- seleção ----------
  updFx() {
    const s = this.cur;
    if (!s) return;
    const a = colL(Math.min(this.ac, this.ec)) + Math.min(this.ar, this.er);
    const b = colL(Math.max(this.ac, this.ec)) + Math.max(this.ar, this.er);
    const t = s.R[this.ar] && s.R[this.ar]![this.ac];

    let n = 0;
    let sum = 0;
    let cnt = 0;
    const r1 = Math.min(this.ar, this.er);
    const r2 = Math.min(Math.max(this.ar, this.er), s.maxr);
    const c1 = Math.min(this.ac, this.ec);
    const c2 = Math.max(this.ac, this.ec);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) <= 200000) {
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          const v = this.raw(s, r, c);
          if (v != null && v !== '') {
            cnt++;
            if (typeof v === 'number') {
              n++;
              sum += v;
            }
          }
        }
      }
    }
    this.setUi({
      nb: a === b ? a : a + ':' + b,
      fx: this.rawText(s, this.ar, this.ac),
      st1:
        t && t[3] === 'x' && (t[1] == null || t[1] === '')
          ? 'Fórmula com vínculo externo ou #REF! no Excel original — exibindo o último valor salvo.'
          : this.eng
            ? 'Pronto'
            : '',
      st2: cnt > 1 ? `Média: ${n ? gen(sum / n) : '-'}   Contagem: ${cnt}   Soma: ${gen(sum)}` : '',
    });
  }

  /** Devolve [linha, coluna] para uma posição (x,y) relativa à área de rolagem. 0 = cabeçalho. */
  hit(x: number, y: number): [number, number] {
    const s = this.cur!;
    const fw = s.X[s.fc + 1];
    const fh = s.Y[s.fr + 1];
    const c = x < HW ? 0 : bs(s.X, x - HW < fw ? x - HW : x - HW + this.sx, s.nc);
    const r = y < HH ? 0 : bs(s.Y, y - HH < fh ? y - HH : y - HH + this.sy, s.nr);
    return [r, c];
  }

  /** Início de clique/arrasto. */
  pointerDown(r: number, c: number, shift: boolean) {
    const s = this.cur!;
    this.commit(this.hooks.getEditValue?.());
    if (c === 0 && r === 0) {
      this.ar = 1;
      this.ac = 1;
      this.er = s.nr;
      this.ec = s.nc;
    } else if (c === 0) {
      if (!shift) {
        this.ar = r;
        this.ac = 1;
      }
      this.er = r;
      this.ec = s.nc;
    } else if (r === 0) {
      if (!shift) {
        this.ar = 1;
        this.ac = c;
      }
      this.er = s.nr;
      this.ec = c;
    } else if (shift) {
      this.er = r;
      this.ec = c;
    } else {
      this.ar = this.er = r;
      this.ac = this.ec = c;
    }
    this.updFx();
    this.draw();
  }

  pointerMove(r: number, c: number) {
    if (r > 0) this.er = r;
    if (c > 0) this.ec = c;
    this.updFx();
    this.draw();
  }

  /** Garante que a célula (r,c) fique visível. */
  show(r: number, c: number) {
    const s = this.cur!;
    const fw = s.X[s.fc + 1];
    const fh = s.Y[s.fr + 1];
    if (ensureSize(s, r, c)) this.hooks.layout();
    let left: number | null = null;
    let top: number | null = null;
    if (c > s.fc) {
      const l = s.X[c] - fw;
      const rr = s.X[c + 1] - fw;
      if (l < this.sx) left = l;
      else if (rr > this.sx + this.W - HW - fw) left = rr - (this.W - HW - fw);
    }
    if (r > s.fr) {
      const t = s.Y[r] - fh;
      const b = s.Y[r + 1] - fh;
      if (t < this.sy) top = t;
      else if (b > this.sy + this.H - HH - fh) top = b - (this.H - HH - fh);
    }
    if (left != null || top != null) this.hooks.scrollTo(left, top);
  }

  move(dr: number, dc: number, ext = false) {
    if (ext) {
      this.er = Math.max(1, this.er + dr);
      this.ec = Math.max(1, this.ec + dc);
      this.show(this.er, this.ec);
    } else {
      this.ar = Math.max(1, this.ar + dr);
      this.ac = Math.max(1, this.ac + dc);
      this.er = this.ar;
      this.ec = this.ac;
      this.show(this.ar, this.ac);
    }
    this.updFx();
    this.draw();
  }

  selectAll() {
    const s = this.cur!;
    this.ar = 1;
    this.ac = 1;
    this.er = s.maxr || 1;
    this.ec = s.maxc || 1;
    this.updFx();
    this.draw();
  }

  goHome() {
    this.ar = this.ac = this.er = this.ec = 1;
    this.show(1, 1);
    this.updFx();
    this.draw();
  }

  goEnd() {
    const s = this.cur!;
    this.ar = this.er = s.maxr;
    this.ac = this.ec = s.maxc;
    this.show(this.ar, this.ac);
    this.updFx();
    this.draw();
  }

  /** Caixa de nome: aceita referência (B2) ou intervalo (B2:D9). */
  gotoRange(text: string) {
    const g = pRange(text.toUpperCase());
    if (g) {
      this.ar = g[1];
      this.ac = g[0];
      this.er = g[3];
      this.ec = g[2];
      this.show(this.ar, this.ac);
      this.draw();
    }
    this.updFx();
    this.hooks.focusGrid();
  }

  setNb(v: string) {
    this.setUi({ nb: v });
  }
  setFx(v: string) {
    this.setUi({ fx: v });
  }

  /** Enter na barra de fórmulas. */
  submitFx() {
    this.put(this.cur!, this.ar, this.ac, this.ui.fx);
    this.move(1, 0);
    this.hooks.focusGrid();
  }

  cancelFx() {
    this.updFx();
    this.hooks.focusGrid();
  }

  // ---------- edição ----------
  startEdit(init?: string) {
    const s = this.cur!;
    this.show(this.ar, this.ac);
    const initialText = init != null ? String(init) : this.rawText(s, this.ar, this.ac);
    // posições relativas ao #stage (a área de rolagem fica em baixo; o editor sobrepõe a célula)
    const edit = {
      left: this.cx(s, this.ac),
      top: this.cy(s, this.ar),
      width: Math.max(s.X[this.ac + 1] - s.X[this.ac], 80),
      height: s.Y[this.ar + 1] - s.Y[this.ar],
      value: initialText,
      nonce: ++this.editNonce,
      selectAll: init == null,
    };
    this.setUi({ edit, fx: initialText });
  }

  /** Reposiciona o editor depois que a rolagem de `show()` for aplicada. */
  refreshEditPosition() {
    const e = this.ui.edit;
    const s = this.cur;
    if (!e || !s) return;
    this.setUi({ edit: { ...e, left: this.cx(s, this.ac), top: this.cy(s, this.ar) } });
  }

  setEditValue(v: string) {
    if (!this.ui.edit) return;
    this.setUi({ edit: { ...this.ui.edit, value: v }, fx: v });
  }

  get editing() {
    return this.ui.edit != null;
  }

  commit(val?: string) {
    const e = this.ui.edit;
    if (!e) return;
    const fromDom = this.hooks.getEditValue?.();
    const finalVal = val !== undefined ? val : (fromDom !== undefined && fromDom !== '' ? fromDom : e.value);
    this.setUi({ edit: null });
    this.put(this.cur!, this.ar, this.ac, finalVal);
    this.updFx();
    this.draw();
  }

  cancelEdit() {
    if (!this.ui.edit) return;
    this.setUi({ edit: null });
    this.updFx();
    this.hooks.focusGrid();
  }

  // ---------- gravação de células ----------
  put(s: Sheet, r: number, c: number, txt: string | null, noDraw = false) {
    if (ensureSize(s, r, c) && s === this.cur) this.hooks.layout();
    const k = cellKey(r, c);
    let t = s.R[r] && s.R[r]![c];
    const text = txt == null ? '' : String(txt);
    if (!t && text === '') return;

    const startedTx = !noDraw && !this.recalculating && !this.isUndoing && !this.activeUndoTx;
    if (startedTx) this.beginUndoTx(s);

    try {
      if (this.activeUndoTx) {
        this.recordUndoCell(s, r, c);
      }
      const trackPorGrupo = !noDraw && !this.recalculating && s.name === '02.05.02 POR GRUPO' && r >= 2;
      const porGrupoCodCol = trackPorGrupo ? this.getPorGrupoCodCol(s) : 4;
      const prevPorGrupoCod = trackPorGrupo ? String(s.R[r]?.[porGrupoCodCol]?.[1] ?? '').trim() : '';
      if (!t) {
        t = [c, null, 0] as CellTuple;
        (s.R[r] = s.R[r] || [])[c] = t;
        s.cells[r] = s.cells[r] || [];
        s.cells[r].push(t);
      }
      t.length = 3;
      let content: CellValue | string;
      if (text[0] === '=' && text.length > 1) {
        const f = toFormula(text);
        s.f[k] = f;
        t[3] = 'f';
        t[1] = null;
        content = f;
      } else {
        delete s.f[k];
        const v = parseInput(text);
        t[1] = v;
        content = v;
      }
      s.maxr = Math.max(s.maxr, r);
      s.maxc = Math.max(s.maxc, c);
      this.store.queue(s.name, r, c, text);
      if (this.eng && this.hf && s.id != null) {
        try {
          this.hf.setCellContents({ sheet: s.id, row: r - 1, col: c - 1 }, [[content as any]]);
        } catch (e) {
          console.warn(e);
        }
      }

      if (!this.recalculating) {
        this.recalculating = true;
        try {
          if (this.activeUndoTx) {
            const auxScanMax = Math.min(Math.max(s.maxc, 15), 25);
            for (let cc = 1; cc <= auxScanMax; cc++) {
              this.recordUndoCell(s, r, cc);
            }
          }
          let changedAux: Array<[number, number, any]> = [];
          if (s.name === 'PUXADA') {
            changedAux = recalcPuxadaSheet(s);
          } else if (s.name === 'EXPORTAÇÃO') {
            changedAux = this.handleExportacaoCellEdit(r, c, t[1]);
          } else {
            changedAux = handleGenericSheetCodeLookup(s, r, c, t[1]);
          }
          for (const [cr, cc, cv] of changedAux) {
            const valStr = cv == null ? '' : String(cv);
            this.store.queue(s.name, cr, cc, valStr);
            if (this.eng && this.hf && s.id != null) {
              try {
                this.hf.setCellContents({ sheet: s.id, row: cr - 1, col: cc - 1 }, [[cv as any]]);
              } catch (e) {
                // ignore
              }
            }
          }
        } finally {
          this.recalculating = false;
        }
      }

      for (const x of this.sheets) for (const rl of x.cfr) rl.cache = null;

      if (s.name === 'APOIO' && c === 2 && r >= 1 && r <= 5) {
        if (this.eng && this.hf && s.id != null) {
          const diasChanged = this.syncApoioFromEngine();
          if (diasChanged || r === 4) {
            this.refreshSheetsDependentOnApoio();
          }
        } else {
          this.ensureApoioAutoDates();
          this.refreshSheetsDependentOnApoio();
        }
      }

      // Edição manual em 02.05.02, 02.05.02 POR GRUPO, 02.03.04 ou 03.0519: recalcula 02.05.02 POR GRUPO e EXPORTAÇÃO.
      if (!noDraw && !this.recalculating) {
        const clearOverrideCodes: string[] = [];
        if (prevPorGrupoCod) clearOverrideCodes.push(prevPorGrupoCod);
        if (trackPorGrupo) {
          const nextPorGrupoCod = String(s.R[r]?.[porGrupoCodCol]?.[1] ?? '').trim();
          if (nextPorGrupoCod) clearOverrideCodes.push(nextPorGrupoCod);
        }
        this.afterSheetDataChanged(s, { clearOverrideCodes });
      }
      if (!noDraw) this.draw();
    } finally {
      if (startedTx) this.commitUndoTx();
    }
  }

  private beginUndoTx(s: Sheet) {
    let wasClearedFlag = false;
    try {
      wasClearedFlag = localStorage.getItem('cleared_sheet_' + s.name) === 'true';
    } catch {}
    this.activeUndoTx = {
      sheetName: s.name,
      prevMaxr: s.maxr,
      prevMaxc: s.maxc,
      wasClearedFlag,
      sel: { ar: this.ar, ac: this.ac, er: this.er, ec: this.ec },
      changes: new Map(),
    };
  }

  private recordUndoCell(s: Sheet, r: number, c: number) {
    if (!this.activeUndoTx || this.activeUndoTx.sheetName !== s.name) return;
    const k = `${r},${c}`;
    if (!this.activeUndoTx.changes.has(k)) {
      this.activeUndoTx.changes.set(k, { r, c, prevText: this.rawText(s, r, c) });
    }
  }

  private commitUndoTx() {
    const entry = this.activeUndoTx;
    this.activeUndoTx = null;
    if (!entry) return;
    const sh = this.sheets.find((x) => x.name === entry.sheetName);
    if (sh) {
      for (const [k, ch] of entry.changes) {
        if (this.rawText(sh, ch.r, ch.c) === ch.prevText) {
          entry.changes.delete(k);
        }
      }
    }
    if (entry.changes.size === 0) return;
    this.undoStack.push(entry);
    if (this.undoStack.length > 60) this.undoStack.shift();
    this.setUi({ canUndo: this.undoStack.length > 0 });
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  undo() {
    if (this.ui.edit) {
      const curSheet = this.cur;
      const origText = curSheet ? this.rawText(curSheet, this.ar, this.ac) : '';
      const liveVal = this.hooks.getEditValue?.() ?? this.ui.edit.value;
      if (liveVal !== origText) {
        this.cancelEdit();
        this.setBadge('↩ Edição atual cancelada', true);
        return;
      }
      this.cancelEdit();
    }

    const entry = this.undoStack.pop();
    if (!entry) {
      this.setUi({ canUndo: false });
      this.setBadge('Nenhuma alteração recente para desfazer.', false);
      return;
    }

    const s = this.sheets.find((x) => x.name === entry.sheetName);
    if (!s) {
      this.setUi({ canUndo: this.undoStack.length > 0 });
      return;
    }

    const affectedCodes = new Set<string>();
    const porGrupoCodCol = s.name === '02.05.02 POR GRUPO' ? this.getPorGrupoCodCol(s) : 4;
    if (s.name === '02.05.02 POR GRUPO') {
      for (const ch of entry.changes.values()) {
        const curCod = s.R[ch.r]?.[porGrupoCodCol]?.[1];
        if (curCod != null && String(curCod).trim()) affectedCodes.add(String(curCod).trim());
      }
    }

    this.isUndoing = true;
    try {
      this.batch(() => {
        for (const ch of entry.changes.values()) {
          this.put(s, ch.r, ch.c, ch.prevText, true);
        }
      });

      s.maxr = Math.max(1, entry.prevMaxr);
      s.maxc = Math.max(1, entry.prevMaxc);
      s.nr = Math.max(s.maxr + 30, 100);
      axes(s, 1, 1);

      if (s.name === 'PUXADA') {
        const changedAux = recalcPuxadaSheet(s);
        for (const [cr, cc, cv] of changedAux) {
          this.store.queue(s.name, cr, cc, cv == null ? '' : String(cv));
          if (this.eng && this.hf && s.id != null) {
            try {
              this.hf.setCellContents({ sheet: s.id, row: cr - 1, col: cc - 1 }, [[cv as any]]);
            } catch {}
          }
        }
      }

      if (entry.wasClearedFlag === false) {
        try {
          localStorage.removeItem('cleared_sheet_' + s.name);
        } catch {}
      }

      if (s.name === '02.05.02 POR GRUPO') {
        for (const ch of entry.changes.values()) {
          const restoredCod = s.R[ch.r]?.[porGrupoCodCol]?.[1];
          if (restoredCod != null && String(restoredCod).trim()) affectedCodes.add(String(restoredCod).trim());
        }
      }

      this.afterSheetDataChanged(s, { clearOverrideCodes: affectedCodes });

      if (this.cur?.name !== s.name) {
        this.pick(s);
      }

      this.ar = Math.max(1, entry.sel.ar);
      this.ac = Math.max(1, entry.sel.ac);
      this.er = Math.max(1, entry.sel.er);
      this.ec = Math.max(1, entry.sel.ec);
      this.show(this.ar, this.ac);
      this.hooks.layout();
      this.updFx();
      this.draw();
    } finally {
      this.isUndoing = false;
      this.setUi({ canUndo: this.undoStack.length > 0 });
    }

    const label = s.name === '03.0519' ? '03.05.19' : s.name;
    this.setBadge(`↩ Alteração desfeita em ${label}`, true);
    this.hooks.focusGrid();
  }

  private getPorGrupoCodCol(s: Sheet): number {
    let colCod = 4;
    const hRow = s.R[1];
    if (hRow) {
      for (let c = 1; c < hRow.length; c++) {
        const cell = hRow[c];
        if (!cell || cell[1] == null) continue;
        const txt = String(cell[1])
          .trim()
          .toUpperCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '');
        if (/^(CODIGO|COD|PRODUTO)$/.test(txt)) {
          colCod = c;
          break;
        }
      }
    }
    return colCod;
  }

  private collectCodesInRange(s: Sheet, r1: number, r2: number): string[] {
    if (s.name !== '02.05.02 POR GRUPO' || !s.R) return [];
    const colCod = this.getPorGrupoCodCol(s);
    const out: string[] = [];
    const start = Math.max(2, r1);
    const end = Math.min(s.maxr, r2);
    for (let r = start; r <= end; r++) {
      const rawCod = s.R[r]?.[colCod]?.[1];
      if (rawCod != null) {
        const cod = String(rawCod).trim();
        if (cod) out.push(cod);
      }
    }
    return out;
  }

  private clearCategoryOverridesForCodes(codes?: Iterable<string>) {
    try {
      const raw = localStorage.getItem('export_category_overrides_v2');
      if (!raw) return;
      if (!codes) {
        localStorage.removeItem('export_category_overrides_v2');
        return;
      }
      const parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== 'object') return;
      let changed = false;
      for (const c of codes) {
        const key = String(c).trim();
        if (key && key in parsed) {
          delete parsed[key];
          changed = true;
        }
      }
      if (changed) {
        if (Object.keys(parsed).length === 0) {
          localStorage.removeItem('export_category_overrides_v2');
        } else {
          localStorage.setItem('export_category_overrides_v2', JSON.stringify(parsed));
        }
      }
    } catch {}
  }

  private afterSheetDataChanged(
    s: Sheet,
    opts?: { clearOverrideCodes?: Iterable<string>; clearAllOverrides?: boolean },
  ) {
    if (
      s.name !== '02.05.02' &&
      s.name !== '02.05.02 POR GRUPO' &&
      s.name !== '02.03.04' &&
      s.name !== '03.0519' &&
      s.name !== '03.05.19'
    ) {
      return;
    }

    if (s.name === '02.05.02') {
      try {
        localStorage.setItem('sync_por_grupo_from_0205', 'true');
      } catch {}
      this.rebuild0205PorGrupo();
    } else if (s.name === '02.05.02 POR GRUPO') {
      this.porGrupoLocallyEdited = true;
      try {
        if (s.maxr >= 2) {
          localStorage.removeItem('cleared_sheet_' + s.name);
        }
        const savedMaxrStr = localStorage.getItem('sheet_maxr_' + s.name);
        if (savedMaxrStr) {
          const savedMaxr = parseInt(savedMaxrStr, 10) || 1;
          if (s.maxr > savedMaxr) {
            localStorage.setItem('sheet_maxr_' + s.name, String(s.maxr));
          }
        }
      } catch {}
      if (opts?.clearAllOverrides) {
        this.clearCategoryOverridesForCodes();
      } else if (opts?.clearOverrideCodes) {
        this.clearCategoryOverridesForCodes(opts.clearOverrideCodes);
      }
    } else {
      try {
        if (localStorage.getItem('sync_por_grupo_from_0205') === 'true') {
          this.rebuild0205PorGrupo();
        }
      } catch {}
    }

    this.syncExportacao(false);
  }

  /**
   * Garante que itens cadastrados em EXPORTACAO_MASTER_ITEMS (ex.: 10537, 20533 com saldo zero)
   * existam em 02.05.02 POR GRUPO caso um cache antigo de sheet_maxr tenha cortado essas linhas.
   */
  private ensureMissingMasterItemsInPorGrupo() {
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    if (!s0205Grp || !s0205 || s0205.maxr < 2) return;
    try {
      if (
        localStorage.getItem('cleared_sheet_02.05.02 POR GRUPO') === 'true' ||
        localStorage.getItem('cleared_sheet_02.05.02') === 'true' ||
        localStorage.getItem('migrated_zero_stock_por_grupo_v1') === 'true'
      ) {
        return;
      }
    } catch {}

    const colCod = this.getPorGrupoCodCol(s0205Grp);
    const existing = new Set<string>();
    for (let r = 2; r <= s0205Grp.maxr; r++) {
      const cod = s0205Grp.R[r]?.[colCod]?.[1];
      if (cod != null && String(cod).trim()) existing.add(String(cod).trim());
    }

    const sEst = this.sheets.find((x) => x.name === 'ESTOQUE');
    const curvaMap = new Map<string, string>();
    if (sEst?.R) {
      for (let r = 2; r <= sEst.maxr; r++) {
        const row = sEst.R[r];
        if (!row) continue;
        const c = String(row[5]?.[1] ?? '').trim();
        const cv = String(row[4]?.[1] ?? '').trim().toUpperCase();
        if (c && cv) curvaMap.set(c, cv);
      }
    }

    const missing = EXPORTACAO_MASTER_ITEMS.filter((it) => {
      const cod = String(it.codigo).trim();
      return cod && cod !== '6185' && !existing.has(cod);
    }).sort(
      (a, b) =>
        a.grupo.localeCompare(b.grupo, 'pt-BR') ||
        a.embalagem.localeCompare(b.embalagem, 'pt-BR') ||
        (a.tipo || 'OW').localeCompare(b.tipo || 'OW', 'pt-BR') ||
        a.descricao.localeCompare(b.descricao, 'pt-BR'),
    );

    if (missing.length === 0) {
      try {
        localStorage.setItem('migrated_zero_stock_por_grupo_v1', 'true');
      } catch {}
      return;
    }

    let nextR = Math.max(1, s0205Grp.maxr) + 1;
    for (const it of missing) {
      const codStr = String(it.codigo).trim();
      const values: any[] = [
        it.grupo,
        it.embalagem,
        it.tipo || 'OW',
        it.codigo,
        it.descricao,
        it.unidade || 'cx',
        '0/00',
        '0/00',
        '0/00',
        '0/00',
        '0/00',
        '0/00',
        1,
        1,
        0,
        0,
        curvaMap.get(codStr) || 'C',
        0,
        'FALTA',
      ];
      const rowArr: CellTuple[] = [];
      const rSlot: CellTuple[] = [];
      for (let c = 1; c <= values.length; c++) {
        const tuple: CellTuple = [c, values[c - 1], 0];
        rowArr.push(tuple);
        rSlot[c] = tuple;
      }
      s0205Grp.R[nextR] = rSlot;
      s0205Grp.cells[String(nextR)] = rowArr;
      nextR++;
    }

    s0205Grp.maxr = nextR - 1;
    s0205Grp.maxc = Math.max(s0205Grp.maxc || 19, 19);
    s0205Grp.nr = Math.max(s0205Grp.maxr + 30, 100);
    axes(s0205Grp, 1, 1);

    try {
      const savedMaxrStr = localStorage.getItem('sheet_maxr_' + s0205Grp.name);
      if (savedMaxrStr) {
        const savedMaxr = parseInt(savedMaxrStr, 10) || 1;
        if (s0205Grp.maxr > savedMaxr) {
          localStorage.setItem('sheet_maxr_' + s0205Grp.name, String(s0205Grp.maxr));
        }
      }
      localStorage.setItem('migrated_zero_stock_por_grupo_v1', 'true');
    } catch {}
  }

  /**
   * Garante que os 84 itens cadastrados em EXPORTACAO_MASTER_ITEMS (saldo zero)
   * também estejam presentes na aba 02.05.02 caso um cache antigo de sheet_maxr tenha limitado a 260 linhas.
   */
  private ensureMissingMasterItemsIn020502() {
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    if (!s0205 || s0205.maxr < 2) return;
    try {
      if (
        localStorage.getItem('cleared_sheet_02.05.02') === 'true' ||
        localStorage.getItem('migrated_zero_stock_020502_v1') === 'true'
      ) {
        return;
      }
    } catch {}

    const existing = new Set<string>();
    for (let r = 2; r <= s0205.maxr; r++) {
      const cod = s0205.R[r]?.[4]?.[1];
      if (cod != null && String(cod).trim()) existing.add(String(cod).trim());
    }

    const missing = EXPORTACAO_MASTER_ITEMS.filter((it) => {
      const cod = String(it.codigo).trim();
      return cod && cod !== '6185' && !existing.has(cod);
    }).sort(
      (a, b) =>
        a.grupo.localeCompare(b.grupo, 'pt-BR') ||
        a.embalagem.localeCompare(b.embalagem, 'pt-BR') ||
        (a.tipo || 'OW').localeCompare(b.tipo || 'OW', 'pt-BR') ||
        a.descricao.localeCompare(b.descricao, 'pt-BR'),
    );

    if (missing.length === 0) {
      try {
        localStorage.setItem('migrated_zero_stock_020502_v1', 'true');
      } catch {}
      return;
    }

    let nextR = Math.max(1, s0205.maxr) + 1;
    for (const it of missing) {
      const desc = String(it.descricao || '').padEnd(45, ' ');
      const um = String(it.unidade || 'cx').padEnd(4, ' ');
      const rowCells: CellTuple[] = [
        [1, 1, 0],
        [2, 1, 0],
        [3, 0, 0],
        [4, it.codigo, 0],
        [5, desc, 0],
        [6, um, 0],
        [7, '          0/00 ', 0],
        [8, '          0/00', 0],
        [9, '          0/00', 0],
        [10, '          0/00 ', 0],
        [11, '          0/00 ', 0],
        [12, '          0/00 ', 0],
        [13, '          0/00 ', 0],
        [14, '          0/00 ', 0],
        [15, '          0/00 ', 0],
        [16, '          0/00 ', 0],
        [17, '          0/00 ', 0],
        [18, '          0/00 ', 0],
        [19, '          0/00 ', 0],
        [20, '          0/00 ', 0],
        [21, 0, 0],
        [22, ' ', 0],
        [23, 'PA', 0],
        [24, 1, 0],
        [25, 0, 0],
        [26, 0, 0],
        [27, 0, 0],
        [28, '            ', 0],
        [29, '            ', 0],
        [30, '                   ', 0],
        [31, '                   ', 0],
        [32, '                   ', 0],
        [33, '                   ', 0],
        [34, '                   ', 0],
        [35, '                   ', 0],
        [36, '               ', 0],
        [37, '          0/00 ', 0],
        [38, '          0/00 ', 0],
      ];
      const rSlot: CellTuple[] = [];
      for (const tuple of rowCells) {
        rSlot[tuple[0]] = tuple;
      }
      s0205.R[nextR] = rSlot;
      s0205.cells[String(nextR)] = rowCells;
      nextR++;
    }

    s0205.maxr = nextR - 1;
    s0205.maxc = Math.max(s0205.maxc || 38, 38);
    s0205.nr = Math.max(s0205.maxr + 30, 100);
    axes(s0205, 1, 1);

    try {
      const savedMaxrStr = localStorage.getItem('sheet_maxr_' + s0205.name);
      if (savedMaxrStr) {
        const savedMaxr = parseInt(savedMaxrStr, 10) || 1;
        if (s0205.maxr > savedMaxr) {
          localStorage.setItem('sheet_maxr_' + s0205.name, String(s0205.maxr));
        }
      }
      localStorage.setItem('migrated_zero_stock_020502_v1', 'true');
    } catch {}
  }

  private batch(fn: () => void) {
    if (this.eng && this.hf) this.hf.batch(fn);
    else fn();
  }

  clearSel() {
    const s = this.cur!;
    const r1 = Math.min(this.ar, this.er);
    const r2 = Math.min(Math.max(this.ar, this.er), s.maxr);
    const c1 = Math.min(this.ac, this.ec);
    const c2 = Math.min(Math.max(this.ac, this.ec), s.maxc);
    const affectedCodes = this.collectCodesInRange(s, r1, r2);
    if (!this.isUndoing) this.beginUndoTx(s);
    try {
      this.batch(() => {
        for (let r = r1; r <= r2; r++) {
          const R = s.R[r];
          if (R) for (let c = c1; c <= c2; c++) if (R[c] && (R[c]![1] != null || R[c]![3])) this.put(s, r, c, '', true);
        }
      });
    } finally {
      if (!this.isUndoing) this.commitUndoTx();
    }
    this.afterSheetDataChanged(s, { clearOverrideCodes: affectedCodes });
    this.updFx();
    this.draw();
  }

  // ---------- área de transferência ----------
  toTsv(): string {
    const s = this.cur!;
    const r1 = Math.min(this.ar, this.er);
    const r2 = Math.min(Math.max(this.ar, this.er), Math.max(s.maxr, r1));
    const c1 = Math.min(this.ac, this.ec);
    const c2 = Math.min(Math.max(this.ac, this.ec), Math.max(s.maxc, c1));
    const styles = this.data.styles;
    const out: string[] = [];
    for (let r = r1; r <= r2; r++) {
      const row: string[] = [];
      for (let c = c1; c <= c2; c++) {
        const t = s.R[r] && s.R[r]![c];
        const v = this.raw(s, r, c);
        row.push(
          v == null ? '' : t && t[2] && styles[t[2]].nf ? fmt(v, styles[t[2]].nf) : typeof v === 'number' ? String(v).replace('.', ',') : String(v),
        );
      }
      out.push(row.join('\t'));
    }
    return out.join('\n');
  }

  pasteText(tx: string) {
    const s = this.cur!;
    const rows = tx
      .replace(/\r/g, '')
      .replace(/\n$/, '')
      .split('\n')
      .map((l) => l.split('\t'));
    this.setBadge('⏳ colando…', false);
    setTimeout(() => {
      const r0 = Math.min(this.ar, this.er);
      const c0 = Math.min(this.ac, this.ec);
      const rEnd = r0 + rows.length - 1;
      const affectedCodes = new Set<string>(this.collectCodesInRange(s, r0, rEnd));
      if (!this.isUndoing) this.beginUndoTx(s);
      try {
        this.batch(() => {
          rows.forEach((row, i) => row.forEach((v, j) => this.put(s, r0 + i, c0 + j, v, true)));
        });
      } finally {
        if (!this.isUndoing) this.commitUndoTx();
      }
      for (const cod of this.collectCodesInRange(s, r0, rEnd)) {
        affectedCodes.add(cod);
      }
      this.afterSheetDataChanged(s, { clearOverrideCodes: affectedCodes });
      this.er = rEnd;
      this.ec = c0 + Math.max(...rows.map((r) => r.length)) - 1;
      this.ar = r0;
      this.setBadge(this.eng ? '✔ fórmulas ativas' : '', this.eng);
      this.updFx();
      this.draw();
    }, 20);
  }

  // ---------- exportação / backup ----------
  exportCsv() {
    const s = this.cur!;
    const styles = this.data.styles;
    const q = (v: string) => (/[";\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v);
    const out: string[] = [];
    for (let r = 1; r <= s.maxr; r++) {
      const row: string[] = [];
      for (let c = 1; c <= s.maxc; c++) {
        const v = this.raw(s, r, c);
        const t = s.R[r] && s.R[r]![c];
        row.push(q(v == null ? '' : fmt(v, t && styles[t[2]] && styles[t[2]].nf)));
      }
      out.push(row.join(';'));
    }
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob(['﻿' + out.join('\r\n')], { type: 'text/csv' }));
    a.download = s.name.replace(/[^\w.-]/g, '_') + '.csv';
    a.click();
  }

  downloadBackup() {
    return this.store.downloadBackup();
  }

  async resetToOriginal() {
    if (!confirm('Isso apagará as alterações salvas neste dispositivo e voltará aos dados originais. Continuar?')) return;
    try {
      await this.store.clear();
      location.reload();
    } catch (e) {
      alert('Não foi possível limpar as alterações: ' + (e as Error).message);
    }
  }

  findSheetByName(sheetName: string): Sheet | undefined {
    return this.sheets.find(
      (x) =>
        x.name === sheetName ||
        x.name.replace(/\s+/g, '') === sheetName.replace(/\s+/g, '') ||
        (sheetName.replace(/\./g, '') === '030519' && x.name.replace(/\./g, '') === '030519'),
    );
  }

  /**
   * Aciona a importação para a aba especificada ('02.05.02', '02.03.04' ou '03.0519').
   * Abre diretamente o seletor de arquivo (.xlsx, .xls, .csv, .txt, .tsv).
   */
  triggerImport(sheetName: string) {
    const s = this.findSheetByName(sheetName);
    if (!s) {
      this.setBadge(`Aba ${sheetName} não encontrada.`, false);
      return;
    }

    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx,.xls,.csv,.txt,.tsv';
    input.style.display = 'none';

    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      await this.importFromFile(s.name, file);
      if (input.parentNode) input.parentNode.removeChild(input);
    };

    document.body.appendChild(input);
    input.click();
  }

  /**
   * Importa linhas de um arquivo (.xlsx, .xls, .csv, .txt, .tsv) para a aba
   */
  async importFromFile(sheetName: string, file: File) {
    this.commit(this.hooks.getEditValue?.());
    const s = this.findSheetByName(sheetName);
    if (!s) return;
    const label = s.name === '03.0519' ? '03.05.19' : s.name;

    this.setBadge(`⏳ lendo arquivo ${file.name}…`, false);

    try {
      const buf = await file.arrayBuffer();
      // raw:true => textos como "1/07" ou "4/74" (caixa/unidade) NÃO são convertidos em data/número
      const wb = XLSX.read(buf, { type: 'array', raw: true, cellDates: false });
      const firstSheetName = wb.SheetNames[0];
      if (!firstSheetName) {
        this.setBadge('O arquivo não contém planilhas legíveis', false);
        return;
      }
      const ws = wb.Sheets[firstSheetName];
      const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });

      if (!rows || rows.length === 0) {
        this.setBadge('O arquivo selecionado está vazio', false);
        return;
      }

      // 02.05.02: recupera Saldo Atual / Disponível que vieram como número (data convertida)
      let reparados = 0;
      if (s.name === '02.05.02') reparados = reparar020502(rows);

      // Limpa dados anteriores no armazenamento e em memória antes de importar
      await this.store.clearSheet(s.name);

      // Detecta se a primeira linha é cabeçalho
      let startIdx = 0;
      if (rows.length > 1) {
        const firstRowStr = rows[0].map((v) => String(v || '').toLowerCase()).join(' ');
        if (
          firstRowStr.includes('codigo') ||
          firstRowStr.includes('código') ||
          firstRowStr.includes('produto') ||
          firstRowStr.includes('descricao') ||
          firstRowStr.includes('descrição') ||
          firstRowStr.includes('armazem') ||
          firstRowStr.includes('unb')
        ) {
          startIdx = 1;
        }
      }

      // Limpa dados anteriores a partir da linha 2
      const row1 = s.R[1];
      s.R = [undefined as any, row1];
      const cell1 = s.cells[1] || s.cells['1'] || [];
      s.cells = { '1': cell1 };
      if (s.f) {
        for (const k of Object.keys(s.f)) {
          if (Number(k.split(',')[0]) >= 2) delete s.f[k];
        }
      }

      let importedCount = 0;
      this.batch(() => {
        // Se for importação da 02.05.02 com cabeçalho na linha 1, atualiza os textos do cabeçalho mantendo estilos
        if (startIdx === 1 && s.name === '02.05.02' && rows[0]) {
          for (let j = 0; j < rows[0].length; j++) {
            const hVal = rows[0][j];
            if (hVal != null && String(hVal).trim() !== '') {
              const existing = s.R[1]?.[j + 1];
              if (existing) {
                existing[1] = String(hVal);
                this.store.queue(s.name, 1, j + 1, String(hVal));
              } else {
                this.put(s, 1, j + 1, String(hVal), true);
              }
            }
          }
        }

        for (let i = startIdx; i < rows.length; i++) {
          const rowData = rows[i];
          if (!rowData || rowData.length === 0) continue;
          const hasVal = rowData.some((v) => v != null && String(v).trim() !== '');
          if (!hasVal) continue;

          const targetRow = 2 + importedCount;
          for (let j = 0; j < rowData.length; j++) {
            const val = rowData[j];
            if (val != null && val !== '') {
              this.put(s, targetRow, j + 1, String(val), true);
            }
          }
          importedCount++;
        }

        s.maxr = Math.max(1, importedCount + 1);
        s.nr = Math.max(s.maxr + 30, 100);
        axes(s, 1, 1);
      });

      try {
        localStorage.removeItem('cleared_sheet_' + s.name);
        localStorage.setItem('sheet_maxr_' + s.name, String(s.maxr));
        if (s.name === '02.05.02') {
          localStorage.setItem('sync_por_grupo_from_0205', 'true');
        }
      } catch {}

      initProductCatalog(this.sheets);
      const puxada = this.sheets.find((x) => x.name === 'PUXADA');
      if (puxada) recalcPuxadaSheet(puxada);

      let porGrupoUpdated = false;
      let porGrupoCount = 0;
      if (s.name === '02.05.02') {
        porGrupoCount = this.rebuild0205PorGrupo();
        porGrupoUpdated = true;
      } else {
        try {
          if (localStorage.getItem('sync_por_grupo_from_0205') === 'true') {
            porGrupoCount = this.rebuild0205PorGrupo();
          }
        } catch {}
      }

      if (s.name === '02.05.02 POR GRUPO') {
        this.clearCategoryOverridesForCodes();
      }
      this.syncExportacao(false);

      this.setBadge(
        `✔ Aba ${label} importada (${importedCount} linhas)` +
          (porGrupoUpdated ? ` — 02.05.02 POR GRUPO atualizada (${porGrupoCount} itens)` : '') +
          (reparados ? ` — ${reparados} valor(es) de Disponível/Saldo corrigido(s)` : '') +
          '!',
        true,
      );
      this.hooks.layout();
      this.updFx();
      this.draw();
    } catch (err) {
      console.error(err);
      this.setBadge(`Erro ao importar ${file.name}: ${(err as Error).message}`, false);
    }
  }

  /**
   * Importa a base padrão/modelo da aba
   */
  async importarPadrao(sheetName: string) {
    if (sheetName === '02.05.02') {
      await this.importar020502();
      return;
    }

    this.commit(this.hooks.getEditValue?.());
    const s = this.findSheetByName(sheetName);
    const rawSheet = this.data?.sheets.find((x) => x.name === (s ? s.name : sheetName));
    if (!s || !rawSheet) {
      this.setBadge(`Dados originais da aba ${sheetName} não encontrados.`, false);
      return;
    }
    const label = s.name === '03.0519' ? '03.05.19' : s.name;

    this.setBadge(`⏳ restaurando base padrão de ${label}…`, false);
    setTimeout(() => {
      this.batch(() => {
        const row1 = s.R[1];
        s.R = [undefined as any, row1];
        const cell1 = s.cells[1] || s.cells['1'] || [];
        s.cells = { '1': cell1 };

        let count = 0;
        for (const [rStr, row] of Object.entries(rawSheet.cells)) {
          const r = Number(rStr);
          if (r < 2) continue;
          for (const c of row) {
            if (c[1] != null && c[1] !== '') {
              this.put(s, r, c[0], String(c[1]), true);
            }
          }
          count++;
        }
        s.maxr = Math.max(1, rawSheet.maxr);
        s.nr = Math.max(s.maxr + 30, 100);
        axes(s, 1, 1);
      });

      try {
        localStorage.removeItem('cleared_sheet_' + s.name);
      } catch {}

      initProductCatalog(this.sheets);
      const puxada = this.sheets.find((x) => x.name === 'PUXADA');
      if (puxada) recalcPuxadaSheet(puxada);
      if (s.name === '02.05.02 POR GRUPO') {
        this.clearCategoryOverridesForCodes();
      }
      this.syncExportacao(false);

      this.setBadge(`✔ Base padrão da aba ${label} restaurada!`, true);
      this.hooks.layout();
      this.updFx();
      this.draw();
    }, 30);
  }

  /**
   * Apaga todos os registros de uma aba a partir da linha 2 (mantendo o cabeçalho intacto)
   * Executa imediatamente de forma segura sem ser bloqueado por diálogos de sandbox.
   */
  async apagarAba(sheetName: string) {
    this.commit(this.hooks.getEditValue?.());
    const s = this.findSheetByName(sheetName);
    if (!s) {
      this.setBadge(`Aba ${sheetName} não encontrada.`, false);
      return;
    }
    const label = s.name === '03.0519' ? '03.05.19' : s.name;

    this.setBadge(`⏳ apagando registros da aba ${label}…`, false);

    const prevMaxr = Math.max(
      s.maxr || 0,
      s.nr || 0,
      s.R.length,
      ...Object.keys(s.cells || {}).map(Number),
    );

    if (s.maxr >= 2 && s.maxr <= 5000) {
      const changes = new Map<string, { r: number; c: number; prevText: string }>();
      for (let r = 2; r <= s.maxr; r++) {
        const row = s.R[r];
        if (!row) continue;
        for (let c = 1; c < row.length; c++) {
          const cell = row[c];
          if (!cell) continue;
          const pt = this.rawText(s, r, c);
          if (pt !== '') {
            changes.set(`${r},${c}`, { r, c, prevText: pt });
          }
        }
      }
      if (changes.size > 0) {
        this.undoStack.push({
          sheetName: s.name,
          prevMaxr: s.maxr,
          prevMaxc: s.maxc,
          wasClearedFlag: false,
          sel: { ar: this.ar, ac: this.ac, er: this.er, ec: this.ec },
          changes,
        });
        if (this.undoStack.length > 60) this.undoStack.shift();
        this.setUi({ canUndo: true });
      }
    }

    // 1. Limpa todas as linhas a partir da linha 2 em s.R
    const row1 = s.R[1];
    s.R = [undefined as any, row1];

    // 2. Limpa todas as células a partir da linha 2 em s.cells
    const cell1 = s.cells[1] || s.cells['1'] || [];
    s.cells = { '1': cell1 };

    // 3. Limpa fórmulas associadas da linha 2 em diante em s.f
    if (s.f) {
      for (const k of Object.keys(s.f)) {
        const r = Number(k.split(',')[0]);
        if (r >= 2) {
          delete s.f[k];
        }
      }
    }

    // 4. Redefine limites e recalcula eixos de altura/posição
    s.maxr = 1;
    s.nr = Math.max(30, s.fr + 10);
    axes(s, 1, 1);

    // 5. Limpa conteúdo no motor HyperFormula
    if (this.eng && this.hf && s.id != null) {
      try {
        const totalCols = Math.max(s.maxc, 50);
        const rowsToClear = Math.max(prevMaxr, 300);
        const emptyBlock = Array.from({ length: rowsToClear }, () =>
          new Array(totalCols).fill(null),
        );
        this.hf.setCellContents({ sheet: s.id, row: 1, col: 0 }, emptyBlock as any);
      } catch (e) {
        console.warn('Erro ao limpar HyperFormula:', e);
      }
    }

    // 6. Persiste limpeza no armazenamento local (IndexedDB e localStorage)
    try {
      localStorage.setItem('cleared_sheet_' + s.name, 'true');
      localStorage.removeItem('sheet_maxr_' + s.name);
      if (s.name === '02.05.02') {
        localStorage.setItem('sync_por_grupo_from_0205', 'true');
      }
    } catch {}
    await this.store.clearSheet(s.name);

    // 7. Recalcula tabelas dependentes (catálogo, PUXADA, 02.05.02 POR GRUPO, EXPORTAÇÃO)
    initProductCatalog(this.sheets);
    const puxada = this.sheets.find((x) => x.name === 'PUXADA');
    if (puxada) recalcPuxadaSheet(puxada);

    if (s.name === '02.05.02') {
      this.rebuild0205PorGrupo();
    } else {
      try {
        if (localStorage.getItem('sync_por_grupo_from_0205') === 'true') {
          this.rebuild0205PorGrupo();
        }
      } catch {}
    }

    if (s.name === '02.05.02 POR GRUPO') {
      this.clearCategoryOverridesForCodes();
    }
    this.syncExportacao(false);

    // 8. Se a aba for a atual, redefine a seleção para a linha 1
    if (this.cur === s) {
      this.ar = 1;
      this.ac = 1;
      this.er = 1;
      this.ec = 1;
      this.hooks.resetScroll?.();
    }

    this.setBadge(
      s.name === '02.05.02'
        ? `✔ Aba ${label} e 02.05.02 POR GRUPO apagadas com sucesso!`
        : `✔ Aba ${label} apagada com sucesso!`,
      true,
    );
    this.hooks.layout();
    this.updFx();
    this.draw();
  }

  async apagar020502() {
    await this.apagarAba('02.05.02');
  }

  async importar020502() {
    this.commit(this.hooks.getEditValue?.());
    const s = this.sheets.find((x) => x.name === '02.05.02');
    if (!s) {
      this.setBadge('Aba 02.05.02 não encontrada.', false);
      return;
    }

    this.setBadge('⏳ importando dados para 02.05.02…', false);
    await this.store.clearSheet(s.name);

    const row1 = s.R[1];
    s.R = [undefined as any, row1];
    const cell1 = s.cells[1] || s.cells['1'] || [];
    s.cells = { '1': cell1 };

    this.batch(() => {
      ESTOQUE_GRUPO_ITEMS.forEach((item, idx) => {
        const r = idx + 2;
        this.put(s, r, 1, String(item.arm), true);
        this.put(s, r, 2, String(item.dep), true);
        this.put(s, r, 3, '0', true);
        this.put(s, r, 4, String(item.codigo), true);
        this.put(s, r, 5, String(item.descricao), true);
        this.put(s, r, 6, String(item.unidade), true);
        this.put(s, r, 7, String(item.saldoAnt), true);
        this.put(s, r, 8, String(item.entradas), true);
        this.put(s, r, 9, String(item.saidas), true);
        this.put(s, r, 10, String(item.saldoAtual), true);
        this.put(s, r, 11, String(item.transito), true);
        this.put(s, r, 12, String(item.disponivel), true);
        this.put(s, r, 13, String(item.inventario), true);
        this.put(s, r, 14, String(item.diferenca), true);
        this.put(s, r, 15, String(item.diferenca), true);
        if (item.custoMedio != null) this.put(s, r, 25, String(item.custoMedio), true);
        if (item.valorizacao != null) this.put(s, r, 26, String(item.valorizacao), true);
        if (item.curva) this.put(s, r, 27, String(item.curva), true);
        if (item.dEstoque != null) this.put(s, r, 28, String(item.dEstoque), true);
        if (item.status) this.put(s, r, 29, String(item.status), true);
      });
      s.maxr = Math.max(1, ESTOQUE_GRUPO_ITEMS.length + 1);
      s.nr = Math.max(s.maxr + 30, 100);
      axes(s, 1, 1);
    });

    try {
      localStorage.removeItem('cleared_sheet_' + s.name);
      localStorage.setItem('sheet_maxr_' + s.name, String(s.maxr));
      localStorage.setItem('sync_por_grupo_from_0205', 'true');
    } catch {}

    initProductCatalog(this.sheets);
    const puxada = this.sheets.find((x) => x.name === 'PUXADA');
    if (puxada) recalcPuxadaSheet(puxada);
    const porGrupoCount = this.rebuild0205PorGrupo();
    this.syncExportacao(false);

    this.setBadge(
      `✔ 02.05.02 importada (${ESTOQUE_GRUPO_ITEMS.length} itens) e 02.05.02 POR GRUPO atualizada (${porGrupoCount} itens)!`,
      true,
    );
    this.hooks.layout();
    this.updFx();
    this.draw();
  }


  // ---------- Gerenciamento da Aba de Exportação ----------
  getFilteredExportItems(): ExportItem[] {
    let list = this.exportItems.filter((it) => String(it.codigo).trim() !== '6185');
    const { secao, grupo, embalagem, status, search } = this.exportFilter;
    if (secao) {
      const sec = findExportSection(secao);
      if (sec) {
        list = list.filter((it) => sec.match(it));
      }
    }
    if (grupo) {
      list = list.filter((it) => it.grupo.toUpperCase() === grupo.toUpperCase());
    }
    if (embalagem) {
      list = list.filter((it) => it.embalagem.toUpperCase() === embalagem.toUpperCase());
    }
    if (status) {
      list = list.filter((it) => it.status.toUpperCase() === status.toUpperCase());
    }
    if (search) {
      const q = search.toLowerCase().trim();
      list = list.filter(
        (it) =>
          String(it.codigo).toLowerCase().includes(q) ||
          it.descricao.toLowerCase().includes(q) ||
          it.grupo.toLowerCase().includes(q) ||
          it.embalagem.toLowerCase().includes(q),
      );
    }

    if (secao || embalagem) {
      return sortByDescricaoAsc(list);
    }
    return sortExportItemsByStandardOrder(list);
  }

  setExportFilter(filter: Partial<ExportFilterState>) {
    this.exportFilter = { ...this.exportFilter, ...filter };
    this.rebuildExportSheet();
    this.setUi({});
  }

  toggleExportTableView() {
    this.exportTableView = !this.exportTableView;
    this.setUi({ exportTableView: this.exportTableView });
  }

  private loadManualVmMap(): Map<string, number> {
    const map = new Map<string, number>();
    try {
      const raw = localStorage.getItem('export_vm_manual_v1');
      if (!raw) return map;
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') {
        for (const [k, v] of Object.entries(parsed)) {
          const num = Number(v);
          if (Number.isFinite(num) && num > 0) map.set(String(k).trim(), num);
        }
      }
    } catch {}
    return map;
  }

  private saveManualVmMap() {
    try {
      const out: Record<string, number> = {};
      for (const it of this.exportItems) {
        if (it.vmManual && Number.isFinite(it.vmDiaria) && it.vmDiaria > 0) {
          out[String(it.codigo).trim()] = it.vmDiaria;
        }
      }
      if (Object.keys(out).length === 0) {
        localStorage.removeItem('export_vm_manual_v1');
      } else {
        localStorage.setItem('export_vm_manual_v1', JSON.stringify(out));
      }
    } catch {}
  }

  async saveChanges() {
    if (this.ui.edit) {
      this.commit(this.hooks.getEditValue?.());
    }
    this.setUi({ saving: true });
    try {
      this.saveCategoryOverrides();
      this.saveManualVmMap();

      const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
      if (s0205Grp) {
        let shouldSnapshotPorGrupo = false;
        try {
          shouldSnapshotPorGrupo =
            this.porGrupoLocallyEdited && localStorage.getItem('sync_por_grupo_from_0205') === 'true';
        } catch {}

        if (shouldSnapshotPorGrupo) {
          await this.store.clearSheet(s0205Grp.name);
          for (let r = 2; r <= s0205Grp.maxr; r++) {
            const row = s0205Grp.R[r];
            if (!row) continue;
            for (let c = 1; c < row.length; c++) {
              const cell = row[c];
              if (!cell) continue;
              const txt = this.rawText(s0205Grp, r, c);
              if (txt !== '') {
                this.store.queue(s0205Grp.name, r, c, txt);
              }
            }
          }
          try {
            localStorage.removeItem('sync_por_grupo_from_0205');
            localStorage.setItem('sheet_maxr_' + s0205Grp.name, String(s0205Grp.maxr));
          } catch {}
        } else if (this.porGrupoLocallyEdited) {
          try {
            localStorage.setItem('sheet_maxr_' + s0205Grp.name, String(s0205Grp.maxr));
          } catch {}
        }
      }

      await this.store.flush();
      this.setUi({ hasUnsaved: false, saving: false });
      this.setBadge('✔ Alterações salvas neste dispositivo!', true);
    } catch (e) {
      this.setUi({ saving: false });
      this.setBadge('⚠ Erro ao salvar: ' + (e as Error).message, false);
    }
    this.hooks.focusGrid();
  }

  setVmDiaria(codigo: string | number, newVm: number) {
    const item = this.exportItems.find((x) => String(x.codigo) === String(codigo));
    if (item) {
      item.vmDiaria = Math.max(newVm, 0.1);
      item.vmManual = true;
      Object.assign(item, computeExportMetrics(item.estoque, item.vmDiaria));
      this.saveManualVmMap();
      this.rebuildExportSheet();
      this.setUi({});
    }
  }

  setEstoque(codigo: string | number, newEst: number) {
    const item = this.exportItems.find((x) => String(x.codigo) === String(codigo));
    if (item) {
      item.estoque = Math.max(0, newEst);
      Object.assign(item, computeExportMetrics(item.estoque, item.vmDiaria));
      this.rebuildExportSheet();
      this.setUi({});
    }
  }

  handleExportacaoCellEdit(r: number, c: number, val: any): Array<[number, number, any]> {
    if (r < 2) return [];
    const s = this.findSheetByName('EXPORTAÇÃO');
    if (!s || !s.R || !s.R[r]) return [];

    const codCell = s.R[r][4];
    if (!codCell || codCell[1] == null) return [];
    const cod = String(codCell[1]).trim();
    const item = this.exportItems.find((x) => String(x.codigo) === cod);
    if (!item) return [];

    const st = getRegisteredExportStyles();

    if (c === 7) {
      // Editou ESTOQUE
      const num = parseStockNumber(val);
      item.estoque = Math.max(0, num);
      Object.assign(item, computeExportMetrics(item.estoque, item.vmDiaria));
    } else if (c === 8) {
      // Editou V.M DIÁRIA
      const num = parseFloat(String(val).replace(',', '.')) || 1;
      item.vmDiaria = Math.max(0.1, num);
      item.vmManual = true;
      Object.assign(item, computeExportMetrics(item.estoque, item.vmDiaria));
    } else {
      return [];
    }

    // Atualiza célula 9 (D.ESTOQUE)
    const t9 = s.R[r][9];
    if (t9) {
      t9[1] = displayDias(item.dEstoque);
      if (st) {
        t9[2] = destoqueStyleFor(st, item.status, item.dEstoque);
      }
    }

    // Atualiza célula 10 (STATUS)
    const t10 = s.R[r][10];
    if (t10) {
      t10[1] = item.status;
      if (st) {
        if (item.status === 'FALTA') t10[2] = st.statusFalta;
        else if (item.status === 'RISCO DE FALTA') t10[2] = st.statusRisco;
        else t10[2] = st.statusOk;
      }
    }

    return [
      [r, 9, item.dEstoque],
      [r, 10, item.status],
    ];
  }

  rebuildExportSheet() {
    if (!this.data || !this.data.styles) return;
    const filtered = this.getFilteredExportItems();
    const existing = this.sheets.find((x) => x.name === 'EXPORTAÇÃO');
    const index = existing ? existing.i : this.sheets.length;
    const updatedSheet = buildExportacaoSheet(filtered, this.data.styles, index, existing);
    if (existing) {
      const idx = this.sheets.indexOf(existing);
      this.sheets[idx] = updatedSheet;
      if (this.cur && this.cur.name === 'EXPORTAÇÃO') {
        this.cur = updatedSheet;
        this.ar = this.ac = this.er = this.ec = 1;
        this.hooks.layout();
        this.updFx();
        this.draw();
      }
    } else {
      this.sheets.push(updatedSheet);
      this.sheets.forEach((s, i) => {
        s.i = i;
      });
      this.buildTabs();
    }
  }

  private getExportAuxSheets(): ExportAuxSheets {
    return {
      s0304: this.sheets.find((x) => x.name === '02.03.04'),
      puxada: this.sheets.find((x) => x.name === 'PUXADA'),
      apoio: this.sheets.find((x) => x.name === 'APOIO'),
      s030519: this.findSheetByName('03.0519'),
    };
  }

  get0205PorGrupoMap(): Map<string, { grupo: string; embalagem: string }> {
    const map = new Map<string, { grupo: string; embalagem: string }>();
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    if (!s0205Grp || !s0205Grp.R) return map;
    let colGrupo = 1;
    let colEmb = 2;
    let colCod = 4;
    const hRow = s0205Grp.R[1];
    if (hRow) {
      for (let c = 1; c < hRow.length; c++) {
        const cell = hRow[c];
        if (!cell || cell[1] == null) continue;
        const txt = String(cell[1]).trim().toUpperCase();
        if (txt === 'GRUPO') colGrupo = c;
        else if (txt === 'EMBALAGEM') colEmb = c;
        else if (/^C[OÓ]DIGO$/.test(txt)) colCod = c;
      }
    }
    for (let r = 2; r <= s0205Grp.maxr; r++) {
      const row = s0205Grp.R[r];
      if (!row) continue;
      const cCod = row[colCod]?.[1];
      if (cCod == null) continue;
      const cod = String(cCod).trim();
      if (!cod || map.has(cod)) continue;
      const grupo = String(row[colGrupo]?.[1] ?? '').trim().toUpperCase();
      const embalagem = String(row[colEmb]?.[1] ?? '').trim().toUpperCase();
      if (grupo || embalagem) {
        map.set(cod, { grupo, embalagem });
      }
    }
    return map;
  }

  rebuild0205PorGrupo(): number {
    if (!this.data) return 0;
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const manualVm = new Map<string, number>();
    for (const it of this.exportItems) {
      if (it.vmManual) manualVm.set(String(it.codigo).trim(), it.vmDiaria);
    }
    const count = rebuild0205PorGrupoSheet(
      s0205,
      s0205Grp,
      this.data.sheets,
      this.sheets,
      this.getExportAuxSheets(),
      manualVm,
    );
    this.porGrupoLocallyEdited = false;
    if (this.cur && s0205Grp && this.cur.name === s0205Grp.name) {
      this.hooks.layout();
      this.draw();
    }
    return count;
  }

  getBaselineExportItems(manualVmMap?: Map<string, number>): ExportItem[] {
    const masterMap = new Map<string, ExportItem>();
    for (const it of EXPORTACAO_MASTER_ITEMS) {
      const cod = String(it.codigo).trim();
      if (cod) masterMap.set(cod, it);
    }

    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    if (s0205Grp?.R) {
      let colGrupo = 1;
      let colEmb = 2;
      let colTipo = 3;
      let colCod = 4;
      let colDesc = 5;
      let colUn = 6;
      let colSaldo = 10;
      let colDisp = 12;

      const hRow = s0205Grp.R[1];
      if (hRow) {
        for (let c = 1; c < hRow.length; c++) {
          const cell = hRow[c];
          if (!cell || cell[1] == null) continue;
          const txt = String(cell[1])
            .trim()
            .toUpperCase()
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '');
          if (txt === 'GRUPO') colGrupo = c;
          else if (txt === 'EMBALAGEM') colEmb = c;
          else if (txt === 'SUBGRUPO' || txt === 'TIPO') colTipo = c;
          else if (/^(CODIGO|COD|PRODUTO)$/.test(txt)) colCod = c;
          else if (/^DESCRICAO/.test(txt)) colDesc = c;
          else if (/^(UNIDADE|UM|UN)$/.test(txt)) colUn = c;
          else if (/^SALDO\s*ATUAL$/.test(txt)) colSaldo = c;
          else if (/^DISPONIVEL$/.test(txt)) colDisp = c;
        }
      }

      const seen = new Set<string>();
      const items: ExportItem[] = [];

      for (let r = 2; r <= s0205Grp.maxr; r++) {
        const row = s0205Grp.R[r];
        if (!row) continue;
        const rawCod = row[colCod]?.[1];
        if (rawCod == null) continue;
        const codStr = String(rawCod).trim();
        const codUpper = codStr.toUpperCase();
        if (!codStr || codStr === '-' || codUpper === 'CÓDIGO' || codUpper === 'CODIGO' || codUpper === 'TOTAL') {
          continue;
        }
        if (codStr === '6185' || seen.has(codStr)) continue;
        seen.add(codStr);

        const master = masterMap.get(codStr);
        const grupo = master?.grupo ?? (String(row[colGrupo]?.[1] ?? 'OUTROS').trim().toUpperCase() || 'OUTROS');
        const embalagem = master?.embalagem ?? (String(row[colEmb]?.[1] ?? 'OUTROS').trim().toUpperCase() || 'OUTROS');
        const tipo = master?.tipo ?? (String(row[colTipo]?.[1] ?? 'OW').trim().toUpperCase() || 'OW');
        const descricao = master?.descricao ?? String(row[colDesc]?.[1] ?? '').trim();
        const unidade = master?.unidade ?? (String(row[colUn]?.[1] ?? 'cx').trim() || 'cx');
        const disp = parseStockNumber(row[colDisp]?.[1] ?? row[colSaldo]?.[1] ?? 0);
        const isManual = manualVmMap?.has(codStr) ?? false;
        const vm = (isManual ? manualVmMap!.get(codStr)! : master?.vmDiaria) ?? 1;
        const metrics = computeExportMetrics(disp, vm);

        items.push({
          grupo,
          embalagem,
          tipo,
          codigo: /^\d+$/.test(codStr) ? Number(codStr) : codStr,
          descricao,
          unidade,
          estoque: disp,
          vmDiaria: vm,
          vmManual: isManual || undefined,
          dEstoque: metrics.dEstoque,
          status: metrics.status,
        });
      }

      return items;
    }

    // Fallback caso a aba 02.05.02 POR GRUPO ainda não exista
    return EXPORTACAO_MASTER_ITEMS.filter((it) => String(it.codigo).trim() !== '6185').map((it) => {
      const copy = { ...it };
      const codStr = String(copy.codigo).trim();
      if (manualVmMap && manualVmMap.has(codStr)) {
        copy.vmDiaria = manualVmMap.get(codStr)!;
        copy.vmManual = true;
      }
      return copy;
    });
  }

  getBaselineCategoryMap(): Map<string, { grupo: string; embalagem: string }> {
    const map = new Map<string, { grupo: string; embalagem: string }>();
    for (const it of this.getBaselineExportItems()) {
      map.set(String(it.codigo), {
        grupo: (it.grupo || 'SEM GRUPO').trim().toUpperCase(),
        embalagem: (it.embalagem || 'SEM EMBALAGEM').trim().toUpperCase(),
      });
    }
    return map;
  }

  syncExportacao(showBadge = true) {
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const manualVmMap = new Map<string, number>();
    for (const it of this.exportItems) {
      if (it.vmManual) manualVmMap.set(String(it.codigo), it.vmDiaria);
    }
    const baseList = this.getBaselineExportItems(manualVmMap);
    this.exportItems = syncItemsWith020502(baseList, s0205, s0205Grp, this.getExportAuxSheets());
    this.applyCategoryOverrides();
    this.applyMergedProducts();
    this.rebuildExportSheet();
    if (showBadge) {
      this.setBadge('✔ Aba Exportação sincronizada (Estoque = Disp − Saída − Reserva)', true);
    } else {
      this.setUi({});
    }
  }

  private captureCategorySnapshot() {
    const overrides: Record<string, { grupo: string; embalagem: string }> = {};
    for (const it of this.exportItems) {
      overrides[String(it.codigo)] = { grupo: it.grupo, embalagem: it.embalagem };
    }
    return {
      overrides,
      customGroups: [...this.customGroups],
      customEmbalagens: [...this.customEmbalagens],
      mergedProducts: this.mergedProducts.map((r) => ({ ...r, sourceCodes: [...r.sourceCodes] })),
    };
  }

  private pushCategoryHistory() {
    this.categoryHistory.push(this.captureCategorySnapshot());
    if (this.categoryHistory.length > 30) {
      this.categoryHistory.shift();
    }
  }

  canUndoCategoryChange(): boolean {
    return this.categoryHistory.length > 0;
  }

  undoLastCategoryChange() {
    const prev = this.categoryHistory.pop();
    if (!prev) {
      this.setBadge('Nenhuma alteração recente para desfazer.', false);
      return;
    }
    this.customGroups = [...prev.customGroups];
    this.customEmbalagens = [...prev.customEmbalagens];
    this.mergedProducts = prev.mergedProducts.map((r) => ({ ...r, sourceCodes: [...r.sourceCodes] }));
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const baseList = this.getBaselineExportItems();
    this.exportItems = syncItemsWith020502(baseList, s0205, s0205Grp, this.getExportAuxSheets());
    for (const it of this.exportItems) {
      const ov = prev.overrides[String(it.codigo)];
      if (ov) {
        it.grupo = ov.grupo;
        it.embalagem = ov.embalagem;
      }
    }
    this.saveCategoryOverrides();
    this.applyMergedProducts();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge('✔ Última alteração desfeita!', true);
  }

  hasAnyCategoryModification(): boolean {
    if (this.customGroups.length > 0 || this.customEmbalagens.length > 0 || this.mergedProducts.length > 0) return true;
    const baseMap = this.getBaselineCategoryMap();
    for (const it of this.exportItems) {
      const orig = baseMap.get(String(it.codigo));
      if (orig) {
        if (
          (it.grupo || '').trim().toUpperCase() !== orig.grupo ||
          (it.embalagem || '').trim().toUpperCase() !== orig.embalagem
        ) {
          return true;
        }
      }
    }
    return false;
  }

  saveCategoryOverrides() {
    try {
      const baseMap = this.getBaselineCategoryMap();
      let existingOverrides: Record<string, { grupo: string; embalagem: string }> = {};
      const prevRaw = localStorage.getItem('export_category_overrides_v2');
      if (prevRaw) {
        try {
          existingOverrides = JSON.parse(prevRaw) || {};
        } catch {}
      }
      for (const it of this.exportItems) {
        const cod = String(it.codigo);
        const curG = (it.grupo || 'SEM GRUPO').trim().toUpperCase();
        const curE = (it.embalagem || 'SEM EMBALAGEM').trim().toUpperCase();
        const orig = baseMap.get(cod);
        if (orig && orig.grupo === curG && orig.embalagem === curE) {
          delete existingOverrides[cod];
        } else {
          existingOverrides[cod] = { grupo: curG, embalagem: curE };
        }
      }
      localStorage.setItem('export_category_overrides_v2', JSON.stringify(existingOverrides));
      localStorage.setItem(
        'export_custom_categories_v1',
        JSON.stringify({
          grupos: this.customGroups,
          embalagens: this.customEmbalagens,
        }),
      );
      localStorage.setItem('export_merged_products_v1', JSON.stringify(this.mergedProducts));
    } catch (e) {
      console.warn('Erro ao salvar overrides:', e);
    }
  }

  applyCategoryOverrides() {
    try {
      const rawCustom = localStorage.getItem('export_custom_categories_v1');
      if (rawCustom) {
        const parsedCustom = JSON.parse(rawCustom);
        if (Array.isArray(parsedCustom.grupos)) {
          this.customGroups = parsedCustom.grupos.map((x: string) => String(x).trim().toUpperCase()).filter(Boolean);
        }
        if (Array.isArray(parsedCustom.embalagens)) {
          this.customEmbalagens = parsedCustom.embalagens
            .map((x: string) => String(x).trim().toUpperCase())
            .filter(Boolean);
        }
      }

      const rawMerged = localStorage.getItem('export_merged_products_v1');
      if (rawMerged) {
        const parsedMerged = JSON.parse(rawMerged);
        if (Array.isArray(parsedMerged)) {
          this.mergedProducts = parsedMerged;
        }
      }

      const raw = localStorage.getItem('export_category_overrides_v2');
      if (!raw) return;
      const overrides = JSON.parse(raw);
      for (const it of this.exportItems) {
        const ov = overrides[String(it.codigo)];
        if (ov) {
          if (ov.grupo) it.grupo = ov.grupo;
          if (ov.embalagem) it.embalagem = ov.embalagem;
        }
      }
    } catch (e) {
      console.warn('Erro ao aplicar overrides:', e);
    }
  }

  applyMergedProducts() {
    if (!this.mergedProducts || this.mergedProducts.length === 0) return;
    const removedCodes = new Set<string>();
    for (const rule of this.mergedProducts) {
      const target = this.exportItems.find((x) => String(x.codigo) === String(rule.targetCode));
      if (!target) continue;
      if (rule.customDesc && rule.customDesc.trim()) {
        target.descricao = rule.customDesc.trim().toUpperCase();
      }
      for (const srcCode of rule.sourceCodes) {
        if (String(srcCode) === String(rule.targetCode)) continue;
        const src = this.exportItems.find((x) => String(x.codigo) === String(srcCode));
        if (src) {
          if (rule.sumMetrics) {
            target.estoque = Math.max(0, target.estoque + src.estoque);
            target.vmDiaria = Math.max(1, target.vmDiaria + src.vmDiaria);
            Object.assign(target, computeExportMetrics(target.estoque, target.vmDiaria));
          }
          removedCodes.add(String(srcCode));
        }
      }
    }
    if (removedCodes.size > 0) {
      this.exportItems = this.exportItems.filter((x) => !removedCodes.has(String(x.codigo)));
    }
  }

  switchToExportacao() {
    const exp = this.sheets.find((x) => x.name === 'EXPORTAÇÃO');
    if (exp) {
      this.pick(exp);
    }
  }

  exportCurrentToExcel() {
    const items = this.getFilteredExportItems();
    const sec = this.exportFilter.secao ? `_${this.exportFilter.secao}` : '';
    const grp = this.exportFilter.grupo ? `_${this.exportFilter.grupo.replace(/\s+/g, '_')}` : '';
    const emb = this.exportFilter.embalagem ? `_${this.exportFilter.embalagem.replace(/\s+/g, '_')}` : '';
    exportToExcelFile(items, `EXPORTACAO_ESTOQUE${sec}${grp}${emb}.xlsx`);
    this.setBadge('✔ Excel exportado com sucesso (' + items.length + ' itens)', true);
  }

  exportCurrentToCsv() {
    const items = this.getFilteredExportItems();
    const sec = this.exportFilter.secao ? `_${this.exportFilter.secao}` : '';
    const grp = this.exportFilter.grupo ? `_${this.exportFilter.grupo.replace(/\s+/g, '_')}` : '';
    const emb = this.exportFilter.embalagem ? `_${this.exportFilter.embalagem.replace(/\s+/g, '_')}` : '';
    exportToCsvFile(items, `EXPORTACAO_ESTOQUE${sec}${grp}${emb}.csv`);
    this.setBadge('✔ CSV exportado com sucesso (' + items.length + ' itens)', true);
  }

  createCustomCategory(type: 'grupos' | 'embalagens', name: string) {
    const clean = name.trim().toUpperCase();
    if (!clean) return;
    this.pushCategoryHistory();
    if (type === 'grupos') {
      if (!this.customGroups.includes(clean)) {
        this.customGroups = [...this.customGroups, clean];
      }
    } else {
      if (!this.customEmbalagens.includes(clean)) {
        this.customEmbalagens = [...this.customEmbalagens, clean];
      }
    }
    this.saveCategoryOverrides();
    this.setUi({});
    this.setBadge(`✔ ${type === 'grupos' ? 'Grupo' : 'Embalagem'} "${clean}" criado(a)!`, true);
  }

  deleteCategory(
    type: 'grupos' | 'embalagens',
    name: string,
    mode: 'restore' | 'move' = 'restore',
    moveTarget?: string,
  ) {
    const norm = name.trim().toUpperCase();
    this.pushCategoryHistory();

    if (type === 'grupos') {
      this.customGroups = this.customGroups.filter((g) => g.trim().toUpperCase() !== norm);
    } else {
      this.customEmbalagens = this.customEmbalagens.filter((e) => e.trim().toUpperCase() !== norm);
    }

    const baseMap = this.getBaselineCategoryMap();
    const fallbackLabel = type === 'grupos' ? 'SEM GRUPO' : 'SEM EMBALAGEM';
    const targetClean = moveTarget && moveTarget.trim() ? moveTarget.trim().toUpperCase() : fallbackLabel;

    let affected = 0;
    for (const it of this.exportItems) {
      const currentVal = (type === 'grupos' ? it.grupo : it.embalagem || '').trim().toUpperCase();
      if (currentVal !== norm) continue;
      affected++;
      if (mode === 'restore') {
        const orig = baseMap.get(String(it.codigo));
        const origVal = orig ? (type === 'grupos' ? orig.grupo : orig.embalagem) : '';
        if (origVal && origVal !== norm) {
          if (type === 'grupos') it.grupo = origVal;
          else it.embalagem = origVal;
        } else {
          if (type === 'grupos') it.grupo = fallbackLabel;
          else it.embalagem = fallbackLabel;
        }
      } else {
        if (type === 'grupos') it.grupo = targetClean;
        else it.embalagem = targetClean;
      }
    }

    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(
      affected === 0
        ? `✔ ${type === 'grupos' ? 'Grupo' : 'Embalagem'} "${norm}" apagado(a)!`
        : mode === 'restore'
          ? `✔ "${norm}" apagado(a) e ${affected} item(ns) restaurados ao padrão da 02.05.02 POR GRUPO!`
          : `✔ "${norm}" apagado(a) e ${affected} item(ns) movidos para "${targetClean}"!`,
      true,
    );
  }

  restoreItemCategoryToDefault(code: string | number, type: 'grupos' | 'embalagens') {
    const item = this.exportItems.find((x) => String(x.codigo) === String(code));
    const orig = this.getBaselineCategoryMap().get(String(code));
    if (!item || !orig) return;
    this.pushCategoryHistory();
    if (type === 'grupos') {
      item.grupo = orig.grupo;
    } else {
      item.embalagem = orig.embalagem;
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ Produto ${code} restaurado para categoria da 02.05.02 POR GRUPO!`, true);
  }

  resetAllCategoryOverrides() {
    this.pushCategoryHistory();
    this.customGroups = [];
    this.customEmbalagens = [];
    this.mergedProducts = [];
    try {
      localStorage.removeItem('export_category_overrides_v1');
      localStorage.removeItem('export_category_overrides_v2');
      localStorage.removeItem('export_custom_categories_v1');
      localStorage.removeItem('export_merged_products_v1');
    } catch {}
    const s0205 = this.sheets.find((x) => x.name === '02.05.02');
    const s0205Grp = this.sheets.find((x) => x.name === '02.05.02 POR GRUPO');
    const baseList = this.getBaselineExportItems();
    this.exportItems = syncItemsWith020502(baseList, s0205, s0205Grp, this.getExportAuxSheets());
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge('✔ Grupos e embalagens reorganizados conforme a aba 02.05.02 POR GRUPO!', true);
  }

  reorganizeFrom0205PorGrupo() {
    this.resetAllCategoryOverrides();
  }

  renameGroup(oldName: string, newName: string) {
    this.pushCategoryHistory();
    const oNorm = oldName.trim().toUpperCase();
    const nClean = newName.trim().toUpperCase();
    for (const it of this.exportItems) {
      if ((it.grupo || '').trim().toUpperCase() === oNorm) {
        it.grupo = nClean;
      }
    }
    this.customGroups = this.customGroups.map((g) => (g.trim().toUpperCase() === oNorm ? nClean : g));
    if (this.exportFilter.grupo && this.exportFilter.grupo.trim().toUpperCase() === oNorm) {
      this.exportFilter = { ...this.exportFilter, grupo: nClean };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ Grupo "${oldName}" renomeado para "${nClean}"`, true);
  }

  mergeGroups(sourceGroup: string, targetGroup: string) {
    this.mergeMultipleGroups([sourceGroup], targetGroup);
  }

  mergeMultipleGroups(sourceGroups: string[], targetGroup: string) {
    this.pushCategoryHistory();
    let count = 0;
    const sNorms = new Set(sourceGroups.map((s) => s.trim().toUpperCase()));
    const tClean = targetGroup.trim().toUpperCase();
    for (const it of this.exportItems) {
      if (sNorms.has((it.grupo || '').trim().toUpperCase())) {
        it.grupo = tClean;
        count++;
      }
    }
    // Remove as categorias de origem vazias da lista customizada
    this.customGroups = this.customGroups.filter((g) => !sNorms.has(g.trim().toUpperCase()));
    if (this.exportFilter.grupo && sNorms.has(this.exportFilter.grupo.trim().toUpperCase())) {
      this.exportFilter = { ...this.exportFilter, grupo: tClean };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${count} item(ns) agrupados no grupo "${tClean}"`, true);
  }

  renameEmbalagem(oldEmb: string, newEmb: string) {
    this.pushCategoryHistory();
    const oNorm = oldEmb.trim().toUpperCase();
    const nClean = newEmb.trim().toUpperCase();
    for (const it of this.exportItems) {
      if ((it.embalagem || '').trim().toUpperCase() === oNorm) {
        it.embalagem = nClean;
      }
    }
    this.customEmbalagens = this.customEmbalagens.map((e) => (e.trim().toUpperCase() === oNorm ? nClean : e));
    if (this.exportFilter.embalagem && this.exportFilter.embalagem.trim().toUpperCase() === oNorm) {
      this.exportFilter = { ...this.exportFilter, embalagem: nClean };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ Embalagem "${oldEmb}" renomeada para "${nClean}"`, true);
  }

  mergeEmbalagens(sourceEmb: string, targetEmb: string) {
    this.mergeMultipleEmbalagens([sourceEmb], targetEmb);
  }

  mergeMultipleEmbalagens(sourceEmbs: string[], targetEmb: string) {
    this.pushCategoryHistory();
    let count = 0;
    const sNorms = new Set(sourceEmbs.map((s) => s.trim().toUpperCase()));
    const tClean = targetEmb.trim().toUpperCase();
    for (const it of this.exportItems) {
      if (sNorms.has((it.embalagem || '').trim().toUpperCase())) {
        it.embalagem = tClean;
        count++;
      }
    }
    this.customEmbalagens = this.customEmbalagens.filter((e) => !sNorms.has(e.trim().toUpperCase()));
    if (this.exportFilter.embalagem && sNorms.has(this.exportFilter.embalagem.trim().toUpperCase())) {
      this.exportFilter = { ...this.exportFilter, embalagem: tClean };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${count} item(ns) agrupados na embalagem "${tClean}"`, true);
  }

  mergeCategoriesAtomic(type: 'grupos' | 'embalagens', sources: string[], target: string, finalName?: string) {
    const dest = (finalName && finalName.trim() ? finalName : target).trim().toUpperCase();
    const allToReplace = new Set(
      [...sources, target].map((s) => s.trim().toUpperCase()).filter((s) => s && s !== dest),
    );
    if (!dest || allToReplace.size === 0) return;

    this.pushCategoryHistory();
    let count = 0;
    for (const it of this.exportItems) {
      const val = ((type === 'grupos' ? it.grupo : it.embalagem) || '').trim().toUpperCase();
      if (allToReplace.has(val)) {
        if (type === 'grupos') it.grupo = dest;
        else it.embalagem = dest;
        count++;
      }
    }
    if (type === 'grupos') {
      this.customGroups = this.customGroups.filter((g) => !allToReplace.has(g.trim().toUpperCase()));
      if (this.exportFilter.grupo && allToReplace.has(this.exportFilter.grupo.trim().toUpperCase())) {
        this.exportFilter = { ...this.exportFilter, grupo: dest };
      }
    } else {
      this.customEmbalagens = this.customEmbalagens.filter((e) => !allToReplace.has(e.trim().toUpperCase()));
      if (this.exportFilter.embalagem && allToReplace.has(this.exportFilter.embalagem.trim().toUpperCase())) {
        this.exportFilter = { ...this.exportFilter, embalagem: dest };
      }
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(
      `✔ ${count} item(ns) mesclados em ${type === 'grupos' ? 'grupo' : 'embalagem'} "${dest}"!`,
      true,
    );
  }

  mergeGroupEmbPair(
    sourceGrupo: string,
    sourceEmb: string,
    targetGrupo: string,
    targetEmb: string,
    finalGrupo?: string,
    finalEmb?: string,
  ) {
    const sG = sourceGrupo.trim().toUpperCase();
    const sE = sourceEmb.trim().toUpperCase();
    const tG = targetGrupo.trim().toUpperCase();
    const tE = targetEmb.trim().toUpperCase();
    const fG = (finalGrupo && finalGrupo.trim() ? finalGrupo : tG).trim().toUpperCase();
    const fE = (finalEmb && finalEmb.trim() ? finalEmb : tE).trim().toUpperCase();

    if (sG === tG && sE === tE && fG === tG && fE === tE) return;

    this.pushCategoryHistory();
    let count = 0;
    for (const it of this.exportItems) {
      const itG = (it.grupo || '').trim().toUpperCase();
      const itE = (it.embalagem || '').trim().toUpperCase();
      if ((itG === sG && itE === sE) || (itG === tG && itE === tE)) {
        it.grupo = fG;
        it.embalagem = fE;
        count++;
      }
    }
    if (
      this.exportFilter.grupo &&
      this.exportFilter.grupo.trim().toUpperCase() === sG &&
      !this.exportItems.some((it) => (it.grupo || '').trim().toUpperCase() === sG)
    ) {
      this.exportFilter = { ...this.exportFilter, grupo: fG };
    }
    if (
      this.exportFilter.embalagem &&
      this.exportFilter.embalagem.trim().toUpperCase() === sE &&
      !this.exportItems.some((it) => (it.embalagem || '').trim().toUpperCase() === sE)
    ) {
      this.exportFilter = { ...this.exportFilter, embalagem: fE };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${count} item(ns) unidos em "${fG} · ${fE}"!`, true);
  }

  renameGroupEmbPair(oldGrupo: string, oldEmb: string, newGrupo: string, newEmb: string) {
    const oG = oldGrupo.trim().toUpperCase();
    const oE = oldEmb.trim().toUpperCase();
    const nG = (newGrupo.trim() || oldGrupo).trim().toUpperCase();
    const nE = (newEmb.trim() || oldEmb).trim().toUpperCase();

    if (oG === nG && oE === nE) return;

    this.pushCategoryHistory();
    let count = 0;
    for (const it of this.exportItems) {
      const itG = (it.grupo || '').trim().toUpperCase();
      const itE = (it.embalagem || '').trim().toUpperCase();
      if (itG === oG && itE === oE) {
        it.grupo = nG;
        it.embalagem = nE;
        count++;
      }
    }
    if (
      this.exportFilter.grupo &&
      this.exportFilter.grupo.trim().toUpperCase() === oG &&
      !this.exportItems.some((it) => (it.grupo || '').trim().toUpperCase() === oG)
    ) {
      this.exportFilter = { ...this.exportFilter, grupo: nG };
    }
    if (
      this.exportFilter.embalagem &&
      this.exportFilter.embalagem.trim().toUpperCase() === oE &&
      !this.exportItems.some((it) => (it.embalagem || '').trim().toUpperCase() === oE)
    ) {
      this.exportFilter = { ...this.exportFilter, embalagem: nE };
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${count} item(ns) atualizados para "${nG} · ${nE}"!`, true);
  }

  reassignProduct(code: string | number, newGroup?: string, newEmb?: string) {
    const item = this.exportItems.find((x) => String(x.codigo) === String(code));
    if (!item) return;
    this.pushCategoryHistory();
    if (newGroup !== undefined && newGroup.trim() !== '') {
      item.grupo = newGroup.trim().toUpperCase();
    }
    if (newEmb !== undefined && newEmb.trim() !== '') {
      item.embalagem = newEmb.trim().toUpperCase();
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ Produto ${code} atualizado na aba EXPORTAÇÃO`, true);
  }

  reassignMultipleProducts(codes: Array<string | number>, type: 'grupos' | 'embalagens', targetCategory: string) {
    const cleanTarget = targetCategory.trim().toUpperCase();
    if (!cleanTarget || codes.length === 0) return;
    this.pushCategoryHistory();
    const codeSet = new Set(codes.map((c) => String(c)));
    let count = 0;
    for (const it of this.exportItems) {
      if (codeSet.has(String(it.codigo))) {
        if (type === 'grupos') it.grupo = cleanTarget;
        else it.embalagem = cleanTarget;
        count++;
      }
    }
    this.exportItems = [...this.exportItems];
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${count} produto(s) movidos para "${cleanTarget}"`, true);
  }

  mergeProducts(targetCode: string | number, sourceCodes: Array<string | number>, customDesc?: string, sumMetrics = true) {
    const tStr = String(targetCode).trim();
    const sStrs = sourceCodes.map((c) => String(c).trim()).filter((c) => c && c !== tStr);
    if (sStrs.length === 0) return;

    const targetItem = this.exportItems.find((x) => String(x.codigo) === tStr);
    if (!targetItem) return;

    this.pushCategoryHistory();

    // Se algum código fonte já possuía produtos mesclados nele, incorpora também suas origens
    const expandedSources: string[] = [];
    const remainingRules: typeof this.mergedProducts = [];
    let existingRuleForTarget: (typeof this.mergedProducts)[number] | undefined;

    for (const rule of this.mergedProducts) {
      if (rule.targetCode === tStr) {
        existingRuleForTarget = rule;
      } else if (sStrs.includes(rule.targetCode)) {
        expandedSources.push(rule.targetCode, ...rule.sourceCodes);
      } else {
        remainingRules.push(rule);
      }
    }
    for (const sc of sStrs) {
      if (!expandedSources.includes(sc)) expandedSources.push(sc);
    }

    if (existingRuleForTarget) {
      existingRuleForTarget.sourceCodes = Array.from(new Set([...existingRuleForTarget.sourceCodes, ...expandedSources]));
      if (customDesc && customDesc.trim()) existingRuleForTarget.customDesc = customDesc.trim().toUpperCase();
      existingRuleForTarget.sumMetrics = sumMetrics;
      remainingRules.push(existingRuleForTarget);
    } else {
      remainingRules.push({
        targetCode: tStr,
        sourceCodes: expandedSources,
        customDesc: customDesc && customDesc.trim() ? customDesc.trim().toUpperCase() : undefined,
        sumMetrics,
      });
    }

    this.mergedProducts = remainingRules;

    if (customDesc && customDesc.trim()) {
      targetItem.descricao = customDesc.trim().toUpperCase();
    }
    const removeSet = new Set(sStrs);
    for (const sc of sStrs) {
      const src = this.exportItems.find((x) => String(x.codigo) === sc);
      if (src && sumMetrics) {
        targetItem.estoque = Math.max(0, targetItem.estoque + src.estoque);
        targetItem.vmDiaria = Math.max(1, targetItem.vmDiaria + src.vmDiaria);
        Object.assign(targetItem, computeExportMetrics(targetItem.estoque, targetItem.vmDiaria));
      }
    }
    this.exportItems = this.exportItems.filter((x) => !removeSet.has(String(x.codigo)));
    this.saveCategoryOverrides();
    this.rebuildExportSheet();
    this.setUi({});
    this.setBadge(`✔ ${sStrs.length + 1} produtos mesclados em "${targetItem.descricao}"!`, true);
  }

  unmergeProduct(targetCode: string | number) {
    const tStr = String(targetCode).trim();
    const hasRule = this.mergedProducts.some((r) => r.targetCode === tStr);
    if (!hasRule) return;
    this.pushCategoryHistory();
    this.mergedProducts = this.mergedProducts.filter((r) => r.targetCode !== tStr);
    this.saveCategoryOverrides();
    this.syncExportacao(false);
    this.setUi({});
    this.setBadge(`✔ Produto ${tStr} separado novamente nos itens originais!`, true);
  }
}


/* ---------- reparo do relatório 02.05.02 ---------- */
const CU_RE = /^\s*(-?)([\d.]+)\/(\d{1,3})\s*-?\s*$/;

/** "1.320/01" -> unidades totais (usa o fator de conversão). null se não for caixa/unidade. */
function cuToUnits(v: any, fator: number): number | null {
  const m = CU_RE.exec(String(v ?? ''));
  if (!m) return null;
  const cx = parseInt(m[2].replace(/\./g, ''), 10);
  const un = parseInt(m[3], 10);
  if (isNaN(cx) || isNaN(un)) return null;
  return (m[1] ? -1 : 1) * (cx * fator + un);
}

/** unidades totais -> "1.320/01" */
function unitsToCu(units: number, fator: number): string {
  const neg = units < 0;
  const a = Math.abs(units);
  const cx = Math.floor(a / fator);
  const un = a % fator;
  return (neg ? '-' : '') + cx.toLocaleString('pt-BR') + '/' + String(un).padStart(2, '0');
}

/**
 * Colunas do 02.05.02 (índice 0): J=9 Saldo Atual, K=10 Trânsito, L=11 Disponível,
 * X=23 Fator, AB=27 Qtd Estoque (unidades do disponível).
 * Se Disponível / Saldo Atual vierem como número (data convertida pelo leitor de planilha),
 * reconstrói a partir de Qtd Estoque (unidades) e do Fator.
 */
function reparar020502(rows: any[][]): number {
  let n = 0;
  for (const r of rows) {
    if (!r || r.length < 28) continue;
    const fator = Number(r[23]);
    const qtd = Number(r[27]);
    if (!isFinite(fator) || fator <= 0 || r[27] === '' || !isFinite(qtd)) continue;
    const L = r[11];
    const Lok = typeof L === 'string' && CU_RE.test(L);
    if (!Lok && L !== '' && L != null) {
      r[11] = unitsToCu(qtd, fator);
      n++;
    }
    const J = r[9];
    const Jok = typeof J === 'string' && CU_RE.test(J);
    if (!Jok && J !== '' && J != null) {
      const trans = cuToUnits(r[10], fator);
      if (trans != null) {
        r[9] = unitsToCu(qtd + trans, fator);
        n++;
      }
    }
  }
  return n;
}
