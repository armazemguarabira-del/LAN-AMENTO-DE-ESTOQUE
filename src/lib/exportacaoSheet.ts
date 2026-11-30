import * as XLSX from 'xlsx';
import type { CellStyle, CellTuple, Sheet, SheetRaw } from '../types';
import { EXPORTACAO_MASTER_ITEMS, type ExportItem } from '../data/exportacaoMasterData';
import { prepareSheet } from './sheetModel';

export interface ExportFilterState {
  secao: string;
  grupo: string;
  embalagem: string;
  status: string;
  search: string;
}

export interface ExportStyleIndices {
  headerBlack: number;
  headerRed: number;
  dataBold: number;
  dataCenter: number;
  dataLeft: number;
  dataRight: number;
  estoqueYellow: number;
  destoqueRed: number;
  destoqueOrange: number;
  destoqueYellow: number;
  destoqueLime: number;
  destoqueGreen: number;
  statusFalta: number;
  statusRisco: number;
  statusOk: number;
}

let registeredStyles: ExportStyleIndices | null = null;

export function ensureExportStyles(styles: CellStyle[]): ExportStyleIndices {
  if (registeredStyles && styles[registeredStyles.headerBlack]) {
    return registeredStyles;
  }

  const add = (st: CellStyle): number => {
    styles.push(st);
    return styles.length - 1;
  };

  registeredStyles = {
    headerBlack: add({
      bg: '#000000',
      fc: '#ffffff',
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#000000'],
      bb: ['thin', '#000000'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    headerRed: add({
      bg: '#ff0000',
      fc: '#ffffff',
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#000000'],
      bb: ['thin', '#000000'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    dataBold: add({
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    dataCenter: add({
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    dataLeft: add({
      h: 'left',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    dataRight: add({
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      nf: '#,##0',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    estoqueYellow: add({
      bg: '#ffd966',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      nf: '#,##0',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    destoqueRed: add({
      bg: '#f8696b',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      nf: '0',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    destoqueOrange: add({
      bg: '#fa9d75',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      nf: '0',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    destoqueYellow: add({
      bg: '#ffeb84',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      nf: '0',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    destoqueLime: add({
      bg: '#c5db81',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      nf: '0',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    destoqueGreen: add({
      bg: '#63be7b',
      fc: '#000000',
      b: false,
      h: 'center',
      v: 'center',
      nf: '0',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    statusFalta: add({
      bg: '#ffc7ce',
      fc: '#9c0006',
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    statusRisco: add({
      bg: '#ffeb9c',
      fc: '#9c6500',
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
    statusOk: add({
      bg: '#c6efce',
      fc: '#006100',
      b: true,
      h: 'center',
      v: 'center',
      fs: 11,
      fn: 'Calibri',
      bt: ['thin', '#d4d4d8'],
      bb: ['thin', '#d4d4d8'],
      bl: ['thin', '#111827'],
      br: ['thin', '#111827'],
    }),
  };

  return registeredStyles;
}

export function getRegisteredExportStyles(): ExportStyleIndices | null {
  return registeredStyles;
}

/**
 * Regras idênticas às da aba ESTOQUE do Excel:
 *   D.ESTOQUE = ESTOQUE / V.M DIÁRIA (sem arredondar; o Excel só exibe arredondado)
 *   STATUS    = D.ESTOQUE > 6 -> OK | entre 1 e 6 -> RISCO DE FALTA | abaixo de 1 -> FALTA
 */
export function statusFromDias(dEstoque: number): string {
  if (dEstoque > 6) return 'OK';
  if (dEstoque >= 1) return 'RISCO DE FALTA';
  return 'FALTA';
}

export function computeExportMetrics(
  estoque: number,
  vmDiaria: number,
): { dEstoque: number; status: string } {
  const dEstoque = vmDiaria ? estoque / vmDiaria : 0;
  return { dEstoque, status: statusFromDias(dEstoque) };
}

/** D.ESTOQUE como aparece na tela (inteiro), mantendo o valor real guardado no item. */
export function displayDias(dEstoque: number): number {
  return Math.round(dEstoque);
}

/** Estilo (cor) da célula D.ESTOQUE, acompanhando a escala de cor do Excel nas 32 fotos. */
export function destoqueStyleFor(st: ExportStyleIndices, status: string, dEstoque?: number): number {
  if (dEstoque !== undefined) {
    const d = Math.max(0, Math.round(dEstoque));
    if (d <= 0) return st.destoqueRed;
    if (d === 1) return st.destoqueOrange;
    if (d <= 25) return st.destoqueYellow;
    if (d <= 59) return st.destoqueLime;
    return st.destoqueGreen;
  }
  if (status === 'FALTA') return st.destoqueRed;
  if (status === 'RISCO DE FALTA') return st.destoqueYellow;
  return st.destoqueGreen;
}

/** Equivalente ao ROUNDUP(x; 0) do Excel (arredonda para longe do zero). */
function roundUp(x: number): number {
  return x >= 0 ? Math.ceil(x) : -Math.ceil(-x);
}

export interface ExportAuxSheets {
  /** 02.03.04: A = código, F = Reserva, G = Saída (vendido do dia) */
  s0304?: Sheet;
  /** PUXADA: B = código, D = quantidade (Trânsito D+1) */
  puxada?: Sheet;
  /** APOIO: M = código, N = vendas do mês; B4 = dias úteis */
  apoio?: Sheet;
  /** 03.05.19: G = Produto (código), AC = Total (vendas do período) ou J = Venda */
  s030519?: Sheet;
}

/** Mapa código -> valor, como um XLOOKUP exato (vale a primeira ocorrência). */
function buildLookupMap(
  sheet: Sheet | undefined,
  colKey: number,
  colVal: number,
  firstRow: number,
): Map<string, number> {
  const map = new Map<string, number>();
  if (!sheet || !sheet.R) return map;
  for (let r = firstRow; r <= sheet.maxr; r++) {
    const row = sheet.R[r];
    if (!row) continue;
    const k = row[colKey];
    if (!k || k[1] == null) continue;
    const key = String(k[1]).trim();
    if (!key || map.has(key)) continue;
    const v = row[colVal];
    map.set(key, v && v[1] != null ? parseStockNumber(v[1]) : 0);
  }
  return map;
}

export function parseStockNumber(val: any): number {
  if (val == null) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const s = String(val).trim();
  if (!s || s === '-' || s === 'null') return 0;

  // Formato barra: "268/06", "0/09", "1.328/01" -> pega apenas caixas/dúzias inteiras
  if (s.includes('/')) {
    const parts = s.split('/');
    return parseFloat(parts[0].replace(/\./g, '').trim()) || 0;
  }

  const clean = s.replace(/^R\$\s*/i, '').trim();

  // Ambos ponto e vírgula
  if (clean.includes('.') && clean.includes(',')) {
    if (clean.indexOf('.') < clean.indexOf(',')) {
      // 1.234,56 (formato pt-BR)
      return parseFloat(clean.replace(/\./g, '').replace(',', '.')) || 0;
    } else {
      // 1,234.56 (formato US)
      return parseFloat(clean.replace(/,/g, '')) || 0;
    }
  }

  // Apenas vírgula: "36,770", "18,568", "0,09" -> vírgula é separador decimal
  if (clean.includes(',')) {
    return parseFloat(clean.replace(',', '.')) || 0;
  }

  // Apenas ponto: "36.770", "18.568", "36.77", "1.500"
  if (clean.includes('.')) {
    const dots = clean.split('.').length - 1;
    if (dots > 1) {
      return parseFloat(clean.replace(/\./g, '')) || 0;
    }
    const [intPart, decPart] = clean.split('.');
    if (decPart && decPart.length <= 2) {
      return parseFloat(clean) || 0;
    }
    if (decPart && decPart.length === 3) {
      const intNum = parseInt(intPart, 10);
      // Em relatórios de bebidas com casas decimais (Dz/SAP), valores como 36.770 ou 18.568
      // são números com 3 casas decimais (36.77 e 18.568), e não 36 mil ou 18 mil.
      if (intNum < 1000 || decPart !== '000') {
        return parseFloat(clean) || 0;
      }
      return parseFloat(clean.replace(/\./g, '')) || 0;
    }
    return parseFloat(clean) || 0;
  }

  return parseFloat(clean) || 0;
}

/**
 * Detecta dinamicamente as colunas de Código, Disponível e Saldo Atual
 * a partir do cabeçalho da linha 1 da aba 02.05.02.
 */
function detect0205Columns(sheet?: Sheet): { colCod: number; colDisp: number; colSaldo: number } {
  let colCod = 4;
  let colDisp = -1;
  let colSaldo = -1;

  if (sheet && sheet.R && sheet.R[1]) {
    const hRow = sheet.R[1];
    for (let c = 1; c < hRow.length; c++) {
      const cell = hRow[c];
      if (!cell || cell[1] == null) continue;
      const text = String(cell[1]).trim().toUpperCase();

      // Código / Produto / Material
      if (/^(PRODUTO|CÓDIGO|CODIGO|COD|MATERIAL)$/i.test(text)) {
        colCod = c;
      } else if (colCod === 4 && /PRODUTO|CÓDIGO|CODIGO/i.test(text)) {
        colCod = c;
      }

      // Disponível (ignora colunas de valor, custo, trânsito, grade)
      if (/DISP/i.test(text) && !/VALOR|CUSTO|PRE[CÇ]O|TRANS|GRADE/i.test(text)) {
        colDisp = c;
      }

      // Saldo Atual (quantidade física)
      if (/SALDO\s*ATUAL|SALDO\s*F[IÍ]SICO/i.test(text) && !/VALOR|CUSTO|ANT/i.test(text)) {
        colSaldo = c;
      } else if (colSaldo === -1 && /^SALDO$/i.test(text)) {
        colSaldo = c;
      }
    }
  }

  // Fallback seguro caso não tenha achado pelo texto do cabeçalho:
  // Verifica se a coluna 12 não é de valor monetário
  if (colDisp === -1) {
    if (sheet && sheet.R && sheet.R[1] && sheet.R[1][12]) {
      const h12 = String(sheet.R[1][12][1] || '').toUpperCase();
      if (/VALOR|CUSTO|PRE[CÇ]O/i.test(h12)) {
        colDisp = colSaldo !== -1 ? colSaldo : 10;
      } else {
        colDisp = 12;
      }
    } else {
      colDisp = 12;
    }
  }
  if (colSaldo === -1) {
    colSaldo = 10;
  }

  return { colCod, colDisp, colSaldo };
}

/**
 * Detecta as colunas de Código, Saída e Reserva da aba 02.03.04 pelo cabeçalho.
 * Padrão (layout do relatório): A = CodigoProduto (1), F = Reserva (6), G = Saida (7).
 */
function detect0304Columns(sheet?: Sheet): { colCod: number; colSaida: number; colReserva: number } {
  let colCod = 1;
  let colSaida = 7;
  let colReserva = 6;
  if (!sheet || !sheet.R) return { colCod, colSaida, colReserva };

  for (let r = 1; r <= Math.min(5, sheet.maxr); r++) {
    const row = sheet.R[r];
    if (!row) continue;
    let found = false;
    for (let c = 1; c < row.length; c++) {
      const cell = row[c];
      if (!cell || cell[1] == null) continue;
      const text = String(cell[1])
        .trim()
        .toUpperCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
      if (/^(CODIGO\s*PRODUTO|CODIGO|COD|PRODUTO|MATERIAL)$/.test(text)) {
        colCod = c;
        found = true;
      } else if (/^SAIDAS?$/.test(text)) {
        colSaida = c;
        found = true;
      } else if (/^(RESERVAS?|QTD\s*RESERVA|QTDE\s*RESERVA|TOTAL\s*RESERVA)$/.test(text)) {
        colReserva = c;
        found = true;
      } else if (colReserva === 6 && /RESERVA/.test(text)) {
        colReserva = c;
        found = true;
      }
    }
    if (found) break;
  }
  return { colCod, colSaida, colReserva };
}

/**
 * Detecta dinamicamente as colunas de Código e Venda/Total na aba 03.0519.
 * Padrão relatório SAP/Ambev 03.0519:
 * Col G (7) = Produto (código numérico)
 * Col AC (29) = Total (soma do período)
 * Col J (10) = Venda
 */
function detect0305Columns(sheet?: Sheet): { colCod: number; colTotal: number; colVenda: number } {
  let colCod = 7;
  let colTotal = 29;
  let colVenda = 10;
  const hRow = sheet && sheet.R ? sheet.R[1] : undefined;
  if (hRow) {
    for (let c = 1; c < hRow.length; c++) {
      const cell = hRow[c];
      if (!cell || cell[1] == null) continue;
      const text = String(cell[1])
        .trim()
        .toUpperCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
      if (/^(PRODUTO|CODIGO\s*PRODUTO|CODIGO|COD|MATERIAL|SKU)$/.test(text)) colCod = c;
      else if (/^TOTAL$/.test(text)) colTotal = c;
      else if (/^VENDA$/.test(text)) colVenda = c;
    }
  }
  return { colCod, colTotal, colVenda };
}

/**
 * Agrupa e soma as vendas de cada código de produto na aba 03.0519.
 * Como o mesmo produto pode aparecer em mais de uma linha (múltiplas UNBs/armazéns),
 * soma todas as ocorrências de cada código.
 */
function build0305SalesMap(sheet?: Sheet): Map<string, number> {
  const map = new Map<string, number>();
  if (!sheet || !sheet.R) return map;
  const { colCod, colTotal, colVenda } = detect0305Columns(sheet);

  for (let r = 2; r <= sheet.maxr; r++) {
    const row = sheet.R[r];
    if (!row) continue;
    const cCod = row[colCod];
    if (!cCod || cCod[1] == null) continue;
    const cod = String(cCod[1]).trim();
    if (!cod || cod === '0' || cod === '-') continue;

    const vTot = colTotal > 0 && row[colTotal] ? parseStockNumber(row[colTotal]![1]) : 0;
    const vVen = colVenda > 0 && row[colVenda] ? parseStockNumber(row[colVenda]![1]) : 0;
    const val = vTot !== 0 ? vTot : vVen;

    map.set(cod, (map.get(cod) || 0) + val);
  }
  return map;
}

/**
 * Fallback de vendas do mês da aba APOIO (seja colunas A/B, E/F ou M/N).
 */
function buildApoioSalesMap(sheet?: Sheet): Map<string, number> {
  const map = new Map<string, number>();
  if (!sheet || !sheet.R) return map;

  // 1. Tenta colunas M (13) e N (14)
  for (let r = 2; r <= sheet.maxr; r++) {
    const row = sheet.R[r];
    if (!row) continue;
    const k = row[13];
    const v = row[14];
    if (k && k[1] != null && v && v[1] != null) {
      const key = String(k[1]).trim();
      if (key && !map.has(key)) map.set(key, parseStockNumber(v[1]));
    }
  }
  if (map.size > 0) return map;

  // 2. Tenta colunas A (1) e B (2) a partir da linha 6 (código numérico -> venda mensal)
  for (let r = 6; r <= sheet.maxr; r++) {
    const row = sheet.R[r];
    if (!row) continue;
    const k = row[1];
    const v = row[2];
    if (k && k[1] != null && v && v[1] != null) {
      const key = String(k[1]).trim();
      if (/^\d+$/.test(key) && !map.has(key)) map.set(key, parseStockNumber(v[1]));
    }
  }
  if (map.size > 0) return map;

  // 3. Tenta colunas E (5) e F (6)
  for (let r = 2; r <= sheet.maxr; r++) {
    const row = sheet.R[r];
    if (!row) continue;
    const k = row[5];
    const v = row[6];
    if (k && k[1] != null && v && v[1] != null) {
      const key = String(k[1]).trim();
      if (/^\d+$/.test(key) && !map.has(key)) map.set(key, parseStockNumber(v[1]));
    }
  }
  return map;
}

/**
 * Detecta os dias úteis a partir de APOIO!B4 ou similar. Padrão: 22 dias úteis.
 */
function detectDiasUteis(apoio?: Sheet): number {
  if (apoio && apoio.R) {
    if (apoio.R[4] && apoio.R[4][2] && apoio.R[4][2]![1] != null) {
      const val = parseStockNumber(apoio.R[4][2]![1]);
      if (val > 0 && val <= 31) return val;
    }
    for (let r = 1; r <= Math.min(10, apoio.maxr); r++) {
      const row = apoio.R[r];
      if (!row) continue;
      for (let c = 1; c < row.length; c++) {
        const cell = row[c];
        if (cell && cell[1] != null && /DIAS\s*[UÚ]TEIS/i.test(String(cell[1]))) {
          if (row[c + 1] && row[c + 1]![1] != null) {
            const v = parseStockNumber(row[c + 1]![1]);
            if (v > 0 && v <= 31) return v;
          }
        }
      }
    }
  }
  return 22;
}

export function syncItemsWith020502(
  items: ExportItem[],
  s0205?: Sheet,
  s0205Grp?: Sheet,
  aux: ExportAuxSheets = {},
): ExportItem[] {
  const stockMap = new Map<string, number>();

  if (s0205) {
    const { colCod, colDisp, colSaldo } = detect0205Columns(s0205);

    for (let r = 2; r <= s0205.maxr; r++) {
      const row = s0205.R[r];
      if (!row) continue;
      const cCod = row[colCod];
      if (!cCod || cCod[1] == null) continue;
      const cod = String(cCod[1]).trim();
      if (!cod) continue;

      const cValDisp = colDisp > 0 && row[colDisp] ? row[colDisp]![1] : null;
      const cValSaldo = colSaldo > 0 && row[colSaldo] ? row[colSaldo]![1] : null;

      let rawVal = cValDisp != null && String(cValDisp).trim() !== '' ? cValDisp : cValSaldo;
      if (rawVal == null) rawVal = 0;

      let stockNum = parseStockNumber(rawVal);

      // Verificação específica: Subzero 1L (10530)
      if (cod === '10530' && stockNum >= 1000) {
        stockNum = 0;
      }

      stockMap.set(cod, stockNum);
    }
  }

  if (s0205Grp && stockMap.size === 0) {
    const { colCod, colDisp, colSaldo } = detect0205Columns(s0205Grp);

    for (let r = 2; r <= s0205Grp.maxr; r++) {
      const row = s0205Grp.R[r];
      if (!row) continue;
      const cCod = row[colCod];
      if (!cCod || cCod[1] == null) continue;
      const cod = String(cCod[1]).trim();
      if (!cod) continue;

      const cValDisp = colDisp > 0 && row[colDisp] ? row[colDisp]![1] : null;
      const cValSaldo = colSaldo > 0 && row[colSaldo] ? row[colSaldo]![1] : null;

      let rawVal = cValDisp != null && String(cValDisp).trim() !== '' ? cValDisp : cValSaldo;
      if (rawVal == null) rawVal = 0;

      let stockNum = parseStockNumber(rawVal);
      if (cod === '10530' && stockNum >= 1000) {
        stockNum = 0;
      }

      stockMap.set(cod, stockNum);
    }
  }

  // Fontes auxiliares, na mesma ordem das fórmulas da aba ESTOQUE do Excel
  // 02.03.04: código (padrão A) -> Saída (padrão G) e Reserva (padrão F)
  const { colCod: col0304Cod, colSaida: col0304Saida, colReserva: col0304Reserva } = detect0304Columns(aux.s0304);
  const vendidoMap = new Map<string, number>();
  const reservaMap = new Map<string, number>();

  if (aux.s0304 && aux.s0304.R) {
    for (let r = 2; r <= aux.s0304.maxr; r++) {
      const row = aux.s0304.R[r];
      if (!row) continue;
      const k = row[col0304Cod];
      if (!k || k[1] == null) continue;
      const key = String(k[1]).trim();
      if (!key || key === '0' || key === '-') continue;

      const vSaida = col0304Saida > 0 && row[col0304Saida] && row[col0304Saida]![1] != null
        ? parseStockNumber(row[col0304Saida]![1])
        : 0;
      const vReserva = col0304Reserva > 0 && row[col0304Reserva] && row[col0304Reserva]![1] != null
        ? parseStockNumber(row[col0304Reserva]![1])
        : 0;

      vendidoMap.set(key, (vendidoMap.get(key) || 0) + vSaida);
      reservaMap.set(key, (reservaMap.get(key) || 0) + vReserva);
    }
  }

  // Vendas do mês: 03.05.19 como fonte primária, com fallback em APOIO
  const salesMap0305 = build0305SalesMap(aux.s030519);
  const salesMapApoio = buildApoioSalesMap(aux.apoio);
  const diasUteis = detectDiasUteis(aux.apoio);

  const hasSalesSource = salesMap0305.size > 0 || salesMapApoio.size > 0;
  const hasStockBase = stockMap.size > 0;
  const filteredItems = items.filter((item) => String(item.codigo).trim() !== '6185');

  return filteredItems.map((item) => {
    const cod = String(item.codigo).trim();

    // ESTOQUE = Disponível (02.05.02) − Saída (02.03.04) − Reserva (02.03.04)
    let estoque = item.estoque;
    const vendido = vendidoMap.get(cod) ?? 0;
    const reserva = reservaMap.get(cod) ?? 0;

    if (hasStockBase) {
      const baseStock = stockMap.has(cod) ? stockMap.get(cod)! : item.estoque;
      estoque = baseStock - vendido - reserva;
    } else if (reserva > 0) {
      estoque = Math.max(0, item.estoque - reserva);
    }

    // Proteção para o código 10530
    if (cod === '10530' && estoque >= 1000) {
      estoque = 0;
    }

    // V.M DIÁRIA = ROUNDUP(vendas do mês na 03.05.19 ÷ dias úteis), mínimo 1.
    // Se o valor foi editado à mão (vmManual), mantém a edição do usuário.
    let vmDiaria = item.vmDiaria > 0 ? item.vmDiaria : 1;
    if (hasSalesSource && !item.vmManual) {
      const vendasMes = salesMap0305.get(cod) ?? salesMapApoio.get(cod);
      if (vendasMes !== undefined && vendasMes > 0) {
        const calc = roundUp(vendasMes / diasUteis);
        vmDiaria = calc <= 0 ? 1 : calc;
      } else if (vendasMes === 0) {
        vmDiaria = 1;
      }
    }

    const { dEstoque, status } = computeExportMetrics(estoque, vmDiaria);

    return {
      ...item,
      estoque,
      vmDiaria,
      dEstoque,
      status,
    };
  });
}

/**
 * Constrói a aba EXPORTAÇÃO no formato idêntico ao modelo da imagem de referência.
 */
export function buildExportacaoSheet(
  items: ExportItem[],
  styles: CellStyle[],
  sheetIndex: number,
  existingSheet?: Sheet,
): Sheet {
  const st = ensureExportStyles(styles);

  const raw: SheetRaw = {
    name: 'EXPORTAÇÃO',
    hidden: false,
    maxr: items.length + 1,
    maxc: 10,
    cells: {},
    cw: {
      '1': [160, 0], // GRUPO
      '2': [150, 0], // EMBALAGEM
      '3': [70, 0],  // TIPO
      '4': [90, 0],  // CODIGO
      '5': [420, 0], // DISCRIÇÃO
      '6': [60, 0],  // UM
      '7': [110, 0], // ESTOQUE
      '8': [115, 0], // V.M DIÁRIA
      '9': [110, 0], // D.ESTOQUE
      '10': [140, 0], // STATUS
    },
    rh: {
      '1': [32, 0],
    },
    drh: 26,
    dcw: 100,
    fz: 'A2',
    grid: true,
    tab: '00107c41', // Verde escuro Excel
    f: {},
    mg: [],
    cf: [],
    dr: [],
  };

  // Linha 1: Cabeçalho
  const headers: Array<[number, string, number]> = [
    [1, 'GRUPO', st.headerBlack],
    [2, 'EMBALAGEM', st.headerBlack],
    [3, 'TIPO', st.headerBlack],
    [4, 'CODIGO', st.headerBlack],
    [5, 'DISCRIÇÃO', st.headerBlack],
    [6, 'UM', st.headerBlack],
    [7, 'ESTOQUE', st.headerBlack],
    [8, 'V.M DIÁRIA', st.headerRed],
    [9, 'D.ESTOQUE', st.headerBlack],
    [10, 'STATUS', st.headerBlack],
  ];

  raw.cells[1] = headers.map(([c, val, styleId]) => [c, val, styleId] as CellTuple);

  // Linhas de dados
  items.forEach((it, idx) => {
    const r = idx + 2;
    raw.rh![r] = [26, 0];

    const destStyle = destoqueStyleFor(st, it.status, it.dEstoque);

    let statusStyle = st.statusOk;
    if (it.status === 'FALTA') statusStyle = st.statusFalta;
    else if (it.status === 'RISCO DE FALTA') statusStyle = st.statusRisco;

    const rowCells: CellTuple[] = [
      [1, it.grupo, st.dataBold],
      [2, it.embalagem, st.dataBold],
      [3, it.tipo, st.dataBold],
      [4, it.codigo, st.dataCenter],
      [5, it.descricao, st.dataCenter],
      [6, it.unidade, st.dataCenter],
      [7, it.estoque, st.estoqueYellow],
      [8, it.vmDiaria, st.dataCenter],
      [9, displayDias(it.dEstoque), destStyle],
      [10, it.status, statusStyle],
    ];

    raw.cells[r] = rowCells;
  });

  const prepared = prepareSheet(raw, sheetIndex);
  prepared.fr = 1;
  prepared.fc = 0;
  if (existingSheet) {
    prepared.id = existingSheet.id;
  }
  return prepared;
}

/**
 * Exporta a tabela filtrada ou completa para arquivo Excel (.xlsx).
 */
export function exportToExcelFile(items: ExportItem[], fileName = 'STATUS_ESTOQUE.xlsx'): void {
  const data = items.map((it) => ({
    GRUPO: it.grupo,
    EMBALAGEM: it.embalagem,
    TIPO: it.tipo,
    CODIGO: it.codigo,
    DISCRIÇÃO: it.descricao,
    UM: it.unidade,
    ESTOQUE: it.estoque,
    'V.M DIÁRIA': it.vmDiaria,
    'D.ESTOQUE': displayDias(it.dEstoque),
    STATUS: it.status,
  }));

  const worksheet = XLSX.utils.json_to_sheet(data);
  worksheet['!cols'] = [
    { wch: 18 },
    { wch: 16 },
    { wch: 8 },
    { wch: 10 },
    { wch: 50 },
    { wch: 6 },
    { wch: 12 },
    { wch: 14 },
    { wch: 12 },
    { wch: 16 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'EXPORTAÇÃO');
  XLSX.writeFile(workbook, fileName);
}

/**
 * Exporta para arquivo CSV com codificação UTF-8 e delimitador ponto e vírgula.
 */
export function exportToCsvFile(items: ExportItem[], fileName = 'STATUS_ESTOQUE.csv'): void {
  const q = (v: any) => {
    const s = v == null ? '' : String(v);
    return /[";\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };

  const header = ['GRUPO', 'EMBALAGEM', 'TIPO', 'CODIGO', 'DISCRIÇÃO', 'UM', 'ESTOQUE', 'V.M DIÁRIA', 'D.ESTOQUE', 'STATUS'];
  const lines = [header.join(';')];

  for (const it of items) {
    lines.push([
      q(it.grupo),
      q(it.embalagem),
      q(it.tipo),
      q(it.codigo),
      q(it.descricao),
      q(it.unidade),
      q(it.estoque),
      q(it.vmDiaria),
      q(displayDias(it.dEstoque)),
      q(it.status),
    ].join(';'));
  }

  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(url);
}
