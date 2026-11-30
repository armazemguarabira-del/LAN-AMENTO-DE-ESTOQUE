import type { CellTuple, Sheet, SheetRaw } from '../types';
import { EXPORTACAO_MASTER_ITEMS } from '../data/exportacaoMasterData';
import { ESTOQUE_GRUPO_ITEMS } from '../data/estoqueGrupoData';
import { parseStockNumber, statusFromDias, type ExportAuxSheets } from './exportacaoSheet';
import { axes } from './sheetModel';

interface ProductClassInfo {
  grupo: string;
  embalagem: string;
  subgrupo: string;
  curva: string;
  vmDefault: number;
}

const DEFAULT_HEADERS = [
  'GRUPO',
  'EMBALAGEM',
  'SUBGRUPO',
  'CÓDIGO',
  'DESCRIÇÃO DO PRODUTO',
  'UNIDADE',
  'SALDO ANTERIOR',
  'ENTRADAS',
  'SAÍDAS',
  'SALDO ATUAL',
  'TRÂNSITO',
  'DISPONÍVEL',
  'ARMAZÉM',
  'DEPÓSITO',
  'CUSTO MÉDIO',
  'VALORIZAÇÃO',
  'CURVA',
  'DIAS COB.',
  'STATUS',
];

function normHeader(v: unknown): string {
  return String(v ?? '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function normalizeCode(v: unknown): string {
  if (v == null) return '';
  return String(v).trim();
}

function detect0205AllColumns(s0205: Sheet) {
  const cols = {
    armazem: 1,
    deposito: 2,
    codigo: 4,
    descricao: 5,
    unidade: 6,
    saldoAnt: 7,
    entradas: 8,
    saidas: 9,
    saldoAtual: 10,
    transito: 11,
    disponivel: 12,
    valorizacao: 21,
    tipo: 23,
    custoMedio: 25,
  };

  const hRow = s0205.R?.[1];
  if (!hRow) return cols;

  for (let c = 1; c < hRow.length; c++) {
    const cell = hRow[c];
    if (!cell || cell[1] == null) continue;
    const t = normHeader(cell[1]);
    if (!t) continue;

    if (/^ARMAZEM$/.test(t)) cols.armazem = c;
    else if (/^DEPOSITO$/.test(t)) cols.deposito = c;
    else if (/^(PRODUTO|CODIGO|COD|MATERIAL)$/.test(t)) cols.codigo = c;
    else if (/^DESCRICAO/.test(t)) cols.descricao = c;
    else if (/^(UNIDADE|UM|UN)$/.test(t)) cols.unidade = c;
    else if (/^SALDO\s*ANT/.test(t)) cols.saldoAnt = c;
    else if (/^ENTRADAS?$/.test(t)) cols.entradas = c;
    else if (/^SAIDAS?$/.test(t)) cols.saidas = c;
    else if (/^SALDO\s*ATUAL/.test(t) && !/REAL/.test(t)) cols.saldoAtual = c;
    else if (/^TRANSITO$/.test(t)) cols.transito = c;
    else if (/^DISPONIVEL$/.test(t) || (/^DISP/.test(t) && !/VALOR|CUSTO|GRADE/.test(t))) cols.disponivel = c;
    else if (/^VALORIZACAO$/.test(t)) cols.valorizacao = c;
    else if (/^TIPO$/.test(t)) cols.tipo = c;
    else if (/^CUSTO\s*MEDIO$/.test(t)) cols.custoMedio = c;
  }

  return cols;
}

function inferGroupAndPackaging(descRaw: string, tipoRaw: string): { grupo: string; embalagem: string; subgrupo: string } {
  const d = normHeader(descRaw);
  const t = normHeader(tipoRaw);

  let embalagem = 'OUTROS';
  if (/LITRAO|GFA VD 1L|VD 1L|990ML/.test(d)) embalagem = 'LITRÃO';
  else if (/600\s*ML|600ML/.test(d)) embalagem = '600ML';
  else if (/300\s*ML|300ML|LIGHTOW/.test(d)) embalagem = 'VD 300ML';
  else if (/LONG\s*NECK|LN\b|355\s*ML|330\s*ML|275\s*ML|269\s*ML.*GFA/.test(d)) embalagem = 'LONG NECK';
  else if (/LATA\s*269|LT\s*269|269\s*ML/.test(d)) embalagem = 'LATA 269ML';
  else if (/LATA\s*350|LT\s*350|SLEEK\s*350|350\s*ML/.test(d)) embalagem = 'LATA 350ML';
  else if (/LATA\s*473|LT\s*473|473\s*ML/.test(d)) embalagem = 'LATA 473ML';
  else if (/PET\s*2L|2L\b/.test(d)) embalagem = 'PET 2L';
  else if (/PET\s*1,5|PET\s*1\.5|1,5L|1\.5L/.test(d)) embalagem = 'PET 1,5L';
  else if (/PET\s*1L|1L\b/.test(d)) embalagem = 'PET 1L';
  else if (/PET\s*500|500\s*ML/.test(d)) embalagem = 'PET 500ML';
  else if (/PET\s*200|200\s*ML/.test(d)) embalagem = 'PET 200ML';
  else if (/BARRIL|CHOPP\s*\d+L/.test(d)) embalagem = 'BARRIL';

  let grupo = 'OUTROS';
  if (/AGUA\s*MIN|AGUA\s*TONICA/.test(d)) {
    grupo = /TONICA/.test(d) ? 'NAB' : 'AGUA';
  } else if (/GUARANA|PEPSI|SUKITA|SODA|H2OH|GATORADE|LIPTON|TONICA|RED\s*BULL|FUSION|TORNADO|DO\s*BEM|SUCO|ENERGETICO/.test(d)) {
    grupo = 'NAB';
  } else if (/SKOL|BRAHMA|ANTARCTICA|BUDWEISER|STELLA|CORONA|SPATEN|ORIGINAL|BOHEMIA|COLORADO|PATAGONIA|MICHELOB|BEATS|MIKS|CHOPP|CERV/.test(d)) {
    grupo = 'CERV';
  } else if (/CACHACA|PIT[UÚ]|51\b|YPIOCA/.test(d)) {
    grupo = 'CACHAÇA';
  } else if (/VODKA|SMIRNOFF|ORLOFF|ABSOLUT/.test(d)) {
    grupo = 'VODKA';
  } else if (/WHISKY|JOHNNIE|BLACK\s*WHITE|OLD\s*PARR|BALLANTINE|CHIVAS|JACK\s*DANIEL/.test(d)) {
    grupo = 'WHISKY';
  } else if (/GIN\b|TANQUERAY|GORDONS|BEEFEATER/.test(d)) {
    grupo = 'GIN';
  } else if (/VINHO|ESPUMANTE/.test(d)) {
    grupo = /ESPUMANTE/.test(d) ? 'ESPUMANTE' : 'VINHO';
  } else if (/GARRAFEIRA/.test(d)) {
    grupo = 'GARRAFEIRA PLASTICA';
  }

  let subgrupo = 'OW';
  if (embalagem === 'LITRÃO' || embalagem === '600ML' || embalagem === 'VD 300ML' || /RGB|RETORN/.test(d)) {
    subgrupo = 'RGB';
  } else if (t === 'PA' && /BARRIL|GARRAFEIRA/.test(d)) {
    subgrupo = 'PA';
  }

  return { grupo, embalagem, subgrupo };
}

function buildClassificationDictionary(
  origSheets: SheetRaw[],
  liveSheets: Sheet[],
): Map<string, ProductClassInfo> {
  const dict = new Map<string, ProductClassInfo>();

  const ensure = (cod: string): ProductClassInfo => {
    let entry = dict.get(cod);
    if (!entry) {
      entry = { grupo: '', embalagem: '', subgrupo: '', curva: '', vmDefault: 0 };
      dict.set(cod, entry);
    }
    return entry;
  };

  // 0. Edições vivas na aba 02.05.02 POR GRUPO têm prioridade máxima
  const livePorGrupo = liveSheets.find((s) => s.name === '02.05.02 POR GRUPO');
  if (livePorGrupo?.R) {
    for (let r = 2; r <= livePorGrupo.maxr; r++) {
      const row = livePorGrupo.R[r];
      if (!row) continue;
      const cod = normalizeCode(row[4]?.[1]);
      if (!cod) continue;
      const info = ensure(cod);
      const g = String(row[1]?.[1] ?? '').trim().toUpperCase();
      const e = String(row[2]?.[1] ?? '').trim().toUpperCase();
      const sg = String(row[3]?.[1] ?? '').trim().toUpperCase();
      const cv = String(row[17]?.[1] ?? '').trim().toUpperCase();
      if (g) info.grupo = g;
      if (e) info.embalagem = e;
      if (sg) info.subgrupo = sg;
      if (cv) info.curva = cv;
    }
  }

  // 1. Dados originais da aba 02.05.02 POR GRUPO (do arquivo base)
  const origPorGrupo = origSheets.find((s) => s.name === '02.05.02 POR GRUPO');
  if (origPorGrupo) {
    for (let r = 2; r <= origPorGrupo.maxr; r++) {
      const cells = origPorGrupo.cells?.[String(r)] || origPorGrupo.cells?.[r];
      if (!cells) continue;
      const byCol = new Map<number, any>();
      for (const cell of cells) byCol.set(cell[0], cell[1]);
      const cod = normalizeCode(byCol.get(4));
      if (!cod) continue;
      const info = ensure(cod);
      const g = String(byCol.get(1) ?? '').trim().toUpperCase();
      const e = String(byCol.get(2) ?? '').trim().toUpperCase();
      const sg = String(byCol.get(3) ?? '').trim().toUpperCase();
      const cv = String(byCol.get(17) ?? '').trim().toUpperCase();
      if (!info.grupo && g) info.grupo = g;
      if (!info.embalagem && e) info.embalagem = e;
      if (!info.subgrupo && sg) info.subgrupo = sg;
      if (!info.curva && cv) info.curva = cv;
    }
  }

  // 2. Aba GRUPO (310+ itens: col 1 EMBALAGEM, col 2 GRUPO, col 3 SUBGRUPO, col 4 COD)
  const grupoSheet = liveSheets.find((s) => s.name === 'GRUPO');
  if (grupoSheet?.R) {
    for (let r = 2; r <= grupoSheet.maxr; r++) {
      const row = grupoSheet.R[r];
      if (!row) continue;
      const cod = normalizeCode(row[4]?.[1]);
      if (!cod) continue;
      const info = ensure(cod);
      const emb = String(row[1]?.[1] ?? '').trim().toUpperCase();
      const grp = String(row[2]?.[1] ?? '').trim().toUpperCase();
      const sub = String(row[3]?.[1] ?? '').trim().toUpperCase();
      if (!info.grupo && grp) info.grupo = grp;
      if (!info.embalagem && emb) info.embalagem = emb;
      if (!info.subgrupo && sub) info.subgrupo = sub;
    }
  }

  // 3. Mestre de exportação (342 itens)
  for (const it of EXPORTACAO_MASTER_ITEMS) {
    const cod = normalizeCode(it.codigo);
    if (!cod) continue;
    const info = ensure(cod);
    if (!info.grupo && it.grupo) info.grupo = it.grupo.trim().toUpperCase();
    if (!info.embalagem && it.embalagem) info.embalagem = it.embalagem.trim().toUpperCase();
    if (!info.subgrupo && it.tipo) info.subgrupo = it.tipo.trim().toUpperCase();
    if (!info.vmDefault && it.vmDiaria > 0) info.vmDefault = it.vmDiaria;
  }

  // 4. Dados estáticos de ESTOQUE_GRUPO_ITEMS (para Curva)
  for (const it of ESTOQUE_GRUPO_ITEMS) {
    const cod = normalizeCode(it.codigo);
    if (!cod) continue;
    const info = ensure(cod);
    if (!info.curva && it.curva) info.curva = it.curva.trim().toUpperCase();
  }

  // 5. Aba CURVA (col 2 COD, col 13 Curva, col 10 Qtde/Dia)
  const curvaSheet = liveSheets.find((s) => s.name === 'CURVA');
  if (curvaSheet?.R) {
    for (let r = 5; r <= curvaSheet.maxr; r++) {
      const row = curvaSheet.R[r];
      if (!row) continue;
      const cod = normalizeCode(row[2]?.[1]);
      if (!cod || !/^\d+$/.test(cod)) continue;
      const info = ensure(cod);
      const cv = String(row[13]?.[1] ?? '').trim().toUpperCase();
      if (!info.curva && (cv === 'A' || cv === 'B' || cv === 'C')) {
        info.curva = cv;
      }
      const qtdeDia = parseStockNumber(row[10]?.[1]);
      if (!info.vmDefault && qtdeDia > 0) {
        info.vmDefault = qtdeDia;
      }
    }
  }

  return dict;
}

function buildSalesAndAuxLookups(aux: ExportAuxSheets) {
  const vendidoMap = new Map<string, number>();
  const reservaMap = new Map<string, number>();

  if (aux.s0304?.R) {
    let colCod = 1;
    let colReserva = 6;
    let colSaida = 7;
    for (let r = 1; r <= Math.min(5, aux.s0304.maxr); r++) {
      const row = aux.s0304.R[r];
      if (!row) continue;
      let found = false;
      for (let c = 1; c < row.length; c++) {
        const text = normHeader(row[c]?.[1]);
        if (!text) continue;
        if (/^(CODIGO\s*PRODUTO|CODIGO|COD|PRODUTO|MATERIAL)$/.test(text)) {
          colCod = c;
          found = true;
        } else if (/^SAIDAS?$/.test(text)) {
          colSaida = c;
          found = true;
        } else if (/RESERVA/.test(text)) {
          colReserva = c;
          found = true;
        }
      }
      if (found) break;
    }

    for (let r = 2; r <= aux.s0304.maxr; r++) {
      const row = aux.s0304.R[r];
      if (!row) continue;
      const key = normalizeCode(row[colCod]?.[1]);
      if (!key || key === '0' || key === '-') continue;
      const vSaida = row[colSaida]?.[1] != null ? parseStockNumber(row[colSaida]![1]) : 0;
      const vRes = row[colReserva]?.[1] != null ? parseStockNumber(row[colReserva]![1]) : 0;
      vendidoMap.set(key, (vendidoMap.get(key) || 0) + vSaida);
      reservaMap.set(key, (reservaMap.get(key) || 0) + vRes);
    }
  }

  const salesMap = new Map<string, number>();
  if (aux.s030519?.R) {
    let colCod = 7;
    let colTotal = 29;
    let colVenda = 10;
    const hRow = aux.s030519.R[1];
    if (hRow) {
      for (let c = 1; c < hRow.length; c++) {
        const t = normHeader(hRow[c]?.[1]);
        if (/^(PRODUTO|CODIGO\s*PRODUTO|CODIGO|COD|MATERIAL|SKU)$/.test(t)) colCod = c;
        else if (/^TOTAL$/.test(t)) colTotal = c;
        else if (/^VENDA$/.test(t)) colVenda = c;
      }
    }
    for (let r = 2; r <= aux.s030519.maxr; r++) {
      const row = aux.s030519.R[r];
      if (!row) continue;
      const cod = normalizeCode(row[colCod]?.[1]);
      if (!cod || cod === '0' || cod === '-') continue;
      const vTot = row[colTotal]?.[1] != null ? parseStockNumber(row[colTotal]![1]) : 0;
      const vVen = row[colVenda]?.[1] != null ? parseStockNumber(row[colVenda]![1]) : 0;
      const val = vTot !== 0 ? vTot : vVen;
      salesMap.set(cod, (salesMap.get(cod) || 0) + val);
    }
  }

  if (salesMap.size === 0 && aux.apoio?.R) {
    for (let r = 2; r <= aux.apoio.maxr; r++) {
      const row = aux.apoio.R[r];
      if (!row) continue;
      const k = normalizeCode(row[13]?.[1]);
      const v = row[14]?.[1];
      if (k && v != null && !salesMap.has(k)) {
        salesMap.set(k, parseStockNumber(v));
      }
    }
  }

  let diasUteis = 22;
  if (aux.apoio?.R?.[4]?.[2]?.[1] != null) {
    const val = parseStockNumber(aux.apoio.R[4][2]![1]);
    if (val > 0 && val <= 31) diasUteis = val;
  }

  return { vendidoMap, reservaMap, salesMap, diasUteis };
}

/**
 * Reconstrói completamente a aba "02.05.02 POR GRUPO" com base nos dados atuais da aba "02.05.02".
 * Mantém o cabeçalho da linha 1 intacto, limpa linhas excedentes quando a 02.05.02 é apagada ou reduzida,
 * classifica cada item por Grupo, Embalagem, Subgrupo e Curva e ordena alfabeticamente por Grupo > Embalagem > Descrição.
 */
export function rebuild0205PorGrupoSheet(
  s0205: Sheet | undefined,
  s0205Grp: Sheet | undefined,
  origSheets: SheetRaw[],
  liveSheets: Sheet[],
  aux: ExportAuxSheets,
  manualVmByCode?: Map<string, number>,
): number {
  if (!s0205Grp) return 0;

  // Garante linha 1 de cabeçalho
  if (!s0205Grp.R[1] || !s0205Grp.R[1][1]) {
    const headerRow: CellTuple[] = DEFAULT_HEADERS.map((h, i) => [i + 1, h, 0]);
    s0205Grp.R[1] = [undefined as any, ...headerRow];
    s0205Grp.cells['1'] = headerRow;
  }

  // Captura classificações vivas de 02.05.02 POR GRUPO ANTES de limpar a aba
  const dict = buildClassificationDictionary(origSheets, liveSheets);

  const row1 = s0205Grp.R[1];
  const cell1 = s0205Grp.cells['1'] || s0205Grp.cells[1] || [];

  // Limpa linhas >= 2 da aba 02.05.02 POR GRUPO
  s0205Grp.R = [undefined as any, row1];
  s0205Grp.cells = { '1': cell1 };
  if (s0205Grp.f) {
    for (const k of Object.keys(s0205Grp.f)) {
      if (Number(k.split(',')[0]) >= 2) delete s0205Grp.f[k];
    }
  }

  if (!s0205 || !s0205.R || s0205.maxr < 2) {
    s0205Grp.maxr = 1;
    s0205Grp.maxc = Math.max(s0205Grp.maxc || 19, 19);
    s0205Grp.nr = Math.max(30, s0205Grp.fr + 10);
    axes(s0205Grp, 1, 1);
    return 0;
  }

  const cols = detect0205AllColumns(s0205);
  const { vendidoMap, reservaMap, salesMap, diasUteis } = buildSalesAndAuxLookups(aux);

  interface BuiltRow {
    grupo: string;
    embalagem: string;
    subgrupo: string;
    codigo: string | number;
    descricao: string;
    unidade: string;
    saldoAnt: any;
    entradas: any;
    saidas: any;
    saldoAtual: any;
    transito: any;
    disponivel: any;
    armazem: any;
    deposito: any;
    custoMedio: any;
    valorizacao: any;
    curva: string;
    diasCob: number;
    status: string;
  }

  const builtRows: BuiltRow[] = [];
  const seenCodes = new Set<string>();

  for (let r = 2; r <= s0205.maxr; r++) {
    const row = s0205.R[r];
    if (!row) continue;

    const rawCod = row[cols.codigo]?.[1];
    if (rawCod == null) continue;
    const codStr = String(rawCod).trim();
    if (!codStr || codStr === '-') continue;
    const codUpper = normHeader(codStr);
    if (codUpper === 'PRODUTO' || codUpper === 'CODIGO' || codUpper === 'TOTAL') continue;
    seenCodes.add(codStr);

    const descricao = String(row[cols.descricao]?.[1] ?? '').trim();
    const unidade = String(row[cols.unidade]?.[1] ?? '').trim();
    const tipoStr = String(row[cols.tipo]?.[1] ?? '').trim();

    const masterInfo = dict.get(codStr);
    const inferred = inferGroupAndPackaging(descricao, tipoStr);

    const grupo = masterInfo?.grupo || inferred.grupo;
    const embalagem = masterInfo?.embalagem || inferred.embalagem;
    const subgrupo = masterInfo?.subgrupo || inferred.subgrupo;
    const curva = masterInfo?.curva || 'C';

    const dispRaw = row[cols.disponivel]?.[1];
    const saldoAtualRaw = row[cols.saldoAtual]?.[1];
    const stockBaseRaw = dispRaw != null && String(dispRaw).trim() !== '' ? dispRaw : saldoAtualRaw;
    let estoque = parseStockNumber(stockBaseRaw) - (vendidoMap.get(codStr) ?? 0) - (reservaMap.get(codStr) ?? 0);
    if (codStr === '10530' && estoque >= 1000) {
      estoque = 0;
    }

    let vmDiaria = manualVmByCode?.get(codStr) ?? 0;
    if (vmDiaria <= 0) {
      const vendasMes = salesMap.get(codStr);
      if (vendasMes !== undefined && vendasMes > 0) {
        vmDiaria = Math.max(1, Math.ceil(vendasMes / diasUteis));
      } else if (masterInfo?.vmDefault && masterInfo.vmDefault > 0) {
        vmDiaria = masterInfo.vmDefault;
      } else {
        vmDiaria = 1;
      }
    }

    const dEstoque = vmDiaria > 0 ? estoque / vmDiaria : 0;
    const diasCob = Math.round(dEstoque * 10) / 10;
    const status = statusFromDias(dEstoque);

    builtRows.push({
      grupo,
      embalagem,
      subgrupo,
      codigo: typeof rawCod === 'number' ? rawCod : /^\d+$/.test(codStr) ? Number(codStr) : codStr,
      descricao,
      unidade,
      saldoAnt: row[cols.saldoAnt]?.[1] ?? '',
      entradas: row[cols.entradas]?.[1] ?? '',
      saidas: row[cols.saidas]?.[1] ?? '',
      saldoAtual: row[cols.saldoAtual]?.[1] ?? '',
      transito: row[cols.transito]?.[1] ?? '',
      disponivel: dispRaw ?? '',
      armazem: row[cols.armazem]?.[1] ?? 1,
      deposito: row[cols.deposito]?.[1] ?? 1,
      custoMedio: row[cols.custoMedio]?.[1] ?? 0,
      valorizacao: row[cols.valorizacao]?.[1] ?? 0,
      curva,
      diasCob,
      status,
    });
  }

  // Inclui itens cadastrados sem saldo na 02.05.02 (ex.: 10537, 20533 e demais itens em FALTA)
  for (const it of EXPORTACAO_MASTER_ITEMS) {
    const codStr = normalizeCode(it.codigo);
    if (!codStr || codStr === '6185' || seenCodes.has(codStr)) continue;
    seenCodes.add(codStr);

    const masterInfo = dict.get(codStr);
    const grupo = masterInfo?.grupo || it.grupo.trim().toUpperCase() || 'OUTROS';
    const embalagem = masterInfo?.embalagem || it.embalagem.trim().toUpperCase() || 'OUTROS';
    const subgrupo = masterInfo?.subgrupo || it.tipo.trim().toUpperCase() || 'OW';
    const curva = masterInfo?.curva || 'C';

    const estoque = 0 - (vendidoMap.get(codStr) ?? 0) - (reservaMap.get(codStr) ?? 0);
    let vmDiaria = manualVmByCode?.get(codStr) ?? 0;
    if (vmDiaria <= 0) {
      const vendasMes = salesMap.get(codStr);
      if (vendasMes !== undefined && vendasMes > 0) {
        vmDiaria = Math.max(1, Math.ceil(vendasMes / diasUteis));
      } else if (masterInfo?.vmDefault && masterInfo.vmDefault > 0) {
        vmDiaria = masterInfo.vmDefault;
      } else if (it.vmDiaria > 0) {
        vmDiaria = it.vmDiaria;
      } else {
        vmDiaria = 1;
      }
    }

    const dEstoque = vmDiaria > 0 ? estoque / vmDiaria : 0;
    const diasCob = Math.round(dEstoque * 10) / 10;
    const status = statusFromDias(dEstoque);

    builtRows.push({
      grupo,
      embalagem,
      subgrupo,
      codigo: it.codigo,
      descricao: it.descricao,
      unidade: it.unidade || 'cx',
      saldoAnt: '0/00',
      entradas: '0/00',
      saidas: '0/00',
      saldoAtual: '0/00',
      transito: '0/00',
      disponivel: '0/00',
      armazem: 1,
      deposito: 1,
      custoMedio: 0,
      valorizacao: 0,
      curva,
      diasCob,
      status,
    });
  }

  builtRows.sort(
    (a, b) =>
      a.grupo.localeCompare(b.grupo, 'pt-BR') ||
      a.embalagem.localeCompare(b.embalagem, 'pt-BR') ||
      a.subgrupo.localeCompare(b.subgrupo, 'pt-BR') ||
      a.descricao.localeCompare(b.descricao, 'pt-BR'),
  );

  for (let i = 0; i < builtRows.length; i++) {
    const item = builtRows[i];
    const r = i + 2;
    const values = [
      item.grupo,
      item.embalagem,
      item.subgrupo,
      item.codigo,
      item.descricao,
      item.unidade,
      item.saldoAnt,
      item.entradas,
      item.saidas,
      item.saldoAtual,
      item.transito,
      item.disponivel,
      item.armazem,
      item.deposito,
      item.custoMedio,
      item.valorizacao,
      item.curva,
      item.diasCob,
      item.status,
    ];
    const rowArr: CellTuple[] = [];
    const rSlot: CellTuple[] = [];
    for (let c = 1; c <= values.length; c++) {
      const tuple: CellTuple = [c, values[c - 1], 0];
      rowArr.push(tuple);
      rSlot[c] = tuple;
    }
    s0205Grp.R[r] = rSlot;
    s0205Grp.cells[String(r)] = rowArr;
  }

  s0205Grp.maxr = Math.max(1, builtRows.length + 1);
  s0205Grp.maxc = Math.max(s0205Grp.maxc || 19, 19);
  s0205Grp.nr = Math.max(s0205Grp.maxr + 30, 100);
  axes(s0205Grp, 1, 1);

  return builtRows.length;
}
