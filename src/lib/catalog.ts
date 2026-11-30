import type { Sheet, CellTuple } from '../types';
import { ESTOQUE_GRUPO_ITEMS } from '../data/estoqueGrupoData';
import { EXPORTACAO_MASTER_ITEMS } from '../data/exportacaoMasterData';

export interface ProductCatalogItem {
  codigo: string;
  descricao: string;
  peso: number;
  hl: number;
  cxPallet: number;
  custo: number;
  unidade: string;
}

const catalog = new Map<string, ProductCatalogItem>();
let initialized = false;

function normalizeCode(code: unknown): string {
  if (code == null) return '';
  const s = String(code).trim();
  if (!s) return '';
  return s;
}

function getOrCreate(code: string): ProductCatalogItem {
  let item = catalog.get(code);
  if (!item) {
    item = {
      codigo: code,
      descricao: '',
      peso: 0,
      hl: 0,
      cxPallet: 0,
      custo: 0,
      unidade: '',
    };
    catalog.set(code, item);
  }
  return item;
}

/** Inicializa o catálogo de produtos a partir das abas da planilha e dos dados de estoque. */
export function initProductCatalog(sheets: Sheet[]): void {
  catalog.clear();

  // 1. Catálogo mestre da aba 01.11 (19.861 produtos)
  const s0111 = sheets.find((s) => s.name === '01.11');
  if (s0111) {
    for (let r = 2; r <= s0111.maxr; r++) {
      const row = s0111.R[r];
      if (!row) continue;
      const cCode = row[2];
      const cDesc = row[3];
      const cPeso = row[14];
      const cHL = row[16];
      const cPallet = row[23];
      if (cCode && cCode[1] != null) {
        const code = normalizeCode(cCode[1]);
        if (code) {
          const it = getOrCreate(code);
          if (cDesc && cDesc[1]) it.descricao = String(cDesc[1]).trim();
          if (cPeso && cPeso[1] != null) it.peso = Number(cPeso[1]) || 0;
          if (cHL && cHL[1] != null) it.hl = Number(cHL[1]) || 0;
          if (cPallet && cPallet[1] != null) it.cxPallet = Number(cPallet[1]) || 0;
        }
      }
    }
  }

  // 2. Fator HL e Fator Pallet da aba P.E.
  const pe = sheets.find((s) => s.name === 'P.E.');
  if (pe) {
    for (let r = 2; r <= pe.maxr; r++) {
      const row = pe.R[r];
      if (!row) continue;
      const cCode = row[2];
      const cDesc = row[3];
      const cHL = row[10];
      const cPall = row[12];
      if (cCode && cCode[1] != null) {
        const code = normalizeCode(cCode[1]);
        if (code) {
          const it = getOrCreate(code);
          if (!it.descricao && cDesc && cDesc[1]) it.descricao = String(cDesc[1]).trim();
          if (cHL && cHL[1] != null) it.hl = Number(cHL[1]) || 0;
          if (cPall && cPall[1] != null) it.cxPallet = Number(cPall[1]) || 0;
        }
      }
    }
  }

  // 3. Unidades e custos médios da aba 02.05.02
  const s0205 = sheets.find((s) => s.name === '02.05.02');
  if (s0205) {
    for (let r = 2; r <= s0205.maxr; r++) {
      const row = s0205.R[r];
      if (!row) continue;
      const cCode = row[4];
      const cDesc = row[5];
      const cUnid = row[6];
      const cCusto = row[25];
      if (cCode && cCode[1] != null) {
        const code = normalizeCode(cCode[1]);
        if (code) {
          const it = getOrCreate(code);
          if (!it.descricao && cDesc && cDesc[1]) it.descricao = String(cDesc[1]).trim();
          if (cUnid && cUnid[1]) it.unidade = String(cUnid[1]).trim();
          if (cCusto && cCusto[1] != null) it.custo = Number(cCusto[1]) || 0;
        }
      }
    }
  }

  // 4. Aba ESTOQUE
  const estoque = sheets.find((s) => s.name === 'ESTOQUE');
  if (estoque) {
    for (let r = 2; r <= estoque.maxr; r++) {
      const row = estoque.R[r];
      if (!row) continue;
      const cCode = row[5];
      const cDesc = row[6];
      const cUnid = row[7];
      if (cCode && cCode[1] != null) {
        const code = normalizeCode(cCode[1]);
        if (code) {
          const it = getOrCreate(code);
          if (!it.descricao && cDesc && cDesc[1]) it.descricao = String(cDesc[1]).trim();
          if (!it.unidade && cUnid && cUnid[1]) it.unidade = String(cUnid[1]).trim();
        }
      }
    }
  }

  // 5. Dados estáticos de fallback
  for (const item of ESTOQUE_GRUPO_ITEMS) {
    const code = normalizeCode(item.codigo);
    if (code) {
      const it = getOrCreate(code);
      if (!it.descricao && item.descricao) it.descricao = item.descricao.trim();
      if (!it.unidade && item.unidade) it.unidade = item.unidade.trim();
      if (!it.custo && item.custoMedio != null) it.custo = Number(item.custoMedio) || 0;
    }
  }

  // 6. Dados mestre de exportação (EXPORTACAO_MASTER_ITEMS)
  for (const item of EXPORTACAO_MASTER_ITEMS) {
    const code = normalizeCode(item.codigo);
    if (code) {
      const it = getOrCreate(code);
      if (!it.descricao && item.descricao) it.descricao = item.descricao.trim();
      if (!it.unidade && item.unidade) it.unidade = item.unidade.trim();
    }
  }

  initialized = true;
}

/** Localiza um produto pelo código digitado. */
export function findProduct(code: unknown): ProductCatalogItem | null {
  const norm = normalizeCode(code);
  if (!norm) return null;
  const direct = catalog.get(norm);
  if (direct) return direct;
  // Tenta sem zeros à esquerda ou como número
  const num = Number(norm);
  if (!isNaN(num)) {
    const byNum = catalog.get(String(num));
    if (byNum) return byNum;
  }
  return null;
}

/** Retorna true se o catálogo já foi montado. */
export function isCatalogReady(): boolean {
  return initialized && catalog.size > 0;
}

/**
 * Atualiza o valor de uma célula no modelo da aba, criando a tupla se necessário.
 * Retorna true se o valor mudou.
 */
export function setCellValueDirect(sheet: Sheet, r: number, c: number, val: any): boolean {
  if (!sheet.R[r]) sheet.R[r] = [];
  let t = sheet.R[r]![c];
  if (!t) {
    t = [c, null, 0] as CellTuple;
    sheet.R[r]![c] = t;
    if (!sheet.cells[r]) sheet.cells[r] = [];
    sheet.cells[r].push(t);
  }
  const prev = t[1];
  t[1] = val;
  sheet.maxr = Math.max(sheet.maxr, r);
  sheet.maxc = Math.max(sheet.maxc, c);
  return prev !== val;
}

/**
 * Recalcula toda a aba PUXADA (D-1 e D-2) com base nos códigos e quantidades digitadas.
 * Retorna a lista de alterações [linha, coluna, novo_valor].
 */
export function recalcPuxadaSheet(sheet: Sheet): Array<[number, number, any]> {
  if (sheet.name !== 'PUXADA') return [];
  const changed: Array<[number, number, any]> = [];

  const updateCell = (r: number, c: number, v: any) => {
    if (setCellValueDirect(sheet, r, c, v)) {
      changed.push([r, c, v]);
    }
  };

  let sumHL_Left = 0;
  let sumPeso_Left = 0;
  let sumVal_Left = 0;
  let sumPal_Left = 0;

  let sumHL_Right = 0;
  let sumPeso_Right = 0;
  let sumVal_Right = 0;
  let sumPal_Right = 0;

  // Linhas 6 a 27
  for (let r = 6; r <= 27; r++) {
    const row = sheet.R[r];
    // --- LADO ESQUERDO: D-1 ---
    const codLeft = row && row[2] ? row[2]![1] : null;
    let qtdeLeft = row && row[4] ? Number(row[4]![1]) || 0 : 0;
    let palLeft = row && row[9] ? Number(row[9]![1]) || 0 : 0;

    if (codLeft != null && String(codLeft).trim() !== '') {
      const prod = findProduct(codLeft);
      if (prod) {
        updateCell(r, 3, prod.descricao);
        // Se linha 11-27 e paletes preenchido mas qtde zero, calcula qtde a partir de paletes
        if (r >= 11 && palLeft > 0 && qtdeLeft === 0 && prod.cxPallet > 0) {
          qtdeLeft = palLeft * prod.cxPallet;
          updateCell(r, 4, qtdeLeft);
        } else if (prod.cxPallet > 0 && qtdeLeft > 0 && palLeft === 0) {
          palLeft = Math.round((qtdeLeft / prod.cxPallet) * 100) / 100;
          updateCell(r, 9, palLeft);
        }

        const hl = qtdeLeft > 0 && prod.hl > 0 ? Math.round(qtdeLeft * prod.hl * 100) / 100 : 0;
        const peso = qtdeLeft > 0 && prod.peso > 0 ? Math.round(qtdeLeft * prod.peso * 100) / 100 : 0;
        const val = qtdeLeft > 0 && prod.custo > 0 ? Math.round(qtdeLeft * prod.custo * 100) / 100 : 0;

        updateCell(r, 1, qtdeLeft);
        updateCell(r, 6, hl);
        updateCell(r, 7, peso);
        updateCell(r, 8, val);

        sumHL_Left += hl;
        sumPeso_Left += peso;
        sumVal_Left += val;
        sumPal_Left += palLeft;
      }
    } else {
      // Código vazio: limpa descrição e dependências se estavam preenchidas
      if (row && row[3] && row[3]![1] != null && row[3]![1] !== '') updateCell(r, 3, null);
      if (row && row[6] && row[6]![1] !== 0) updateCell(r, 6, 0);
      if (row && row[7] && row[7]![1] !== 0) updateCell(r, 7, 0);
      if (row && row[8] && row[8]![1] !== 0) updateCell(r, 8, 0);
    }

    // --- LADO DIREITO: D-2 ---
    const codRight = row && row[13] ? row[13]![1] : null;
    let qtdeRight = row && row[15] ? Number(row[15]![1]) || 0 : 0;
    let palRight = row && row[20] ? Number(row[20]![1]) || 0 : 0;

    if (codRight != null && String(codRight).trim() !== '') {
      const prod = findProduct(codRight);
      if (prod) {
        updateCell(r, 14, prod.descricao);
        if (r >= 11 && palRight > 0 && qtdeRight === 0 && prod.cxPallet > 0) {
          qtdeRight = palRight * prod.cxPallet;
          updateCell(r, 15, qtdeRight);
        } else if (prod.cxPallet > 0 && qtdeRight > 0 && palRight === 0) {
          palRight = Math.round((qtdeRight / prod.cxPallet) * 100) / 100;
          updateCell(r, 20, palRight);
        }

        const hl = qtdeRight > 0 && prod.hl > 0 ? Math.round(qtdeRight * prod.hl * 100) / 100 : 0;
        const peso = qtdeRight > 0 && prod.peso > 0 ? Math.round(qtdeRight * prod.peso * 100) / 100 : 0;
        const val = qtdeRight > 0 && prod.custo > 0 ? Math.round(qtdeRight * prod.custo * 100) / 100 : 0;

        updateCell(r, 17, hl);
        updateCell(r, 18, peso);
        updateCell(r, 19, val);

        sumHL_Right += hl;
        sumPeso_Right += peso;
        sumVal_Right += val;
        sumPal_Right += palRight;
      }
    } else {
      if (row && row[14] && row[14]![1] != null && row[14]![1] !== '') updateCell(r, 14, null);
      if (row && row[17] && row[17]![1] !== 0) updateCell(r, 17, 0);
      if (row && row[18] && row[18]![1] !== 0) updateCell(r, 18, 0);
      if (row && row[19] && row[19]![1] !== 0) updateCell(r, 19, 0);
    }
  }

  // Atualiza totais na linha 4
  updateCell(4, 6, Math.round(sumHL_Left * 100) / 100);
  updateCell(4, 7, Math.round(sumPeso_Left * 100) / 100);
  updateCell(4, 8, Math.round(sumVal_Left * 100) / 100);
  updateCell(4, 9, Math.round(sumPal_Left * 100) / 100);

  updateCell(4, 17, Math.round(sumHL_Right * 100) / 100);
  updateCell(4, 18, Math.round(sumPeso_Right * 100) / 100);
  updateCell(4, 19, Math.round(sumVal_Right * 100) / 100);
  updateCell(4, 20, Math.round(sumPal_Right * 100) / 100);

  return changed;
}

/**
 * Trata edição genérica em outras abas para auto-preencher descrição a partir do código.
 */
export function handleGenericSheetCodeLookup(sheet: Sheet, r: number, c: number, codeVal: any): Array<[number, number, any]> {
  if (r <= 1 || sheet.name === 'PUXADA') return [];
  const changed: Array<[number, number, any]> = [];

  const updateCell = (targetRow: number, targetCol: number, v: any) => {
    if (setCellValueDirect(sheet, targetRow, targetCol, v)) {
      changed.push([targetRow, targetCol, v]);
    }
  };

  const prod = findProduct(codeVal);

  if (sheet.name === '02.05.02' && c === 4) {
    // Código na col 4 -> Descrição na col 5
    if (prod) {
      updateCell(r, 5, prod.descricao);
      if (prod.unidade) updateCell(r, 6, prod.unidade);
      if (prod.custo) updateCell(r, 25, prod.custo);
    }
  } else if (sheet.name === '02.03.04' && c === 1) {
    // Código na col 1 -> Descrição na col 2
    if (prod) updateCell(r, 2, prod.descricao);
  } else if (sheet.name === 'GRUPO' && c === 4) {
    // Código na col 4 -> Descrição na col 5
    if (prod) updateCell(r, 5, prod.descricao);
  } else if (sheet.name === 'ESTOQUE' && c === 5) {
    // Código na col 5 -> Descrição na col 6
    if (prod) updateCell(r, 6, prod.descricao);
  } else if (sheet.name === 'P.E.' && c === 2) {
    // Código na col 2 -> Descrição na col 3
    if (prod) {
      updateCell(r, 3, prod.descricao);
      if (prod.hl) updateCell(r, 10, prod.hl);
      if (prod.cxPallet) updateCell(r, 12, prod.cxPallet);
    }
  }

  return changed;
}
