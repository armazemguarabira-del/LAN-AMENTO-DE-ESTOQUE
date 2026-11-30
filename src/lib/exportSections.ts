import type { ExportItem } from '../data/exportacaoMasterData';

export interface ExportSectionDef {
  id: string;
  order: number;
  label: string;
  grupoLabel: string;
  embalagemLabel: string;
  match: (item: ExportItem) => boolean;
}

const norm = (s: string | undefined | null) =>
  String(s ?? '')
    .trim()
    .toUpperCase();

/**
 * 32 seções canônicas da aba EXPORTAÇÃO, na mesma ordem exata das fotos de referência.
 */
export const EXPORT_SECTIONS: ExportSectionDef[] = [
  {
    id: 'litrao',
    order: 1,
    label: 'LITRÃO',
    grupoLabel: 'CERV',
    embalagemLabel: 'LITRÃO',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'LITRÃO',
  },
  {
    id: 'inteira',
    order: 2,
    label: 'INTEIRA',
    grupoLabel: 'CERV',
    embalagemLabel: 'INTEIRA',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'INTEIRA',
  },
  {
    id: 'litrinho',
    order: 3,
    label: 'LITRINHO',
    grupoLabel: 'CERV',
    embalagemLabel: 'LITRINHO',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'LITRINHO',
  },
  {
    id: 'long_neck',
    order: 4,
    label: 'LONG NECK',
    grupoLabel: 'CERV',
    embalagemLabel: 'LONG NECK',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'LONG NECK',
  },
  {
    id: 'cerv_lata_269',
    order: 5,
    label: 'LATA 269 ML',
    grupoLabel: 'CERV',
    embalagemLabel: 'LATA 269ML',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'LATA 269ML',
  },
  {
    id: 'cerv_lata_350_355',
    order: 6,
    label: 'LATA 350/355 ML',
    grupoLabel: 'CERV',
    embalagemLabel: 'LATA 350/355ML',
    match: (it) =>
      norm(it.grupo) === 'CERV' &&
      (norm(it.embalagem) === 'LATA 350ML' || norm(it.embalagem) === 'LATA 355ML'),
  },
  {
    id: 'cerv_lata_473',
    order: 7,
    label: 'LATA 473 ML',
    grupoLabel: 'CERV',
    embalagemLabel: 'LATA 473ML',
    match: (it) => norm(it.grupo) === 'CERV' && norm(it.embalagem) === 'LATA 473ML',
  },
  {
    id: 'match',
    order: 8,
    label: 'MATCH',
    grupoLabel: 'MATCH',
    embalagemLabel: 'TODOS',
    match: (it) => norm(it.grupo) === 'MATCH',
  },
  {
    id: 'gatorade',
    order: 9,
    label: 'GATORADE',
    grupoLabel: 'NAB',
    embalagemLabel: 'GATORADE',
    match: (it) => /^GATORADE\b/i.test(norm(it.descricao)),
  },
  {
    id: 'h2oh',
    order: 10,
    label: 'H2OH',
    grupoLabel: 'NAB',
    embalagemLabel: 'H2OH',
    match: (it) => /^H2OH\b/i.test(norm(it.descricao)),
  },
  {
    id: 'red_bull',
    order: 11,
    label: 'RED BULL',
    grupoLabel: 'NAB',
    embalagemLabel: 'RED BULL',
    match: (it) => /^RED BULL\b/i.test(norm(it.descricao)),
  },
  {
    id: 'nab_pet_1_15',
    order: 12,
    label: 'PET 1/1,5 L',
    grupoLabel: 'NAB',
    embalagemLabel: 'PET 1/1,5L',
    match: (it) =>
      norm(it.grupo) === 'NAB' &&
      (norm(it.embalagem) === 'PET 1L' || norm(it.embalagem) === 'PET 1,5L'),
  },
  {
    id: 'nab_pet_2_25',
    order: 13,
    label: 'PET 2/2,5 L',
    grupoLabel: 'NAB',
    embalagemLabel: 'PET 2/2,5L',
    match: (it) =>
      norm(it.grupo) === 'NAB' &&
      (norm(it.embalagem) === 'PET 2L' || norm(it.embalagem) === 'PET 2,5L'),
  },
  {
    id: 'nab_pet_600',
    order: 14,
    label: 'PET 600 ML',
    grupoLabel: 'NAB',
    embalagemLabel: 'PET 600ML',
    match: (it) => norm(it.grupo) === 'NAB' && norm(it.embalagem) === 'PET 600ML',
  },
  {
    id: 'nab_pet_200',
    order: 15,
    label: 'PET 200 ML',
    grupoLabel: 'NAB',
    embalagemLabel: 'PET 200ML',
    match: (it) => norm(it.grupo) === 'NAB' && norm(it.embalagem) === 'PET 200ML',
  },
  {
    id: 'nab_lata_355',
    order: 16,
    label: 'LATA 355 ML',
    grupoLabel: 'NAB',
    embalagemLabel: 'LATA 355ML',
    match: (it) => norm(it.grupo) === 'NAB' && norm(it.embalagem) === 'LATA 355ML',
  },
  {
    id: 'nab_lata_473',
    order: 17,
    label: 'LATA 473 ML',
    grupoLabel: 'NAB',
    embalagemLabel: 'LATA 473ML',
    match: (it) => norm(it.grupo) === 'NAB' && norm(it.embalagem) === 'LATA 473ML',
  },
  {
    id: 'doces',
    order: 18,
    label: 'DOCES',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'DOCES',
    match: (it) => norm(it.grupo) === 'MARKETPLACE' && norm(it.embalagem) === 'DOCES',
  },
  {
    id: 'cachaca',
    order: 19,
    label: 'CACHAÇA',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA CACHAÇA',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'CACHAÇA') &&
      norm(it.embalagem) === 'GFA CACHAÇA',
  },
  {
    id: 'conhaque',
    order: 20,
    label: 'CONHAQUE',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA CONHAQUE',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'CONHAQUE') &&
      norm(it.embalagem) === 'GFA CONHAQUE',
  },
  {
    id: 'espumante',
    order: 21,
    label: 'ESPUMANTE',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA ESPUMANTE',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'ESPUMANTE') &&
      norm(it.embalagem) === 'GFA ESPUMANTE',
  },
  {
    id: 'gin',
    order: 22,
    label: 'GIN',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA GIN',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'GIN') &&
      norm(it.embalagem) === 'GFA GIN',
  },
  {
    id: 'rum',
    order: 23,
    label: 'RUM',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA RUM',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'RUM') &&
      norm(it.embalagem) === 'GFA RUM',
  },
  {
    id: 'vinho',
    order: 24,
    label: 'VINHO',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA VINHO',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'VINHO') &&
      norm(it.embalagem) === 'GFA VINHO',
  },
  {
    id: 'vodka',
    order: 25,
    label: 'VODKA',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA VODKA',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'VODKA') &&
      norm(it.embalagem) === 'GFA VODKA',
  },
  {
    id: 'whisky',
    order: 26,
    label: 'WHISKY',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'GFA WHISKY',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'WHISKY') &&
      norm(it.embalagem) === 'GFA WHISKY',
  },
  {
    id: 'cachaca_lt_350',
    order: 27,
    label: 'CACHAÇA LT 350 ML',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'LATA 350ML',
    match: (it) =>
      (norm(it.grupo) === 'MARKETPLACE' || norm(it.grupo) === 'CACHAÇA') &&
      norm(it.embalagem) === 'LATA 350ML',
  },
  {
    id: 'ype',
    order: 28,
    label: 'YPÊ',
    grupoLabel: 'MARKETPLACE',
    embalagemLabel: 'LIMPEZA',
    match: (it) => norm(it.grupo) === 'MARKETPLACE' && norm(it.embalagem) === 'LIMPEZA',
  },
  {
    id: 'agua_300_500_510',
    order: 29,
    label: 'mineral 300/500/510 ml',
    grupoLabel: 'AGUA',
    embalagemLabel: 'MINERAL 300/500/510ML',
    match: (it) =>
      norm(it.grupo) === 'AGUA' &&
      (norm(it.embalagem) === 'PET 500ML' ||
        norm(it.embalagem) === 'PET 510ML' ||
        norm(it.embalagem) === 'VD 300ML'),
  },
  {
    id: 'agua_15',
    order: 30,
    label: 'MINERAL 1,5 L',
    grupoLabel: 'AGUA',
    embalagemLabel: 'PET 1,5L',
    match: (it) => norm(it.grupo) === 'AGUA' && norm(it.embalagem) === 'PET 1,5L',
  },
  {
    id: 'cervegela',
    order: 31,
    label: 'CERVEGELA',
    grupoLabel: 'CERVEGELA',
    embalagemLabel: 'CERVEGELA',
    match: (it) => norm(it.grupo) === 'CERVEGELA' && norm(it.embalagem) === 'CERVEGELA',
  },
  {
    id: 'hub',
    order: 32,
    label: 'HUB',
    grupoLabel: 'HUB',
    embalagemLabel: 'TODOS',
    match: (it) => norm(it.grupo) === 'HUB',
  },
];

export function findExportSection(sectionId: string): ExportSectionDef | undefined {
  return EXPORT_SECTIONS.find((s) => s.id === sectionId);
}

/** Ordena itens alfabeticamente pela descrição (A-Z), mantendo estabilidade pelo código. */
export function sortByDescricaoAsc(items: ExportItem[]): ExportItem[] {
  return items
    .slice()
    .sort(
      (a, b) =>
        a.descricao.localeCompare(b.descricao, 'pt-BR') ||
        String(a.codigo).localeCompare(String(b.codigo), 'pt-BR'),
    );
}

/**
 * Índice primário (1..32) de um item na tabela plana EXPORTAÇÃO (cada item aparece uma única vez).
 * Itens fora das 32 seções recebem 999 para ficarem organizados no final.
 */
export function getPrimarySectionOrder(item: ExportItem): number {
  for (const sec of EXPORT_SECTIONS) {
    if (sec.match(item)) return sec.order;
  }
  return 999;
}

/** Ordena a lista plana seguindo exatamente a sequência das 32 fotos e A-Z dentro de cada seção. */
export function sortExportItemsByStandardOrder(items: ExportItem[]): ExportItem[] {
  return items.slice().sort((a, b) => {
    const oa = getPrimarySectionOrder(a);
    const ob = getPrimarySectionOrder(b);
    if (oa !== ob) return oa - ob;
    if (oa === 999) {
      const ga = norm(a.grupo).localeCompare(norm(b.grupo), 'pt-BR');
      if (ga !== 0) return ga;
      const ea = norm(a.embalagem).localeCompare(norm(b.embalagem), 'pt-BR');
      if (ea !== 0) return ea;
    }
    return (
      a.descricao.localeCompare(b.descricao, 'pt-BR') ||
      String(a.codigo).localeCompare(String(b.codigo), 'pt-BR')
    );
  });
}

function lerpHex(hexA: string, hexB: string, t: number): string {
  const clamp = Math.max(0, Math.min(1, t));
  const a = parseInt(hexA.slice(1), 16);
  const b = parseInt(hexB.slice(1), 16);
  const r = Math.round(((a >> 16) & 255) + (((b >> 16) & 255) - ((a >> 16) & 255)) * clamp);
  const g = Math.round(((a >> 8) & 255) + (((b >> 8) & 255) - ((a >> 8) & 255)) * clamp);
  const bl = Math.round((a & 255) + ((b & 255) - (a & 255)) * clamp);
  return `#${((1 << 24) + (r << 16) + (g << 8) + bl).toString(16).slice(1)}`;
}

/**
 * Escala de cor idêntica à formatação condicional de D.ESTOQUE do Excel nas 32 fotos:
 * 0 -> coral (#f8696b), 1 -> salmão (#fa9d75), 2..15 -> amarelo (#ffeb84), 60+ -> verde (#63be7b).
 */
export function destoqueBgColor(dEstoque: number): string {
  const d = Math.max(0, Math.round(dEstoque));
  if (d <= 0) return '#f8696b';
  if (d === 1) return '#fa9d75';
  if (d <= 5) return lerpHex('#fcbf7b', '#ffeb84', (d - 2) / 3);
  if (d <= 20) return '#ffeb84';
  if (d <= 60) return lerpHex('#ffeb84', '#63be7b', (d - 20) / 40);
  return '#63be7b';
}
