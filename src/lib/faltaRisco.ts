import * as XLSX from 'xlsx';
import type { ExportItem } from '../data/exportacaoMasterData';
import { displayDias } from './exportacaoSheet';
import { EXPORT_SECTIONS, getPrimarySectionOrder, sortExportItemsByStandardOrder } from './exportSections';

export type DailyStatusCode = 'OK' | 'RISCO' | 'FALTA';
export type DailyStatusOverride = 'AUTO' | DailyStatusCode;
export type DailyScopeMode = 'principais' | 'grupos' | 'cervejas';
export type DailyFilterMode = 'ALL' | 'FALTA_RISCO' | 'FALTA' | 'RISCO' | 'OK';

export interface DailyStatusChecks {
  OK: boolean;
  RISCO: boolean;
  FALTA: boolean;
}

export const ALL_STATUS_CHECKS: DailyStatusChecks = { OK: true, RISCO: true, FALTA: true };

export interface WhatsAppFormatOptions {
  useFullDescription?: boolean;
  includeStatusText?: boolean;
}

export interface DailyCuratedEntry {
  codigo: string;
  label: string;
  defaultMaxPdv?: string;
}

export interface DailyCuratedGroup {
  id: string;
  title: string;
  headerText: string;
  items: DailyCuratedEntry[];
}

export interface DailyPrincipalGroup {
  id: string;
  category: 'CERV' | 'MATCH' | 'NAB' | 'AGUA' | 'MARKETPLACE';
  categoryLabel: string;
  grupo: string;
  title: string;
  headerText: string;
  items: DailyCuratedEntry[];
}

export const GROUP_PRIORITY_ORDER = [
  'CERV',
  'NAB',
];

export const DAILY_ALLOWED_GRUPOS = new Set(['CERV', 'NAB']);

/**
 * Grupos e produtos canônicos do relatório "Estoque do dia" (Padrão Cervejas),
 * na ordem exata solicitada pelo usuário.
 */
export const DAILY_CURATED_GROUPS: DailyCuratedGroup[] = [
  {
    id: 'litrao',
    title: 'Litrão',
    headerText: 'Litrão :',
    items: [
      { codigo: '1743', label: 'Antártica Pilsen', defaultMaxPdv: '50' },
      { codigo: '1695', label: 'Brahma', defaultMaxPdv: '10' },
      { codigo: '1388', label: 'Skol', defaultMaxPdv: '20' },
      { codigo: '35331', label: 'Budweiser', defaultMaxPdv: '20' },
      { codigo: '29253', label: 'Original' },
    ],
  },
  {
    id: '600ml',
    title: '600ml',
    headerText: '600ml :',
    items: [
      { codigo: '2538', label: 'Antártica Pilsen', defaultMaxPdv: '20' },
      { codigo: '2006', label: 'Antártica sub zero' },
      { codigo: '982', label: 'Skol' },
      { codigo: '988', label: 'Brahma' },
      { codigo: '2548', label: 'Budweiser' },
      { codigo: '2546', label: 'Original' },
      { codigo: '23186', label: 'Spaten' },
      { codigo: '20530', label: 'Stella artois' },
      { codigo: '33857', label: 'Stella pure Gold' },
      { codigo: '21668', label: 'Spaten OW' },
      { codigo: '20535', label: 'Stella ow' },
    ],
  },
  {
    id: '300ml',
    title: '300ml',
    headerText: '300ml',
    items: [
      { codigo: '13203', label: 'Antártica Pilsen' },
      { codigo: '13201', label: 'Brahma' },
      { codigo: '20217', label: 'Original' },
      { codigo: '13205', label: 'Skol RGB' },
      { codigo: '13196', label: 'Skol ow' },
    ],
  },
  {
    id: 'lata350',
    title: 'Lata 350 ml',
    headerText: 'Lata 350 ml :',
    items: [
      { codigo: '9067', label: 'Antártica Pilsen' },
      { codigo: '2008', label: 'Antártica sub zero' },
      { codigo: '9072', label: 'Bohemia' },
      { codigo: '9069', label: 'Brahma regular' },
      { codigo: '33820', label: 'Brahma multipack' },
      { codigo: '12948', label: 'Brahma zero' },
      { codigo: '20498', label: 'Brahma duplo malte' },
      { codigo: '21020', label: 'Budweiser regular' },
      { codigo: '37450', label: 'Budweiser multipack' },
      { codigo: '22177', label: 'Budweiser zero' },
      { codigo: '20651', label: 'Corona' },
      { codigo: '34263', label: 'Corona cero' },
      { codigo: '4262', label: 'Michelob' },
      { codigo: '19668', label: 'Original regular' },
      { codigo: '33818', label: 'Original multipack' },
      { codigo: '9068', label: 'Skol regular' },
      { codigo: '34608', label: 'Skol Multipack' },
      { codigo: '36028', label: 'Skol zero' },
      { codigo: '21658', label: 'Spaten' },
      { codigo: '19729', label: 'Stella artois' },
      { codigo: '32500', label: 'Stella pure Gold' },
    ],
  },
];

/**
 * Principais itens de giro do estoque (CERV, MATCH, NAB, ÁGUA e principais MARKETPLACE),
 * organizados por embalagem/família na ordem padrão da operação.
 */
export const DAILY_PRINCIPAL_GROUPS: DailyPrincipalGroup[] = [
  {
    id: 'princ_litrao',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: 'Litrão',
    headerText: 'CERVEJA — LITRÃO :',
    items: [
      { codigo: '1743', label: 'Antártica Pilsen 1L', defaultMaxPdv: '50' },
      { codigo: '1695', label: 'Brahma Chopp 1L', defaultMaxPdv: '10' },
      { codigo: '1388', label: 'Skol 1L', defaultMaxPdv: '20' },
      { codigo: '35331', label: 'Budweiser 1L', defaultMaxPdv: '20' },
      { codigo: '29253', label: 'Original 1L' },
    ],
  },
  {
    id: 'princ_600ml',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: '600ml (Inteira)',
    headerText: 'CERVEJA — 600ML (INTEIRA) :',
    items: [
      { codigo: '2538', label: 'Antártica Pilsen 600ml', defaultMaxPdv: '20' },
      { codigo: '988', label: 'Brahma Chopp 600ml' },
      { codigo: '982', label: 'Skol 600ml' },
      { codigo: '2548', label: 'Budweiser 600ml' },
      { codigo: '2546', label: 'Original 600ml' },
      { codigo: '23186', label: 'Spaten 600ml' },
      { codigo: '20530', label: 'Stella Artois 600ml' },
      { codigo: '33857', label: 'Stella Pure Gold 600ml' },
      { codigo: '32785', label: 'Corona Extra OW 600ml' },
      { codigo: '21668', label: 'Spaten OW 600ml' },
      { codigo: '20535', label: 'Stella Artois OW 600ml' },
      { codigo: '38172', label: 'Stella Pure Gold OW 600ml' },
      { codigo: '2006', label: 'Antártica Subzero 600ml' },
    ],
  },
  {
    id: 'princ_300ml',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: '300ml (Litrinho)',
    headerText: 'CERVEJA — 300ML (LITRINHO) :',
    items: [
      { codigo: '13205', label: 'Skol 300ml RGB' },
      { codigo: '13201', label: 'Brahma Chopp 300ml' },
      { codigo: '13203', label: 'Antártica Pilsen 300ml' },
      { codigo: '20217', label: 'Original 300ml' },
    ],
  },
  {
    id: 'princ_longneck',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: 'Long Neck',
    headerText: 'CERVEJA — LONG NECK :',
    items: [
      { codigo: '17808', label: 'Budweiser OW 330ml' },
      { codigo: '29580', label: 'Stella Pure Gold LN 330ml' },
      { codigo: '18836', label: 'Corona Extra LN 330ml' },
      { codigo: '24168', label: 'Michelob Ultra LN 330ml' },
      { codigo: '18807', label: 'Stella Artois LN 330ml' },
      { codigo: '21632', label: 'Spaten LN 355ml' },
      { codigo: '22180', label: 'Budweiser Zero LN 330ml' },
      { codigo: '27866', label: 'Corona Cero LN 330ml' },
      { codigo: '36024', label: 'Skol Zero LN 330ml' },
      { codigo: '18780', label: 'Coronita Extra 210ml' },
    ],
  },
  {
    id: 'princ_lata350',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: 'Lata 350 ml',
    headerText: 'CERVEJA — LATA 350 ML :',
    items: [
      { codigo: '9067', label: 'Antártica Pilsen Lata 350ml' },
      { codigo: '34608', label: 'Skol Multipack Lata 350ml' },
      { codigo: '37450', label: 'Budweiser Multipack Lata 350ml' },
      { codigo: '33820', label: 'Brahma Multipack Lata 350ml' },
      { codigo: '9068', label: 'Skol Regular Lata 350ml' },
      { codigo: '21020', label: 'Budweiser Regular Lata 350ml' },
      { codigo: '9069', label: 'Brahma Regular Lata 350ml' },
      { codigo: '33818', label: 'Original Multipack Lata 350ml' },
      { codigo: '32500', label: 'Stella Pure Gold Lata 350ml' },
      { codigo: '4262', label: 'Michelob Ultra Lata 350ml' },
      { codigo: '19668', label: 'Original Regular Lata 350ml' },
      { codigo: '12948', label: 'Brahma Zero Lata 350ml' },
      { codigo: '22177', label: 'Budweiser Zero Lata 350ml' },
      { codigo: '21658', label: 'Spaten Lata 350ml' },
      { codigo: '20498', label: 'Brahma Duplo Malte Lata 350ml' },
      { codigo: '19729', label: 'Stella Artois Lata 350ml' },
      { codigo: '36028', label: 'Skol Zero Lata 350ml' },
      { codigo: '9072', label: 'Bohemia Lata 350ml' },
      { codigo: '20651', label: 'Corona Extra Lata 350ml' },
      { codigo: '34263', label: 'Corona Cero Lata 350ml' },
      { codigo: '2008', label: 'Antártica Subzero Lata 350ml' },
    ],
  },
  {
    id: 'princ_lata473',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: 'Lata 473 ml',
    headerText: 'CERVEJA — LATA 473 ML :',
    items: [
      { codigo: '20164', label: 'Skol Multipack Lata 473ml' },
      { codigo: '9083', label: 'Skol Lata 473ml' },
      { codigo: '9427', label: 'Antártica Pilsen Lata 473ml' },
      { codigo: '10175', label: 'Antártica Subzero Lata 473ml' },
      { codigo: '36034', label: 'Budweiser Multipack Lata 473ml' },
      { codigo: '9320', label: 'Brahma Chopp Lata 473ml' },
      { codigo: '26462', label: 'Original Lata 473ml' },
      { codigo: '14135', label: 'Budweiser Six-Pack Lata 473ml' },
      { codigo: '35338', label: 'Budweiser Zero Lata 473ml' },
      { codigo: '25837', label: 'Spaten Lata 473ml' },
    ],
  },
  {
    id: 'princ_lata269',
    category: 'CERV',
    categoryLabel: 'Cervejas',
    grupo: 'CERV',
    title: 'Lata 269 ml',
    headerText: 'CERVEJA — LATA 269 ML :',
    items: [
      { codigo: '1745', label: 'Skol Lata 269ml' },
      { codigo: '31064', label: 'Budweiser Lata 269ml' },
      { codigo: '1898', label: 'Brahma Chopp Lata 269ml' },
    ],
  },
  {
    id: 'princ_match',
    category: 'MATCH',
    categoryLabel: 'Match (Beats)',
    grupo: 'MATCH',
    title: 'Match / Beats',
    headerText: 'MATCH (BEATS) :',
    items: [
      { codigo: '13566', label: 'Skol Beats Senses Lata 269ml' },
      { codigo: '33734', label: 'Beats Red Mix Lata 269ml' },
      { codigo: '35617', label: 'Beats Green Mix Lata 269ml' },
      { codigo: '21119', label: 'Skol Beats GT Lata 269ml' },
      { codigo: '33738', label: 'Beats Red Mix Long Neck 269ml' },
      { codigo: '23271', label: 'Skol Beats Senses Long Neck 269ml' },
    ],
  },
  {
    id: 'princ_nab_pet2',
    category: 'NAB',
    categoryLabel: 'NAB',
    grupo: 'NAB',
    title: 'NAB — PET 2L / 2,5L',
    headerText: 'NAB — REFRIGERANTES PET 2L / 2,5L :',
    items: [
      { codigo: '2349', label: 'Guaraná Antarctica PET 2L' },
      { codigo: '503', label: 'Sukita PET 2L' },
      { codigo: '504', label: 'Pepsi Cola PET 2L' },
      { codigo: '2353', label: 'Guaraná Antarctica Diet PET 2L' },
      { codigo: '9276', label: 'Pepsi Zero PET 2L' },
      { codigo: '1166', label: 'Sukita Uva PET 2L' },
      { codigo: '7947', label: 'Guaraná Antarctica PET 2,5L' },
      { codigo: '2350', label: 'Soda Limonada PET 2L' },
      { codigo: '4409', label: 'Pepsi Twist PET 2L' },
      { codigo: '7945', label: 'Pepsi Cola PET 2,5L' },
      { codigo: '2354', label: 'Soda Limonada Diet PET 2L' },
    ],
  },
  {
    id: 'princ_nab_pet1',
    category: 'NAB',
    categoryLabel: 'NAB',
    grupo: 'NAB',
    title: 'NAB — PET 1L / 1,5L',
    headerText: 'NAB — REFRIGERANTES PET 1L / 1,5L :',
    items: [
      { codigo: '19164', label: 'Guaraná Antarctica PET 1L Multipack' },
      { codigo: '2319', label: 'Guaraná Antarctica PET 1L' },
      { codigo: '7325', label: 'Pepsi Cola PET 1L' },
      { codigo: '9795', label: 'Guaraná Antarctica Zero PET 1L' },
      { codigo: '29845', label: 'Pepsi Black PET 1L' },
      { codigo: '2320', label: 'Soda Limonada PET 1L' },
      { codigo: '347', label: 'Sukita PET 1L' },
      { codigo: '13065', label: 'H2OH Limoneto PET 1,5L' },
      { codigo: '8793', label: 'H2OH Limão PET 1,5L' },
    ],
  },
  {
    id: 'princ_nab_pet200_500',
    category: 'NAB',
    categoryLabel: 'NAB',
    grupo: 'NAB',
    title: 'NAB — PET 200ml / 500ml',
    headerText: 'NAB — PET 200ML / 500ML :',
    items: [
      { codigo: '13061', label: 'H2OH Limoneto PET 500ml' },
      { codigo: '18152', label: 'Guaraná Antarctica PET 200ml' },
      { codigo: '18266', label: 'Pepsi Cola PET 200ml' },
      { codigo: '19321', label: 'Guaraná Zero PET 200ml' },
      { codigo: '4293', label: 'Pepsi Black PET 200ml' },
      { codigo: '18268', label: 'Sukita PET 200ml' },
      { codigo: '8791', label: 'H2OH Limão PET 500ml' },
      { codigo: '18267', label: 'Soda Limonada PET 200ml' },
    ],
  },
  {
    id: 'princ_nab_lata',
    category: 'NAB',
    categoryLabel: 'NAB',
    grupo: 'NAB',
    title: 'NAB — Lata 350 / 355ml',
    headerText: 'NAB — LATA 350 / 355 ML :',
    items: [
      { codigo: '34027', label: 'Guaraná Multipack Lata 350ml' },
      { codigo: '9084', label: 'Guaraná Antarctica Lata 350ml' },
      { codigo: '34454', label: 'H2OH Limoneto Lata 350ml' },
      { codigo: '9085', label: 'Guaraná Diet Lata 350ml' },
      { codigo: '9096', label: 'Pepsi Cola Lata 350ml' },
      { codigo: '9087', label: 'Soda Limonada Lata 350ml' },
      { codigo: '34320', label: 'Guaraná Zero Multipack Lata 350ml' },
      { codigo: '9274', label: 'Pepsi Zero Lata 350ml' },
      { codigo: '9091', label: 'Tônica Antarctica Lata 350ml' },
      { codigo: '9088', label: 'Soda Diet Lata 350ml' },
      { codigo: '9089', label: 'Sukita Lata 350ml' },
      { codigo: '9093', label: 'Pepsi Twist Lata 350ml' },
      { codigo: '1164', label: 'Sukita Uva Lata 350ml' },
    ],
  },
  {
    id: 'princ_nab_energ',
    category: 'NAB',
    categoryLabel: 'NAB',
    grupo: 'NAB',
    title: 'Red Bull & Gatorade',
    headerText: 'NAB — RED BULL & GATORADE :',
    items: [
      { codigo: '19229', label: 'Red Bull 250ml Six Pack' },
      { codigo: '19231', label: 'Red Bull Sugar Free 250ml' },
      { codigo: '19227', label: 'Red Bull 355ml' },
      { codigo: '36434', label: 'Red Bull Zero 250ml' },
      { codigo: '24306', label: 'Red Bull Melancia 250ml' },
      { codigo: '19225', label: 'Red Bull 250ml Cx/24' },
      { codigo: '21666', label: 'Red Bull Tropical 250ml' },
      { codigo: '30045', label: 'Red Bull 473ml' },
      { codigo: '34429', label: 'Red Bull Sugar Free Amora 250ml' },
      { codigo: '34770', label: 'Red Bull Sugar Free Pomelo 250ml' },
      { codigo: '32969', label: 'Red Bull Morango e Pêssego 250ml' },
      { codigo: '7983', label: 'Gatorade Morango-Maracujá 500ml' },
      { codigo: '7981', label: 'Gatorade Laranja 500ml' },
      { codigo: '7977', label: 'Gatorade Uva 500ml' },
      { codigo: '32067', label: 'Gatorade Berry Blue 500ml' },
      { codigo: '7982', label: 'Gatorade Limão 500ml' },
      { codigo: '7980', label: 'Gatorade Tangerina 500ml' },
    ],
  },
  {
    id: 'princ_agua',
    category: 'AGUA',
    categoryLabel: 'Água Mineral',
    grupo: 'AGUA',
    title: 'Água Mineral',
    headerText: 'ÁGUA MINERAL :',
    items: [
      { codigo: '34475', label: 'Eleve Água S/Gás PET 510ml' },
      { codigo: '32528', label: 'Petrópolis Água C/Gás PET 500ml' },
      { codigo: '32526', label: 'Petrópolis Água S/Gás PET 500ml' },
      { codigo: '34479', label: 'Eleve Água S/Gás PET 1,5L' },
      { codigo: '34325', label: 'Eleve Água C/Gás PET 510ml' },
      { codigo: '23546', label: 'Indaiá Água C/Gás PET 500ml' },
      { codigo: '24256', label: 'Petrópolis Água S/Gás PET 1,5L' },
      { codigo: '23552', label: 'Indaiá Água S/Gás PET 500ml' },
      { codigo: '4367', label: 'Indaiá Água S/Gás PET 1,5L' },
    ],
  },
  {
    id: 'princ_mkt',
    category: 'MARKETPLACE',
    categoryLabel: 'Marketplace',
    grupo: 'MARKETPLACE',
    title: 'Marketplace (Principais)',
    headerText: 'MARKETPLACE (PRINCIPAIS) :',
    items: [
      { codigo: '21787', label: 'Dreher 900ml' },
      { codigo: '26037', label: 'Montilla Carta Cristal 1L' },
      { codigo: '24409', label: 'Quinta do Morgado Tinto Suave 750ml' },
      { codigo: '21526', label: 'Johnnie Walker Red Label 1L' },
      { codigo: '25160', label: 'Black & White Whisky 1L' },
      { codigo: '21530', label: 'Smirnoff 998ml' },
      { codigo: '32538', label: 'Pérgola Tinto Suave 1L' },
      { codigo: '838', label: 'Chopp Brahma Barril 50L' },
      { codigo: '25151', label: 'Old Parr 1L' },
      { codigo: '22382', label: 'Passport Selection 1L' },
      { codigo: '24161', label: 'São João da Barra 900ml' },
      { codigo: '35134', label: 'Ypê Sabão Barra Neutro 800g' },
      { codigo: '35136', label: 'Ypê Sabão Barra Multi-Ativo 800g' },
    ],
  },
];

export const PRINCIPAL_ITEM_CODES: Set<string> = new Set(
  DAILY_PRINCIPAL_GROUPS.flatMap((g) => g.items.map((i) => i.codigo)),
);

export const PRINCIPAL_CATEGORY_TABS: Array<{ id: string; label: string }> = [
  { id: '', label: 'Todos Principais' },
  { id: 'CERV', label: 'Cervejas' },
  { id: 'MATCH', label: 'Match' },
  { id: 'NAB', label: 'NAB (Refri/Energ.)' },
  { id: 'AGUA', label: 'Água' },
  { id: 'MARKETPLACE', label: 'Marketplace' },
];

export interface FaltaRiscoConfig {
  maxPdvByCode: Record<string, string>;
  statusOverrides: Record<string, DailyStatusOverride>;
  customLabels: Record<string, string>;
  excludedCodes: Record<string, boolean>;
  /** Permite marcar/desmarcar itens extras como principais (true = adicionar, false = remover). */
  principalOverrides?: Record<string, boolean>;
}

const STORAGE_KEY = 'falta_risco_config_v1';

export function loadFaltaRiscoConfig(): FaltaRiscoConfig {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<FaltaRiscoConfig>;
      return {
        maxPdvByCode: parsed.maxPdvByCode && typeof parsed.maxPdvByCode === 'object' ? parsed.maxPdvByCode : {},
        statusOverrides:
          parsed.statusOverrides && typeof parsed.statusOverrides === 'object' ? parsed.statusOverrides : {},
        customLabels: parsed.customLabels && typeof parsed.customLabels === 'object' ? parsed.customLabels : {},
        excludedCodes: parsed.excludedCodes && typeof parsed.excludedCodes === 'object' ? parsed.excludedCodes : {},
        principalOverrides:
          parsed.principalOverrides && typeof parsed.principalOverrides === 'object' ? parsed.principalOverrides : {},
      };
    }
  } catch {}
  return {
    maxPdvByCode: {},
    statusOverrides: {},
    customLabels: {},
    excludedCodes: {},
    principalOverrides: {},
  };
}

export function saveFaltaRiscoConfig(cfg: FaltaRiscoConfig): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(cfg));
  } catch {}
}

export function clearFaltaRiscoConfig(): FaltaRiscoConfig {
  const empty: FaltaRiscoConfig = {
    maxPdvByCode: {},
    statusOverrides: {},
    customLabels: {},
    excludedCodes: {},
    principalOverrides: {},
  };
  saveFaltaRiscoConfig(empty);
  return empty;
}

export function isItemPrincipal(codigo: string, cfg?: FaltaRiscoConfig): boolean {
  const cod = String(codigo).trim();
  if (cfg?.principalOverrides && Object.prototype.hasOwnProperty.call(cfg.principalOverrides, cod)) {
    return !!cfg.principalOverrides[cod];
  }
  return PRINCIPAL_ITEM_CODES.has(cod);
}

export function itemStatusToCode(status: ExportItem['status'] | string): DailyStatusCode {
  const s = String(status || '').trim().toUpperCase();
  if (s === 'FALTA') return 'FALTA';
  if (s.includes('RISCO')) return 'RISCO';
  return 'OK';
}

export function statusEmoji(code: DailyStatusCode): string {
  if (code === 'FALTA') return '❌';
  if (code === 'RISCO') return '⚠️';
  return '✅';
}

export function statusLabelPt(code: DailyStatusCode): string {
  if (code === 'FALTA') return 'Falta';
  if (code === 'RISCO') return 'Risco de falta';
  return 'OK';
}

export interface DailyReportRow {
  grupo: string;
  embalagem: string;
  groupId: string;
  groupTitle: string;
  codigo: string;
  defaultLabel: string;
  label: string;
  descricao: string;
  unidade: string;
  estoque: number;
  vmDiaria: number;
  dEstoque: number;
  autoStatus: DailyStatusCode;
  override: DailyStatusOverride;
  effectiveStatus: DailyStatusCode;
  maxPdvText: string;
  included: boolean;
  foundInSheet: boolean;
}

export interface DailyReportSection {
  id: string;
  grupo: string;
  title: string;
  headerText: string;
  rows: DailyReportRow[];
}

export interface DailyGrupoSummary {
  grupo: string;
  total: number;
  falta: number;
  risco: number;
  ok: number;
}

export interface DailyGrupoBlock {
  grupo: string;
  sections: DailyReportSection[];
  totalCount: number;
  faltaCount: number;
  riscoCount: number;
  okCount: number;
}

function norm(s: string | undefined | null): string {
  return String(s ?? '').trim().toUpperCase();
}

export function sortGroupNames(groups: string[]): string[] {
  return groups.slice().sort((a, b) => {
    const ia = GROUP_PRIORITY_ORDER.indexOf(norm(a));
    const ib = GROUP_PRIORITY_ORDER.indexOf(norm(b));
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.localeCompare(b, 'pt-BR');
  });
}

function buildRowForItem(
  grupo: string,
  embalagem: string,
  groupId: string,
  groupTitle: string,
  codigo: string,
  defaultLabel: string,
  defaultMaxPdv: string | undefined,
  item: ExportItem | undefined,
  cfg: FaltaRiscoConfig,
): DailyReportRow {
  const autoStatus: DailyStatusCode = item ? itemStatusToCode(item.status) : 'FALTA';
  const override: DailyStatusOverride = cfg.statusOverrides[codigo] || 'AUTO';
  const effectiveStatus: DailyStatusCode = override === 'AUTO' ? autoStatus : override;

  const customLabel = cfg.customLabels[codigo];
  const label = customLabel && customLabel.trim() ? customLabel.trim() : defaultLabel;

  const hasExplicitMax = Object.prototype.hasOwnProperty.call(cfg.maxPdvByCode, codigo);
  let maxPdvText = '';
  if (hasExplicitMax) {
    maxPdvText = cfg.maxPdvByCode[codigo] ?? '';
  } else if (defaultMaxPdv && effectiveStatus === 'RISCO') {
    maxPdvText = defaultMaxPdv;
  }

  return {
    grupo,
    embalagem,
    groupId,
    groupTitle,
    codigo,
    defaultLabel,
    label,
    descricao: item?.descricao || defaultLabel.toUpperCase(),
    unidade: item?.unidade || 'cx',
    estoque: item ? item.estoque : 0,
    vmDiaria: item ? item.vmDiaria : 0,
    dEstoque: item ? item.dEstoque : 0,
    autoStatus,
    override,
    effectiveStatus,
    maxPdvText,
    included: !cfg.excludedCodes[codigo],
    foundInSheet: !!item,
  };
}

function matchesFilter(status: DailyStatusCode, filter: DailyFilterMode | DailyStatusChecks): boolean {
  if (typeof filter === 'string') {
    if (filter === 'ALL') return true;
    if (filter === 'FALTA_RISCO') return status === 'FALTA' || status === 'RISCO';
    return status === filter;
  }
  return !!filter[status];
}

function matchesSearch(row: DailyReportRow, search: string): boolean {
  const q = search.trim().toLowerCase();
  if (!q) return true;
  return (
    row.codigo.toLowerCase().includes(q) ||
    row.label.toLowerCase().includes(q) ||
    row.descricao.toLowerCase().includes(q) ||
    row.groupTitle.toLowerCase().includes(q) ||
    row.grupo.toLowerCase().includes(q) ||
    row.embalagem.toLowerCase().includes(q)
  );
}

function getCuratedMap(): Map<string, DailyCuratedEntry> {
  const map = new Map<string, DailyCuratedEntry>();
  for (const grp of DAILY_PRINCIPAL_GROUPS) {
    for (const entry of grp.items) {
      if (!map.has(entry.codigo)) map.set(entry.codigo, entry);
    }
  }
  for (const grp of DAILY_CURATED_GROUPS) {
    for (const entry of grp.items) {
      map.set(entry.codigo, entry);
    }
  }
  return map;
}

/**
 * Constrói as seções dos PRINCIPAIS ITENS (CERV, MATCH, NAB, ÁGUA e principais MARKETPLACE),
 * incluindo itens extras marcados com estrela pelo usuário.
 */
export function buildPrincipalDailySections(
  items: ExportItem[],
  cfg: FaltaRiscoConfig,
  filter: DailyFilterMode | DailyStatusChecks,
  search: string,
  selectedCategory = '',
): DailyReportSection[] {
  const byCode = new Map<string, ExportItem>();
  for (const it of items) {
    const cod = String(it.codigo).trim();
    if (cod && !byCode.has(cod)) {
      byCode.set(cod, it);
    }
  }

  const sections: DailyReportSection[] = [];
  const usedCodes = new Set<string>();

  for (const grp of DAILY_PRINCIPAL_GROUPS) {
    if (selectedCategory && grp.category !== selectedCategory) continue;
    const rows: DailyReportRow[] = [];
    for (const entry of grp.items) {
      if (cfg.principalOverrides && cfg.principalOverrides[entry.codigo] === false) {
        continue;
      }
      usedCodes.add(entry.codigo);
      const sheetItem = byCode.get(entry.codigo);
      const row = buildRowForItem(
        sheetItem?.grupo || grp.grupo,
        sheetItem?.embalagem || grp.title.toUpperCase(),
        grp.id,
        grp.title,
        entry.codigo,
        entry.label,
        entry.defaultMaxPdv,
        sheetItem,
        cfg,
      );
      if (matchesFilter(row.effectiveStatus, filter) && matchesSearch(row, search)) {
        rows.push(row);
      }
    }
    if (rows.length > 0) {
      sections.push({
        id: grp.id,
        grupo: grp.grupo,
        title: grp.title,
        headerText: grp.headerText,
        rows,
      });
    }
  }

  // Itens adicionais marcados manualmente pelo usuário como Principais (★)
  if (cfg.principalOverrides) {
    const extraRows: DailyReportRow[] = [];
    for (const [cod, enabled] of Object.entries(cfg.principalOverrides)) {
      if (!enabled || usedCodes.has(cod)) continue;
      const sheetItem = byCode.get(cod);
      if (!sheetItem) continue;
      const itemGrupo = norm(sheetItem.grupo) || 'OUTROS';
      if (selectedCategory && itemGrupo !== selectedCategory) continue;
      const row = buildRowForItem(
        itemGrupo,
        norm(sheetItem.embalagem) || 'GERAL',
        'princ_extras',
        'Itens Adicionados',
        cod,
        sheetItem.descricao,
        undefined,
        sheetItem,
        cfg,
      );
      if (matchesFilter(row.effectiveStatus, filter) && matchesSearch(row, search)) {
        extraRows.push(row);
      }
    }
    if (extraRows.length > 0) {
      sections.push({
        id: 'princ_extras',
        grupo: extraRows[0].grupo,
        title: 'Outros Principais (Marcados)',
        headerText: 'OUTROS PRINCIPAIS :',
        rows: extraRows,
      });
    }
  }

  return sections;
}

/**
 * Constrói as 4 seções canônicas do relatório "Estoque do dia (Cervejas)".
 */
export function buildCuratedDailySections(
  items: ExportItem[],
  cfg: FaltaRiscoConfig,
  filter: DailyFilterMode | DailyStatusChecks,
  search: string,
  selectedSectionId = '',
): DailyReportSection[] {
  const byCode = new Map<string, ExportItem>();
  for (const it of items) {
    const cod = String(it.codigo).trim();
    if (cod && !byCode.has(cod)) {
      byCode.set(cod, it);
    }
  }

  const sections: DailyReportSection[] = [];
  for (const grp of DAILY_CURATED_GROUPS) {
    if (selectedSectionId && grp.id !== selectedSectionId) continue;
    const rows: DailyReportRow[] = [];
    for (const entry of grp.items) {
      const sheetItem = byCode.get(entry.codigo);
      const row = buildRowForItem(
        sheetItem?.grupo || 'CERV',
        sheetItem?.embalagem || grp.title.toUpperCase(),
        grp.id,
        grp.title,
        entry.codigo,
        entry.label,
        entry.defaultMaxPdv,
        sheetItem,
        cfg,
      );
      if (matchesFilter(row.effectiveStatus, filter) && matchesSearch(row, search)) {
        rows.push(row);
      }
    }
    if (rows.length > 0) {
      sections.push({
        id: grp.id,
        grupo: 'CERV',
        title: grp.title,
        headerText: grp.headerText,
        rows,
      });
    }
  }
  return sections;
}

/**
 * Calcula resumos de todos os grupos (CERV, NAB)
 * com base nos itens reais da aba EXPORTAÇÃO / 02.05.02 POR GRUPO.
 */
export function summarizeGrupos(items: ExportItem[], cfg: FaltaRiscoConfig): DailyGrupoSummary[] {
  const curatedMap = getCuratedMap();
  const map = new Map<string, DailyGrupoSummary>();

  for (const it of items) {
    const cod = String(it.codigo).trim();
    if (!cod || cod === '6185') continue;
    const grupo = norm(it.grupo) || 'OUTROS';
    if (!DAILY_ALLOWED_GRUPOS.has(grupo)) continue;
    if (norm(it.embalagem) === 'GFA 1L') continue;
    let entry = map.get(grupo);
    if (!entry) {
      entry = { grupo, total: 0, falta: 0, risco: 0, ok: 0 };
      map.set(grupo, entry);
    }
    const row = buildRowForItem(
      grupo,
      norm(it.embalagem) || 'GERAL',
      grupo,
      grupo,
      cod,
      curatedMap.get(cod)?.label || it.descricao,
      curatedMap.get(cod)?.defaultMaxPdv,
      it,
      cfg,
    );
    entry.total++;
    if (row.effectiveStatus === 'FALTA') entry.falta++;
    else if (row.effectiveStatus === 'RISCO') entry.risco++;
    else entry.ok++;
  }

  const orderedNames = sortGroupNames(Array.from(map.keys()));
  return orderedNames.map((g) => map.get(g)!);
}

/**
 * Organiza os itens por GRUPO (CERV, NAB)
 * e, dentro de cada grupo, pelas embalagens/seções na ordem padrão.
 */
export function buildDailyReportByGrupo(
  items: ExportItem[],
  cfg: FaltaRiscoConfig,
  filter: DailyFilterMode | DailyStatusChecks,
  search: string,
  selectedGrupo = '',
): DailyGrupoBlock[] {
  const curatedMap = getCuratedMap();
  const ordered = sortExportItemsByStandardOrder(items);

  const byGrupo = new Map<string, ExportItem[]>();
  for (const it of ordered) {
    const cod = String(it.codigo).trim();
    if (!cod || cod === '6185') continue;
    const grupo = norm(it.grupo) || 'OUTROS';
    if (!DAILY_ALLOWED_GRUPOS.has(grupo)) continue;
    if (norm(it.embalagem) === 'GFA 1L') continue;
    if (selectedGrupo && grupo !== norm(selectedGrupo)) continue;
    let list = byGrupo.get(grupo);
    if (!list) {
      list = [];
      byGrupo.set(grupo, list);
    }
    list.push(it);
  }

  const sortedGroupNames = sortGroupNames(Array.from(byGrupo.keys()));
  const blocks: DailyGrupoBlock[] = [];

  for (const grupo of sortedGroupNames) {
    const groupItems = byGrupo.get(grupo) || [];
    const subMap = new Map<string, { order: number; title: string; items: ExportItem[] }>();

    for (const it of groupItems) {
      let matchedSec = undefined;
      for (const sec of EXPORT_SECTIONS) {
        if (sec.match(it)) {
          matchedSec = sec;
          break;
        }
      }
      const emb = norm(it.embalagem) || 'GERAL';
      const subKey = matchedSec ? `sec:${matchedSec.id}` : `emb:${emb}`;
      const subTitle = matchedSec ? matchedSec.label : emb;
      const subOrder = matchedSec ? matchedSec.order : getPrimarySectionOrder(it);

      let sub = subMap.get(subKey);
      if (!sub) {
        sub = { order: subOrder, title: subTitle, items: [] };
        subMap.set(subKey, sub);
      }
      sub.items.push(it);
    }

    const sortedSubs = Array.from(subMap.entries()).sort((a, b) => {
      if (a[1].order !== b[1].order) return a[1].order - b[1].order;
      return a[1].title.localeCompare(b[1].title, 'pt-BR');
    });

    const sections: DailyReportSection[] = [];
    let totalCount = 0;
    let faltaCount = 0;
    let riscoCount = 0;
    let okCount = 0;

    for (const [subKey, sub] of sortedSubs) {
      const rows: DailyReportRow[] = [];
      for (const it of sub.items) {
        const cod = String(it.codigo).trim();
        const curated = curatedMap.get(cod);
        const row = buildRowForItem(
          grupo,
          norm(it.embalagem) || sub.title,
          `${grupo}__${subKey}`,
          sub.title,
          cod,
          curated ? curated.label : it.descricao,
          curated?.defaultMaxPdv,
          it,
          cfg,
        );
        if (matchesFilter(row.effectiveStatus, filter) && matchesSearch(row, search)) {
          rows.push(row);
          totalCount++;
          if (row.effectiveStatus === 'FALTA') faltaCount++;
          else if (row.effectiveStatus === 'RISCO') riscoCount++;
          else okCount++;
        }
      }
      if (rows.length > 0) {
        sections.push({
          id: `${grupo}__${subKey}`,
          grupo,
          title: sub.title,
          headerText: `${sub.title} :`,
          rows,
        });
      }
    }

    if (sections.length > 0) {
      blocks.push({
        grupo,
        sections,
        totalCount,
        faltaCount,
        riscoCount,
        okCount,
      });
    }
  }

  return blocks;
}

function formatWhatsAppRowLine(row: DailyReportRow, opts: WhatsAppFormatOptions): string {
  const icon = statusEmoji(row.effectiveStatus);
  const name = opts.useFullDescription ? row.descricao : row.label;
  if (opts.includeStatusText) {
    return `${name} — ${icon} ${statusLabelPt(row.effectiveStatus)}`;
  }
  return `${name} ${icon}`;
}

export function formatDailyStockWhatsApp(
  sections: DailyReportSection[],
  titlePrefix = '',
  opts: WhatsAppFormatOptions = {},
): string {
  const header = titlePrefix ? `Estoque do dia (${titlePrefix}) :` : 'Estoque do dia :';
  const lines: string[] = [header, ''];

  let totalIncluded = 0;
  for (const sec of sections) {
    const includedRows = sec.rows.filter((r) => r.included);
    if (includedRows.length === 0) continue;

    lines.push(sec.headerText);
    for (const row of includedRows) {
      totalIncluded++;
      lines.push(formatWhatsAppRowLine(row, opts));
      const maxClean = row.maxPdvText.trim();
      if (maxClean && row.effectiveStatus !== 'OK') {
        lines.push(`Máximo: ${maxClean} cxs PDV`);
      }
    }
    lines.push('');
  }

  if (totalIncluded === 0) {
    lines.push('Nenhum item selecionado para o filtro atual.', '');
  }

  lines.push(
    'Legenda  :',
    '',
    '✅ OK (Estoque ok para o dia)',
    '⚠️ Risco de falta',
    '❌ Falta neste padrão',
  );

  return lines.join('\n');
}

export function formatGrupoBlocksWhatsApp(
  blocks: DailyGrupoBlock[],
  opts: WhatsAppFormatOptions = {},
): string {
  if (blocks.length === 1) {
    return formatDailyStockWhatsApp(blocks[0].sections, blocks[0].grupo, opts);
  }

  const lines: string[] = ['Estoque do dia por grupo :', ''];
  let totalIncluded = 0;

  for (const block of blocks) {
    const activeSections = block.sections
      .map((sec) => ({ sec, rows: sec.rows.filter((r) => r.included) }))
      .filter((entry) => entry.rows.length > 0);
    if (activeSections.length === 0) continue;

    lines.push(`*${block.grupo}*`);
    for (const { sec, rows } of activeSections) {
      if (activeSections.length > 1 || norm(sec.title) !== norm(block.grupo)) {
        lines.push(sec.headerText);
      }
      for (const row of rows) {
        totalIncluded++;
        lines.push(formatWhatsAppRowLine(row, opts));
        const maxClean = row.maxPdvText.trim();
        if (maxClean && row.effectiveStatus !== 'OK') {
          lines.push(`Máximo: ${maxClean} cxs PDV`);
        }
      }
      lines.push('');
    }
  }

  if (totalIncluded === 0) {
    lines.push('Nenhum item selecionado para o filtro atual.', '');
  }

  lines.push(
    'Legenda  :',
    '',
    '✅ OK (Estoque ok para o dia)',
    '⚠️ Risco de falta',
    '❌ Falta neste padrão',
  );

  return lines.join('\n');
}

export function exportFaltaRiscoToExcel(sections: DailyReportSection[], fileName = 'Falta_Risco_Por_Grupo.xlsx'): void {
  const rows: (string | number)[][] = [
    [
      'GRUPO',
      'SEÇÃO / EMBALAGEM',
      'CÓDIGO',
      'PRODUTO (RELATÓRIO)',
      'DESCRIÇÃO COMPLETA',
      'UM',
      'ESTOQUE',
      'V.M DIÁRIA',
      'D.ESTOQUE',
      'STATUS',
      'MÁXIMO PDV (CXS)',
    ],
  ];

  for (const sec of sections) {
    for (const r of sec.rows) {
      if (!r.included) continue;
      rows.push([
        r.grupo,
        sec.title,
        /^\d+$/.test(r.codigo) ? Number(r.codigo) : r.codigo,
        r.label,
        r.descricao,
        r.unidade,
        r.estoque,
        r.vmDiaria,
        displayDias(r.dEstoque),
        `${statusEmoji(r.effectiveStatus)} ${statusLabelPt(r.effectiveStatus).toUpperCase()}`,
        r.maxPdvText.trim() ? Number(r.maxPdvText.trim()) || r.maxPdvText.trim() : '',
      ]);
    }
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [
    { wch: 14 },
    { wch: 18 },
    { wch: 10 },
    { wch: 28 },
    { wch: 46 },
    { wch: 6 },
    { wch: 10 },
    { wch: 11 },
    { wch: 11 },
    { wch: 18 },
    { wch: 16 },
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'FALTA_RISCO');
  XLSX.writeFile(wb, fileName);
}
