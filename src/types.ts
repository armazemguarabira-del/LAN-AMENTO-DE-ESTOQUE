export type CellValue = string | number | boolean | null;

/** [coluna, valor, índice do estilo, tipo ('f' fórmula | 'x' vínculo externo), texto extra] */
export type CellTuple = [number, CellValue, number, ('f' | 'x')?, string?];

export type Border = [string, string];

export interface CellStyle {
  bg?: string;
  fc?: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
  st?: boolean;
  fs?: number;
  fn?: string;
  nf?: string;
  h?: string;
  v?: string;
  w?: boolean;
  in?: number;
  rot?: number;
  bt?: Border;
  bb?: Border;
  bl?: Border;
  br?: Border;
}

export interface ColorScale {
  v: [string, number][];
  c: string[];
}

export interface CondFormatRaw {
  t: string;
  op?: string;
  f: string[];
  rg: string[];
  p: number;
  bg?: string;
  fc?: string;
  b?: boolean;
  cs?: ColorScale;
}

export type Range4 = [number, number, number, number];

export interface CondFormat extends CondFormatRaw {
  G: Range4[];
  cache: any;
}

export interface Drawing {
  img?: string;
  f: [number, number, number, number];
  t?: [number, number, number, number];
  ext: [number, number];
  fill?: string;
  ln?: string;
  geom?: string;
  fc?: string;
  sz?: number;
  b?: boolean;
  tx?: string[];
}

export interface MergeInfo {
  c1: number;
  r1: number;
  c2: number;
  r2: number;
}

export interface SheetRaw {
  name: string;
  hidden?: boolean;
  tab?: string;
  cells: Record<string, CellTuple[]>;
  f: Record<string, string>;
  maxr: number;
  maxc: number;
  drh: number;
  dcw: number;
  cw: Record<string, [number, number]>;
  rh: Record<string, [number, number]>;
  mg: string[];
  fz?: string;
  cf: CondFormatRaw[];
  grid?: boolean;
  dr?: Drawing[];
}

export interface Sheet extends Omit<SheetRaw, 'cf'> {
  i: number;
  id?: number;
  R: (CellTuple[] | undefined)[];
  nc: number;
  nr: number;
  X: number[];
  Y: number[];
  M: Map<number, MergeInfo>;
  MC: Set<number>;
  ML: MergeInfo[];
  fr: number;
  fc: number;
  cfr: CondFormat[];
}

export interface WorkbookData {
  sheets: SheetRaw[];
  styles: CellStyle[];
}

export interface TabInfo {
  index: number;
  name: string;
  hidden: boolean;
  color?: string;
}

export interface EditState {
  left: number;
  top: number;
  width: number;
  height: number;
  value: string;
  nonce: number;
  selectAll: boolean;
}

export interface UiState {
  loaded: boolean;
  badge: { text: string; ok: boolean };
  nb: string;
  fx: string;
  st1: string;
  st2: string;
  tabs: TabInfo[];
  showHid: boolean;
  curIndex: number;
  curSheetName?: string;
  edit: EditState | null;
  isExportSheet?: boolean;
  isFaltaRiscoSheet?: boolean;
  exportTableView?: boolean;
  canUndo?: boolean;
  hasUnsaved?: boolean;
  saving?: boolean;
}
