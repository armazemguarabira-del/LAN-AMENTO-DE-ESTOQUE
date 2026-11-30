import type { ExportItem } from '../data/exportacaoMasterData';
import { displayDias } from './exportacaoSheet';
import { EXPORT_SECTIONS, destoqueBgColor, sortByDescricaoAsc } from './exportSections';

export interface GroupImage {
  key: string;
  order: number;
  isPreset: boolean;
  grupo: string;
  embalagem: string;
  legenda: string;
  count: number;
  items: ExportItem[];
  blob: Blob;
  url: string;
  fileName: string;
  /** largura em pixels CSS (a imagem real tem o dobro, para ficar nítida) */
  width: number;
}

export interface GroupedImageBucket {
  key: string;
  order: number;
  isPreset: boolean;
  grupo: string;
  embalagem: string;
  legenda: string;
  items: ExportItem[];
}

const FONT = 'Calibri, Carlito, "Segoe UI", Arial, sans-serif';
const SCALE = 2;
const HEAD_H = 30;
const ROW_H = 24;

const HEADERS = ['GRUPO', 'EMBALAGEM', 'TIPO', 'CODIGO', 'DISCRIÇÃO', 'UM', 'ESTOQUE', 'V.M DIÁRIA', 'D.ESTOQUE', 'STATUS'];

function statusColors(status: string) {
  if (status === 'FALTA') return { sBg: '#ffc7ce', sFg: '#9c0006' };
  if (status === 'RISCO DE FALTA') return { sBg: '#ffeb9c', sFg: '#9c6500' };
  return { sBg: '#c6efce', sFg: '#006100' };
}

const num = (n: number) => n.toLocaleString('pt-BR');

/** Remove números entre parênteses, ex: "LITRÃO (8)" vira "LITRÃO". */
export function cleanLabel(raw?: string): string {
  if (!raw) return '';
  return raw.replace(/\s*\(\d+\)\s*$/, '').trim();
}

/**
 * 1) Legenda automática:
 * - Filtro EMBALAGEM limpo (ex: "LITRÃO").
 * - Se estiver em "TODAS" ou vazio, usa o nome do GRUPO.
 * - Se os dois estiverem em "TODOS"/"TODAS" ou vazios, usa "ESTOQUE".
 */
export function getFilterLegenda(grupoFilter?: string, embalagemFilter?: string): string {
  const emb = cleanLabel(embalagemFilter);
  const grp = cleanLabel(grupoFilter);

  const isAllEmb = !emb || /^todas?/i.test(emb);
  const isAllGrp = !grp || /^todos?/i.test(grp);

  if (!isAllEmb) return emb;
  if (!isAllGrp) return grp;
  return 'ESTOQUE';
}

/**
 * Agrupa os itens exatamente nas 32 seções das fotos de referência (em ordem 1 → 32),
 * ordenando os produtos alfabeticamente por DISCRIÇÃO dentro de cada seção.
 * Se nenhum item casar com as 32 seções (ex.: filtro exclusivo de item avulso/customizado),
 * faz fallback agrupando por GRUPO + EMBALAGEM.
 */
export function groupItems(items: ExportItem[]): GroupedImageBucket[] {
  const valid = items.filter((it) => String(it.codigo).trim() !== '6185');
  const buckets: GroupedImageBucket[] = [];

  for (const sec of EXPORT_SECTIONS) {
    const matched = sortByDescricaoAsc(valid.filter((it) => sec.match(it)));
    if (matched.length > 0) {
      buckets.push({
        key: sec.id,
        order: sec.order,
        isPreset: true,
        grupo: sec.grupoLabel,
        embalagem: sec.embalagemLabel,
        legenda: sec.label,
        items: matched,
      });
    }
  }

  if (buckets.length > 0) {
    return buckets;
  }

  // Fallback para filtros avulsos/customizados fora das 32 seções padrão
  const map = new Map<string, GroupedImageBucket>();
  let order = 100;
  for (const it of sortByDescricaoAsc(valid)) {
    const key = `${it.grupo}||${it.embalagem}`;
    let g = map.get(key);
    if (!g) {
      g = {
        key,
        order: order++,
        isPreset: false,
        grupo: it.grupo,
        embalagem: it.embalagem,
        legenda: cleanLabel(it.embalagem) || cleanLabel(it.grupo) || 'ESTOQUE',
        items: [],
      };
      map.set(key, g);
    }
    g.items.push(it);
  }
  return Array.from(map.values());
}

/**
 * Desenha a tabela PNG fiel ao Excel das 32 fotos de referência:
 * - Cabeçalho preto (#000000) com texto branco centralizado e V.M DIÁRIA em vermelho sólido (#ff0000)
 * - GRUPO, EMBALAGEM, TIPO em negrito e centralizados
 * - CODIGO, DISCRIÇÃO, UM, V.M DIÁRIA centralizados
 * - ESTOQUE dourado (#ffd966) centralizado
 * - D.ESTOQUE em escala de cor condicional do Excel (#f8696b -> #ffeb84 -> #63be7b) centralizado
 * - STATUS em vermelho claro / amarelo claro / verde claro em negrito e centralizado
 */
function drawTable(items: ExportItem[]): HTMLCanvasElement {
  const probe = document.createElement('canvas').getContext('2d')!;
  probe.font = `12px ${FONT}`;

  let grupoW = 92;
  let embW = 112;
  let descW = 360;
  let statusW = 118;

  for (const it of items) {
    probe.font = `bold 12px ${FONT}`;
    grupoW = Math.max(grupoW, probe.measureText(it.grupo).width + 20);
    embW = Math.max(embW, probe.measureText(it.embalagem).width + 20);
    statusW = Math.max(statusW, probe.measureText(it.status).width + 20);
    probe.font = `12px ${FONT}`;
    descW = Math.max(descW, probe.measureText(it.descricao).width + 28);
  }

  const widths = [
    Math.ceil(grupoW), // GRUPO
    Math.ceil(embW),   // EMBALAGEM
    58,                // TIPO
    76,                // CODIGO
    Math.ceil(descW),  // DISCRIÇÃO
    48,                // UM
    84,                // ESTOQUE
    92,                // V.M DIÁRIA
    88,                // D.ESTOQUE
    Math.ceil(statusW),// STATUS
  ];
  const W = widths.reduce((a, b) => a + b, 0);
  const H = HEAD_H + ROW_H * items.length;

  const canvas = document.createElement('canvas');
  canvas.width = W * SCALE;
  canvas.height = H * SCALE;
  const ctx = canvas.getContext('2d')!;
  ctx.scale(SCALE, SCALE);
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, W, H);
  ctx.textBaseline = 'middle';

  const xs: number[] = [];
  widths.reduce((acc, w, i) => ((xs[i] = acc), acc + w), 0);

  const cell = (
    i: number,
    y: number,
    h: number,
    text: string,
    o: { bg?: string; fg?: string; bold?: boolean; fontSize?: number; rowBorder?: boolean },
  ) => {
    const x = xs[i];
    const w = widths[i];
    if (o.bg) {
      ctx.fillStyle = o.bg;
      ctx.fillRect(x, y, w, h);
    }

    // Borda horizontal suave de linha (como no Excel)
    if (o.rowBorder !== false) {
      ctx.strokeStyle = '#d4d4d8';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(x, y + h - 0.5);
      ctx.lineTo(x + w, y + h - 0.5);
      ctx.stroke();
    }

    // Borda vertical preta nítida entre colunas (fiel às 32 fotos)
    ctx.strokeStyle = '#111827';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(x + 0.5, y);
    ctx.lineTo(x + 0.5, y + h);
    ctx.moveTo(x + w - 0.5, y);
    ctx.lineTo(x + w - 0.5, y + h);
    ctx.stroke();

    ctx.fillStyle = o.fg ?? '#000000';
    ctx.font = `${o.bold ? 'bold ' : ''}${o.fontSize ?? 12}px ${FONT}`;
    ctx.textAlign = 'center';
    ctx.fillText(text, x + w / 2, y + h / 2 + 0.5, w - 10);
  };

  // Cabeçalho
  HEADERS.forEach((h, i) =>
    cell(i, 0, HEAD_H, h, {
      bg: i === 7 ? '#ff0000' : '#000000',
      fg: '#ffffff',
      bold: true,
      fontSize: 12,
      rowBorder: false,
    }),
  );

  // Borda superior/inferior do cabeçalho
  ctx.strokeStyle = '#000000';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(0, 0.5);
  ctx.lineTo(W, 0.5);
  ctx.moveTo(0, HEAD_H - 0.5);
  ctx.lineTo(W, HEAD_H - 0.5);
  ctx.stroke();

  // Linhas de produtos
  items.forEach((it, r) => {
    const y = HEAD_H + r * ROW_H;
    const sc = statusColors(it.status);
    const dBg = destoqueBgColor(it.dEstoque);

    cell(0, y, ROW_H, it.grupo, { bold: true });
    cell(1, y, ROW_H, it.embalagem, { bold: true });
    cell(2, y, ROW_H, it.tipo, { bold: true });
    cell(3, y, ROW_H, String(it.codigo), {});
    cell(4, y, ROW_H, it.descricao, {});
    cell(5, y, ROW_H, it.unidade, {});
    cell(6, y, ROW_H, num(it.estoque), { bg: '#ffd966' });
    cell(7, y, ROW_H, num(it.vmDiaria), {});
    cell(8, y, ROW_H, num(displayDias(it.dEstoque)), { bg: dBg, fg: '#000000' });
    cell(9, y, ROW_H, it.status, { bg: sc.sBg, fg: sc.sFg, bold: true });
  });

  // Borda externa inferior nítida
  ctx.strokeStyle = '#111827';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(0, H - 0.5);
  ctx.lineTo(W, H - 0.5);
  ctx.stroke();

  return canvas;
}

const toBlob = (c: HTMLCanvasElement) =>
  new Promise<Blob>((res, rej) => c.toBlob((b) => (b ? res(b) : rej(new Error('Falha ao gerar imagem'))), 'image/png'));

const slug = (s: string) =>
  s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_|_$/g, '');

/** Gera uma imagem PNG para cada uma das 32 seções (ou grupos filtrados), no estilo exato das fotos. */
export async function generateGroupImages(
  items: ExportItem[],
  forcedLegenda?: string,
): Promise<GroupImage[]> {
  try {
    await document.fonts?.load(`12px ${FONT}`);
  } catch {
    /* ignora */
  }
  const groups = groupItems(items);
  const out: GroupImage[] = [];

  for (const g of groups) {
    const legenda = g.isPreset
      ? g.legenda
      : forcedLegenda || cleanLabel(g.embalagem) || cleanLabel(g.grupo) || 'ESTOQUE';
    const canvas = drawTable(g.items);
    const blob = await toBlob(canvas);
    const prefix = g.isPreset ? `${String(g.order).padStart(2, '0')}_` : '';
    out.push({
      key: g.key,
      order: g.order,
      isPreset: g.isPreset,
      grupo: g.grupo,
      embalagem: g.embalagem,
      legenda,
      count: g.items.length,
      items: g.items,
      blob,
      url: URL.createObjectURL(blob),
      width: canvas.width / SCALE,
      fileName: `${prefix}${slug(legenda || `${g.grupo}_${g.embalagem}`)}.png`,
    });
  }
  return out;
}

export function downloadImage(img: GroupImage): void {
  const a = document.createElement('a');
  a.href = img.url;
  a.download = img.fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
}

export function formatGroupWhatsAppText(
  _grupo?: string,
  _embalagem?: string,
  items: ExportItem[] = [],
): string {
  const lines: string[] = [];
  const valid = items
    .filter((it) => String(it.codigo).trim() !== '6185')
    .slice()
    .sort((a, b) => a.descricao.localeCompare(b.descricao, 'pt-BR') || String(a.codigo).localeCompare(String(b.codigo), 'pt-BR'));
  valid.forEach((it) => {
    const icon = it.status === 'FALTA' ? '❌' : it.status.includes('RISCO') ? '⚠️' : '✅';
    lines.push(`* [${it.codigo}] ${it.descricao} ${icon}`);
    lines.push(
      `  Estoque: ${it.estoque.toLocaleString('pt-BR')} ${it.unidade} | V.M: ${it.vmDiaria.toLocaleString('pt-BR')} | Dias: ${Number(it.dEstoque).toFixed(1)} | Status: ${icon} ${it.status}`,
    );
  });
  if (valid.length > 0) {
    lines.push('', 'Legenda :', '✅ Estoque ok para o dia', '⚠️ Risco de falta', '❌ Falta neste padrão');
  }
  return lines.join('\n');
}

function resolveGroupItems(img: GroupImage, items: ExportItem[]): ExportItem[] {
  if (img.items && img.items.length > 0) return img.items;
  return items.filter((it) => it.grupo === img.grupo && it.embalagem === img.embalagem);
}

/** Copia para a área de transferência (imagem + texto/descrições para colar direto no WhatsApp Web). Retorna false se o navegador não permitir. */
export async function copyImage(img: GroupImage, items: ExportItem[]): Promise<boolean> {
  try {
    if (!navigator.clipboard || typeof ClipboardItem === 'undefined') return false;
    const grpItems = resolveGroupItems(img, items);
    const text = formatGroupWhatsAppText(img.grupo, img.embalagem, grpItems);
    const clipboardItem = new ClipboardItem({
      'image/png': img.blob,
      'text/plain': new Blob([text], { type: 'text/plain' }),
    });
    await navigator.clipboard.write([clipboardItem]);
    return true;
  } catch {
    return false;
  }
}

export type ShareResult = 'ok' | 'cancelled' | 'unsupported' | 'error';

/** Converte as imagens em File (necessário para a Web Share API). */
export function imagesToFiles(imgs: GroupImage[]): File[] {
  return imgs.map((i) => new File([i.blob], i.fileName, { type: 'image/png' }));
}

/** Descobre quantos arquivos o navegador aceita por compartilhamento (0 = não suporta). */
export function findShareBatchSize(files: File[]): number {
  if (typeof navigator === 'undefined' || !navigator.share || !navigator.canShare) return 0;
  const candidates = [30, 20, 15, 10, 8, 6, 5, 4, 3, 2, 1];
  for (const n of candidates) {
    const size = Math.min(n, files.length);
    try {
      if (navigator.canShare({ files: files.slice(0, size) })) return size;
    } catch { /* tenta menor */ }
  }
  return 0;
}

/** Copia exclusivamente a imagem para o clipboard (para que o WhatsApp cole como imagem sem conflito). */
export async function copyPureImage(img: GroupImage): Promise<boolean> {
  try {
    if (!navigator.clipboard || typeof ClipboardItem === 'undefined') return false;
    const clipboardItem = new ClipboardItem({
      'image/png': img.blob,
    });
    await navigator.clipboard.write([clipboardItem]);
    return true;
  } catch {
    return false;
  }
}

/** Copia exclusivamente o texto da legenda para o clipboard. */
export async function copyPureText(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard) {
      await navigator.clipboard.writeText(text);
      return true;
    }
    const ta = document.createElement('textarea');
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    document.body.removeChild(ta);
    return true;
  } catch {
    return false;
  }
}

/**
 * Compartilha um grupo individual via Web Share API com FOTO e LEGENDA/TEXTO juntos.
 */
export async function shareSingleGroup(img: GroupImage, items: ExportItem[]): Promise<ShareResult> {
  const grpItems = resolveGroupItems(img, items);
  const text = img.legenda || formatGroupWhatsAppText(img.grupo, img.embalagem, grpItems);
  const file = new File([img.blob], img.fileName, { type: 'image/png' });

  if (typeof navigator !== 'undefined' && navigator.share && navigator.canShare) {
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: img.legenda,
          text,
          files: [file],
        });
        return 'ok';
      }
    } catch (e) {
      const name = (e as DOMException)?.name;
      if (name === 'AbortError') return 'cancelled';
      return 'error';
    }
  }
  return 'unsupported';
}

/**
 * Abre o WhatsApp Web com a legenda preenchida e copia a imagem para a área de transferência.
 */
export async function openWhatsAppWithGroup(img: GroupImage, items: ExportItem[]): Promise<void> {
  const grpItems = resolveGroupItems(img, items);
  const text = img.legenda || formatGroupWhatsAppText(img.grupo, img.embalagem, grpItems);
  await copyPureImage(img);
  const url = `https://web.whatsapp.com/send?text=${encodeURIComponent(text)}`;
  window.open(url, '_blank');
}

/** Abre a folha de compartilhamento do celular (escolha WhatsApp > grupo ou pessoa). */
export async function shareFiles(files: File[]): Promise<ShareResult> {
  try {
    await navigator.share({ files });
    return 'ok';
  } catch (e) {
    const name = (e as DOMException)?.name;
    if (name === 'AbortError') return 'cancelled';
    if (name === 'NotAllowedError' || name === 'TypeError') return 'unsupported';
    return 'error';
  }
}

export function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

export function chunk<T>(arr: T[], size: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < arr.length; i += size) out.push(arr.slice(i, i + size));
  return out;
}

export async function shareOrCopyWhatsAppImages(options: {
  items: ExportItem[];
  grupoFilter?: string;
  embalagemFilter?: string;
  onOpenModal?: () => void;
}): Promise<void> {
  const { items, grupoFilter, embalagemFilter, onOpenModal } = options;

  if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
    alert('O compartilhamento para o WhatsApp requer execução em HTTPS ou localhost. Abra o app pelo navegador web.');
    return;
  }

  if (!items || items.length === 0) {
    alert('Nenhum produto nos filtros atuais.');
    return;
  }

  const legenda = getFilterLegenda(grupoFilter, embalagemFilter);

  try {
    const groups = groupItems(items);
    const groupImages = await generateGroupImages(items, groups.length === 1 ? legenda : undefined);

    if (!groupImages || groupImages.length === 0) {
      alert('Nenhuma imagem pôde ser gerada.');
      return;
    }

    const files = imagesToFiles(groupImages);

    if (typeof navigator !== 'undefined' && navigator.share && navigator.canShare) {
      try {
        if (files.length === 1 && navigator.canShare({ files: [files[0]] })) {
          await navigator.share({
            files: [files[0]],
            text: groupImages[0].legenda,
          });
          return;
        } else if (files.length > 1 && navigator.canShare({ files })) {
          await navigator.share({
            files,
            text: legenda,
          });
          return;
        }
      } catch (e: unknown) {
        if ((e as { name?: string })?.name === 'AbortError') return;
      }
    }

    if (groupImages.length === 1) {
      const single = groupImages[0];
      try {
        if (typeof navigator !== 'undefined' && navigator.clipboard && typeof ClipboardItem !== 'undefined') {
          const item = new ClipboardItem({ 'image/png': single.blob });
          await navigator.clipboard.write([item]);
          alert('Imagem copiada! Cole no grupo (Ctrl+V)');
          return;
        }
      } catch {
        // ignora e faz download
      }

      downloadBlob(single.blob, single.fileName);
      return;
    }

    if (onOpenModal) {
      onOpenModal();
    } else {
      downloadImage(groupImages[0]);
    }
  } catch (err: unknown) {
    const e = err as { name?: string; message?: string };
    if (e?.name === 'AbortError') return;
    alert(`Erro ao compartilhar imagem: ${e?.message || 'Tente novamente'}`);
  }
}
