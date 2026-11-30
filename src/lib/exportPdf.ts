import { jsPDF } from 'jspdf';
import autoTable, { type RowInput } from 'jspdf-autotable';
import type { ExportItem } from '../data/exportacaoMasterData';
import { displayDias } from './exportacaoSheet';
import { destoqueBgColor, EXPORT_SECTIONS, sortExportItemsByStandardOrder } from './exportSections';
import type { DailyReportSection } from './faltaRisco';

type RgbTuple = [number, number, number];

interface TocEntry {
  rowIndex: number;
  kind: 'grupo' | 'sec';
  title: string;
  meta: string;
  grupo?: string;
  pageNumber: number;
}

function fmtItemCount(n: number): string {
  return n === 1 ? '1 item' : `${n} itens`;
}

function hexToRgb(hex: string): RgbTuple {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return [255, 255, 255];
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return [r, g, b];
}

function statusPdfStyle(status: string): { label: string; fill: RgbTuple; text: RgbTuple } {
  const s = String(status || '').trim().toUpperCase();
  if (s === 'FALTA') {
    return { label: 'FALTA', fill: [254, 226, 226], text: [153, 27, 27] };
  }
  if (s.includes('RISCO')) {
    return { label: 'RISCO', fill: [254, 243, 199], text: [146, 64, 14] };
  }
  return { label: 'OK', fill: [220, 252, 231], text: [22, 101, 52] };
}

function drawPdfHeader(
  doc: jsPDF,
  title: string,
  marginX: number,
): number {
  const pageWidth = doc.internal.pageSize.getWidth();
  const contentW = pageWidth - marginX * 2;

  // Faixa de título
  doc.setFillColor(15, 23, 42);
  doc.rect(marginX, 6, contentW, 13, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text(title, marginX + 3, 14);

  const now = new Date();
  const dateStr = now.toLocaleDateString('pt-BR');
  const timeStr = now.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.text(`${dateStr} ${timeStr}`, pageWidth - marginX - 3, 14, { align: 'right' });

  return 22;
}

function buildIndexAndBookmarks(
  doc: jsPDF,
  tocEntries: TocEntry[],
  title: string,
  marginX: number,
): void {
  const validEntries = tocEntries.filter((e) => e.pageNumber > 0);
  if (validEntries.length === 0) return;

  const shouldAddIndexPage = doc.getNumberOfPages() > 1 && validEntries.length > 1;
  if (shouldAddIndexPage) {
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const contentW = pageWidth - marginX * 2;
    const grpRowH = 7.6;
    const secRowH = 6.8;
    const maxY = pageHeight - 13;

    // Agrupa os blocos por GRUPO para tentar manter pequenos grupos inteiros na mesma página
    const firstPageStartY = 22;
    const nextPageStartY = 12;

    interface PlannedRow {
      entry: TocEntry;
      height: number;
      gapBefore: number;
    }

    const planned: PlannedRow[] = validEntries.map((entry, idx) => ({
      entry,
      height: entry.kind === 'grupo' ? grpRowH : secRowH,
      gapBefore: idx > 0 && entry.kind === 'grupo' ? 2.5 : 0,
    }));

    // Pagina as linhas do índice em coluna única larga (ideal para leitura no celular)
    const pages: PlannedRow[][] = [[]];
    let curY = firstPageStartY;

    for (const item of planned) {
      const needed = item.height + item.gapBefore;
      if (curY + needed > maxY && pages[pages.length - 1].length > 0) {
        pages.push([]);
        curY = nextPageStartY;
        item.gapBefore = 0;
      }
      pages[pages.length - 1].push(item);
      curY += item.height + item.gapBefore;
    }

    const numIndexPages = pages.length;
    for (let i = 0; i < numIndexPages; i++) {
      doc.insertPage(1);
    }
    for (const e of validEntries) {
      e.pageNumber += numIndexPages;
    }

    for (let pIdx = 0; pIdx < numIndexPages; pIdx++) {
      doc.setPage(pIdx + 1);
      let y = nextPageStartY;

      if (pIdx === 0) {
        y = drawPdfHeader(doc, title, marginX);
      } else {
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(9.5);
        doc.setTextColor(51, 65, 85);
        doc.text('ÍNDICE POR GRUPO (continuação)', marginX, y - 2);
      }

      const pageItems = pages[pIdx];
      for (const item of pageItems) {
        y += item.gapBefore;
        const e = item.entry;
        const isGrupo = e.kind === 'grupo';

        if (isGrupo) {
          doc.setFillColor(30, 41, 59);
          doc.rect(marginX, y, contentW, item.height, 'F');
          doc.setTextColor(255, 255, 255);
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(10);
          doc.text(e.title, marginX + 3, y + item.height * 0.68);
        } else {
          doc.setFillColor(255, 255, 255);
          doc.setDrawColor(203, 213, 225);
          doc.setLineWidth(0.2);
          doc.rect(marginX, y, contentW, item.height, 'FD');

          doc.setTextColor(15, 23, 42);
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(9.5);
          const cleanTitle = e.title.length > 42 ? e.title.slice(0, 41) + '…' : e.title;
          doc.text(cleanTitle, marginX + 3.5, y + item.height * 0.68);

          if (e.meta) {
            doc.setTextColor(100, 116, 139);
            doc.setFontSize(8.5);
            doc.text(e.meta, marginX + contentW - 3, y + item.height * 0.68, {
              align: 'right',
            });
          }
        }

        doc.link(marginX, y, contentW, item.height, { pageNumber: e.pageNumber });
        y += item.height;
      }
    }
  }

  // Marcadores (Outline / Bookmarks) do PDF
  let currentGroupOutline: ReturnType<typeof doc.outline.add> | null = null;
  for (const entry of validEntries) {
    if (entry.kind === 'grupo') {
      currentGroupOutline = doc.outline.add(null, entry.title, { pageNumber: entry.pageNumber });
    } else {
      doc.outline.add(currentGroupOutline, entry.title, { pageNumber: entry.pageNumber });
    }
  }
}

function addPageNumbers(doc: jsPDF, marginX: number): void {
  const totalPages = doc.getNumberOfPages();
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const nowStr = new Date().toLocaleString('pt-BR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(100, 116, 139);
    doc.text(`Armazém Fácil · ${nowStr}`, marginX, pageHeight - 4.5);
    doc.text(`Pág. ${p} / ${totalPages}`, pageWidth - marginX, pageHeight - 4.5, {
      align: 'right',
    });
  }
}

const DEFAULT_PDF_GRUPOS = new Set(['CERV', 'NAB']);

export function exportFaltaRiscoToPdf(options: {
  sections: DailyReportSection[];
  title?: string;
  subtitle?: string;
  fileName?: string;
  statusFilter?: 'FALTA' | 'RISCO' | 'OK';
  includeAllGroups?: boolean;
  allowedGrupos?: string[];
}): void {
  const {
    sections,
    title = 'ESTOQUE DO DIA — FALTA / RISCO',
    fileName = 'Estoque_do_Dia.pdf',
    statusFilter,
    includeAllGroups = false,
    allowedGrupos,
  } = options;

  const allowedSet =
    allowedGrupos && allowedGrupos.length > 0
      ? new Set(allowedGrupos.map((g) => g.trim().toUpperCase()))
      : includeAllGroups
        ? null
        : DEFAULT_PDF_GRUPOS;

  const body: RowInput[] = [];
  const tocByRow = new Map<number, TocEntry>();
  const tocEntries: TocEntry[] = [];
  let lastGrupo = '';

  for (const sec of sections) {
    const secGrupo = (sec.grupo || '').trim().toUpperCase();
    if (allowedSet && secGrupo && !allowedSet.has(secGrupo)) continue;
    if ((sec.title || '').trim().toUpperCase() === 'GFA 1L') continue;
    const activeRows = sec.rows.filter(
      (r) => r.included && (!statusFilter || r.effectiveStatus === statusFilter),
    );
    if (activeRows.length === 0) continue;

    if (sec.grupo && sec.grupo !== lastGrupo) {
      lastGrupo = sec.grupo;
      const rowIndex = body.length;
      const entry: TocEntry = {
        rowIndex,
        kind: 'grupo',
        title: `GRUPO: ${sec.grupo}`,
        meta: '',
        grupo: sec.grupo,
        pageNumber: 0,
      };
      tocByRow.set(rowIndex, entry);
      tocEntries.push(entry);

      body.push([
        {
          content: `GRUPO: ${sec.grupo}`,
          colSpan: 3,
          styles: {
            fillColor: [30, 41, 59],
            textColor: [255, 255, 255],
            fontStyle: 'bold',
            fontSize: 11,
            cellPadding: { top: 2.5, bottom: 2.5, left: 3, right: 3 },
          },
        },
      ]);
    }

    const secRowIndex = body.length;
    const secEntry: TocEntry = {
      rowIndex: secRowIndex,
      kind: 'sec',
      title: sec.title.toUpperCase(),
      meta: fmtItemCount(activeRows.length),
      grupo: sec.grupo,
      pageNumber: 0,
    };
    tocByRow.set(secRowIndex, secEntry);
    tocEntries.push(secEntry);

    body.push([
      {
        content: `${sec.title.toUpperCase()} (${fmtItemCount(activeRows.length)})`,
        colSpan: 3,
        styles: {
          fillColor: [226, 232, 240],
          textColor: [15, 23, 42],
          fontStyle: 'bold',
          fontSize: 13.5,
          halign: 'center',
          cellPadding: { top: 3, bottom: 3, left: 3, right: 3 },
        },
      },
    ]);

    for (const r of activeRows) {

      const st = statusPdfStyle(r.effectiveStatus);
      const prodText = r.label !== r.descricao ? `${r.label}\n${r.descricao}` : r.label;

      body.push([
        { content: r.codigo, styles: { halign: 'center', fontStyle: 'bold', fontSize: 10 } },
        { content: prodText, styles: { halign: 'left', fontSize: 10.5 } },
        {
          content: st.label,
          styles: {
            halign: 'center',
            fillColor: st.fill,
            textColor: st.text,
            fontStyle: 'bold',
            fontSize: 10.5,
          },
        },
      ]);
    }
  }

  // Formato estreito otimizado para tela de celular (letras ~2.2x maiores sem precisar dar zoom)
  const marginX = 6;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: [135, 220] });
  const startY = drawPdfHeader(doc, title, marginX);

  if (body.length === 0) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(11);
    doc.setTextColor(100, 116, 139);
    doc.text('Nenhum item selecionado para o filtro atual.', marginX, startY + 12);
  } else {
    autoTable(doc, {
      startY,
      margin: { top: 8, right: marginX, bottom: 11, left: marginX },
      head: [['CÓD.', 'PRODUTO', 'STATUS']],
      body,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 10.5,
        cellPadding: 2.2,
        lineColor: [203, 213, 225],
        lineWidth: 0.25,
        textColor: [15, 23, 42],
        valign: 'middle',
      },
      headStyles: {
        fillColor: [15, 23, 42],
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 10.5,
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: 18 },
        1: { cellWidth: 'auto' },
        2: { cellWidth: 23 },
      },
      didDrawCell: (data) => {
        if (data.section === 'body' && data.column.index === 0) {
          const entry = tocByRow.get(data.row.index);
          if (entry && entry.pageNumber === 0) {
            entry.pageNumber = data.pageNumber;
          }
        }
      },
    });
  }

  buildIndexAndBookmarks(doc, tocEntries, title, marginX);
  addPageNumbers(doc, marginX);
  doc.save(fileName);
}

export function exportExportacaoToPdf(options: {
  items: ExportItem[];
  title?: string;
  subtitle?: string;
  fileName?: string;
  allowedGrupos?: string[];
  statusFilter?: 'FALTA' | 'RISCO' | 'OK';
}): void {
  const {
    items,
    title = 'ESTOQUE EXPORTAÇÃO',
    fileName = 'Estoque_Exportacao.pdf',
    allowedGrupos,
    statusFilter,
  } = options;
  const allowedSet = allowedGrupos && allowedGrupos.length > 0
    ? new Set(allowedGrupos.map((g) => g.trim().toUpperCase()))
    : DEFAULT_PDF_GRUPOS;
  const ordered = sortExportItemsByStandardOrder(
    items.filter((it) => String(it.codigo).trim() !== '6185'),
  );

  const grouped = new Map<string, { grupo: string; secLabel: string; items: ExportItem[] }>();
  for (const it of ordered) {
    if (statusFilter) {
      const st = String(it.status || '').trim().toUpperCase();
      if (statusFilter === 'FALTA' && st !== 'FALTA') continue;
      if (statusFilter === 'RISCO' && !st.includes('RISCO')) continue;
      if (statusFilter === 'OK' && st !== 'OK') continue;
    }
    let grupo = it.grupo || 'OUTROS';
    let secLabel = it.embalagem || 'GERAL';
    for (const sec of EXPORT_SECTIONS) {
      if (sec.match(it)) {
        grupo = sec.grupoLabel;
        secLabel = sec.label;
        break;
      }
    }
    const grupoNorm = grupo.trim().toUpperCase();
    if (!allowedSet.has(grupoNorm)) continue;
    if (grupoNorm === 'NAB' && secLabel.trim().toUpperCase() === 'GFA 1L') continue;

    const key = `${grupo}__${secLabel}`;
    let entry = grouped.get(key);
    if (!entry) {
      entry = { grupo, secLabel, items: [] };
      grouped.set(key, entry);
    }
    entry.items.push(it);
  }

  const body: RowInput[] = [];
  const tocByRow = new Map<number, TocEntry>();
  const tocEntries: TocEntry[] = [];
  let lastGrupo = '';

  for (const { grupo, secLabel, items: list } of grouped.values()) {
    if (grupo !== lastGrupo) {
      lastGrupo = grupo;
      const gRowIndex = body.length;
      const gEntry: TocEntry = {
        rowIndex: gRowIndex,
        kind: 'grupo',
        title: `GRUPO: ${grupo}`,
        meta: '',
        grupo,
        pageNumber: 0,
      };
      tocByRow.set(gRowIndex, gEntry);
      tocEntries.push(gEntry);

      body.push([
        {
          content: `GRUPO: ${grupo}`,
          colSpan: 7,
          styles: {
            fillColor: [30, 41, 59],
            textColor: [255, 255, 255],
            fontStyle: 'bold',
            fontSize: 10.5,
            cellPadding: { top: 2.3, bottom: 2.3, left: 3, right: 3 },
          },
        },
      ]);
    }

    const rowIndex = body.length;
    const entry: TocEntry = {
      rowIndex,
      kind: 'sec',
      title: secLabel.toUpperCase(),
      meta: fmtItemCount(list.length),
      grupo,
      pageNumber: 0,
    };
    tocByRow.set(rowIndex, entry);
    tocEntries.push(entry);

    body.push([
      {
        content: `${secLabel.toUpperCase()} (${fmtItemCount(list.length)})`,
        colSpan: 7,
        styles: {
          fillColor: [226, 232, 240],
          textColor: [15, 23, 42],
          fontStyle: 'bold',
          fontSize: 12.5,
          halign: 'center',
          cellPadding: { top: 2.8, bottom: 2.8, left: 3, right: 3 },
        },
      },
    ]);

    for (const it of list) {

      const st = statusPdfStyle(it.status);
      const dBg = hexToRgb(destoqueBgColor(it.dEstoque));

      body.push([
        { content: String(it.codigo), styles: { halign: 'center', fontStyle: 'bold' } },
        { content: it.descricao, styles: { halign: 'left' } },
        { content: it.unidade, styles: { halign: 'center' } },
        {
          content: it.estoque.toLocaleString('pt-BR'),
          styles: {
            halign: 'right',
            fillColor: [255, 217, 102],
            textColor: [0, 0, 0],
            fontStyle: 'bold',
          },
        },
        { content: it.vmDiaria.toLocaleString('pt-BR'), styles: { halign: 'right' } },
        {
          content: String(displayDias(it.dEstoque)),
          styles: { halign: 'center', fillColor: dBg, textColor: [0, 0, 0], fontStyle: 'bold' },
        },
        {
          content: st.label,
          styles: { halign: 'center', fillColor: st.fill, textColor: st.text, fontStyle: 'bold' },
        },
      ]);
    }
  }

  // Formato A5 vertical com fonte maior para leitura confortável no celular
  const marginX = 6;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a5' });
  const startY = drawPdfHeader(doc, title, marginX);

  if (body.length === 0) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(10.5);
    doc.setTextColor(100, 116, 139);
    doc.text('Nenhum item encontrado para o filtro atual.', marginX, startY + 12);
  } else {
    autoTable(doc, {
      startY,
      margin: { top: 8, right: marginX, bottom: 11, left: marginX },
      head: [['CÓD.', 'DESCRIÇÃO', 'UM', 'EST.', 'V.M', 'DIAS', 'STATUS']],
      body,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 9.2,
        cellPadding: 1.8,
        lineColor: [203, 213, 225],
        lineWidth: 0.25,
        textColor: [15, 23, 42],
        valign: 'middle',
      },
      headStyles: {
        fillColor: [15, 23, 42],
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 9.2,
        halign: 'center',
      },
      columnStyles: {
        0: { cellWidth: 16 },
        1: { cellWidth: 'auto' },
        2: { cellWidth: 9.5 },
        3: { cellWidth: 16 },
        4: { cellWidth: 13.5 },
        5: { cellWidth: 12.5 },
        6: { cellWidth: 18 },
      },
      didParseCell: (data) => {
        if (data.section === 'head' && data.column.index === 4) {
          data.cell.styles.fillColor = [220, 38, 38];
        }
      },
      didDrawCell: (data) => {
        if (data.section === 'body' && data.column.index === 0) {
          const entry = tocByRow.get(data.row.index);
          if (entry && entry.pageNumber === 0) {
            entry.pageNumber = data.pageNumber;
          }
        }
      },
    });
  }

  buildIndexAndBookmarks(doc, tocEntries, title, marginX);
  addPageNumbers(doc, marginX);
  doc.save(fileName);
}
