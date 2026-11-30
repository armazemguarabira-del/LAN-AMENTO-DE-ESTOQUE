import { useMemo, useState } from 'react';
import { ExportImagesModal } from './ExportImagesModal';
import { GroupOrganizerBar } from './GroupOrganizerBar';
import { formatGroupWhatsAppText, shareOrCopyWhatsAppImages } from '../lib/exportImages';
import { exportExportacaoToPdf } from '../lib/exportPdf';
import { exportExportacaoToMobileHtml } from '../lib/exportMobileHtml';
import { EXPORT_SECTIONS, findExportSection } from '../lib/exportSections';
import { isItemPrincipal, loadFaltaRiscoConfig } from '../lib/faltaRisco';
import type { SpreadsheetController } from '../lib/controller';

interface Props {
  ctrl: SpreadsheetController;
}

const ALL_PRINCIPAL_GRUPOS = ['CERV', 'NAB', 'MATCH', 'AGUA', 'MARKETPLACE'];

export function ExportToolbar({ ctrl }: Props) {
  const [showImages, setShowImages] = useState(false);
  const [showOrganizer, setShowOrganizer] = useState(false);
  const [onlyPrincipais, setOnlyPrincipais] = useState(false);
  const filter = ctrl.exportFilter;
  const items = ctrl.exportItems;
  const baseFiltered = ctrl.getFilteredExportItems();

  const filtered = useMemo(() => {
    if (!onlyPrincipais) return baseFiltered;
    const cfg = loadFaltaRiscoConfig();
    return baseFiltered.filter((it) => isItemPrincipal(String(it.codigo), cfg));
  }, [baseFiltered, onlyPrincipais]);

  // Contagem de itens em cada uma das 32 seções das fotos
  const secoes = useMemo(() => {
    return EXPORT_SECTIONS.map((sec) => ({
      id: sec.id,
      order: sec.order,
      label: sec.label,
      count: items.filter((it) => String(it.codigo).trim() !== '6185' && sec.match(it)).length,
    })).filter((s) => s.count > 0);
  }, [items]);

  // Grupos únicos com contagem
  const grupos = useMemo(() => {
    const map = new Map<string, number>();
    for (const it of items) {
      if (!it.grupo) continue;
      map.set(it.grupo, (map.get(it.grupo) || 0) + 1);
    }
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], 'pt-BR'));
  }, [items]);

  // Embalagens únicas para o grupo selecionado
  const embalagens = useMemo(() => {
    const map = new Map<string, number>();
    for (const it of items) {
      if (filter.grupo && it.grupo.toUpperCase() !== filter.grupo.toUpperCase()) continue;
      if (!it.embalagem) continue;
      map.set(it.embalagem, (map.get(it.embalagem) || 0) + 1);
    }
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], 'pt-BR'));
  }, [items, filter.grupo]);

  // Estatísticas
  const stats = useMemo(() => {
    let ok = 0;
    let risco = 0;
    let falta = 0;
    for (const it of filtered) {
      if (it.status === 'OK') ok++;
      else if (it.status === 'RISCO DE FALTA') risco++;
      else if (it.status === 'FALTA') falta++;
    }
    return { total: filtered.length, ok, risco, falta };
  }, [filtered]);

  const hasFilters = !!(
    onlyPrincipais ||
    filter.secao ||
    filter.grupo ||
    filter.embalagem ||
    filter.status ||
    filter.search
  );

  const buildPdfSourceItems = () => {
    const secDef = filter.secao ? findExportSection(filter.secao) : undefined;
    const cfg = onlyPrincipais ? loadFaltaRiscoConfig() : null;
    return ctrl.exportItems.filter((it) => {
      if (onlyPrincipais && cfg && !isItemPrincipal(String(it.codigo), cfg)) return false;
      if (filter.secao && secDef && !secDef.match(it)) return false;
      if (filter.grupo && it.grupo.toUpperCase() !== filter.grupo.toUpperCase()) return false;
      if (filter.embalagem && it.embalagem.toUpperCase() !== filter.embalagem.toUpperCase()) return false;
      if (filter.search) {
        const q = filter.search.trim().toLowerCase();
        if (!String(it.codigo).toLowerCase().includes(q) && !it.descricao.toLowerCase().includes(q)) {
          return false;
        }
      }
      return true;
    });
  };

  const resolvePdfAllowedGrupos = (explicitGrupo?: string) => {
    if (explicitGrupo) return [explicitGrupo];
    if (onlyPrincipais) return ALL_PRINCIPAL_GRUPOS;
    return undefined;
  };

  const handleWhatsAppCopy = () => {
    const text = formatGroupWhatsAppText('', '', filtered);
    navigator.clipboard
      .writeText(text)
      .then(() => {
        ctrl.setBadge('✔ Relatório copiado com descrições para o WhatsApp!', true);
      })
      .catch(() => {
        const ta = document.createElement('textarea');
        ta.value = text;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
        ctrl.setBadge('✔ Relatório copiado com descrições para o WhatsApp!', true);
      });
  };

  const handleShareImages = async () => {
    const secLabel = filter.secao ? findExportSection(filter.secao)?.label : undefined;
    await shareOrCopyWhatsAppImages({
      items: filtered,
      grupoFilter: filter.grupo,
      embalagemFilter: secLabel || filter.embalagem,
      onOpenModal: () => setShowImages(true),
    });
  };

  return (
    <>
      <div className="export-bar">
        <div className="export-bar-filters">
          <label className="export-field">
            <span className="export-label">PADRÃO:</span>
            <select
              value={filter.secao}
              onChange={(e) => {
                ctrl.setExportFilter({ secao: e.target.value, grupo: '', embalagem: '' });
              }}
              title="Filtrar por uma das 32 organizações das imagens"
            >
              <option value="">TODAS AS SEÇÕES ({secoes.length})</option>
              {secoes.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.order}. {s.label} ({s.count})
                </option>
              ))}
            </select>
          </label>

          <label className="export-field">
            <span className="export-label">GRUPO:</span>
            <select
              value={filter.grupo}
              onChange={(e) => {
                ctrl.setExportFilter({ secao: '', grupo: e.target.value, embalagem: '' });
              }}
            >
              <option value="">TODOS OS GRUPOS ({items.length})</option>
              {grupos.map(([g, count]) => (
                <option key={g} value={g}>
                  {g} ({count})
                </option>
              ))}
            </select>
          </label>

          <label className="export-field">
            <span className="export-label">EMBALAGEM:</span>
            <select
              value={filter.embalagem}
              onChange={(e) => ctrl.setExportFilter({ secao: '', embalagem: e.target.value })}
            >
              <option value="">TODAS AS EMBALAGENS ({embalagens.length})</option>
              {embalagens.map(([emb, count]) => (
                <option key={emb} value={emb}>
                  {emb} ({count})
                </option>
              ))}
            </select>
          </label>

          <label className="export-field">
            <span className="export-label">STATUS:</span>
            <select
              value={filter.status}
              onChange={(e) => ctrl.setExportFilter({ status: e.target.value })}
            >
              <option value="">TODOS OS STATUS</option>
              <option value="OK">🟢 OK</option>
              <option value="RISCO DE FALTA">🟡 RISCO DE FALTA</option>
              <option value="FALTA">🔴 FALTA</option>
            </select>
          </label>

          <button
            type="button"
            className={'btn-export-principais' + (onlyPrincipais ? ' is-active' : '')}
            title="Filtrar exportações e contagens apenas pelos Principais Itens"
            onClick={() => setOnlyPrincipais((v) => !v)}
          >
            ⭐ Principais
          </button>

          <div className="export-field search-field">
            <span className="export-label">BUSCA:</span>
            <input
              type="text"
              placeholder="Código ou descrição..."
              value={filter.search}
              onChange={(e) => ctrl.setExportFilter({ search: e.target.value })}
            />
            {filter.search && (
              <button
                className="clear-search"
                title="Limpar busca"
                onClick={() => ctrl.setExportFilter({ search: '' })}
              >
                ×
              </button>
            )}
          </div>

          {hasFilters && (
            <button
              className="btn-clear-filter"
              title="Limpar todos os filtros"
              onClick={() => {
                setOnlyPrincipais(false);
                ctrl.setExportFilter({ secao: '', grupo: '', embalagem: '', status: '', search: '' });
              }}
            >
              ✕ Limpar
            </button>
          )}
        </div>

        <div className="export-bar-actions">
          <div className="export-stats">
            <span className="stat-pill total">Total: {stats.total}</span>
            <span className="stat-pill ok" title="Estoque seguro">OK: {stats.ok}</span>
            <span className="stat-pill risco" title="Risco de falta">Risco: {stats.risco}</span>
            <span className="stat-pill falta" title="Estoque zerado">Falta: {stats.falta}</span>
          </div>

          <button
            className={'btn-organizer' + (showOrganizer ? ' active' : '')}
            title="Organizar ou mesclar grupos e embalagens arrastando um dentro do outro"
            onClick={() => setShowOrganizer((v) => !v)}
          >
            🔀 Organizar Grupos
          </button>

          <button
            className="btn-export-excel"
            title="Baixar planilha formatada em Excel (.xlsx)"
            onClick={() => ctrl.exportCurrentToExcel()}
          >
            📥 Excel (.xlsx)
          </button>

          <button
            className="btn-export-pdf-ok"
            title="Baixar PDF apenas com produtos que estão OK"
            onClick={() => {
              const secDef = filter.secao ? findExportSection(filter.secao) : undefined;
              const explicitGrupo = secDef?.grupoLabel || filter.grupo;
              exportExportacaoToPdf({
                items: buildPdfSourceItems(),
                title: onlyPrincipais
                  ? 'PRODUTOS OK — PRINCIPAIS ITENS'
                  : 'PRODUTOS COM ESTOQUE OK',
                fileName: explicitGrupo
                  ? `Produtos_OK_${explicitGrupo.replace(/[^a-zA-Z0-9]+/g, '_')}.pdf`
                  : onlyPrincipais
                    ? 'Produtos_OK_Principais.pdf'
                    : 'Produtos_OK.pdf',
                allowedGrupos: resolvePdfAllowedGrupos(explicitGrupo),
                statusFilter: 'OK',
              });
              ctrl.setBadge('✔ PDF de Produtos OK gerado!', true);
            }}
          >
            📄 PDF OK
          </button>

          <button
            className="btn-export-pdf"
            title="Baixar PDF apenas com produtos em FALTA"
            onClick={() => {
              const secDef = filter.secao ? findExportSection(filter.secao) : undefined;
              const explicitGrupo = secDef?.grupoLabel || filter.grupo;
              exportExportacaoToPdf({
                items: buildPdfSourceItems(),
                title: onlyPrincipais
                  ? 'PRODUTOS COM FALTA — PRINCIPAIS ITENS'
                  : 'PRODUTOS COM FALTA',
                fileName: explicitGrupo
                  ? `Produtos_com_Falta_${explicitGrupo.replace(/[^a-zA-Z0-9]+/g, '_')}.pdf`
                  : onlyPrincipais
                    ? 'Produtos_com_Falta_Principais.pdf'
                    : 'Produtos_com_Falta.pdf',
                allowedGrupos: resolvePdfAllowedGrupos(explicitGrupo),
                statusFilter: 'FALTA',
              });
              ctrl.setBadge('✔ PDF de Produtos com Falta gerado!', true);
            }}
          >
            📄 PDF Falta
          </button>

          <button
            className="btn-export-pdf-risco"
            title="Baixar PDF apenas com produtos em RISCO DE FALTA"
            onClick={() => {
              const secDef = filter.secao ? findExportSection(filter.secao) : undefined;
              const explicitGrupo = secDef?.grupoLabel || filter.grupo;
              exportExportacaoToPdf({
                items: buildPdfSourceItems(),
                title: onlyPrincipais
                  ? 'PRODUTOS COM RISCO — PRINCIPAIS ITENS'
                  : 'PRODUTOS COM RISCO DE FALTA',
                fileName: explicitGrupo
                  ? `Produtos_com_Risco_${explicitGrupo.replace(/[^a-zA-Z0-9]+/g, '_')}.pdf`
                  : onlyPrincipais
                    ? 'Produtos_com_Risco_Principais.pdf'
                    : 'Produtos_com_Risco_de_Falta.pdf',
                allowedGrupos: resolvePdfAllowedGrupos(explicitGrupo),
                statusFilter: 'RISCO',
              });
              ctrl.setBadge('✔ PDF de Produtos com Risco de Falta gerado!', true);
            }}
          >
            📄 PDF Risco
          </button>

          <button
            className="btn-export-pdf-all"
            title="Baixar PDF com todos os itens do filtro atual"
            onClick={() => {
              const secDef = filter.secao ? findExportSection(filter.secao) : undefined;
              const secLabel = secDef?.label || '';
              const parts = [
                onlyPrincipais ? 'Principais' : '',
                secLabel,
                filter.grupo,
                filter.embalagem,
                filter.status,
              ].filter((x): x is string => Boolean(x));
              const explicitGrupo = secDef?.grupoLabel || filter.grupo;
              exportExportacaoToPdf({
                items: filtered,
                title: onlyPrincipais ? 'ESTOQUE — PRINCIPAIS ITENS' : 'ESTOQUE — EXPORTAÇÃO',
                subtitle: parts.length ? parts.join(' · ') : 'CERV e NAB',
                fileName: parts.length
                  ? `Estoque_${parts[0].replace(/[^a-zA-Z0-9]+/g, '_')}.pdf`
                  : 'Estoque_Exportacao.pdf',
                allowedGrupos: resolvePdfAllowedGrupos(explicitGrupo),
              });
              ctrl.setBadge('✔ PDF completo gerado!', true);
            }}
          >
            📄 PDF Todos
          </button>

          <button
            className="btn-export-mobile"
            title="Baixar página offline com barra de busca para consultar no celular"
            onClick={() => {
              const secLabel = filter.secao ? findExportSection(filter.secao)?.label : '';
              const parts = [
                onlyPrincipais ? 'Principais' : '',
                secLabel,
                filter.grupo,
                filter.embalagem,
                filter.status,
              ].filter((x): x is string => Boolean(x));
              exportExportacaoToMobileHtml({
                items: filtered,
                title: 'Estoque Exportação — Busca Celular',
                subtitle: parts.length ? parts.join(' · ') : 'Todos os grupos e embalagens',
                fileName: parts.length
                  ? `Busca_Estoque_${parts[0].replace(/[^a-zA-Z0-9]+/g, '_')}.html`
                  : 'Busca_Estoque_Exportacao.html',
              });
              ctrl.setBadge('✔ Arquivo interativo com aba de busca gerado!', true);
            }}
          >
            🔍 Busca Celular
          </button>

          <button
            className="btn-export-excel"
            style={{ backgroundColor: '#25D366', color: '#fff', borderColor: '#25D366' }}
            title="Copiar lista formatada para o WhatsApp (com descrições)"
            onClick={handleWhatsAppCopy}
          >
            💬 Copiar p/ WhatsApp
          </button>

          <button
            className="btn-export-img"
            title="Abrir exportação de imagens em tela cheia por Grupo + Embalagem"
            onClick={handleShareImages}
          >
            📷 Imagens p/ WhatsApp
          </button>

          <button
            className="btn-export-csv"
            title="Baixar dados em CSV"
            onClick={() => ctrl.exportCurrentToCsv()}
          >
            📄 CSV
          </button>

          <button
            className="btn-sync"
            title="Sincronizar estoque atualizado a partir da aba 02.05.02"
            onClick={() => ctrl.syncExportacao(true)}
          >
            🔄 Sincronizar 02.05.02
          </button>

          <button
            className={'btn-mode' + (ctrl.exportTableView ? ' active' : '')}
            title="Alternar entre tabela interativa e grade padrão"
            onClick={() => ctrl.toggleExportTableView()}
          >
            {ctrl.exportTableView ? '📊 Ver Grade' : '📋 Ver Tabela'}
          </button>
        </div>
        {showImages && <ExportImagesModal ctrl={ctrl} items={filtered} onClose={() => setShowImages(false)} />}
      </div>

      {showOrganizer && <GroupOrganizerBar ctrl={ctrl} onClose={() => setShowOrganizer(false)} />}
    </>
  );
}
