import { useEffect, useMemo, useState } from 'react';
import type { SpreadsheetController } from '../lib/controller';
import type { UiState } from '../types';
import { displayDias } from '../lib/exportacaoSheet';
import { destoqueBgColor } from '../lib/exportSections';
import { exportFaltaRiscoToPdf } from '../lib/exportPdf';
import { exportFaltaRiscoToMobileHtml } from '../lib/exportMobileHtml';
import {
  ALL_STATUS_CHECKS,
  DAILY_CURATED_GROUPS,
  DAILY_PRINCIPAL_GROUPS,
  PRINCIPAL_CATEGORY_TABS,
  buildCuratedDailySections,
  buildDailyReportByGrupo,
  buildPrincipalDailySections,
  clearFaltaRiscoConfig,
  exportFaltaRiscoToExcel,
  formatDailyStockWhatsApp,
  formatGrupoBlocksWhatsApp,
  isItemPrincipal,
  loadFaltaRiscoConfig,
  saveFaltaRiscoConfig,
  statusEmoji,
  statusLabelPt,
  summarizeGrupos,
  type DailyGrupoBlock,
  type DailyReportRow,
  type DailyReportSection,
  type DailyScopeMode,
  type DailyStatusChecks,
  type DailyStatusCode,
  type DailyStatusOverride,
  type FaltaRiscoConfig,
  type WhatsAppFormatOptions,
} from '../lib/faltaRisco';

interface Props {
  ctrl: SpreadsheetController;
  ui: UiState;
}

export function FaltaRiscoView({ ctrl, ui }: Props) {
  const [scope, setScope] = useState<DailyScopeMode>('principais');
  const [statusChecks, setStatusChecks] = useState<DailyStatusChecks>({
    OK: true,
    RISCO: true,
    FALTA: true,
  });
  const [selectedPrincipalCat, setSelectedPrincipalCat] = useState<string>('');
  const [selectedGrupo, setSelectedGrupo] = useState<string>('');
  const [selectedCuratedSec, setSelectedCuratedSec] = useState<string>('');
  const [search, setSearch] = useState('');
  const [useFullDesc, setUseFullDesc] = useState(true);
  const [includeStatusText, setIncludeStatusText] = useState(true);
  const [config, setConfig] = useState<FaltaRiscoConfig>(() => loadFaltaRiscoConfig());
  const [editingLabelCode, setEditingLabelCode] = useState<string | null>(null);
  const [labelDraft, setLabelDraft] = useState('');
  const [editingVmCode, setEditingVmCode] = useState<string | null>(null);
  const [vmDraft, setVmDraft] = useState('');
  const [copyFeedback, setCopyFeedback] = useState<string | null>(null);
  const [confirmReset, setConfirmReset] = useState(false);

  useEffect(() => {
    saveFaltaRiscoConfig(config);
  }, [config]);

  const whatsAppOpts = useMemo<WhatsAppFormatOptions>(
    () => ({ useFullDescription: useFullDesc, includeStatusText }),
    [useFullDesc, includeStatusText],
  );

  const grupoSummaries = useMemo(
    () => summarizeGrupos(ctrl.exportItems, config),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ctrl.exportItems, ui, config],
  );

  const principalSections = useMemo(
    () =>
      scope === 'principais'
        ? buildPrincipalDailySections(
            ctrl.exportItems,
            config,
            statusChecks,
            search,
            selectedPrincipalCat,
          )
        : [],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ctrl.exportItems, ui, config, scope, statusChecks, search, selectedPrincipalCat],
  );

  const grupoBlocks = useMemo(
    () =>
      scope === 'grupos'
        ? buildDailyReportByGrupo(ctrl.exportItems, config, statusChecks, search, selectedGrupo)
        : [],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ctrl.exportItems, ui, config, scope, statusChecks, search, selectedGrupo],
  );

  const curatedSections = useMemo(
    () =>
      scope === 'cervejas'
        ? buildCuratedDailySections(
            ctrl.exportItems,
            config,
            statusChecks,
            search,
            selectedCuratedSec,
          )
        : [],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [ctrl.exportItems, ui, config, scope, statusChecks, search, selectedCuratedSec],
  );

  // Totais por categoria dos Principais Itens (para os botões da barra superior)
  const principalCatCounts = useMemo(() => {
    const map: Record<string, number> = { '': 0 };
    if (scope !== 'principais') return map;
    const allSecs = buildPrincipalDailySections(
      ctrl.exportItems,
      config,
      statusChecks,
      '',
      '',
    );
    for (const sec of allSecs) {
      const grpDef = DAILY_PRINCIPAL_GROUPS.find((g) => g.id === sec.id);
      const cat = grpDef?.category || sec.grupo || 'OUTROS';
      map[''] += sec.rows.length;
      map[cat] = (map[cat] || 0) + sec.rows.length;
    }
    return map;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [scope, ctrl.exportItems, ui, config, statusChecks]);

  // Totais sem filtro de status no escopo/grupo selecionado
  const counts = useMemo(() => {
    let total = 0;
    let falta = 0;
    let risco = 0;
    let ok = 0;
    let includedCount = 0;

    if (scope === 'principais') {
      const allPrincipais = buildPrincipalDailySections(
        ctrl.exportItems,
        config,
        ALL_STATUS_CHECKS,
        '',
        selectedPrincipalCat,
      );
      for (const sec of allPrincipais) {
        for (const r of sec.rows) {
          total++;
          if (r.effectiveStatus === 'FALTA') falta++;
          else if (r.effectiveStatus === 'RISCO') risco++;
          else ok++;
        }
      }
      for (const sec of principalSections) {
        for (const r of sec.rows) {
          if (r.included) includedCount++;
        }
      }
    } else if (scope === 'grupos') {
      const relevantSummaries = selectedGrupo
        ? grupoSummaries.filter((g) => g.grupo === selectedGrupo)
        : grupoSummaries;
      for (const g of relevantSummaries) {
        total += g.total;
        falta += g.falta;
        risco += g.risco;
        ok += g.ok;
      }
      for (const block of grupoBlocks) {
        for (const sec of block.sections) {
          for (const r of sec.rows) {
            if (r.included) includedCount++;
          }
        }
      }
    } else {
      const allCurated = buildCuratedDailySections(
        ctrl.exportItems,
        config,
        ALL_STATUS_CHECKS,
        '',
        selectedCuratedSec,
      );
      for (const sec of allCurated) {
        for (const r of sec.rows) {
          total++;
          if (r.effectiveStatus === 'FALTA') falta++;
          else if (r.effectiveStatus === 'RISCO') risco++;
          else ok++;
        }
      }
      for (const sec of curatedSections) {
        for (const r of sec.rows) {
          if (r.included) includedCount++;
        }
      }
    }

    return { total, falta, risco, ok, includedCount };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    scope,
    selectedPrincipalCat,
    selectedGrupo,
    selectedCuratedSec,
    principalSections,
    grupoSummaries,
    grupoBlocks,
    curatedSections,
    ctrl.exportItems,
    ui,
    config,
  ]);

  const flatVisibleSections = useMemo<DailyReportSection[]>(() => {
    if (scope === 'principais') return principalSections;
    if (scope === 'cervejas') return curatedSections;
    return grupoBlocks.flatMap((b) => b.sections);
  }, [scope, principalSections, curatedSections, grupoBlocks]);

  const allStatusSections = useMemo<DailyReportSection[]>(() => {
    if (scope === 'principais') {
      return buildPrincipalDailySections(
        ctrl.exportItems,
        config,
        ALL_STATUS_CHECKS,
        search,
        selectedPrincipalCat,
      );
    }
    if (scope === 'cervejas') {
      return buildCuratedDailySections(
        ctrl.exportItems,
        config,
        ALL_STATUS_CHECKS,
        search,
        selectedCuratedSec,
      );
    }
    return buildDailyReportByGrupo(
      ctrl.exportItems,
      config,
      ALL_STATUS_CHECKS,
      search,
      selectedGrupo,
    ).flatMap((b) => b.sections);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [scope, ctrl.exportItems, ui, config, search, selectedPrincipalCat, selectedGrupo, selectedCuratedSec]);

  const whatsappText = useMemo(() => {
    if (scope === 'principais') {
      const catTitle = selectedPrincipalCat
        ? PRINCIPAL_CATEGORY_TABS.find((t) => t.id === selectedPrincipalCat)?.label || 'Principais'
        : 'Principais Itens';
      return formatDailyStockWhatsApp(principalSections, catTitle, whatsAppOpts);
    }
    if (scope === 'cervejas') {
      const secTitle = selectedCuratedSec
        ? DAILY_CURATED_GROUPS.find((g) => g.id === selectedCuratedSec)?.title || ''
        : '';
      return formatDailyStockWhatsApp(curatedSections, secTitle, whatsAppOpts);
    }
    return formatGrupoBlocksWhatsApp(grupoBlocks, whatsAppOpts);
  }, [scope, principalSections, curatedSections, grupoBlocks, selectedPrincipalCat, selectedCuratedSec, whatsAppOpts]);

  const scopeSlug =
    scope === 'principais'
      ? selectedPrincipalCat
        ? `Principais_${selectedPrincipalCat}`
        : 'Principais_Itens'
      : scope === 'grupos'
        ? selectedGrupo || 'CERV_NAB'
        : selectedCuratedSec || 'Cervejas';

  const copyTextToClipboard = async (text: string, label: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopyFeedback(label);
      ctrl.setBadge(`✔ ${label} copiado para a área de transferência`, true);
      setTimeout(() => setCopyFeedback(null), 2600);
    } catch {
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
        setCopyFeedback(label);
        ctrl.setBadge(`✔ ${label} copiado`, true);
        setTimeout(() => setCopyFeedback(null), 2600);
      } catch {
        setCopyFeedback('Erro ao copiar');
        setTimeout(() => setCopyFeedback(null), 3000);
      }
    }
  };

  const updateMaxPdv = (codigo: string, value: string) => {
    setConfig((prev) => ({
      ...prev,
      maxPdvByCode: { ...prev.maxPdvByCode, [codigo]: value },
    }));
  };

  const updateStatusOverride = (codigo: string, override: DailyStatusOverride) => {
    setConfig((prev) => {
      const next = { ...prev.statusOverrides };
      if (override === 'AUTO') delete next[codigo];
      else next[codigo] = override;
      return { ...prev, statusOverrides: next };
    });
  };

  const togglePrincipalCode = (codigo: string) => {
    setConfig((prev) => {
      const currentlyPrincipal = isItemPrincipal(codigo, prev);
      const nextOverrides = { ...(prev.principalOverrides || {}) };
      nextOverrides[codigo] = !currentlyPrincipal;
      return { ...prev, principalOverrides: nextOverrides };
    });
  };

  const toggleIncludeRow = (codigo: string, checked: boolean) => {
    setConfig((prev) => {
      const next = { ...prev.excludedCodes };
      if (checked) delete next[codigo];
      else next[codigo] = true;
      return { ...prev, excludedCodes: next };
    });
  };

  const toggleIncludeRows = (rows: DailyReportRow[], checked: boolean) => {
    setConfig((prev) => {
      const next = { ...prev.excludedCodes };
      for (const r of rows) {
        if (checked) delete next[r.codigo];
        else next[r.codigo] = true;
      }
      return { ...prev, excludedCodes: next };
    });
  };

  const commitLabelEdit = (codigo: string, defaultLabel: string) => {
    const trimmed = labelDraft.trim();
    setConfig((prev) => {
      const next = { ...prev.customLabels };
      if (!trimmed || trimmed === defaultLabel) delete next[codigo];
      else next[codigo] = trimmed;
      return { ...prev, customLabels: next };
    });
    setEditingLabelCode(null);
  };

  const commitVmEdit = (codigo: string) => {
    const num = parseFloat(vmDraft.replace(',', '.'));
    if (!Number.isNaN(num) && num >= 0) {
      ctrl.setVmDiaria(codigo, num);
    }
    setEditingVmCode(null);
  };

  const handleResetConfig = () => {
    if (!confirmReset) {
      setConfirmReset(true);
      setTimeout(() => setConfirmReset(false), 3500);
      return;
    }
    setConfig(clearFaltaRiscoConfig());
    setConfirmReset(false);
    ctrl.setBadge('✔ Nomes, marcações e limites padrão restaurados', true);
  };

  const toggleStatusCheck = (key: DailyStatusCode) => {
    setStatusChecks((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const allChecked = statusChecks.OK && statusChecks.RISCO && statusChecks.FALTA;
  const onlyAlertChecked = !statusChecks.OK && statusChecks.RISCO && statusChecks.FALTA;

  const hasVisibleRows = flatVisibleSections.length > 0;

  return (
    <div className="fr-root">
      {/* Barra superior de modos, checks de status e ações */}
      <div className="fr-toolbar">
        <div className="fr-toolbar-row">
          <div className="fr-segmented" role="group" aria-label="Modo de agrupamento">
            <button
              type="button"
              className={'fr-seg-btn' + (scope === 'principais' ? ' is-active' : '')}
              onClick={() => {
                setScope('principais');
                setStatusChecks({ OK: true, RISCO: true, FALTA: true });
              }}
            >
              ⭐ Principais Itens
            </button>
            <button
              type="button"
              className={'fr-seg-btn' + (scope === 'grupos' ? ' is-active' : '')}
              onClick={() => {
                setScope('grupos');
                setStatusChecks({ OK: true, RISCO: true, FALTA: true });
              }}
            >
              Por Grupo (CERV + NAB)
            </button>
            <button
              type="button"
              className={'fr-seg-btn' + (scope === 'cervejas' ? ' is-active' : '')}
              onClick={() => {
                setScope('cervejas');
                setStatusChecks({ OK: true, RISCO: true, FALTA: true });
              }}
            >
              Padrão Cervejas (Dia)
            </button>
          </div>

          <div className="fr-segmented" role="group" aria-label="Checks de status">
            <button
              type="button"
              className={'fr-seg-btn' + (allChecked ? ' is-active' : '')}
              onClick={() => setStatusChecks({ OK: true, RISCO: true, FALTA: true })}
              title="Marcar todos os status (OK, Risco e Falta)"
            >
              Todos ({counts.total})
            </button>
            <button
              type="button"
              className={'fr-seg-btn' + (onlyAlertChecked ? ' is-active' : '')}
              onClick={() => setStatusChecks({ OK: false, RISCO: true, FALTA: true })}
              title="Mostrar somente itens em Falta e Risco de falta"
            >
              ❌ + ⚠️ ({counts.falta + counts.risco})
            </button>
            <label
              className={'fr-filter-check is-ok' + (statusChecks.OK ? ' is-checked' : '')}
              title="Marcar/desmarcar itens OK"
            >
              <input
                type="checkbox"
                checked={statusChecks.OK}
                onChange={() => toggleStatusCheck('OK')}
              />
              <span>✅ OK ({counts.ok})</span>
            </label>
            <label
              className={'fr-filter-check is-risco' + (statusChecks.RISCO ? ' is-checked' : '')}
              title="Marcar/desmarcar itens com Risco de falta"
            >
              <input
                type="checkbox"
                checked={statusChecks.RISCO}
                onChange={() => toggleStatusCheck('RISCO')}
              />
              <span>⚠️ Risco ({counts.risco})</span>
            </label>
            <label
              className={'fr-filter-check is-falta' + (statusChecks.FALTA ? ' is-checked' : '')}
              title="Marcar/desmarcar itens em Falta"
            >
              <input
                type="checkbox"
                checked={statusChecks.FALTA}
                onChange={() => toggleStatusCheck('FALTA')}
              />
              <span>❌ Falta ({counts.falta})</span>
            </label>
          </div>

          <input
            type="text"
            className="fr-search"
            placeholder="Buscar código, produto ou embalagem…"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />

          <div className="fr-actions-right">
            <button
              type="button"
              className="fr-btn"
              onClick={() => ctrl.syncExportacao(true)}
              title="Recarregar saldos de 02.05.02 / 02.03.04 / 03.0519"
            >
              ↻ Sincronizar
            </button>
            <button
              type="button"
              className="fr-btn"
              onClick={() =>
                exportFaltaRiscoToExcel(flatVisibleSections, `Falta_Risco_${scopeSlug}.xlsx`)
              }
              title="Baixar tabela filtrada em Excel (.xlsx)"
            >
              📥 Excel (.xlsx)
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-pdf-ok"
              onClick={() => {
                exportFaltaRiscoToPdf({
                  sections: allStatusSections,
                  statusFilter: 'OK',
                  includeAllGroups: scope === 'principais',
                  title: 'PRODUTOS COM ESTOQUE OK',
                  fileName: `Produtos_OK_${scopeSlug}.pdf`,
                });
                ctrl.setBadge('✔ PDF de Produtos OK gerado!', true);
              }}
              title="Baixar PDF apenas com os produtos que estão OK"
            >
              📄 PDF OK
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-pdf"
              onClick={() => {
                exportFaltaRiscoToPdf({
                  sections: allStatusSections,
                  statusFilter: 'FALTA',
                  includeAllGroups: scope === 'principais',
                  title: 'PRODUTOS COM FALTA',
                  fileName: `Produtos_com_Falta_${scopeSlug}.pdf`,
                });
                ctrl.setBadge('✔ PDF de Produtos com Falta gerado!', true);
              }}
              title="Baixar PDF apenas com os produtos em FALTA"
            >
              📄 PDF Falta
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-pdf-risco"
              onClick={() => {
                exportFaltaRiscoToPdf({
                  sections: allStatusSections,
                  statusFilter: 'RISCO',
                  includeAllGroups: scope === 'principais',
                  title: 'PRODUTOS COM RISCO DE FALTA',
                  fileName: `Produtos_com_Risco_${scopeSlug}.pdf`,
                });
                ctrl.setBadge('✔ PDF de Produtos com Risco de Falta gerado!', true);
              }}
              title="Baixar PDF apenas com os produtos em RISCO DE FALTA"
            >
              📄 PDF Risco
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-pdf-all"
              onClick={() => {
                const sub =
                  scope === 'principais'
                    ? selectedPrincipalCat
                      ? `Principais · ${PRINCIPAL_CATEGORY_TABS.find((t) => t.id === selectedPrincipalCat)?.label || ''}`
                      : 'Principais Itens'
                    : scope === 'grupos'
                      ? selectedGrupo
                        ? `Grupo: ${selectedGrupo}`
                        : 'CERV e NAB'
                      : selectedCuratedSec
                        ? `Padrão Cervejas · ${DAILY_CURATED_GROUPS.find((g) => g.id === selectedCuratedSec)?.title || ''}`
                        : 'Padrão Cervejas (Dia)';
                exportFaltaRiscoToPdf({
                  sections: flatVisibleSections,
                  includeAllGroups: scope === 'principais',
                  title: 'ESTOQUE DO DIA — CHECK GERAL',
                  subtitle: sub,
                  fileName: `Estoque_do_Dia_${scopeSlug}.pdf`,
                });
                ctrl.setBadge('✔ PDF completo gerado!', true);
              }}
              title="Baixar PDF com todos os itens do filtro atual"
            >
              📄 PDF Todos
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-mobile"
              onClick={() => {
                const sub =
                  scope === 'principais'
                    ? 'Principais Itens'
                    : scope === 'grupos'
                      ? selectedGrupo
                        ? `Grupo: ${selectedGrupo}`
                        : 'CERV e NAB'
                      : selectedCuratedSec
                        ? `Padrão Cervejas · ${DAILY_CURATED_GROUPS.find((g) => g.id === selectedCuratedSec)?.title || ''}`
                        : 'Padrão Cervejas (Dia)';
                exportFaltaRiscoToMobileHtml({
                  sections: flatVisibleSections,
                  title: 'Estoque do Dia — Busca Celular',
                  subtitle: sub,
                  fileName: `Busca_Estoque_${scopeSlug}.html`,
                });
                ctrl.setBadge('✔ Arquivo interativo com aba de busca gerado!', true);
              }}
              title="Baixar arquivo HTML offline com barra de busca ao vivo para abrir no navegador do celular"
            >
              🔍 Busca Celular
            </button>
            <button
              type="button"
              className="fr-btn fr-btn-primary"
              onClick={() =>
                void copyTextToClipboard(
                  whatsappText,
                  scope === 'principais'
                    ? 'Principais Itens'
                    : selectedGrupo
                      ? `Relatório ${selectedGrupo}`
                      : 'Estoque do dia',
                )
              }
            >
              {copyFeedback ? `✔ ${copyFeedback}` : '📋 Copiar Mensagem'}
            </button>
          </div>
        </div>

        {/* Barra de seleção rápida por Categoria / Grupo / Embalagem */}
        <div className="fr-group-strip">
          <span className="fr-group-strip-label">
            {scope === 'principais' ? 'Categoria:' : scope === 'grupos' ? 'Grupo:' : 'Embalagem:'}
          </span>
          {scope === 'principais' ? (
            <div className="fr-group-tabs" role="tablist" aria-label="Filtrar principais por categoria">
              {PRINCIPAL_CATEGORY_TABS.map((tab) => (
                <button
                  key={tab.id || 'all'}
                  type="button"
                  role="tab"
                  aria-selected={selectedPrincipalCat === tab.id}
                  className={'fr-group-tab' + (selectedPrincipalCat === tab.id ? ' is-active' : '')}
                  onClick={() => setSelectedPrincipalCat(tab.id)}
                >
                  <span>{tab.label}</span>
                  <span className="fr-group-tab-count">{principalCatCounts[tab.id] ?? 0}</span>
                </button>
              ))}
            </div>
          ) : scope === 'grupos' ? (
            <div className="fr-group-tabs" role="tablist" aria-label="Filtrar por grupo">
              <button
                type="button"
                role="tab"
                aria-selected={selectedGrupo === ''}
                className={'fr-group-tab' + (selectedGrupo === '' ? ' is-active' : '')}
                onClick={() => setSelectedGrupo('')}
              >
                CERV + NAB
                <span className="fr-group-tab-count">
                  {grupoSummaries.reduce(
                    (acc, g) =>
                      acc +
                      (statusChecks.OK ? g.ok : 0) +
                      (statusChecks.RISCO ? g.risco : 0) +
                      (statusChecks.FALTA ? g.falta : 0),
                    0,
                  )}
                </span>
              </button>
              {grupoSummaries.map((g) => {
                const countForFilter =
                  (statusChecks.OK ? g.ok : 0) +
                  (statusChecks.RISCO ? g.risco : 0) +
                  (statusChecks.FALTA ? g.falta : 0);
                return (
                  <button
                    key={g.grupo}
                    type="button"
                    role="tab"
                    aria-selected={selectedGrupo === g.grupo}
                    className={'fr-group-tab' + (selectedGrupo === g.grupo ? ' is-active' : '')}
                    onClick={() => setSelectedGrupo(g.grupo)}
                    title={`${g.grupo}: ${g.falta} falta · ${g.risco} risco · ${g.ok} OK`}
                  >
                    <span>{g.grupo}</span>
                    <span className="fr-group-tab-count">{countForFilter}</span>
                  </button>
                );
              })}
            </div>
          ) : (
            <div className="fr-group-tabs" role="tablist" aria-label="Filtrar por embalagem">
              <button
                type="button"
                role="tab"
                aria-selected={selectedCuratedSec === ''}
                className={'fr-group-tab' + (selectedCuratedSec === '' ? ' is-active' : '')}
                onClick={() => setSelectedCuratedSec('')}
              >
                Todas (4)
              </button>
              {DAILY_CURATED_GROUPS.map((g) => (
                <button
                  key={g.id}
                  type="button"
                  role="tab"
                  aria-selected={selectedCuratedSec === g.id}
                  className={'fr-group-tab' + (selectedCuratedSec === g.id ? ' is-active' : '')}
                  onClick={() => setSelectedCuratedSec(g.id)}
                >
                  {g.title}
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="fr-summary-line">
          <span>
            ✅ OK: <strong className="fr-num-ok">{counts.ok}</strong>
          </span>
          <span className="fr-sep">·</span>
          <span>
            ⚠️ Risco de falta: <strong className="fr-num-risco">{counts.risco}</strong>
          </span>
          <span className="fr-sep">·</span>
          <span>
            ❌ Falta: <strong className="fr-num-falta">{counts.falta}</strong>
          </span>
          <span className="fr-sep">·</span>
          <span>
            Na descrição: <strong>{counts.includedCount}</strong> itens
          </span>
          <span className="fr-hint-inline">
            Clique nos botões ✅ OK / ⚠️ Risco / ❌ Falta para marcar o check · ★ fixa nos Principais
          </span>
        </div>
      </div>

      {/* Área principal dividida: Tabela à esquerda + Descrição com checks à direita */}
      <div className="fr-split">
        <div className="fr-table-pane">
          {!hasVisibleRows ? (
            <div className="fr-empty">
              Nenhum produto encontrado para o grupo, filtro e busca selecionados.
            </div>
          ) : (
            <table className="fr-table">
              <thead>
                <tr>
                  <th className="th-black" style={{ width: 34, textAlign: 'center' }} title="Incluir na descrição">
                    ✓
                  </th>
                  <th className="th-black" style={{ width: 68 }}>
                    CÓDIGO
                  </th>
                  <th className="th-black">PRODUTO (DESCRIÇÃO / NOME CURTO)</th>
                  <th className="th-black" style={{ width: 78 }}>
                    ESTOQUE
                  </th>
                  <th className="th-red" style={{ width: 82 }}>
                    V.M DIÁRIA
                  </th>
                  <th className="th-black" style={{ width: 82 }}>
                    D.ESTOQUE
                  </th>
                  <th className="th-black" style={{ width: 222 }}>
                    CHECK (OK / RISCO / FALTA)
                  </th>
                  <th className="th-black" style={{ width: 112 }}>
                    MÁX. PDV (CXS)
                  </th>
                </tr>
              </thead>
              <tbody>
                {scope === 'grupos'
                  ? grupoBlocks.map((block) => (
                      <GrupoBlockRows
                        key={block.grupo}
                        block={block}
                        config={config}
                        editingLabelCode={editingLabelCode}
                        labelDraft={labelDraft}
                        editingVmCode={editingVmCode}
                        vmDraft={vmDraft}
                        onToggleGroup={(checked) =>
                          toggleIncludeRows(
                            block.sections.flatMap((s) => s.rows),
                            checked,
                          )
                        }
                        onCopyGroup={() =>
                          void copyTextToClipboard(
                            formatDailyStockWhatsApp(block.sections, block.grupo, whatsAppOpts),
                            `Grupo ${block.grupo}`,
                          )
                        }
                        onToggleSection={(rows, checked) => toggleIncludeRows(rows, checked)}
                        onCopySection={(sec) =>
                          void copyTextToClipboard(
                            formatDailyStockWhatsApp([sec], `${block.grupo} · ${sec.title}`, whatsAppOpts),
                            sec.title,
                          )
                        }
                        onToggleRow={toggleIncludeRow}
                        onTogglePrincipal={togglePrincipalCode}
                        onStartLabelEdit={(r) => {
                          setEditingLabelCode(r.codigo);
                          setLabelDraft(r.label);
                        }}
                        onLabelDraftChange={setLabelDraft}
                        onCommitLabelEdit={commitLabelEdit}
                        onCancelLabelEdit={() => setEditingLabelCode(null)}
                        onStartVmEdit={(r) => {
                          setEditingVmCode(r.codigo);
                          setVmDraft(String(r.vmDiaria));
                        }}
                        onVmDraftChange={setVmDraft}
                        onCommitVmEdit={commitVmEdit}
                        onCancelVmEdit={() => setEditingVmCode(null)}
                        onChangeStatus={updateStatusOverride}
                        onChangeMaxPdv={updateMaxPdv}
                      />
                    ))
                  : (scope === 'principais' ? principalSections : curatedSections).map((sec) => (
                      <SectionRows
                        key={sec.id}
                        sec={sec}
                        config={config}
                        editingLabelCode={editingLabelCode}
                        labelDraft={labelDraft}
                        editingVmCode={editingVmCode}
                        vmDraft={vmDraft}
                        onToggleSection={(checked) => toggleIncludeRows(sec.rows, checked)}
                        onCopySection={() =>
                          void copyTextToClipboard(
                            formatDailyStockWhatsApp([sec], sec.title, whatsAppOpts),
                            sec.title,
                          )
                        }
                        onToggleRow={toggleIncludeRow}
                        onTogglePrincipal={togglePrincipalCode}
                        onStartLabelEdit={(r) => {
                          setEditingLabelCode(r.codigo);
                          setLabelDraft(r.label);
                        }}
                        onLabelDraftChange={setLabelDraft}
                        onCommitLabelEdit={commitLabelEdit}
                        onCancelLabelEdit={() => setEditingLabelCode(null)}
                        onStartVmEdit={(r) => {
                          setEditingVmCode(r.codigo);
                          setVmDraft(String(r.vmDiaria));
                        }}
                        onVmDraftChange={setVmDraft}
                        onCommitVmEdit={commitVmEdit}
                        onCancelVmEdit={() => setEditingVmCode(null)}
                        onChangeStatus={updateStatusOverride}
                        onChangeMaxPdv={updateMaxPdv}
                      />
                    ))}
              </tbody>
            </table>
          )}
        </div>

        {/* Painel direito: Descrição com Checks de OK, Falta e Risco de Falta */}
        <aside className="fr-preview-pane">
          <div className="fr-preview-header">
            <div>
              <div className="fr-preview-title">
                {scope === 'principais'
                  ? 'Descrição · Principais Itens'
                  : scope === 'grupos'
                    ? selectedGrupo
                      ? `Descrição WhatsApp · ${selectedGrupo}`
                      : 'Descrição WhatsApp · Por Grupo'
                    : 'Descrição WhatsApp · Estoque do dia'}
              </div>
              <div className="fr-preview-sub">
                {counts.includedCount} itens com check na descrição
              </div>
            </div>
            <button
              type="button"
              className="fr-btn fr-btn-primary"
              onClick={() =>
                void copyTextToClipboard(
                  whatsappText,
                  scope === 'principais'
                    ? 'Principais Itens'
                    : selectedGrupo
                      ? `Relatório ${selectedGrupo}`
                      : 'Estoque do dia',
                )
              }
            >
              {copyFeedback ? '✔ Copiado' : '📋 Copiar'}
            </button>
          </div>

          <div className="fr-preview-opts">
            <label className="fr-preview-opt" title="Usar descrição completa do produto da planilha">
              <input
                type="checkbox"
                checked={useFullDesc}
                onChange={(e) => setUseFullDesc(e.target.checked)}
              />
              <span>Descrição completa</span>
            </label>
            <label className="fr-preview-opt" title="Escrever OK / Risco de falta / Falta ao lado do emoji">
              <input
                type="checkbox"
                checked={includeStatusText}
                onChange={(e) => setIncludeStatusText(e.target.checked)}
              />
              <span>Check escrito (OK / Falta / Risco)</span>
            </label>
          </div>

          <textarea
            className="fr-preview-text"
            readOnly
            value={whatsappText}
            aria-label="Prévia da descrição com checks de estoque"
            onFocus={(e) => e.currentTarget.select()}
          />

          <div className="fr-preview-footer">
            <span className="fr-preview-meta">
              ✅ OK · ⚠️ Risco de falta · ❌ Falta
            </span>
            <button
              type="button"
              className="fr-btn-link"
              onClick={handleResetConfig}
              title="Limpa edições manuais de status, nomes, estrelas e limites Máximo PDV"
            >
              {confirmReset ? 'Confirmar restauração?' : '↺ Restaurar padrão'}
            </button>
          </div>
        </aside>
      </div>
    </div>
  );
}

interface GrupoBlockRowsProps {
  block: DailyGrupoBlock;
  config: FaltaRiscoConfig;
  editingLabelCode: string | null;
  labelDraft: string;
  editingVmCode: string | null;
  vmDraft: string;
  onToggleGroup: (checked: boolean) => void;
  onCopyGroup: () => void;
  onToggleSection: (rows: DailyReportRow[], checked: boolean) => void;
  onCopySection: (sec: DailyReportSection) => void;
  onToggleRow: (codigo: string, checked: boolean) => void;
  onTogglePrincipal: (codigo: string) => void;
  onStartLabelEdit: (row: DailyReportRow) => void;
  onLabelDraftChange: (v: string) => void;
  onCommitLabelEdit: (codigo: string, defaultLabel: string) => void;
  onCancelLabelEdit: () => void;
  onStartVmEdit: (row: DailyReportRow) => void;
  onVmDraftChange: (v: string) => void;
  onCommitVmEdit: (codigo: string) => void;
  onCancelVmEdit: () => void;
  onChangeStatus: (codigo: string, override: DailyStatusOverride) => void;
  onChangeMaxPdv: (codigo: string, value: string) => void;
}

function GrupoBlockRows({
  block,
  config,
  editingLabelCode,
  labelDraft,
  editingVmCode,
  vmDraft,
  onToggleGroup,
  onCopyGroup,
  onToggleSection,
  onCopySection,
  onToggleRow,
  onTogglePrincipal,
  onStartLabelEdit,
  onLabelDraftChange,
  onCommitLabelEdit,
  onCancelLabelEdit,
  onStartVmEdit,
  onVmDraftChange,
  onCommitVmEdit,
  onCancelVmEdit,
  onChangeStatus,
  onChangeMaxPdv,
}: GrupoBlockRowsProps) {
  const allRows = block.sections.flatMap((s) => s.rows);
  const allIncluded = allRows.length > 0 && allRows.every((r) => r.included);

  return (
    <>
      <tr className="fr-grupo-banner">
        <td style={{ textAlign: 'center' }}>
          <input
            type="checkbox"
            checked={allIncluded}
            onChange={(e) => onToggleGroup(e.target.checked)}
            title={`Marcar ou desmarcar todos os itens do grupo ${block.grupo}`}
          />
        </td>
        <td colSpan={7}>
          <div className="fr-grupo-head">
            <div className="fr-grupo-title-wrap">
              <span className="fr-grupo-name">GRUPO: {block.grupo}</span>
              <span className="fr-grupo-stats">
                {block.totalCount} itens
                {block.okCount > 0 ? ` · ✅ ${block.okCount} OK` : ''}
                {block.riscoCount > 0 ? ` · ⚠️ ${block.riscoCount} risco` : ''}
                {block.faltaCount > 0 ? ` · ❌ ${block.faltaCount} falta` : ''}
              </span>
            </div>
            <button
              type="button"
              className="fr-copy-mini-btn"
              onClick={onCopyGroup}
              title={`Copiar mensagem WhatsApp somente do grupo ${block.grupo}`}
            >
              📋 Copiar {block.grupo}
            </button>
          </div>
        </td>
      </tr>

      {block.sections.map((sec) => (
        <SectionRows
          key={sec.id}
          sec={sec}
          config={config}
          editingLabelCode={editingLabelCode}
          labelDraft={labelDraft}
          editingVmCode={editingVmCode}
          vmDraft={vmDraft}
          onToggleSection={(checked) => onToggleSection(sec.rows, checked)}
          onCopySection={() => onCopySection(sec)}
          onToggleRow={onToggleRow}
          onTogglePrincipal={onTogglePrincipal}
          onStartLabelEdit={onStartLabelEdit}
          onLabelDraftChange={onLabelDraftChange}
          onCommitLabelEdit={onCommitLabelEdit}
          onCancelLabelEdit={onCancelLabelEdit}
          onStartVmEdit={onStartVmEdit}
          onVmDraftChange={onVmDraftChange}
          onCommitVmEdit={onCommitVmEdit}
          onCancelVmEdit={onCancelVmEdit}
          onChangeStatus={onChangeStatus}
          onChangeMaxPdv={onChangeMaxPdv}
        />
      ))}
    </>
  );
}

interface SectionRowsProps {
  sec: DailyReportSection;
  config: FaltaRiscoConfig;
  editingLabelCode: string | null;
  labelDraft: string;
  editingVmCode: string | null;
  vmDraft: string;
  onToggleSection: (checked: boolean) => void;
  onCopySection: () => void;
  onToggleRow: (codigo: string, checked: boolean) => void;
  onTogglePrincipal: (codigo: string) => void;
  onStartLabelEdit: (row: DailyReportRow) => void;
  onLabelDraftChange: (v: string) => void;
  onCommitLabelEdit: (codigo: string, defaultLabel: string) => void;
  onCancelLabelEdit: () => void;
  onStartVmEdit: (row: DailyReportRow) => void;
  onVmDraftChange: (v: string) => void;
  onCommitVmEdit: (codigo: string) => void;
  onCancelVmEdit: () => void;
  onChangeStatus: (codigo: string, override: DailyStatusOverride) => void;
  onChangeMaxPdv: (codigo: string, value: string) => void;
}

function SectionRows({
  sec,
  config,
  editingLabelCode,
  labelDraft,
  editingVmCode,
  vmDraft,
  onToggleSection,
  onCopySection,
  onToggleRow,
  onTogglePrincipal,
  onStartLabelEdit,
  onLabelDraftChange,
  onCommitLabelEdit,
  onCancelLabelEdit,
  onStartVmEdit,
  onVmDraftChange,
  onCommitVmEdit,
  onCancelVmEdit,
  onChangeStatus,
  onChangeMaxPdv,
}: SectionRowsProps) {
  const allIncluded = sec.rows.length > 0 && sec.rows.every((r) => r.included);
  const secFalta = sec.rows.filter((r) => r.effectiveStatus === 'FALTA').length;
  const secRisco = sec.rows.filter((r) => r.effectiveStatus === 'RISCO').length;
  const secOk = sec.rows.filter((r) => r.effectiveStatus === 'OK').length;

  return (
    <>
      <tr className="fr-sec-row">
        <td style={{ textAlign: 'center' }}>
          <input
            type="checkbox"
            checked={allIncluded}
            onChange={(e) => onToggleSection(e.target.checked)}
            title={`Marcar ou desmarcar todos de ${sec.title}`}
          />
        </td>
        <td colSpan={7}>
          <div className="fr-sec-head">
            <span className="fr-sec-name">{sec.headerText}</span>
            <div className="fr-sec-right">
              <span className="fr-sec-stats">
                {sec.rows.length} itens
                {secOk > 0 ? ` · ✅ ${secOk}` : ''}
                {secRisco > 0 ? ` · ⚠️ ${secRisco}` : ''}
                {secFalta > 0 ? ` · ❌ ${secFalta}` : ''}
              </span>
              <button
                type="button"
                className="fr-copy-sec-btn"
                onClick={onCopySection}
                title={`Copiar somente ${sec.title}`}
              >
                📋 Copiar
              </button>
            </div>
          </div>
        </td>
      </tr>

      {sec.rows.map((r) => {
        const statusClass =
          r.effectiveStatus === 'FALTA'
            ? 'st-falta'
            : r.effectiveStatus === 'RISCO'
              ? 'st-risco'
              : 'st-ok';
        const isPrincipal = isItemPrincipal(r.codigo, config);

        const handleCheckClick = (target: DailyStatusCode) => {
          if (r.override === target) {
            onChangeStatus(r.codigo, 'AUTO');
          } else {
            onChangeStatus(r.codigo, target);
          }
        };

        return (
          <tr key={`${r.groupId}-${r.codigo}`} className={!r.included ? 'fr-row-muted' : undefined}>
            <td style={{ textAlign: 'center' }}>
              <input
                type="checkbox"
                checked={r.included}
                onChange={(e) => onToggleRow(r.codigo, e.target.checked)}
                title="Incluir este item na descrição"
              />
            </td>
            <td className="td-num">{r.codigo}</td>
            <td className="fr-td-prod">
              <div className="fr-prod-cell">
                <button
                  type="button"
                  className={'fr-star-btn' + (isPrincipal ? ' is-starred' : '')}
                  onClick={() => onTogglePrincipal(r.codigo)}
                  title={
                    isPrincipal
                      ? 'Remover dos Principais Itens'
                      : 'Fixar nos Principais Itens'
                  }
                >
                  {isPrincipal ? '★' : '☆'}
                </button>
                {editingLabelCode === r.codigo ? (
                  <input
                    type="text"
                    className="fr-inline-input"
                    value={labelDraft}
                    autoFocus
                    onChange={(e) => onLabelDraftChange(e.target.value)}
                    onBlur={() => onCommitLabelEdit(r.codigo, r.defaultLabel)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') onCommitLabelEdit(r.codigo, r.defaultLabel);
                      else if (e.key === 'Escape') onCancelLabelEdit();
                    }}
                  />
                ) : (
                  <button
                    type="button"
                    className="fr-label-btn"
                    onClick={() => onStartLabelEdit(r)}
                    title="Clique para editar o nome curto exibido na mensagem"
                  >
                    <span className="fr-label-main">{r.descricao}</span>
                    {r.label !== r.descricao && (
                      <span className="fr-label-desc">Nome curto: {r.label}</span>
                    )}
                  </button>
                )}
              </div>
            </td>
            <td className="td-estoque td-num">{r.estoque}</td>
            <td className="td-num fr-td-vm">
              {editingVmCode === r.codigo ? (
                <input
                  type="text"
                  className="fr-vm-input"
                  value={vmDraft}
                  autoFocus
                  onChange={(e) => onVmDraftChange(e.target.value)}
                  onBlur={() => onCommitVmEdit(r.codigo)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') onCommitVmEdit(r.codigo);
                    else if (e.key === 'Escape') onCancelVmEdit();
                  }}
                />
              ) : (
                <button
                  type="button"
                  className="fr-vm-btn"
                  onClick={() => onStartVmEdit(r)}
                  title="Clique para editar V.M Diária"
                >
                  {r.vmDiaria}
                </button>
              )}
            </td>
            <td
              className="td-num td-destoque"
              style={{ backgroundColor: destoqueBgColor(r.dEstoque) }}
            >
              {displayDias(r.dEstoque)}
            </td>
            <td className={'fr-td-status ' + statusClass}>
              <div
                className="fr-status-checks"
                role="group"
                aria-label={`Check de status para ${r.descricao}`}
                title={`Automático da planilha: ${statusEmoji(r.autoStatus)} ${statusLabelPt(r.autoStatus)}`}
              >
                <button
                  type="button"
                  className={
                    'fr-check-btn is-ok' + (r.effectiveStatus === 'OK' ? ' is-active' : '')
                  }
                  onClick={() => handleCheckClick('OK')}
                  aria-pressed={r.effectiveStatus === 'OK'}
                  title="Marcar check OK"
                >
                  {r.effectiveStatus === 'OK' ? '☑ ' : ''}OK
                </button>
                <button
                  type="button"
                  className={
                    'fr-check-btn is-risco' + (r.effectiveStatus === 'RISCO' ? ' is-active' : '')
                  }
                  onClick={() => handleCheckClick('RISCO')}
                  aria-pressed={r.effectiveStatus === 'RISCO'}
                  title="Marcar check Risco de falta"
                >
                  {r.effectiveStatus === 'RISCO' ? '☑ ' : ''}Risco
                </button>
                <button
                  type="button"
                  className={
                    'fr-check-btn is-falta' + (r.effectiveStatus === 'FALTA' ? ' is-active' : '')
                  }
                  onClick={() => handleCheckClick('FALTA')}
                  aria-pressed={r.effectiveStatus === 'FALTA'}
                  title="Marcar check Falta"
                >
                  {r.effectiveStatus === 'FALTA' ? '☑ ' : ''}Falta
                </button>
                {r.override !== 'AUTO' && (
                  <button
                    type="button"
                    className="fr-check-reset"
                    onClick={() => onChangeStatus(r.codigo, 'AUTO')}
                    title={`Voltar ao automático (${statusEmoji(r.autoStatus)} ${statusLabelPt(r.autoStatus)})`}
                  >
                    ↺
                  </button>
                )}
              </div>
            </td>
            <td className="fr-td-max">
              <input
                type="text"
                inputMode="numeric"
                className="fr-max-input"
                placeholder={r.effectiveStatus === 'OK' ? '—' : 'ex: 50'}
                disabled={r.effectiveStatus === 'OK'}
                value={r.effectiveStatus === 'OK' ? '' : r.maxPdvText}
                onChange={(e) => onChangeMaxPdv(r.codigo, e.target.value)}
                title="Limite Máximo por PDV em caixas (aparece abaixo do item quando houver Falta ou Risco)"
              />
            </td>
          </tr>
        );
      })}
    </>
  );
}
