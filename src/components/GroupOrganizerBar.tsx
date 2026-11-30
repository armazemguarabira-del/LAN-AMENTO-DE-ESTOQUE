import { useMemo, useRef, useState } from 'react';
import type { SpreadsheetController } from '../lib/controller';

interface Props {
  ctrl: SpreadsheetController;
  compact?: boolean;
  onClose?: () => void;
}

interface PendingMerge {
  type: 'grupos' | 'embalagens';
  source: string;
  target: string;
  sourceCount: number;
  targetCount: number;
  choice: 'target' | 'source' | 'custom';
  customName: string;
}

export function GroupOrganizerBar({ ctrl, compact = false, onClose }: Props) {
  const [mode, setMode] = useState<'grupos' | 'embalagens'>('grupos');
  const [askNameOnDrop, setAskNameOnDrop] = useState(false);
  const [draggingName, setDraggingName] = useState<string | null>(null);
  const [dragOverName, setDragOverName] = useState<string | null>(null);
  const draggingRef = useRef<string | null>(null);

  const [renamingTarget, setRenamingTarget] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState('');
  const [pendingMerge, setPendingMerge] = useState<PendingMerge | null>(null);
  const [statusMsg, setStatusMsg] = useState('');

  const items = ctrl.exportItems;

  const categories = useMemo(() => {
    const map = new Map<string, number>();
    for (const it of items) {
      if (String(it.codigo).trim() === '6185') continue;
      const key = ((mode === 'grupos' ? it.grupo : it.embalagem) || '').trim().toUpperCase();
      if (!key) continue;
      map.set(key, (map.get(key) || 0) + 1);
    }
    return Array.from(map.entries())
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => a.name.localeCompare(b.name, 'pt-BR'));
  }, [items, mode]);

  const flashStatus = (msg: string) => {
    setStatusMsg(msg);
    setTimeout(() => setStatusMsg(''), 3500);
  };

  const handleDropOnCategory = (e: React.DragEvent, target: { name: string; count: number }) => {
    e.preventDefault();
    e.stopPropagation();
    const dtRaw = e.dataTransfer?.getData('text/plain') || '';
    const dtName = dtRaw.startsWith('cat:') ? dtRaw.slice(4) : dtRaw;
    const srcName = (draggingRef.current || draggingName || dtName || '').trim().toUpperCase();
    const targetName = target.name.trim().toUpperCase();

    setDraggingName(null);
    setDragOverName(null);
    draggingRef.current = null;

    if (!srcName || srcName === targetName) return;

    const srcEntry = categories.find((c) => c.name.trim().toUpperCase() === srcName);
    if (!srcEntry) return;

    if (!askNameOnDrop) {
      ctrl.mergeCategoriesAtomic(mode, [srcEntry.name], target.name, target.name);
      flashStatus(`✔ "${srcEntry.name}" mesclado dentro de "${target.name}"!`);
    } else {
      setPendingMerge({
        type: mode,
        source: srcEntry.name,
        target: target.name,
        sourceCount: srcEntry.count,
        targetCount: target.count,
        choice: 'target',
        customName: target.name,
      });
    }
  };

  const handleConfirmPendingMerge = () => {
    if (!pendingMerge) return;
    let finalName = pendingMerge.target;
    if (pendingMerge.choice === 'source') finalName = pendingMerge.source;
    else if (pendingMerge.choice === 'custom') {
      finalName = pendingMerge.customName.trim().toUpperCase() || pendingMerge.target;
    }
    ctrl.mergeCategoriesAtomic(pendingMerge.type, [pendingMerge.source], pendingMerge.target, finalName);
    flashStatus(`✔ "${pendingMerge.source}" + "${pendingMerge.target}" unidos em "${finalName}"!`);
    setPendingMerge(null);
  };

  const handleCommitRename = () => {
    if (!renamingTarget) return;
    const val = renameValue.trim().toUpperCase();
    if (val && val !== renamingTarget) {
      if (mode === 'grupos') ctrl.renameGroup(renamingTarget, val);
      else ctrl.renameEmbalagem(renamingTarget, val);
      flashStatus(`✔ "${renamingTarget}" renomeado para "${val}"!`);
    }
    setRenamingTarget(null);
    setRenameValue('');
  };

  const canUndo = ctrl.canUndoCategoryChange();
  const hasMods = ctrl.hasAnyCategoryModification();

  return (
    <div className={'exp-organizer-panel' + (compact ? ' is-compact' : '')}>
      <div className="exp-organizer-head">
        <div className="exp-organizer-title-wrap">
          <span className="exp-organizer-title">🔀 Organizar {mode === 'grupos' ? 'Grupos' : 'Embalagens'}</span>
          <span className="exp-organizer-hint">
            Arraste um {mode === 'grupos' ? 'grupo' : 'embalagem'} e solte dentro de outro para mesclar os dois automaticamente
          </span>
        </div>

        <div className="exp-organizer-controls">
          <div className="exp-organizer-tabs">
            <button
              type="button"
              className={mode === 'grupos' ? 'active' : ''}
              onClick={() => {
                setMode('grupos');
                setRenamingTarget(null);
              }}
            >
              📁 Grupos
            </button>
            <button
              type="button"
              className={mode === 'embalagens' ? 'active' : ''}
              onClick={() => {
                setMode('embalagens');
                setRenamingTarget(null);
              }}
            >
              📦 Embalagens
            </button>
          </div>

          <label className="exp-organizer-toggle" title="Quando marcado, pergunta qual nome manter ao soltar">
            <input
              type="checkbox"
              checked={askNameOnDrop}
              onChange={(e) => setAskNameOnDrop(e.target.checked)}
            />
            <span>Escolher nome ao mesclar</span>
          </label>

          <button
            type="button"
            className="exp-org-btn-undo"
            disabled={!canUndo}
            onClick={() => {
              ctrl.undoLastCategoryChange();
              flashStatus('↩️ Última alteração desfeita!');
            }}
            title="Desfazer a última mesclagem ou renomeação"
          >
            ↩️ Desfazer
          </button>

          <button
            type="button"
            className="exp-org-btn-reset"
            disabled={!hasMods}
            onClick={() => {
              ctrl.resetAllCategoryOverrides();
              flashStatus('🔄 Grupos restaurados conforme 02.05.02 POR GRUPO!');
            }}
            title="Voltar todos os grupos ao padrão da aba 02.05.02 POR GRUPO"
          >
            🔄 Restaurar Padrão
          </button>

          {onClose && (
            <button type="button" className="exp-org-btn-close" onClick={onClose} title="Fechar organizador">
              ✕
            </button>
          )}
        </div>
      </div>

      {statusMsg && <div className="exp-organizer-status">{statusMsg}</div>}

      <div className={'exp-organizer-chips' + (draggingName ? ' is-dragging-active' : '')}>
        {categories.map((cat) => {
          const isDragging = draggingName === cat.name;
          const isOver = dragOverName === cat.name && draggingName !== cat.name;
          const isRenaming = renamingTarget === cat.name;

          if (isRenaming) {
            return (
              <div key={cat.name} className="exp-org-chip is-renaming">
                <input
                  type="text"
                  autoFocus
                  value={renameValue}
                  onChange={(e) => setRenameValue(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleCommitRename();
                    if (e.key === 'Escape') setRenamingTarget(null);
                  }}
                />
                <button type="button" className="exp-org-chip-save" onClick={handleCommitRename} title="Salvar">
                  ✔
                </button>
                <button type="button" className="exp-org-chip-cancel" onClick={() => setRenamingTarget(null)} title="Cancelar">
                  ✕
                </button>
              </div>
            );
          }

          return (
            <div
              key={cat.name}
              draggable={true}
              onDragStart={(e) => {
                if ((e.target as HTMLElement).closest('button, input')) {
                  e.preventDefault();
                  return;
                }
                draggingRef.current = cat.name;
                e.dataTransfer.setData('text/plain', 'cat:' + cat.name);
                e.dataTransfer.effectAllowed = 'move';
                requestAnimationFrame(() => {
                  if (draggingRef.current === cat.name) {
                    setDraggingName(cat.name);
                  }
                });
              }}
              onDragEnter={(e) => {
                const src = draggingRef.current;
                if (!src || src === cat.name) return;
                e.preventDefault();
                e.dataTransfer.dropEffect = 'move';
                if (dragOverName !== cat.name) setDragOverName(cat.name);
              }}
              onDragOver={(e) => {
                const src = draggingRef.current;
                if (!src || src === cat.name) return;
                e.preventDefault();
                e.dataTransfer.dropEffect = 'move';
                if (dragOverName !== cat.name) setDragOverName(cat.name);
              }}
              onDragLeave={(e) => {
                if (e.currentTarget.contains(e.relatedTarget as Node)) return;
                if (dragOverName === cat.name) setDragOverName(null);
              }}
              onDrop={(e) => handleDropOnCategory(e, cat)}
              onDragEnd={() => {
                setDraggingName(null);
                setDragOverName(null);
                draggingRef.current = null;
              }}
              className={`exp-org-chip ${isDragging ? 'is-dragging' : ''} ${isOver ? 'is-drag-over' : ''}`}
              title={`Arraste "${cat.name}" para cima de outro ${mode === 'grupos' ? 'grupo' : 'embalagem'} para mesclar`}
            >
              <span className="exp-org-grip">⋮⋮</span>
              <span className="exp-org-name">{cat.name}</span>
              <span className="exp-org-count">{cat.count}</span>
              <button
                type="button"
                className="exp-org-edit"
                draggable={false}
                onClick={(e) => {
                  e.stopPropagation();
                  setRenamingTarget(cat.name);
                  setRenameValue(cat.name);
                }}
                title={`Renomear "${cat.name}"`}
              >
                ✏️
              </button>
              {isOver && <span className="exp-org-drop-hint exp-org-drop-floating">📥 Solte para mesclar em {cat.name}</span>}
            </div>
          );
        })}
      </div>

      {pendingMerge && (
        <div className="exp-org-merge-modal-backdrop" onClick={() => setPendingMerge(null)}>
          <div className="exp-org-merge-modal" onClick={(e) => e.stopPropagation()}>
            <h4>
              🔀 Mesclar {pendingMerge.type === 'grupos' ? 'Grupos' : 'Embalagens'} ({pendingMerge.sourceCount + pendingMerge.targetCount} itens)
            </h4>
            <p className="exp-org-merge-desc">
              Você arrastou <strong>{pendingMerge.source}</strong> para dentro de <strong>{pendingMerge.target}</strong>. Escolha o nome final:
            </p>
            <div className="exp-org-merge-options">
              <label>
                <input
                  type="radio"
                  checked={pendingMerge.choice === 'target'}
                  onChange={() => setPendingMerge({ ...pendingMerge, choice: 'target' })}
                />
                <span>Manter "{pendingMerge.target}"</span>
              </label>
              <label>
                <input
                  type="radio"
                  checked={pendingMerge.choice === 'source'}
                  onChange={() => setPendingMerge({ ...pendingMerge, choice: 'source' })}
                />
                <span>Manter "{pendingMerge.source}"</span>
              </label>
              <label>
                <input
                  type="radio"
                  checked={pendingMerge.choice === 'custom'}
                  onChange={() => setPendingMerge({ ...pendingMerge, choice: 'custom' })}
                />
                <span>Outro nome:</span>
              </label>
              {pendingMerge.choice === 'custom' && (
                <input
                  type="text"
                  autoFocus
                  className="exp-org-merge-input"
                  value={pendingMerge.customName}
                  onChange={(e) => setPendingMerge({ ...pendingMerge, customName: e.target.value })}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleConfirmPendingMerge();
                  }}
                />
              )}
            </div>
            <div className="exp-org-merge-actions">
              <button type="button" onClick={() => setPendingMerge(null)}>
                Cancelar
              </button>
              <button type="button" className="primary" onClick={handleConfirmPendingMerge}>
                ✔ Confirmar Mesclagem
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
