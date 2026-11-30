import { useEffect, useRef, useState } from 'react';
import JSZip from 'jszip';
import type { ExportItem } from '../data/exportacaoMasterData';
import type { SpreadsheetController } from '../lib/controller';
import { GroupOrganizerBar } from './GroupOrganizerBar';
import {
  chunk, copyPureImage, copyPureText, downloadImage, findShareBatchSize, generateGroupImages,
  imagesToFiles, shareFiles, shareSingleGroup, openWhatsAppWithGroup, formatGroupWhatsAppText, type GroupImage,
} from '../lib/exportImages';

interface Props {
  ctrl?: SpreadsheetController;
  items: ExportItem[];
  onClose: () => void;
}

interface CardMergePrompt {
  sourceGrupo: string;
  sourceEmb: string;
  sourceCount: number;
  targetGrupo: string;
  targetEmb: string;
  targetCount: number;
  choice: 'target' | 'source' | 'custom';
  customGrupo: string;
  customEmb: string;
}

export function ExportImagesModal({ ctrl, items, onClose }: Props) {
  const [images, setImages] = useState<GroupImage[] | null>(null);
  const [generating, setGenerating] = useState(false);
  const [msg, setMsg] = useState<Record<string, string>>({});
  const [copiedStep, setCopiedStep] = useState<Record<string, 'image' | 'text' | null>>({});
  const [info, setInfo] = useState('');
  const [queue, setQueue] = useState<{ batches: File[][]; next: number } | null>(null);

  const [showOrganizer, setShowOrganizer] = useState(true);
  const [askNameOnCardDrop, setAskNameOnCardDrop] = useState(false);
  const [draggingCardKey, setDraggingCardKey] = useState<string | null>(null);
  const [dragOverCardKey, setDragOverCardKey] = useState<string | null>(null);
  const draggingCardRef = useRef<GroupImage | null>(null);
  const [cardMergePrompt, setCardMergePrompt] = useState<CardMergePrompt | null>(null);

  const [editingCardKey, setEditingCardKey] = useState<string | null>(null);
  const [editGrupo, setEditGrupo] = useState('');
  const [editEmb, setEditEmb] = useState('');

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (editingCardKey) setEditingCardKey(null);
        else if (cardMergePrompt) setCardMergePrompt(null);
        else onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose, cardMergePrompt, editingCardKey]);

  const startEditCard = (img: GroupImage) => {
    if (!ctrl) return;
    setEditingCardKey(img.key);
    setEditGrupo(img.grupo);
    setEditEmb(img.embalagem);
  };

  const commitEditCard = (img: GroupImage) => {
    if (!ctrl) return;
    const nG = (editGrupo.trim() || img.grupo).toUpperCase();
    const nE = (editEmb.trim() || img.embalagem).toUpperCase();
    setEditingCardKey(null);
    if (nG !== img.grupo.trim().toUpperCase() || nE !== img.embalagem.trim().toUpperCase()) {
      ctrl.renameGroupEmbPair(img.grupo, img.embalagem, nG, nE);
      setInfo(`✔ "${img.grupo} · ${img.embalagem}" alterado para "${nG} · ${nE}"!`);
    }
  };

  useEffect(() => {
    let alive = true;
    let made: GroupImage[] = [];
    setGenerating(true);
    generateGroupImages(items).then((r) => {
      if (alive) {
        made = r;
        setImages(r);
        setGenerating(false);
      } else {
        r.forEach((i) => URL.revokeObjectURL(i.url));
      }
    });
    return () => {
      alive = false;
      made.forEach((i) => URL.revokeObjectURL(i.url));
    };
  }, [items]);

  const flash = (key: string, text: string) => {
    setMsg((m) => ({ ...m, [key]: text }));
    setTimeout(() => setMsg((m) => ({ ...m, [key]: '' })), 4000);
  };

  // Passo 1: Copiar Imagem
  const onCopyImageStep1 = async (img: GroupImage) => {
    const ok = await copyPureImage(img);
    if (ok) {
      setCopiedStep((s) => ({ ...s, [img.key]: 'image' }));
      flash(
        img.key,
        '✔ 1º Foto copiada! Dê Ctrl+V no WhatsApp. Em seguida, clique no botão verde "2. Copiar Legenda" abaixo!',
      );
    } else {
      downloadImage(img);
      flash(img.key, 'Navegador não permitiu copiar diretamente — a imagem foi baixada.');
    }
  };

  // Passo 2: Copiar Texto da Legenda
  const onCopyTextStep2 = async (img: GroupImage) => {
    const groupItems =
      img.items && img.items.length > 0
        ? img.items
        : items.filter((it) => it.grupo === img.grupo && it.embalagem === img.embalagem);
    const text = formatGroupWhatsAppText(img.grupo, img.embalagem, groupItems);
    const ok = await copyPureText(text);
    if (ok) {
      setCopiedStep((s) => ({ ...s, [img.key]: 'text' }));
      flash(
        img.key,
        '✔ 2º Legenda copiada! No WhatsApp, clique em "Digite uma mensagem", dê Ctrl+V e aperte Enviar!',
      );
    } else {
      flash(img.key, 'Erro ao copiar legenda.');
    }
  };

  // Opção rápida: Abrir no WhatsApp Web com o texto pré-digitado
  const onOpenWhatsAppWeb = async (img: GroupImage) => {
    flash(img.key, '⏳ Abrindo WhatsApp Web com o texto preenchido e foto copiada...');
    await openWhatsAppWithGroup(img, items);
    flash(
      img.key,
      '✔ WhatsApp aberto! A legenda já foi digitada. Agora basta dar Ctrl+V na conversa para colar a foto!',
    );
  };

  // Compartilhamento individual nativo (celular / sistemas compatíveis)
  const onShareGroup = async (img: GroupImage) => {
    const res = await shareSingleGroup(img, items);
    if (res === 'ok') {
      flash(img.key, '✔ Enviado com sucesso!');
    } else if (res === 'cancelled') {
      flash(img.key, 'Envio cancelado.');
    } else {
      // Fallback para PC
      await onOpenWhatsAppWeb(img);
    }
  };

  const onDownloadAll = async () => {
    if (!images) return;
    for (const img of images) {
      downloadImage(img);
      await new Promise((r) => setTimeout(r, 350));
    }
  };

  const onDownloadZip = async () => {
    if (!images || images.length === 0) return;
    setInfo('⏳ Compactando todas as imagens em ZIP...');
    try {
      const zip = new JSZip();
      for (const img of images) {
        zip.file(img.fileName, img.blob);
      }
      const content = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(content);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'estoque_por_grupos.zip';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setInfo('✔ Arquivo ZIP baixado com sucesso!');
    } catch (e) {
      setInfo('Erro ao gerar ZIP: ' + (e as Error).message);
    }
  };

  const sendBatch = async (batches: File[][], idx: number) => {
    const r = await shareFiles(batches[idx]);
    if (r === 'ok') {
      if (idx + 1 < batches.length) {
        setQueue({ batches, next: idx + 1 });
        setInfo('');
      } else {
        setQueue(null);
        setInfo('✔ Todas as imagens foram enviadas.');
      }
    } else if (r === 'cancelled') {
      setQueue({ batches, next: idx });
      setInfo('Envio cancelado. Toque em "Enviar" para continuar de onde parou.');
    } else {
      setQueue(null);
      setInfo('O compartilhamento direto de múltiplos arquivos é voltado para celulares. No computador, use o botão verde "🚀 WhatsApp c/ Legenda" ou "📦 Baixar ZIP".');
    }
  };

  const onShareAll = () => {
    if (!images || images.length === 0) return;
    const files = imagesToFiles(images);
    const size = findShareBatchSize(files);
    if (size === 0) {
      setInfo('⚠️ O compartilhamento automático em lote só funciona em celulares (Android/iOS). No computador, use "📦 Baixar ZIP" ou o botão "🚀 WhatsApp c/ Legenda" em cada categoria.');
      return;
    }
    void sendBatch(chunk(files, size), 0);
  };

  // Drag-and-Drop de Card em Card para mesclar grupos/embalagens diretamente nas imagens
  const handleCardDragStart = (e: React.DragEvent, img: GroupImage) => {
    if (!ctrl) return;
    if ((e.target as HTMLElement).closest('button, input, label, select, textarea')) {
      e.preventDefault();
      return;
    }
    draggingCardRef.current = img;
    e.dataTransfer.setData('text/plain', 'card:' + img.key);
    e.dataTransfer.effectAllowed = 'move';
    requestAnimationFrame(() => {
      if (draggingCardRef.current?.key === img.key) {
        setDraggingCardKey(img.key);
      }
    });
  };

  const handleCardDragOver = (e: React.DragEvent, targetImg: GroupImage) => {
    const src = draggingCardRef.current;
    if (!ctrl || !src || src.key === targetImg.key) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    if (dragOverCardKey !== targetImg.key) {
      setDragOverCardKey(targetImg.key);
    }
  };

  const handleCardDrop = (e: React.DragEvent, targetImg: GroupImage) => {
    e.preventDefault();
    e.stopPropagation();
    const dtRaw = e.dataTransfer?.getData('text/plain') || '';
    const dtKey = dtRaw.startsWith('card:') ? dtRaw.slice(5) : '';
    const src = draggingCardRef.current || (dtKey && images ? images.find((x) => x.key === dtKey) || null : null);
    setDraggingCardKey(null);
    setDragOverCardKey(null);
    draggingCardRef.current = null;

    if (!ctrl || !src || src.key === targetImg.key) return;

    if (!askNameOnCardDrop) {
      setImages((prev) => (prev ? prev.filter((x) => x.key !== src.key) : prev));
      ctrl.mergeGroupEmbPair(
        src.grupo,
        src.embalagem,
        targetImg.grupo,
        targetImg.embalagem,
        targetImg.grupo,
        targetImg.embalagem,
      );
      setInfo(`✔ "${src.grupo} · ${src.embalagem}" mesclado em "${targetImg.grupo} · ${targetImg.embalagem}"!`);
    } else {
      setCardMergePrompt({
        sourceGrupo: src.grupo,
        sourceEmb: src.embalagem,
        sourceCount: src.count,
        targetGrupo: targetImg.grupo,
        targetEmb: targetImg.embalagem,
        targetCount: targetImg.count,
        choice: 'target',
        customGrupo: targetImg.grupo,
        customEmb: targetImg.embalagem,
      });
    }
  };

  const handleConfirmCardMerge = () => {
    if (!ctrl || !cardMergePrompt) return;
    let fG = cardMergePrompt.targetGrupo;
    let fE = cardMergePrompt.targetEmb;
    if (cardMergePrompt.choice === 'source') {
      fG = cardMergePrompt.sourceGrupo;
      fE = cardMergePrompt.sourceEmb;
    } else if (cardMergePrompt.choice === 'custom') {
      fG = cardMergePrompt.customGrupo.trim().toUpperCase() || cardMergePrompt.targetGrupo;
      fE = cardMergePrompt.customEmb.trim().toUpperCase() || cardMergePrompt.targetEmb;
    }
    ctrl.mergeGroupEmbPair(
      cardMergePrompt.sourceGrupo,
      cardMergePrompt.sourceEmb,
      cardMergePrompt.targetGrupo,
      cardMergePrompt.targetEmb,
      fG,
      fE,
    );
    setInfo(`✔ Cards unidos em "${fG} · ${fE}"!`);
    setCardMergePrompt(null);
  };

  return (
    <div className="img-modal-backdrop img-modal-backdrop-fullscreen" onClick={onClose}>
      <div className="img-modal img-modal-fullscreen" onClick={(e) => e.stopPropagation()}>
        <div className="img-modal-head">
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
            <strong>
              📷 Imagens por Padrão de Exportação {images ? `(${images.length})` : ''}
            </strong>
            {generating && images && (
              <span style={{ fontSize: '12px', color: '#0369a1', fontWeight: 600 }}>⏳ Atualizando...</span>
            )}
          </div>

          <div className="img-modal-head-actions">
            {ctrl && (
              <>
                <button
                  type="button"
                  className={'btn-organizer' + (showOrganizer ? ' active' : '')}
                  onClick={() => setShowOrganizer((v) => !v)}
                  title="Abrir painel para organizar e mesclar grupos inteiros ou embalagens"
                >
                  🔀 Organizar Grupos
                </button>
                <button
                  type="button"
                  disabled={!ctrl.canUndoCategoryChange()}
                  onClick={() => {
                    ctrl.undoLastCategoryChange();
                    setInfo('↩️ Última mesclagem desfeita!');
                  }}
                  title="Desfazer última mesclagem ou alteração de grupo"
                >
                  ↩️ Desfazer
                </button>
              </>
            )}
            <button onClick={onShareAll} disabled={!images} title="Compartilhar lote (apenas celulares)">📤 Compartilhar lote</button>
            <button onClick={onDownloadZip} disabled={!images} style={{ backgroundColor: '#1d4ed8', color: '#fff', borderColor: '#1e40af' }} title="Baixar todas as imagens compactadas em um arquivo ZIP">📦 Baixar ZIP</button>
            <button onClick={onDownloadAll} disabled={!images}>⬇ Baixar todas</button>
            <button onClick={onClose} style={{ fontWeight: 700 }}>✕ Fechar</button>
          </div>
        </div>

        {/* Painel de Organização de Grupos / Embalagens via Drag & Drop */}
        {ctrl && showOrganizer && (
          <GroupOrganizerBar ctrl={ctrl} compact={true} onClose={() => setShowOrganizer(false)} />
        )}

        {/* Guia de Envio para WhatsApp + Dica de Arrastar Cards para Mesclar */}
        <div className="img-modal-guide">
          <div style={{ flex: '1 1 540px' }}>
            <div style={{ fontWeight: 700, marginBottom: '2px', display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
              <span>💡</span>
              <span>Envie no WhatsApp com descrição, ou arraste um card pelo <strong>⋮⋮</strong> para dentro de outro card para mesclar grupos/embalagens!</span>
            </div>
            <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap', marginTop: '4px' }}>
              <span>
                <strong>Opção A (Rápida no PC):</strong> <span style={{ backgroundColor: '#059669', color: '#fff', padding: '1px 6px', borderRadius: '3px', fontWeight: 600 }}>🚀 WhatsApp c/ Legenda</span> + <strong>Ctrl+V</strong>.
              </span>
              <span>
                <strong>Opção B:</strong> <strong>📋 1. Copiar Foto</strong> (Ctrl+V) → <strong style={{ color: '#047857' }}>📝 2. Copiar Legenda</strong> (Ctrl+V).
              </span>
            </div>
          </div>

          {ctrl && (
            <label className="exp-organizer-toggle" title="Quando marcado, pergunta qual nome manter ao arrastar um card dentro de outro">
              <input
                type="checkbox"
                checked={askNameOnCardDrop}
                onChange={(e) => setAskNameOnCardDrop(e.target.checked)}
              />
              <span>Escolher nome ao arrastar card</span>
            </label>
          )}
        </div>

        {info && <div className="img-modal-info">{info}</div>}
        {queue && (
          <div className="img-modal-info img-modal-queue">
            <span>
              Lote {queue.next + 1} de {queue.batches.length} ({queue.batches[queue.next].length} imagens).
              Escolha o <b>mesmo grupo/contato</b> do WhatsApp.
            </span>
            <button onClick={() => sendBatch(queue.batches, queue.next)}>
              📤 Enviar lote {queue.next + 1}/{queue.batches.length}
            </button>
          </div>
        )}

        <div className={'img-modal-body' + (draggingCardKey ? ' is-card-dragging-active' : '')}>
          {!images && <p>Gerando imagens…</p>}
          {images?.length === 0 && <p>Nenhum produto nos filtros atuais.</p>}
          {images?.map((img) => {
            const step = copiedStep[img.key];
            const isDragging = draggingCardKey === img.key;
            const isDragOver = dragOverCardKey === img.key && draggingCardKey !== img.key;

            const isEditing = editingCardKey === img.key;

            return (
              <div
                className={`img-card ${isDragging ? 'is-card-dragging' : ''} ${isDragOver ? 'is-card-drag-over' : ''}`}
                key={img.key}
                draggable={!!ctrl && !img.isPreset && !isEditing}
                onDragStart={(e) => handleCardDragStart(e, img)}
                onDragEnd={() => {
                  setDraggingCardKey(null);
                  setDragOverCardKey(null);
                  draggingCardRef.current = null;
                }}
                onDragEnter={(e) => handleCardDragOver(e, img)}
                onDragOver={(e) => handleCardDragOver(e, img)}
                onDragLeave={(e) => {
                  if (e.currentTarget.contains(e.relatedTarget as Node)) return;
                  if (dragOverCardKey === img.key) setDragOverCardKey(null);
                }}
                onDrop={(e) => handleCardDrop(e, img)}
              >
                <div className="img-card-head">
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                    {ctrl && !img.isPreset && (
                      <span
                        className="img-card-drag-grip"
                        title={`Arraste "${img.grupo} · ${img.embalagem}" para dentro de outro card para mesclar`}
                      >
                        ⋮⋮
                      </span>
                    )}

                    {ctrl && isEditing ? (
                      <div
                        className="img-card-inline-edit"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={editGrupo}
                          placeholder="GRUPO"
                          aria-label="Grupo"
                          onChange={(e) => setEditGrupo(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') commitEditCard(img);
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCardKey(null);
                            }
                          }}
                        />
                        <span className="img-card-inline-sep">·</span>
                        <input
                          type="text"
                          value={editEmb}
                          placeholder="EMBALAGEM"
                          aria-label="Embalagem"
                          onChange={(e) => setEditEmb(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') commitEditCard(img);
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCardKey(null);
                            }
                          }}
                        />
                        <button
                          type="button"
                          className="img-card-inline-save"
                          onClick={() => commitEditCard(img)}
                          title="Salvar alteração (também altera a imagem)"
                        >
                          ✔ Salvar
                        </button>
                        <button
                          type="button"
                          className="img-card-inline-cancel"
                          onClick={() => setEditingCardKey(null)}
                          title="Cancelar"
                        >
                          ✕
                        </button>
                      </div>
                    ) : (
                      <>
                        {ctrl && !img.isPreset ? (
                          <button
                            type="button"
                            className="img-card-title-editable"
                            draggable={false}
                            onClick={(e) => {
                              e.stopPropagation();
                              startEditCard(img);
                            }}
                            title="Clique para editar Grupo e Embalagem"
                          >
                            <span>{img.grupo} · {img.embalagem}</span>
                            <span className="img-card-edit-icon">✏️</span>
                          </button>
                        ) : (
                          <span style={{ fontSize: '14px', fontWeight: 700, color: '#0f172a' }}>
                            {img.isPreset ? `${img.order}. ${img.legenda}` : `${img.grupo} · ${img.embalagem}`}
                          </span>
                        )}
                        <span style={{ fontSize: '12px', color: '#64748b' }}>
                          ({img.count} itens)
                        </span>
                      </>
                    )}

                    {isDragOver && draggingCardRef.current && (
                      <span className="exp-org-drop-hint">
                        📥 Solte para juntar {draggingCardRef.current.grupo} · {draggingCardRef.current.embalagem} aqui
                      </span>
                    )}
                  </div>

                  <div className="img-card-actions" draggable={false}>
                    {/* Botão A: Abrir WhatsApp Web com texto digitado */}
                    <button
                      onClick={() => onOpenWhatsAppWeb(img)}
                      style={{
                        backgroundColor: '#059669',
                        color: '#fff',
                        border: 'none',
                        padding: '6px 10px',
                        borderRadius: '4px',
                        cursor: 'pointer',
                        fontWeight: 600,
                        fontSize: '12px',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '4px',
                      }}
                      title="Abre o WhatsApp Web com o texto já digitado e a imagem copiada pronta para Ctrl+V"
                    >
                      <span>🚀</span> WhatsApp c/ Legenda
                    </button>

                    {/* Botão B1: Copiar Imagem */}
                    <button
                      onClick={() => onCopyImageStep1(img)}
                      style={{
                        padding: '5px 9px',
                        fontSize: '12px',
                        fontWeight: 600,
                        backgroundColor: step === 'image' ? '#dcfce7' : '#ffffff',
                        borderColor: step === 'image' ? '#86efac' : '#cbd5e1',
                      }}
                      title="1º Passo: Copia a imagem da tabela para colar no chat (Ctrl+V)"
                    >
                      {step === 'image' ? '✔ 1. Foto Copiada' : '📋 1. Copiar Foto'}
                    </button>

                    {/* Botão B2: Copiar Legenda */}
                    <button
                      onClick={() => onCopyTextStep2(img)}
                      style={{
                        backgroundColor: step === 'image' ? '#16a34a' : '#f1f5f9',
                        color: step === 'image' ? '#ffffff' : '#334155',
                        border: step === 'image' ? '1px solid #15803d' : '1px solid #cbd5e1',
                        padding: '5px 9px',
                        borderRadius: '4px',
                        cursor: 'pointer',
                        fontWeight: 700,
                        fontSize: '12px',
                        boxShadow: step === 'image' ? '0 0 0 2px #86efac' : 'none',
                      }}
                      title="2º Passo: Copia as descrições dos produtos para colar no campo 'Digite uma mensagem' do WhatsApp"
                    >
                      📝 2. Copiar Legenda (Texto)
                    </button>

                    {/* Compartilhar Nativo */}
                    <button
                      onClick={() => onShareGroup(img)}
                      title="Compartilhar foto + legenda direto no celular ou app nativo"
                      style={{ padding: '5px 8px', fontSize: '12px' }}
                    >
                      📤 Compartilhar
                    </button>

                    {/* Baixar PNG */}
                    <button
                      onClick={() => downloadImage(img)}
                      title="Baixar imagem PNG no computador"
                      style={{ padding: '5px 8px', fontSize: '12px' }}
                    >
                      ⬇ Baixar
                    </button>
                  </div>
                </div>

                {msg[img.key] && (
                  <div
                    style={{
                      margin: '6px 0',
                      padding: '6px 10px',
                      borderRadius: '4px',
                      backgroundColor: '#fef3c7',
                      color: '#92400e',
                      fontSize: '12px',
                      fontWeight: 600,
                    }}
                  >
                    {msg[img.key]}
                  </div>
                )}

                <div className="img-card-preview">
                  <img
                    src={img.url}
                    draggable={false}
                    style={{ width: img.width, maxWidth: '100%' }}
                    alt={`${img.grupo} ${img.embalagem}`}
                  />
                </div>
              </div>
            );
          })}
        </div>

        {/* Modal de Escolha de Nome ao Mesclar Cards */}
        {cardMergePrompt && (
          <div className="exp-org-merge-modal-backdrop" onClick={() => setCardMergePrompt(null)}>
            <div className="exp-org-merge-modal" onClick={(e) => e.stopPropagation()}>
              <h4>
                🔀 Unir "{cardMergePrompt.sourceGrupo} · {cardMergePrompt.sourceEmb}" com "{cardMergePrompt.targetGrupo} · {cardMergePrompt.targetEmb}"
              </h4>
              <p className="exp-org-merge-desc">
                Total combinado: <strong>{cardMergePrompt.sourceCount + cardMergePrompt.targetCount} itens</strong>. Escolha o Grupo e Embalagem finais:
              </p>
              <div className="exp-org-merge-options">
                <label>
                  <input
                    type="radio"
                    checked={cardMergePrompt.choice === 'target'}
                    onChange={() => setCardMergePrompt({ ...cardMergePrompt, choice: 'target' })}
                  />
                  <span>Manter destino: <strong>{cardMergePrompt.targetGrupo} · {cardMergePrompt.targetEmb}</strong></span>
                </label>
                <label>
                  <input
                    type="radio"
                    checked={cardMergePrompt.choice === 'source'}
                    onChange={() => setCardMergePrompt({ ...cardMergePrompt, choice: 'source' })}
                  />
                  <span>Manter origem: <strong>{cardMergePrompt.sourceGrupo} · {cardMergePrompt.sourceEmb}</strong></span>
                </label>
                <label>
                  <input
                    type="radio"
                    checked={cardMergePrompt.choice === 'custom'}
                    onChange={() => setCardMergePrompt({ ...cardMergePrompt, choice: 'custom' })}
                  />
                  <span>Definir nome personalizado:</span>
                </label>
                {cardMergePrompt.choice === 'custom' && (
                  <div style={{ display: 'flex', gap: '8px', paddingLeft: '22px' }}>
                    <input
                      type="text"
                      placeholder="GRUPO"
                      className="exp-org-merge-input"
                      style={{ marginLeft: 0 }}
                      value={cardMergePrompt.customGrupo}
                      onChange={(e) => setCardMergePrompt({ ...cardMergePrompt, customGrupo: e.target.value })}
                    />
                    <input
                      type="text"
                      placeholder="EMBALAGEM"
                      className="exp-org-merge-input"
                      style={{ marginLeft: 0 }}
                      value={cardMergePrompt.customEmb}
                      onChange={(e) => setCardMergePrompt({ ...cardMergePrompt, customEmb: e.target.value })}
                    />
                  </div>
                )}
              </div>
              <div className="exp-org-merge-actions">
                <button type="button" onClick={() => setCardMergePrompt(null)}>
                  Cancelar
                </button>
                <button type="button" className="primary" onClick={handleConfirmCardMerge}>
                  ✔ Confirmar União
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
