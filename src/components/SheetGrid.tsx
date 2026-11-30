import { memo, useEffect, useLayoutEffect, useRef } from 'react';
import type { CSSProperties } from 'react';
import type { SpreadsheetController } from '../lib/controller';
import { paintSheet } from '../lib/renderer';
import type { EditState } from '../types';

interface Props {
  ctrl: SpreadsheetController;
  curIndex: number;
  edit: EditState | null;
}

/** Área da planilha: canvas + camada de desenhos/imagens + área de rolagem + editor de célula. */
export const SheetGrid = memo(function SheetGrid({ ctrl, curIndex, edit }: Props) {
  const stageRef = useRef<HTMLDivElement>(null);
  const cvRef = useRef<HTMLCanvasElement>(null);
  const vpRef = useRef<HTMLDivElement>(null);
  const spRef = useRef<HTMLDivElement>(null);
  const ovRef = useRef<HTMLDivElement>(null);
  const edRef = useRef<HTMLInputElement>(null);
  const dragging = useRef(false);

  // ---------- ganchos que o controlador usa para falar com o DOM ----------
  useLayoutEffect(() => {
    ctrl.hooks = {
      paint: () => {
        const ctx = cvRef.current?.getContext('2d');
        if (ctx) paintSheet(ctx, ctrl);
      },
      layout: () => {
        const sp = spRef.current;
        if (!sp) return;
        const [w, h] = ctrl.scrollSize();
        sp.style.width = (Number.isFinite(w) ? Math.max(w, 1) : 1) + 'px';
        sp.style.height = (Number.isFinite(h) ? Math.max(h, 1) : 1) + 'px';
      },
      scrollTo: (left, top) => {
        const vp = vpRef.current;
        if (!vp) return;
        if (left != null) vp.scrollLeft = left;
        if (top != null) vp.scrollTop = top;
      },
      resetScroll: () => {
        const vp = vpRef.current;
        if (vp) {
          vp.scrollLeft = 0;
          vp.scrollTop = 0;
        }
        if (ovRef.current) ovRef.current.style.transform = 'none';
      },
      focusGrid: () => vpRef.current?.focus({ preventScroll: true }),
      getEditValue: () => edRef.current?.value ?? '',
    };
  }, [ctrl]);

  // ---------- tamanho do canvas ----------
  useEffect(() => {
    const stage = stageRef.current!;
    const cv = cvRef.current!;
    const resize = () => {
      const r = stage.getBoundingClientRect();
      const W = Math.max(1, Math.floor(r.width) || 1);
      const H = Math.max(1, Math.floor(r.height) || 1);
      const dpr = window.devicePixelRatio || 1;
      cv.width = W * dpr;
      cv.height = H * dpr;
      cv.style.width = W + 'px';
      cv.style.height = H + 'px';
      ctrl.setViewport(W, H, dpr);
    };
    resize();
    window.addEventListener('resize', resize);
    const ro = new ResizeObserver(resize);
    ro.observe(stage);
    return () => {
      window.removeEventListener('resize', resize);
      ro.disconnect();
    };
  }, [ctrl]);

  // ---------- arrastar para selecionar ----------
  const hitFromEvent = (e: { clientX: number; clientY: number }): [number, number] | null => {
    const vp = vpRef.current;
    if (!vp || !ctrl.cur) return null;
    const r = vp.getBoundingClientRect();
    const x = e.clientX - r.left;
    const y = e.clientY - r.top;
    if (x > vp.clientWidth || y > vp.clientHeight) return null;
    return ctrl.hit(x, y);
  };

  useEffect(() => {
    const move = (e: MouseEvent) => {
      if (!dragging.current) return;
      const h = hitFromEvent(e);
      if (h) ctrl.pointerMove(h[0], h[1]);
    };
    const up = () => (dragging.current = false);
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ctrl]);

  // ---------- copiar / recortar / colar ----------
  useEffect(() => {
    const skip = () => ctrl.editing || document.activeElement instanceof HTMLInputElement;
    const copy = (e: ClipboardEvent) => {
      if (skip() || !ctrl.cur) return;
      e.clipboardData?.setData('text/plain', ctrl.toTsv());
      e.preventDefault();
    };
    const cut = (e: ClipboardEvent) => {
      if (skip() || !ctrl.cur) return;
      e.clipboardData?.setData('text/plain', ctrl.toTsv());
      e.preventDefault();
      ctrl.clearSel();
    };
    const paste = (e: ClipboardEvent) => {
      if (skip() || !ctrl.cur) return;
      const tx = e.clipboardData?.getData('text/plain');
      if (!tx) return;
      e.preventDefault();
      ctrl.pasteText(tx);
    };
    document.addEventListener('copy', copy);
    document.addEventListener('cut', cut);
    document.addEventListener('paste', paste);
    return () => {
      document.removeEventListener('copy', copy);
      document.removeEventListener('cut', cut);
      document.removeEventListener('paste', paste);
    };
  }, [ctrl]);

  // ---------- foco no editor de célula ----------
  useEffect(() => {
    const ed = edRef.current;
    if (!edit || !ed) return;
    ed.focus();
    if (edit.selectAll) {
      ed.select();
    } else {
      const len = ed.value.length;
      ed.setSelectionRange(len, len);
    }
    // só quando um novo editor é aberto
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [edit?.nonce]);

  // ---------- eventos da área de rolagem ----------
  const onMouseDown = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    const h = hitFromEvent(e);
    if (!h) return;
    ctrl.pointerDown(h[0], h[1], e.shiftKey);
    dragging.current = true;
    vpRef.current?.focus({ preventScroll: true });
    e.preventDefault();
  };

  const onDoubleClick = (e: React.MouseEvent) => {
    const h = hitFromEvent(e);
    if (h && h[0] > 0 && h[1] > 0) ctrl.startEdit();
  };

  const onScroll = () => {
    const vp = vpRef.current!;
    ctrl.setScroll(vp.scrollLeft, vp.scrollTop);
    if (ovRef.current) ovRef.current.style.transform = `translate(${-vp.scrollLeft}px,${-vp.scrollTop}px)`;
    if (ctrl.editing) ctrl.refreshEditPosition();
  };

  const onKeyDown = (e: React.KeyboardEvent) => {
    if (ctrl.editing || !ctrl.cur) return;
    const k = e.key;
    const m = e.ctrlKey || e.metaKey;
    if (m && /^[cvxazs]$/i.test(k)) {
      if (k.toLowerCase() === 'a') {
        ctrl.selectAll();
        e.preventDefault();
      } else if (k.toLowerCase() === 'z' && !e.shiftKey) {
        ctrl.undo();
        e.preventDefault();
        e.stopPropagation();
      } else if (k.toLowerCase() === 's' && !e.shiftKey) {
        void ctrl.saveChanges();
        e.preventDefault();
        e.stopPropagation();
      }
      return;
    }
    if (m && k === 'Home') {
      ctrl.goHome();
      e.preventDefault();
      return;
    }
    if (m && k === 'End') {
      ctrl.goEnd();
      e.preventDefault();
      return;
    }
    const nav: Record<string, [number, number]> = {
      ArrowDown: [1, 0],
      ArrowUp: [-1, 0],
      ArrowRight: [0, 1],
      ArrowLeft: [0, -1],
      PageDown: [20, 0],
      PageUp: [-20, 0],
      Enter: [e.shiftKey ? -1 : 1, 0],
      Tab: [0, e.shiftKey ? -1 : 1],
    };
    const d = nav[k];
    if (d) {
      ctrl.move(d[0], d[1], e.shiftKey && (k[0] === 'A' || k[0] === 'P'));
      e.preventDefault();
      return;
    }
    if (k === 'F2') {
      ctrl.startEdit();
      e.preventDefault();
      return;
    }
    if (k === 'Delete' || k === 'Backspace') {
      ctrl.clearSel();
      e.preventDefault();
      return;
    }
    if (k.length === 1 && !m && !e.altKey) {
      ctrl.startEdit(k);
      e.preventDefault();
    }
  };

  const onEditKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 's') {
      e.preventDefault();
      e.stopPropagation();
      void ctrl.saveChanges();
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      ctrl.commit(e.currentTarget.value);
      ctrl.move(e.shiftKey ? -1 : 1, 0);
      ctrl.hooks.focusGrid();
    } else if (e.key === 'Tab') {
      e.preventDefault();
      ctrl.commit(e.currentTarget.value);
      ctrl.move(0, e.shiftKey ? -1 : 1);
      ctrl.hooks.focusGrid();
    } else if (e.key === 'Escape') {
      ctrl.cancelEdit();
    }
  };

  // ---------- desenhos / imagens da aba (ex.: aba AJUDA) ----------
  const sheet = curIndex >= 0 ? ctrl.sheets[curIndex] : null;
  const drawings = (sheet?.dr || []).map((d, i) => {
    const getX = (col: number) => {
      if (sheet?.X && col < sheet.X.length && Number.isFinite(sheet.X[col])) return sheet.X[col];
      const last = (sheet?.X?.length || 1) - 1;
      const lastX = sheet?.X && Number.isFinite(sheet.X[last]) ? sheet.X[last] : 0;
      return lastX + Math.max(0, col - last) * (sheet?.dcw || 64);
    };
    const getY = (row: number) => {
      if (sheet?.Y && row < sheet.Y.length && Number.isFinite(sheet.Y[row])) return sheet.Y[row];
      const last = (sheet?.Y?.length || 1) - 1;
      const lastY = sheet?.Y && Number.isFinite(sheet.Y[last]) ? sheet.Y[last] : 0;
      return lastY + Math.max(0, row - last) * (sheet?.drh || 20);
    };

    let x = getX((d.f?.[0] ?? 0) + 1) + (Number.isFinite(d.f?.[1]) ? (d.f[1] || 0) / 9525 : 0);
    let y = getY((d.f?.[2] ?? 0) + 1) + (Number.isFinite(d.f?.[3]) ? (d.f[3] || 0) / 9525 : 0);
    let w = 0;
    let h = 0;
    if (d.t) {
      const rightX = getX((d.t[0] ?? 0) + 1) + (Number.isFinite(d.t[1]) ? (d.t[1] || 0) / 9525 : 0);
      const bottomY = getY((d.t[2] ?? 0) + 1) + (Number.isFinite(d.t[3]) ? (d.t[3] || 0) / 9525 : 0);
      w = rightX - x;
      h = bottomY - y;
    } else if (d.ext) {
      w = (d.ext[0] || 0) / 9525;
      h = (d.ext[1] || 0) / 9525;
    }
    if (!Number.isFinite(x)) x = 0;
    if (!Number.isFinite(y)) y = 0;
    if (!Number.isFinite(w) || w < 2) w = 2;
    if (!Number.isFinite(h) || h < 2) h = 2;

    const base: CSSProperties = { left: Math.round(x), top: Math.round(y), width: Math.round(w), height: Math.round(h) };
    if (d.img) return <img key={i} src={d.img} style={base} alt="" />;
    const style: CSSProperties = {
      ...base,
      background: d.fill,
      border: d.ln ? '2px solid ' + d.ln : undefined,
      borderRadius: d.geom === 'roundRect' ? 14 : undefined,
      color: d.fc,
      fontSize: d.sz + 'pt',
      fontWeight: d.b ? 700 : 400,
      display: 'flex',
      flexDirection: 'column',
      justifyContent: 'center',
      alignItems: d.geom === 'roundRect' ? 'center' : 'flex-start',
      whiteSpace: 'pre-wrap',
      overflow: 'hidden',
    };
    return (
      <div key={i} style={style}>
        {(d.tx || []).join('\n').replace(/^\n+|\n+$/g, '')}
      </div>
    );
  });

  return (
    <div className="stage" ref={stageRef}>
      <canvas className="cv" ref={cvRef} />
      <div className="ovw">
        <div className="ov" ref={ovRef}>
          {drawings}
        </div>
      </div>
      <div
        className="vp"
        ref={vpRef}
        tabIndex={0}
        onMouseDown={onMouseDown}
        onDoubleClick={onDoubleClick}
        onScroll={onScroll}
        onKeyDown={onKeyDown}
      >
        <div className="sp" ref={spRef} />
      </div>
      {edit && (
        <input
          key={edit.nonce}
          className="ed"
          ref={edRef}
          value={edit.value}
          onChange={(e) => ctrl.setEditValue(e.target.value)}
          onBlur={(e) => {
            ctrl.commit(e.target.value);
          }}
          spellCheck={false}
          autoComplete="off"
          style={{
            left: Number.isFinite(edit.left) ? edit.left : 0,
            top: Number.isFinite(edit.top) ? edit.top : 0,
            width: Number.isFinite(edit.width) && edit.width > 0 ? edit.width : 80,
            height: Number.isFinite(edit.height) && edit.height > 0 ? edit.height : 22,
          }}
          onKeyDown={onEditKeyDown}
        />
      )}
    </div>
  );
});
