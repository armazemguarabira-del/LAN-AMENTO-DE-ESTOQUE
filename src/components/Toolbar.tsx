import type { SpreadsheetController } from '../lib/controller';
import type { UiState } from '../types';

interface Props {
  ctrl: SpreadsheetController;
  ui: UiState;
}

/** Barra superior: título, caixa de nome, barra de fórmulas, status do motor e botões contextuais por aba. */
export function Toolbar({ ctrl, ui }: Props) {
  const curName = (ui.curSheetName || ctrl.cur?.name || '').trim();
  const cleanName = curName.replace(/\s+/g, '');
  const is020502 = cleanName === '02.05.02';
  const is020304 = cleanName === '02.03.04';
  const is030519 = cleanName === '03.0519' || cleanName === '03.05.19' || cleanName.replace(/\./g, '') === '030519';

  return (
    <div className="top">
      <b>LANÇAMENTO DE ESTOQUE</b>
      <input
        className="nb"
        value={ui.nb}
        spellCheck={false}
        onChange={(e) => ctrl.setNb(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') ctrl.gotoRange(ui.nb);
        }}
      />
      <span>ƒx</span>
      <input
        className="fx"
        value={ui.fx}
        spellCheck={false}
        autoComplete="off"
        onChange={(e) => ctrl.setFx(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') ctrl.submitFx();
          else if (e.key === 'Escape') ctrl.cancelFx();
        }}
      />
      <button
        type="button"
        className="btn-undo"
        disabled={!ui.canUndo}
        title="Desfazer última alteração (Ctrl+Z)"
        onMouseDown={(e) => e.preventDefault()}
        onClick={(e) => {
          e.preventDefault();
          ctrl.undo();
        }}
      >
        ↩ Desfazer <span className="btn-kbd">Ctrl+Z</span>
      </button>
      <button
        type="button"
        className={'btn-save' + (ui.hasUnsaved ? ' has-unsaved' : '')}
        disabled={!!ui.saving}
        title="Salvar todas as alterações feitas (Ctrl+S)"
        onMouseDown={(e) => e.preventDefault()}
        onClick={(e) => {
          e.preventDefault();
          void ctrl.saveChanges();
        }}
      >
        {ui.saving ? '⏳ Salvando…' : ui.hasUnsaved ? '💾 Salvar*' : '💾 Salvar'}{' '}
        <span className="btn-kbd">Ctrl+S</span>
      </button>
      <span className={'badge' + (ui.badge.ok ? ' ok' : '')}>{ui.badge.text}</span>

      {/* Botões exibidos APENAS na aba 02.05.02 */}
      {is020502 && (
        <>
          <button
            type="button"
            className="btn-success"
            title="Importar dados para a aba 02.05.02"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.triggerImport('02.05.02');
            }}
          >
            ⬇ Importar 02.05.02
          </button>
          <button
            type="button"
            className="btn-danger"
            title="Apagar dados da aba 02.05.02"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.apagarAba('02.05.02');
            }}
          >
            🗑 Apagar 02.05.02
          </button>
        </>
      )}

      {/* Botões exibidos APENAS na aba 02.03.04 */}
      {is020304 && (
        <>
          <button
            type="button"
            className="btn-success"
            title="Importar dados para a aba 02.03.04"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.triggerImport('02.03.04');
            }}
          >
            ⬇ Importar 02.03.04
          </button>
          <button
            type="button"
            className="btn-danger"
            title="Apagar dados da aba 02.03.04"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.apagarAba('02.03.04');
            }}
          >
            🗑 Apagar 02.03.04
          </button>
        </>
      )}

      {/* Botões exibidos APENAS na aba 03.0519 */}
      {is030519 && (
        <>
          <button
            type="button"
            className="btn-success"
            title="Importar dados para a aba 03.05.19"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.triggerImport('03.0519');
            }}
          >
            ⬇ Importar 03.05.19
          </button>
          <button
            type="button"
            className="btn-danger"
            title="Apagar dados da aba 03.05.19"
            onClick={(e) => {
              e.preventDefault();
              void ctrl.apagarAba('03.0519');
            }}
          >
            🗑 Apagar 03.05.19
          </button>
        </>
      )}
    </div>
  );
}
