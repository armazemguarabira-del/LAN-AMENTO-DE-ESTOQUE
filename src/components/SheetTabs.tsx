import type { SpreadsheetController } from '../lib/controller';
import type { TabInfo } from '../types';

interface Props {
  ctrl: SpreadsheetController;
  tabs: TabInfo[];
  curIndex: number;
  showHid: boolean;
}

export function SheetTabs({ ctrl, tabs, curIndex, showHid }: Props) {
  return (
    <div className="tabs">
      {tabs.map((t) => (
        <div
          key={t.index}
          className={'tb' + (t.index === curIndex ? ' on' : '') + (t.hidden ? ' hid' : '')}
          style={t.color ? { borderTopColor: t.color } : undefined}
          onClick={() => ctrl.pickIndex(t.index)}
        >
          {t.name}
        </div>
      ))}
      <button className="toggle-hidden" onClick={() => ctrl.toggleHidden()}>
        {showHid ? 'ocultar abas ocultas' : '👁 mostrar abas ocultas'}
      </button>
    </div>
  );
}
