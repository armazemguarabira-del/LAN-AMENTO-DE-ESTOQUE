import { useEffect, useMemo, useSyncExternalStore } from 'react';
import { SheetGrid } from './components/SheetGrid';
import { SheetTabs } from './components/SheetTabs';
import { StatusBar } from './components/StatusBar';
import { Toolbar } from './components/Toolbar';
import { ExportToolbar } from './components/ExportToolbar';
import { ExportTableView } from './components/ExportTableView';
import { FaltaRiscoView } from './components/FaltaRiscoView';
import { SpreadsheetController } from './lib/controller';

export default function App() {
  const ctrl = useMemo(() => new SpreadsheetController(), []);
  const ui = useSyncExternalStore(ctrl.subscribe, ctrl.getSnapshot);

  useEffect(() => {
    void ctrl.init();
  }, [ctrl]);

  useEffect(() => {
    const onGlobalKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey) return;
      const key = e.key.toLowerCase();
      if (key === 's') {
        e.preventDefault();
        void ctrl.saveChanges();
        return;
      }
      if (key !== 'z') return;
      const el = document.activeElement as HTMLElement | null;
      if (
        el &&
        (el instanceof HTMLInputElement ||
          el instanceof HTMLTextAreaElement ||
          el instanceof HTMLSelectElement ||
          el.isContentEditable)
      ) {
        return;
      }
      e.preventDefault();
      ctrl.undo();
    };
    window.addEventListener('keydown', onGlobalKeyDown);
    return () => window.removeEventListener('keydown', onGlobalKeyDown);
  }, [ctrl]);

  return (
    <>
      <Toolbar ctrl={ctrl} ui={ui} />
      {ui.isExportSheet && <ExportToolbar ctrl={ctrl} />}
      {ui.isFaltaRiscoSheet ? (
        <FaltaRiscoView ctrl={ctrl} ui={ui} />
      ) : ui.isExportSheet && ui.exportTableView ? (
        <ExportTableView ctrl={ctrl} />
      ) : (
        <SheetGrid ctrl={ctrl} curIndex={ui.curIndex} edit={ui.edit} />
      )}
      <SheetTabs ctrl={ctrl} tabs={ui.tabs} curIndex={ui.curIndex} showHid={ui.showHid} />
      <StatusBar st1={ui.st1} st2={ui.st2} />
    </>
  );
}
