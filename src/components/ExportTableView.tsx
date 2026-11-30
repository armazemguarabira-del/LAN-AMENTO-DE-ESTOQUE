import { useState, useMemo } from 'react';
import type { SpreadsheetController } from '../lib/controller';
import type { ExportItem } from '../data/exportacaoMasterData';
import { displayDias } from '../lib/exportacaoSheet';
import { destoqueBgColor } from '../lib/exportSections';

interface Props {
  ctrl: SpreadsheetController;
}

type SortField = keyof ExportItem;
type SortOrder = 'asc' | 'desc';

export function ExportTableView({ ctrl }: Props) {
  const items = ctrl.getFilteredExportItems();
  const [sortField, setSortField] = useState<SortField | null>(null);
  const [sortOrder, setSortOrder] = useState<SortOrder>('asc');
  const [editingCode, setEditingCode] = useState<string | number | null>(null);
  const [editVmVal, setEditVmVal] = useState<string>('');

  const handleSort = (field: SortField) => {
    if (sortField !== field) {
      setSortField(field);
      setSortOrder('asc');
    } else if (sortOrder === 'asc') {
      setSortOrder('desc');
    } else {
      setSortField(null);
      setSortOrder('asc');
    }
  };

  const sortedItems = useMemo(() => {
    if (!sortField) return items;
    const list = [...items];
    list.sort((a, b) => {
      const va = a[sortField];
      const vb = b[sortField];
      if (typeof va === 'number' && typeof vb === 'number') {
        return sortOrder === 'asc' ? va - vb : vb - va;
      }
      return sortOrder === 'asc'
        ? String(va).localeCompare(String(vb), 'pt-BR')
        : String(vb).localeCompare(String(va), 'pt-BR');
    });
    return list;
  }, [items, sortField, sortOrder]);

  const handleVmCommit = (code: string | number) => {
    const num = parseFloat(editVmVal.replace(',', '.'));
    if (!isNaN(num) && num >= 0) {
      ctrl.setVmDiaria(code, num);
    }
    setEditingCode(null);
  };

  return (
    <div className="export-table-container">
      <table className="export-excel-table">
        <thead>
          <tr>
            <th className="th-black" style={{ width: '10%' }}>
              <div className="th-content" onClick={() => handleSort('grupo')}>
                <span>GRUPO</span>
                <span className="excel-filter-icon" title="Ordenar por Grupo">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '12%' }}>
              <div className="th-content" onClick={() => handleSort('embalagem')}>
                <span>EMBALAGEM</span>
                <span className="excel-filter-icon" title="Ordenar por Embalagem">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '5%' }}>
              <div className="th-content" onClick={() => handleSort('tipo')}>
                <span>TIPO</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '7%' }}>
              <div className="th-content" onClick={() => handleSort('codigo')}>
                <span>CODIGO</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '35%' }}>
              <div className="th-content" onClick={() => handleSort('descricao')}>
                <span>DISCRIÇÃO</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '4%' }}>
              <div className="th-content" onClick={() => handleSort('unidade')}>
                <span>UM</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '7%' }}>
              <div className="th-content" onClick={() => handleSort('estoque')}>
                <span>ESTOQUE</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-red" style={{ width: '7%' }}>
              <div className="th-content" onClick={() => handleSort('vmDiaria')}>
                <span>V.M DIÁRIA</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '6%' }}>
              <div className="th-content" onClick={() => handleSort('dEstoque')}>
                <span>D.ESTOQUE</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
            <th className="th-black" style={{ width: '7%' }}>
              <div className="th-content" onClick={() => handleSort('status')}>
                <span>STATUS</span>
                <span className="excel-filter-icon">▼</span>
              </div>
            </th>
          </tr>
        </thead>
        <tbody>
          {sortedItems.length === 0 ? (
            <tr>
              <td colSpan={10} className="empty-message">
                Nenhum produto encontrado com os filtros selecionados.
              </td>
            </tr>
          ) : (
            sortedItems.map((item) => {
              const isEditingVm = editingCode === item.codigo;
              const statusClass =
                item.status === 'FALTA'
                  ? 'td-status-falta'
                  : item.status === 'RISCO DE FALTA'
                  ? 'td-status-risco'
                  : 'td-status-ok';

              return (
                <tr key={String(item.codigo)}>
                  <td className="td-bold td-center">{item.grupo}</td>
                  <td className="td-bold td-center">{item.embalagem}</td>
                  <td className="td-bold td-center">{item.tipo}</td>
                  <td className="td-center">{item.codigo}</td>
                  <td className="td-center td-desc">{item.descricao}</td>
                  <td className="td-center">{item.unidade}</td>
                  <td className="td-center td-estoque-yellow">
                    {item.estoque.toLocaleString('pt-BR')}
                  </td>
                  <td
                    className="td-center td-vm"
                    title="Clique duas vezes para editar a V.M Diária"
                    onDoubleClick={() => {
                      setEditingCode(item.codigo);
                      setEditVmVal(String(item.vmDiaria));
                    }}
                  >
                    {isEditingVm ? (
                      <input
                        autoFocus
                        className="vm-edit-input"
                        value={editVmVal}
                        onChange={(e) => setEditVmVal(e.target.value)}
                        onBlur={() => handleVmCommit(item.codigo)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') handleVmCommit(item.codigo);
                          else if (e.key === 'Escape') setEditingCode(null);
                        }}
                      />
                    ) : (
                      <span>{item.vmDiaria.toLocaleString('pt-BR')}</span>
                    )}
                  </td>
                  <td
                    className="td-center"
                    style={{ backgroundColor: destoqueBgColor(item.dEstoque), color: '#000000' }}
                  >
                    {displayDias(item.dEstoque).toLocaleString('pt-BR')}
                  </td>
                  <td className={'td-center ' + statusClass}>{item.status}</td>
                </tr>
              );
            })
          )}
        </tbody>
      </table>
    </div>
  );
}
