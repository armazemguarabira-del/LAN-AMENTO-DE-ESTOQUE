# Lançamento de Estoque (React + Vite + TypeScript)

Planilha de lançamento de estoque convertida do HTML original para um projeto React.
Mantém tudo: células com formatação, formatação condicional, mesclagens, painéis congelados,
imagens da aba AJUDA, motor de fórmulas (HyperFormula), salvamento automático no navegador,
backup em JSON e exportação CSV.

## Como rodar

```bash
npm install
npm run dev      # abre em http://localhost:3000
npm run build    # gera a pasta dist/
npm run preview  # testa o build
npm run lint     # checa os tipos (tsc)
```

## Estrutura

```
public/dados/planilha.json.gz   dados da planilha (abas, células, estilos, imagens)
src/
  main.tsx, App.tsx, styles.css
  types.ts                      tipos da planilha
  components/
    Toolbar.tsx                 título, caixa de nome, barra de fórmulas, status e botões
    SheetGrid.tsx               canvas, rolagem, seleção, edição, teclado, copiar/colar
    SheetTabs.tsx               abas (e botão de abas ocultas)
    StatusBar.tsx               média / contagem / soma
  lib/
    controller.ts               estado e regras da planilha (seleção, edição, motor, CSV, backup)
    renderer.ts                 desenho no canvas
    format.ts                   formatos numéricos/data do Excel (pt-BR)
    conditional.ts              formatação condicional
    sheetModel.ts               preparo das abas, conversão de fórmulas e entradas
    storage.ts                  salvamento local (IndexedDB) e backup
    loadData.ts                 leitura do planilha.json.gz
```

## Observações

- As edições ficam salvas no navegador (IndexedDB). Use **⬇ Backup** para baixar uma cópia
  e **↺ Original** para voltar aos dados originais.
- A aba grande `01.11` termina de carregar as colunas em segundo plano (o selo no topo mostra o progresso).
- Para atualizar os dados, substitua `public/dados/planilha.json.gz` (mesmo formato).
