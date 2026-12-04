# REI PET HOME

Aplicativo web progressivo para gestão da REI PET.

## Estrutura atual
- Interface responsiva e navegação entre painel, vendas, produtos, despesas e histórico.
- Protótipo salva registros no armazenamento local do navegador.
- Backend inicial Google Apps Script em `backend/Code.gs`, que cria a estrutura de 12 abas no Google Sheets.

## Limitações importantes
O protótipo ainda não tem autenticação real, sincronização multiusuário, API publicada, fila offline sincronizada, cálculo FIFO, caixa completo ou auditoria aplicada. Não usar como sistema oficial de caixa/estoque até concluir backend e testes.

## Publicar
GitHub → Settings → Pages → Deploy from a branch → main → /(root).

## Banco de dados
Leia `backend/README.md`. Use somente a conta Google empresarial da REI PET para criar e autorizar o Apps Script e a planilha.