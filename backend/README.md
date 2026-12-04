# REI PET HOME — primeira integração com Google Planilhas

## O que esta etapa faz
- Abre o REI PET HOME dentro do Google Apps Script.
- Lista produtos diretamente da aba `Products`.
- Calcula o estoque somando os lotes da aba `StockLots`.
- Cadastra produtos e, quando informado, registra o estoque inicial como lote.
- Grava um registro de auditoria em `AuditLog`.

## Importante
- Versão individual, sem funcionários, cargos ou tela de login própria.
- Na implantação do Apps Script, escolha **Executar como: Eu** e **Quem tem acesso: Somente eu**. Assim, o Google restringe o acesso à sua conta.
- Não publique com acesso a qualquer pessoa.
- Ainda não há registro de vendas, despesas, compras ou caixa integrado.
- Não execute `initializeReiPet` novamente: as 12 abas já foram criadas.

## Atualização do projeto Apps Script
1. No editor do Apps Script, substitua todo o conteúdo de `Código.gs` pelo arquivo [Code.gs](./Code.gs).
2. No Apps Script, clique no **+** ao lado de Arquivos e crie um arquivo HTML chamado exatamente `Index`.
3. Substitua o conteúdo de `Index.html` pelo arquivo [Index.html](./Index.html).
4. Salve os dois arquivos.
5. Depois, implante como aplicativo da Web com as opções indicadas acima.

O site GitHub Pages continua sendo apenas uma versão de interface de demonstração. A versão conectada ao Google Planilhas será aberta pelo endereço gerado na implantação do Apps Script.
