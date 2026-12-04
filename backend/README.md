# Banco de dados REI PET HOME

## Versão inicial — uso individual

Esta etapa foi simplificada para uso somente pelo responsável da REI PET.

- Não há cadastro de funcionários, cargos ou permissões.
- Não há tela de login no aplicativo nesta versão.
- Mantenha o projeto Apps Script e a planilha restritos à conta Google empresarial da REI PET.
- A aba `Users` foi mantida na planilha existente para não apagar nem alterar a estrutura já criada; ela não é usada nesta versão.
- O aplicativo ainda não está conectado ao banco. Não use os registros locais do navegador como controle oficial.

## Banco existente

As 12 abas já criadas devem ser preservadas. **Não execute `initializeReiPet` novamente** durante esta atualização.

Para sincronizar o código, copie o conteúdo de `Code.gs` deste repositório para o arquivo `Código.gs` no Apps Script e salve. A conexão do aplicativo com o banco será construída e testada depois.
