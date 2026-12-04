# REI PET HOME

Sistema de gestão da REI PET em desenvolvimento, com Google Planilhas como banco de dados.

## Versão conectada em construção
A primeira etapa de integração está em `backend/`:
- `Code.gs`: funções do Apps Script para consultar e cadastrar produtos e registrar estoque inicial.
- `Index.html`: interface hospedada pelo Apps Script e conectada ao banco por `google.script.run`.

Consulte [backend/README.md](./backend/README.md) para sincronizar os arquivos e implantar com acesso restrito à conta Google da REI PET.

## Atenção
O endereço GitHub Pages ainda serve o protótipo antigo, que guarda dados somente no navegador. **Não use o protótipo do GitHub Pages como registro oficial.** A versão conectada ao Google Planilhas só estará disponível depois de copiar os dois arquivos para o Apps Script e concluir a implantação privada.

## Banco de dados
As 12 abas existentes devem ser preservadas. Não execute novamente `initializeReiPet`.
