# Brief para criação/hospedagem no Floot

Use este projeto como base. Não recrie a lógica do zero nem substitua a arquitetura definida.

## Objetivo
Hospedar o app responsivo “Meu Controle de Ações” como site/PWA com HTTPS, para uso em computadores e celulares. O OneDrive pessoal do proprietário é o armazenamento central de dados.

## Instruções obrigatórias
- Preservar integralmente `index.html` e `src/main.js` e o design já implementado.
- Usar Vite e instalar exatamente as dependências de `package.json`.
- Manter o `public/config.js` configurável para o Microsoft Application (client) ID. Não introduzir Client Secret no frontend.
- Não colocar `carteira_inicial_migracao.json` dentro do site público, assets, repositório público, logs ou telemetria.
- Não criar banco de dados próprio e não espelhar dados financeiros em serviços do host. O navegador deve enviar/ler os dados diretamente do Microsoft Graph para a App Folder no OneDrive pessoal.
- Utilizar somente `Files.ReadWrite.AppFolder` delegado. Não solicitar `Files.ReadWrite`, `Files.ReadWrite.All`, `User.Read` adicional se o login básico já funcionar, nem outras permissões sem justificativa e consentimento explícito do usuário.
- A permissão `Files.ReadWrite.AppFolder` delegada está em Preview na documentação Microsoft. Não substituir por uma permissão mais ampla se o consentimento falhar; pausar e comunicar.
- A hospedagem deve ser HTTPS e o Redirect URI SPA deverá ser cadastrado exatamente no registro Microsoft Entra.
- PDFs devem ser lidos localmente via PDF.js empacotado. Nunca enviar PDF para Floot, ao servidor de hospedagem ou ao OneDrive. Só enviar ao OneDrive operações estruturadas após confirmação do usuário.
- O Service Worker só pode cachear o shell estático; não cachear dados ou respostas do Graph.
- Não marcar sincronização como concluída antes da resposta de sucesso do Graph. Manter o controle de eTag/If-Match e o diálogo de conflito.

## Dados iniciais
O proprietário fará upload manual e privado de `carteira_inicial_migracao.json` no painel de primeiro acesso, depois de autenticar com Microsoft. O seed contém 42 compras e o calendário mensal. O app deve criar `carteira.json` dentro da App Folder do OneDrive.

## Critérios de aceite
1. `npm run build` passa sem erro.
2. Site funciona em desktop e em viewport móvel.
3. Login Microsoft pessoal abre no domínio publicado.
4. A autorização é apenas para a App Folder.
5. Depois do primeiro login, 42 operações/750 ações/R$ 12.811,00 aparecem no painel.
6. Uma compra criada no dispositivo A aparece após atualização no dispositivo B.
7. Uma divergência simultânea de eTag não sobrescreve silenciosamente dados; aparece diálogo de conflito.
8. O PDF não sai do navegador; o app apresenta prévia e só salva as operações escolhidas.
9. Funcionalidades existentes: gráficos por quantidade, legendas dentro dos gráficos, percentuais inteiros, preço médio com duas casas, calendário editável/dinâmico, CSV pt-BR, XLSX R$, backup e restauração.
10. Não introduzir dados de carteira, notas ou arquivos privados no bundle público.

## Pendências que exigem configuração do proprietário
- Criar/selecionar o registro no Microsoft Entra e fornecer ao `public/config.js` somente o Application (client) ID público.
- Cadastrar Redirect URI após conhecer o URL final publicado.
- Consentir com a permissão `Files.ReadWrite.AppFolder` na conta Microsoft pessoal.
