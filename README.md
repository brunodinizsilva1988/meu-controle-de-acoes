# Meu Controle de Ações — versão web na nuvem

Aplicativo web responsivo para controle de acumulação de ações, preço médio acumulado, relatórios anuais do IRPF e calendário de pagamentos de dividendos/JCP.

## Estado desta entrega

Este é o **projeto-fonte da nova arquitetura**, preparado para hospedagem HTTPS. Ainda não é um endereço publicado nem está conectado à conta OneDrive do usuário. As verificações estáticas, sintaxe JavaScript e testes direcionados da lógica de carteira passaram neste ambiente. A compilação de produção ainda precisa ser executada depois de instalar as dependências no ambiente de hospedagem; não foi possível validar `npm run build` aqui porque a instalação do npm não concluiu.

A conexão definitiva depende de:

1. Hospedar o site em um domínio HTTPS (por exemplo, pelo Floot, se o projeto aceitar Vite/arquivos-fonte e permitir a configuração do domínio).
2. Registrar a aplicação como SPA no Microsoft Entra e cadastrar o Redirect URI exato do domínio publicado.
3. Colocar o `Application (client) ID` público em `public/config.js`.
4. Fazer o primeiro login Microsoft e carregar, uma única vez, o arquivo privado `carteira_inicial_migracao.json`.

**Não colocar o arquivo `carteira_inicial_migracao.json` dentro da pasta pública nem no repositório/site.** Ele deve ser selecionado no primeiro acesso, já autenticado, e enviado diretamente à pasta privada do aplicativo no OneDrive.

## Rodar localmente para desenvolvimento

Requer Node.js 22.12 ou superior.

Para executar as verificações automatizadas (sem compilar):

```bash
npm test
```

O teste de lógica usa o arquivo privado `carteira_inicial_migracao.json` separado deste projeto. Mantenha-o ao lado da pasta do projeto ou defina `SEED_FILE` com o caminho do arquivo.

```bash
npm install
npm run dev
```

A interface ficará em `http://localhost:5173/`. A autenticação Microsoft não funcionará até o `CLIENT_ID` ser configurado e o endereço local `http://localhost:5173/` cadastrado como Redirect URI do tipo **Single-page application**.

Para gerar os arquivos de produção:

```bash
npm run build
npm run preview
```

Os arquivos finais ficam em `dist/`.

## Configuração Microsoft / OneDrive pessoal

1. Abra o Microsoft Entra admin center: https://entra.microsoft.com/.
2. Entre em **App registrations** e crie um registro novo.
3. Tipo de conta: **Personal Microsoft accounts only** (ou a opção equivalente que inclua contas pessoais Microsoft).
4. Em **Authentication**, adicione a plataforma **Single-page application (SPA)** e o Redirect URI exato do domínio HTTPS hospedado. Para desenvolvimento, pode adicionar também `http://localhost:5173/`.
5. Em **API permissions**, adicione somente Microsoft Graph → **Delegated permissions** → `Files.ReadWrite.AppFolder`.
6. Não crie nem publique Client Secret. Uma SPA usa o fluxo Authorization Code com PKCE via MSAL; o Client ID é público.
7. Copie o Application (client) ID para `public/config.js`, substituindo `PREENCHER_COM_APPLICATION_CLIENT_ID_MICROSOFT`.
8. Publique/republique o site e abra-o. Clique em **Entrar com Microsoft**.

O código usa a autoridade `https://login.microsoftonline.com/consumers` e chama somente a pasta especial `approot` e o arquivo `carteira.json` dentro dela. Não solicita `Files.ReadWrite` (acesso amplo aos arquivos do usuário) nem `Files.ReadWrite.All`.

### Observação importante sobre a permissão

A permissão delegada `Files.ReadWrite.AppFolder` está indicada pela documentação Microsoft como **Preview**. A documentação atual também a lista como disponível para consentimento em contas Microsoft pessoais. Antes de considerar o ambiente definitivo, valide a concessão real da permissão na sua conta. Se a Microsoft não permitir o consentimento no seu registro, **não troque automaticamente por uma permissão mais ampla**; pare e avalie outra arquitetura com o usuário.

## Primeiro acesso e migração

1. Após entrar com a conta Microsoft, o aplicativo consulta `Apps/<nome da aplicação>` no OneDrive (App Folder).
2. Se `carteira.json` ainda não existir, aparece o painel de primeiro acesso.
3. Selecione o arquivo `carteira_inicial_migracao.json` fornecido separadamente.
4. Confira o resumo (42 operações, 750 ações, R$ 12.811,00 de custo histórico) e confirme.
5. O app cria `carteira.json` na App Folder. A partir daí essa cópia no OneDrive é a fonte central para todos os dispositivos.

Não use a opção “Começar com carteira vazia” quando quiser migrar a carteira que já existe.

## Dados e privacidade

- O site é uma interface estática. O histórico financeiro não é embutido no HTML/JavaScript publicado.
- O navegador conversa diretamente com o Microsoft Graph usando a sessão Microsoft do usuário; a hospedagem do site não recebe o arquivo `carteira.json`.
- Os dados estruturados ficam no arquivo `carteira.json` da App Folder do OneDrive do usuário.
- O aplicativo mantém também um cache local de conveniência no navegador, mas ele não é a fonte oficial. Ao entrar em outro dispositivo, os dados são carregados do OneDrive.
- Há controle por eTag (`If-Match`) para impedir que uma sessão sobrescreva silenciosamente uma atualização de outro dispositivo. Se houver conflito, o usuário escolhe qual versão manter.
- O Service Worker guarda somente a interface estática. Não guarda respostas do Microsoft Graph, `carteira.json` nem arquivos de corretagem.
- PDFs são lidos localmente com PDF.js empacotado no próprio aplicativo. O conteúdo do PDF não é enviado ao site/OneDrive. Após a leitura, a instância PDF é destruída, o buffer é zerado e a referência ao arquivo é liberada. Somente operações conferidas e confirmadas são sincronizadas.
- A leitura inicial suporta PDFs digitais do Inter. PDFs escaneados ou de outras corretoras exigem leitores específicos.
- O backup JSON e a restauração continuam disponíveis como proteção adicional.

## Funcionalidades incluídas nesta base

- Painel da carteira e gráficos por quantidade.
- Rótulos/legendas dentro dos setores coloridos dos gráficos de rosca.
- Percentuais inteiros e preço médio exibido com duas casas decimais (precisão interna mantida).
- Lançamentos manuais de compra e venda; edição e exclusão (exceto em exercícios fechados).
- Preço médio ponderado acumulado por ticker; venda reduz quantidade e custo proporcional da posição.
- Importação de notas PDF digitais do Inter, conferência e alerta de possível duplicidade.
- Rateio proporcional das despesas da nota pelo valor bruto de cada operação, com ajuste de arredondamento. IRRF não é adicionado ao custo.
- Calendário anual de meses previstos de pagamento de dividendos/JCP, editável por checkboxes.
- Novos tickers surgem automaticamente no calendário sem meses marcados; tickers antigos não são apagados do calendário quando a posição zera.
- Relatórios anuais de posição em 31/12, CSV compatível com Excel em pt-BR e exportação XLSX com células monetárias em R$.
- Backup JSON completo e restauração.
- Acesso por conta pessoal Microsoft e sincronização OneDrive.
- Interface responsiva e instalável na tela inicial como PWA, se o navegador oferecer suporte.

## Limites conhecidos antes do uso fiscal

- A leitura automática é para o padrão digital do Inter; validar com notas reais de diferentes tipos antes do uso regular.
- Operações especiais (bonificação, desdobramento, grupamento, subscrição, incorporação, cisão, transferência de custódia e outros eventos) ainda exigem tipos de movimento e tratamento próprios.
- A parte de vendas reduz a posição e o custo pelo preço médio antes da venda, mas a apuração completa do ganho de capital, compensação de prejuízos, IRRF, DARF e day trade ainda precisa de módulo específico e validação tributária antes de usar como apuração fiscal integral.
- O calendário é uma previsão pessoal configurada pelo usuário, não uma consulta a comunicados oficiais ou confirmação de pagamentos futuros.
- A sincronização requer internet. Em caso de falha, o app mostra o estado pendente e permite tentar novamente; não deve indicar sucesso sem receber confirmação do OneDrive.

## Testes recomendados antes de usar

- Login com conta pessoal e consentimento de AppFolder.
- Primeiro acesso: conferir importação do seed e validar total 42/750/R$ 12.811,00.
- Abrir no segundo navegador/dispositivo e validar a mesma posição.
- Adicionar compra manual e conferir auto-save no segundo dispositivo.
- Forçar conflito entre dois dispositivos e validar o diálogo de escolha.
- Importar PDF Inter; conferir datas, ticker, valores, taxa rateada, alerta de duplicidade e ausência de upload do PDF.
- Editar e excluir operação de teste; conferir recálculo.
- Validar preço médio, gráfico, calendário, CSV, XLSX, backup e restauração.
