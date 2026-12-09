# Pulverização com drone · Safra 26/27 e Safrinha 2026

App de celular (instalável, funciona sem internet) para lançar aplicações, custos fixos, custos variáveis,
talhões e pagamentos ao Leandro, com painel, saldo final e janelas de fungicida. Sincroniza com uma Planilha Google.

App: https://inaciotoniazzo.github.io/pulverizacao/

## Arquivos

- `index.html`: o app
- `sw.js` e `manifest.json`: instalação e uso sem internet
- `planilha/Codigo.gs`: código da planilha (Extensões → Apps Script → Código.gs), implantado como App da Web
- `planilha/appsscript.json`: manifesto do Apps Script (permissões de planilha, Drive e agendamento)

## Como as peças se ligam

- **Planilha oficial:** Google Planilhas "DRONE - Safra 26/27"
  (id `1e-DMBcbxwdnxJ5amiACSdIAuE_xIZeaUUg4szLkymdM`). O Excel original não é usado pelo sistema.
- **Abas usadas:** SAFRA 26-27 e SAFRINHA 2026 (lançamentos a partir da linha 27), LISTAS (talhões),
  FUNGICIDAS (janelas), RESUMO GERAL (recebimentos do avô e saldo final), REGISTRO e ACESSO.
- **Colunas escondidas de controle** (o app usa para saber qual linha é qual): SAFRA 26-27 H, N, V e Q14:Q23;
  SAFRINHA 2026 G, M, U e P14:P23. Para apagar um lançamento direto na planilha, limpe as células, não exclua a linha.
- **Sincronização:** o app guarda tudo no celular e envia para o endereço `/exec` do Apps Script quando tem internet.
  O endereço termina em `?k=CHAVE`.
- **Acesso (aba oculta ACESSO):** uma linha por pessoa: Nome · Chave · Acesso (`completo` ou `consulta`).
  `consulta` vê aplicações sem R$, fungicidas e a própria comissão, e não lança nada. Endereço sem chave válida é recusado.
  Para cortar o acesso de alguém, troque ou apague a chave dessa pessoa. As chaves ficam só na planilha, nunca aqui.
- **Aba REGISTRO:** cada inclusão, alteração ou exclusão feita pelo app, com data/hora, quem, antes e depois.
- **Backup:** todo dia às 23h a planilha é copiada para a pasta "Backups DRONE" do Drive (cópias com mais de 60 dias vão para a lixeira).
  Para religar o agendamento: no Apps Script, escolha a função `instalarBackup` e clique em Executar.
- **Painel "Geral":** soma das duas safras, cada uma com a sua regra, e saldo final = saldo com o avô − recebido do avô
  (igual ao RESUMO GERAL).

## Depois de mudar o código da planilha

1. Colar o `planilha/Codigo.gs` novo em Extensões → Apps Script → Código.gs e salvar.
2. Implantar → Gerenciar implantações → lápis → Versão: **Nova versão** → Implantar. Assim o endereço `/exec` não muda.
