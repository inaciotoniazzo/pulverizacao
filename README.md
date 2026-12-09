# Drone · Safra

App de celular (PWA) para controlar a pulverização com drone: lucro, quanto falta o AT pagar, quanto falta pagar ao Leandro, aplicações, gastos, fungicidas e talhões.

- **Endereço do app:** https://inaciotoniazzo.github.io/pulverizacao/
- **Onde ficam os dados:** na planilha do Google "DRONE - Safra 26/27". O app só lê e escreve nela.

## Como funciona

- O app conversa com a planilha pelo código `planilha/Codigo.gs`. Esse código fica instalado na planilha, em Extensões → Apps Script, e é publicado como "App da Web".
- **App → planilha:** cada lançamento vai direto para a planilha. Sem sinal, fica guardado no celular e é enviado sozinho quando a internet volta. Lançamentos repetidos são ignorados.
- **Planilha → app:** o app lê a planilha toda vez que é aberto, quando você volta para ele, a cada 2 minutos e quando você toca em Atualizar.
- **Registro:** tudo o que o app muda fica anotado na aba REGISTRO (quem, quando, antes e depois).
- **Backup:** uma cópia da planilha é feita toda noite na pasta "Backups DRONE" do Drive, e as cópias ficam guardadas por 60 dias.

## Acessos

São definidos na aba ACESSO da planilha, que fica escondida. Cada linha tem: Nome · Chave · `completo` ou `consulta`.

- **completo:** vê e lança tudo (Inácio e Pai).
- **consulta:** só vê o que tem a receber, os hectares, os fungicidas e as aplicações, sem nenhum outro valor. Não lança nada (Leandro).
- Para cortar o acesso de alguém, troque ou apague a chave dessa pessoa.
- O link de cada pessoa tem este formato: `https://inaciotoniazzo.github.io/pulverizacao/#u=ENDERECO_EXEC&k=CHAVE`. O endereço e a chave ficam só no celular. **Nunca coloque chaves ou o endereço /exec neste repositório**, porque ele é público.

## Estrutura da planilha usada pelo app

- **CONFIG:** cada safra com sua aba e qual é a safra atual (A:D). Também guarda o salário do Leandro e a data em que ele começou (F:G).
- **Abas de safra:** os dados começam na linha 27.
  - A–E: aplicação. F: valor (fórmula). G: tipo. H: código.
  - I–N: custos fixos.
  - O–V: custos variáveis.
  - D2: preço por hectare. S2: comissão por hectare.
- **Outras abas:**
  - RECEBIDOS: dinheiro recebido do AT.
  - COMISSOES: comissões pagas ao Leandro.
  - TALHOES: cadastro dos talhões.
  - LISTAS (coluna C): tipos de aplicação.
- A safra "safrinha" é só para consulta.

## Atualizar o código da planilha

1. Abra Extensões → Apps Script na planilha e cole o novo `planilha/Codigo.gs`.
2. Vá em **Implantar → Gerenciar implantações → lápis → Versão: Nova versão → Implantar**. Assim o endereço /exec continua o mesmo e ninguém precisa de link novo.
