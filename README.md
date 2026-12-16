# Formulário de parâmetros de NFS-e — 42 ADM

Formulário para os contadores dos clientes da 42 ADM informarem, uma única vez, os dados para emitir NFS-e pelo **Portal Nacional NFS-e** e pelo **Conta Azul**. Enquanto o contador preenche, uma prévia mostra como cada tela fica preenchida.

## Como funciona
- `index.html` é a página publicada pelo GitHub Pages: um arquivo só, sem dependências.
- Quando o contador confirma, os dados vão para um **Google Apps Script** da 42 ADM, que grava tudo numa planilha e envia um PDF para juliano@42adm.com.
- O **POP interno** da equipe fica em `pop/` (https://42adm.github.io/nfse-formulario/pop/). Ele é gerado junto com o formulário, então toda mudança no formulário já sai no POP. Os dados só aparecem com a chave da equipe.

## Configuração
A URL já está configurada no `index.html` e no `pop/index.html`. Para trocar, edite no topo de cada um:

```js
ENDPOINT: 'COLE_AQUI_A_URL_DO_APPS_SCRIPT'
```

pela URL `/exec` do Apps Script.

Este repositório não guarda nenhum dado de cliente nem a chave da equipe.
