/**
 * 42 ADM — Recebimento dos formulários de parâmetros de NFS-e
 * ------------------------------------------------------------
 * O que este script faz:
 *  1. Recebe os dados enviados pelos formulários (Emissor Nacional e Conta Azul).
 *  2. Grava cada envio na aba "Respostas" desta planilha.
 *  3. Gera um PDF com os dados e envia para EMAIL_DESTINO (com o arquivo .json anexo).
 *  4. Entrega os dados ao POP interno, somente para quem tem a CHAVE_POP.
 *
 *  5. Publica as páginas online:
 *       .../exec          → formulário para os contadores
 *       .../exec?p=pop    → POP da equipe (os dados só aparecem com a CHAVE_POP)
 *
 * Instalação (detalhes no guia):
 *  - Planilha Google → Extensões → Apps Script → cole este código em Código.gs.
 *  - Crie 2 arquivos HTML no projeto (+ → HTML) chamados exatamente
 *      Formulario   e   POP   e cole neles o conteúdo dos HTMLs correspondentes.
 *  - Troque a CHAVE_POP abaixo. Execute "autorizar" uma vez.
 *  - Implantar → Nova implantação → App da Web | Executar como: Eu | Acesso: Qualquer pessoa.
 */

const EMAIL_DESTINO = 'juliano@42adm.com';
const EMAIL_COPIA = 'financeiro@42adm.com';   // recebe cópia de cada envio
const CHAVE_POP = 'TROQUE-POR-UMA-SENHA-LONGA-DA-EQUIPE';
const ENVIAR_COPIA_AO_CONTADOR = false;
const LINK_FORMULARIO = 'https://42adm.github.io/nfse-formulario/';   // formulário dos contadores (GitHub)
const LINK_POP = 'https://42adm.github.io/nfse-formulario/pop/';   // POP da equipe (GitHub)
const ABA = 'Respostas';
const ABA_TOMADORES = 'Tomadores';
const ABA_EMISSOES = 'Emissões';
const EMAIL_ENVIO_NOTAS = 'financeiro@42adm.com';   // remetente dos e-mails das NFS-e aos tomadores
const PASTA_NOTAS = 'NFS-e emitidas';               // criada ao lado desta planilha
const FUSO = 'America/Sao_Paulo';
const LOGO_42ADM = 'data:image/png;base64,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';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d && d.acao) return json_(api_(d));
    return json_(processar_(d));
  }
  catch (err) { return json_({ ok: false, erro: String(err && err.message || err) }); }
}

/** Chamado pelo formulário online (google.script.run). */
function receber(texto) {
  try { return processar_(JSON.parse(texto)); }
  catch (err) { return { ok: false, erro: String(err && err.message || err) }; }
}

/** Chamado pelo POP online (google.script.run). */
function listar(chave) {
  if (!chave || chave !== CHAVE_POP) return { ok: false, erro: 'Acesso negado — chave incorreta.' };
  return { ok: true, registros: registros_(), tomadores: tomadores_(), emissoes: emissoes_(), linkPlanilha: SpreadsheetApp.getActiveSpreadsheet().getUrl() };
}

/** Ações do POP (exigem a chave da equipe). Também chamado por google.script.run. */
function api(texto) {
  try { return api_(typeof texto === 'string' ? JSON.parse(texto) : texto); }
  catch (err) { return { ok: false, erro: String(err && err.message || err) }; }
}
function api_(d) {
  if (!d.chave || d.chave !== CHAVE_POP) return { ok: false, erro: 'Acesso negado — chave incorreta.' };
  if (d.acao === 'dados') return listar(d.chave);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (d.acao === 'emissao') return salvarEmissao_(d.emissao || {}, d.arquivos || []);
    if (d.acao === 'enviar') return enviarNota_(d);
    if (d.acao === 'destinatarios') return salvarDestinatarios_(d);
    if (d.acao === 'tomador') return salvarTomador_(d.tomador || {});
    throw new Error('Ação desconhecida.');
  } finally { lock.releaseLock(); }
}

/* ---------- Tomadores (cadastro editado direto na planilha) ---------- */
const COL_TOM = [
  ['ativo', 'Ativo (SIM/NÃO)'], ['id', 'ID'], ['emitente', 'CNPJ emitente'], ['tomador', 'Tomador'], ['doc', 'CPF/CNPJ tomador'],
  ['rotina', 'Rotina (ex.: serviços extras)'], ['janela', 'Janela de emissão'], ['previsao', 'Previsão de recebimento'], ['meio', 'Meio de recebimento'],
  ['modalidade', 'Modalidade (dentro/fora do município)'], ['municipio', 'Município da prestação'], ['aliqIss', 'Alíquota ISS'],
  ['retIss', 'Retém ISS?'], ['retInss', 'Retém INSS?'], ['retIrrf', 'Retém IRRF?'], ['bcInss', 'BC INSS (%)'], ['aliqInss', 'Alíquota INSS (%)'], ['aliqIrrf', 'Alíquota IRRF (%)'],
  ['modelo', 'Modelo da descrição do serviço'], ['info', 'Informações complementares (fixas)'], ['canal', 'Canal de envio'],
  ['para', 'E-mail PARA'], ['cc', 'E-mail CC'], ['whatsapp', 'WhatsApp de envio'], ['obs', 'Observações para o operador']
];
const COL_EMI = [
  ['id', 'Registro'], ['criadoEm', 'Registrado em'], ['operador', 'Operador'], ['emitente', 'CNPJ emitente'], ['tomadorId', 'ID tomador'],
  ['tomador', 'Tomador'], ['doc', 'CPF/CNPJ tomador'], ['competencia', 'Competência'], ['numero', 'Nº NFS-e'], ['valor', 'Valor (R$)'],
  ['pedido', 'Pedido'], ['descricao', 'Descrição do serviço'], ['info', 'Informações complementares'], ['arquivos', 'Arquivos (Drive)'],
  ['enviadoEm', 'E-mail enviado em'], ['enviadoPor', 'Enviado de'], ['para', 'Para'], ['cc', 'CC'], ['situacao', 'Situação']
];
function abaCom_(nome, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(cols.map(function (c) { return c[1]; }));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#e8ecf5');
  }
  return sh;
}
function linhas_(nome, cols) {
  const v = abaCom_(nome, cols).getDataRange().getDisplayValues();
  const cab = v[0] || [];
  const idx = cols.map(function (c) { return cab.indexOf(c[1]); });
  return v.slice(1).filter(function (r) { return r.join('').trim(); }).map(function (r, i) {
    const o = { _linha: i + 2 };
    cols.forEach(function (c, j) { o[c[0]] = idx[j] >= 0 ? r[idx[j]] : ''; });
    return o;
  });
}
/** Todos os tomadores (ativos e inativos); o POP filtra os ativos para emitir. */
function tomadores_() {
  return linhas_(ABA_TOMADORES, COL_TOM);
}
/** Cria ou altera um tomador a partir da aba "Tomadores" do POP. */
function salvarTomador_(t) {
  if (!String(t.tomador || '').trim()) throw new Error('Informe o nome do tomador.');
  if (!String(t.emitente || '').trim()) throw new Error('Informe o CNPJ do emitente.');
  const sh = abaCom_(ABA_TOMADORES, COL_TOM);
  const todos = linhas_(ABA_TOMADORES, COL_TOM);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  let atual = t.id ? todos.filter(function (x) { return x.id === t.id; })[0] : null;
  if (t.id && !atual) throw new Error('Tomador ' + t.id + ' não encontrado.');
  if (!atual) {
    const max = todos.reduce(function (m, x) { const n = parseInt(String(x.id || '').replace(/\D/g, ''), 10); return isNaN(n) ? m : Math.max(m, n); }, 0);
    t.id = 'T' + String(max + 1).padStart(3, '0');
    if (!t.ativo) t.ativo = 'SIM';
    const linha = cab.map(function () { return ''; });
    COL_TOM.forEach(function (c) { const i = cab.indexOf(c[1]); if (i >= 0) linha[i] = seguro_(t[c[0]] == null ? '' : String(t[c[0]])); });
    sh.appendRow(linha);
    const nova = sh.getLastRow();
    sh.getRange(nova, 1, 1, linha.length).setNumberFormat('@').setValues([linha]);
  } else {
    COL_TOM.forEach(function (c) {
      if (c[0] === 'id' || t[c[0]] == null) return;
      const i = cab.indexOf(c[1]);
      if (i >= 0) sh.getRange(atual._linha, i + 1).setNumberFormat('@').setValue(seguro_(String(t[c[0]])));
    });
  }
  return { ok: true, id: t.id, tomadores: tomadores_() };
}
/** Grava os e-mails PARA/CC padrão de um tomador (editados no POP). */
function salvarDestinatarios_(d) {
  const t = linhas_(ABA_TOMADORES, COL_TOM).filter(function (x) { return x.id === d.id; })[0];
  if (!t) throw new Error('Tomador ' + d.id + ' não encontrado na aba Tomadores.');
  const sh = abaCom_(ABA_TOMADORES, COL_TOM);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  [['para', d.para], ['cc', d.cc]].forEach(function (p) {
    const col = cab.indexOf(COL_TOM.filter(function (c) { return c[0] === p[0]; })[0][1]);
    if (col >= 0 && p[1] != null) sh.getRange(t._linha, col + 1).setValue(seguro_(String(p[1])));
  });
  return { ok: true, tomadores: tomadores_() };
}
function emissoes_() {
  const l = linhas_(ABA_EMISSOES, COL_EMI);
  return l.slice(Math.max(0, l.length - 600));
}

/* ---------- Emissões ---------- */
function salvarEmissao_(em, arquivos) {
  const sh = abaCom_(ABA_EMISSOES, COL_EMI);
  const agora = new Date();
  if (!em.id) em.id = 'EMI-' + Utilities.formatDate(agora, FUSO, 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random() * 900);
  const atual = linhas_(ABA_EMISSOES, COL_EMI).filter(function (x) { return x.id === em.id; })[0];
  let links = atual && atual.arquivos ? atual.arquivos.split('\n').filter(String) : [];
  if (arquivos.length) {
    const pasta = pastaNotas_(em.emitente, em.competenciaISO || Utilities.formatDate(agora, FUSO, 'yyyy-MM'));
    arquivos.forEach(function (a) {
      const blob = Utilities.newBlob(Utilities.base64Decode(a.base64), a.tipo || 'application/octet-stream', a.nome);
      links.push(pasta.createFile(blob).getUrl());
    });
  }
  em.arquivos = links.join('\n');
  if (!em.criadoEm) em.criadoEm = atual ? atual.criadoEm : Utilities.formatDate(agora, FUSO, 'dd/MM/yyyy HH:mm');
  if (!em.situacao) em.situacao = atual && atual.situacao ? atual.situacao : 'Emitida';
  const linha = COL_EMI.map(function (c) { const v = em[c[0]] != null ? em[c[0]] : (atual ? atual[c[0]] : ''); return seguro_(v); });
  if (atual) sh.getRange(atual._linha, 1, 1, linha.length).setValues([linha]);
  else sh.appendRow(linha);
  return { ok: true, id: em.id, arquivos: links };
}
function pastaNotas_(emitente, mes) {
  const ss = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  const pai = ss.getParents().hasNext() ? ss.getParents().next() : DriveApp.getRootFolder();
  const sub = function (p, nome) { const it = p.getFoldersByName(nome); return it.hasNext() ? it.next() : p.createFolder(nome); };
  return sub(sub(sub(pai, PASTA_NOTAS), String(emitente || 'sem emitente').replace(/[\\/]/g, '-')), mes);
}
function idDoLink_(u) { const m = String(u).match(/[-\w]{25,}/); return m ? m[0] : ''; }

function enviarNota_(d) {
  const em = linhas_(ABA_EMISSOES, COL_EMI).filter(function (x) { return x.id === d.id; })[0];
  if (!em) throw new Error('Registre a emissão antes de enviar.');
  const lista = function (s) { return String(s || '').split(/[;,\s]+/).filter(function (x) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x); }); };
  const para = lista(d.para), cc = lista(d.cc);
  if (!para.length) throw new Error('Informe ao menos um e-mail em PARA.');
  const anexos = String(em.arquivos || '').split('\n').filter(String).map(function (u) { return DriveApp.getFileById(idDoLink_(u)).getBlob(); });
  if (!anexos.length) throw new Error('Anexe o PDF/XML da nota antes de enviar.');
  const op = { cc: cc.join(','), attachments: anexos, name: d.nomeRemetente || 'Financeiro · 42 ADM', htmlBody: String(d.corpo || '').split('\n').map(esc_).join('<br>') };
  let de = Session.getEffectiveUser().getEmail();
  if (de === EMAIL_ENVIO_NOTAS) { /* servidor executado pela própria conta financeiro: envio direto */ }
  else if (GmailApp.getAliases().indexOf(EMAIL_ENVIO_NOTAS) >= 0) { op.from = EMAIL_ENVIO_NOTAS; de = EMAIL_ENVIO_NOTAS; }
  else op.replyTo = EMAIL_ENVIO_NOTAS;
  GmailApp.sendEmail(para.join(','), String(d.assunto || 'NFS-e'), String(d.corpo || ''), op);
  salvarEmissao_({ id: em.id, enviadoEm: Utilities.formatDate(new Date(), FUSO, 'dd/MM/yyyy HH:mm'), enviadoPor: de, para: para.join(', '), cc: cc.join(', '), situacao: 'Emitida e enviada' }, []);
  return { ok: true, de: de, alias: de === EMAIL_ENVIO_NOTAS };
}

function processar_(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.hp) return { ok: true, id: '-' };                         // robô (campo-armadilha)
    if (!d || !Array.isArray(d.blocos) || !d.cliente || !d.contador) throw new Error('Dados incompletos.');
    if (JSON.stringify(d).length > 48000) throw new Error('Formulário grande demais.');

    const agora = new Date();
    const id = 'NFS-' + Utilities.formatDate(agora, FUSO, 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    d.id = id;
    d.recebidoEm = agora.toISOString();
    delete d.hp;

    aba_().appendRow([
      id, agora, seguro_(d.sistema), seguro_(d.cliente.razao), seguro_(d.cliente.cnpj),
      seguro_(d.contador.nome), seguro_(d.contador.email), seguro_(d.contador.whatsapp), JSON.stringify(d)
    ]);

    const base = ('Parâmetros de NFS-e do cliente - ' + String(d.cliente.razao || 'CLIENTE').trim() + (d.cliente.cnpj ? ' ' + String(d.cliente.cnpj).replace(/[^0-9A-Za-z]/g, '').toUpperCase() : '')).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 150);
    const pdf = Utilities.newBlob(htmlPdf_(d), 'text/html', base + '.html').getAs('application/pdf').setName(base + '.pdf');
    const arq = Utilities.newBlob(JSON.stringify(d, null, 2), 'application/json', base + '.json');

    const emailContador = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(d.contador.email || '') ? d.contador.email : '';
    const msg = {
      to: EMAIL_DESTINO,
      cc: EMAIL_COPIA,
      subject: '[NFS-e] ' + (d.cliente.razao || '') + ' — ' + (d.sistema || '') + ' (' + id + ')',
      htmlBody: '<p>Novo formulário de parâmetros de NFS-e recebido.</p>' +
        '<p><b>Cliente:</b> ' + esc_(d.cliente.razao) + ' — CNPJ ' + esc_(d.cliente.cnpj) + '<br>' +
        '<b>Sistemas:</b> ' + esc_(d.sistema) + '<br>' +
        '<b>Contador:</b> ' + esc_(d.contador.nome) + (d.contador.escritorio ? ' (' + esc_(d.contador.escritorio) + ')' : '') + '<br>' +
        '<b>WhatsApp:</b> ' + esc_(d.contador.whatsapp) + ' · <b>E-mail:</b> ' + esc_(d.contador.email) + '<br>' +
        '<b>Protocolo:</b> ' + id + '</p>' +
        '<p>POP: <a href="' + LINK_POP + '">' + LINK_POP + '</a></p>',
      attachments: [pdf, arq],
      name: 'Formulário NFS-e · 42 ADM'
    };
    if (emailContador) msg.replyTo = emailContador;
    MailApp.sendEmail(msg);

    if (ENVIAR_COPIA_AO_CONTADOR && emailContador) {
      MailApp.sendEmail({
        to: emailContador, subject: 'Recebemos os parâmetros de NFS-e — ' + (d.cliente.razao || '') + ' (' + id + ')',
        htmlBody: '<p>Olá, ' + esc_(d.contador.nome) + '. Recebemos as informações. Segue a cópia em PDF.</p><p>42 ADM</p>',
        attachments: [pdf], name: '42 ADM', replyTo: EMAIL_DESTINO
      });
    }
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/** Páginas online e leitura de dados por URL (para o POP aberto como arquivo). */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.chave !== undefined) return json_(listar(p.chave));
  const pop = p.p === 'pop';
  let pagina;
  try { pagina = HtmlService.createHtmlOutputFromFile(pop ? 'POP' : 'Formulario'); }
  catch (x) {
    // O arquivo HTML não foi colado aqui (ele está no GitHub): mostra o link.
    const url = pop ? LINK_POP : LINK_FORMULARIO;
    pagina = HtmlService.createHtmlOutput('<p style="font-family:sans-serif">' + (url ? 'Acesse: <a href="' + url + '" target="_top">' + url + '</a>' : 'Página não instalada neste Apps Script.') + '</p>');
  }
  return pagina.setTitle(pop ? 'POP · NFS-e · 42 ADM' : 'Parâmetros de NFS-e · 42 ADM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function registros_() {
  const linhas = aba_().getDataRange().getValues().slice(1);
  const out = [];
  linhas.forEach(function (r) { try { out.push(JSON.parse(r[8])); } catch (x) {} });
  return out;
}

/** Rode uma vez pelo editor para conceder as permissões (planilha + e-mail). */
function autorizar() {
  aba_(); abaCom_(ABA_TOMADORES, COL_TOM); abaCom_(ABA_EMISSOES, COL_EMI);
  DriveApp.getRootFolder();
  Logger.log('Remetentes disponíveis no Gmail: ' + GmailApp.getAliases().join(', '));
  Logger.log('Cota de e-mails restante hoje: ' + MailApp.getRemainingDailyQuota());
}

/* ----------------- auxiliares ----------------- */
function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.appendRow(['Protocolo', 'Recebido em', 'Modelo', 'Cliente', 'CNPJ', 'Contador', 'E-mail contador', 'WhatsApp', 'Dados (JSON)']);
    sh.setFrozenRows(1);
    sh.getRange('A1:I1').setFontWeight('bold');
  }
  return sh;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
function seguro_(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function tabela_(grupos) {
  return (grupos || []).map(function (g) {
    return '<h4>' + esc_(g.titulo) + '</h4><table>' + (g.campos || []).map(function (c) {
      return '<tr><td class="r">' + esc_(c.rotulo) + '</td><td>' + esc_(c.valor) + (c.unidade ? ' ' + esc_(c.unidade) : '') + '</td></tr>';
    }).join('') + '</table>';
  }).join('');
}
function htmlPdf_(d) {
  let h = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:10pt;color:#1b2430}' +
    'body{color:#393738}.topo{border-bottom:3px solid #A9CA54;padding:6px 0 8px}.topo img{height:46px;vertical-align:middle}.topo span{font-size:13pt;color:#3E4B7B;font-weight:bold;margin-left:12px;vertical-align:middle}' +
    'h2{font-size:13pt;color:#3E4B7B;border-bottom:2px solid #A9CA54;margin:16px 0 4px;padding-bottom:2px}' +
    'h4{font-size:9pt;color:#5d6b7c;text-transform:uppercase;margin:10px 0 2px}' +
    '.it{background:#eceef5;border-left:4px solid #A9CA54;padding:4px 8px;font-weight:bold;margin-top:10px}' +
    'table{width:100%;border-collapse:collapse}td{border-bottom:1px solid #e5e9ee;padding:3px 5px;vertical-align:top}' +
    'td.r{width:42%;color:#6a6869}.meta td{border:0;padding:1px 5px}</style></head><body>' +
    '<div class="topo"><img src="' + LOGO_42ADM + '"><span>Parâmetros de NFS-e · ' + esc_(d.cliente.razao) + '</span></div>' +
    '<table class="meta" style="margin-top:8px">' +
    '<tr><td class="r">Protocolo</td><td>' + esc_(d.id) + '</td></tr>' +
    '<tr><td class="r">Recebido em</td><td>' + Utilities.formatDate(new Date(d.recebidoEm), FUSO, 'dd/MM/yyyy HH:mm') + '</td></tr>' +
    '<tr><td class="r">Cliente</td><td>' + esc_(d.cliente.razao) + ' — CNPJ ' + esc_(d.cliente.cnpj) + '</td></tr>' +
    '<tr><td class="r">Contador</td><td>' + esc_(d.contador.nome) + ' · ' + esc_(d.contador.whatsapp) + ' · ' + esc_(d.contador.email) + '</td></tr>' +
    '</table>';
  d.blocos.forEach(function (b) {
    h += '<h2>' + esc_(b.titulo) + '</h2>';
    if (b.repetivel) (b.itens || []).forEach(function (it) { h += '<div class="it">' + esc_(it.titulo) + '</div>' + tabela_(it.grupos); });
    else h += tabela_(b.grupos);
  });
  return h + '</body></html>';
}
