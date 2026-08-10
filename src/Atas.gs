/**
 * Atas.gs
 * Módulo "Atas" — repositório de atas de reunião.
 *
 * Diferente dos ofícios, a ata NÃO usa o fluxo gov.br: as assinaturas são
 * físicas. O sistema guarda os metadados, a lista de participantes (com marcação
 * de quem assinou) e o PDF final da ata (enviado pelo usuário). A numeração é
 * digitada manualmente. Notificação por e-mail apenas na conclusão.
 */

var CFG_ATAS = {
  ABA: 'Atas',
  COLUNAS: [
    'id',              // uuid (chave)
    'numero',          // digitado manualmente (texto, ex.: "06/2026")
    'tipoReuniao',     // texto livre
    'dataHora',        // texto (valor do input datetime-local)
    'local',
    'pauta',           // resumo
    'deliberacoes',    // descrição completa
    'participantes',   // JSON: [{nome,cargo,assinou}]
    'status',          // EM_ELABORACAO | CONCLUIDA
    'pdfFileId',       // PDF final da ata (upload)
    'pdfNome',
    'dataCriacao',
    'dataConclusao',
    'criadoPor',
    'atualizadoEm'
  ],
  STATUS: { ELAB: 'EM_ELABORACAO', CONCLUIDA: 'CONCLUIDA' },
  STATUS_LABEL: { EM_ELABORACAO: 'Em elaboração', CONCLUIDA: 'Concluída' }
};

/* ------------------------------------------------------------------ *
 * Infraestrutura da aba (criação preguiçosa)
 * ------------------------------------------------------------------ */
function getAbaAtas_() {
  var ss = getPlanilha_();
  var aba = ss.getSheetByName(CFG_ATAS.ABA);
  if (!aba) {
    aba = ss.insertSheet(CFG_ATAS.ABA);
    aba.appendRow(CFG_ATAS.COLUNAS);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, CFG_ATAS.COLUNAS.length).setFontWeight('bold');
  }
  return aba;
}

function getPastaAtas_() {
  var props = PropertiesService.getScriptProperties();
  var raiz = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_RAIZ));
  var it = raiz.getFoldersByName('03 - Atas (repositório)');
  return it.hasNext() ? it.next() : raiz.createFolder('03 - Atas (repositório)');
}

/* ------------------------------------------------------------------ *
 * Serialização
 * ------------------------------------------------------------------ */
function ataLinhaParaObjeto_(linha) {
  var o = {};
  for (var i = 0; i < CFG_ATAS.COLUNAS.length; i++) o[CFG_ATAS.COLUNAS[i]] = linha[i];
  return o;
}
function ataObjetoParaLinha_(o) {
  return CFG_ATAS.COLUNAS.map(function (c) {
    return (o[c] === undefined || o[c] === null) ? '' : o[c];
  });
}

function decorarAta_(o) {
  o.statusLabel = CFG_ATAS.STATUS_LABEL[o.status] || o.status;
  var lista = [];
  try { lista = JSON.parse(o.participantes || '[]'); } catch (e) { lista = []; }
  o.participantesLista = lista;
  o.totalParticipantes = lista.length;
  o.totalAssinaram = lista.filter(function (p) { return p && p.assinou; }).length;
  o.temPdf = !!o.pdfFileId;
  delete o.participantes; // devolve só a versão já parseada
  return o;
}

function localizarLinhaAta_(id) {
  var aba = getAbaAtas_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return null;
  var ids = aba.getRange(2, 1, ultima - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      var linha = i + 2;
      var valores = aba.getRange(linha, 1, 1, CFG_ATAS.COLUNAS.length).getValues()[0];
      return { linha: linha, obj: ataLinhaParaObjeto_(valores) };
    }
  }
  return null;
}

/* ------------------------------------------------------------------ *
 * Criação / edição
 * ------------------------------------------------------------------ */

/**
 * Cria ou atualiza uma ata.
 * @param {Object} dados campos do formulário (inclui id para edição, e
 *        opcionalmente pdfBase64/pdfNome para anexar o PDF, e concluir=true).
 */
function salvarAta(dados) {
  dados = dados || {};
  var erros = validarAta_(dados);
  if (erros.length) return { ok: false, mensagem: 'Verifique:\n- ' + erros.join('\n- ') };

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var existente = dados.id ? localizarLinhaAta_(dados.id) : null;
    var registro = existente ? existente.obj : {};

    if (!existente) {
      registro.id = Utilities.getUuid().replace(/-/g, '');
      registro.dataCriacao = new Date().toISOString();
      registro.criadoPor = obterEmailUsuario_();
      registro.status = CFG_ATAS.STATUS.ELAB;
    }

    registro.numero = String(dados.numero || '').trim();
    registro.tipoReuniao = String(dados.tipoReuniao || '').trim();
    registro.dataHora = String(dados.dataHora || '').trim();
    registro.local = String(dados.local || '').trim();
    registro.pauta = String(dados.pauta || '').trim();
    registro.deliberacoes = String(dados.deliberacoes || '').trim();
    registro.participantes = JSON.stringify(normalizarParticipantes_(dados.participantes));
    registro.atualizadoEm = new Date().toISOString();

    // Anexa PDF, se enviado
    if (dados.pdfBase64) {
      var res = salvarPdfAta_(registro, dados.pdfBase64, dados.pdfNome);
      registro.pdfFileId = res.id;
      registro.pdfNome = res.nome;
    }

    // Grava
    if (existente) {
      getAbaAtas_().getRange(existente.linha, 1, 1, CFG_ATAS.COLUNAS.length)
        .setValues([ataObjetoParaLinha_(registro)]);
    } else {
      getAbaAtas_().appendRow(ataObjetoParaLinha_(registro));
    }

    var mensagem = 'Ata salva.';
    // Conclusão + notificação
    if (dados.concluir) {
      if (registro.status !== CFG_ATAS.STATUS.CONCLUIDA) {
        registro.dataConclusao = new Date().toISOString();
      }
      registro.status = CFG_ATAS.STATUS.CONCLUIDA;
      var achado2 = localizarLinhaAta_(registro.id);
      getAbaAtas_().getRange(achado2.linha, 1, 1, CFG_ATAS.COLUNAS.length)
        .setValues([ataObjetoParaLinha_(registro)]);
      var envio = notificarConclusaoAta_(registro);
      mensagem = 'Ata concluída. ' + (envio.enviado
        ? 'Notificação enviada.'
        : 'Atenção: e-mail não enviado (' + (envio.erro || 'destinatário não configurado') + ').');
    }

    return { ok: true, id: registro.id, status: registro.status, mensagem: mensagem };
  } finally {
    lock.releaseLock();
  }
}

function validarAta_(d) {
  var erros = [];
  if (!String(d.numero || '').trim()) erros.push('Número da ata é obrigatório.');
  if (!String(d.tipoReuniao || '').trim()) erros.push('Tipo de reunião é obrigatório.');
  if (!String(d.dataHora || '').trim()) erros.push('Data e hora são obrigatórias.');
  return erros;
}

function normalizarParticipantes_(lista) {
  if (!Array.isArray(lista)) return [];
  return lista.map(function (p) {
    return {
      nome: String((p && p.nome) || '').trim(),
      cargo: String((p && p.cargo) || '').trim(),
      assinou: !!(p && p.assinou)
    };
  }).filter(function (p) { return p.nome || p.cargo; });
}

function salvarPdfAta_(registro, base64, nome) {
  var pasta = getPastaAtas_();
  // remove PDF anterior, se houver
  if (registro.pdfFileId) {
    try { DriveApp.getFileById(registro.pdfFileId).setTrashed(true); } catch (e) {}
  }
  var bytes = Utilities.base64Decode(base64);
  var nomeArq = 'Ata-' + sanitizarNome_(registro.numero || registro.id) + '.pdf';
  var blob = Utilities.newBlob(bytes, 'application/pdf', nomeArq);
  var arquivo = pasta.createFile(blob);
  return { id: arquivo.getId(), nome: nome || nomeArq };
}

/* ------------------------------------------------------------------ *
 * Consulta
 * ------------------------------------------------------------------ */
function listarAtas(filtro) {
  var aba = getAbaAtas_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  var valores = aba.getRange(2, 1, ultima - 1, CFG_ATAS.COLUNAS.length).getValues();
  var lista = valores.map(ataLinhaParaObjeto_).map(decorarAta_);
  if (filtro === 'concluidas') lista = lista.filter(function (a) { return a.status === CFG_ATAS.STATUS.CONCLUIDA; });
  else if (filtro === 'elaboracao') lista = lista.filter(function (a) { return a.status === CFG_ATAS.STATUS.ELAB; });
  // mais recentes primeiro
  lista.sort(function (a, b) { return String(b.dataCriacao).localeCompare(String(a.dataCriacao)); });
  return lista;
}

function obterAta(id) {
  var achado = localizarLinhaAta_(id);
  if (!achado) return { ok: false, mensagem: 'Ata não encontrada.' };
  return { ok: true, ata: decorarAta_(achado.obj) };
}

function baixarPdfAta(id) {
  var achado = localizarLinhaAta_(id);
  if (!achado) return { ok: false, mensagem: 'Ata não encontrada.' };
  if (!achado.obj.pdfFileId) return { ok: false, mensagem: 'Esta ata ainda não tem PDF anexado.' };
  return pdfComoBase64_(achado.obj.pdfFileId);
}

function excluirAta(id) {
  var achado = localizarLinhaAta_(id);
  if (!achado) return { ok: false, mensagem: 'Ata não encontrada.' };
  if (achado.obj.pdfFileId) {
    try { DriveApp.getFileById(achado.obj.pdfFileId).setTrashed(true); } catch (e) {}
  }
  getAbaAtas_().deleteRow(achado.linha);
  return { ok: true, mensagem: 'Ata excluída.' };
}

function contarAtas() {
  var aba = getAbaAtas_();
  var ultima = aba.getLastRow();
  var r = { total: 0, elaboracao: 0, concluidas: 0 };
  if (ultima < 2) return r;
  var colStatus = CFG_ATAS.COLUNAS.indexOf('status') + 1;
  var status = aba.getRange(2, colStatus, ultima - 1, 1).getValues();
  for (var i = 0; i < status.length; i++) {
    r.total++;
    if (status[i][0] === CFG_ATAS.STATUS.CONCLUIDA) r.concluidas++;
    else r.elaboracao++;
  }
  return r;
}

/* ------------------------------------------------------------------ *
 * Notificação de conclusão
 * ------------------------------------------------------------------ */
function notificarConclusaoAta_(registro) {
  var cfg = getConfiguracoes();
  var destino = String(cfg.ata_email_conclusao || '').trim();
  if (!destino) return { enviado: false, erro: 'destinatário não configurado' };
  try {
    var coop = cfg.coop_nome || 'Cooperativa de Crédito';
    var link = getUrlWebApp_() + '?page=ata&id=' + encodeURIComponent(registro.id);
    var lista = [];
    try { lista = JSON.parse(registro.participantes || '[]'); } catch (e) {}
    var linhasPart = lista.map(function (p) {
      return '<tr><td style="padding:5px 10px;border:1px solid #e0e3e5;font-size:13px;">' + escapar_(p.nome) +
        '</td><td style="padding:5px 10px;border:1px solid #e0e3e5;font-size:13px;">' + escapar_(p.cargo) +
        '</td><td style="padding:5px 10px;border:1px solid #e0e3e5;font-size:13px;">' +
        (p.assinou ? 'Assinou' : 'Não assinou') + '</td></tr>';
    }).join('');

    var html = corpoEmailBase_(coop, 'Ata concluída — ' + escapar_(registro.tipoReuniao),
      '<p>A ata <b>Nº ' + escapar_(registro.numero) + '</b> (' + escapar_(registro.tipoReuniao) +
      ') foi <b style="color:#10b981;">concluída</b> e arquivada no repositório.</p>' +
      '<table style="border-collapse:collapse;width:100%;margin:12px 0;">' +
      '<tr><td style="padding:5px 10px;background:#f2f4f6;font-weight:600;font-size:13px;border:1px solid #e0e3e5;">Data/Hora</td><td style="padding:5px 10px;border:1px solid #e0e3e5;font-size:13px;">' + escapar_(formatarDataHoraBR_(registro.dataHora)) + '</td></tr>' +
      '<tr><td style="padding:5px 10px;background:#f2f4f6;font-weight:600;font-size:13px;border:1px solid #e0e3e5;">Local</td><td style="padding:5px 10px;border:1px solid #e0e3e5;font-size:13px;">' + escapar_(registro.local) + '</td></tr>' +
      '</table>' +
      (linhasPart ? '<p style="font-weight:600;color:#002b5c;margin:12px 0 6px;">Participantes</p>' +
        '<table style="border-collapse:collapse;width:100%;">' + linhasPart + '</table>' : '') +
      botaoEmail_('Abrir no repositório', link), '');

    MailApp.sendEmail({ to: destino, subject: 'Ata Nº ' + registro.numero + ' concluída', htmlBody: html, name: coop + ' — Portal Cooperar' });
    return { enviado: true };
  } catch (e) {
    return { enviado: false, erro: String(e) };
  }
}

function formatarDataHoraBR_(v) {
  if (!v) return '—';
  // valor de datetime-local: "2026-07-03T09:00"
  var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
  if (m) return m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4] + ':' + m[5];
  return String(v);
}
