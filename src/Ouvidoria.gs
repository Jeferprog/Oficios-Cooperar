/**
 * Ouvidoria.gs
 * Módulo "Ouvidoria (RDR)" — Respostas de Demanda de Relacionamento.
 *
 * Fluxo simplificado em relação aos Ofícios:
 *   • Numeração manual (número do RDR digitado no sistema regulatório externo)
 *   • Destinatário = Reclamante (um único campo)
 *   • 1 assinatura (gov.br)
 *   • Geração de documento Word/PDF seguindo o modelo de ofício de ouvidoria
 */

var CFG_RDR = {
  ABA: 'Ouvidoria',
  COLUNAS: [
    'id',               // uuid (chave)
    'numeroRdr',        // digitado manualmente (vem do sistema regulatório)
    'tratamento',       // "Sr." | "Sra." | "" — para compor "Ao Sr./Sra."
    'destinatario',     // nome do reclamante
    'textoReclamacao',  // relato verbatim do reclamante
    'textoResposta',    // resposta da cooperativa (texto livre, \n = novo parágrafo)
    'sigNome',
    'sigEmail',
    'sigCargo',
    'status',           // AGUARDANDO_ASSINATURA | FINALIZADO | CANCELADO
    'token',            // token para link do e-mail
    'dataCriacao',
    'dataFinalizacao',
    'criadoPor',
    'atualizadoEm',
    'docId',            // Google Doc gerado
    'pdfGeradoId',      // PDF antes da assinatura
    'pdfAssinadoId'     // PDF final (após assinatura)
  ],
  STATUS: {
    AGUARDA: 'AGUARDANDO_ASSINATURA',
    FINALIZADO: 'FINALIZADO',
    CANCELADO: 'CANCELADO'
  },
  STATUS_LABEL: {
    AGUARDANDO_ASSINATURA: 'Aguardando assinatura',
    FINALIZADO: 'Finalizado',
    CANCELADO: 'Cancelado'
  }
};

/* ------------------------------------------------------------------ *
 * Infraestrutura da aba (criação preguiçosa + migração de colunas)
 * ------------------------------------------------------------------ */
function getAbaRdr_() {
  var ss = getPlanilha_();
  var aba = ss.getSheetByName(CFG_RDR.ABA);
  if (!aba) {
    aba = ss.insertSheet(CFG_RDR.ABA);
    aba.appendRow(CFG_RDR.COLUNAS);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, CFG_RDR.COLUNAS.length).setFontWeight('bold');
    // Força formato texto nas colunas que o Sheets poderia interpretar como data
    var cN = CFG_RDR.COLUNAS.indexOf('numeroRdr') + 1;
    aba.getRange(2, cN, aba.getMaxRows() - 1, 1).setNumberFormat('@');
  } else {
    var cabecalho = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
    var faltam = CFG_RDR.COLUNAS.filter(function (c) { return cabecalho.indexOf(c) === -1; });
    if (faltam.length) {
      faltam.forEach(function (c) { aba.getRange(1, aba.getLastColumn() + 1).setValue(c); });
      aba.getRange(1, 1, 1, aba.getLastColumn()).setFontWeight('bold');
    }
  }
  return aba;
}

function getPastaRdr_() {
  var props = PropertiesService.getScriptProperties();
  var raiz = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_RAIZ));
  return obterOuCriarSubpasta_(raiz, '04 - Ouvidoria (RDR)');
}

/* ------------------------------------------------------------------ *
 * Conversão linha ↔ objeto
 * ------------------------------------------------------------------ */
function rdrLinhaParaObjeto_(row) {
  var obj = {};
  CFG_RDR.COLUNAS.forEach(function (c, i) { obj[c] = row[i] !== undefined ? row[i] : ''; });
  return obj;
}

function rdrObjetoParaLinha_(obj) {
  return CFG_RDR.COLUNAS.map(function (c) { return obj[c] !== undefined ? obj[c] : ''; });
}

function decorarRdr_(obj) {
  obj.statusLabel = CFG_RDR.STATUS_LABEL[obj.status] || obj.status;
  return obj;
}

/* ------------------------------------------------------------------ *
 * Escrita na planilha (com proteção de tipo texto)
 * ------------------------------------------------------------------ */
function escreverLinhaRdr_(obj, linha) {
  var aba = getAbaRdr_();
  if (!linha) linha = aba.getLastRow() + 1;
  var cN = CFG_RDR.COLUNAS.indexOf('numeroRdr') + 1;
  aba.getRange(linha, cN).setNumberFormat('@');
  var row = rdrObjetoParaLinha_(obj);
  row[cN - 1] = String(row[cN - 1] || '');
  aba.getRange(linha, 1, 1, CFG_RDR.COLUNAS.length).setValues([row]);
  SpreadsheetApp.flush();
  return linha;
}

/* ------------------------------------------------------------------ *
 * Localização de linha
 * ------------------------------------------------------------------ */
function localizarLinhaRdr_(id) {
  var aba = getAbaRdr_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return null;
  var numCols = Math.min(CFG_RDR.COLUNAS.length, aba.getLastColumn());
  var valores = aba.getRange(2, 1, ultima - 1, numCols).getValues();
  var colId = CFG_RDR.COLUNAS.indexOf('id');
  for (var i = 0; i < valores.length; i++) {
    if (String(valores[i][colId] || '') === String(id)) {
      var row = valores[i];
      while (row.length < CFG_RDR.COLUNAS.length) row.push('');
      return { obj: rdrLinhaParaObjeto_(row), linha: i + 2 };
    }
  }
  return null;
}

/* ------------------------------------------------------------------ *
 * API pública (chamada via google.script.run)
 * ------------------------------------------------------------------ */

/**
 * Cria um novo RDR, gera o documento e envia e-mail ao signatário.
 */
function criarRdr(dados) {
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_III, CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return { ok: false, mensagem: String(e) }; }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var cfg = getConfiguracoes();
    var id = Utilities.getUuid();
    var token = Utilities.base64Encode(Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5, id + Date.now()
    )).replace(/[^a-zA-Z0-9]/g, '').substring(0, 24);

    var obj = {
      id: id,
      numeroRdr: String(dados.numeroRdr || '').trim(),
      tratamento: String(dados.tratamento || '').trim(),
      destinatario: String(dados.destinatario || '').trim(),
      textoReclamacao: String(dados.textoReclamacao || '').trim(),
      textoResposta: String(dados.textoResposta || '').trim(),
      sigNome: String(dados.sigNome || cfg.rdr_sig_nome_padrao || '').trim(),
      sigEmail: String(dados.sigEmail || cfg.rdr_sig_email_padrao || '').trim(),
      sigCargo: String(dados.sigCargo || cfg.rdr_sig_cargo_padrao || '').trim(),
      status: CFG_RDR.STATUS.AGUARDA,
      token: token,
      dataCriacao: new Date().toISOString(),
      dataFinalizacao: '',
      criadoPor: obterEmailUsuario_(),
      atualizadoEm: new Date().toISOString(),
      docId: '',
      pdfGeradoId: '',
      pdfAssinadoId: ''
    };

    // Gera o documento
    var res = construirDocRdr_(obj, cfg);
    obj.docId = res.docId;
    obj.pdfGeradoId = res.pdfId;

    escreverLinhaRdr_(obj);
    notificarAssinaturaRdr_(obj, cfg);
    return { ok: true, mensagem: 'RDR criado e e-mail enviado ao signatário.', id: id };
  } catch (e) {
    return { ok: false, mensagem: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lista RDRs. filtro: 'pendentes' | 'finalizados' | 'todos' (padrão)
 */
function listarRdrs(filtro) {
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_III, CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return []; }
  var aba = getAbaRdr_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  var numCols = Math.min(CFG_RDR.COLUNAS.length, aba.getLastColumn());
  var valores = aba.getRange(2, 1, ultima - 1, numCols).getValues();
  var lista = [];
  for (var i = 0; i < valores.length; i++) {
    var row = valores[i];
    while (row.length < CFG_RDR.COLUNAS.length) row.push('');
    var obj = rdrLinhaParaObjeto_(row);
    if (!String(obj.id || '').trim()) continue;
    lista.push(decorarRdr_(obj));
  }
  if (filtro === 'pendentes') lista = lista.filter(function (r) { return r.status === CFG_RDR.STATUS.AGUARDA; });
  else if (filtro === 'finalizados') lista = lista.filter(function (r) { return r.status === CFG_RDR.STATUS.FINALIZADO; });
  lista.sort(function (a, b) { return String(b.dataCriacao).localeCompare(String(a.dataCriacao)); });
  return lista;
}

/**
 * Retorna dados de um RDR pelo id + token (para deep-link de assinatura).
 */
function obterRdrParaAssinatura(id, token) {
  var achado = localizarLinhaRdr_(id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (String(obj.token) !== String(token)) return { ok: false, mensagem: 'Token inválido.' };
  if (obj.status !== CFG_RDR.STATUS.AGUARDA) return { ok: false, mensagem: 'Este RDR já foi finalizado ou cancelado.' };
  return { ok: true, rdr: decorarRdr_(obj) };
}

/**
 * Retorna o PDF atual (pré-assinatura) como base64.
 */
function obterPdfRdrParaAssinar(id, token) {
  var achado = localizarLinhaRdr_(id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (String(obj.token) !== String(token)) return { ok: false, mensagem: 'Token inválido.' };
  if (!obj.pdfGeradoId) return { ok: false, mensagem: 'PDF ainda não gerado.' };
  var r = pdfComoBase64_(obj.pdfGeradoId);
  if (!r.ok) return r;
  r.filename = 'RDR-' + sanitizarNome_(obj.numeroRdr) + '-' + sanitizarNome_(obj.destinatario) + '.pdf';
  return r;
}

/**
 * Registra a assinatura: salva o PDF assinado no Drive e finaliza o RDR.
 */
function registrarAssinaturaRdr(payload) {
  if (!payload || !payload.base64) return { ok: false, mensagem: 'PDF assinado não recebido.' };
  var achado = localizarLinhaRdr_(payload.id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (String(obj.token) !== String(payload.token)) return { ok: false, mensagem: 'Token inválido.' };
  if (obj.status !== CFG_RDR.STATUS.AGUARDA) return { ok: false, mensagem: 'Este RDR não está aguardando assinatura.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var pasta = getPastaRdr_();
    var bytes = Utilities.base64Decode(payload.base64);
    var nomePdf = 'RDR-' + sanitizarNome_(obj.numeroRdr) + '-' + sanitizarNome_(obj.destinatario) + '-assinado.pdf';
    var blob = Utilities.newBlob(bytes, 'application/pdf', nomePdf);
    var arquivo = pasta.createFile(blob);

    // Descarta o PDF de rascunho
    if (obj.pdfGeradoId) {
      try { DriveApp.getFileById(obj.pdfGeradoId).setTrashed(true); } catch (e) {}
    }

    obj.pdfAssinadoId = arquivo.getId();
    obj.status = CFG_RDR.STATUS.FINALIZADO;
    obj.dataFinalizacao = new Date().toISOString();
    obj.atualizadoEm = new Date().toISOString();
    obj.pdfGeradoId = '';
    escreverLinhaRdr_(obj, achado.linha);

    return { ok: true, mensagem: 'RDR finalizado e arquivado com sucesso.' };
  } catch (e) {
    return { ok: false, mensagem: String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Baixa o PDF assinado de um RDR finalizado.
 */
function baixarPdfRdr(id) {
  var achado = localizarLinhaRdr_(id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (!obj.pdfAssinadoId) return { ok: false, mensagem: 'PDF assinado não disponível.' };
  var r = pdfComoBase64_(obj.pdfAssinadoId);
  if (!r.ok) return r;
  r.filename = 'RDR-' + sanitizarNome_(obj.numeroRdr) + '-' + sanitizarNome_(obj.destinatario) + '-assinado.pdf';
  return r;
}

/**
 * Reenvia o e-mail de notificação de assinatura.
 */
function reenviarNotificacaoRdr(id) {
  var achado = localizarLinhaRdr_(id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (obj.status !== CFG_RDR.STATUS.AGUARDA) return { ok: false, mensagem: 'RDR não está aguardando assinatura.' };
  var cfg = getConfiguracoes();
  notificarAssinaturaRdr_(obj, cfg);
  return { ok: true, mensagem: 'E-mail reenviado para ' + obj.sigEmail + '.' };
}

/**
 * Cancela um RDR pendente.
 */
function cancelarRdr(id) {
  var achado = localizarLinhaRdr_(id);
  if (!achado) return { ok: false, mensagem: 'RDR não encontrado.' };
  var obj = achado.obj;
  if (obj.status !== CFG_RDR.STATUS.AGUARDA) return { ok: false, mensagem: 'Apenas RDRs pendentes podem ser cancelados.' };
  obj.status = CFG_RDR.STATUS.CANCELADO;
  obj.atualizadoEm = new Date().toISOString();
  escreverLinhaRdr_(obj, achado.linha);
  return { ok: true, mensagem: 'RDR cancelado.' };
}

/**
 * Contadores por status (para badges da UI).
 */
function contarRdrPorStatus() {
  var lista = listarRdrs('todos');
  var pendentes = 0, finalizados = 0;
  lista.forEach(function (r) {
    if (r.status === CFG_RDR.STATUS.AGUARDA) pendentes++;
    else if (r.status === CFG_RDR.STATUS.FINALIZADO) finalizados++;
  });
  return { pendentes: pendentes, finalizados: finalizados, total: lista.length };
}

/* ------------------------------------------------------------------ *
 * Notificação por e-mail
 * ------------------------------------------------------------------ */
function notificarAssinaturaRdr_(obj, cfg) {
  if (!obj.sigEmail) return;
  try {
    var coop = cfg.coop_nome || 'Cooperativa de Crédito';
    var base = getUrlWebApp_();
    var link = base + '?page=ouvidoria&id=' + encodeURIComponent(obj.id) + '&token=' + encodeURIComponent(obj.token);

    var html = corpoEmailBase_(coop, 'Assinatura de RDR — Resposta de Ouvidoria',
      '<p>Prezado(a) <b>' + escapar_(obj.sigNome) + '</b>,</p>' +
      '<p>A Cooperativa <b>' + escapar_(coop) + '</b> solicita sua assinatura eletrônica (gov.br) ' +
      'na resposta à RDR <b>Nº ' + escapar_(obj.numeroRdr) + '</b>, ' +
      'referente ao reclamante <b>' + escapar_(obj.destinatario) + '</b>.</p>' +
      botaoEmail_('Assinar agora', link) +
      '<p style="font-size:12px;color:#666;">Acesse o link acima, baixe o PDF e assine no ' +
      '<a href="https://assinador.iti.br/" style="color:#0d47a1;">Assinador gov.br</a>. ' +
      'Em seguida, envie o PDF assinado pelo mesmo link.</p>', '');

    MailApp.sendEmail({
      to: obj.sigEmail,
      subject: 'Assinatura pendente — RDR Nº ' + obj.numeroRdr,
      htmlBody: html,
      name: coop + ' — Portal Cooperar'
    });
  } catch (e) {
    Logger.log('Erro ao enviar e-mail RDR: ' + e);
  }
}

/* ------------------------------------------------------------------ *
 * Geração do documento (modelo de ofício de Ouvidoria)
 * ------------------------------------------------------------------ */
function construirDocRdr_(obj, cfg) {
  var pasta = getPastaRdr_();
  var azul = '#002b5c';

  var nomeBase = 'RDR-' + sanitizarNome_(obj.numeroRdr) + '-' + sanitizarNome_(obj.destinatario);
  var doc = DocumentApp.create(nomeBase);
  var corpo = doc.getBody();

  // Margens: top 34, bottom 48, left 48, right 48 (pt)
  try { corpo.setPageWidth(595.3).setPageHeight(841.9); } catch (e) {}
  corpo.setMarginTop(34).setMarginBottom(48).setMarginLeft(48).setMarginRight(48);

  // ── Cabeçalho: logo à direita (coluna esquerda vazia ou nome coop pequeno) ──
  var logoBlob = obterLogoBlob_(cfg, 'cabecalho');
  var cab = corpo.appendTable([['', '']]);
  cab.setBorderWidth(0);
  var cEsq = cab.getRow(0).getCell(0), cDir = cab.getRow(0).getCell(1);
  cEsq.setWidth(340).setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0);
  cDir.setWidth(148).setPaddingTop(0).setPaddingBottom(0).setPaddingRight(0);
  cDir.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  var pLogo = cDir.getChild(0).asParagraph();
  pLogo.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
  if (logoBlob) {
    try { dimensionarLogo_(pLogo.appendInlineImage(logoBlob), 130, 70); } catch (e) {}
  }
  var pEsq = cEsq.getChild(0).asParagraph();
  pEsq.editAsText().setText('').setFontSize(9);

  corpo.appendParagraph('').setSpacingAfter(6);

  // ── Destinatário ──
  var tratTitle = obj.tratamento ? 'Ao ' + obj.tratamento + ' ' : 'À ';
  var pDest = corpo.appendParagraph(tratTitle + obj.destinatario);
  pDest.editAsText().setBold(true).setFontSize(11).setForegroundColor(azul);
  pDest.setSpacingAfter(6);

  // ── Referência ──
  var pRef = corpo.appendParagraph('Ref.: RDR n°.: ' + obj.numeroRdr);
  pRef.editAsText().setBold(true).setFontSize(11).setForegroundColor(azul);
  pRef.setSpacingAfter(12);

  // ── Abertura: identidade da cooperativa + cargo do signatário ──
  var nomeCompleto = cfg.coop_nome_completo || cfg.coop_nome || 'A Cooperativa';
  var cnpj = cfg.coop_cnpj ? ', CNPJ ' + cfg.coop_cnpj : '';
  var endereco = cfg.coop_endereco ? ', com sede em ' + cfg.coop_endereco : '';
  var cargo = obj.sigCargo || 'Diretor';
  var nomeSig = obj.sigNome || '';

  var textoAbertura = nomeCompleto.toUpperCase() + cnpj + endereco +
    ', neste ato representada por seu/sua ' + cargo + ' ' + nomeSig +
    ', vem pela presente apresentar a seguinte resposta:';

  var pAb = corpo.appendParagraph(textoAbertura);
  var tAb = pAb.editAsText();
  tAb.setFontSize(11).setForegroundColor('#000000').setBold(false);
  // Destaca o nome da cooperativa em negrito (primeiros N caracteres)
  var nomeLen = nomeCompleto.toUpperCase().length;
  tAb.setBold(0, nomeLen - 1, true);
  pAb.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
  pAb.setSpacingAfter(10);

  // ── Recepção da RDR ──
  var pRec = corpo.appendParagraph(
    'A ' + (cfg.coop_nome || 'Cooperativa') + ' informa que recepcionou RDR nº. ' + obj.numeroRdr +
    ', o qual foi registrado por ' + (obj.tratamento ? obj.tratamento + ' ' : '') + obj.destinatario +
    ', relatando a seguinte situação:'
  );
  pRec.editAsText().setFontSize(11).setForegroundColor('#000000').setBold(false);
  pRec.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
  pRec.setIndentStart(24);
  pRec.setSpacingAfter(6);

  // ── Texto da reclamação (indentado, itálico) ──
  var linhasRec = String(obj.textoReclamacao || '').split('\n');
  linhasRec.forEach(function (linha, idx) {
    var p = corpo.appendParagraph(linha);
    p.editAsText().setFontSize(10).setItalic(true).setForegroundColor('#333333');
    p.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
    p.setIndentStart(48).setIndentFirstLine(0);
    p.setSpacingAfter(idx === linhasRec.length - 1 ? 10 : 4);
  });

  // ── Texto da resposta ──
  var linhasResp = String(obj.textoResposta || '').split('\n');
  linhasResp.forEach(function (linha) {
    var p = corpo.appendParagraph(linha);
    p.editAsText().setFontSize(11).setForegroundColor('#000000').setBold(false);
    p.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
    p.setSpacingAfter(8);
  });

  // ── Encerramento ──
  var pEnc = corpo.appendParagraph(
    'Agradecemos e permanecemos à disposição para qualquer esclarecimento adicional.'
  );
  pEnc.editAsText().setFontSize(11).setForegroundColor('#000000').setBold(false);
  pEnc.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
  pEnc.setSpacingAfter(20);

  // ── Local e data ──
  var cidade = cfg.coop_cidade || 'Local';
  var hoje = new Date();
  var dataExtenso = cidade + ', ' + hoje.getDate() + ' de ' + MESES_PT[hoje.getMonth()] + ' de ' + hoje.getFullYear() + '.';
  var pData = corpo.appendParagraph(dataExtenso);
  pData.editAsText().setFontSize(11).setForegroundColor('#000000').setBold(false);
  pData.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  pData.setSpacingAfter(32);

  // ── Assinatura (único signatário) ──
  var pLinha = corpo.appendParagraph('_____________________________');
  pLinha.editAsText().setFontSize(11).setForegroundColor('#000000');
  pLinha.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  pLinha.setSpacingAfter(2);

  var pNomeSig = corpo.appendParagraph(obj.sigNome || '');
  pNomeSig.editAsText().setBold(true).setFontSize(11).setForegroundColor(azul);
  pNomeSig.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  pNomeSig.setSpacingAfter(2);

  if (obj.sigCargo) {
    var pCargo = corpo.appendParagraph(obj.sigCargo);
    pCargo.editAsText().setFontSize(10).setForegroundColor('#43474f').setBold(false);
    pCargo.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }

  doc.saveAndClose();

  // Exporta para PDF e salva na pasta de Ouvidoria
  var pdfBlob = DriveApp.getFileById(doc.getId()).getAs('application/pdf');
  pdfBlob.setName(nomeBase + '.pdf');
  var pdfFile = pasta.createFile(pdfBlob);

  // Move o Google Doc para a mesma pasta
  moverArquivo_(DriveApp.getFileById(doc.getId()), pasta);

  return { docId: doc.getId(), pdfId: pdfFile.getId(), docUrl: doc.getUrl() };
}
