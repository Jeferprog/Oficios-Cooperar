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
    'atualizadoEm',
    'docGeradoId',     // Google Doc do rascunho gerado
    'pdfGeradoId'      // PDF do rascunho gerado
  ],
  STATUS: { ELAB: 'EM_ELABORACAO', CONCLUIDA: 'CONCLUIDA' },
  STATUS_LABEL: { EM_ELABORACAO: 'Em elaboração', CONCLUIDA: 'Concluída' }
};

/* ------------------------------------------------------------------ *
 * Infraestrutura da aba (criação preguiçosa + migração de colunas)
 * ------------------------------------------------------------------ */
function getAbaAtas_() {
  var ss = getPlanilha_();
  var aba = ss.getSheetByName(CFG_ATAS.ABA);
  if (!aba) {
    aba = ss.insertSheet(CFG_ATAS.ABA);
    aba.appendRow(CFG_ATAS.COLUNAS);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, CFG_ATAS.COLUNAS.length).setFontWeight('bold');
    var cN = CFG_ATAS.COLUNAS.indexOf('numero') + 1;
    var cD = CFG_ATAS.COLUNAS.indexOf('dataHora') + 1;
    aba.getRange(2, cN, aba.getMaxRows() - 1, 1).setNumberFormat('@');
    aba.getRange(2, cD, aba.getMaxRows() - 1, 1).setNumberFormat('@');
  } else {
    // Migração: adiciona colunas que faltam se a aba foi criada em versão anterior
    var cabecalho = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
    var faltam = CFG_ATAS.COLUNAS.filter(function (c) { return cabecalho.indexOf(c) === -1; });
    if (faltam.length) {
      faltam.forEach(function (c) { aba.getRange(1, aba.getLastColumn() + 1).setValue(c); });
      aba.getRange(1, 1, 1, aba.getLastColumn()).setFontWeight('bold');
    }
  }
  return aba;
}

/**
 * Grava a linha da ata forçando as colunas numero e dataHora como texto,
 * para o Google Sheets não interpretá-las como data. Usa flush() para
 * garantir que a escrita seja commitada antes de retornar.
 */
function escreverLinhaAta_(obj, linha) {
  var aba = getAbaAtas_();
  if (!linha) linha = aba.getLastRow() + 1;
  var cN = CFG_ATAS.COLUNAS.indexOf('numero') + 1;
  var cD = CFG_ATAS.COLUNAS.indexOf('dataHora') + 1;
  aba.getRange(linha, cN).setNumberFormat('@');
  aba.getRange(linha, cD).setNumberFormat('@');
  // converte campos de texto sensíveis para garantir que não sejam Date
  var row = ataObjetoParaLinha_(obj);
  row[cN - 1] = String(row[cN - 1] || '');
  row[cD - 1] = String(row[cD - 1] || '');
  aba.getRange(linha, 1, 1, CFG_ATAS.COLUNAS.length).setValues([row]);
  SpreadsheetApp.flush();
  return linha;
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
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_II, CFG_USUARIOS.PERFIS.PERFIL_III,
    CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return { ok: false, mensagem: String(e) }; }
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

    // Grava (colunas numero/dataHora forçadas como texto para o Sheets não
    // converter "06/2026" em data)
    var linhaGravada = escreverLinhaAta_(registro, existente ? existente.linha : null);

    var mensagem = 'Ata salva.';
    // Conclusão + notificação
    if (dados.concluir) {
      if (registro.status !== CFG_ATAS.STATUS.CONCLUIDA) {
        registro.dataConclusao = new Date().toISOString();
      }
      registro.status = CFG_ATAS.STATUS.CONCLUIDA;
      escreverLinhaAta_(registro, linhaGravada);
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
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_II, CFG_USUARIOS.PERFIS.PERFIL_III,
    CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return []; }
  var aba = getAbaAtas_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  // lê até onde há dados (respeitando o máximo de colunas configurado)
  var numCols = Math.min(CFG_ATAS.COLUNAS.length, aba.getLastColumn());
  var valores = aba.getRange(2, 1, ultima - 1, numCols).getValues();
  var lista = [];
  for (var i = 0; i < valores.length; i++) {
    // garante que a linha tem tamanho adequado (preenche colunas extras com '')
    var row = valores[i];
    while (row.length < CFG_ATAS.COLUNAS.length) row.push('');
    var obj = ataLinhaParaObjeto_(row);
    if (!String(obj.id || '').trim()) continue; // ignora linhas vazias/sem id
    lista.push(decorarAta_(obj));
  }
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

/* ------------------------------------------------------------------ *
 * Geração do documento da ata (rascunho) — modelo Cresol
 * ------------------------------------------------------------------ */

/**
 * Gera (ou regenera) o documento da ata a partir dos campos e retorna a URL
 * do Google Doc (editável) mais o PDF exportado.
 */
function gerarAtaDocumento(id) {
  var achado = localizarLinhaAta_(id);
  if (!achado) return { ok: false, mensagem: 'Ata não encontrada.' };
  var reg = achado.obj;
  var participantes = [];
  try { participantes = JSON.parse(reg.participantes || '[]'); } catch (e) {}

  // descarta rascunho anterior
  ['docGeradoId', 'pdfGeradoId'].forEach(function (k) {
    if (reg[k]) { try { DriveApp.getFileById(reg[k]).setTrashed(true); } catch (e) {} }
  });

  var res = construirDocAta_(reg, participantes);
  reg.docGeradoId = res.docId;
  reg.pdfGeradoId = res.pdfId;
  reg.atualizadoEm = new Date().toISOString();
  escreverLinhaAta_(reg, achado.linha);

  return { ok: true, docUrl: res.docUrl, mensagem: 'Documento (rascunho) gerado. Abra para revisar, imprimir e coletar as assinaturas.' };
}

function baixarRascunhoAta(id) {
  var achado = localizarLinhaAta_(id);
  if (!achado || !achado.obj.pdfGeradoId) return { ok: false, mensagem: 'Rascunho ainda não gerado.' };
  return pdfComoBase64_(achado.obj.pdfGeradoId);
}

function construirDocAta_(reg, participantes) {
  var cfg = getConfiguracoes();
  var pasta = getPastaAtas_();
  var azul = '#002b5c', cinza = '#43474f';

  var nomeBase = 'Ata-' + sanitizarNome_(reg.numero || reg.id) + '-' + sanitizarNome_(reg.tipoReuniao);
  var doc = DocumentApp.create(nomeBase);
  var corpo = doc.getBody();
  try { corpo.setPageWidth(595.3).setPageHeight(841.9); } catch (e) {}
  corpo.setMarginTop(40).setMarginBottom(36).setMarginLeft(56).setMarginRight(56);

  // Cabeçalho: logo à esquerda + identificação da cooperativa à direita
  var logoBlob = obterLogoBlob_(cfg, 'cabecalho');
  var cab = corpo.appendTable([['', '']]);
  cab.setBorderWidth(0);
  var cLogo = cab.getRow(0).getCell(0), cId = cab.getRow(0).getCell(1);
  cLogo.setWidth(120).setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0);
  cId.setWidth(370).setPaddingTop(0).setPaddingBottom(0).setPaddingRight(0);
  cLogo.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  var pl = cLogo.getChild(0).asParagraph();
  if (logoBlob) { try { dimensionarLogo_(pl.appendInlineImage(logoBlob), 110, 66); } catch (e) {} }
  var idP = cId.getChild(0).asParagraph();
  idP.editAsText().setText(cfg.coop_nome_completo || cfg.coop_nome || 'Cooperativa').setBold(true).setFontSize(9).setForegroundColor(azul);
  function addId(rot) {
    var p = cId.appendParagraph(rot);
    p.setBold(false).setFontSize(8);
    p.editAsText().setForegroundColor(cinza);
  }
  if (cfg.coop_cnpj) addId('CNPJ: ' + cfg.coop_cnpj);
  if (cfg.coop_nire) addId('NIRE: ' + cfg.coop_nire);
  if (cfg.coop_endereco) addId('Endereço: ' + cfg.coop_endereco);
  if (cfg.coop_telefone) addId('Telefone: ' + cfg.coop_telefone);

  // Título
  var titulo = corpo.appendParagraph('ATA Nº ' + String(reg.numero || '').trim() + ' — ' + (reg.tipoReuniao || ''));
  titulo.setBold(true).setFontSize(12).setSpacingBefore(14).setSpacingAfter(10);
  titulo.editAsText().setForegroundColor(azul);

  // Seções
  secaoAta_(corpo, 'I. DATA, HORA E LOCAL:', dataHoraFormalAta_(reg.dataHora) + (reg.local ? ', na ' + reg.local : '') + '.');
  var nomes = participantes.map(function (p) { return p.nome + (p.cargo ? ' (' + p.cargo + ')' : ''); }).filter(function (x) { return x; });
  secaoAta_(corpo, 'II. PARTICIPANTES:', nomes.length ? nomes.join('; ') + '.' : '—');
  secaoAta_(corpo, 'III. PAUTA:', reg.pauta || '—');
  secaoAta_(corpo, 'IV. DELIBERAÇÕES:', reg.deliberacoes || '—');

  var fecho = corpo.appendParagraph('Nada mais havendo a tratar, foi encerrada a reunião e lavrada a presente ata, que segue assinada pelos participantes.');
  fecho.setFontSize(10).setSpacingBefore(8).setSpacingAfter(16).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);

  var ld = corpo.appendParagraph((cfg.coop_cidade || '') + ', ' + dataPorExtenso_(dataDaAta_(reg.dataHora)) + '.');
  ld.setFontSize(10).setSpacingAfter(14).setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  // Tabela de participantes (Nome | Cargo | Assinatura) — assinatura física
  var linhas = [['Participantes (nome)', 'Cargo', 'Assinatura']];
  participantes.forEach(function (p) { linhas.push([p.nome || '', p.cargo || '', '']); });
  if (!participantes.length) linhas.push(['', '', '']);
  var tab = corpo.appendTable(linhas);
  tab.setBorderColor('#c4c6d0').setBorderWidth(0.5);
  var hr = tab.getRow(0);
  for (var c = 0; c < 3; c++) {
    hr.getCell(c).setBackgroundColor('#f2f4f6');
    hr.getCell(c).editAsText().setBold(true).setFontSize(9).setForegroundColor(azul);
  }
  for (var r = 1; r < tab.getNumRows(); r++) {
    for (var cc = 0; cc < 3; cc++) tab.getRow(r).getCell(cc).editAsText().setFontSize(9);
    tab.getRow(r).getCell(2).setWidth(190);
    tab.getRow(r).getCell(2).appendParagraph(''); // espaço para assinar
  }

  doc.saveAndClose();
  var arqDoc = DriveApp.getFileById(doc.getId());
  moverArquivo_(arqDoc, pasta);
  try { var email = obterEmailUsuario_(); if (email) arqDoc.addEditor(email); } catch (e) {}
  var pdfFile = pasta.createFile(arqDoc.getAs('application/pdf').setName(nomeBase + '.pdf'));
  return { docId: doc.getId(), pdfId: pdfFile.getId(), docUrl: doc.getUrl() };
}

function secaoAta_(corpo, titulo, texto) {
  var p = corpo.appendParagraph('');
  var t = p.editAsText();
  t.setText(titulo + ' ' + texto);
  p.setFontSize(10).setSpacingAfter(8).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
  t.setBold(false);
  if (titulo.length > 0) t.setBold(0, titulo.length - 1, true);
  return p;
}

function dataDaAta_(v) {
  var d = new Date(v);
  return isNaN(d.getTime()) ? new Date() : d;
}

/**
 * Data por extenso no estilo formal de ata: "Aos 03 dias do mês de julho de
 * 2026, às 09:00 horas". Lê a data/hora do valor do input datetime-local.
 */
function dataHoraFormalAta_(v) {
  var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
  if (m) {
    var mesIdx = parseInt(m[2], 10) - 1;
    return 'Aos ' + m[3] + ' dias do mês de ' + (MESES_PT[mesIdx] || '') +
      ' de ' + m[1] + ', às ' + m[4] + ':' + m[5] + ' horas';
  }
  // fallback para dados antigos
  var d = dataDaAta_(v);
  return 'Aos ' + ('0' + d.getDate()).slice(-2) + ' dias do mês de ' +
    MESES_PT[d.getMonth()] + ' de ' + d.getFullYear();
}
