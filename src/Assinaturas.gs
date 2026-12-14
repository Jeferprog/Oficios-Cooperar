/**
 * Assinaturas.gs
 * Fluxo de duas assinaturas gov.br, uma após a outra.
 *
 * Como funciona (assinatura sequencial via portal gov.br):
 *  1) Ofício é gerado -> status AGUARDANDO_ASSINATURA_1. O 1º signatário recebe e-mail.
 *  2) O 1º signatário baixa o PDF, assina em https://assinador.iti.br/ e envia o
 *     PDF assinado de volta pela aba "Assinaturas".
 *     -> status vira AGUARDANDO_ASSINATURA_2 e o 2º signatário é notificado.
 *  3) O 2º signatário baixa o PDF (já com 1 assinatura), assina no gov.br e envia
 *     de volta. -> status FINALIZADO e o arquivo vai para a pasta de assinados.
 *
 * A contagem de assinaturas é controlada pelo fluxo (não por leitura do PDF),
 * garantindo a ordem "um após o outro".
 */

/**
 * Dados necessários para a tela de assinatura (acessada via link do e-mail).
 * @return {Object} { ok, oficio, proximaOrdem, signatario }
 */
function obterParaAssinatura(numero, token) {
  var achado = localizarLinha_(numero);
  if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
  var o = achado.obj;
  if (String(token) !== String(o.token)) {
    return { ok: false, mensagem: 'Link inválido. Solicite um novo e-mail de assinatura.' };
  }

  var proximaOrdem = 0;
  var signatario = null;
  if (o.status === CFG.STATUS.AGUARDA_1) {
    proximaOrdem = 1;
    signatario = { nome: o.sig1Nome, email: o.sig1Email, cargo: o.sig1Cargo };
  } else if (o.status === CFG.STATUS.AGUARDA_2) {
    proximaOrdem = 2;
    signatario = { nome: o.sig2Nome, email: o.sig2Email, cargo: o.sig2Cargo };
  }

  var d = decorarOficio_(o);
  d.token = o.token; // token já validado
  return { ok: true, oficio: d, proximaOrdem: proximaOrdem, signatario: signatario };
}

/**
 * Retorna o PDF que o próximo signatário deve baixar/assinar, em base64.
 * @return {Object} { ok, base64, filename }
 */
function obterPdfParaAssinar(numero, token) {
  var achado = localizarLinha_(numero);
  if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
  var o = achado.obj;
  if (String(token) !== String(o.token)) return { ok: false, mensagem: 'Link inválido.' };

  var fileId;
  if (o.status === CFG.STATUS.AGUARDA_1) fileId = o.pdfGeradoId;
  else if (o.status === CFG.STATUS.AGUARDA_2) fileId = o.pdfAssinadoId;
  else fileId = o.pdfAssinadoId || o.pdfGeradoId;

  if (!fileId) return { ok: false, mensagem: 'Arquivo PDF indisponível.' };
  return pdfComoBase64_(fileId);
}

/**
 * Download do PDF final (assinado) — usado no Arquivo Histórico.
 */
function baixarPdf(numero, tipo) {
  var achado = localizarLinha_(numero);
  if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
  var o = achado.obj;
  var fileId = (tipo === 'assinado') ? (o.pdfAssinadoId || o.pdfGeradoId)
                                     : (o.pdfGeradoId);
  if (!fileId) return { ok: false, mensagem: 'Arquivo indisponível.' };
  return pdfComoBase64_(fileId);
}

function pdfComoBase64_(fileId) {
  var arquivo = DriveApp.getFileById(fileId);
  var blob = arquivo.getBlob();
  return {
    ok: true,
    base64: Utilities.base64Encode(blob.getBytes()),
    filename: arquivo.getName(),
    mimeType: 'application/pdf'
  };
}

/**
 * Recebe o PDF assinado enviado pelo signatário e avança o fluxo.
 * @param {Object} payload { numero, token, base64, filename }
 * @return {Object} resultado
 */
function registrarAssinatura(payload) {
  payload = payload || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var achado = localizarLinha_(payload.numero);
    if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
    var o = achado.obj;

    if (String(payload.token) !== String(o.token)) {
      return { ok: false, mensagem: 'Link inválido. Solicite um novo e-mail de assinatura.' };
    }
    if (!payload.base64) {
      return { ok: false, mensagem: 'Nenhum arquivo recebido.' };
    }
    if (o.status !== CFG.STATUS.AGUARDA_1 && o.status !== CFG.STATUS.AGUARDA_2) {
      return { ok: false, mensagem: 'Este ofício não está aguardando assinatura (status: ' +
        (CFG.STATUS_LABEL[o.status] || o.status) + ').' };
    }

    var props = PropertiesService.getScriptProperties();
    var bytes = Utilities.base64Decode(payload.base64);
    var nomeArquivo = payload.filename || ('Oficio-' + formatarNumero_(o.numero, o.ano).replace('/', '-') + '-assinado.pdf');
    var blob = Utilities.newBlob(bytes, 'application/pdf', nomeArquivo);

    var ordem;
    if (o.status === CFG.STATUS.AGUARDA_1) {
      // Sem 2º signatário: finaliza diretamente após a 1ª assinatura
      if (!o.sig2Email) {
        var pastaAssinadosDireto = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_ASSINADOS));
        var fDireto = pastaAssinadosDireto.createFile(blob);
        o.pdfAssinadoId = fDireto.getId();
        o.dataAssinatura1 = new Date().toISOString();
        o.status = CFG.STATUS.FINALIZADO;
        atualizarOficio_(achado.linha, o);
        try { notificarFinalizado_(o); } catch (e) {}
        return {
          ok: true,
          finalizado: true,
          mensagem: 'Ofício ' + formatarNumero_(o.numero, o.ano) + ' finalizado com 1 assinatura e arquivado.'
        };
      }

      // 1ª assinatura — 2º signatário a seguir
      var pastaGerados = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_GERADOS));
      var f1 = pastaGerados.createFile(blob);
      o.pdfAssinadoId = f1.getId();
      o.dataAssinatura1 = new Date().toISOString();
      o.status = CFG.STATUS.AGUARDA_2;
      ordem = 1;
      atualizarOficio_(achado.linha, o);

      var envio2 = { enviado: false, erro: '' };
      try { notificarSignatario_(o, 2); envio2.enviado = true; }
      catch (e) { envio2.erro = String(e); }

      return {
        ok: true,
        finalizado: false,
        mensagem: '1ª assinatura registrada. ' +
          (envio2.enviado ? 'O 2º signatário (' + o.sig2Nome + ') foi notificado por e-mail.'
                          : 'Atenção: falha ao notificar o 2º signatário (' + envio2.erro + ').')
      };
    } else {
      // 2ª assinatura -> finaliza
      var pastaAssinados = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_ASSINADOS));
      var fFinal = pastaAssinados.createFile(blob);
      // remove a versão intermediária (1x assinada), se existir
      try { if (o.pdfAssinadoId) DriveApp.getFileById(o.pdfAssinadoId).setTrashed(true); } catch (e) {}
      o.pdfAssinadoId = fFinal.getId();
      o.dataAssinatura2 = new Date().toISOString();
      o.status = CFG.STATUS.FINALIZADO;
      ordem = 2;
      atualizarOficio_(achado.linha, o);

      try { notificarFinalizado_(o); } catch (e) {}

      return {
        ok: true,
        finalizado: true,
        mensagem: 'Ofício ' + formatarNumero_(o.numero, o.ano) +
          ' finalizado com as 2 assinaturas e arquivado.'
      };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reenvia o e-mail de assinatura para o signatário pendente.
 */
function reenviarNotificacao(numero) {
  var achado = localizarLinha_(numero);
  if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
  var o = achado.obj;
  var ordem = (o.status === CFG.STATUS.AGUARDA_1) ? 1 : (o.status === CFG.STATUS.AGUARDA_2 ? 2 : 0);
  if (!ordem) return { ok: false, mensagem: 'Ofício não está aguardando assinatura.' };
  try {
    notificarSignatario_(o, ordem);
    var nome = ordem === 1 ? o.sig1Nome : o.sig2Nome;
    return { ok: true, mensagem: 'Notificação reenviada a ' + nome + '.' };
  } catch (e) {
    return { ok: false, mensagem: 'Falha ao enviar: ' + e };
  }
}
