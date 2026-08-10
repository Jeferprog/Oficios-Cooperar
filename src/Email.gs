/**
 * Email.gs
 * Notificações por e-mail com link direto para o protocolo/assinatura do ofício.
 * Os e-mails são enviados pela conta que implantou o Web App (executeAs: USER_DEPLOYING).
 */

/**
 * Notifica o signatário da vez (ordem 1 ou 2) com link para assinar.
 */
function notificarSignatario_(reg, ordem) {
  var cfg = getConfiguracoes();
  var nome = ordem === 1 ? reg.sig1Nome : reg.sig2Nome;
  var email = ordem === 1 ? reg.sig1Email : reg.sig2Email;
  if (!email) throw new Error('Signatário sem e-mail cadastrado.');

  var numeroFmt = formatarNumero_(reg.numero, reg.ano);
  var link = montarLinkProtocolo_(reg.numero, reg.token);
  var assinadorUrl = cfg.gov_assinador_url || 'https://assinador.iti.br/';
  var coop = cfg.coop_nome || 'Cooperativa de Crédito';

  var assunto = 'Ofício ' + numeroFmt + ' aguardando sua assinatura (gov.br)';

  var passo = ordem === 1
    ? 'Você é o <b>1º signatário</b>. Após sua assinatura, o 2º signatário será notificado automaticamente.'
    : 'Você é o <b>2º signatário</b>. O documento já possui a 1ª assinatura; a sua conclui o processo.';

  var html = corpoEmailBase_(coop,
    'Ofício ' + numeroFmt + ' — solicitação de assinatura',
    '<p>Olá, <b>' + escapar_(nome) + '</b>.</p>' +
    '<p>O ofício <b>' + numeroFmt + '</b>, referente ao associado <b>' + escapar_(reg.associado) +
    '</b> (modalidade ' + escapar_(reg.modalidade) + '), está aguardando sua assinatura eletrônica.</p>' +
    '<p>' + passo + '</p>' +
    tabelaResumoEmail_(reg) +
    '<h3 style="color:#002b5c;margin:24px 0 8px;">Como assinar</h3>' +
    '<ol style="color:#191c1e;font-size:14px;line-height:22px;padding-left:18px;">' +
      '<li>Abra o protocolo do ofício no botão abaixo e <b>baixe o PDF</b>.</li>' +
      '<li>Assine o PDF no portal <a href="' + assinadorUrl + '" style="color:#002b5c;">Assinador gov.br</a> com sua conta gov.br.</li>' +
      '<li>Volte ao protocolo e <b>envie o PDF assinado</b>.</li>' +
    '</ol>' +
    botaoEmail_('Abrir protocolo e assinar', link),
    'Se o botão não funcionar, copie e cole este endereço no navegador:<br>' +
    '<span style="word-break:break-all;color:#43474f;">' + link + '</span>'
  );

  MailApp.sendEmail({ to: email, subject: assunto, htmlBody: html, name: coop + ' — Portal de Ofícios' });
}

/**
 * Notifica criador e signatários que o ofício foi finalizado (2 assinaturas).
 */
function notificarFinalizado_(reg) {
  var cfg = getConfiguracoes();
  var coop = cfg.coop_nome || 'Cooperativa de Crédito';
  var numeroFmt = formatarNumero_(reg.numero, reg.ano);
  var link = montarLinkProtocolo_(reg.numero, reg.token);

  var destinatarios = unico_([reg.criadoPor, reg.sig1Email, reg.sig2Email].filter(function (x) { return x; }));
  if (!destinatarios.length) return;

  var html = corpoEmailBase_(coop,
    'Ofício ' + numeroFmt + ' finalizado',
    '<p>O ofício <b>' + numeroFmt + '</b> (associado <b>' + escapar_(reg.associado) +
    '</b>) foi <b style="color:#10b981;">assinado pelos dois representantes</b> e arquivado.</p>' +
    tabelaResumoEmail_(reg) +
    botaoEmail_('Ver no protocolo', link),
    ''
  );

  MailApp.sendEmail({
    to: destinatarios.join(','),
    subject: 'Ofício ' + numeroFmt + ' finalizado (2 assinaturas)',
    htmlBody: html,
    name: coop + ' — Portal de Ofícios'
  });
}

/* ------------------------------------------------------------------ *
 * Helpers de montagem de e-mail
 * ------------------------------------------------------------------ */

function montarLinkProtocolo_(numero, token) {
  var base = getUrlWebApp_();
  return base + '?page=assinatura&numero=' + encodeURIComponent(numero) + '&token=' + encodeURIComponent(token);
}

function tabelaResumoEmail_(reg) {
  function linha(rot, val) {
    return '<tr>' +
      '<td style="padding:6px 10px;background:#f2f4f6;color:#002b5c;font-weight:600;font-size:13px;border:1px solid #e0e3e5;width:170px;">' + escapar_(rot) + '</td>' +
      '<td style="padding:6px 10px;color:#191c1e;font-size:13px;border:1px solid #e0e3e5;">' + escapar_(val) + '</td>' +
      '</tr>';
  }
  return '<table style="border-collapse:collapse;width:100%;margin:16px 0;">' +
    linha('Modalidade', reg.modalidade) +
    linha('Associado', reg.associado) +
    linha('CPF/CNPJ', textoOuNaoDefinido_(reg.cpfCnpj)) +
    linha('Valor da Operação', moedaOuNaoDefinido_(reg.valorOperacao)) +
    linha('Taxa Negociada', formatarTaxa_(reg.taxaNegociada)) +
    '</table>';
}

function botaoEmail_(texto, url) {
  return '<div style="margin:24px 0;">' +
    '<a href="' + url + '" style="background:#002b5c;color:#ffffff;text-decoration:none;' +
    'padding:12px 22px;border-radius:6px;font-weight:600;font-size:14px;display:inline-block;">' +
    escapar_(texto) + '</a></div>';
}

function corpoEmailBase_(coop, titulo, conteudo, rodapeExtra) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;background:#f7f9fb;padding:24px;">' +
    '<div style="max-width:640px;margin:0 auto;background:#ffffff;border:1px solid #c4c6d0;border-radius:8px;overflow:hidden;">' +
      '<div style="background:#002b5c;color:#ffffff;padding:16px 24px;font-size:16px;font-weight:700;">' +
        escapar_(coop) + ' — Portal de Ofícios' +
      '</div>' +
      '<div style="padding:24px;">' +
        '<h2 style="color:#002b5c;font-size:18px;margin:0 0 12px;">' + escapar_(titulo) + '</h2>' +
        conteudo +
        (rodapeExtra ? '<p style="color:#43474f;font-size:12px;margin-top:20px;">' + rodapeExtra + '</p>' : '') +
      '</div>' +
      '<div style="background:#e0e3e5;color:#43474f;padding:12px 24px;font-size:11px;">' +
        'Mensagem automática do Portal de Ofícios. Não responda a este e-mail.' +
      '</div>' +
    '</div></div>';
}

function escapar_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function unico_(arr) {
  var vis = {}, out = [];
  arr.forEach(function (x) {
    var k = String(x).toLowerCase();
    if (!vis[k]) { vis[k] = true; out.push(x); }
  });
  return out;
}
