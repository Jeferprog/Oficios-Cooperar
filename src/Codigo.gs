/**
 * Codigo.gs
 * Ponto de entrada do Web App e utilitários de renderização HTML.
 */

/**
 * Entrada do Web App. Sempre retorna a SPA (Index). Parâmetros de URL
 * (page, numero, token) são repassados para o cliente para permitir
 * "deep link" a partir do e-mail de notificação (abre direto a assinatura).
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var t = HtmlService.createTemplateFromFile('ui/Index');
  t.INITIAL_PARAMS = JSON.stringify({
    page: params.page || '',
    numero: params.numero || '',
    token: params.token || '',
    id: params.id || ''
  });
  return t.evaluate()
    .setTitle('Portal de Ofícios - Cooperativa de Crédito')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Permite incluir arquivos HTML dentro de outros (padrão do HtmlService).
 * Uso no template: <?!= include('ui/Estilos'); ?>
 */
function include(nomeArquivo) {
  return HtmlService.createHtmlOutputFromFile(nomeArquivo).getContent();
}

/**
 * Dados iniciais entregues ao carregar a interface (usuário, config, contadores, perfil).
 */
function getEstadoInicial() {
  var email = obterEmailUsuario_();
  var perfil = getPerfilUsuario_(email);
  var cfg = getConfiguracoes();
  return {
    usuario: email,
    urlWebApp: getUrlWebApp_(),
    config: cfg,
    contadores: contarPorStatus(),
    perfil: perfil,
    modulosPermitidos: CFG_USUARIOS.MODULOS_PERMITIDOS[perfil] || [],
    abasExtras: CFG_USUARIOS.ABAS_EXTRAS[perfil] || []
  };
}

function obterEmailUsuario_() {
  try {
    return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}
