/**
 * ============================================================================
 *  Portal de Ofícios — CÓDIGO DO SERVIDOR (arquivo único)
 * ============================================================================
 *  Este arquivo é a CONCATENAÇÃO de todos os arquivos .gs de /src, gerado por
 *  tools/build_dist.py para facilitar a instalação MANUAL: basta colar TODO
 *  este conteúdo em um único arquivo de Script (ex.: "Codigo.gs") no editor
 *  do Apps Script.
 *
 *  Assim, a constante CFG e todas as funções ficam no mesmo projeto e o erro
 *  "CFG is not defined" não ocorre.
 *
 *  (Quem usa clasp deve usar os arquivos modulares em /src, não este bundle.)
 * ============================================================================
 */


// ===================== [ Config.gs ] =====================

/**
 * Config.gs
 * Constantes centrais e leitura/escrita de configurações do sistema.
 *
 * IDs de infraestrutura (planilha e pastas do Drive) ficam em PropriedadesDoScript
 * e são preenchidos automaticamente por setupSistema() (ver Setup.gs).
 *
 * Configurações editáveis pelo usuário (nome da cooperativa, cidade, cabeçalho,
 * signatários padrão) ficam na aba "Configuracoes" da planilha, em formato
 * chave/valor, para facilitar ajustes sem mexer no código.
 */

var CFG = {
  // Nomes das abas da planilha
  ABA_OFICIOS: 'Oficios',
  ABA_CONFIG: 'Configuracoes',

  // Chaves nas Propriedades do Script (infraestrutura)
  PROP_SPREADSHEET_ID: 'SPREADSHEET_ID',
  PROP_PASTA_RAIZ: 'PASTA_RAIZ_ID',
  PROP_PASTA_GERADOS: 'PASTA_GERADOS_ID',
  PROP_PASTA_ASSINADOS: 'PASTA_ASSINADOS_ID',

  // Estados do ofício ao longo do fluxo de assinatura
  STATUS: {
    RASCUNHO: 'RASCUNHO',
    AGUARDA_1: 'AGUARDANDO_ASSINATURA_1',
    AGUARDA_2: 'AGUARDANDO_ASSINATURA_2',
    FINALIZADO: 'FINALIZADO',
    CANCELADO: 'CANCELADO'
  },

  // Rótulos amigáveis para exibição
  STATUS_LABEL: {
    RASCUNHO: 'Rascunho',
    AGUARDANDO_ASSINATURA_1: 'Aguardando 1ª assinatura',
    AGUARDANDO_ASSINATURA_2: 'Aguardando 2ª assinatura',
    FINALIZADO: 'Finalizado',
    CANCELADO: 'Cancelado'
  },

  // Ordem exata das colunas na aba "Oficios".
  // Alterar aqui exige recriar/migrar a planilha.
  COLUNAS: [
    'numero',            // inteiro sequencial
    'ano',               // ano de criação
    'dataCriacao',       // ISO string
    'modalidade',        // "7698 - MICRO CRÉDITO PNMPO PJ - PRÉ"
    'associado',
    'cpfCnpj',
    'valorOperacao',     // número (centavos convertidos para float)
    'prazoOperacao',     // texto livre (ex.: "36 meses")
    'taxaNegociada',     // número (ex.: 1.50)
    'finalidade',
    'produtosAtivos',
    'garantias',
    'motivoParecer',
    'sig1Nome',
    'sig1Email',
    'sig1Cargo',
    'sig2Nome',
    'sig2Email',
    'sig2Cargo',
    'status',
    'dataAssinatura1',
    'dataAssinatura2',
    'docId',             // ID do Google Doc gerado
    'pdfGeradoId',       // ID do PDF sem assinatura
    'pdfAssinadoId',     // ID do PDF final (2 assinaturas)
    'token',             // token para o link de protocolo no e-mail
    'criadoPor',         // e-mail de quem gerou
    'atualizadoEm'
  ],

  // Valores padrão da aba "Configuracoes" (usados na primeira execução)
  CONFIG_PADRAO: {
    coop_nome: 'Cooperativa de Crédito',
    coop_cidade: 'Nova Candelária/RS',
    coop_destinatario: 'À Diretoria de Crédito',
    oficio_assunto_prefixo: 'Abertura de Parâmetro',
    sig1_nome_padrao: '',
    sig1_email_padrao: '',
    sig1_cargo_padrao: 'Representante da Cooperativa',
    sig2_nome_padrao: '',
    sig2_email_padrao: '',
    sig2_cargo_padrao: 'Representante da Cooperativa',
    gov_assinador_url: 'https://assinador.iti.br/',
    numero_inicial: 1,
    logo_file_id: '',
    logo_marca_dagua_file_id: '',
    ata_email_conclusao: '',
    // Identificação usada no cabeçalho do documento da ata
    coop_nome_completo: '',
    coop_cnpj: '',
    coop_nire: '',
    coop_endereco: '',
    coop_telefone: '',
    // Signatário padrão para respostas de Ouvidoria (RDR)
    rdr_sig_nome_padrao: '',
    rdr_sig_email_padrao: '',
    rdr_sig_cargo_padrao: ''
  }
};

/**
 * Retorna a planilha principal do sistema.
 */
function getPlanilha_() {
  var id = PropertiesService.getScriptProperties().getProperty(CFG.PROP_SPREADSHEET_ID);
  if (!id) {
    throw new Error('Sistema não configurado. Execute a função setupSistema() uma vez no editor do Apps Script.');
  }
  return SpreadsheetApp.openById(id);
}

/**
 * Retorna a aba de ofícios.
 */
function getAbaOficios_() {
  return getPlanilha_().getSheetByName(CFG.ABA_OFICIOS);
}

/**
 * Lê todas as configurações editáveis (aba "Configuracoes") como objeto.
 */
function getConfiguracoes() {
  var aba = getPlanilha_().getSheetByName(CFG.ABA_CONFIG);
  var obj = {};
  if (!aba) return obj;
  var valores = aba.getDataRange().getValues();
  for (var i = 1; i < valores.length; i++) {
    var chave = String(valores[i][0] || '').trim();
    if (chave) obj[chave] = valores[i][1];
  }
  return obj;
}

/**
 * Salva um conjunto de configurações (merge com as existentes).
 * @param {Object} novas pares chave/valor a atualizar.
 */
function salvarConfiguracoes(novas) {
  verificarAcesso_([CFG_USUARIOS.PERFIS.ADMIN]);
  var aba = getPlanilha_().getSheetByName(CFG.ABA_CONFIG);
  var valores = aba.getDataRange().getValues();
  var mapaLinha = {};
  for (var i = 1; i < valores.length; i++) {
    mapaLinha[String(valores[i][0]).trim()] = i + 1; // linha 1-indexada
  }
  Object.keys(novas).forEach(function (chave) {
    var valor = novas[chave];
    if (mapaLinha[chave]) {
      aba.getRange(mapaLinha[chave], 2).setValue(valor);
    } else {
      aba.appendRow([chave, valor]);
    }
  });
  return getConfiguracoes();
}

/**
 * URL pública do web app implantado. Usado nos links de e-mail.
 */
function getUrlWebApp_() {
  return ScriptApp.getService().getUrl();
}

/* ------------------------------------------------------------------ *
 * Logos dos documentos (armazenados como arquivos no Drive)
 * Slots:
 *   'cabecalho'  -> logo_file_id            (cabeçalho de ofícios e atas)
 *   'marcadagua' -> logo_marca_dagua_file_id (marca d'água central da ata)
 * ------------------------------------------------------------------ */

function chaveLogo_(slot) {
  return (slot === 'marcadagua') ? 'logo_marca_dagua_file_id' : 'logo_file_id';
}

/**
 * Salva (ou substitui) um logo enviado pelo usuário.
 * @param {Object} payload { base64, filename, mimeType, slot }
 */
function salvarLogo(payload) {
  payload = payload || {};
  if (!payload.base64) return { ok: false, mensagem: 'Nenhuma imagem recebida.' };
  var mime = payload.mimeType || 'image/png';
  if (mime.indexOf('image/') !== 0) return { ok: false, mensagem: 'Envie um arquivo de imagem (PNG ou JPG).' };

  var slot = payload.slot || 'cabecalho';
  var chave = chaveLogo_(slot);
  var props = PropertiesService.getScriptProperties();
  var pastaRaiz = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_RAIZ));

  var cfg = getConfiguracoes();
  if (cfg[chave]) {
    try { DriveApp.getFileById(cfg[chave]).setTrashed(true); } catch (e) {}
  }

  var bytes = Utilities.base64Decode(payload.base64);
  var ext = (mime.indexOf('png') > -1) ? 'png' : 'jpg';
  var blob = Utilities.newBlob(bytes, mime, 'logo-' + slot + '.' + ext);
  var arquivo = pastaRaiz.createFile(blob);
  var atualiza = {}; atualiza[chave] = arquivo.getId();
  salvarConfiguracoes(atualiza);
  return { ok: true, mensagem: 'Logo atualizado.', dataUrl: 'data:' + mime + ';base64,' + payload.base64 };
}

/**
 * Remove o logo do slot informado.
 */
function removerLogo(slot) {
  var chave = chaveLogo_(slot || 'cabecalho');
  var cfg = getConfiguracoes();
  if (cfg[chave]) {
    try { DriveApp.getFileById(cfg[chave]).setTrashed(true); } catch (e) {}
  }
  var atualiza = {}; atualiza[chave] = '';
  salvarConfiguracoes(atualiza);
  return { ok: true, mensagem: 'Logo removido.' };
}

/**
 * Retorna o logo do slot como data URL, para pré-visualização na interface.
 */
function obterLogoDataUrl(slot) {
  slot = slot || 'cabecalho';
  var chave = chaveLogo_(slot);
  var cfg = getConfiguracoes();
  try {
    if (cfg[chave]) {
      var blob = DriveApp.getFileById(cfg[chave]).getBlob();
      return { ok: true, dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()), origem: 'personalizado' };
    }
  } catch (e) {}
  // Apenas o cabeçalho possui logo padrão embutido.
  if (slot === 'cabecalho' && typeof LOGO_PADRAO_BASE64 !== 'undefined' && LOGO_PADRAO_BASE64) {
    return { ok: true, dataUrl: 'data:image/png;base64,' + LOGO_PADRAO_BASE64, origem: 'padrao' };
  }
  return { ok: false };
}

/**
 * Blob do logo do slot para inserir no documento (arquivo do usuário ou,
 * no cabeçalho, o padrão embutido).
 * @return {Blob|null}
 */
function obterLogoBlob_(cfg, slot) {
  cfg = cfg || getConfiguracoes();
  slot = slot || 'cabecalho';
  var chave = chaveLogo_(slot);
  try {
    if (cfg[chave]) {
      return DriveApp.getFileById(cfg[chave]).getBlob();
    }
  } catch (e) {}
  if (slot === 'cabecalho' && typeof LOGO_PADRAO_BASE64 !== 'undefined' && LOGO_PADRAO_BASE64) {
    try {
      return Utilities.newBlob(Utilities.base64Decode(LOGO_PADRAO_BASE64), 'image/png', 'logo.png');
    } catch (e) {}
  }
  return null;
}


// ===================== [ LogoPadrao.gs ] =====================

/**
 * LogoPadrao.gs
 * Logo padrao embutido (aproximacao da marca Cresol Sicoper) usado no canto
 * direito do cabecalho do oficio enquanto nenhum logo oficial for enviado em
 * Configuracoes > "Logo do cabecalho".
 *
 * >>> Recomendado: envie o arquivo OFICIAL da marca (PNG) pela tela de
 *     Configuracoes; ele substitui este placeholder automaticamente.
 * Para desativar o logo padrao, deixe LOGO_PADRAO_BASE64 = ''.
 */

var LOGO_PADRAO_BASE64 = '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';


// ===================== [ Usuarios.gs ] =====================

/**
 * Usuarios.gs
 * Controle de acesso por perfil de usuário (e-mail Google).
 *
 * Perfis disponíveis:
 *   PERFIL_I   — somente módulo Ofícios
 *   PERFIL_II  — Ofícios + Atas
 *   PERFIL_III — Ofícios + Atas + Ouvidoria
 *   ADMIN      — todos os módulos + aba Configurações + gestão de usuários
 *
 * A lista de usuários autorizados fica na aba "Usuarios" da planilha:
 *   email | perfil | nome | ativo (TRUE/FALSE)
 *
 * Usuário NÃO cadastrado: acesso negado — recebe objeto { perfil: 'NEGADO' }.
 * Se a aba ainda não existir (instalação nova) o primeiro usuário a acessar
 * pode ser inserido pelo Admin via interface; até lá, qualquer email do
 * domínio do script recebe ADMIN para permitir a configuração inicial —
 * comportamento controlado por BOOTSTRAP_ADMIN abaixo.
 */

var CFG_USUARIOS = {
  ABA: 'Usuarios',
  COLUNAS: ['email', 'perfil', 'nome', 'ativo'],
  PERFIS: {
    PERFIL_I:   'PERFIL_I',
    PERFIL_II:  'PERFIL_II',
    PERFIL_III: 'PERFIL_III',
    ADMIN:      'ADMIN',
    NEGADO:     'NEGADO'
  },
  PERFIL_LABEL: {
    PERFIL_I:   'Perfil I — Ofícios',
    PERFIL_II:  'Perfil II — Ofícios e Atas',
    PERFIL_III: 'Perfil III — Todos os módulos',
    ADMIN:      'Admin — Todos + Configurações'
  },
  // Módulos que cada perfil pode ver. A ordem importa (refletida na sidebar).
  MODULOS_PERMITIDOS: {
    PERFIL_I:   ['oficios'],
    PERFIL_II:  ['oficios', 'atas'],
    PERFIL_III: ['oficios', 'atas', 'ouvidoria'],
    ADMIN:      ['oficios', 'atas', 'ouvidoria'],
    NEGADO:     []
  },
  // Abas extras além dos módulos (apenas admin vê 'config')
  ABAS_EXTRAS: {
    ADMIN: ['config']
  }
};

/* ------------------------------------------------------------------ *
 * Infraestrutura da aba (criação preguiçosa)
 * ------------------------------------------------------------------ */
function getAbaUsuarios_() {
  var ss = getPlanilha_();
  var aba = ss.getSheetByName(CFG_USUARIOS.ABA);
  if (!aba) {
    aba = ss.insertSheet(CFG_USUARIOS.ABA);
    aba.appendRow(CFG_USUARIOS.COLUNAS);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, CFG_USUARIOS.COLUNAS.length).setFontWeight('bold');
  }
  return aba;
}

/* ------------------------------------------------------------------ *
 * Leitura / escrita
 * ------------------------------------------------------------------ */
function lerTodosUsuarios_() {
  var aba = getAbaUsuarios_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  var valores = aba.getRange(2, 1, ultima - 1, CFG_USUARIOS.COLUNAS.length).getValues();
  return valores.map(function (row) {
    return {
      email: String(row[0] || '').toLowerCase().trim(),
      perfil: String(row[1] || '').trim(),
      nome:   String(row[2] || '').trim(),
      ativo:  row[3] === true || String(row[3]).toLowerCase() === 'true'
    };
  }).filter(function (u) { return u.email; });
}

/**
 * Retorna o perfil do usuário ativo, ou 'NEGADO' se não autorizado.
 * Se a lista estiver vazia (instalação nova), devolve ADMIN para o
 * primeiro usuário poder configurar o sistema.
 */
function getPerfilUsuario_(email) {
  email = String(email || '').toLowerCase().trim();
  if (!email) return CFG_USUARIOS.PERFIS.NEGADO;

  var lista = lerTodosUsuarios_();

  // Bootstrap: lista vazia → qualquer usuário autenticado é ADMIN temporário
  if (!lista.length) return CFG_USUARIOS.PERFIS.ADMIN;

  for (var i = 0; i < lista.length; i++) {
    if (lista[i].email === email && lista[i].ativo) {
      var p = lista[i].perfil;
      return CFG_USUARIOS.PERFIS[p] || CFG_USUARIOS.PERFIS.NEGADO;
    }
  }
  return CFG_USUARIOS.PERFIS.NEGADO;
}

/* ------------------------------------------------------------------ *
 * Guarda de acesso (servidor)
 * Uso: verificarAcesso_(['PERFIL_III','ADMIN']) — lança Error se negado.
 * ------------------------------------------------------------------ */
function verificarAcesso_(perfisPermitidos) {
  var email = obterEmailUsuario_();
  var perfil = getPerfilUsuario_(email);
  if (perfil === CFG_USUARIOS.PERFIS.NEGADO) {
    throw new Error('Acesso negado. Seu e-mail (' + email + ') não está cadastrado no sistema.');
  }
  if (perfisPermitidos && perfisPermitidos.length) {
    var ok = false;
    for (var i = 0; i < perfisPermitidos.length; i++) {
      if (perfisPermitidos[i] === perfil) { ok = true; break; }
    }
    if (!ok) {
      throw new Error('Acesso negado. Esta operação requer perfil: ' + perfisPermitidos.join(' ou ') + '.');
    }
  }
  return perfil;
}

/* ------------------------------------------------------------------ *
 * API pública
 * ------------------------------------------------------------------ */

/**
 * Retorna lista completa de usuários (somente Admin).
 */
function listarUsuarios() {
  verificarAcesso_([CFG_USUARIOS.PERFIS.ADMIN]);
  return lerTodosUsuarios_();
}

/**
 * Salva a lista completa de usuários (substitui tudo, exceto cabeçalho).
 * @param {Array} lista [{email, perfil, nome, ativo}]
 */
function salvarUsuarios(lista) {
  verificarAcesso_([CFG_USUARIOS.PERFIS.ADMIN]);
  lista = lista || [];

  // Valida e normaliza
  var perfisValidos = Object.keys(CFG_USUARIOS.PERFIS).filter(function (p) { return p !== 'NEGADO'; });
  lista = lista.filter(function (u) {
    return u.email && perfisValidos.indexOf(u.perfil) > -1;
  }).map(function (u) {
    return {
      email: String(u.email).toLowerCase().trim(),
      perfil: String(u.perfil).trim(),
      nome:   String(u.nome || '').trim(),
      ativo:  u.ativo !== false && u.ativo !== 'false'
    };
  });

  var aba = getAbaUsuarios_();
  // Apaga dados antigos (mantém cabeçalho)
  if (aba.getLastRow() > 1) {
    aba.getRange(2, 1, aba.getLastRow() - 1, CFG_USUARIOS.COLUNAS.length).clearContent();
  }
  if (lista.length) {
    var rows = lista.map(function (u) { return [u.email, u.perfil, u.nome, u.ativo]; });
    aba.getRange(2, 1, rows.length, CFG_USUARIOS.COLUNAS.length).setValues(rows);
  }
  SpreadsheetApp.flush();
  return { ok: true, mensagem: lista.length + ' usuário(s) salvos.' };
}

/**
 * Retorna metadados de perfil para popular a interface (labels, módulos).
 */
function getMetadadosPerfis() {
  return {
    labels: CFG_USUARIOS.PERFIL_LABEL,
    perfis: Object.keys(CFG_USUARIOS.PERFIL_LABEL)
  };
}


// ===================== [ Codigo.gs ] =====================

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


// ===================== [ Setup.gs ] =====================

/**
 * Setup.gs
 * Rotina de instalação. Execute setupSistema() UMA VEZ no editor do Apps Script
 * (menu Executar). Ela cria a planilha de dados, as pastas no Drive e grava os
 * IDs nas Propriedades do Script. Rodar de novo é seguro: não duplica nada.
 */

function setupSistema() {
  var props = PropertiesService.getScriptProperties();

  // 1) Pasta raiz no Drive
  var pastaRaizId = props.getProperty(CFG.PROP_PASTA_RAIZ);
  var pastaRaiz = pastaRaizId ? DriveApp.getFolderById(pastaRaizId)
                              : DriveApp.createFolder('Portal de Ofícios - Cooperativa');
  props.setProperty(CFG.PROP_PASTA_RAIZ, pastaRaiz.getId());

  // Subpastas: PDFs gerados (sem assinatura) e PDFs assinados (final)
  var pastaGerados = obterOuCriarSubpasta_(pastaRaiz, '01 - Gerados (aguardando assinatura)');
  var pastaAssinados = obterOuCriarSubpasta_(pastaRaiz, '02 - Assinados (finalizados)');
  props.setProperty(CFG.PROP_PASTA_GERADOS, pastaGerados.getId());
  props.setProperty(CFG.PROP_PASTA_ASSINADOS, pastaAssinados.getId());

  // 2) Planilha de dados
  var ssId = props.getProperty(CFG.PROP_SPREADSHEET_ID);
  var ss;
  if (ssId) {
    ss = SpreadsheetApp.openById(ssId);
  } else {
    ss = SpreadsheetApp.create('Portal de Ofícios - Base de Dados');
    // move a planilha para a pasta raiz
    var arquivo = DriveApp.getFileById(ss.getId());
    pastaRaiz.addFile(arquivo);
    try { DriveApp.getRootFolder().removeFile(arquivo); } catch (e) {}
    props.setProperty(CFG.PROP_SPREADSHEET_ID, ss.getId());
  }

  // Aba Oficios
  var abaOficios = ss.getSheetByName(CFG.ABA_OFICIOS);
  if (!abaOficios) {
    abaOficios = ss.insertSheet(CFG.ABA_OFICIOS);
  }
  if (abaOficios.getLastRow() === 0) {
    abaOficios.appendRow(CFG.COLUNAS);
    abaOficios.setFrozenRows(1);
    abaOficios.getRange(1, 1, 1, CFG.COLUNAS.length).setFontWeight('bold');
  }

  // Aba Configuracoes (chave/valor)
  var abaConfig = ss.getSheetByName(CFG.ABA_CONFIG);
  if (!abaConfig) {
    abaConfig = ss.insertSheet(CFG.ABA_CONFIG);
    abaConfig.appendRow(['chave', 'valor']);
    abaConfig.setFrozenRows(1);
    abaConfig.getRange(1, 1, 1, 2).setFontWeight('bold');
    Object.keys(CFG.CONFIG_PADRAO).forEach(function (k) {
      abaConfig.appendRow([k, CFG.CONFIG_PADRAO[k]]);
    });
  }

  // Remove a aba padrão "Página1"/"Sheet1" se existir e estiver vazia
  ['Página1', 'Sheet1', 'Planilha1'].forEach(function (nome) {
    var s = ss.getSheetByName(nome);
    if (s && ss.getSheets().length > 1) {
      try { ss.deleteSheet(s); } catch (e) {}
    }
  });

  var resumo = {
    planilha: ss.getUrl(),
    pastaRaiz: pastaRaiz.getUrl(),
    mensagem: 'Setup concluído com sucesso. Agora implante o projeto como Web App (Implantar > Nova implantação).'
  };
  Logger.log(JSON.stringify(resumo, null, 2));
  return resumo;
}

function obterOuCriarSubpasta_(pastaPai, nome) {
  var it = pastaPai.getFoldersByName(nome);
  return it.hasNext() ? it.next() : pastaPai.createFolder(nome);
}

/**
 * Utilitário para conferir a configuração atual (rode e veja em Execuções/Logs).
 */
function verificarConfiguracao() {
  var props = PropertiesService.getScriptProperties().getProperties();
  Logger.log(JSON.stringify(props, null, 2));
  return props;
}


// ===================== [ Oficios.gs ] =====================

/**
 * Oficios.gs
 * Regras de negócio dos ofícios: numeração, criação, consulta e serialização.
 * Todas as funções públicas aqui retornam objetos serializáveis (google.script.run).
 */

/* ------------------------------------------------------------------ *
 * Serialização linha <-> objeto
 * ------------------------------------------------------------------ */

function linhaParaObjeto_(linha) {
  var obj = {};
  for (var i = 0; i < CFG.COLUNAS.length; i++) {
    obj[CFG.COLUNAS[i]] = linha[i];
  }
  return obj;
}

function objetoParaLinha_(obj) {
  return CFG.COLUNAS.map(function (col) {
    return (obj[col] === undefined || obj[col] === null) ? '' : obj[col];
  });
}

/**
 * Enriquece o objeto com campos derivados úteis para a interface.
 */
function decorarOficio_(obj) {
  obj.numeroFormatado = formatarNumero_(obj.numero, obj.ano);
  obj.statusLabel = CFG.STATUS_LABEL[obj.status] || obj.status;
  obj.valorFormatado = moedaOuNaoDefinido_(obj.valorOperacao);
  return obj;
}

function formatarNumero_(numero, ano) {
  var n = String(numero || '');
  while (n.length < 3) n = '0' + n;
  return n + (ano ? '/' + ano : '');
}

function formatarMoeda_(v) {
  return 'R$ ' + formatarNumeroBR_(Number(v) || 0, 2);
}

/**
 * Formata número no padrão BR (1.234,56) sem depender de Intl/locale,
 * pois o runtime V8 do Apps Script tem suporte limitado a toLocaleString(locale).
 */
function formatarNumeroBR_(n, casas) {
  var neg = n < 0;
  n = Math.abs(Number(n) || 0);
  var s = n.toFixed(casas);
  var partes = s.split('.');
  var inteiro = partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  var frac = partes[1] || '';
  return (neg ? '-' : '') + inteiro + (casas > 0 ? ',' + frac : '');
}

/**
 * "R$ x,xx" ou "Não definido" quando zerado/vazio (exigência do ofício).
 */
function moedaOuNaoDefinido_(v) {
  var n = Number(v) || 0;
  return n > 0 ? formatarMoeda_(n) : 'Não definido';
}

function textoOuNaoDefinido_(s) {
  s = String(s === null || s === undefined ? '' : s).trim();
  return s || 'Não definido';
}

/* ------------------------------------------------------------------ *
 * Numeração sequencial (protegida por Lock para evitar duplicidade)
 * ------------------------------------------------------------------ */

function proximoNumero_() {
  var inicial = parseInt(getConfiguracoes().numero_inicial, 10);
  if (isNaN(inicial) || inicial < 1) inicial = 1;

  var aba = getAbaOficios_();
  var ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return inicial;

  var numeros = aba.getRange(2, 1, ultimaLinha - 1, 1).getValues();
  var max = 0;
  for (var i = 0; i < numeros.length; i++) {
    var n = Number(numeros[i][0]) || 0;
    if (n > max) max = n;
  }
  // continua a sequência, mas nunca abaixo do número inicial configurado
  return Math.max(max + 1, inicial);
}

/* ------------------------------------------------------------------ *
 * Criação
 * ------------------------------------------------------------------ */

/**
 * Cria um novo ofício: valida, numera, gera o documento/PDF, grava e
 * dispara a notificação para o 1º signatário.
 * Se dados.rascunhoNumero for fornecido, converte o rascunho existente em vez
 * de criar uma nova linha.
 * @param {Object} dados campos do formulário de Geração.
 * @return {Object} resultado { ok, numero, numeroFormatado, mensagem }.
 */
function criarOficio(dados) {
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_I, CFG_USUARIOS.PERFIS.PERFIL_II,
    CFG_USUARIOS.PERFIS.PERFIL_III, CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return { ok: false, mensagem: String(e) }; }
  var erros = validarDadosOficio_(dados);
  if (erros.length) {
    return { ok: false, mensagem: 'Verifique os campos:\n- ' + erros.join('\n- ') };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var aba = getAbaOficios_();

    // Verificar se é conversão de rascunho
    var existente = null;
    if (dados.rascunhoNumero) {
      var achado = localizarLinha_(dados.rascunhoNumero);
      if (achado && achado.obj.status === CFG.STATUS.RASCUNHO) existente = achado;
    }

    var numero = existente ? existente.obj.numero : proximoNumero_();
    var ano = existente ? existente.obj.ano : new Date().getFullYear();
    var dataCriacao = existente ? existente.obj.dataCriacao : new Date().toISOString();
    var token = Utilities.getUuid().replace(/-/g, '');

    var registro = {
      numero: numero,
      ano: ano,
      dataCriacao: dataCriacao,
      modalidade: (dados.modalidade || '').trim(),
      associado: (dados.associado || '').trim(),
      cpfCnpj: (dados.cpfCnpj || '').trim(),
      valorOperacao: paraNumero_(dados.valorOperacao),
      prazoOperacao: (dados.prazoOperacao || '').trim(),
      taxaNegociada: paraNumero_(dados.taxaNegociada),
      finalidade: (dados.finalidade || '').trim(),
      produtosAtivos: (dados.produtosAtivos || '').trim(),
      garantias: (dados.garantias || '').trim(),
      motivoParecer: (dados.motivoParecer || '').trim(),
      sig1Nome: (dados.sig1Nome || '').trim(),
      sig1Email: (dados.sig1Email || '').trim().toLowerCase(),
      sig1Cargo: (dados.sig1Cargo || '').trim(),
      sig2Nome: (dados.sig2Nome || '').trim(),
      sig2Email: (dados.sig2Email || '').trim().toLowerCase(),
      sig2Cargo: (dados.sig2Cargo || '').trim(),
      status: CFG.STATUS.AGUARDA_1,
      dataAssinatura1: '',
      dataAssinatura2: '',
      docId: '',
      pdfGeradoId: '',
      pdfAssinadoId: '',
      token: token,
      criadoPor: obterEmailUsuario_(),
      atualizadoEm: new Date().toISOString()
    };

    // Gera o documento (Google Doc) e o PDF a partir dos dados
    var doc = gerarDocumento_(registro);
    registro.docId = doc.docId;
    registro.pdfGeradoId = doc.pdfId;

    if (existente) {
      aba.getRange(existente.linha, 1, 1, CFG.COLUNAS.length).setValues([objetoParaLinha_(registro)]);
    } else {
      aba.appendRow(objetoParaLinha_(registro));
    }

    // Notifica o 1º signatário
    var envio = { enviado: false, erro: '' };
    try {
      notificarSignatario_(registro, 1);
      envio.enviado = true;
    } catch (e) {
      envio.erro = String(e);
    }

    return {
      ok: true,
      numero: numero,
      numeroFormatado: formatarNumero_(numero, ano),
      emailEnviado: envio.enviado,
      emailErro: envio.erro,
      mensagem: 'Ofício ' + formatarNumero_(numero, ano) + ' gerado. ' +
        (envio.enviado
          ? 'Notificação enviada a ' + registro.sig1Nome + '.'
          : 'Atenção: falha ao enviar o e-mail (' + envio.erro + ').')
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Salva (ou atualiza) um rascunho de ofício sem gerar documento nem enviar e-mail.
 * Se dados.rascunhoNumero for fornecido e existir um rascunho com esse número,
 * o rascunho existente é atualizado; caso contrário, cria uma nova linha.
 * @param {Object} dados campos do formulário.
 * @return {Object} { ok, numero, numeroFormatado, mensagem }
 */
function salvarRascunhoOficio(dados) {
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_I, CFG_USUARIOS.PERFIS.PERFIL_II,
    CFG_USUARIOS.PERFIS.PERFIL_III, CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return { ok: false, mensagem: String(e) }; }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var aba = getAbaOficios_();
    var existente = null;
    if (dados.rascunhoNumero) {
      var achado = localizarLinha_(dados.rascunhoNumero);
      if (achado && achado.obj.status === CFG.STATUS.RASCUNHO) existente = achado;
    }

    var numero = existente ? existente.obj.numero : proximoNumero_();
    var ano = existente ? existente.obj.ano : new Date().getFullYear();
    var dataCriacao = existente ? existente.obj.dataCriacao : new Date().toISOString();

    var registro = {
      numero: numero,
      ano: ano,
      dataCriacao: dataCriacao,
      modalidade: (dados.modalidade || '').trim(),
      associado: (dados.associado || '').trim(),
      cpfCnpj: (dados.cpfCnpj || '').trim(),
      valorOperacao: paraNumero_(dados.valorOperacao),
      prazoOperacao: (dados.prazoOperacao || '').trim(),
      taxaNegociada: paraNumero_(dados.taxaNegociada),
      finalidade: (dados.finalidade || '').trim(),
      produtosAtivos: (dados.produtosAtivos || '').trim(),
      garantias: (dados.garantias || '').trim(),
      motivoParecer: (dados.motivoParecer || '').trim(),
      sig1Nome: (dados.sig1Nome || '').trim(),
      sig1Email: (dados.sig1Email || '').trim().toLowerCase(),
      sig1Cargo: (dados.sig1Cargo || '').trim(),
      sig2Nome: (dados.sig2Nome || '').trim(),
      sig2Email: (dados.sig2Email || '').trim().toLowerCase(),
      sig2Cargo: (dados.sig2Cargo || '').trim(),
      status: CFG.STATUS.RASCUNHO,
      dataAssinatura1: '',
      dataAssinatura2: '',
      docId: '',
      pdfGeradoId: '',
      pdfAssinadoId: '',
      token: '',
      criadoPor: obterEmailUsuario_(),
      atualizadoEm: new Date().toISOString()
    };

    if (existente) {
      aba.getRange(existente.linha, 1, 1, CFG.COLUNAS.length).setValues([objetoParaLinha_(registro)]);
    } else {
      aba.appendRow(objetoParaLinha_(registro));
    }
    SpreadsheetApp.flush();

    return {
      ok: true,
      numero: numero,
      numeroFormatado: formatarNumero_(numero, ano),
      mensagem: 'Rascunho ' + formatarNumero_(numero, ano) + ' salvo.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Exclui permanentemente um rascunho (remove a linha da planilha).
 * Só funciona para linhas com status RASCUNHO.
 */
function excluirRascunho(numero) {
  try { verificarAcesso_([CFG_USUARIOS.PERFIS.PERFIL_I, CFG_USUARIOS.PERFIS.PERFIL_II,
    CFG_USUARIOS.PERFIS.PERFIL_III, CFG_USUARIOS.PERFIS.ADMIN]); } catch (e) { return { ok: false, mensagem: String(e) }; }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var achado = localizarLinha_(numero);
    if (!achado) return { ok: false, mensagem: 'Rascunho não encontrado.' };
    if (achado.obj.status !== CFG.STATUS.RASCUNHO) {
      return { ok: false, mensagem: 'Este registro não é um rascunho.' };
    }
    getAbaOficios_().deleteRow(achado.linha);
    SpreadsheetApp.flush();
    return { ok: true, mensagem: 'Rascunho excluído.' };
  } finally {
    lock.releaseLock();
  }
}

function paraNumero_(v) {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined || v === '') return 0;
  // aceita "1.234,56" ou "1234.56"
  var s = String(v).replace(/\s|R\$|%/g, '');
  if (s.indexOf(',') > -1) {
    s = s.replace(/\./g, '').replace(',', '.');
  }
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function validarDadosOficio_(d) {
  var erros = [];
  d = d || {};
  if (!d.modalidade) erros.push('Modalidade é obrigatória.');
  if (!d.associado) erros.push('Associado é obrigatório.');
  // CPF/CNPJ e Valor são opcionais: quando vazios/zerados, o ofício exibe "Não definido".
  if (!d.sig1Nome || !d.sig1Email) erros.push('1º signatário (nome e e-mail) é obrigatório.');
  // 2º signatário é opcional: só valida se tiver preenchimento parcial
  if ((d.sig2Nome || d.sig2Email) && (!d.sig2Nome || !d.sig2Email)) {
    erros.push('2º signatário: preencha nome e e-mail ou deixe ambos em branco.');
  }
  if (d.sig1Email && !ehEmailValido_(d.sig1Email)) erros.push('E-mail do 1º signatário inválido.');
  if (d.sig2Email && !ehEmailValido_(d.sig2Email)) erros.push('E-mail do 2º signatário inválido.');
  return erros;
}

function ehEmailValido_(e) {
  return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(e || ''));
}

/* ------------------------------------------------------------------ *
 * Consulta
 * ------------------------------------------------------------------ */

/**
 * Lista ofícios por filtro.
 * @param {string} filtro 'pendentes' | 'finalizados' | 'todos'
 * @return {Object[]} ofícios decorados, em ordem crescente de número.
 */
function listarOficios(filtro) {
  try { verificarAcesso_(null); } catch (e) { return []; }
  var aba = getAbaOficios_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  var valores = aba.getRange(2, 1, ultima - 1, CFG.COLUNAS.length).getValues();
  var lista = valores.map(linhaParaObjeto_);

  var filtrada = lista.filter(function (o) {
    if (filtro === 'rascunhos') return o.status === CFG.STATUS.RASCUNHO;
    if (filtro === 'finalizados') return o.status === CFG.STATUS.FINALIZADO;
    if (filtro === 'pendentes') {
      return o.status === CFG.STATUS.AGUARDA_1 || o.status === CFG.STATUS.AGUARDA_2;
    }
    return o.status !== CFG.STATUS.RASCUNHO; // todos (exclui rascunhos)
  });

  filtrada.sort(function (a, b) { return Number(a.numero) - Number(b.numero); });

  // Mantém o token apenas na lista de pendentes (necessário para assinar
  // dentro do app por usuários autenticados do domínio). Nas demais listas,
  // o token não é exposto.
  var manterToken = (filtro === 'pendentes');
  return filtrada.map(function (o) {
    var d = decorarOficio_(o);
    if (!manterToken) delete d.token;
    return d;
  });
}

/**
 * Localiza um ofício pelo número. Retorna também o número da linha na planilha.
 */
function localizarLinha_(numero) {
  var aba = getAbaOficios_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return null;
  var numeros = aba.getRange(2, 1, ultima - 1, 1).getValues();
  for (var i = 0; i < numeros.length; i++) {
    if (Number(numeros[i][0]) === Number(numero)) {
      var linha = i + 2;
      var valores = aba.getRange(linha, 1, 1, CFG.COLUNAS.length).getValues()[0];
      return { linha: linha, obj: linhaParaObjeto_(valores) };
    }
  }
  return null;
}

/**
 * Obtém um ofício individual. Se 'token' for informado, valida-o (acesso via e-mail).
 */
function obterOficio(numero, token) {
  var achado = localizarLinha_(numero);
  if (!achado) return { ok: false, mensagem: 'Ofício não encontrado.' };
  if (token && String(token) !== String(achado.obj.token)) {
    return { ok: false, mensagem: 'Link inválido ou expirado.' };
  }
  var d = decorarOficio_(achado.obj);
  if (!token) delete d.token; // só devolve token quando ele já foi validado
  return { ok: true, oficio: d };
}

/**
 * Atualiza campos de um ofício existente na planilha.
 */
function atualizarOficio_(linha, obj) {
  obj.atualizadoEm = new Date().toISOString();
  getAbaOficios_().getRange(linha, 1, 1, CFG.COLUNAS.length).setValues([objetoParaLinha_(obj)]);
  return obj;
}

/**
 * Contadores por status (para os badges da interface).
 */
function contarPorStatus() {
  var aba = getAbaOficios_();
  var ultima = aba.getLastRow();
  var r = { pendentes: 0, aguardando1: 0, aguardando2: 0, finalizados: 0, total: 0 };
  if (ultima < 2) return r;
  var colStatus = CFG.COLUNAS.indexOf('status') + 1;
  var status = aba.getRange(2, colStatus, ultima - 1, 1).getValues();
  for (var i = 0; i < status.length; i++) {
    var s = status[i][0];
    if (s === CFG.STATUS.RASCUNHO) continue; // rascunhos não entram nos contadores
    r.total++;
    if (s === CFG.STATUS.AGUARDA_1) { r.aguardando1++; r.pendentes++; }
    else if (s === CFG.STATUS.AGUARDA_2) { r.aguardando2++; r.pendentes++; }
    else if (s === CFG.STATUS.FINALIZADO) { r.finalizados++; }
  }
  return r;
}


// ===================== [ Documento.gs ] =====================

/**
 * Documento.gs
 * Geração do ofício como Google Doc e exportação para PDF.
 *
 * >>> Este é o "modelo" do ofício. Ajuste o layout/textos aqui para bater
 *     exatamente com o padrão da cooperativa. Os campos do formulário chegam
 *     no objeto `reg`.
 */

var MESES_PT = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho',
  'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];

function gerarDocumento_(reg) {
  var cfg = getConfiguracoes();
  var props = PropertiesService.getScriptProperties();
  var pastaGerados = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_GERADOS));

  var numeroFmt = formatarNumero_(reg.numero, reg.ano);
  var nomeBase = 'Oficio-' + formatarNumero_(reg.numero, reg.ano).replace('/', '-') +
    '-' + sanitizarNome_(reg.associado);

  var doc = DocumentApp.create(nomeBase);
  var corpo = doc.getBody();
  // Página A4 e margens reduzidas para caber em uma folha
  try { corpo.setPageWidth(595.3).setPageHeight(841.9); } catch (e) {}
  corpo.setMarginTop(34).setMarginBottom(24).setMarginLeft(48).setMarginRight(48);

  // Encolhe o parágrafo vazio inicial que o Docs cria por padrão
  try {
    var attrs0 = {};
    attrs0[DocumentApp.Attribute.FONT_SIZE] = 1;
    attrs0[DocumentApp.Attribute.SPACING_AFTER] = 0;
    corpo.getChild(0).asParagraph().setAttributes(attrs0);
  } catch (e) {}

  var azul = '#002b5c';
  var cinza = '#43474f';

  // Cabeçalho: nome da cooperativa à esquerda e logo à direita (tabela sem bordas)
  var cabTable = corpo.appendTable([[cfg.coop_nome || 'Cooperativa de Crédito', '']]);
  cabTable.setBorderWidth(0);
  var celEsq = cabTable.getRow(0).getCell(0);
  var celDir = cabTable.getRow(0).getCell(1);
  celEsq.setWidth(345).setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(0);
  celDir.setWidth(145).setPaddingTop(0).setPaddingBottom(0).setPaddingRight(0);
  celEsq.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  celEsq.getChild(0).asParagraph().editAsText().setBold(true).setForegroundColor(azul).setFontSize(15);
  var pLogo = celDir.getChild(0).asParagraph();
  pLogo.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
  var logoBlob = obterLogoBlob_(cfg);
  if (logoBlob) {
    try { dimensionarLogo_(pLogo.appendInlineImage(logoBlob), 135); } catch (e) {}
  }

  // Número e data
  var pNum = corpo.appendParagraph('OFÍCIO Nº ' + numeroFmt);
  pNum.setBold(true).setFontSize(12).setSpacingBefore(8).editAsText().setForegroundColor(azul);

  var dataExtenso = (cfg.coop_cidade || '') + ', ' + dataPorExtenso_(new Date());
  var pData = corpo.appendParagraph(dataExtenso);
  pData.setFontSize(10).editAsText().setForegroundColor(cinza);
  pData.setSpacingAfter(8);

  // Assunto e destinatário
  var assunto = (cfg.oficio_assunto_prefixo || 'Abertura de Parâmetro') + ' — ' + reg.modalidade;
  var pAss = corpo.appendParagraph('Assunto: ' + assunto);
  pAss.setBold(true).setFontSize(10);
  pAss.setSpacingAfter(6);

  var pDest = corpo.appendParagraph(cfg.coop_destinatario || 'À Diretoria de Crédito');
  pDest.setFontSize(10);
  pDest.setSpacingAfter(8);

  // Introdução
  var intro = corpo.appendParagraph(
    'Prezados(as) Senhores(as), vimos por meio deste solicitar a abertura de parâmetro ' +
    'referente à operação de crédito a seguir detalhada, submetendo à apreciação e ' +
    'aprovação as condições negociadas:'
  );
  intro.setFontSize(10).setSpacingAfter(8);
  intro.editAsText().setBold(false);

  // Tabela de dados da operação
  var linhas = [
    ['Modalidade', reg.modalidade],
    ['Associado', reg.associado],
    ['CPF/CNPJ', textoOuNaoDefinido_(reg.cpfCnpj)],
    ['Valor da Operação', moedaOuNaoDefinido_(reg.valorOperacao)],
    ['Prazo da Operação', reg.prazoOperacao || '—'],
    ['Taxa Negociada', formatarTaxa_(reg.taxaNegociada)],
    ['Finalidade do Crédito', reg.finalidade || '—'],
    ['Produtos Ativos', reg.produtosAtivos || '—'],
    ['Garantias da Operação', reg.garantias || '—']
  ];
  var tabela = corpo.appendTable(linhas);
  tabela.setBorderColor('#c4c6d0').setBorderWidth(0.5);
  for (var i = 0; i < tabela.getNumRows(); i++) {
    var celRotulo = tabela.getRow(i).getCell(0);
    celRotulo.setBackgroundColor('#f2f4f6');
    celRotulo.setWidth(170);
    celRotulo.editAsText().setBold(true).setForegroundColor(azul).setFontSize(9);
    var celValor = tabela.getRow(i).getCell(1);
    celValor.editAsText().setBold(false).setForegroundColor('#191c1e').setFontSize(9);
  }

  // Parecer / motivo
  var hParecer = corpo.appendParagraph('MOTIVO DA CONTRATAÇÃO / PARECER DE DEFESA DO CRÉDITO');
  hParecer.setBold(true).setFontSize(10).editAsText().setForegroundColor(azul);
  hParecer.setSpacingBefore(8).setSpacingAfter(4);

  var pParecer = corpo.appendParagraph(reg.motivoParecer || '—');
  pParecer.setFontSize(10).setSpacingAfter(10);
  pParecer.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);

  // Fechamento
  var fecho = corpo.appendParagraph(
    'Sendo o que se apresenta para o momento, colocamo-nos à disposição para os ' +
    'esclarecimentos que se fizerem necessários.'
  );
  fecho.setFontSize(10).setSpacingAfter(26);
  fecho.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);

  // Assinaturas lado a lado (2 representantes)
  tabelaAssinaturas_(corpo, reg);

  // Nota gov.br
  var nota = corpo.appendParagraph(
    'Documento assinado eletronicamente pelos representantes acima por meio da ' +
    'Assinatura Eletrônica gov.br. A validade jurídica é conferida pelas assinaturas ' +
    'digitais anexadas ao arquivo PDF final.'
  );
  nota.setFontSize(7).setSpacingBefore(12).editAsText().setForegroundColor(cinza).setItalic(true);

  doc.saveAndClose();

  // Move o Doc para a pasta e exporta PDF
  var arquivoDoc = DriveApp.getFileById(doc.getId());
  moverArquivo_(arquivoDoc, pastaGerados);

  var pdfBlob = arquivoDoc.getAs('application/pdf').setName(nomeBase + '.pdf');
  var pdfFile = pastaGerados.createFile(pdfBlob);

  return { docId: doc.getId(), pdfId: pdfFile.getId() };
}

/**
 * Assinaturas lado a lado: tabela invisível de 1 linha x 2 colunas.
 */
function tabelaAssinaturas_(corpo, reg) {
  var t = corpo.appendTable([['', '']]);
  t.setBorderWidth(0);
  try { t.setBorderColor('#ffffff'); } catch (e) {}
  preencherCelulaAssinatura_(t.getRow(0).getCell(0), reg.sig1Nome, reg.sig1Cargo);
  preencherCelulaAssinatura_(t.getRow(0).getCell(1), reg.sig2Nome, reg.sig2Cargo);
  return t;
}

function preencherCelulaAssinatura_(cel, nome, cargo) {
  cel.setWidth(245).setPaddingTop(0).setPaddingBottom(0);
  var pLinha = cel.getChild(0).asParagraph();
  pLinha.editAsText().setText('_____________________________');
  pLinha.setFontSize(10).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var pNome = cel.appendParagraph(nome || '');
  pNome.setBold(true).setFontSize(10).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var pCargo = cel.appendParagraph(cargo || 'Representante da Cooperativa');
  pCargo.setFontSize(9).setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .editAsText().setForegroundColor('#43474f');
}

/**
 * Redimensiona o logo mantendo a proporção, limitado por largura/altura máximas.
 */
function dimensionarLogo_(img, larguraMax, alturaMax) {
  alturaMax = alturaMax || 60;
  var w = img.getWidth(), h = img.getHeight();
  if (!w || !h) return;
  var f = Math.min(larguraMax / w, alturaMax / h, 1);
  img.setWidth(Math.round(w * f)).setHeight(Math.round(h * f));
}

function dataPorExtenso_(d) {
  return d.getDate() + ' de ' + MESES_PT[d.getMonth()] + ' de ' + d.getFullYear();
}

function formatarTaxa_(t) {
  return formatarNumeroBR_(Number(t) || 0, 2) + '% a.m.';
}

function sanitizarNome_(s) {
  return String(s || 'associado')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .substring(0, 40) || 'associado';
}

function moverArquivo_(arquivo, pastaDestino) {
  pastaDestino.addFile(arquivo);
  var pais = arquivo.getParents();
  while (pais.hasNext()) {
    var pai = pais.next();
    if (pai.getId() !== pastaDestino.getId()) {
      try { pai.removeFile(arquivo); } catch (e) {}
    }
  }
}


// ===================== [ Assinaturas.gs ] =====================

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


// ===================== [ Email.gs ] =====================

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


// ===================== [ Atas.gs ] =====================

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


// ===================== [ Ouvidoria.gs ] =====================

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
