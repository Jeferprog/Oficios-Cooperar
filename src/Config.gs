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
