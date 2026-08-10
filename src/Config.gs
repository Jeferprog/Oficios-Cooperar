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
    AGUARDA_1: 'AGUARDANDO_ASSINATURA_1',
    AGUARDA_2: 'AGUARDANDO_ASSINATURA_2',
    FINALIZADO: 'FINALIZADO',
    CANCELADO: 'CANCELADO'
  },

  // Rótulos amigáveis para exibição
  STATUS_LABEL: {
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
    logo_file_id: ''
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
 * Logo do cabeçalho do ofício
 * O logo é armazenado como arquivo no Drive (pasta raiz) e seu ID fica
 * na configuração "logo_file_id". Assim não esbarra no limite de 9KB
 * das Propriedades do Script.
 * ------------------------------------------------------------------ */

/**
 * Salva (ou substitui) o logo enviado pelo usuário.
 * @param {Object} payload { base64, filename, mimeType }
 */
function salvarLogo(payload) {
  payload = payload || {};
  if (!payload.base64) return { ok: false, mensagem: 'Nenhuma imagem recebida.' };
  var mime = payload.mimeType || 'image/png';
  if (mime.indexOf('image/') !== 0) return { ok: false, mensagem: 'Envie um arquivo de imagem (PNG ou JPG).' };

  var props = PropertiesService.getScriptProperties();
  var pastaRaiz = DriveApp.getFolderById(props.getProperty(CFG.PROP_PASTA_RAIZ));

  // remove logo anterior, se houver
  var cfg = getConfiguracoes();
  if (cfg.logo_file_id) {
    try { DriveApp.getFileById(cfg.logo_file_id).setTrashed(true); } catch (e) {}
  }

  var bytes = Utilities.base64Decode(payload.base64);
  var ext = (mime.indexOf('png') > -1) ? 'png' : 'jpg';
  var blob = Utilities.newBlob(bytes, mime, 'logo-oficio.' + ext);
  var arquivo = pastaRaiz.createFile(blob);
  salvarConfiguracoes({ logo_file_id: arquivo.getId() });
  return { ok: true, mensagem: 'Logo atualizado.', dataUrl: 'data:' + mime + ';base64,' + payload.base64 };
}

/**
 * Remove o logo configurado (volta a usar o logo padrão embutido, se houver).
 */
function removerLogo() {
  var cfg = getConfiguracoes();
  if (cfg.logo_file_id) {
    try { DriveApp.getFileById(cfg.logo_file_id).setTrashed(true); } catch (e) {}
  }
  salvarConfiguracoes({ logo_file_id: '' });
  return { ok: true, mensagem: 'Logo removido.' };
}

/**
 * Retorna o logo atual como data URL, para pré-visualização na interface.
 */
function obterLogoDataUrl() {
  var cfg = getConfiguracoes();
  try {
    if (cfg.logo_file_id) {
      var blob = DriveApp.getFileById(cfg.logo_file_id).getBlob();
      return { ok: true, dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()), origem: 'personalizado' };
    }
  } catch (e) {}
  if (typeof LOGO_PADRAO_BASE64 !== 'undefined' && LOGO_PADRAO_BASE64) {
    return { ok: true, dataUrl: 'data:image/png;base64,' + LOGO_PADRAO_BASE64, origem: 'padrao' };
  }
  return { ok: false };
}

/**
 * Blob do logo para inserir no documento (arquivo do usuário ou padrão embutido).
 * @return {Blob|null}
 */
function obterLogoBlob_(cfg) {
  cfg = cfg || getConfiguracoes();
  try {
    if (cfg.logo_file_id) {
      return DriveApp.getFileById(cfg.logo_file_id).getBlob();
    }
  } catch (e) {}
  if (typeof LOGO_PADRAO_BASE64 !== 'undefined' && LOGO_PADRAO_BASE64) {
    try {
      return Utilities.newBlob(Utilities.base64Decode(LOGO_PADRAO_BASE64), 'image/png', 'logo.png');
    } catch (e) {}
  }
  return null;
}
