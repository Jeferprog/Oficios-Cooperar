/**
 * ============================================================================
 *  Portal de Ofícios — CÓDIGO DO SERVIDOR (arquivo único)
 * ============================================================================
 *  Este arquivo é a CONCATENAÇÃO de todos os arquivos .gs de /src, gerado para
 *  facilitar a instalação MANUAL: basta colar TODO este conteúdo em um único
 *  arquivo de Script (ex.: "Codigo.gs") no editor do Apps Script.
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
    gov_assinador_url: 'https://assinador.iti.br/'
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
    token: params.token || ''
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
 * Dados iniciais entregues ao carregar a interface (usuário, config, contadores).
 */
function getEstadoInicial() {
  var cfg = getConfiguracoes();
  return {
    usuario: obterEmailUsuario_(),
    urlWebApp: getUrlWebApp_(),
    config: cfg,
    contadores: contarPorStatus()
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
  obj.valorFormatado = formatarMoeda_(obj.valorOperacao);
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

/* ------------------------------------------------------------------ *
 * Numeração sequencial (protegida por Lock para evitar duplicidade)
 * ------------------------------------------------------------------ */

function proximoNumero_() {
  var aba = getAbaOficios_();
  var ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return 1;
  var numeros = aba.getRange(2, 1, ultimaLinha - 1, 1).getValues();
  var max = 0;
  for (var i = 0; i < numeros.length; i++) {
    var n = Number(numeros[i][0]) || 0;
    if (n > max) max = n;
  }
  return max + 1;
}

/* ------------------------------------------------------------------ *
 * Criação
 * ------------------------------------------------------------------ */

/**
 * Cria um novo ofício: valida, numera, gera o documento/PDF, grava e
 * dispara a notificação para o 1º signatário.
 * @param {Object} dados campos do formulário de Geração.
 * @return {Object} resultado { ok, numero, numeroFormatado, mensagem }.
 */
function criarOficio(dados) {
  var erros = validarDadosOficio_(dados);
  if (erros.length) {
    return { ok: false, mensagem: 'Verifique os campos:\n- ' + erros.join('\n- ') };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var aba = getAbaOficios_();
    var numero = proximoNumero_();
    var ano = new Date().getFullYear();
    var token = Utilities.getUuid().replace(/-/g, '');

    var registro = {
      numero: numero,
      ano: ano,
      dataCriacao: new Date().toISOString(),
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

    aba.appendRow(objetoParaLinha_(registro));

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
  if (!d.cpfCnpj) erros.push('CPF/CNPJ é obrigatório.');
  if (!paraNumero_(d.valorOperacao)) erros.push('Valor da operação inválido.');
  if (!d.sig1Nome || !d.sig1Email) erros.push('1º signatário (nome e e-mail) é obrigatório.');
  if (!d.sig2Nome || !d.sig2Email) erros.push('2º signatário (nome e e-mail) é obrigatório.');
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
  var aba = getAbaOficios_();
  var ultima = aba.getLastRow();
  if (ultima < 2) return [];
  var valores = aba.getRange(2, 1, ultima - 1, CFG.COLUNAS.length).getValues();
  var lista = valores.map(linhaParaObjeto_);

  var filtrada = lista.filter(function (o) {
    if (filtro === 'finalizados') return o.status === CFG.STATUS.FINALIZADO;
    if (filtro === 'pendentes') {
      return o.status === CFG.STATUS.AGUARDA_1 || o.status === CFG.STATUS.AGUARDA_2;
    }
    return true; // todos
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
  corpo.setMarginTop(56).setMarginBottom(56).setMarginLeft(72).setMarginRight(72);

  var azul = '#002b5c';
  var cinza = '#43474f';

  // Cabeçalho: nome da cooperativa
  var cab = corpo.appendParagraph(cfg.coop_nome || 'Cooperativa de Crédito');
  cab.setHeading(DocumentApp.ParagraphHeading.TITLE);
  cab.editAsText().setForegroundColor(azul).setBold(true);
  cab.setFontSize(16);

  var sub = corpo.appendParagraph('Gestão de Ofícios de Parâmetros');
  sub.setFontSize(9).editAsText().setForegroundColor(cinza);
  sub.setSpacingAfter(14);

  // Número e data
  var pNum = corpo.appendParagraph('OFÍCIO Nº ' + numeroFmt);
  pNum.setBold(true).setFontSize(12).editAsText().setForegroundColor(azul);

  var dataExtenso = (cfg.coop_cidade || '') + ', ' + dataPorExtenso_(new Date());
  var pData = corpo.appendParagraph(dataExtenso);
  pData.setFontSize(10).editAsText().setForegroundColor(cinza);
  pData.setSpacingAfter(12);

  // Assunto e destinatário
  var assunto = (cfg.oficio_assunto_prefixo || 'Abertura de Parâmetro') + ' — ' + reg.modalidade;
  var pAss = corpo.appendParagraph('Assunto: ' + assunto);
  pAss.setBold(true).setFontSize(11);
  pAss.setSpacingAfter(8);

  var pDest = corpo.appendParagraph(cfg.coop_destinatario || 'À Diretoria de Crédito');
  pDest.setFontSize(11);
  pDest.setSpacingAfter(12);

  // Introdução
  var intro = corpo.appendParagraph(
    'Prezados(as) Senhores(as), vimos por meio deste solicitar a abertura de parâmetro ' +
    'referente à operação de crédito a seguir detalhada, submetendo à apreciação e ' +
    'aprovação as condições negociadas:'
  );
  intro.setFontSize(11).setSpacingAfter(10);
  intro.editAsText().setBold(false);

  // Tabela de dados da operação
  var linhas = [
    ['Modalidade', reg.modalidade],
    ['Associado', reg.associado],
    ['CPF/CNPJ', reg.cpfCnpj],
    ['Valor da Operação', formatarMoeda_(reg.valorOperacao)],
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
    celRotulo.editAsText().setBold(true).setForegroundColor(azul).setFontSize(10);
    var celValor = tabela.getRow(i).getCell(1);
    celValor.editAsText().setBold(false).setForegroundColor('#191c1e').setFontSize(10);
  }

  // Parecer / motivo
  corpo.appendParagraph('').setSpacingAfter(4);
  var hParecer = corpo.appendParagraph('MOTIVO DA CONTRATAÇÃO / PARECER DE DEFESA DO CRÉDITO');
  hParecer.setBold(true).setFontSize(11).editAsText().setForegroundColor(azul);
  hParecer.setSpacingBefore(10).setSpacingAfter(6);

  var pParecer = corpo.appendParagraph(reg.motivoParecer || '—');
  pParecer.setFontSize(11).setSpacingAfter(16);
  pParecer.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);

  // Fechamento
  var fecho = corpo.appendParagraph(
    'Sendo o que se apresenta para o momento, colocamo-nos à disposição para os ' +
    'esclarecimentos que se fizerem necessários.'
  );
  fecho.setFontSize(11).setSpacingAfter(28);
  fecho.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);

  // Blocos de assinatura (2 representantes)
  appendBlocoAssinatura_(corpo, reg.sig1Nome, reg.sig1Cargo);
  corpo.appendParagraph('').setSpacingAfter(18);
  appendBlocoAssinatura_(corpo, reg.sig2Nome, reg.sig2Cargo);

  // Nota gov.br
  var nota = corpo.appendParagraph(
    'Documento assinado eletronicamente pelos representantes acima por meio da ' +
    'Assinatura Eletrônica gov.br. A validade jurídica é conferida pelas assinaturas ' +
    'digitais anexadas ao arquivo PDF final.'
  );
  nota.setFontSize(8).setSpacingBefore(28).editAsText().setForegroundColor(cinza).setItalic(true);

  doc.saveAndClose();

  // Move o Doc para a pasta e exporta PDF
  var arquivoDoc = DriveApp.getFileById(doc.getId());
  moverArquivo_(arquivoDoc, pastaGerados);

  var pdfBlob = arquivoDoc.getAs('application/pdf').setName(nomeBase + '.pdf');
  var pdfFile = pastaGerados.createFile(pdfBlob);

  return { docId: doc.getId(), pdfId: pdfFile.getId() };
}

function appendBlocoAssinatura_(corpo, nome, cargo) {
  var linha = corpo.appendParagraph('__________________________________________');
  linha.setFontSize(11).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var pNome = corpo.appendParagraph(nome || '');
  pNome.setBold(true).setFontSize(11).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var pCargo = corpo.appendParagraph(cargo || 'Representante da Cooperativa');
  pCargo.setFontSize(10).setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .editAsText().setForegroundColor('#43474f');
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
      // 1ª assinatura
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
    linha('CPF/CNPJ', reg.cpfCnpj) +
    linha('Valor da Operação', formatarMoeda_(reg.valorOperacao)) +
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
