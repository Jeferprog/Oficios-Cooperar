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
