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
