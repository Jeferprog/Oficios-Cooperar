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
