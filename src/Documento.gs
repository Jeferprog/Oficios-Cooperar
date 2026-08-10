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
