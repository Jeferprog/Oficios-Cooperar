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
