/**
 * Gera PDF da ficha o mais próximo possível do modelo oficial.
 * Cria um Google Doc temporário, preenche e exporta como PDF.
 */

function gerarPdfDoAtendimento_(row, user) {
  var pastaId = getConfig_('pasta_pdf_id');
  if (!pastaId) throw new Error('Pasta de PDFs não configurada. Rode inicializarSistema().');

  var nome = String(row.nome_completo || 'sem-nome')
    .replace(/[\\/:*?"<>|]/g, ' ')
    .trim()
    .substring(0, 60);
  var dataRef = String(row.data_acolhimento || '').substring(0, 10) || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var titulo = 'Acolhimento Social — ' + nome + ' — ' + dataRef;

  var doc = DocumentApp.create(titulo);
  var body = doc.getBody();
  // Espaço para cabeçalho (logo) e rodapé (ANS + contato)
  body.setMarginTop(100);
  body.setMarginBottom(130);
  body.setMarginLeft(54);
  body.setMarginRight(54);

  configurarCabecalhoRodape_(doc);
  montarFicha_(body, row);

  doc.saveAndClose();

  var file = DriveApp.getFileById(doc.getId());
  var pdfBlob = file.getAs(MimeType.PDF).setName(titulo + '.pdf');
  var pasta = DriveApp.getFolderById(pastaId);
  var pdfFile = pasta.createFile(pdfBlob);

  // Remove o Doc intermediário (fica só o PDF)
  file.setTrashed(true);

  try {
    pdfFile.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.VIEW);
  } catch (e) {
    // ok em contas pessoais
  }

  return {
    ok: true,
    url: pdfFile.getUrl(),
    fileId: pdfFile.getId(),
    nome: pdfFile.getName(),
    geradoPor: user.email,
    versao: 'pdf-v5-texto-preto'
  };
}

function obterHeader_(doc) {
  try {
    var h = doc.getHeader();
    if (h) return h;
  } catch (e) {}
  try {
    return doc.addHeader();
  } catch (e2) {
    return doc.getHeader();
  }
}

function obterFooter_(doc) {
  try {
    var f = doc.getFooter();
    if (f) return f;
  } catch (e) {}
  try {
    return doc.addFooter();
  } catch (e2) {
    return doc.getFooter();
  }
}

/**
 * Header: logo Unimed à DIREITA.
 * Footer (1x só): contato à ESQUERDA + tarjeta ANS à DIREITA.
 */
function configurarCabecalhoRodape_(doc) {
  var header = obterHeader_(doc);
  try {
    header.clear();
  } catch (eClearH) {}

  try {
    var logoImg = header.appendImage(blobFromB64_(Logos.LOGO_UNIMED_B64, 'logo.png'));
    logoImg.setWidth(150);
    logoImg.setHeight(55);
    try {
      logoImg.getParent().asParagraph().setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    } catch (eAlign) {}
  } catch (e1) {
    var p = header.appendParagraph('UNIMED SERRANA RJ');
    p.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    p.editAsText().setBold(true).setForegroundColor('#00995D').setFontSize(14);
  }

  var footer = obterFooter_(doc);
  try {
    footer.clear();
  } catch (eClearF) {}

  // Tabela 2 colunas sem borda: [contato | ANS]
  var table = footer.appendTable([['', '']]);
  table.setBorderWidth(0);
  try {
    table.setColumnWidth(0, 340);
    table.setColumnWidth(1, 160);
  } catch (eCol) {}

  var cellEsq = table.getCell(0, 0);
  var cellDir = table.getCell(0, 1);
  cellEsq.clear();
  cellDir.clear();
  cellEsq.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
  cellDir.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);

  // Esquerda: imagem de contato (ou texto)
  var okContato = false;
  try {
    var contato = cellEsq.appendImage(blobFromB64_(Logos.LOGO_CONTATO_B64, 'contato.png'));
    contato.setWidth(320);
    contato.setHeight(52);
    okContato = true;
  } catch (eContato) {}
  if (!okContato) {
    escreverContatoTexto_(cellEsq);
  }

  // Direita: tarjeta ANS
  var okAns = false;
  try {
    var ans = cellDir.appendImage(blobFromB64_(Logos.LOGO_ANS_B64, 'ans.png'));
    ans.setWidth(130);
    ans.setHeight(22);
    try {
      ans.getParent().asParagraph().setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    } catch (eAnsAlign) {}
    okAns = true;
  } catch (eAns) {}
  if (!okAns) {
    var pTag = cellDir.appendParagraph('ANS - Nº 33547-9');
    pTag.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    pTag.editAsText().setFontSize(9).setBold(true);
  }
}

function escreverContatoTexto_(container) {
  var linhas = [
    'www.unimedserranarj.coop.br',
    'Rua Prudente de Moraes, nº 60 – Vila Nova – CEP: 28630-010',
    'Nova Friburgo/RJ – CNPJ: 29.135.795.0001/27',
    'Tel: (22) 2519-8100'
  ];
  for (var i = 0; i < linhas.length; i++) {
    var p = container.appendParagraph(linhas[i]);
    p.setSpacingBefore(0);
    p.setSpacingAfter(0);
    p.editAsText().setFontSize(8).setForegroundColor('#00995D');
  }
}

function montarFicha_(body, d) {
  var titulo = body.appendParagraph('FICHA DE ACOLHIMENTO SOCIAL');
  titulo.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  titulo.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  titulo.editAsText().setBold(true).setFontSize(14);

  var sub = body.appendParagraph('ATENDIMENTO INFANTOJUVENIL – SERVIÇO SOCIAL');
  sub.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  sub.editAsText().setBold(true).setFontSize(11);

  body.appendParagraph('Data do acolhimento: ' + fmtDataBr_(d.data_acolhimento) + '.').setSpacingAfter(8);

  // 1
  secao_(body, '1. IDENTIFICAÇÃO DA CRIANÇA/ADOLESCENTE');
  linha_(body, 'Nome completo: ' + val_(d.nome_completo));
  linha_(body, 'Data de nascimento: ' + fmtDataBr_(d.data_nascimento) + '    Idade: ' + val_(d.idade));
  linha_(body, 'Endereço: ' + val_(d.endereco));
  linha_(body, 'Telefone para contato: ' + val_(d.telefone_contato));
  linha_(body, 'Responsável que acompanha o acolhimento: ' + val_(d.responsavel_acompanha));
  linha_(body, 'Grau de parentesco/vínculo: ' + val_(d.grau_parentesco_acompanha));

  // 2
  secao_(body, '2. IDENTIFICAÇÃO DOS RESPONSÁVEIS');
  linha_(body, 'Responsável legal e/ou principal cuidador:', true);
  linha_(body, 'Nome completo: ' + val_(d.resp_nome));
  linha_(body, 'Idade: ' + val_(d.resp_idade) + '    Grau de parentesco: ' + val_(d.resp_parentesco));
  linha_(body, 'Profissão/ocupação: ' + val_(d.resp_profissao) + '    Escolaridade: ' + val_(d.resp_escolaridade));
  linha_(body, 'Telefone: ' + val_(d.resp_telefone));
  linha_(body, 'Outro responsável:', true);
  linha_(body, 'Nome completo: ' + val_(d.outro_nome));
  linha_(body, 'Idade: ' + val_(d.outro_idade) + '    Profissão/ocupação: ' + val_(d.outro_profissao));
  linha_(body, 'Telefone: ' + val_(d.outro_telefone));

  // 3
  secao_(body, '3. COMPOSIÇÃO FAMILIAR');
  linha_(body, 'Quantas pessoas residem no domicílio? ' + val_(d.qtd_pessoas_domicilio));
  linha_(body, 'A criança/adolescente possui irmãos? ' + checkPar_(d.possui_irmaos));
  linha_(body, 'A família possui rede de apoio? ' + checkPar_(d.rede_apoio));
  linha_(body, 'Quem são os integrantes da família e quais seus respectivos vínculos?');
  paragrafoLongo_(body, d.integrantes_familia);

  // 4
  secao_(body, '4. CONDIÇÕES SOCIOECONÔMICAS');
  linha_(body, 'Principal fonte de renda familiar: ' + val_(d.fonte_renda));
  linha_(body, 'Renda familiar aproximada: ' + val_(d.renda_aproximada));
  linha_(body, 'Situação de moradia: ' + opcoes_(d.situacao_moradia, ['Própria', 'Alugada', 'Cedida', 'Outra'], ['propria', 'alugada', 'cedida', 'outra']));
  linha_(body, 'Residem em: ' + opcoes_(d.residem_em, ['Casa', 'Apartamento', 'Sítio', 'Outro'], ['casa', 'apartamento', 'sitio', 'outro']));
  linha_(
    body,
    'A família recebe algum benefício social? ' +
      marcador_(d.beneficio_bolsa, 'Bolsa Família') +
      '  ' +
      marcador_(d.beneficio_bpc, 'BPC') +
      '  ' +
      marcador_(d.beneficio_pensao, 'Pensão') +
      '  ' +
      marcador_(d.beneficio_outros, 'Outros') +
      '  ' +
      marcador_(d.beneficio_nao, 'Não recebe')
  );

  // 5
  secao_(body, '5. ESCOLARIZAÇÃO E PARTICIPAÇÃO SOCIAL');
  linha_(body, 'Frequenta instituição de ensino? ' + checkPar_(d.frequenta_ensino));
  linha_(body, 'Nome da instituição: ' + val_(d.nome_instituicao));
  linha_(body, 'Ano/série: ' + val_(d.ano_serie));
  linha_(body, 'Possui profissional de apoio escolar? ' + checkTri_(d.apoio_escolar));
  linha_(body, 'A família identifica dificuldades no processo de escolarização ou socialização? ' + checkPar_(d.dificuldades_escolarizacao));

  // 6
  secao_(body, '6. SAÚDE, DESENVOLVIMENTO E NECESSIDADES DE APOIO');
  linha_(body, 'Possui diagnóstico ou hipótese diagnóstica? ' + checkDiag_(d.diagnostico));
  linha_(body, 'Qual(is)?');
  paragrafoLongo_(body, d.diagnostico_quais);
  linha_(body, 'Faz uso contínuo de medicamentos? ' + checkPar_(d.medicamentos) + '    Quais?');
  paragrafoLongo_(body, d.medicamentos_quais);
  linha_(body, 'Possui alergias? ' + checkPar_(d.alergias));
  linha_(body, 'Quais?');
  paragrafoLongo_(body, d.alergias_quais);
  linha_(body, 'Possui restrições alimentares? ' + checkPar_(d.restricoes_alimentares));
  linha_(body, 'Quais?');
  paragrafoLongo_(body, d.restricoes_quais);
  linha_(body, 'A criança realiza acompanhamento com quais profissionais?', true);
  linha_(
    body,
    [
      marcador_(d.prof_neurologista, 'Neurologista'),
      marcador_(d.prof_psiquiatra, 'Psiquiatra'),
      marcador_(d.prof_psicologo, 'Psicólogo'),
      marcador_(d.prof_fono, 'Fonoaudiólogo'),
      marcador_(d.prof_to, 'Terapeuta Ocupacional'),
      marcador_(d.prof_fisio, 'Fisioterapeuta'),
      marcador_(d.prof_psicopedagogo, 'Psicopedagogo'),
      marcador_(d.prof_nutricionista, 'Nutricionista'),
      marcador_(d.prof_outros, 'Outros') + (val_(d.prof_outros_quais) ? ' ' + val_(d.prof_outros_quais) : '')
    ].join('   ')
  );
  linha_(body, 'Realiza acompanhamento com outros profissionais? ' + checkPar_(d.outros_acompanhamentos));
  linha_(body, 'Quais?');
  paragrafoLongo_(body, d.outros_acompanhamentos_quais);
  linha_(body, 'Existe alguma particularidade relacionada à comunicação, interação ou processamento sensorial que a clínica deva conhecer? ' + checkPar_(d.particularidade_sensorial));
  linha_(body, 'Quais?');
  paragrafoLongo_(body, d.particularidade_quais);

  // 7
  secao_(body, '7. REDE DE APOIO E ACESSO AOS DIREITOS');
  linha_(body, 'Já realizou acompanhamento em outra instituição? ' + checkPar_(d.outra_instituicao));
  linha_(body, 'Quais?');
  paragrafoLongo_(body, d.outra_instituicao_quais);
  linha_(body, 'Possui acompanhamento na rede pública de saúde? ' + checkPar_(d.rede_publica_saude));
  linha_(body, 'Possui Cadastro Único? ' + checkPar_(d.cadastro_unico));
  linha_(body, 'O infanto possui identidade? ' + checkPar_(d.possui_identidade));

  // 8
  secao_(body, '8. ESCUTA E OBSERVAÇÕES DO SERVIÇO SOCIAL');
  linha_(body, 'Quais são as principais expectativas da família em relação aos atendimentos?', true);
  paragrafoLongo_(body, d.expectativas);
  linha_(body, 'Quais são as principais dificuldades enfrentadas pela família no cuidado e acompanhamento da criança/adolescente?', true);
  paragrafoLongo_(body, d.dificuldades_familia);
  linha_(body, 'Quais necessidades a família considera prioritárias neste momento?', true);
  paragrafoLongo_(body, d.necessidades_prioritarias);
  linha_(body, 'Informações complementares:', true);
  paragrafoLongo_(body, d.informacoes_complementares);
  linha_(body, 'Orientações e encaminhamentos realizados pelo Serviço Social:', true);
  paragrafoLongo_(body, d.orientacoes_encaminhamentos);

  body.appendParagraph('');
  linha_(body, 'Profissional responsável pelo acolhimento:', true);
  linha_(body, 'Nome: ' + val_(d.profissional_nome));
  linha_(body, 'CRESS: ' + val_(d.profissional_cress));
  linha_(body, 'Assinatura: _________________________________');
}

function blobFromB64_(b64, name) {
  return Utilities.newBlob(Utilities.base64Decode(b64), 'image/png', name);
}

function secao_(body, texto) {
  var p = body.appendParagraph(texto);
  p.setSpacingBefore(10);
  p.setSpacingAfter(4);
  // Preto como no .docx oficial (verde só no branding do rodapé/logo)
  p.editAsText().setBold(true).setFontSize(11).setForegroundColor('#000000');
}

function linha_(body, texto, negrito) {
  var p = body.appendParagraph(texto || '');
  p.setSpacingAfter(2);
  // Cor explícita: o Docs herda o verde da seção anterior se não definir
  p.editAsText().setFontSize(10).setForegroundColor('#000000').setBold(!!negrito);
  return p;
}

function paragrafoLongo_(body, texto) {
  var t = val_(texto) || '________________________________________________________________';
  var p = body.appendParagraph(t);
  p.setSpacingAfter(6);
  p.editAsText().setFontSize(10).setForegroundColor('#000000');
}

function val_(v) {
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

function sim_(v) {
  var s = String(v || '')
    .trim()
    .toLowerCase();
  return s === 'sim' || s === 's' || s === 'yes' || s === 'true' || s === '1' || s === 'on';
}

function checkPar_(v) {
  var s = String(v || '')
    .trim()
    .toLowerCase();
  if (s === 'sim' || s === 's') return '( X ) Sim   (   ) Não';
  if (s === 'nao' || s === 'não' || s === 'n') return '(   ) Sim   ( X ) Não';
  return '(   ) Sim   (   ) Não';
}

function checkTri_(v) {
  var s = String(v || '')
    .trim()
    .toLowerCase();
  if (s === 'sim') return '( X ) Sim   (   ) Não   (   ) Não se aplica';
  if (s === 'nao' || s === 'não') return '(   ) Sim   ( X ) Não   (   ) Não se aplica';
  if (s === 'na' || s === 'n/a' || s === 'nao se aplica' || s === 'não se aplica') {
    return '(   ) Sim   (   ) Não   ( X ) Não se aplica';
  }
  return '(   ) Sim   (   ) Não   (   ) Não se aplica';
}

function checkDiag_(v) {
  var s = String(v || '')
    .trim()
    .toLowerCase();
  if (s === 'sim') return '( X ) Sim   (   ) Não   (   ) Em investigação';
  if (s === 'nao' || s === 'não') return '(   ) Sim   ( X ) Não   (   ) Em investigação';
  if (s === 'investigacao' || s === 'investigação' || s === 'em investigacao' || s === 'em investigação') {
    return '(   ) Sim   (   ) Não   ( X ) Em investigação';
  }
  return '(   ) Sim   (   ) Não   (   ) Em investigação';
}

function marcador_(v, label) {
  return (sim_(v) ? '( X ) ' : '(   ) ') + label;
}

function opcoes_(valor, labels, keys) {
  var s = String(valor || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
  var parts = [];
  for (var i = 0; i < labels.length; i++) {
    var key = String(keys[i] || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
    var lab = String(labels[i])
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
    var on = s === key || s === lab;
    parts.push((on ? '( X ) ' : '(   ) ') + labels[i]);
  }
  return parts.join('   ');
}

function fmtDataBr_(v) {
  var s = String(v || '').trim();
  if (!s) return '_____ /_____ /_______';
  // yyyy-MM-dd
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[3] + '/' + m[2] + '/' + m[1];
  return s;
}
