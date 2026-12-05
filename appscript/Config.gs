/**
 * Configuração e schema da Ficha de Acolhimento Social.
 * Rode inicializarSistema() uma vez pelo editor do Apps Script.
 */

var APP_NAME = 'Acolhimento Social — Unimed Serrana RJ';
var SHEET_ATENDIMENTOS = 'Atendimentos';
var SHEET_USUARIOS = 'Usuarios';
var SHEET_CONFIG = 'Config';
var PASTA_PDF_NOME = 'PDFs Acolhimento Social';

/** Colunas da aba Atendimentos (ordem fixa). */
var COLUNAS = [
  'id',
  'status',
  'criado_em',
  'atualizado_em',
  'preenchido_por',
  'pdf_url',
  'pdf_file_id',
  // 1. Identificação
  'data_acolhimento',
  'nome_completo',
  'data_nascimento',
  'idade',
  'endereco',
  'telefone_contato',
  'responsavel_acompanha',
  'grau_parentesco_acompanha',
  // 2. Responsáveis
  'resp_nome',
  'resp_idade',
  'resp_parentesco',
  'resp_profissao',
  'resp_escolaridade',
  'resp_telefone',
  'outro_nome',
  'outro_idade',
  'outro_profissao',
  'outro_telefone',
  // 3. Composição familiar
  'qtd_pessoas_domicilio',
  'possui_irmaos',
  'rede_apoio',
  'integrantes_familia',
  // 4. Socioeconômicas
  'fonte_renda',
  'renda_aproximada',
  'situacao_moradia',
  'residem_em',
  'beneficio_bolsa',
  'beneficio_bpc',
  'beneficio_pensao',
  'beneficio_outros',
  'beneficio_nao',
  // 5. Escolarização
  'frequenta_ensino',
  'nome_instituicao',
  'ano_serie',
  'apoio_escolar',
  'dificuldades_escolarizacao',
  // 6. Saúde
  'diagnostico',
  'diagnostico_quais',
  'medicamentos',
  'medicamentos_quais',
  'alergias',
  'alergias_quais',
  'restricoes_alimentares',
  'restricoes_quais',
  'prof_neurologista',
  'prof_psiquiatra',
  'prof_psicologo',
  'prof_fono',
  'prof_to',
  'prof_fisio',
  'prof_psicopedagogo',
  'prof_nutricionista',
  'prof_outros',
  'prof_outros_quais',
  'outros_acompanhamentos',
  'outros_acompanhamentos_quais',
  'particularidade_sensorial',
  'particularidade_quais',
  // 7. Rede de apoio
  'outra_instituicao',
  'outra_instituicao_quais',
  'rede_publica_saude',
  'cadastro_unico',
  'possui_identidade',
  // 8. Escuta
  'expectativas',
  'dificuldades_familia',
  'necessidades_prioritarias',
  'informacoes_complementares',
  'orientacoes_encaminhamentos',
  'profissional_nome',
  'profissional_cress'
];

var SECOES = [
  { id: 1, titulo: 'Identificação', sub: 'Criança / adolescente' },
  { id: 2, titulo: 'Responsáveis', sub: 'Cuidador e outro responsável' },
  { id: 3, titulo: 'Composição familiar', sub: 'Domicílio e rede de apoio' },
  { id: 4, titulo: 'Condições socioeconômicas', sub: 'Renda, moradia e benefícios' },
  { id: 5, titulo: 'Escolarização', sub: 'Participação social' },
  { id: 6, titulo: 'Saúde e desenvolvimento', sub: 'Diagnóstico e acompanhamentos' },
  { id: 7, titulo: 'Rede e direitos', sub: 'Acesso e documentação' },
  { id: 8, titulo: 'Escuta do Serviço Social', sub: 'Observações e encaminhamentos' }
];

/**
 * Inicializa planilha, abas, pasta de PDFs e usuário dono.
 * Execute esta função UMA VEZ no editor (Executar ▶).
 */
function inicializarSistema() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Abra este script a partir de uma Planilha Google (Extensões > Apps Script).');
  }

  garantirAba_(ss, SHEET_ATENDIMENTOS, COLUNAS);

  var usuarios = garantirAba_(ss, SHEET_USUARIOS, ['email', 'nome', 'ativo']);
  if (usuarios.getLastRow() < 2) {
    var me = Session.getEffectiveUser().getEmail();
    usuarios.appendRow([me, 'Administrador', 'sim']);
  }

  var config = garantirAba_(ss, SHEET_CONFIG, ['chave', 'valor']);
  var pastaId = getConfig_('pasta_pdf_id');
  if (!pastaId) {
    var pasta = DriveApp.createFolder(PASTA_PDF_NOME);
    setConfig_('pasta_pdf_id', pasta.getId());
    setConfig_('pasta_pdf_url', pasta.getUrl());
  }

  setConfig_('app_nome', APP_NAME);
  setConfig_('inicializado_em', new Date().toISOString());

  SpreadsheetApp.getUi().alert(
    'Sistema pronto!\n\n' +
      '1) Em Implantar > Nova implantação > App da Web\n' +
      '2) Executar como: Eu\n' +
      '3) Quem tem acesso: Qualquer pessoa com Conta Google\n' +
      '4) Autorize e copie o URL\n\n' +
      'Libere e-mails na aba Usuarios.'
  );
}

function garantirAba_(ss, nome, headers) {
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
  }
  var range = sh.getRange(1, 1, 1, headers.length);
  range.setValues([headers]);
  range.setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

function getConfig_(chave) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  if (!sh) return '';
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === chave) return String(data[i][1] || '');
  }
  return '';
}

function setConfig_(chave, valor) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  if (!sh) return;
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === chave) {
      sh.getRange(i + 1, 2).setValue(valor);
      return;
    }
  }
  sh.appendRow([chave, valor]);
}
