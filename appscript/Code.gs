/**
 * Entrada do Web App e API chamada pelo frontend.
 */

function doGet(e) {
  var user = getUsuarioAtual_();
  if (!user.autorizado) {
    return HtmlService.createTemplateFromFile('AcessoNegado')
      .evaluate()
      .setTitle('Acesso negado')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var t = HtmlService.createTemplateFromFile('Index');
  t.usuario = user;
  t.appNome = APP_NAME;
  t.secoes = SECOES;
  return t
    .evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Inclui arquivos HTML parciais. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getUsuarioAtual_() {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
  } catch (err) {
    email = '';
  }
  email = String(email).trim().toLowerCase();
  if (!email) {
    return { autorizado: false, email: '', nome: '', motivo: 'Faça login com uma Conta Google.' };
  }

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USUARIOS);
  if (!sh) {
    return { autorizado: false, email: email, nome: '', motivo: 'Sistema não inicializado. Rode inicializarSistema().' };
  }

  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var rowEmail = String(data[i][0] || '')
      .trim()
      .toLowerCase();
    var ativo = String(data[i][2] || '')
      .trim()
      .toLowerCase();
    if (rowEmail === email && (ativo === 'sim' || ativo === 's' || ativo === 'yes' || ativo === '1')) {
      return {
        autorizado: true,
        email: email,
        nome: String(data[i][1] || email)
      };
    }
  }

  return {
    autorizado: false,
    email: email,
    nome: '',
    motivo: 'Seu e-mail não está liberado na aba Usuarios.'
  };
}

/** API: dados iniciais da UI. */
function apiBootstrap() {
  var user = exigirAuth_();
  return {
    ok: true,
    usuario: user,
    appNome: APP_NAME,
    secoes: SECOES,
    colunas: COLUNAS
  };
}

/** API: listar atendimentos (mais recentes primeiro). */
function apiListar(filtro) {
  exigirAuth_();
  filtro = filtro || {};
  return listarAtendimentos_(filtro);
}

/** API: obter um atendimento por id. */
function apiObter(id) {
  exigirAuth_();
  var row = obterPorId_(id);
  if (!row) throw new Error('Atendimento não encontrado.');
  return row;
}

/** API: salvar (criar ou atualizar). */
function apiSalvar(dados) {
  var user = exigirAuth_();
  if (!dados || typeof dados !== 'object') throw new Error('Dados inválidos.');
  return salvarAtendimento_(dados, user);
}

/** API: gerar PDF e gravar link na planilha. */
function apiGerarPdf(id) {
  var user = exigirAuth_();
  var row = obterPorId_(id);
  if (!row) throw new Error('Atendimento não encontrado.');
  var result = gerarPdfDoAtendimento_(row, user);
  atualizarPdfMeta_(id, result.url, result.fileId);
  return result;
}

/** API: excluir atendimento (e PDF se existir). */
function apiExcluir(id) {
  exigirAuth_();
  return excluirAtendimento_(id);
}

function exigirAuth_() {
  var user = getUsuarioAtual_();
  if (!user.autorizado) {
    throw new Error(user.motivo || 'Não autorizado.');
  }
  return user;
}
