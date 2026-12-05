/**
 * Persistência na planilha Atendimentos.
 */

function sheetAtendimentos_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ATENDIMENTOS);
  if (!sh) throw new Error('Aba Atendimentos não encontrada. Rode inicializarSistema().');
  return sh;
}

function rowToObject_(headers, values) {
  var obj = {};
  for (var i = 0; i < headers.length; i++) {
    var v = values[i];
    if (v instanceof Date) {
      obj[headers[i]] = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    } else if (v === null || v === undefined) {
      obj[headers[i]] = '';
    } else {
      obj[headers[i]] = v;
    }
  }
  return obj;
}

function objectToRow_(obj) {
  return COLUNAS.map(function (c) {
    var v = obj[c];
    if (v === true) return 'sim';
    if (v === false) return '';
    return v === null || v === undefined ? '' : v;
  });
}

function listarAtendimentos_(filtro) {
  var sh = sheetAtendimentos_();
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return [];

  var headers = data[0].map(String);
  var q = String((filtro && filtro.q) || '')
    .trim()
    .toLowerCase();
  var soHoje = !!(filtro && filtro.hoje);
  var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  var list = [];
  for (var i = 1; i < data.length; i++) {
    var obj = rowToObject_(headers, data[i]);
    obj._row = i + 1;
    if (soHoje) {
      var d = String(obj.data_acolhimento || obj.criado_em || '').substring(0, 10);
      if (d !== hoje) continue;
    }
    if (q) {
      var blob = (
        String(obj.nome_completo || '') +
        ' ' +
        String(obj.resp_nome || '') +
        ' ' +
        String(obj.id || '')
      ).toLowerCase();
      if (blob.indexOf(q) === -1) continue;
    }
    list.push(obj);
  }

  list.sort(function (a, b) {
    return String(b.atualizado_em || b.criado_em).localeCompare(String(a.atualizado_em || a.criado_em));
  });
  return list;
}

function obterPorId_(id) {
  var sh = sheetAtendimentos_();
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return null;
  var headers = data[0].map(String);
  var idCol = headers.indexOf('id');
  if (idCol < 0) return null;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      var obj = rowToObject_(headers, data[i]);
      obj._row = i + 1;
      return obj;
    }
  }
  return null;
}

function salvarAtendimento_(dados, user) {
  var sh = sheetAtendimentos_();
  var agora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
  var id = String(dados.id || '').trim();
  var existente = id ? obterPorId_(id) : null;

  var registro = {};
  COLUNAS.forEach(function (c) {
    if (dados.hasOwnProperty(c)) registro[c] = dados[c];
  });

  // checkboxes booleanos → sim/não textual onde fizer sentido
  [
    'beneficio_bolsa',
    'beneficio_bpc',
    'beneficio_pensao',
    'beneficio_outros',
    'beneficio_nao',
    'prof_neurologista',
    'prof_psiquiatra',
    'prof_psicologo',
    'prof_fono',
    'prof_to',
    'prof_fisio',
    'prof_psicopedagogo',
    'prof_nutricionista',
    'prof_outros'
  ].forEach(function (k) {
    if (registro[k] === true || registro[k] === 'true' || registro[k] === 'sim' || registro[k] === 'on') {
      registro[k] = 'sim';
    } else if (registro[k] === false || registro[k] === 'false') {
      registro[k] = '';
    }
  });

  if (!String(registro.nome_completo || '').trim()) {
    throw new Error('Informe o nome completo da criança/adolescente.');
  }

  if (existente) {
    registro.id = existente.id;
    registro.criado_em = existente.criado_em;
    registro.pdf_url = dados.pdf_url != null ? dados.pdf_url : existente.pdf_url;
    registro.pdf_file_id = dados.pdf_file_id != null ? dados.pdf_file_id : existente.pdf_file_id;
  } else {
    registro.id = id || Utilities.getUuid().replace(/-/g, '').substring(0, 12);
    registro.criado_em = agora;
  }

  registro.atualizado_em = agora;
  registro.preenchido_por = user.email;
  registro.status = registro.status || 'salvo';

  var rowValues = objectToRow_(registro);

  if (existente) {
    sh.getRange(existente._row, 1, 1, COLUNAS.length).setValues([rowValues]);
  } else {
    sh.appendRow(rowValues);
  }

  return obterPorId_(registro.id);
}

function atualizarPdfMeta_(id, url, fileId) {
  var row = obterPorId_(id);
  if (!row) return;
  var sh = sheetAtendimentos_();
  var headers = sh.getRange(1, 1, 1, COLUNAS.length).getValues()[0];
  var urlCol = headers.indexOf('pdf_url') + 1;
  var idCol = headers.indexOf('pdf_file_id') + 1;
  var statusCol = headers.indexOf('status') + 1;
  var updCol = headers.indexOf('atualizado_em') + 1;
  if (urlCol > 0) sh.getRange(row._row, urlCol).setValue(url);
  if (idCol > 0) sh.getRange(row._row, idCol).setValue(fileId);
  if (statusCol > 0) sh.getRange(row._row, statusCol).setValue('pdf_gerado');
  if (updCol > 0) {
    sh.getRange(row._row, updCol).setValue(
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss")
    );
  }
}

function excluirAtendimento_(id) {
  var row = obterPorId_(id);
  if (!row) throw new Error('Atendimento não encontrado.');
  if (row.pdf_file_id) {
    try {
      DriveApp.getFileById(String(row.pdf_file_id)).setTrashed(true);
    } catch (e) {
      // ignora se já removido
    }
  }
  sheetAtendimentos_().deleteRow(row._row);
  return { ok: true, id: id };
}
