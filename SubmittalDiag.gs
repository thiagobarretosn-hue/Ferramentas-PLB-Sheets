/**
 * @fileoverview Ferramentas de menu para quando a automacao "nao fez nada":
 *   - Processar linhas selecionadas: roda o mesmo registro do gatilho, na mao, e mostra o
 *     resultado de CADA linha (inclusive as puladas e o motivo).
 *   - Diagnostico: diz se a automacao esta ativa para a conta, se a raiz e a DATA BASE
 *     estao acessiveis e o que o Drive responde sobre o link da celula selecionada.
 * Chamadas pelo menu (tem contexto de UI) — podem usar alert.
 */

var _SUB_STATUS_ICON = { ok: '✅', exists: 'ℹ️', info: 'ℹ️', blocked: '⚠️', error: '❌', skip: '·' };

/** Roda o registro/organizacao nas linhas da selecao atual e mostra o resultado linha a linha. */
function _sub_processSelection() {
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) { ui.alert('Selecione as linhas a processar.'); return; }

  var colMap = _sub_getColumnMap(sheet);
  if (!colMap['PDF'] || !colMap['ITEM']) {
    ui.alert('Esta aba não tem as colunas ITEM e PDF no cabeçalho (procurado na aba inteira: uma linha com uma célula ITEM) — a automação não age aqui.');
    return;
  }

  var startRow = Math.max(range.getRow(), _sub_dataStartRow(colMap));
  var endRow = Math.min(range.getRow() + range.getNumRows() - 1, sheet.getLastRow());
  if (endRow < startRow) { ui.alert('Selecione linhas de dados (abaixo do cabeçalho).'); return; }
  if (endRow - startRow + 1 > 200) { ui.alert('Selecione no máximo 200 linhas por vez.'); return; }

  var isCatalog = sheet.getName() === SUBMITTAL_CFG.CATALOG_SHEET_NAME;
  var results;
  try {
    results = isCatalog
      ? _sub_trg_processCatalogRows(sheet, colMap, startRow, endRow)
      : _sub_trg_processObraRows(sheet, colMap, startRow, endRow, true);
  } catch (err) {
    ui.alert('Erro ao processar', err.message, ui.ButtonSet.OK);
    return;
  }

  var aligned = _sub_alignFromResults(results);
  var lines = results.map(function(r) {
    return (_SUB_STATUS_ICON[r.status] || '?') + ' linha ' + r.row + ' — ' + r.message;
  });
  if (aligned) lines.push('✅ ' + aligned.message);
  var body = lines.slice(0, 40).join('\n');
  if (lines.length > 40) body += '\n... (+' + (lines.length - 40) + ')';
  ui.alert((isCatalog ? 'DATA BASE' : 'Registro de item') + ' — linhas ' + startRow + ' a ' + endRow, body, ui.ButtonSet.OK);
}

/** Diagnostico da automacao e do link da celula selecionada. Somente leitura. */
function _sub_diagnose() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var out = [];
  var line = function(ok, text) { out.push((ok === null ? '·' : ok ? '✅' : '❌') + ' ' + text); };

  // ── Ativacao (uma vez por planilha, vale para todos) ──
  // Sem Session.getEffectiveUser(): pediria um escopo novo e o gatilho ja instalado
  // pararia ate alguem reautorizar.
  var state = _sub_trg_readState();
  var mine = _sub_trg_ownTriggerCount();
  if (state) {
    line(true, 'Automação ativa nesta planilha — ativada em ' + _sub_trg_fmtDate(state.at) +
      ', última execução em ' + _sub_trg_fmtDate(state.lastRun) + (mine > 0 ? ' (gatilho da SUA conta)' : ' (gatilho de outra conta)'));
  } else if (mine > 0) {
    line(true, 'Sua conta tem o gatilho instalado; o registro da planilha é gravado na próxima edição.');
  } else {
    line(false, 'Sem registro de ativação nesta planilha — se ninguém ativou, colar o link não faz nada. ' +
      'Use "Ativar automação" (basta 1 pessoa).');
  }
  if (mine > 1) line(false, mine + ' gatilhos desta conta — cada edição roda ' + mine + ' vezes. Reative para ficar com 1.');

  // ── Raiz do repositorio ──
  try {
    var root = DriveApp.getFolderById(SUBMITTAL_CFG.PRECON_ROOT_FOLDER_ID);
    line(true, 'Raiz do repositório acessível: "' + root.getName() + '"');
  } catch (e1) {
    line(false, 'Raiz do repositório inacessível para esta conta: ' + e1.message);
  }

  // ── DATA BASE ──
  var cat = ss.getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME);
  if (!cat) {
    line(false, 'Aba "' + SUBMITTAL_CFG.CATALOG_SHEET_NAME + '" não existe.');
  } else {
    var cm = _sub_getColumnMap(cat);
    var need = ['DISCIPLINE', 'FOLDER', 'ROOM', 'LOCATION', 'ITEM', 'PDF'].filter(function(k) { return !cm[k]; });
    line(need.length === 0, 'DATA BASE: ' + (need.length ? 'faltam as colunas ' + need.join(', ') : 'colunas ok'));
  }

  // ── Aba ativa ──
  var colMap = _sub_getColumnMap(sheet);
  var missing = ['ITEM', 'PDF', 'FOLDER', 'ROOM'].filter(function(k) { return !colMap[k]; });
  line(missing.length === 0, 'Aba "' + sheet.getName() + '": cabeçalho na linha ' + _sub_headerRow(colMap) + ' — ' +
    (missing.length ? 'sem ' + missing.join(', ') + ' — a automação não age nesta aba.' : 'colunas ok'));
  if (!colMap['DISCIPLINE'] && sheet.getName() !== SUBMITTAL_CFG.CATALOG_SHEET_NAME) {
    line(null, 'sem coluna DISCIPLINE: item novo é registrado como ' + SUBMITTAL_CFG.DEFAULT_DISCIPLINE + '.');
  }

  // ── Celula selecionada ──
  var cell = sheet.getActiveCell();
  var row = cell.getRow();
  if (colMap['PDF'] && row >= _sub_dataStartRow(colMap)) {
    out.push('');
    out.push('Linha ' + row + ' — célula PDF:');
    var pdfCell = sheet.getRange(row, colMap['PDF']);
    if (pdfCell.getFormula()) {
      line(null, 'é fórmula (espelho da DATA BASE) — não há link colado nesta linha.');
    } else {
      var url = null;
      try {
        var lm = _sub_getLinksMap(sheet.getName(), row, row, colMap['PDF']);
        url = lm[row] && lm[row].url;
        line(!!url, url ? 'link lido: ' + url : 'nenhum link/arquivo lido da célula.');
      } catch (e2) {
        line(false, 'Sheets API falhou ao ler a célula: ' + e2.message);
      }
      if (url) _sub_diagnoseUrl(url, line);
    }
    if (colMap['ITEM']) {
      var item = String(sheet.getRange(row, colMap['ITEM']).getValue() || '').trim();
      line(!!item, 'ITEM: ' + (item || '(vazio)'));
      if (item && cat) {
        var found = null;
        try { found = _sub_catalog_lookup(item); } catch (e3) { /* base sem colunas */ }
        line(null, found ? 'ITEM já existe na DATA BASE (linha ' + found.row + ')' : 'ITEM novo (não está na DATA BASE)');
      }
    }
    var reason = _sub_trg_lockReason(sheet, colMap, row);
    if (reason) line(false, reason);
  }

  ui.alert('Diagnóstico do Submittal', out.join('\n'), ui.ButtonSet.OK);
}

/** O que o Drive responde sobre uma URL: arquivo, tipo, se e PDF de verdade e onde esta. */
function _sub_diagnoseUrl(url, line) {
  var id = _sub_extractDriveId(url);
  if (!id) {
    if (_sub_isDriveFolderUrl(url)) line(false, 'é link de PASTA do Drive, não de arquivo.');
    else if (_sub_isDriveUrl(url)) line(false, 'link do Drive sem ID de arquivo reconhecível.');
    else line(null, 'link da internet — será baixado na hora do registro (alguns sites recusam).');
    return;
  }
  try {
    var file = _sub_org_openDriveFile(id);
    var kind = _sub_org_fileKind(file);
    var kindText = {
      pdf: 'PDF', google: 'documento Google (será exportado como PDF)',
      pdfraw: 'PDF pelo conteúdo, mas o Drive informa outro tipo', other: 'NÃO é PDF'
    }[kind];
    line(kind !== 'other', 'arquivo: "' + file.getName() + '" — tipo ' + file.getMimeType() + ' → ' + kindText);
    line(null, _sub_isUnderRoot(file)
      ? 'está DENTRO da raiz do repositório → será movido/renomeado'
      : 'está FORA da raiz do repositório → será copiado (o original fica onde está)');
  } catch (e) {
    line(false, e.message);
  }
}
