/**
 * @fileoverview Gatilho onEdit instalavel — modelo por FORMULA.
 *
 * O preenchimento de DISCIPLINE/FOLDER/ROOM/LOCATION/UPC/PDF nas abas de obra e por
 * FORMULA (XLOOKUP na DATA BASE, chave ITEM; PDF espelha o smart chip canonico). O script
 * NAO escreve mais essas colunas — so age em dois momentos:
 *
 *   1. REGISTRO DE ITEM NOVO (aba de obra): ao colar o arquivo na coluna PDF de uma linha
 *      cujo ITEM ainda nao existe na DATA BASE, o script cria a linha na base (com o arquivo
 *      organizado + chip), e restaura as FORMULAS na linha de obra. Tambem dispara ao
 *      completar ITEM/DISCIPLINE/FOLDER/ROOM de uma linha que ja tem o link colado.
 *      Toda linha que tinha um link e nao foi registrada DIZ o motivo: toast + nota na
 *      celula PDF (STATUS consolidado, classificacao faltando, link de pasta, nao e PDF...).
 *   2. SOBERANIA DA DATA BASE: editar classificacao/PDF na DATA BASE move/reorganiza o
 *      arquivo canonico. As linhas de obra se atualizam sozinhas (sao formulas).
 *
 * Instalavel (nao onEdit simples) porque mover/criar arquivo no Drive exige autorizacao completa.
 */

// ============================================================================
// ATIVACAO — UMA vez por PLANILHA, vale para todos os usuarios
//
// O gatilho instalavel dispara na edicao de QUALQUER pessoa e roda com a conta de quem o
// criou. Entao basta 1 pessoa ativar; se cada usuario ativasse o seu, cada edicao rodaria
// N vezes. O que o Apps Script NAO permite: criar o gatilho sozinho ao abrir a planilha
// (onOpen simples nao tem autorizacao para ScriptApp.newTrigger) nem enxergar o gatilho
// de outra conta (getProjectTriggers so lista os proprios). Por isso o estado fica numa
// DocumentProperty, que todos leem — e o menu mostra se a planilha ja esta ativa.
// ============================================================================

var _SUB_TRG_STATE_KEY = 'SUBMITTAL_TRIGGER_STATE_V1';

/** Estado da ativacao desta planilha ({ssId, at, lastRun}) ou null. */
function _sub_trg_readState() {
  try {
    var raw = PropertiesService.getDocumentProperties().getProperty(_SUB_TRG_STATE_KEY);
    if (!raw) return null;
    var st = JSON.parse(raw);
    // Copia da planilha carrega a property mas NAO o gatilho: o ID diferente denuncia.
    if (st.ssId !== SpreadsheetApp.getActiveSpreadsheet().getId()) return null;
    return st;
  } catch (e) {
    return null;
  }
}

function _sub_trg_writeState(st) {
  st.ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  PropertiesService.getDocumentProperties().setProperty(_SUB_TRG_STATE_KEY, JSON.stringify(st));
}

function _sub_trg_ownTriggerCount() {
  return ScriptApp.getProjectTriggers().filter(function(t) {
    return t.getHandlerFunction() === '_sub_trg_onEditInstalled';
  }).length;
}

function _sub_trg_fmtDate(iso) {
  if (!iso) return 'nunca';
  try {
    return Utilities.formatDate(new Date(iso), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'MM/dd/yyyy HH:mm');
  } catch (e) { return String(iso); }
}

function _sub_trg_activate() {
  var ui = SpreadsheetApp.getUi();
  var state = _sub_trg_readState();
  var mine = _sub_trg_ownTriggerCount();

  // Ja ativa por OUTRA conta: um segundo gatilho faria cada edicao rodar duas vezes.
  if (state && mine === 0) {
    var resp = ui.alert('Automação já ativa nesta planilha',
      'Outra conta ativou em ' + _sub_trg_fmtDate(state.at) + ' (última execução: ' + _sub_trg_fmtDate(state.lastRun) + ').\n' +
      'Ela já vale para todos os usuários — você NÃO precisa ativar.\n\n' +
      'Ativar de novo cria um segundo gatilho e cada edição passa a rodar duas vezes. ' +
      'Só continue se a automação parou de funcionar (ex.: a conta que ativou saiu da empresa).\n\nAtivar mesmo assim?',
      ui.ButtonSet.YES_NO);
    if (resp !== ui.Button.YES) return;
  }

  // Sem registro nenhum: pode ser planilha nova OU planilha ativada antes desta versao
  // (o gatilho antigo existe, mas o registro so e gravado na primeira edicao).
  if (!state && mine === 0) {
    var resp2 = ui.alert('Ativar a automação nesta planilha?',
      'Não há registro de ativação aqui.\n\n' +
      'Se alguém JÁ tinha ativado nesta planilha antes, não ative de novo: edite qualquer célula, ' +
      'aguarde alguns segundos e reabra a planilha — o menu passa a mostrar "✅ Automação ativa".\n\n' +
      'Se é a primeira vez, pode ativar.\n\nAtivar agora?',
      ui.ButtonSet.YES_NO);
    if (resp2 !== ui.Button.YES) return;
  }

  _sub_trg_deactivate();
  ScriptApp.newTrigger('_sub_trg_onEditInstalled')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  _sub_trg_writeState({ at: new Date().toISOString(), lastRun: null });
  ui.alert('Automação ativada para ESTA PLANILHA',
    'Vale para todos os usuários — ninguém mais precisa ativar.\n\n' +
    'Ela roda com a SUA conta: os arquivos são copiados/movidos no Drive em seu nome, ' +
    'então a sua conta precisa enxergar os PDFs que as pessoas colarem.',
    ui.ButtonSet.OK);
}

function _sub_trg_deactivate() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === '_sub_trg_onEditInstalled') ScriptApp.deleteTrigger(t);
  });
}

/**
 * Marca que o gatilho rodou (no maximo 1 gravacao a cada 12 h). Serve para o menu e o
 * diagnostico mostrarem que a planilha esta ativa — inclusive nas planilhas ativadas
 * ANTES desta versao, que nao tinham o estado gravado.
 */
function _sub_trg_heartbeat() {
  try {
    var st = _sub_trg_readState();
    var now = Date.now();
    if (st && st.lastRun && (now - new Date(st.lastRun).getTime()) < 12 * 3600 * 1000) return;
    st = st || { at: null };
    st.lastRun = new Date(now).toISOString();
    _sub_trg_writeState(st);
  } catch (e) { /* marcador e so informativo */ }
}

/** Handler instalado — nunca usar getUi().alert()/prompt() aqui (sem contexto de UI). */
function _sub_trg_onEditInstalled(e) {
  _sub_trg_heartbeat();
  if (_mod_on('SUBMITTAL')) { // chave em Modules.gs: desligado, a automacao para (o gatilho fica)
    try {
      _sub_trg_handleEdit(e);
    } catch (err) {
      SpreadsheetApp.getActiveSpreadsheet().toast('Erro na automação do Submittal: ' + err.message, '⚠️ Submittal', 10);
      console.error('[Submittal onEdit] ' + err.message + '\n' + (err.stack || ''));
    }
  }
  // Cores das linhas (ColorConfig): pinta pela coluna de grupo nas abas configuradas com
  // "colorir automaticamente". Se a planilha ja tem o gatilho proprio das cores
  // (_cc_syncTrigger), ele cuida — rodar aqui tambem pintaria duas vezes.
  try {
    if (_mod_on('CORES') && !_cc_hasOwnTrigger()) onEditColorTrigger(e);
  } catch (errColor) {
    console.error('[Submittal cores] ' + errColor.message);
  }
}

function _sub_trg_handleEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  var colMap = _sub_getColumnMap(sheet);

  // nao mexe no cabecalho nem no que esta ACIMA dele (FIXTURES/ TYPE: tabela de unidades nas linhas 1-14)
  var startRow = Math.max(e.range.getRow(), _sub_dataStartRow(colMap));
  var endRow = e.range.getRow() + e.range.getNumRows() - 1;
  if (endRow < startRow) return;

  var startCol = e.range.getColumn();
  var endCol = startCol + e.range.getNumColumns() - 1;
  var inRange = function(col) { return !!col && col >= startCol && col <= endCol; };
  var touchesCls = inRange(colMap['DISCIPLINE']) || inRange(colMap['FOLDER']) ||
                   inRange(colMap['ROOM']) || inRange(colMap['LOCATION']);

  // ── DATA BASE SUBMITTAL: aba soberana ──
  // Editar classificacao/localizacao ou o PDF reorganiza o arquivo canonico. As obras,
  // sendo formulas, refletem sozinhas — nao ha propagacao a fazer.
  var isCatalog = sheet.getName() === SUBMITTAL_CFG.CATALOG_SHEET_NAME;

  // ── Imagem colada na coluna IMAGE (base ou obra) → repositorio de imagens + base ──
  var imgResults = [];
  if (inRange(colMap[SUBMITTAL_IMG.COLUMN]) && colMap['ITEM']) {
    imgResults = _sub_img_processPastedRows(sheet, colMap, startRow, endRow, isCatalog);
  }

  if (isCatalog) {
    if (!touchesCls && !inRange(colMap['PDF'])) { _sub_trg_report(imgResults, sheet.getName()); return; }
    _sub_trg_report(imgResults.concat(_sub_trg_processCatalogRows(sheet, colMap, startRow, endRow)), sheet.getName());
    return;
  }

  // ── Abas de obra ──
  // REGISTRO de item novo. Dispara ao colar o arquivo na coluna PDF e tambem ao completar
  // ITEM/DISCIPLINE/FOLDER/ROOM de uma linha que ja tem o link colado esperando — antes,
  // quem colava o link primeiro ficava com ele parado na celula para sempre.
  if (!colMap['PDF'] || !colMap['ITEM'] ||
      (!inRange(colMap['PDF']) && !inRange(colMap['ITEM']) && !touchesCls)) {
    _sub_trg_report(imgResults, sheet.getName());
    return;
  }

  _sub_trg_report(imgResults.concat(_sub_trg_processObraRows(sheet, colMap, startRow, endRow,
    inRange(colMap['ITEM']), inRange(colMap[SUBMITTAL_IMG.COLUMN]))), sheet.getName());
}

// ============================================================================
// RESULTADO POR LINHA — a automacao DIZ o que fez
// status: 'skip' (nada a fazer, silencioso) | 'ok' | 'exists' | 'blocked' | 'error'
// Uma linha que falha nao segura as outras; o motivo vai pro toast e fica numa NOTA
// na celula PDF (o toast some em segundos e o gatilho roda ate com outra pessoa editando).
// ============================================================================

var _SUB_NOTE_PREFIX = '⚠️ Submittal';

function _sub_trg_result(status, message, extra) {
  var r = { status: status, message: message || '' };
  if (extra) Object.keys(extra).forEach(function(k) { r[k] = extra[k]; });
  return r;
}

/** Roda fn numa linha convertendo excecao em resultado 'error' e marcando a celula PDF. */
function _sub_trg_safeRun(sheet, colMap, row, fn) {
  var r;
  try {
    r = fn();
  } catch (err) {
    r = _sub_trg_result('error', err.message, { mark: true });
    console.error('[Submittal] ' + sheet.getName() + ' linha ' + row + ': ' + err.message + '\n' + (err.stack || ''));
  }
  r.row = row;
  _sub_trg_markCell(sheet, colMap, row, r);
  return r;
}

/** Nota na celula PDF: grava o motivo do problema; limpa a nota antiga quando da certo. */
function _sub_trg_markCell(sheet, colMap, row, r) {
  var noteCol = colMap[r.noteKey || 'PDF']; // problema da imagem anota na celula IMAGE
  if (!noteCol || r.status === 'skip') return;
  try {
    var cell = sheet.getRange(row, noteCol);
    if ((r.status === 'error' || r.status === 'blocked') && r.mark) {
      var when = Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'MM/dd HH:mm');
      cell.setNote(_SUB_NOTE_PREFIX + ' (' + when + '): ' + r.message);
    } else if (String(cell.getNote() || '').indexOf(_SUB_NOTE_PREFIX) === 0) {
      cell.clearNote();
    }
  } catch (e) { /* nota e so aviso — nunca derruba o registro */ }
}

// O toast do Sheets corta o texto (~120 caracteres) e some em segundos. A mensagem
// INTEIRA fica guardada (cache da planilha, 6 h) e o menu "📋 Últimas mensagens" mostra.
var _SUB_LOG_KEY = 'SUB_TRG_LOG';
var _SUB_LOG_MAX = 25;
var _SUB_TOAST_MAX = 115;

function _sub_trg_logResults(sheetName, results) {
  try {
    var cache = CacheService.getDocumentCache();
    var log = JSON.parse(cache.get(_SUB_LOG_KEY) || '[]');
    var when = Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'MM/dd HH:mm');
    results.forEach(function(r) {
      log.unshift({ at: when, status: r.status, where: sheetName + (r.row ? ' linha ' + r.row : ''), msg: r.message });
    });
    cache.put(_SUB_LOG_KEY, JSON.stringify(log.slice(0, _SUB_LOG_MAX)), 21600);
  } catch (e) { /* log e so conveniencia */ }
}

/** Menu: as ultimas mensagens da automacao, por inteiro. */
function _sub_showLog() {
  var ui = SpreadsheetApp.getUi();
  var log = [];
  try { log = JSON.parse(CacheService.getDocumentCache().get(_SUB_LOG_KEY) || '[]'); } catch (e) { log = []; }
  if (!log.length) { ui.alert('Últimas mensagens', 'Nenhuma mensagem da automação nas últimas 6 horas.', ui.ButtonSet.OK); return; }
  var icon = { ok: '✅', exists: 'ℹ️', info: 'ℹ️', blocked: '⚠️', error: '❌' };
  ui.alert('Últimas mensagens da automação', log.map(function(l) {
    return (icon[l.status] || '•') + ' ' + l.at + ' — ' + l.where + '\n' + l.msg;
  }).join('\n\n'), ui.ButtonSet.OK);
}

function _sub_trg_cut(msg) {
  msg = String(msg || '');
  return msg.length > _SUB_TOAST_MAX ? msg.substring(0, _SUB_TOAST_MAX - 1) + '…' : msg;
}

/** Um toast resumindo as linhas que fizeram ou tentaram fazer algo. */
function _sub_trg_report(results, sheetName) {
  var shown = results.filter(function(r) { return r.status !== 'skip'; });
  if (!shown.length) return;
  // Item ganhou imagem/PDF: as outras linhas com o mesmo ITEM passam a puxar da base
  var aligned = _sub_alignFromResults(shown);
  if (aligned) shown.push(aligned);
  _sub_trg_logResults(sheetName || '', shown);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var more = ' (📦 Submittal → 📋 Últimas mensagens)';
  var bad = shown.filter(function(r) { return r.status === 'error' || r.status === 'blocked'; });
  var info = shown.filter(function(r) { return r.status === 'info'; });

  if (shown.length === 1) {
    var m = shown[0].message;
    ss.toast(m.length > _SUB_TOAST_MAX ? _sub_trg_cut(m.substring(0, _SUB_TOAST_MAX - more.length)) + more : m,
      bad.length ? '⚠️ Submittal' : '📦 Submittal', bad.length || info.length ? 12 : 6);
    return;
  }
  var ok = shown.length - bad.length - info.length;
  var parts = [];
  if (ok) parts.push(ok + ' linha(s) ok');
  if (info.length) {
    parts.push(info.length + ' fora da DATA BASE (cole o PDF ou a imagem para registrar): ' +
      info.slice(0, 3).map(function(r) { return 'linha ' + r.row; }).join(', ') + (info.length > 3 ? '…' : ''));
  }
  if (bad.length) {
    parts.push(bad.length + ' com problema: ' +
      bad.slice(0, 3).map(function(r) { return 'linha ' + r.row; }).join(', ') + (bad.length > 3 ? '…' : ''));
  }
  ss.toast(parts.join(' · ') + more, bad.length ? '⚠️ Submittal' : '📦 Submittal', bad.length ? 15 : 8);
}

/**
 * Processa uma faixa de linhas de uma aba de obra. Le as formulas e os links da coluna
 * PDF UMA vez para a faixa inteira (antes era 1 chamada da Sheets API por linha).
 * Linha cuja celula PDF ainda e a formula de espelho nao tem nada colado: e pulada sem
 * tocar na API — e o caso comum de quem so esta digitando ITENS.
 */
function _sub_trg_processObraRows(sheet, colMap, startRow, endRow, itemEdited, imageHandled) {
  var n = endRow - startRow + 1;
  var lastCol = sheet.getLastColumn();
  var block = sheet.getRange(startRow, 1, n, lastCol);
  var values = block.getValues();
  var forms = block.getFormulas();
  var pdfIdx = colMap['PDF'] - 1;
  var pending = forms.some(function(f, i) { return !f[pdfIdx] && values[i][pdfIdx] !== ''; });
  var results = [];
  var links = pending ? _sub_getLinksMap(sheet.getName(), startRow, endRow, colMap['PDF']) : {};

  // Indice da base e letras das colunas: lidos UMA vez, so se alguma linha tiver ITEM
  var catIndex = null, dbCols = null;
  var catalog = function() {
    if (!catIndex) {
      try { catIndex = _sub_catalog_readIndex().index; } catch (e) { catIndex = {}; }
      dbCols = _sub_dbCols();
    }
    return catIndex;
  };

  for (var row = startRow; row <= endRow; row++) {
    var i = row - startRow;
    var ref = (!forms[i][pdfIdx] && links[row] && links[row].url) ? links[row] : null;

    // Link colado na coluna PDF -> registro (item novo) ou formula da base (item existente)
    if (ref) {
      results.push(_sub_trg_safeRun(sheet, colMap, row, _sub_trg_bindRegister(sheet, colMap, row, ref.url)));
      continue;
    }

    // Imagem colada esperando (faltava classificacao/UPC, ou colada antes desta versao):
    // completar a linha ou "Processar linhas selecionadas" leva a imagem — independente do PDF.
    // imageHandled: a edicao ja passou pela coluna IMAGE neste gatilho (nao repetir).
    var imgIdx = colMap[SUBMITTAL_IMG.COLUMN] ? colMap[SUBMITTAL_IMG.COLUMN] - 1 : -1;
    if (!imageHandled && imgIdx >= 0 && !forms[i][imgIdx] && _sub_img_isCellImage(values[i][imgIdx])) {
      results.push(_sub_trg_safeRun(sheet, colMap, row, _sub_img_bindPasted(sheet, colMap, row, values[i][imgIdx], false)));
      continue;
    }

    // Sem link: ITEM que ja esta na base recebe as formulas nas colunas VAZIAS.
    // Antes nada acontecia — quem digitava o ITEM ficava sem PDF, FOLDER, UPC...
    var item = String(values[i][colMap['ITEM'] - 1] || '').trim();
    if (!item) { results.push({ status: 'skip', row: row, message: 'linha sem ITEM.' }); continue; }
    var entry = catalog()[_sub_normalizeItemKey(item)];
    if (!entry) {
      results.push(itemEdited
        ? { status: 'info', row: row, message: '"' + item + '" não está na DATA BASE — cole o PDF ou a imagem para registrar.' }
        : { status: 'skip', row: row, message: 'item fora da base, sem PDF.' });
      continue;
    }
    if (_sub_trg_lockReason(sheet, colMap, row)) { results.push({ status: 'skip', row: row, message: 'linha travada.' }); continue; }

    var fm = _sub_buildLookupFormulas(SharedUtils_numberToColumnLetter(colMap['ITEM']) + row, dbCols);
    var cells = {};
    _SUB_LOOKUP_KEYS.forEach(function(k) {
      if (colMap[k]) cells[k] = { value: values[i][colMap[k] - 1], formula: forms[i][colMap[k] - 1] };
    });
    var plan = _sub_lookupFillPlan(cells, fm);
    if (!plan.length) { results.push({ status: 'skip', row: row, message: 'nada vazio para preencher.' }); continue; }
    plan.forEach(function(k) { sheet.getRange(row, colMap[k]).setFormula(fm[k]); });
    results.push({ status: 'ok', row: row, message: '"' + item + '": ' + plan.join(', ') + ' puxados da DATA BASE.' });
  }
  return results;
}

function _sub_trg_bindRegister(sheet, colMap, row, url) {
  return function() { return _sub_trg_runRegisterNewItem(sheet, colMap, row, url); };
}

function _sub_trg_processCatalogRows(sheet, colMap, startRow, endRow) {
  var results = [];
  for (var row = startRow; row <= endRow; row++) {
    results.push(_sub_trg_safeRun(sheet, colMap, row, _sub_trg_bindCatalog(sheet, colMap, row)));
  }
  return results;
}

function _sub_trg_bindCatalog(sheet, colMap, row) {
  return function() { return _sub_trg_runCatalogEdit(sheet, colMap, row); };
}

/** Motivo da trava da linha (STATUS consolidado ou HOLD), ou '' se a linha esta livre. */
function _sub_trg_lockReason(sheet, colMap, row) {
  if (colMap['STATUS']) {
    var st = sheet.getRange(row, colMap['STATUS']).getValue();
    if (_sub_isFrozenStatus(st)) {
      return 'linha congelada pelo STATUS "' + String(st).trim() + '" — a automação só registra com STATUS vazio ou ' +
        SUBMITTAL_CFG.STATUS_FILTER + '.';
    }
  }
  if (colMap['HOLD'] && _sub_isHeldValue(sheet.getRange(row, colMap['HOLD']).getValue())) {
    return 'linha em HOLD — desmarque o HOLD para registrar.';
  }
  return '';
}

/** Linha congelada por STATUS (consolidado) ou HOLD (trava manual) — automacao nao mexe. */
function _sub_trg_isRowLocked(sheet, colMap, row) {
  return !!_sub_trg_lockReason(sheet, colMap, row);
}

/**
 * Registro de item novo numa aba de obra. refUrl = link/arquivo que esta na celula PDF.
 * - Se o ITEM ja existe na DATA BASE: so restaura a formula do PDF (a base e a fonte).
 * - Se o ITEM e novo: le o metadado literal (D/F/R/L), organiza o arquivo, cria a linha
 *   na DATA BASE (com chip), e restaura TODAS as formulas na linha de obra.
 * Devolve um resultado (_sub_trg_result); erro de Drive sobe como excecao.
 */
function _sub_trg_runRegisterNewItem(sheet, colMap, row, refUrl) {
  var itemName = String(sheet.getRange(row, colMap['ITEM']).getValue() || '').trim();
  if (!itemName) {
    return _sub_trg_result('blocked', 'linha ' + row + ' sem ITEM — preencha o ITEM para registrar o arquivo colado.', { mark: true });
  }

  var locked = _sub_trg_lockReason(sheet, colMap, row);
  if (locked) return _sub_trg_result('blocked', '"' + itemName + '": ' + locked, { mark: true });

  var itemCell = SharedUtils_numberToColumnLetter(colMap['ITEM']) + row;

  // Le a classificacao literal (usada so se o item for novo). Erro de formula (#N/A do
  // XLOOKUP de um item que ainda nao esta na base) conta como vazio.
  var read = function(key) {
    return colMap[key] ? _sub_cleanClassValue(sheet.getRange(row, colMap[key]).getDisplayValue()) : '';
  };
  // Aba sem coluna DISCIPLINE (FIXTURES/ TYPE): vale a disciplina padrao do projeto
  var discipline = colMap['DISCIPLINE'] ? read('DISCIPLINE') : SUBMITTAL_CFG.DEFAULT_DISCIPLINE;
  var folder     = read('FOLDER');
  var room       = read('ROOM');
  var location   = read('LOCATION');

  // LOCK cobre lookup + organizar + gravar: garante que o MESMO item novo nunca seja
  // registrado 2x em execucoes concorrentes (era a causa da linha e do arquivo "(1)"
  // duplicados). O flush dentro confirma a escrita antes de liberar.
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    // Item ja existe na base -> a base manda; so restaura a formula do PDF na obra.
    var existing = _sub_catalog_lookup(itemName);
    if (existing) {
      // ...EXCETO se a base ainda nao tem arquivo para esse item (linha legada/manual, so
      // com o texto "<ITEM>.pdf"): ai o link colado e justamente o arquivo que faltava.
      // Antes ele era descartado calado e o item seguia sem PDF na base.
      var catSheet = _sub_catalog_getSheet();
      var catMap = _sub_getColumnMap(catSheet);
      var catLinks = _sub_getLinksMap(catSheet.getName(), existing.row, existing.row, catMap['PDF']);
      var baseHasFile = !!(catLinks[existing.row] && catLinks[existing.row].url);
      if (!baseHasFile && !existing.held) {
        var bd = _sub_cleanClassValue(existing.discipline);
        var bf = _sub_cleanClassValue(existing.folder);
        var br = _sub_cleanClassValue(existing.room);
        if (!bd || !bf || !br) {
          return _sub_trg_result('blocked', '"' + itemName + '" está na DATA BASE sem arquivo e sem DISCIPLINE/FOLDER/ROOM — ' +
            'complete a classificação lá e cole o arquivo de novo.', { mark: true });
        }
        var attached = _sub_org_placeRefInTarget(refUrl, itemName, bd, bf, br);
        _sub_writeFileChip(catSheet, existing.row, catMap['PDF'], attached.getUrl());
        SpreadsheetApp.flush();
        _sub_restoreOneFormula(sheet, colMap, row, 'PDF', itemCell);
        return _sub_trg_result('ok', '"' + itemName + '" já estava na DATA BASE sem arquivo — arquivo anexado → ' +
          [bd, bf, br].join(' / ') + ' / ' + attached.getName(), { syncItem: itemName });
      }
      _sub_restoreOneFormula(sheet, colMap, row, 'PDF', itemCell);
      return _sub_trg_result('exists', '"' + itemName + '" já está na DATA BASE — vale o arquivo de lá; o link colado ' +
        'foi descartado. Para trocar o arquivo, cole na linha do item na DATA BASE.', { syncItem: itemName });
    }

    // Item novo: precisa da classificacao literal preenchida pra organizar o arquivo.
    var missing = [];
    if (!discipline) missing.push('DISCIPLINE');
    if (!folder) missing.push('FOLDER');
    if (!room) missing.push('ROOM');
    if (missing.length) {
      return _sub_trg_result('blocked', 'item novo "' + itemName + '": falta ' + missing.join(', ') +
        '. Digite o valor (por cima da fórmula) e o arquivo é registrado sozinho.', { mark: true });
    }

    // Organiza o arquivo no repositorio (dentro da raiz -> move; fora -> copia).
    var file = _sub_org_placeRefInTarget(refUrl, itemName, discipline, folder, room);

    // Cria a linha na DATA BASE com o chip do arquivo canonico (sem re-locar — ja seguramos).
    _sub_catalog_writeEntry({
      discipline: discipline, folder: folder, room: room, location: location,
      item: itemName, fileUrl: file.getUrl()
    });
    SpreadsheetApp.flush(); // confirma antes de liberar -> proxima execucao ve o item

    // Imagem do produto: a colada na obra (antes do PDF) vale primeiro; sem ela, a do
    // repositorio ("<UPC>.jpg/png"), se houver.
    var img;
    try { img = _sub_img_takeObraPaste(sheet, colMap, row, itemName); } catch (eTake) { img = { status: 'failed', message: eTake.message }; }
    var imgNote = '';
    if (img.status === 'moved') imgNote = ' + imagem colada';
    else if (img.status === 'none') {
      try { imgNote = _sub_img_fillCatalogItem(itemName) ? ' + imagem' : ''; } catch (eImg) { imgNote = ''; }
    }

    // Restaura as formulas na linha de obra — deixa de ser metadado literal, passa a puxar da base.
    // Imagem colada que NAO chegou na base fica na celula (a formula puxaria vazio).
    var keep = img.status === 'failed' ? [SUBMITTAL_IMG.COLUMN] : [];
    _sub_restoreLookupFormulas(sheet, colMap, row, itemCell, keep);
    if (img.status === 'failed') {
      imgNote = ' — a imagem colada NÃO foi para a DATA BASE: ' + img.message + ' Ela continua na célula.';
      try { sheet.getRange(row, colMap[SUBMITTAL_IMG.COLUMN]).setNote(_SUB_NOTE_PREFIX + ': ' + img.message); } catch (eNote) { /* so aviso */ }
    }
    return _sub_trg_result('ok', '"' + itemName + '" registrado na DATA BASE → ' +
      [discipline, folder, room].join(' / ') + ' / ' + file.getName() + imgNote, { syncItem: itemName });
  } finally {
    lock.releaseLock();
  }
}

/** Letras das colunas da DATA BASE pelo cabecalho real (null se a base nao abrir). */
function _sub_dbCols() {
  try {
    return _sub_dbColsFromMap(_sub_getColumnMap(_sub_catalog_getSheet()), SharedUtils_numberToColumnLetter);
  } catch (e) {
    return null; // cai no layout historico A..G
  }
}

/** Restaura as formulas de lookup (D/F/R/L/UPC/PDF/IMAGE) na linha de obra, menos as de skipKeys. */
function _sub_restoreLookupFormulas(sheet, colMap, row, itemCell, skipKeys) {
  var f = _sub_buildLookupFormulas(itemCell, _sub_dbCols());
  Object.keys(f).forEach(function(key) {
    if ((skipKeys || []).indexOf(key) >= 0) return;
    if (colMap[key]) sheet.getRange(row, colMap[key]).setFormula(f[key]);
  });
}

/** Restaura a formula de uma unica coluna (ex: so o PDF). */
function _sub_restoreOneFormula(sheet, colMap, row, key, itemCell) {
  if (!colMap[key]) return;
  var f = _sub_buildLookupFormulas(itemCell, _sub_dbCols());
  if (f[key]) sheet.getRange(row, colMap[key]).setFormula(f[key]);
}

/**
 * Soberania da DATA BASE: editar classificacao/PDF numa linha do catalogo reorganiza o
 * arquivo canonico (dentro da raiz -> move; fora -> copia) e refresca o chip. As linhas
 * de obra sao formulas — refletem sozinhas, sem propagacao.
 * Devolve um resultado (_sub_trg_result); erro de Drive sobe como excecao.
 */
function _sub_trg_runCatalogEdit(sheet, colMap, row) {
  var itemName = colMap['ITEM'] ? String(sheet.getRange(row, colMap['ITEM']).getValue() || '').trim() : '';
  if (!itemName) return _sub_trg_result('skip', 'linha sem ITEM.');

  if (colMap['HOLD'] && _sub_isHeldValue(sheet.getRange(row, colMap['HOLD']).getValue())) {
    return _sub_trg_result('blocked', '"' + itemName + '" está em HOLD na DATA BASE — desmarque o HOLD pra reorganizar.');
  }

  var read = function(key) {
    return colMap[key] ? _sub_cleanClassValue(sheet.getRange(row, colMap[key]).getDisplayValue()) : '';
  };
  var discipline = read('DISCIPLINE');
  var folder     = read('FOLDER');
  var room       = read('ROOM');
  if (!colMap['PDF']) return _sub_trg_result('skip', 'DATA BASE sem coluna PDF.');

  var lm = _sub_getLinksMap(sheet.getName(), row, row, colMap['PDF']);
  var refUrl = (lm[row] && lm[row].url) ? lm[row].url : null;

  if (!discipline || !folder || !room) {
    // classificacao incompleta: so avisa se ja ha um arquivo esperando para ser organizado
    if (!refUrl) return _sub_trg_result('skip', 'classificação incompleta.');
    return _sub_trg_result('blocked', '"' + itemName + '": preencha DISCIPLINE/FOLDER/ROOM para organizar o arquivo.', { mark: true });
  }
  if (!refUrl) {
    return _sub_trg_result('blocked', '"' + itemName + '": sem arquivo na coluna PDF da DATA BASE — cole o arquivo ' +
      'pra habilitar a reorganização automática.');
  }

  var file = _sub_org_placeRefInTarget(refUrl, itemName, discipline, folder, room);
  _sub_writeFileChip(sheet, row, colMap['PDF'], file.getUrl()); // refresca o chip canonico
  return _sub_trg_result('ok', '"' + itemName + '" organizado → ' + [discipline, folder, room].join(' / ') + ' / ' + file.getName());
}
