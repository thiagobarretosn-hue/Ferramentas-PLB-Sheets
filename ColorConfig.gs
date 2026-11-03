/**
 * @fileoverview Cores das linhas por grupo — v2 (22/10/2026, portada do Submittal-GAS)
 *
 * Por que reescrita (a v1 pintava fundo celula a celula):
 *   - cor SORTEADA com luz 95% -> quase tudo branco e tons repetidos;
 *   - valor novo ficava sem cor ate alguem abrir o menu e salvar de novo;
 *   - qualquer formatacao/colagem apagava a cor e ela nao voltava.
 * Agora: FORMATACAO CONDICIONAL, uma regra por combinacao das colunas de grupo (uma ou
 * mais), cores de uma sequencia fixa e contrastante (ColorLogic.gs) gravadas por
 * combinacao. Linha nova ja nasce pintada (a regra cobre ate o fim da aba); valor novo
 * ganha cor e regra no gatilho onEdit; "Aplicar" reconstroi so as regras do script.
 *
 * Gatilho: proprio (onEditColorTrigger, mesmo nome da v1: gatilho ja instalado segue valendo),
 * MENOS na planilha com a automacao do Submittal ativa — la o gatilho do Submittal chama
 * onEditColorTrigger (03/11/2026, Submittal no mesmo repositorio). Marcas das regras: CORES-PLB
 * e CORES-SUBMITTAL (as duas sao do script, ColorLogic).
 *
 * Config por aba em DocumentProperties, chave pelo ID da aba (renomear nao perde):
 *   { startRow, startCol, endCol, groupCols: [n...], colors: {chave: '#hex'}, auto, autoChosen, cleared }
 */

var _CC_PROP = 'SHEET_COLOR_CONFIGS_V2';
var _CC_PROP_V1 = 'SHEET_COLOR_CONFIGS';
var _CC_MAX_GROUP_COLS = 3;
var _CC_TRIGGER_FN = 'onEditColorTrigger';
var _CC_OWN_TRIGGER_PROP = 'CC_OWN_TRIGGER';

// ============================================================================
// CONFIG
// ============================================================================

function _cc_readAll() {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty(_CC_PROP) || '{}'); }
  catch (e) { return {}; }
}

function _cc_writeAll(all) {
  PropertiesService.getDocumentProperties().setProperty(_CC_PROP, JSON.stringify(all));
}

/** Config da aba (ou null). Traz a v1 (por nome) na primeira vez: colunas e linha, nao as cores ruins. */
function _cc_getConfig(sheet) {
  var all = _cc_readAll();
  var cfg = all[String(sheet.getSheetId())];
  if (cfg) {
    // "valor novo ganha cor" e o padrao: so fica desligado se alguem desmarcou na sidebar
    if (!cfg.autoChosen) cfg.auto = true;
    return cfg;
  }
  try {
    var v1 = JSON.parse(PropertiesService.getDocumentProperties().getProperty(_CC_PROP_V1) || '{}')[sheet.getName()];
    if (v1 && v1.groupCol) {
      return { startRow: v1.startRow || 2, startCol: v1.startCol || 1, endCol: v1.endCol || sheet.getLastColumn(),
        groupCols: [v1.groupCol], colors: {}, auto: true, cleared: false, fromV1: true };
    }
  } catch (e) { /* v1 ilegivel: ignora */ }
  return null;
}

function _cc_saveConfig(sheet, cfg) {
  var all = _cc_readAll();
  delete cfg.fromV1;
  all[String(sheet.getSheetId())] = cfg;
  _cc_writeAll(all);
  return all;
}

/** Linha de cabecalho: a de antes da linha inicial salva; senao a 1a com "ITEM" nas 30 primeiras; senao 1. */
function _cc_headerRow(sheet, cfg) {
  if (cfg && cfg.startRow > 1) return cfg.startRow - 1;
  var rows = Math.min(30, Math.max(1, sheet.getLastRow()));
  var cols = Math.max(1, sheet.getLastColumn());
  var vals = sheet.getRange(1, 1, rows, cols).getDisplayValues();
  for (var r = 0; r < vals.length; r++) {
    for (var c = 0; c < vals[r].length; c++) {
      if (String(vals[r][c]).trim().toUpperCase() === 'ITEM') return r + 1;
    }
  }
  return 1;
}

// ============================================================================
// LEITURA DOS GRUPOS
// ============================================================================

/** {chave: quantidade de linhas} das combinacoes presentes da startRow ate o fim dos dados. */
function _cc_countKeys(sheet, cfg) {
  var last = sheet.getLastRow();
  var counts = {};
  if (last < cfg.startRow || !cfg.groupCols.length) return counts;
  var n = last - cfg.startRow + 1;
  var cols = cfg.groupCols.map(function(c) { return sheet.getRange(cfg.startRow, c, n, 1).getDisplayValues(); });
  for (var i = 0; i < n; i++) {
    var key = _cc_keyOf(cols.map(function(col) { return col[i][0]; }));
    if (key) counts[key] = (counts[key] || 0) + 1;
  }
  return counts;
}

function _cc_sortedKeys(counts) {
  return Object.keys(counts).sort(function(a, b) { return a.localeCompare(b, undefined, { numeric: true }); });
}

// ============================================================================
// REGRAS DE FORMATACAO CONDICIONAL
// ============================================================================

function _cc_isManagedRule(rule) {
  try {
    var bc = rule.getBooleanCondition();
    if (!bc || bc.getCriteriaType() !== SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA) return false;
    return _cc_isManagedFormula(bc.getCriteriaValues()[0]);
  } catch (e) { return false; }
}

function _cc_managedRuleCount(sheet) {
  return sheet.getConditionalFormatRules().filter(_cc_isManagedRule).length;
}

/**
 * Reconstroi as regras do script na aba: da cor a combinacao nova, apaga so as regras
 * que o script criou e cria uma por combinacao presente. Regras feitas a mao ficam e
 * continuam com prioridade (vem antes na lista).
 * @returns {{groups: number, added: string[]}}
 */
function _cc_rebuild(sheet, cfg) {
  var keys = _cc_sortedKeys(_cc_countKeys(sheet, cfg));
  var assigned = _cc_assignColors(cfg.colors, keys);
  cfg.colors = assigned.colors;

  var rows = Math.max(1, sheet.getMaxRows() - cfg.startRow + 1);
  var range = sheet.getRange(cfg.startRow, cfg.startCol, rows, cfg.endCol - cfg.startCol + 1);
  var letters = cfg.groupCols.map(function(c) { return SharedUtils_numberToColumnLetter(c); });

  var mine = keys.map(function(k) {
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(_cc_ruleFormula(letters, k, cfg.startRow))
      .setBackground(cfg.colors[k])
      .setRanges([range])
      .build();
  });
  var others = sheet.getConditionalFormatRules().filter(function(r) { return !_cc_isManagedRule(r); });
  sheet.setConditionalFormatRules(others.concat(mine));
  return { groups: keys.length, added: assigned.added };
}

/** Limpa o fundo pintado pela v1 (uma vez por aba) — a regra condicional assume. */
function _cc_clearOldBackgrounds(sheet, cfg) {
  if (cfg.cleared) return false;
  var last = sheet.getLastRow();
  if (last >= cfg.startRow) {
    sheet.getRange(cfg.startRow, cfg.startCol, last - cfg.startRow + 1, cfg.endCol - cfg.startCol + 1).setBackground(null);
  }
  cfg.cleared = true;
  return true;
}

// ============================================================================
// GATILHO onEdit (instalavel, um por planilha)
// ============================================================================

/** Instala o gatilho se alguma aba quer cor automatica; tira se nenhuma quer. */
function _cc_syncTrigger(all) {
  var anyAuto = Object.keys(all).some(function(id) {
    var c = all[id];
    return c && (c.auto !== false || !c.autoChosen); // mesma regra do _cc_getConfig
  });
  var ss = SpreadsheetApp.getActive();
  // Planilha com a automacao do Submittal ativa: o gatilho dela ja pinta (SubmittalTriggers) —
  // gatilho proprio aqui pintaria duas vezes.
  var bySubmittal = false;
  try { bySubmittal = _mod_on('SUBMITTAL') && !!_sub_trg_readState(); } catch (e) { bySubmittal = false; }
  var want = anyAuto && !bySubmittal;
  var mine = ScriptApp.getUserTriggers(ss).filter(function(t) { return t.getHandlerFunction() === _CC_TRIGGER_FN; });
  if (want && !mine.length) {
    ScriptApp.newTrigger(_CC_TRIGGER_FN).forSpreadsheet(ss).onEdit().create();
  } else if (!want) {
    mine.forEach(function(t) { ScriptApp.deleteTrigger(t); });
  }
  var props = PropertiesService.getDocumentProperties();
  if (want) props.setProperty(_CC_OWN_TRIGGER_PROP, '1'); else props.deleteProperty(_CC_OWN_TRIGGER_PROP);
  return anyAuto;
}

/** A planilha tem o gatilho proprio das cores? (o do Submittal entao nao pinta) */
function _cc_hasOwnTrigger() {
  try { return PropertiesService.getDocumentProperties().getProperty(_CC_OWN_TRIGGER_PROP) === '1'; }
  catch (e) { return false; }
}

// ============================================================================
// SIDEBAR
// ============================================================================

function openColorConfig() {
  var html = HtmlService.createTemplateFromFile('ColorConfigSidebar').evaluate()
    .setTitle('🎨 Cores das linhas').setWidth(340);
  SpreadsheetApp.getUi().showSidebar(html);
}

/** Dados da aba ativa para a sidebar. */
function cc_getSidebarData() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var cfg = _cc_getConfig(sheet);
  var saved = !!cfg && !cfg.fromV1;
  var headerRow = _cc_headerRow(sheet, cfg);
  var lastCol = Math.max(1, sheet.getLastColumn());
  var headerVals = sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  var headers = headerVals.map(function(h, i) {
    var L = SharedUtils_numberToColumnLetter(i + 1);
    return { letter: L, label: L + (String(h).trim() ? ' - ' + String(h).trim() : '') };
  });

  if (!cfg) cfg = { startRow: headerRow + 1, startCol: 1, endCol: lastCol, groupCols: [], colors: {}, auto: true, cleared: false };
  return {
    sheetName: sheet.getName(),
    saved: saved,
    fromV1: !!cfg.fromV1,
    startRow: cfg.startRow,
    colRange: SharedUtils_numberToColumnLetter(cfg.startCol) + ':' + SharedUtils_numberToColumnLetter(cfg.endCol),
    groupCols: cfg.groupCols.map(function(c) { return SharedUtils_numberToColumnLetter(c); }),
    auto: cfg.auto !== false,
    headers: headers,
    groups: _cc_previewGroups(sheet, cfg)
  };
}

/** Combinacoes presentes com a cor que tem (ou que vai ganhar) e a contagem. */
function _cc_previewGroups(sheet, cfg) {
  var counts = _cc_countKeys(sheet, cfg);
  var keys = _cc_sortedKeys(counts);
  var colors = _cc_assignColors(cfg.colors, keys).colors;
  return keys.map(function(k) { return { key: k, color: colors[k], count: counts[k], isNew: !cfg.colors[k] }; });
}

/** Sidebar: o usuario trocou colunas/linha — mostra os grupos sem salvar nada. */
function cc_preview(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  return _cc_previewGroups(sheet, _cc_formToConfig(sheet, form));
}

function _cc_formToConfig(sheet, form) {
  var prev = _cc_getConfig(sheet) || {};
  var range = String(form.colRange || '').toUpperCase().split(':');
  var startCol = SharedUtils_columnLetterToIndex(range[0]) || 1;
  var endCol = SharedUtils_columnLetterToIndex(range[1] || range[0]) || sheet.getLastColumn();
  if (endCol < startCol) { var t = startCol; startCol = endCol; endCol = t; }
  var groupCols = (form.groupCols || []).map(function(L) { return SharedUtils_columnLetterToIndex(L); })
    .filter(function(n) { return n > 0; }).slice(0, _CC_MAX_GROUP_COLS);
  // mudou o conjunto de colunas: as chaves antigas nao valem mais
  var sameCols = JSON.stringify(prev.groupCols || []) === JSON.stringify(groupCols);
  var colors = sameCols ? (prev.colors || {}) : {};
  if (form.colors) Object.keys(form.colors).forEach(function(k) { colors[k] = form.colors[k]; });
  return {
    startRow: SharedUtils_validateInteger(form.startRow, 1, 100000),
    startCol: startCol, endCol: endCol, groupCols: groupCols,
    colors: colors, auto: form.auto !== false, autoChosen: form.auto === false,
    cleared: !!prev.cleared
  };
}

/** Sidebar: sortear cores novas para todos os grupos — so mostra; vale ao salvar. */
function cc_shuffle(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var cfg = _cc_formToConfig(sheet, form);
  cfg.colors = _cc_shuffleColors(_cc_sortedKeys(_cc_countKeys(sheet, cfg)), Math.random());
  return _cc_previewGroups(sheet, cfg);
}

/** Sidebar: salvar e aplicar. */
function cc_save(form) {
  try {
    var sheet = SpreadsheetApp.getActiveSheet();
    var cfg = _cc_formToConfig(sheet, form);
    if (!cfg.groupCols.length) return { success: false, message: 'Escolha ao menos uma coluna de grupo.' };
    var cleared = _cc_clearOldBackgrounds(sheet, cfg);
    var r = _cc_rebuild(sheet, cfg);
    var all = _cc_saveConfig(sheet, cfg);
    var auto = '';
    try { _cc_syncTrigger(all); if (cfg.auto) auto = ' Valor novo ganha cor sozinho.'; }
    catch (e) { auto = ' Gatilho automático não instalado: ' + e.message; }
    return { success: true, message: r.groups + ' grupo(s) com cor' + (cleared ? '; fundos antigos limpos.' : '.') + auto,
      groups: _cc_previewGroups(sheet, cfg) };
  } catch (e) {
    return { success: false, message: 'Erro: ' + e.message };
  }
}

/** Sidebar/menu: tirar as cores do script desta aba (regras feitas a mao ficam). */
function cc_remove() {
  var sheet = SpreadsheetApp.getActiveSheet();
  sheet.setConditionalFormatRules(sheet.getConditionalFormatRules().filter(function(r) { return !_cc_isManagedRule(r); }));
  var all = _cc_readAll();
  delete all[String(sheet.getSheetId())];
  _cc_writeAll(all);
  try { _cc_syncTrigger(all); } catch (e) { /* sem permissao de gatilho: so a cor sai */ }
  return { success: true, message: 'Cores removidas desta aba.' };
}

// ============================================================================
// AUTOMATICO
// ============================================================================

/**
 * Valor novo numa coluna de grupo ganha cor e regra; regra do script apagada por alguem
 * volta (a contagem nao bate com o numero de grupos). Barato quando nada mudou.
 */
function onEditColorTrigger(e) {
  if (!e || !e.range || !_mod_on('CORES')) return;
  try {
    var sheet = e.range.getSheet();
    var all = _cc_readAll();
    var cfg = all[String(sheet.getSheetId())];
    if (!cfg || (cfg.auto === false && cfg.autoChosen) || !cfg.groupCols || !cfg.groupCols.length) return;

    var r0 = e.range.getRow(), r1 = r0 + e.range.getNumRows() - 1;
    var c0 = e.range.getColumn(), c1 = c0 + e.range.getNumColumns() - 1;
    if (r1 < cfg.startRow) return;
    var touchesGroup = cfg.groupCols.some(function(c) { return c >= c0 && c <= c1; });
    if (!touchesGroup) return;

    var keys = Object.keys(_cc_countKeys(sheet, cfg));
    var hasNew = keys.some(function(k) { return !cfg.colors[k]; });
    var broken = _cc_managedRuleCount(sheet) !== keys.length;
    if (!hasNew && !broken) return;

    _cc_rebuild(sheet, cfg);
    _cc_saveConfig(sheet, cfg);
  } catch (error) {
    console.error('[onEditColorTrigger] ' + error.message);
  }
}

/** Funcao de celula usada nas planilhas: =NOME_ABA() */
function NOME_ABA() {
  return SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName();
}
