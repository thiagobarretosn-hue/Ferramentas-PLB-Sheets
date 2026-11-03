/**
 * @fileoverview Mesmo ITEM em outras linhas (30/10/2026).
 *
 * Linha copiada ANTES de ter formula carrega a imagem/chip COLADO: cada copia vira uma
 * tentativa nova de registrar a mesma foto. Quando a DATA BASE passa a ter a imagem ou o
 * PDF de um item, toda linha de obra (todas as abas) com o mesmo ITEM e sem formula em
 * IMAGE/PDF recebe a formula — sem precisar arrastar.
 *
 * So IMAGE e PDF. DISCIPLINE/FOLDER/ROOM/LOCATION variam por linha na obra (o mesmo
 * ANGLE STOP aparece em TOILET e em VANITY) e nao sao tocadas. Linha travada (STATUS
 * consolidado ou HOLD) fica como esta.
 */

/**
 * @param {string[]|null} itemNames - itens a alinhar; null = todos da DATA BASE
 * @returns {{cells: number, sheets: string[]}}
 */
function _sub_alignSameItem(itemNames) {
  var rep = { cells: 0, sheets: [] };
  var cat = _sub_catalog_getSheet();
  var cm = _sub_getColumnMap(cat);
  if (!cm['ITEM']) return rep;
  var first = _sub_dataStartRow(cm), last = cat.getLastRow();
  if (last < first) return rep;
  var n = last - first + 1;

  var want = null;
  if (itemNames) {
    want = {};
    itemNames.forEach(function(it) { if (it) want[_sub_normalizeItemKey(it)] = true; });
    if (!Object.keys(want).length) return rep;
  }

  // O que a base ja tem: imagem na celula; PDF = chip/link de arquivo (o texto "ITEM.pdf" nao conta)
  var items = cat.getRange(first, cm['ITEM'], n, 1).getDisplayValues();
  var imgs = cm[SUBMITTAL_IMG.COLUMN] ? cat.getRange(first, cm[SUBMITTAL_IMG.COLUMN], n, 1).getValues() : null;
  var links = cm['PDF'] ? _sub_getLinksMap(cat.getName(), first, last, cm['PDF']) : {};
  var ready = { IMAGE: {}, PDF: {} };
  var any = false;
  for (var i = 0; i < n; i++) {
    var k = _sub_normalizeItemKey(items[i][0]);
    if (!k || (want && !want[k])) continue;
    if (imgs && _sub_img_isCellImage(imgs[i][0])) { ready.IMAGE[k] = true; any = true; }
    if (links[first + i] && links[first + i].url) { ready.PDF[k] = true; any = true; }
  }
  if (!any) return rep;

  var dbCols = _sub_dbColsFromMap(cm, SharedUtils_numberToColumnLetter);
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function(sh) {
    if (sh.getName() === SUBMITTAL_CFG.CATALOG_SHEET_NAME) return;
    var colMap = _sub_getColumnMap(sh);
    if (!colMap['ITEM'] || (!colMap[SUBMITTAL_IMG.COLUMN] && !colMap['PDF'])) return;
    var f0 = _sub_dataStartRow(colMap), l0 = sh.getLastRow();
    if (l0 < f0) return;
    var m = l0 - f0 + 1;

    var keys = sh.getRange(f0, colMap['ITEM'], m, 1).getDisplayValues().map(function(r) { return _sub_normalizeItemKey(r[0]); });
    var formulas = {};
    _SUB_SAME_ITEM_KEYS.forEach(function(c) {
      if (colMap[c]) formulas[c] = sh.getRange(f0, colMap[c], m, 1).getFormulas().map(function(r) { return r[0]; });
    });
    var status = colMap['STATUS'] ? sh.getRange(f0, colMap['STATUS'], m, 1).getValues() : null;
    var hold = colMap['HOLD'] ? sh.getRange(f0, colMap['HOLD'], m, 1).getValues() : null;
    var isLocked = function(j) {
      return (status && _sub_isFrozenStatus(status[j][0])) || (hold && _sub_isHeldValue(hold[j][0]));
    };

    var targets = _sub_sameItemTargets(keys, formulas, ready, isLocked);
    if (!targets.length) return;
    var itemLetter = SharedUtils_numberToColumnLetter(colMap['ITEM']);
    targets.forEach(function(t) {
      var row = f0 + t.i;
      var fm = _sub_buildLookupFormulas(itemLetter + row, dbCols)[t.col];
      if (fm) { sh.getRange(row, colMap[t.col]).setFormula(fm); rep.cells++; }
    });
    rep.sheets.push(sh.getName() + ' (' + targets.length + ')');
  });
  return rep;
}

/**
 * Depois do gatilho: alinha os itens que ganharam imagem/PDF (resultados com syncItem).
 * Devolve um resultado a mais para o aviso, ou null se nada mudou.
 */
function _sub_alignFromResults(results) {
  var names = results.filter(function(r) { return r.syncItem; }).map(function(r) { return r.syncItem; });
  if (!names.length) return null;
  try {
    var rep = _sub_alignSameItem(names);
    if (!rep.cells) return null;
    return _sub_trg_result('ok', 'mesmo item em outras linhas: ' + rep.cells + ' célula(s) de IMAGE/PDF passaram a puxar da DATA BASE — ' +
      rep.sheets.join(', ') + '.');
  } catch (e) {
    console.error('[Submittal mesmo item] ' + e.message);
    return null;
  }
}

/** Menu: alinha a planilha inteira (limpa as copias antigas de uma vez). */
function _sub_alignSameItemMenu() {
  var ui = SpreadsheetApp.getUi();
  var rep;
  try { rep = _sub_alignSameItem(null); } catch (e) { ui.alert('Erro', e.message, ui.ButtonSet.OK); return; }
  ui.alert('Mesmo item → fórmula',
    rep.cells
      ? rep.cells + ' célula(s) de IMAGE/PDF passaram a puxar da DATA BASE:\n' + rep.sheets.join('\n')
      : 'Nada a alinhar: toda linha cujo item tem imagem/PDF na DATA BASE já usa a fórmula (ou está travada por STATUS/HOLD).',
    ui.ButtonSet.OK);
}
