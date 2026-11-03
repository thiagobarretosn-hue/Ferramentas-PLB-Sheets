/**
 * @fileoverview DATA BASE SUBMITTAL — catalogo de itens (discipline/folder/room/location/pdf).
 * UPC nunca e lido/escrito aqui: e formula propria da planilha.
 */

function _sub_normalizeItemKey(text) {
  return String(text || '').trim().toUpperCase().replace(/\s+/g, ' ');
}

function _sub_catalog_getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME);
  if (!sheet) throw new Error('Aba "' + SUBMITTAL_CFG.CATALOG_SHEET_NAME + '" não encontrada.');
  return sheet;
}

function _sub_catalog_readIndex() {
  var sheet = _sub_catalog_getSheet();
  var colMap = _sub_getColumnMap(sheet);
  _sub_requireColumns(colMap, ['DISCIPLINE', 'FOLDER', 'ROOM', 'LOCATION', 'ITEM', 'PDF']);

  var lastRow = sheet.getLastRow();
  var index = {};
  if (lastRow < 2) return { colMap: colMap, index: index };

  var numCols = sheet.getLastColumn();
  var data = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  data.forEach(function(row, i) {
    var item = String(row[colMap['ITEM'] - 1] || '').trim();
    if (!item) return;
    index[_sub_normalizeItemKey(item)] = {
      row:        i + 2, // linha real na aba — usado pelo upsert pra atualizar in-place
      discipline: String(row[colMap['DISCIPLINE'] - 1] || '').trim(),
      folder:     String(row[colMap['FOLDER'] - 1] || '').trim(),
      room:       String(row[colMap['ROOM'] - 1] || '').trim(),
      location:   String(row[colMap['LOCATION'] - 1] || '').trim(),
      item:       item,
      pdf:        String(row[colMap['PDF'] - 1] || '').trim(),
      // HOLD opcional no catalogo: entrada consolidada nao e sobrescrita pelo upsert
      held:       colMap['HOLD'] ? _sub_isHeldValue(row[colMap['HOLD'] - 1]) : false
    };
  });
  return { colMap: colMap, index: index };
}

/** Busca um item na base pelo nome (tolerante a espaco/caixa). Retorna null se nao achar. */
function _sub_catalog_lookup(itemName) {
  var built = _sub_catalog_readIndex();
  return built.index[_sub_normalizeItemKey(itemName)] || null;
}

/**
 * Atualiza a linha do item na DATA BASE SUBMITTAL (classificacao mudou) ou acrescenta
 * linha nova (item inedito). Manter o catalogo em sincronia com o Drive e essencial:
 * se o arquivo foi movido pra outra DISCIPLINE/FOLDER/ROOM mas o catalogo guardasse a
 * classificacao antiga, um autofill futuro procuraria o arquivo na pasta velha, nao
 * acharia, e uma nova colagem de link criaria DUPLICATA — exatamente o que o requisito
 * "mover, nunca duplicar" proibe.
 * entry: { discipline, folder, room, location, item }
 * Protegido por LockService — dois usuarios editando ao mesmo tempo nao duplicam linha.
 */
function _sub_catalog_upsert(entry) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    _sub_catalog_writeEntry(entry);
    SpreadsheetApp.flush(); // confirma a escrita antes de liberar o lock (evita dup entre execucoes)
  } finally {
    lock.releaseLock();
  }
}

/**
 * Grava/atualiza a entrada do item na DATA BASE — SEM lock proprio. Use dentro de um lock
 * ja segurado (ex: _sub_trg_runRegisterNewItem) ou via _sub_catalog_upsert (que loca).
 */
function _sub_catalog_writeEntry(entry) {
  var built = _sub_catalog_readIndex();
  var sheet = _sub_catalog_getSheet();
  var colMap = built.colMap;
  var existing = built.index[_sub_normalizeItemKey(entry.item)];

  if (existing && existing.held) return; // entrada consolidada (HOLD) — nao sobrescreve

  var targetRow;
  if (existing) {
    sheet.getRange(existing.row, colMap['DISCIPLINE']).setValue(entry.discipline || '');
    sheet.getRange(existing.row, colMap['FOLDER']).setValue(entry.folder || '');
    sheet.getRange(existing.row, colMap['ROOM']).setValue(entry.room || '');
    // LOCATION so atualiza se veio preenchida — nao apagar dado do catalogo com vazio
    if (String(entry.location || '').trim()) {
      sheet.getRange(existing.row, colMap['LOCATION']).setValue(entry.location);
    }
    targetRow = existing.row;
  } else {
    var row = new Array(sheet.getLastColumn()).fill('');
    row[colMap['DISCIPLINE'] - 1] = entry.discipline || '';
    row[colMap['FOLDER'] - 1]     = entry.folder || '';
    row[colMap['ROOM'] - 1]       = entry.room || '';
    row[colMap['LOCATION'] - 1]   = entry.location || '';
    row[colMap['ITEM'] - 1]       = entry.item || '';
    // fallback texto; item registrado pela imagem fica com PDF em branco (esperando o arquivo)
    row[colMap['PDF'] - 1]        = entry.noPdfFallback ? '' : (entry.item || '').trim() + '.pdf';
    sheet.appendRow(row);
    targetRow = sheet.getLastRow();
    // UPC da base e formula (INDEX/MATCH no 5.COST.LIST). Linha nova sem ela fica sem UPC
    // — e sem UPC a imagem do produto nao e achada. Mesma formula da obra, chave = ITEM daqui.
    if (colMap['UPC']) {
      var upcF = _sub_buildLookupFormulas(SharedUtils_numberToColumnLetter(colMap['ITEM']) + targetRow).UPC;
      sheet.getRange(targetRow, colMap['UPC']).setFormula(upcF);
    }
  }

  // Se veio a URL do arquivo canonico, grava um CHIP na coluna PDF do catalogo —
  // e o que torna a DATA BASE capaz de LOCALIZAR o arquivo depois (soberania: mover).
  if (entry.fileUrl && colMap['PDF']) {
    _sub_writeFileChip(sheet, targetRow, colMap['PDF'], entry.fileUrl);
  }
}

if (typeof module !== 'undefined') {
  module.exports = { _sub_normalizeItemKey: _sub_normalizeItemKey };
}
