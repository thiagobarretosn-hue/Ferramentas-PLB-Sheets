/**
 * @fileoverview Botao "Reorganizar tudo": le a DATA BASE inteira e garante que cada arquivo
 * canonico esta na pasta certa (<RAIZ>/DISCIPLINE/FOLDER/ROOM/<ITEM>.pdf). Arquivo dentro
 * da raiz e movido; fora da raiz e copiado pra dentro. Chamado pelo menu (tem contexto de UI).
 *
 * Le a aba e os links UMA vez (antes eram ~6 leituras + 1 chamada da Sheets API por linha)
 * e para com relatorio parcial antes do limite de 6 min do Apps Script — rodar de novo
 * continua de onde parou, porque item ja no lugar certo e pulado.
 */

var _SUB_REORG_TIME_BUDGET_MS = 5 * 60 * 1000;

function _sub_reorganizeAll() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME);
  if (!sheet) { ui.alert('Aba "' + SUBMITTAL_CFG.CATALOG_SHEET_NAME + '" não encontrada.'); return; }

  var colMap = _sub_getColumnMap(sheet);
  try {
    _sub_requireColumns(colMap, ['DISCIPLINE', 'FOLDER', 'ROOM', 'ITEM', 'PDF']);
  } catch (e) {
    ui.alert('DATA BASE sem as colunas necessárias: ' + e.message);
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('DATA BASE vazia.'); return; }

  var t0 = Date.now();
  var data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getDisplayValues();
  var links = _sub_getLinksMap(sheet.getName(), 2, lastRow, colMap['PDF']);
  var cell = function(row, key) { return _sub_cleanClassValue(data[row - 2][colMap[key] - 1]); };

  var rep = { total: 0, moved: 0, copied: 0, already: 0, noFile: 0, incomplete: 0, held: 0, errors: [], stoppedAt: 0 };

  for (var row = 2; row <= lastRow; row++) {
    var item = cell(row, 'ITEM');
    if (!item) continue;

    if (Date.now() - t0 > _SUB_REORG_TIME_BUDGET_MS) { rep.stoppedAt = row; break; }
    rep.total++;

    if (colMap['HOLD'] && _sub_isHeldValue(data[row - 2][colMap['HOLD'] - 1])) { rep.held++; continue; }

    var d = cell(row, 'DISCIPLINE'), f = cell(row, 'FOLDER'), r = cell(row, 'ROOM');
    if (!d || !f || !r) { rep.incomplete++; continue; }

    var refUrl = (links[row] && links[row].url) ? links[row].url : null;
    if (!refUrl) { rep.noFile++; continue; }

    try {
      var target = _sub_org_getTargetFolder(d, f, r);
      var expectedName = item + '.pdf';
      var id = _sub_extractDriveId(refUrl);
      var file = null;
      if (id) { try { file = _sub_org_openDriveFile(id); } catch (eOpen) { file = null; } }

      // Ja no lugar certo com o nome certo -> nada a fazer
      if (file && _sub_org_fileIsIn(file, target) && file.getName() === expectedName) { rep.already++; continue; }

      var wasUnderRoot = file ? _sub_isUnderRoot(file) : false;
      var placed = _sub_org_placeRefInTarget(refUrl, item, d, f, r);
      _sub_writeFileChip(sheet, row, colMap['PDF'], placed.getUrl());
      if (file && wasUnderRoot) rep.moved++; else rep.copied++;
    } catch (err) {
      rep.errors.push('linha ' + row + ' ' + item + ' — ' + err.message);
    }
  }

  var msg = '';
  if (rep.stoppedAt) {
    msg += '⏱ PAROU NA LINHA ' + rep.stoppedAt + ' para não estourar o limite de 6 min do Apps Script.\n' +
      'Rode de novo: o que já está no lugar é pulado e ele continua daí.\n\n';
  }
  msg += 'Itens verificados: ' + rep.total +
    '\nMovidos (dentro da raiz): ' + rep.moved +
    '\nCopiados (de fora da raiz): ' + rep.copied +
    '\nJá corretos: ' + rep.already +
    '\nEm HOLD (pulados): ' + rep.held +
    '\nSem arquivo/chip: ' + rep.noFile +
    '\nClassificação incompleta: ' + rep.incomplete;
  if (rep.errors.length) msg += '\n\nErros (' + rep.errors.length + '):\n' + rep.errors.slice(0, 15).join('\n');
  ui.alert(rep.stoppedAt ? 'Reorganização parcial' : 'Reorganização concluída', msg, ui.ButtonSet.OK);
}
