/**
 * @fileoverview Limpeza de duplicatas na DATA BASE SUBMITTAL.
 *
 * Como a DATA BASE e a fonte (XLOOKUP nas obras pega a PRIMEIRA ocorrencia), linha
 * duplicada de um mesmo ITEM vira lixo. O registro de item novo ja deduplica (upsert por
 * nome normalizado), mas entradas manuais/legadas podem duplicar — esta ferramenta acha e
 * remove os extras, mantendo 1 de cada (preferindo a linha que tem o chip do arquivo).
 *
 * Chamado pelo menu (contexto de UI). Destrutivo -> pede confirmacao antes de apagar.
 */

function _sub_dedupCatalog() {
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME);
  if (!sheet) { ui.alert('Aba "' + SUBMITTAL_CFG.CATALOG_SHEET_NAME + '" não encontrada.'); return; }

  var colMap = _sub_getColumnMap(sheet);
  if (!colMap['ITEM']) { ui.alert('DATA BASE sem coluna ITEM.'); return; }

  var lastRow = sheet.getLastRow();
  if (lastRow < 3) { ui.alert('Sem dados suficientes pra checar duplicatas.'); return; }

  var items = sheet.getRange(2, colMap['ITEM'], lastRow - 1, 1).getValues();
  // chip-aware: linhas cujo PDF tem chip/link (pra preferir manter a que tem arquivo)
  var linksMap = colMap['PDF'] ? _sub_getLinksMap(sheet.getName(), 2, lastRow, colMap['PDF']) : {};

  var groups = {};
  for (var i = 0; i < items.length; i++) {
    var it = String(items[i][0] || '').trim();
    if (!it) continue;
    var k = _sub_normalizeItemKey(it);
    var row = i + 2;
    if (!groups[k]) groups[k] = [];
    groups[k].push({ row: row, item: it, hasChip: !!(linksMap[row] && linksMap[row].url) });
  }

  var toDelete = [];
  var report = [];
  Object.keys(groups).forEach(function(k) {
    var g = groups[k];
    if (g.length < 2) return;
    var keepIdx = 0;
    for (var j = 0; j < g.length; j++) { if (g[j].hasChip) { keepIdx = j; break; } }
    report.push(g[0].item.substring(0, 55) + '  [linhas ' + g.map(function(x) { return x.row; }).join(',') +
      ' → mantém ' + g[keepIdx].row + ']');
    for (var j2 = 0; j2 < g.length; j2++) { if (j2 !== keepIdx) toDelete.push(g[j2].row); }
  });

  if (!toDelete.length) { ui.alert('Nenhuma duplicata encontrada na DATA BASE.'); return; }

  var head = report.length + ' item(ns) com duplicata — ' + toDelete.length + ' linha(s) a remover:\n\n';
  var body = report.slice(0, 25).join('\n');
  if (report.length > 25) body += '\n... (+' + (report.length - 25) + ')';
  var resp = ui.alert('Duplicatas na DATA BASE', head + body + '\n\nRemover as extras? (mantém 1 de cada)', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  toDelete.sort(function(a, b) { return b - a; }); // de baixo pra cima — nao desloca indices
  toDelete.forEach(function(r) { sheet.deleteRow(r); });
  ui.alert('Pronto — ' + toDelete.length + ' linha(s) duplicada(s) removida(s).');
}
