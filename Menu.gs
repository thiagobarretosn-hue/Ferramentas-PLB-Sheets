/**
 * @fileoverview Menu Principal - Ferramentas PLB Sheets
 * @version 4.0.0 - 03/11/2026: o Submittal voltou para este repositorio, com menu proprio
 *                  (_sub_onOpen, SubmittalMenu.gs). Cada item obedece as chaves de Modules.gs.
 * @version 3.2.0 - Removido onEdit vazio (rodava a cada edição sem fazer nada)
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  var menu = ui.createMenu('🛠️ Sheet Tools');
  var n = 0;
  var add = function(mod, label, fn) { if (_mod_on(mod)) { menu.addItem(label, fn); n++; } };
  var sep = function() { if (n) menu.addSeparator(); };

  add('BOM', '📊 Gerador de BOM', 'openBomSidebar');
  add('REQUEST', '📋 Gerador de Request', 'openRequestSidebar');
  add('REQUEST', '📋 Request Avançado (lote por andar)', 'openRequestAdvanced');
  sep();
  add('SHEET_MANAGER', '📑 Gerenciador de Abas', 'showSheetManager');
  add('CORES', '🎨 Cores das linhas', 'openColorConfig');
  sep();
  add('SUPER_BUSCA', '🔍 Super Busca', 'abrirSuperBuscaSidebar');
  sep();
  add('SUMMARY_ALL', '📊 Summary All', 'openSummaryAllSidebar');
  if (n) menu.addToUi();

  // menu separado; so na planilha que tem a DATA BASE SUBMITTAL
  try { _sub_onOpen(ui); } catch (e) { console.error('[Menu Submittal] ' + e.message); }
}
