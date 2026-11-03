/**
 * @fileoverview Menu 📦 Submittal (separado do 🛠️ Sheet Tools) — chamado pelo onOpen de Menu.gs.
 * Aparece so com MODULES.SUBMITTAL ligado E a aba DATA BASE SUBMITTAL na planilha.
 */
function _sub_onOpen(ui) {
  if (!_mod_on('SUBMITTAL')) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME)) return;

  // A automacao e ativada UMA vez por planilha (vale para todos). O menu mostra o estado
  // para ninguem ativar de novo sem precisar — ver _sub_trg_activate.
  var active = false;
  try { active = !!_sub_trg_readState(); } catch (e) { /* onOpen nunca pode falhar */ }

  var menu = ui.createMenu('📦 Submittal')
    .addItem('📦 Montar Submittal', 'openSubmittalSidebar');
  if (_mod_on('SUPER_BUSCA')) menu.addItem('🔍 Super Busca', 'abrirSuperBuscaSidebar');
  if (_mod_on('CORES')) menu.addItem('🎨 Cores das linhas', 'openColorConfig');
  menu.addItem('🧱 Blocos por tipo e por unidade', 'openBlocksSidebar')
    .addSeparator()
    .addItem(active ? '✅ Automação ativa nesta planilha' : '🔌 Ativar automação (1 vez por planilha)', '_sub_trg_activate')
    .addItem('▶️ Processar linhas selecionadas', '_sub_processSelection')
    .addItem('🩺 Diagnóstico (célula selecionada)', '_sub_diagnose')
    .addItem('📋 Últimas mensagens da automação', '_sub_showLog')
    .addSeparator()
    .addItem('🖼️ Atualizar imagens dos produtos (pelo UPC)', '_sub_img_sync')
    .addItem('🔁 Mesmo item → fórmula de IMAGE/PDF (planilha toda)', '_sub_alignSameItemMenu')
    .addItem('🔧 Reorganizar tudo (DATA BASE → Drive)', '_sub_reorganizeAll')
    .addItem('🧹 Limpar duplicatas (DATA BASE)', '_sub_dedupCatalog')
    .addToUi();

  if (!active) {
    try {
      ss.toast('A automação ainda não foi ativada nesta planilha. Menu 📦 Submittal → Ativar automação — basta 1 pessoa, 1 vez.',
        '🔌 Submittal', 10);
    } catch (e2) { /* sem toast, segue */ }
  }
}
