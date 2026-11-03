/**
 * @fileoverview CHAVES DOS MODULOS — liga/desliga cada ferramenta em TODAS as planilhas.
 *
 * Desde 03/11/2026 o Submittal mora neste repositorio (antes era o Submittal-GAS): um codigo
 * so vai para todas as planilhas. Para esconder uma ferramenta dos usuarios, troque para
 * false aqui e faca o push. O menu some e a automacao para (o codigo continua no projeto).
 *
 * SUBMITTAL: alem desta chave, o menu 📦 Submittal so aparece na planilha que tem a aba
 * "DATA BASE SUBMITTAL" — nas planilhas de PLB WORK ele nao aparece sozinho.
 */
var MODULES = {
  SUBMITTAL: true,      // menu 📦 Submittal + automacao (onEdit) + blocos por tipo/unidade
  BOM: true,            // 📊 Gerador de BOM
  REQUEST: true,        // 📋 Gerador de Request
  SHEET_MANAGER: true,  // 📑 Gerenciador de Abas
  SUMMARY_ALL: true,    // 📊 Summary All
  CORES: true,          // 🎨 Cores das linhas (menu e cor automatica)
  SUPER_BUSCA: true     // 🔍 Super Busca
};

function _mod_on(name) {
  return typeof MODULES === 'undefined' || MODULES[name] !== false;
}
