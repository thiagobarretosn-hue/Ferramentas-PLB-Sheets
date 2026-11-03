/**
 * @fileoverview Formulas de lookup restauradas nas linhas de obra apos registrar um item
 * novo na DATA BASE. O preenchimento das colunas e por formula (rapido, nativo); o script
 * so restaura essas formulas quando uma linha nova de item entra na base.
 *
 * Padrao (chave = celula ITEM da linha):
 *   DISCIPLINE/FOLDER/ROOM/LOCATION/PDF/IMAGE -> XLOOKUP na DATA BASE pela coluna ITEM
 *   UPC -> INDEX/MATCH no 5.COST.LIST
 * Tudo dentro de IFERROR(...,"") — igual a aba FIXTURES/ TYPE: item que ainda nao esta na
 * base fica em branco em vez de #N/A.
 *
 * As LETRAS da DATA BASE vem do cabecalho real (dbCols), nao de posicao fixa: inserir a
 * coluna IMAGE ou reordenar a base nao quebra as formulas novas. Sem dbCols vale o layout
 * historico (A..G). Funcao pura.
 */

var _SUB_DB_DEFAULT_COLS = { DISCIPLINE: 'A', FOLDER: 'B', ROOM: 'C', LOCATION: 'D', ITEM: 'F', PDF: 'G' };

/**
 * @param {string} itemCell - celula ITEM da linha (ex.: "G17")
 * @param {Object} [dbCols] - letra de cada coluna na DATA BASE ({ITEM:'F', PDF:'G', IMAGE:'H'...})
 * @returns {Object} formula por chave de coluna da obra
 */
function _sub_buildLookupFormulas(itemCell, dbCols) {
  var cols = dbCols || _SUB_DB_DEFAULT_COLS;
  var DB = "'DATA BASE SUBMITTAL'";
  var COST = "'5.COST.LIST'";
  var key = cols.ITEM || 'F';
  var out = {};
  ['DISCIPLINE', 'FOLDER', 'ROOM', 'LOCATION', 'PDF', 'IMAGE'].forEach(function(k) {
    var L = cols[k];
    if (!L) return; // coluna que nao existe na base (ex.: IMAGE antes de criada) -> sem formula
    out[k] = '=IFERROR(XLOOKUP(' + itemCell + ',' + DB + '!$' + key + ':$' + key + ',' + DB + '!' + L + ':' + L + '),"")';
  });
  out.UPC = '=IFERROR(INDEX(' + COST + '!$C:$H,MATCH(' + itemCell + ',' + COST + '!$F:$F,0),1),"")';
  return out;
}

/** Letras das colunas da DATA BASE a partir do mapa do cabecalho dela. */
function _sub_dbColsFromMap(dbColMap, toLetter) {
  var cols = {};
  ['DISCIPLINE', 'FOLDER', 'ROOM', 'LOCATION', 'ITEM', 'PDF', 'IMAGE'].forEach(function(k) {
    if (dbColMap[k]) cols[k] = toLetter(dbColMap[k]);
  });
  return cols;
}

/** Colunas da obra que espelham a DATA BASE (ordem do preenchimento). */
var _SUB_LOOKUP_KEYS = ['DISCIPLINE', 'FOLDER', 'ROOM', 'LOCATION', 'UPC', 'PDF', 'IMAGE'];

/**
 * Quais colunas de uma linha de obra recebem a formula da base: so as que EXISTEM na aba,
 * TEM formula disponivel e estao VAZIAS (sem valor e sem formula). O que o usuario digitou
 * ou colou nunca e sobrescrito. Funcao pura.
 *
 * @param {Object} cells - { KEY: { value, formula } } das colunas existentes na aba
 * @param {Object} formulas - saida de _sub_buildLookupFormulas
 * @returns {string[]} chaves a preencher
 */
function _sub_lookupFillPlan(cells, formulas) {
  return _SUB_LOOKUP_KEYS.filter(function(k) {
    var c = cells[k];
    if (!c || !formulas[k]) return false;
    var empty = (c.value === '' || c.value === null || c.value === undefined) && !c.formula;
    return empty;
  });
}

/** Colunas alinhadas pelo mesmo ITEM — so as de ARQUIVO; classificacao varia por linha. */
var _SUB_SAME_ITEM_KEYS = ['IMAGE', 'PDF'];

/**
 * Celulas de uma aba de obra que passam a puxar da base por terem o MESMO ITEM de um item
 * cuja imagem/PDF a base ja tem. Celula com formula fica; sem formula (imagem ou chip
 * colado de uma copia antiga, texto, vazio) vira formula. Linha travada fica. Funcao pura.
 *
 * @param {string[]} keys - ITEM normalizado por linha (_sub_normalizeItemKey)
 * @param {Object} formulas - { IMAGE: string[], PDF: string[] } das colunas existentes na aba
 * @param {Object} ready - { IMAGE: {KEY: true}, PDF: {KEY: true} } itens com o arquivo na base
 * @param {function(number): boolean} [isLocked] - linha (indice) travada por STATUS/HOLD
 * @returns {Array<{i: number, col: string}>}
 */
function _sub_sameItemTargets(keys, formulas, ready, isLocked) {
  var out = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (!k) continue;
    var cols = _SUB_SAME_ITEM_KEYS.filter(function(c) {
      return formulas[c] && ready[c] && ready[c][k] && !formulas[c][i];
    });
    if (!cols.length || (isLocked && isLocked(i))) continue;
    cols.forEach(function(c) { out.push({ i: i, col: c }); });
  }
  return out;
}

if (typeof module !== 'undefined') {
  module.exports = {
    _sub_sameItemTargets: _sub_sameItemTargets,
    _sub_lookupFillPlan: _sub_lookupFillPlan,
    _sub_buildLookupFormulas: _sub_buildLookupFormulas,
    _sub_dbColsFromMap: _sub_dbColsFromMap
  };
}
