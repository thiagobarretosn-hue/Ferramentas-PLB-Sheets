/**
 * @fileoverview Request Avançado — lógica pura (sem SpreadsheetApp), testada em Node
 * (RequestAdvLogic.test.js). Usada por RequestAdv.gs.
 * @version 1.0.0 (12/2026)
 *
 * Problema: a aba de itens (ex.: FIXTURES/ TYPE (MERGE)) tem uma linha por TIPO de unidade,
 * sem andar. O andar está na aba de unidades (UNITS: UNIT ID, UNIT TYPE, STAGE, FLOOR).
 * Ligando as duas pelas colunas em comum (TYPE+STAGE), cada item vira:
 *   quantidade no andar = QTD por unidade × nº de unidades daquele tipo no andar.
 */

var REQADV_SEP = '\u0001';

function reqadv_norm(v) {
  return String(v === null || v === undefined ? '' : v).trim().toUpperCase();
}

function reqadv_naturalSort(a, b) {
  return String(a).localeCompare(String(b), undefined, { numeric: true });
}

/**
 * Índice das unidades: chave de vínculo (valores das colunas ligadas) → divisão → IDs.
 * Unidade sem ID, sem valor de vínculo ou sem divisão fica de fora.
 * @param {Array<Array>} unitRows - linhas da aba de unidades (sem cabeçalho)
 * @param {number} idIdx - 0-based
 * @param {number[]} linkIdx - 0-based, uma por coluna de vínculo
 * @param {number} splitIdx - 0-based (coluna da divisão, ex.: FLOOR)
 * @returns {{map: Object<string, Object<string, string[]>>, splits: string[]}}
 */
function reqadv_buildUnitMap(unitRows, idIdx, linkIdx, splitIdx) {
  var sets = {}, splitSet = {}, splitLabel = {};
  (unitRows || []).forEach(function(row) {
    var id = String(row[idIdx] === null || row[idIdx] === undefined ? '' : row[idIdx]).trim();
    if (!id) return;
    var parts = [];
    for (var i = 0; i < linkIdx.length; i++) {
      var v = reqadv_norm(row[linkIdx[i]]);
      if (!v) return;
      parts.push(v);
    }
    var split = String(row[splitIdx] === null || row[splitIdx] === undefined ? '' : row[splitIdx]).trim();
    if (!split) return;
    var sk = reqadv_norm(split);
    if (!splitLabel[sk]) splitLabel[sk] = split;
    splitSet[splitLabel[sk]] = true;
    var key = parts.join(REQADV_SEP);
    var byKey = sets[key] = sets[key] || {};
    (byKey[splitLabel[sk]] = byKey[splitLabel[sk]] || {})[id] = true;
  });
  var map = {};
  Object.keys(sets).forEach(function(k) {
    map[k] = {};
    Object.keys(sets[k]).forEach(function(s) { map[k][s] = Object.keys(sets[k][s]).sort(reqadv_naturalSort); });
  });
  return { map: map, splits: Object.keys(splitSet).sort(reqadv_naturalSort) };
}

/** Termos do filtro de texto: "water heater, wh" → ['WATER HEATER', 'WH']. */
function reqadv_parseTerms(text) {
  return String(text || '').split(/[,;\n]/).map(reqadv_norm).filter(Boolean);
}

/**
 * O item passa no filtro? Coluna: algum valor da célula (vários separados por vírgula)
 * está entre os marcados. Texto: algum termo aparece na descrição. Os dois juntos = E.
 * @param {Array} row
 * @param {{colIdx: number, values: string[], terms: string[], descIdx: number}} f
 */
function reqadv_itemMatches(row, f) {
  if (f.colIdx >= 0 && f.values && f.values.length) {
    var wanted = {};
    f.values.forEach(function(v) { wanted[reqadv_norm(v)] = true; });
    var cell = String(row[f.colIdx] === null || row[f.colIdx] === undefined ? '' : row[f.colIdx]);
    var hit = cell.split(',').some(function(v) { return wanted[reqadv_norm(v)]; });
    if (!hit) return false;
  }
  if (f.terms && f.terms.length) {
    var desc = reqadv_norm(row[f.descIdx]);
    if (!f.terms.some(function(t) { return desc.indexOf(t) >= 0; })) return false;
  }
  return true;
}

/**
 * Monta os blocos (um por divisão) a partir dos itens e do índice de unidades.
 * @param {Array<Array>} itemRows - linhas da aba de itens (sem cabeçalho)
 * @param {Object} o
 * @param {number} o.descIdx, o.upcIdx, o.uomIdx, o.qtyIdx - 0-based (qty = por unidade)
 * @param {number[]} o.linkIdx - colunas de vínculo na aba de itens (mesma ordem do índice)
 * @param {Object} o.filter - ver reqadv_itemMatches (sem descIdx: usa o.descIdx)
 * @param {{map: Object, splits: string[]}} o.units - reqadv_buildUnitMap
 * @returns {{blocks: Array<{div: string, units: string[], rows: Array<{desc, upc, uom, qty}>}>,
 *            matched: number, unlinked: string[]}}
 *          unlinked = chaves de itens filtrados sem nenhuma unidade (tipo fora da UNITS)
 */
function reqadv_computeBlocks(itemRows, o) {
  var filter = {
    colIdx: o.filter && o.filter.colIdx !== undefined ? o.filter.colIdx : -1,
    values: (o.filter && o.filter.values) || [],
    terms: (o.filter && o.filter.terms) || [],
    descIdx: o.descIdx
  };
  var bySplit = {}, unitsBySplit = {}, matched = 0, unlinked = {};
  (itemRows || []).forEach(function(row) {
    var desc = String(row[o.descIdx] === null || row[o.descIdx] === undefined ? '' : row[o.descIdx]).trim();
    if (!desc) return;
    if (!reqadv_itemMatches(row, filter)) return;
    var parts = o.linkIdx.map(function(i) { return reqadv_norm(row[i]); });
    if (parts.some(function(p) { return !p; })) return;
    matched++;
    var key = parts.join(REQADV_SEP);
    var perSplit = o.units.map[key];
    if (!perSplit) { unlinked[parts.join(' / ')] = true; return; }
    var qtyUnit = Number(row[o.qtyIdx]) || 0;
    var upc = String(row[o.upcIdx] === null || row[o.upcIdx] === undefined ? '' : row[o.upcIdx]).trim();
    var uom = String(row[o.uomIdx] === null || row[o.uomIdx] === undefined ? '' : row[o.uomIdx]).trim();
    Object.keys(perSplit).forEach(function(split) {
      var ids = perSplit[split];
      var g = bySplit[split] = bySplit[split] || {};
      var k = desc + REQADV_SEP + upc + REQADV_SEP + uom;
      if (g[k]) g[k].qty += qtyUnit * ids.length;
      else g[k] = { desc: desc, upc: upc, uom: uom, qty: qtyUnit * ids.length };
      var us = unitsBySplit[split] = unitsBySplit[split] || {};
      ids.forEach(function(id) { us[id] = true; });
    });
  });
  var blocks = o.units.splits.filter(function(s) { return bySplit[s]; }).map(function(s) {
    var rows = Object.keys(bySplit[s]).map(function(k) { return bySplit[s][k]; })
      .filter(function(r) { return r.qty !== 0; })
      .sort(function(a, b) { return reqadv_naturalSort(a.desc, b.desc); });
    return { div: s, units: Object.keys(unitsBySplit[s]).sort(reqadv_naturalSort), rows: rows };
  }).filter(function(b) { return b.rows.length > 0; });
  return { blocks: blocks, matched: matched, unlinked: Object.keys(unlinked).sort(reqadv_naturalSort) };
}

/**
 * Nome em lote. Tokens: {DIV} (valor da divisão), {<CABEÇALHO>} (o mesmo valor pelo nome
 * da coluna, ex.: {FLOOR}), {UNITS} (unidades, separadas por listSep), {COUNT} (quantas
 * unidades), {ITEMS} (quantos itens), {N} (posição do bloco, 1..). Token desconhecido fica.
 * @param {string} template
 * @param {{div: string, header?: string, units?: string[], items?: number, n?: number}} v
 * @param {string} [listSep='-']
 */
function reqadv_applyTemplate(template, v, listSep) {
  var sep = listSep === undefined ? '-' : listSep;
  var header = reqadv_norm(v.header).replace(/[^A-Z0-9_]/g, '');
  var units = v.units || [];
  return String(template || '').replace(/\{([A-Za-z0-9_]+)\}/g, function(all, name) {
    var t = name.toUpperCase();
    if (t === 'DIV' || (header && t === header)) return String(v.div === undefined ? '' : v.div);
    if (t === 'UNITS') return units.join(sep);
    if (t === 'COUNT') return String(units.length);
    if (t === 'ITEMS') return String(v.items === undefined ? '' : v.items);
    if (t === 'N') return String(v.n === undefined ? '' : v.n);
    return all;
  });
}

/**
 * Nomes de aba repetidos num lote (mesmo nome = um bloco sobrescreveria o outro).
 * @param {string[]} names
 * @returns {string[]} nomes repetidos (como aparecem pela primeira vez)
 */
function reqadv_duplicates(names) {
  var seen = {}, dup = {};
  (names || []).forEach(function(n) {
    var k = reqadv_norm(n);
    if (seen[k]) dup[seen[k]] = true; else seen[k] = n;
  });
  return Object.keys(dup);
}

if (typeof module !== 'undefined') {
  module.exports = {
    REQADV_SEP: REQADV_SEP,
    reqadv_buildUnitMap: reqadv_buildUnitMap,
    reqadv_parseTerms: reqadv_parseTerms,
    reqadv_itemMatches: reqadv_itemMatches,
    reqadv_computeBlocks: reqadv_computeBlocks,
    reqadv_applyTemplate: reqadv_applyTemplate,
    reqadv_duplicates: reqadv_duplicates
  };
}
