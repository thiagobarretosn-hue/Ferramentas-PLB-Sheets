/**
 * @fileoverview Blocos por tipo de unidade — regras puras (sem servico), testaveis via node.
 *
 * Aba FIXTURES/ TYPE: o BOM de um tipo (o TEMPLATE, linhas marcadas pelo usuario) e
 * repetido uma vez por tipo de unidade da tabela de unidades, trocando so a coluna TYPE.
 * A tabela de tipos e achada pela propria formula da quantidade do template:
 * =IFERROR(XLOOKUP(B133,$F$2:$F$18,$G$2:$G$18),0) -> tipos em F2:F18, quantidades em G2:G18.
 */

var _BLK_SKIP_TYPES = ['GRAND TOTAL', 'TOTAL GERAL', 'TOTAL'];

/** Texto comparavel (sem espaco sobrando, maiusculas). */
function _blk_norm(v) {
  return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').toUpperCase();
}

/**
 * As duas faixas ABSOLUTAS da formula de quantidade: {types: {col, r0, r1}, counts: {...}}.
 * null se a formula nao tiver duas faixas de uma coluna.
 */
function _blk_parseLookupRanges(formula) {
  var re = /\$([A-Z]{1,3})\$(\d+):\$([A-Z]{1,3})\$(\d+)/g;
  var found = [], m;
  while ((m = re.exec(String(formula || ''))) !== null) {
    if (m[1] !== m[3]) continue; // so faixa de uma coluna
    found.push({ col: m[1], r0: Number(m[2]), r1: Number(m[4]) });
  }
  return found.length >= 2 ? { types: found[0], counts: found[1] } : null;
}

/** Tipos da tabela, na ordem, sem vazio, sem "Grand Total" e sem repetido. */
function _blk_typeList(values) {
  var seen = {}, out = [];
  (values || []).forEach(function(v) {
    var t = String(v == null ? '' : v).trim();
    var k = _blk_norm(t);
    if (!k || _BLK_SKIP_TYPES.indexOf(k) >= 0 || seen[k]) return;
    seen[k] = true;
    out.push(t);
  });
  return out;
}

/**
 * Blocos na coluna TYPE: para cada tipo, as faixas contiguas onde ele aparece.
 * @param {Array} typeValues - coluna TYPE a partir de firstRow
 * @param {number} firstRow - linha (1-based) do primeiro valor
 * @returns {Object} TIPO normalizado -> [{first, last}] (linhas 1-based)
 */
function _blk_findBlocks(typeValues, firstRow) {
  var out = {};
  var cur = null;
  for (var i = 0; i < typeValues.length; i++) {
    var k = _blk_norm(typeValues[i]);
    var row = firstRow + i;
    if (cur && cur.key === k && cur.last === row - 1) { cur.last = row; continue; }
    cur = null;
    if (!k) continue;
    cur = { key: k, first: row, last: row };
    (out[k] = out[k] || []).push(cur);
  }
  Object.keys(out).forEach(function(k) {
    out[k] = out[k].map(function(r) { return { first: r.first, last: r.last }; });
  });
  return out;
}

/**
 * Linhas do template que faltam num bloco e ONDE entram, casando pela chave (ITEM ·
 * ROOM · LOCATION) na ordem. Linha do bloco nunca e sobrescrita — so ha insercao.
 * Chave vazia no template nao gera insercao.
 * @param {string[]} tplKeys - chave de cada linha do template
 * @param {string[]} blockKeys - chave de cada linha do bloco
 * @returns {{inserts: Array<{t: number, before: number}>, extra: number}}
 *   before = indice no bloco antes do qual a linha t entra (blockKeys.length = no fim);
 *   extra = linhas do bloco que nao estao no template (so informativo)
 */
function _blk_planInsertions(tplKeys, blockKeys) {
  var used = {};
  var a = _blk_align(tplKeys, blockKeys);
  return { inserts: a.inserts, extra: a.extra };
}

/**
 * Linha do bloco que corresponde a cada linha do modelo (mesma chave, na ordem), -1 se
 * o bloco nao tem. Base do "atualizar" e do "ajustar por tipo".
 */
function _blk_matchRows(tplKeys, blockKeys) {
  return _blk_align(tplKeys, blockKeys).match;
}

function _blk_align(tplKeys, blockKeys) {
  var used = {};
  var inserts = [], match = [];
  var p = 0;
  for (var t = 0; t < tplKeys.length; t++) {
    var k = tplKeys[t];
    match.push(-1);
    if (!k) continue;
    var pos = -1;
    for (var j = p; j < blockKeys.length; j++) {
      if (!used[j] && blockKeys[j] === k) { pos = j; break; }
    }
    if (pos < 0) {
      // fora de ordem (alguem moveu a linha no bloco): existe antes do ponteiro?
      for (var j2 = 0; j2 < p; j2++) {
        if (!used[j2] && blockKeys[j2] === k) { pos = j2; break; }
      }
      if (pos >= 0) { used[pos] = true; match[t] = pos; continue; }
      inserts.push({ t: t, before: p });
      continue;
    }
    used[pos] = true;
    match[t] = pos;
    p = pos + 1;
  }
  var extra = 0;
  for (var b = 0; b < blockKeys.length; b++) if (blockKeys[b] && !used[b]) extra++;
  return { inserts: inserts, extra: extra, match: match };
}

/**
 * Lista ANALITICA com varias colunas (ex.: A1:D131, linha 1 = cabecalho): qual coluna tem
 * os tipos? A que mais casa com os tipos que ja tem bloco na aba; empate -> cabecalho com
 * "(NS)" ("UNIT TYPE (NS)" = sem o lado L/R). -1 se nenhuma casa.
 * @param {Array<{header: string, values: Array}>} cols
 * @param {Object} blockTypes - TIPO normalizado -> true
 */
function _blk_pickTypeColumn(cols, blockTypes) {
  var best = -1, bestScore = 0;
  (cols || []).forEach(function(c, i) {
    var seen = {}, hits = 0;
    (c.values || []).forEach(function(v) {
      var k = _blk_norm(v);
      if (k && !seen[k]) { seen[k] = true; if (blockTypes[k]) hits++; }
    });
    var score = hits * 2 + (/\(NS\)/i.test(String(c.header || '')) ? 1 : 0);
    if (hits && score > bestScore) { best = i; bestScore = score; }
  });
  return best;
}

/**
 * Estado de uma coluna no "atualizar": comparando as linhas do modelo com as mesmas linhas
 * nos outros blocos. 'same' (igual em todos), 'changed' (diferente em TODOS = o modelo
 * mudou — levar), 'varies' (diferente so em alguns = ajuste por tipo, ex.: QTD 2 nos B — nao levar).
 */
function _blk_colState(diff, total) {
  if (!total || !diff) return 'same';
  return diff === total ? 'changed' : 'varies';
}

/**
 * Tipos e quantidades a partir da lista escolhida na sidebar.
 *  - SINTETICA (tabela dinamica F2:F18 + G2:G18): tipos na ordem da tabela, quantidade da coluna ao lado.
 *  - ANALITICA (uma linha por unidade, C2:C131): tipos distintos em ordem natural, quantidade = ocorrencias.
 * @param {Array} typeVals - coluna dos tipos
 * @param {Array|null} countVals - coluna das quantidades (null = analitica)
 * @returns {{list: string[], countOf: Object}} countOf por tipo normalizado
 */
function _blk_typesFrom(typeVals, countVals) {
  var countOf = {};
  if (countVals) {
    (typeVals || []).forEach(function(t, i) {
      var k = _blk_norm(t);
      if (k && _BLK_SKIP_TYPES.indexOf(k) < 0 && !(k in countOf)) countOf[k] = countVals[i];
    });
    return { list: _blk_typeList(typeVals), countOf: countOf };
  }
  (typeVals || []).forEach(function(t) {
    var k = _blk_norm(t);
    if (k && _BLK_SKIP_TYPES.indexOf(k) < 0) countOf[k] = (countOf[k] || 0) + 1;
  });
  var list = _blk_typeList(typeVals).sort(function(a, b) {
    return _blk_norm(a).localeCompare(_blk_norm(b), undefined, { numeric: true });
  });
  return { list: list, countOf: countOf };
}

/** Chave da linha: ITEM · ROOM · LOCATION normalizados; '' sem ITEM. */
function _blk_rowKey(item, room, location) {
  var it = _blk_norm(item);
  return it ? [it, _blk_norm(room), _blk_norm(location)].join(' · ') : '';
}

// ============================================================================
// LISTA POR UNIDADE (FIXTURES/ UNIT) — 30/10/2026
// ============================================================================

/**
 * Lista analitica: qual coluna tem o UNIT ID? Cabecalho "UNIT ID"/"UNIT #"/"UNIT"/"APT";
 * senao a primeira coluna que nao e a dos tipos. -1 se nao ha outra coluna.
 */
function _blk_unitIdColumn(cols, typesIdx) {
  var i;
  for (i = 0; i < (cols || []).length; i++) {
    if (i === typesIdx) continue;
    if (/^(UNIT\s*(ID|#|NO\.?|NUMBER|NUM)|UNIT|UNIDADE|APT|APTO)$/.test(_blk_norm(cols[i].header))) return i;
  }
  for (i = 0; i < (cols || []).length; i++) if (i !== typesIdx) return i;
  return -1;
}

/** Unidades na ordem da lista: [{id, type}], sem vazio nem Grand Total; id repetido vai para dupes. */
function _blk_unitsFrom(ids, types) {
  var seen = {}, units = [], dupes = [];
  (ids || []).forEach(function(v, i) {
    var id = String(v == null ? '' : v).trim(), type = String(types[i] == null ? '' : types[i]).trim();
    var k = _blk_norm(id);
    if (!k || !type || _BLK_SKIP_TYPES.indexOf(k) >= 0 || _BLK_SKIP_TYPES.indexOf(_blk_norm(type)) >= 0) return;
    if (seen[k]) { dupes.push(id); return; }
    seen[k] = true;
    units.push({ id: id, type: type });
  });
  return { units: units, dupes: dupes };
}

/** "401  401-425, 501" -> filtro de unidades; null se vazio (= todas). */
function _blk_parseIdList(text) {
  var t = String(text || '').trim().replace(/\s*-\s*/g, '-');
  if (!t) return null;
  var f = { exact: {}, ranges: [] };
  t.split(/[\s,;]+/).forEach(function(tok) {
    var m = /^(\d+)-(\d+)$/.exec(tok);
    if (m) f.ranges.push([Math.min(+m[1], +m[2]), Math.max(+m[1], +m[2])]);
    else if (tok) f.exact[_blk_norm(tok)] = true;
  });
  return f;
}

function _blk_idMatches(filter, id) {
  if (!filter) return true;
  var k = _blk_norm(id);
  if (filter.exact[k]) return true;
  var n = Number(k);
  return /^\d+$/.test(k) && filter.ranges.some(function(r) { return n >= r[0] && n <= r[1]; });
}

/** Chave com a ocorrencia (mesmo ITEM · ROOM · LOCATION duas vezes no bloco = #1, #2). */
function _blk_occKeys(keys) {
  var n = {};
  return (keys || []).map(function(k) { n[k] = (n[k] || 0) + 1; return k + '#' + n[k]; });
}

/**
 * Formula (R1C1) copiada para a lista por unidade: referencia a coluna da quantidade por
 * tipo NA MESMA LINHA (ex.: TOTAL = A*J) vira 1 — la a coluna e o UNIT ID e a linha vale
 * uma unidade. Faixa (RC1:RC5), outra aba (X!RC1) e outra linha ficam como estao.
 * @param {string} formula - em R1C1 (getFormulasR1C1)
 * @param {number} refCol - coluna da quantidade (1 = A)
 * @param {number} atCol - coluna da celula da formula
 */
function _blk_dropColRef(formula, refCol, atCol) {
  var f = String(formula || '');
  if (!f || !refCol) return { formula: f, changed: false };
  var alts = ['C' + refCol];
  if (refCol !== atCol) alts.push('C\\[' + (refCol - atCol) + '\\]');
  var re = new RegExp("(^|[^A-Za-z0-9_!.$'\\]:])R(?:\\[0\\])?(?:" + alts.join('|') + ")(?![0-9\\[:A-Za-z_(])", 'g');
  var out = f.replace(re, function(m, pre) { return pre + '1'; });
  return { formula: out, changed: out !== f };
}

/**
 * Celula da unidade x o tipo, com a ultima sincronizacao (base):
 *  'same'     igual ao tipo;
 *  'push'     a unidade ainda tem o valor da base e o tipo mudou -> levar;
 *  'kept'     a unidade foi mexida e o tipo nao -> fica (ajuste da unidade);
 *  'conflict' os dois mudaram -> fica a da unidade, avisa;
 *  'nobase'   sem historico (linha feita a mao) -> nao mexe.
 */
function _blk_unitCellAction(cur, expected, base) {
  if (cur === expected) return 'same';
  if (base == null) return 'nobase';
  if (cur === base) return 'push';
  return expected === base ? 'kept' : 'conflict';
}

/**
 * Celulas a copiar -> faixas: mesma coluna com linhas seguidas (origem e destino) viram
 * uma faixa; faixas iguais em colunas vizinhas viram um retangulo. Menos chamadas de copyTo.
 * @param {Array<{srcRow, row, col}>} cells
 * @returns {Array<{srcRow, row, n, col, w}>}
 */
function _blk_groupCells(cells) {
  var a = (cells || []).slice().sort(function(x, y) { return x.col - y.col || x.row - y.row; });
  var runs = [];
  a.forEach(function(c) {
    var p = runs[runs.length - 1];
    if (p && p.col === c.col && p.row + p.n === c.row && p.srcRow + p.n === c.srcRow) p.n++;
    else runs.push({ srcRow: c.srcRow, row: c.row, n: 1, col: c.col, w: 1 });
  });
  runs.sort(function(x, y) { return x.row - y.row || x.srcRow - y.srcRow || x.n - y.n || x.col - y.col; });
  var out = [];
  runs.forEach(function(r) {
    var p = out[out.length - 1];
    if (p && p.row === r.row && p.srcRow === r.srcRow && p.n === r.n && p.col + p.w === r.col) p.w++;
    else out.push(r);
  });
  return out;
}

/**
 * Linha avulsa em outro bloco (pode ser de outro tipo): entra logo depois da linha anterior
 * do bloco de origem que o destino tem; senao antes da seguinte que ele tem; senao no fim.
 * @returns {number} indice no bloco de destino antes do qual a linha entra
 */
function _blk_insertPos(srcKeys, t, dstKeys) {
  var i, j;
  for (i = t - 1; i >= 0; i--) {
    j = srcKeys[i] ? dstKeys.lastIndexOf(srcKeys[i]) : -1;
    if (j >= 0) return j + 1;
  }
  for (i = t + 1; i < srcKeys.length; i++) {
    j = srcKeys[i] ? dstKeys.indexOf(srcKeys[i]) : -1;
    if (j >= 0) return j;
  }
  return dstKeys.length;
}

if (typeof module !== 'undefined') {
  module.exports = {
    _blk_insertPos: _blk_insertPos,
    _blk_unitIdColumn: _blk_unitIdColumn,
    _blk_unitsFrom: _blk_unitsFrom,
    _blk_parseIdList: _blk_parseIdList,
    _blk_idMatches: _blk_idMatches,
    _blk_occKeys: _blk_occKeys,
    _blk_dropColRef: _blk_dropColRef,
    _blk_unitCellAction: _blk_unitCellAction,
    _blk_groupCells: _blk_groupCells,
    _blk_norm: _blk_norm,
    _blk_parseLookupRanges: _blk_parseLookupRanges,
    _blk_typeList: _blk_typeList,
    _blk_typesFrom: _blk_typesFrom,
    _blk_findBlocks: _blk_findBlocks,
    _blk_planInsertions: _blk_planInsertions,
    _blk_matchRows: _blk_matchRows,
    _blk_pickTypeColumn: _blk_pickTypeColumn,
    _blk_colState: _blk_colState,
    _blk_rowKey: _blk_rowKey
  };
}
