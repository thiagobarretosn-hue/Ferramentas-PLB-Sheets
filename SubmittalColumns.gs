/**
 * @fileoverview Resolucao de colunas por nome de cabecalho — substitui posicao fixa.
 * Tolerante a reordenacao de coluna: só quebra se o NOME do cabecalho mudar.
 *
 * O cabecalho NAO precisa estar na linha 1: a aba FIXTURES/ TYPE tem uma tabela de
 * unidades nas linhas 1-14 e o cabecalho na 16. A linha do cabecalho e a primeira que tem
 * uma celula "ITEM"; sem nenhuma, vale a linha 1 (comportamento antigo). Os dados comecam
 * na linha seguinte — use _sub_dataStartRow(colMap).
 *
 * 29/10/2026: o cabecalho ANDA (no 134 foi parar na linha 132 — linhas inseridas acima).
 * Antes so as 30 primeiras eram lidas. Agora: a linha achada fica no cache da planilha e
 * so ela e conferida (1 linha lida por edicao); se nao tem mais "ITEM", varre a aba em
 * blocos ate achar.
 */

var _SUB_HEADER_BLOCK_ROWS = 250;
var _SUB_HEADER_CACHE_SECS = 21600; // 6 h (maximo do CacheService)

function _sub_buildColumnMap(headerRow) {
  var map = {};
  for (var i = 0; i < headerRow.length; i++) {
    var name = String(headerRow[i] || '').trim().toUpperCase();
    if (name && !map[name]) map[name] = i + 1; // 1-indexed, igual Range do Sheets; 1a ocorrencia vence
  }
  return map;
}

/** 2 = linha tem "ITEM" e "PDF"; 1 = so "ITEM"; 0 = nenhum (sem caixa/espaco). Funcao pura. */
function _sub_headerScore(row) {
  var item = false, pdf = false;
  for (var c = 0; c < (row || []).length; c++) {
    var v = String(row[c] == null ? '' : row[c]).trim().toUpperCase();
    if (v === 'ITEM') item = true; else if (v === 'PDF') pdf = true;
  }
  return item ? (pdf ? 2 : 1) : 0;
}

/**
 * Indice (0-based) da linha de cabecalho dentro de um bloco: a primeira com "ITEM" e "PDF";
 * sem nenhuma assim, a primeira so com "ITEM". -1 se nenhuma tiver "ITEM". Funcao pura.
 * (Uma tabela acima do cabecalho com uma celula "ITEM" solta nao rouba o lugar.)
 */
function _sub_findHeaderIndex(rows) {
  var weak = -1;
  for (var r = 0; r < rows.length; r++) {
    var s = _sub_headerScore(rows[r]);
    if (s === 2) return r;
    if (s === 1 && weak < 0) weak = r;
  }
  return weak;
}

/** Guarda a linha do cabecalho no mapa sem virar "coluna" (nao enumeravel). */
function _sub_attachHeaderRow(map, headerRow) {
  Object.defineProperty(map, '_headerRow', { value: headerRow, enumerable: false });
  return map;
}

function _sub_getColumnMap(sheet) {
  var lastCol = sheet.getLastColumn();
  var lastRow = sheet.getLastRow();
  if (lastCol < 1 || lastRow < 1) return _sub_attachHeaderRow({}, 1);

  var cache = null, key = 'SUB_HDR_' + sheet.getSheetId();
  try { cache = CacheService.getDocumentCache(); } catch (e) { cache = null; }

  // 1) linha lembrada ("linha|nota"): ainda tem a mesma nota? (barato — o onEdit passa aqui sempre)
  var memo = cache ? String(cache.get(key) || '').split('|') : [];
  var known = Number(memo[0]) || 0, knownScore = Number(memo[1]) || 0;
  if (known >= 1 && known <= lastRow && knownScore > 0) {
    var one = sheet.getRange(known, 1, 1, lastCol).getValues();
    if (_sub_headerScore(one[0]) === knownScore) return _sub_attachHeaderRow(_sub_buildColumnMap(one[0]), known);
  }
  // aba SEM "ITEM" (5.COST.LIST, 3700 linhas) ja varrida com este tamanho: nao varre de novo
  // (o "mesmo item" passa por todas as abas a cada edicao)
  if (memo[0] === '0' && Number(memo[2]) === lastRow) {
    return _sub_attachHeaderRow(_sub_buildColumnMap(sheet.getRange(1, 1, 1, lastCol).getValues()[0]), 1);
  }

  // 2) varre a aba em blocos: para no 1o "ITEM"+"PDF"; "ITEM" solto so vale se nao houver outro
  var first = null, weakRow = 0, weakVals = null;
  var found = 0, foundVals = null;
  for (var start = 1; start <= lastRow && !found; start += _SUB_HEADER_BLOCK_ROWS) {
    var n = Math.min(_SUB_HEADER_BLOCK_ROWS, lastRow - start + 1);
    var rows = sheet.getRange(start, 1, n, lastCol).getValues();
    if (!first) first = rows[0];
    var idx = _sub_findHeaderIndex(rows);
    if (idx < 0) continue;
    if (_sub_headerScore(rows[idx]) === 2) { found = start + idx; foundVals = rows[idx]; }
    else if (!weakRow) { weakRow = start + idx; weakVals = rows[idx]; }
  }
  if (!found && weakRow) { found = weakRow; foundVals = weakVals; }
  if (!found) {
    if (cache) { try { cache.put(key, '0|0|' + lastRow, _SUB_HEADER_CACHE_SECS); } catch (e0) { /* sem cache */ } }
    return _sub_attachHeaderRow(_sub_buildColumnMap(first || []), 1);
  }

  if (cache) {
    try { cache.put(key, found + '|' + _sub_headerScore(foundVals), _SUB_HEADER_CACHE_SECS); }
    catch (e) { /* sem cache, segue */ }
  }
  return _sub_attachHeaderRow(_sub_buildColumnMap(foundVals), found);
}

/** Linha do cabecalho (1-based) de um mapa vindo de _sub_getColumnMap. */
function _sub_headerRow(colMap) {
  return (colMap && colMap._headerRow) || 1;
}

/** Primeira linha de dados (1-based) — a seguinte ao cabecalho. */
function _sub_dataStartRow(colMap) {
  return _sub_headerRow(colMap) + 1;
}

function _sub_requireColumns(colMap, requiredNames) {
  var missing = requiredNames.filter(function(name) { return !colMap[name]; });
  if (missing.length > 0) {
    throw new Error('Colunas obrigatórias não encontradas: ' + missing.join(', ') +
      ' (cabeçalho lido na linha ' + _sub_headerRow(colMap) + ').');
  }
}

if (typeof module !== 'undefined') {
  module.exports = {
    _sub_buildColumnMap: _sub_buildColumnMap,
    _sub_findHeaderIndex: _sub_findHeaderIndex,
    _sub_headerScore: _sub_headerScore,
    _sub_attachHeaderRow: _sub_attachHeaderRow,
    _sub_getColumnMap: _sub_getColumnMap,
    _sub_headerRow: _sub_headerRow,
    _sub_dataStartRow: _sub_dataStartRow
  };
}
