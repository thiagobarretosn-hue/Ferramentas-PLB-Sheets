/**
 * @fileoverview Cores das linhas — regras puras (sem servico), testaveis via node.
 *
 * Abordagem v2 (21/10/2026): FORMATACAO CONDICIONAL mantida pelo script, nao fundo
 * pintado celula a celula. Uma regra por combinacao de valores das colunas de grupo.
 * A cor de cada combinacao fica gravada (mesmo valor = mesma cor, sempre) e vem de uma
 * paleta fixa e contrastante — nada de sorteio.
 *
 * Regras do script sao reconhecidas pela marca N("CORES-PLB") na formula: o
 * "reconstruir" so mexe nelas; regras criadas a mao ficam.
 */

var _CC_MARK = 'N("CORES-PLB")';

/**
 * Sequencia de cores: tom em passo de angulo aureo (137,5°) — cada novo tom cai longe dos
 * anteriores — com brilho alternado (88% / 84%) para vizinhos contrastarem mais.
 * 22/10/2026: clareada (era 80/72 — pesada na planilha inteira; o usuario repintou tudo
 * perto de luz 90%). Parametros por busca: maior separacao entre os 16 primeiros tons
 * nessa faixa de luz (distancia RGB minima 20; a paleta clara do Google dava 13).
 * Sem sorteio: o i-esimo grupo tem sempre a mesma cor. O botao "sortear" so muda o tom
 * inicial (hue0) — a separacao entre as cores continua a mesma.
 */
var _CC_SAT = 100, _CC_LIGHT = [88, 84], _CC_HUE0 = 25;

function _cc_hslToHex(h, s, l) {
  s /= 100; l /= 100;
  var k = function(n) { return (n + h / 30) % 12; };
  var a = s * Math.min(l, 1 - l);
  var f = function(n) { return l - a * Math.max(-1, Math.min(k(n) - 3, Math.min(9 - k(n), 1))); };
  var hex = function(x) { var v = Math.round(x * 255).toString(16); return v.length === 1 ? '0' + v : v; };
  return '#' + hex(f(0)) + hex(f(8)) + hex(f(4));
}

/** Cor do i-esimo grupo da sequencia (hue0 opcional: tom inicial, para sortear). */
function _cc_colorForIndex(i, hue0) {
  var h0 = hue0 == null ? _CC_HUE0 : hue0;
  return _cc_hslToHex((i * 137.508 + h0) % 360, _CC_SAT, _CC_LIGHT[i % 2]);
}

/**
 * Sorteio: cores novas para TODAS as chaves, na mesma sequencia aurea a partir de um tom
 * inicial aleatorio — muda o visual sem perder a separacao entre grupos.
 * @param {string[]} keys
 * @param {number} rnd - numero em [0, 1) (Math.random() no servidor; fixo no teste)
 * @returns {Object} {chave: '#hex'}
 */
function _cc_shuffleColors(keys, rnd) {
  var hue0 = Math.floor(rnd * 360);
  var out = {};
  (keys || []).forEach(function(k, i) { if (k) out[k] = _cc_colorForIndex(i, hue0); });
  return out;
}

/** Os 16 primeiros tons (para teste e para a sidebar mostrar). */
var _CC_PALETTE = [];
for (var _cci = 0; _cci < 16; _cci++) _CC_PALETTE.push(_cc_colorForIndex(_cci));

/** Chave da combinacao: valores aparados unidos por " · "; '' se algum estiver vazio. */
function _cc_keyOf(values) {
  var parts = [];
  for (var i = 0; i < values.length; i++) {
    var v = String(values[i] == null ? '' : values[i]).trim();
    if (!v) return '';
    parts.push(v);
  }
  return parts.join(' · ');
}

/**
 * Da cor as chaves que ainda nao tem. Usa a primeira cor da sequencia que ninguem esta
 * usando — apagar um grupo nao faz o proximo repetir a cor de outro.
 * @returns {{colors: Object, added: string[]}} colors = mapa novo (o original nao muda)
 */
function _cc_assignColors(colors, keys) {
  var out = {};
  Object.keys(colors || {}).forEach(function(k) { out[k] = colors[k]; });
  var used = {};
  Object.keys(out).forEach(function(k) { used[String(out[k]).toLowerCase()] = true; });
  var added = [];
  var next = 0;
  (keys || []).forEach(function(k) {
    if (!k || out[k]) return;
    while (used[_cc_colorForIndex(next).toLowerCase()]) next++;
    out[k] = _cc_colorForIndex(next);
    used[out[k].toLowerCase()] = true;
    added.push(k);
  });
  return { colors: out, added: added };
}

/** Texto para dentro de uma string de formula do Sheets (aspas dobradas). */
function _cc_quote(s) {
  return '"' + String(s).replace(/"/g, '""') + '"';
}

/**
 * Formula da regra condicional de UMA combinacao, relativa a primeira linha do intervalo.
 * Compara como texto aparado — numero (101) e texto ("101") casam igual.
 * @param {string[]} colLetters - letras das colunas de grupo (ex.: ['E', 'D'])
 * @param {string} key - chave da combinacao (_cc_keyOf)
 * @param {number} firstRow - primeira linha do intervalo da regra
 */
function _cc_ruleFormula(colLetters, key, firstRow) {
  var values = String(key).split(' · ');
  var conds = colLetters.map(function(L, i) {
    return 'TRIM(TO_TEXT($' + L + firstRow + '))=' + _cc_quote(values[i]);
  });
  // 1 coluna entre parenteses: no Sheets o + vem antes do =, e A="X"+N(..) virava A=("X"+0) -> #VALUE!
  var test = conds.length === 1 ? '(' + conds[0] + ')' : 'AND(' + conds.join(',') + ')';
  return '=' + test + '+' + _CC_MARK; // N("...") vale 0: so marca a regra como do script
}

/** True se a formula e de uma regra criada por este script. */
function _cc_isManagedFormula(formula) {
  var f = String(formula || '');
  // CORES-SUBMITTAL: regras criadas quando o Submittal era outro repositorio (ate 03/11/2026)
  return f.indexOf(_CC_MARK) >= 0 || f.indexOf('N("CORES-SUBMITTAL")') >= 0;
}

if (typeof module !== 'undefined') {
  module.exports = {
    _CC_PALETTE: _CC_PALETTE,
    _cc_colorForIndex: _cc_colorForIndex,
    _cc_shuffleColors: _cc_shuffleColors,
    _cc_keyOf: _cc_keyOf,
    _cc_assignColors: _cc_assignColors,
    _cc_ruleFormula: _cc_ruleFormula,
    _cc_isManagedFormula: _cc_isManagedFormula,
    _cc_hslToHex: _cc_hslToHex
  };
}
