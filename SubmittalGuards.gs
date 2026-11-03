/**
 * @fileoverview Guards que impedem a automacao de mexer em itens consolidados.
 * Funcoes puras (sem chamada de servico) — testaveis via node.
 *
 * Duas camadas de trava, checadas por linha antes de autofill/ingestao:
 *   - STATUS: linha congela quando STATUS sai de "NOT COMMITTED" (consolidado).
 *   - HOLD:   coluna opcional (checkbox/marca) que congela a linha manualmente.
 */

/**
 * STATUS que congela a linha: preenchido E diferente de "NOT COMMITTED".
 * Vazio = linha nova/ativa (nao congela). Serve tanto pra abas de obra quanto,
 * conceitualmente, pra qualquer linha com coluna STATUS.
 */
function _sub_isFrozenStatus(statusValue) {
  var s = String(statusValue == null ? '' : statusValue).trim().toUpperCase();
  if (!s) return false;                 // vazio = ativo (linha em construcao)
  return s !== SUBMITTAL_CFG.STATUS_FILTER; // != 'NOT COMMITTED' => consolidado
}

/**
 * Valor de HOLD que congela a linha. Aceita checkbox (true), 'TRUE', 'X', 'HOLD',
 * 'SIM', 'YES', '1'. Qualquer outra coisa (vazio, 'FALSE', 'NAO') = nao congela.
 */
function _sub_isHeldValue(v) {
  if (v === true) return true;
  var s = String(v == null ? '' : v).trim().toUpperCase();
  return s === 'TRUE' || s === 'X' || s === 'HOLD' || s === 'SIM' || s === 'YES' || s === '1';
}

if (typeof module !== 'undefined') {
  // STATUS_FILTER usado por _sub_isFrozenStatus — o node nao tem SUBMITTAL_CFG,
  // entao o teste injeta um stub global antes de exigir este modulo.
  module.exports = { _sub_isFrozenStatus: _sub_isFrozenStatus, _sub_isHeldValue: _sub_isHeldValue };
}
