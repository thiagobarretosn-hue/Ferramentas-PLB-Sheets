/**
 * @fileoverview Código KOJO — escolha dos 6 segmentos COMPARTILHADA entre BOM e Request.
 * @version 1.0.0 (12/2026)
 *
 * As tabelas (OBRA, TRADE, TASK, ORIGIN, BUILDING, LOCATION) e a regra de montagem
 * ficam em BomLogic.gs (BOM_KOJO_SEGMENTS, bom_buildKojoPrefix — testadas em Node).
 * Aqui só a persistência: um JSON nas DocumentProperties da planilha, lido e gravado
 * pelas duas sidebars (mudou num, muda no outro).
 */

const KOJO_SHARED_PROP = 'KOJO_SEGMENTS_SHARED_V1';

/**
 * Segmentos escolhidos nesta planilha.
 * @returns {Object<string, string>} { OBRA: 'MTN', TRADE: 'PLB', ... } ({} se nunca salvo)
 */
function getSharedKojoSegments() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(KOJO_SHARED_PROP);
    const obj = raw ? JSON.parse(raw) : {};
    return obj && typeof obj === 'object' ? obj : {};
  } catch (e) {
    console.warn('[KOJO] leitura: ' + e.message);
    return {};
  }
}

/**
 * Grava os segmentos (só chaves conhecidas, códigos limpos).
 * @param {Object<string, string>} codes
 * @returns {{success: boolean, prefix?: string, message?: string}}
 */
function saveSharedKojoSegments(codes) {
  try {
    const clean = {};
    BOM_KOJO_SEGMENTS.forEach(seg => {
      const c = bom_cleanKojoCode((codes || {})[seg.key]);
      if (c) clean[seg.key] = c;
    });
    PropertiesService.getDocumentProperties().setProperty(KOJO_SHARED_PROP, JSON.stringify(clean));
    return { success: true, prefix: bom_buildKojoPrefix(clean) };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/** Tabelas + escolha atual, para as sidebars montarem os seletores. */
function getKojoSegmentsInit() {
  return { tables: BOM_KOJO_SEGMENTS, codes: getSharedKojoSegments() };
}
