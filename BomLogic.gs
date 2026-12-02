/**
 * @fileoverview BOM — lógica pura (sem SpreadsheetApp): seções (fases) dentro do
 * relatório, observações por seção e lista de unidades por combinação.
 * Testada em Node por BomLogic.test.js (module.exports no fim do arquivo).
 *
 * Caso que originou (12/2026, MTN - Plumbing Fixtures, aba FIXTURES/ TYPE (MERGE);
 * modelo na aba Sheet10):
 * - um relatório por tipologia (TYPE + STAGE), com um bloco por fase empilhado;
 * - PHASE vem como "PHASE 1, FINAL" (dropdown de seleção múltipla) → o item entra
 *   no bloco de cada fase listada;
 * - item em mais de uma fase ganha observação por fase (ex.: SHOWER TRIM →
 *   PHASE 1 "(NO SHOWER HEADS)", FINAL "ONLY SHOWER HEADS");
 * - o cabeçalho lista as unidades da tipologia (aba UNITS, tabela pura).
 */

var BOM_LOGIC_DELIMITER = '|||';

/**
 * Valores de uma célula com vários valores separados por vírgula: aparados, sem
 * vazios e sem repetição (maiúsculas/minúsculas iguais). Célula vazia → [''].
 * @param {*} value
 * @returns {string[]}
 */
function bom_splitValues(value) {
  var text = String(value === null || value === undefined ? '' : value).trim();
  var seen = {};
  var parts = [];
  text.split(',').forEach(function(p) {
    var t = p.trim();
    if (t === '' || seen[t.toUpperCase()]) return;
    seen[t.toUpperCase()] = true;
    parts.push(t);
  });
  return parts.length ? parts : [''];
}

/**
 * Regras de observação automática, uma por linha: "TRECHO | SEÇÃO | OBSERVAÇÃO".
 * Linhas vazias, começadas por "#" ou incompletas são ignoradas.
 * @param {string} text
 * @returns {Array<{match: string, section: string, obs: string}>}
 */
function bom_parseObsRules(text) {
  return String(text || '').split(/\r?\n/).map(function(line) {
    var t = line.trim();
    if (!t || t.charAt(0) === '#') return null;
    var parts = t.split('|').map(function(p) { return p.trim(); });
    if (parts.length < 3 || !parts[0] || !parts[1] || !parts[2]) return null;
    return { match: parts[0], section: parts[1], obs: parts.slice(2).join(' | ') };
  }).filter(Boolean);
}

/**
 * Observação de um item numa seção.
 *
 * Texto livre (coluna de observação da fonte): trechos separados por ";". Um trecho
 * "SEÇÃO: texto", em que SEÇÃO é uma das seções da própria linha, só vale para ela;
 * qualquer outro trecho vale para todas.
 *
 * Regra automática: só com o item em MAIS DE UMA seção, a descrição contendo o trecho
 * da regra e a seção sendo a da regra.
 *
 * @param {Object} p
 * @param {string} p.manual - texto da coluna de observação
 * @param {string} p.description - descrição do item (onde a regra procura o trecho)
 * @param {string} p.section - seção corrente ('' = relatório sem seções)
 * @param {string[]} p.rowSections - todas as seções da linha
 * @param {Array} p.rules - saída de bom_parseObsRules
 * @returns {string}
 */
function bom_observationFor(p) {
  var up = function(s) { return String(s === null || s === undefined ? '' : s).trim().toUpperCase(); };
  var section = up(p.section);
  var rowSections = (p.rowSections || []).map(up).filter(Boolean);
  var out = [];
  var add = function(s) {
    var t = String(s || '').trim();
    if (t && out.map(up).indexOf(up(t)) === -1) out.push(t);
  };

  String(p.manual === null || p.manual === undefined ? '' : p.manual).split(';').forEach(function(seg) {
    var t = seg.trim();
    if (!t) return;
    var m = t.match(/^([^:]+):(.*)$/);
    if (m && rowSections.indexOf(up(m[1])) !== -1) {
      if (up(m[1]) === section) add(m[2]);
      return;
    }
    add(t);
  });

  if (rowSections.length > 1) {
    var desc = up(p.description);
    (p.rules || []).forEach(function(r) {
      if (desc.indexOf(up(r.match)) !== -1 && up(r.section) === section) add(r.obs);
    });
  }
  return out.join('; ');
}

/**
 * Seções de uma linha, cada uma com a sua observação.
 * @param {Object} p
 * @param {*} p.sectionRaw - célula da coluna de seção ("PHASE 1, FINAL")
 * @param {*} p.manual
 * @param {*} p.description
 * @param {Array} p.rules
 * @param {Object<string, boolean>|null} p.allowed - filtro de exclusão da coluna de
 *        seção (chaves em minúsculas); seção vazia nunca é excluída
 * @returns {Array<{section: string, obs: string}>}
 */
function bom_sectionsFor(p) {
  var all = bom_splitValues(p.sectionRaw);
  var rowSections = all.filter(function(s) { return s !== ''; });
  return all
    .filter(function(s) { return !p.allowed || s === '' || p.allowed[s.toLowerCase()]; })
    .map(function(s) {
      return {
        section: s,
        obs: bom_observationFor({
          manual: p.manual, description: p.description, section: s,
          rowSections: rowSections, rules: p.rules
        })
      };
    });
}

/**
 * Ordem das seções: primeiro as de orderList (ex.: itens do dropdown da coluna, na
 * ordem da validação de dados), depois as demais em ordem natural; a vazia por último.
 * @param {string[]} sections
 * @param {string[]} orderList
 * @returns {string[]}
 */
function bom_orderSections(sections, orderList) {
  var order = (orderList || []).map(function(s) { return String(s).trim().toUpperCase(); }).filter(Boolean);
  var rank = function(s) {
    if (s === '') return 1e9;
    var i = order.indexOf(s.toUpperCase());
    return i === -1 ? order.length : i;
  };
  return sections.slice().sort(function(a, b) {
    var d = rank(a) - rank(b);
    return d !== 0 ? d : a.localeCompare(b, undefined, { numeric: true });
  });
}

/**
 * Índice de unidades: chave (valores dos níveis mapeados) → lista de IDs.
 * @param {Array<Array>} unitRows - linhas de dados da aba de unidades (sem cabeçalho)
 * @param {number} idIdx - índice 0-based da coluna do ID da unidade
 * @param {number[]} levelIdx - por nível de grupo: índice 0-based na aba de unidades,
 *                              ou -1 se o nível não é mapeado
 * @returns {Object<string, string[]>} IDs únicos em ordem natural
 */
function bom_buildUnitsIndex(unitRows, idIdx, levelIdx) {
  var sets = {};
  unitRows.forEach(function(row) {
    var id = String(row[idIdx] === null || row[idIdx] === undefined ? '' : row[idIdx]).trim();
    if (!id) return;
    var key = bom_unitsKey(levelIdx.map(function(idx) { return idx >= 0 ? row[idx] : null; }), levelIdx);
    if (key === null) return;
    (sets[key] = sets[key] || {})[id] = true;
  });
  var index = {};
  Object.keys(sets).forEach(function(k) {
    index[k] = Object.keys(sets[k]).sort(function(a, b) {
      return a.localeCompare(b, undefined, { numeric: true });
    });
  });
  return index;
}

/**
 * Chave de busca de unidades a partir dos valores por nível (só níveis mapeados,
 * maiúsculas e aparados). null se algum nível mapeado está vazio.
 * @param {Array} values - um valor por nível de grupo
 * @param {number[]} levelIdx - mapeamento (-1 = nível ignorado)
 * @returns {string|null}
 */
function bom_unitsKey(values, levelIdx) {
  var parts = [];
  for (var i = 0; i < levelIdx.length; i++) {
    if (levelIdx[i] < 0) continue;
    var v = String(values[i] === null || values[i] === undefined ? '' : values[i]).trim().toUpperCase();
    if (!v) return null;
    parts.push(v);
  }
  return parts.join(BOM_LOGIC_DELIMITER);
}

/**
 * Soma itens iguais e ordena. Linha de entrada:
 * [c1, c2, c3, c4, qty, obs, sortValue]. Item igual = mesmas c1..c4 e mesma obs
 * (o mesmo UPC com observações diferentes fica em linhas separadas).
 * @param {Array<Array>} data
 * @param {string} sortOrder - 'asc' | 'desc'
 * @returns {Array<Array>} linhas [c1, c2, c3, c4, qty, obs]
 */
function bom_groupAndSum(data, sortOrder) {
  var grouped = {};
  var order = [];
  data.forEach(function(row) {
    var key = [row[0], row[1], row[2], row[3], row[5]].join(BOM_LOGIC_DELIMITER);
    if (grouped[key]) {
      grouped[key][4] += row[4];
    } else {
      grouped[key] = row.slice();
      order.push(key);
    }
  });

  var isEmpty = function(v) { return v === null || v === undefined || String(v).trim() === ''; };
  var isNum = function(v) {
    if (typeof v === 'number') return isFinite(v);
    var t = String(v).trim();
    return t !== '' && isFinite(Number(t));
  };
  var direction = sortOrder === 'desc' ? -1 : 1;
  var rows = order.map(function(k) { return grouped[k]; });
  rows.sort(function(a, b) {
    var va = a[6], vb = b[6];
    if (isEmpty(va) && isEmpty(vb)) return 0;
    if (isEmpty(va)) return 1;
    if (isEmpty(vb)) return -1;
    if (isNum(va) && isNum(vb)) return (Number(va) - Number(vb)) * direction;
    return String(va).localeCompare(String(vb), undefined, { numeric: true }) * direction;
  });
  return rows.map(function(r) { return r.slice(0, 6); });
}

/**
 * Agrupa as linhas de um relatório por seção, ordena as seções e soma cada uma.
 * Linha de entrada: [c1, c2, c3, c4, qty, obs, sortValue, section].
 * @returns {Array<{title: string, rows: Array<Array>}>}
 */
function bom_buildSectionTables(data, sortOrder, orderList) {
  var buckets = {};
  data.forEach(function(r) {
    var s = r[7] === null || r[7] === undefined ? '' : String(r[7]);
    (buckets[s] = buckets[s] || []).push(r);
  });
  return bom_orderSections(Object.keys(buckets), orderList).map(function(s) {
    return { title: s, rows: bom_groupAndSum(buckets[s], sortOrder) };
  });
}

/**
 * Coluna da aba de unidades que corresponde a um nível de agrupamento, pelos VALORES
 * (não pelo nome): a que contém mais valores do nível. Ex.: TYPE (A1, A2…) casa com
 * "UNIT TYPE (NS)" e não com "UNIT TYPE" ("A2 - L"). Empate: a mais à esquerda.
 * @param {Array} levelValues - valores do nível na aba fonte
 * @param {Array<{label: string, values: Array}>} candidates - colunas da aba de unidades
 * @param {number} [minShare=0.5] - fração mínima dos valores do nível encontrada
 * @returns {string} label da coluna, ou '' se nenhuma passa do mínimo
 */
function bom_bestColumnByValues(levelValues, candidates, minShare) {
  var norm = function(v) { return String(v === null || v === undefined ? '' : v).trim().toUpperCase(); };
  var target = {};
  levelValues.forEach(function(v) { var n = norm(v); if (n) target[n] = true; });
  var total = Object.keys(target).length;
  if (!total) return '';
  var best = '', bestScore = 0;
  candidates.forEach(function(c) {
    var seen = {}, hits = 0;
    c.values.forEach(function(v) {
      var n = norm(v);
      if (n && target[n] && !seen[n]) { seen[n] = true; hits++; }
    });
    if (hits > bestScore) { bestScore = hits; best = c.label; }
  });
  return bestScore / total >= (minShare === undefined ? 0.5 : minShare) ? best : '';
}

/**
 * Junta prefixo e sufixo do KOJO com UM ponto ("MTN.B1067." + "A2" → "MTN.B1067.A2").
 */
function bom_joinKojo(prefix, suffix) {
  var p = String(prefix || '').trim().replace(/\.+$/, '');
  var s = String(suffix || '').trim().replace(/^\.+/, '');
  return p ? (s ? p + '.' + s : p) : s;
}

/**
 * Sufixo KOJO a partir de um modelo. Tokens (maiúsculas ou minúsculas):
 * {N1} {N2} {N3} = valores dos níveis; {UNITS} = unidades; {FLOORS} = andares únicos
 * dessas unidades (ordem natural); {COUNT} = quantas unidades. Token desconhecido fica
 * como está. Separadores repetidos/sobrando ("A2..", ".A2") são limpos.
 * @param {string} template
 * @param {{levels: string[], units: string[], floors: Array}} data
 * @param {string} [listSep='-'] - separador de {UNITS} e {FLOORS}
 * @returns {string}
 */
function bom_applySuffixTemplate(template, data, listSep) {
  var sep = listSep === undefined || listSep === null || listSep === '' ? '-' : String(listSep);
  var uniqSorted = function(arr) {
    var seen = {}, out = [];
    (arr || []).forEach(function(v) {
      var t = String(v === null || v === undefined ? '' : v).trim();
      if (t && !seen[t]) { seen[t] = true; out.push(t); }
    });
    return out.sort(function(a, b) { return a.localeCompare(b, undefined, { numeric: true }); });
  };
  var levels = data.levels || [];
  var units = uniqSorted(data.units);
  var map = {
    N1: levels[0] || '', N2: levels[1] || '', N3: levels[2] || '',
    UNITS: units.join(sep), FLOORS: uniqSorted(data.floors).join(sep), COUNT: String(units.length)
  };
  var out = String(template || '').replace(/\{([A-Za-z0-9]+)\}/g, function(all, key) {
    var k = key.toUpperCase();
    return Object.prototype.hasOwnProperty.call(map, k) ? map[k] : all;
  });
  return out.replace(/\.{2,}/g, '.').replace(/^[.\-_ ]+|[.\-_ ]+$/g, '').trim();
}

/**
 * Código KOJO: 6 segmentos nesta ordem, separados por ponto:
 * OBRA.TRADE.TASK.ORIGIN.BUILDING.LOCATION (ex.: PH3.FRM.TMP.FAC.0.UNT).
 * Cópia fixa da aba "Cod. Kojo" da planilha PARAMETROS DO PROJETO, lida em 02/12/2026
 * (decisão do Thiago: cópia no código; mudança na planilha = atualizar aqui + deploy).
 * A 3ª coluna "Cod" da planilha (X, 05., 22.…) NÃO entra no código.
 * "0" é código válido (NÃO INDICADO / NA) e entra no código final.
 */
var BOM_KOJO_SEGMENTS = [
  { key: 'OBRA', label: 'OBRA', items: [
    ['PHASE 3', 'PH3'], ['MAGIC VILLAGE', 'MVT'], ['HOMESTEAD GARDENS', 'HG1'], ['SAXUM', 'SXM'],
    ['PRINCETON GATEWAYS PH1', 'PY1'], ['PRINCETON GATEWAYS PH2', 'PY2'], ['FASANO', 'FAS'],
    ['IQ LUX', 'CIQ'], ['MOTION', 'MTN'], ['VISIONS', 'VBS']] },
  { key: 'TRADE', label: 'TRADE', items: [
    ['FRAMING', 'FRM'], ['INSULATION', 'INS'], ['DRYWALL', 'DWL'], ['PLUMBING', 'PLB'],
    ['MECHANICAL', 'MEC'], ['ELECTRICAL', 'ELE']] },
  { key: 'TASK', label: 'TASK', items: [
    ['TEMPORARY FOR CONSTRUCTION', 'TMP'], ['UNDERGROUND', 'UDG'], ['SHELL', 'SHL'],
    ['ROUGH', 'RGH'], ['FINISH', 'FIN'], ['FINAL CONNECTION', 'FNC']] },
  { key: 'ORIGIN', label: 'ORIGIN', items: [['FACTORY', 'FAC'], ['JOB SITE', 'JS']] },
  { key: 'BUILDING', label: 'BUILDING', items: [
    ['NÃO INDICADO', '0'], ['PARKING GARAGE', 'PG'], ['CLUB HOUSE', 'CH'], ['1ST FLOOR', 'F1'],
    ['2ND FLOOR', 'F2'], ['3RD FLOOR', 'F3'], ['4TH FLOOR', 'F4']] },
  { key: 'LOCATION', label: 'LOCATION', items: [
    ['UNITS', 'UNT'], ['COMMON AREAS', 'CA'], ['CONTINGENCY', 'CTG'], ['CONSUMABLES', 'CNS'],
    ['SITE', 'SIT'], ['NA', '0']] }
];

/**
 * Limpa um código de segmento: maiúsculas, sem espaços e sem pontos nas pontas
 * (código digitado em "Outro…" não pode quebrar a separação por ponto).
 */
function bom_cleanKojoCode(code) {
  return String(code === null || code === undefined ? '' : code)
    .toUpperCase().replace(/\s+/g, '').replace(/\.{2,}/g, '.').replace(/^\.+|\.+$/g, '');
}

/**
 * Prefixo KOJO a partir dos códigos escolhidos por segmento. Segmento vazio é
 * omitido (sem ponto duplo), igual ao TEXTJOIN da planilha. Sem ponto no final.
 * @param {Object<string, string>} codes - { OBRA: 'MTN', TRADE: 'PLB', ... }
 * @returns {string}
 */
function bom_buildKojoPrefix(codes) {
  var c = codes || {};
  return BOM_KOJO_SEGMENTS.map(function(seg) { return bom_cleanKojoCode(c[seg.key]); })
    .filter(function(v) { return v !== ''; })
    .join('.');
}

/**
 * Converte um prefixo antigo (texto livre, ex.: "MTN.PLB.FIN.JS.B1067.") em códigos por
 * segmento, pela POSIÇÃO: 1º pedaço = OBRA, 2º = TRADE… Pedaço fora da tabela fica
 * como código livre ("Outro…"). Pedaços além do 6º vão juntos no último segmento
 * ("RSR.F2" em LOCATION), para o prefixo montado sair igual ao antigo.
 * @param {string} prefix
 * @returns {Object<string, string>}
 */
function bom_parseKojoPrefix(prefix) {
  var parts = String(prefix || '').split('.').map(bom_cleanKojoCode).filter(function(p) { return p !== ''; });
  var out = {};
  var n = BOM_KOJO_SEGMENTS.length;
  BOM_KOJO_SEGMENTS.forEach(function(seg, i) {
    var v = i === n - 1 ? parts.slice(i).join('.') : parts[i];
    if (v !== undefined && v !== '') out[seg.key] = v;
  });
  return out;
}

/**
 * Nome da aba de um relatório BOM: "BOM-<TASK>-<sufixo>" (ex.: BOM-FIN-A2.514), para as
 * abas geradas ficarem juntas e fáceis de achar. Sem TASK: "BOM-<sufixo>". Sufixo que já
 * começa com "BOM-" não ganha o prefixo de novo.
 * @param {string} task - código do segmento TASK (FIN, RGH…)
 * @param {string} suffix - sufixo KOJO da combinação
 * @returns {string} nome ainda sem a limpeza de caracteres proibidos
 */
function bom_reportSheetName(task, suffix) {
  var s = String(suffix || '').trim();
  if (!s) return '';
  if (/^BOM-/i.test(s)) return s;
  var t = bom_cleanKojoCode(task);
  return 'BOM-' + (t ? t + '-' : '') + s;
}

if (typeof module !== 'undefined') {
  module.exports = {
    BOM_LOGIC_DELIMITER: BOM_LOGIC_DELIMITER,
    bom_splitValues: bom_splitValues,
    bom_parseObsRules: bom_parseObsRules,
    bom_observationFor: bom_observationFor,
    bom_sectionsFor: bom_sectionsFor,
    bom_orderSections: bom_orderSections,
    bom_buildUnitsIndex: bom_buildUnitsIndex,
    bom_unitsKey: bom_unitsKey,
    bom_groupAndSum: bom_groupAndSum,
    bom_buildSectionTables: bom_buildSectionTables,
    bom_bestColumnByValues: bom_bestColumnByValues,
    bom_joinKojo: bom_joinKojo,
    bom_applySuffixTemplate: bom_applySuffixTemplate,
    BOM_KOJO_SEGMENTS: BOM_KOJO_SEGMENTS,
    bom_cleanKojoCode: bom_cleanKojoCode,
    bom_buildKojoPrefix: bom_buildKojoPrefix,
    bom_parseKojoPrefix: bom_parseKojoPrefix,
    bom_reportSheetName: bom_reportSheetName
  };
}
