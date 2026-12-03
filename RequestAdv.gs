/**
 * @fileoverview Request Avançado — requests em lote, divididos por uma coluna da aba de
 * unidades (ex.: um request por ANDAR), num diálogo largo (RequestAdvDialog.html).
 * @version 1.0.0 (12/2026)
 *
 * A aba de itens (ex.: FIXTURES/ TYPE (MERGE)) tem uma linha por tipo de unidade, sem andar.
 * Ela é ligada à aba de unidades (UNITS) pelas colunas em comum (TYPE + STAGE); a quantidade
 * de cada item no andar = QTD por unidade × unidades daquele tipo no andar
 * (RequestAdvLogic.gs, testada em Node).
 *
 * Saída, escolhida na hora: uma aba com um bloco por divisão (cada bloco com cabeçalho,
 * UNITS e tabela próprios) ou uma aba REQUEST-<KOJO> por divisão. Formatação, regras de
 * arredondamento e larguras são as do Gerador de Request (Request.gs).
 * O Gerador de Request simples continua igual.
 */

const REQADV_CONFIG = {
  SETTINGS_KEY: 'REQUEST_ADV_SETTINGS_V1',
  HEADER_LABELS: ['PROJECT:', 'REQUEST:', 'BOM KOJO:', 'ENG.:', 'VERSION:', 'LAST UPDATE:', 'GENERATED FROM:', 'UNITS:'],
  TABLE_HEADER: ['QTY (ROUND UP)', 'UOM', 'DESC', 'UPC', 'QTY', 'ROUND UP'],
  HEADER_BG: '#d9d9d9',     // cabeçalho do bloco inteiro em cinza (modelo do Thiago, 12/2026)
  SEPARATOR_BG: '#434343',  // faixa escura no fim de cada bloco: onde um termina e o outro começa
  GEN_FROM_MAX: 60,         // GENERATED FROM resumido
  UNITS_CHARS_PER_LINE: 85  // para a altura da linha UNITS (B:F mesclado)
};

const RequestAdvConfigService = {
  _svc: null,
  _store: function() {
    if (!this._svc) this._svc = SharedConfig_createDocConfigService(REQADV_CONFIG.SETTINGS_KEY, RequestAdvConfigService._defaults);
    return this._svc;
  },
  _defaults: function() {
    return {
      sourceSheet: '', colDesc: '', colUpc: '', colUom: '', colQty: '',
      linkSrc: ['', ''], unitsSheet: '', unitsId: '', linkUnits: ['', ''], splitCol: '',
      filterCol: '', filterValues: [], filterText: '',
      project: '', engineer: '', version: '01', requisitionNum: '', needBy: '',
      tplRequest: '', tplSuffix: '', listSep: '-',
      outputMode: 'one', batchSheetName: '',
      kojoSegments: {}
    };
  },
  get: function() { return this._store().getAll(); },
  save: function(cfg) { return this._store().saveAll(cfg); }
};

// ============================================================================
// ENTRY POINT
// ============================================================================

function openRequestAdvanced() {
  const html = HtmlService.createTemplateFromFile('RequestAdvDialog').evaluate()
    .setWidth(1180).setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, '📋 Request Avançado — em lote, por andar');
}

// ============================================================================
// DADOS PARA O DIÁLOGO
// ============================================================================

function _reqadv_labels(sheet) {
  return sheet ? SharedUtils_getColumnLabelsFromSheet(sheet, 'Col') : [];
}

function _reqadv_header(label) {
  return String(label || '').replace(/^[A-Z]+\s*-\s*/, '').trim().toUpperCase();
}

function _reqadv_find(labels, regexes, exclude) {
  for (let i = 0; i < regexes.length; i++) {
    const hit = labels.find(l => regexes[i].test(_reqadv_header(l)) && !(exclude && exclude.test(_reqadv_header(l))));
    if (hit) return hit;
  }
  return '';
}

/** Colunas da aba de itens + sugestões pelo nome do cabeçalho. */
function getRequestAdvSourceColumns(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const labels = _reqadv_labels(sheet);
  return {
    columns: labels,
    auto: {
      colDesc: _reqadv_find(labels, [/^DESC(RIPTION)?$/, /^ITEM$/, /DESC/, /MATERIAL/]),
      colUpc: _reqadv_find(labels, [/^UPC$/, /UPC/, /PART/]),
      colUom: _reqadv_find(labels, [/^UOM$/, /^UM$/, /UOM/]),
      colQty: _reqadv_find(labels, [/^(QTD|QTY|QUANTITY)$/, /QTD|QTY|QUANT/], /TOTAL|QTT|TYPE/),
      linkSrc: [_reqadv_find(labels, [/^TYPE$/, /UNIT TYPE/, /TYPE/], /QTT|QTY/), _reqadv_find(labels, [/^STAGE$/, /STAGE/])],
      filterCol: _reqadv_find(labels, [/^FOLDER$/, /FOLDER/, /^TRADE$/, /CATEGORY|SYSTEM/])
    }
  };
}

/**
 * Colunas da aba de unidades + ligação automática: ID pelo nome; cada coluna de vínculo
 * pelos VALORES (bom_bestColumnByValues: TYPE casa com "UNIT TYPE (NS)"); divisão pelo nome
 * (FLOOR/ANDAR/PAVIMENTO/LEVEL).
 */
function getRequestAdvUnitsColumns(unitsSheetName, sourceSheetName, linkSrc) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const units = ss.getSheetByName(unitsSheetName);
  const source = ss.getSheetByName(sourceSheetName);
  const labels = _reqadv_labels(units);
  const out = { columns: labels, auto: { unitsId: '', linkUnits: (linkSrc || []).map(() => ''), splitCol: '' } };
  if (!units || units.getLastRow() < 2) return out;

  out.auto.unitsId = _reqadv_find(labels, [/UNIT\s*(ID|#)/, /(^|\W)ID($|\W)/]) || labels[0] || '';
  out.auto.splitCol = _reqadv_find(labels, [/^FLOOR$/, /FLOOR|ANDAR|PAVIMENTO/, /^LEVEL$/]);
  const data = units.getRange(2, 1, units.getLastRow() - 1, labels.length).getValues();
  const candidates = labels.map((label, i) => ({ label: label, values: data.map(r => r[i]) }))
    .filter(c => c.label !== out.auto.unitsId && c.label !== out.auto.splitCol);
  out.auto.linkUnits = (linkSrc || []).map(col => {
    const idx = col && source ? _req_getColumnIndex(col) : -1;
    return idx < 1 ? '' : bom_bestColumnByValues(getUniqueColumnValues(source, idx), candidates);
  });
  return out;
}

/** Valores de uma coluna (células com vários valores separadas) — filtro por coluna. */
function getRequestAdvColumnValues(sheetName, colLabel) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const idx = _req_getColumnIndex(colLabel);
  if (!sheet || idx < 1) return [];
  return getUniqueColumnValues(sheet, idx, true).map(String);
}

function getRequestAdvInit() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = RequestAdvConfigService.get();
  // Cabeçalho herda do Gerador de Request (e o ENG. do BOM) na primeira vez
  const simple = RequestConfigService.get();
  if (!cfg.project) cfg.project = simple.project || '';
  if (!cfg.engineer) cfg.engineer = simple.engineer || '';
  if (!cfg.engineer) {
    try { cfg.engineer = JSON.parse(PropertiesService.getDocumentProperties().getProperty('BOM_SETTINGS_V3') || '{}')['Engenheiro'] || ''; } catch (e) {}
  }
  if (!cfg.sourceSheet && simple.sourceSheet) cfg.sourceSheet = simple.sourceSheet;
  if (!cfg.unitsSheet) {
    const bomUnits = (function() {
      try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty('BOM_SETTINGS_V3') || '{}')[BOM_CONFIG.KEYS.UNITS_SHEET] || ''; } catch (e) { return ''; }
    })();
    cfg.unitsSheet = bomUnits || (ss.getSheetByName('UNITS') ? 'UNITS' : '');
  }
  return {
    allSheets: ss.getSheets().map(s => s.getName()),
    config: cfg,
    kojoSegments: BOM_KOJO_SEGMENTS,
    sharedKojo: getSharedKojoSegments()
  };
}

function saveRequestAdvConfig(cfg) {
  return RequestAdvConfigService.save(cfg);
}

// ============================================================================
// CÁLCULO
// ============================================================================

/** Lê as duas abas e monta os blocos (todas as divisões). Erro de config → throw. */
function _reqadv_compute(cfg) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(cfg.sourceSheet);
  if (!src) throw new Error('Aba de itens "' + (cfg.sourceSheet || '') + '" não encontrada.');
  const uni = ss.getSheetByName(cfg.unitsSheet);
  if (!uni) throw new Error('Aba de unidades "' + (cfg.unitsSheet || '') + '" não encontrada.');

  const idx = c => _req_getColumnIndex(c) - 1;
  const need = { DESC: cfg.colDesc, UPC: cfg.colUpc, UOM: cfg.colUom, 'QTD por unidade': cfg.colQty,
                 'ID da unidade': cfg.unitsId, 'Dividir por': cfg.splitCol };
  Object.keys(need).forEach(k => { if (idx(need[k]) < 0) throw new Error('Escolha a coluna: ' + k + '.'); });

  const pairs = (cfg.linkSrc || []).map((s, i) => [s, (cfg.linkUnits || [])[i]]).filter(p => p[0] || p[1]);
  if (!pairs.length) throw new Error('Ligue ao menos uma coluna dos itens a uma coluna das unidades (ex.: TYPE ↔ UNIT TYPE).');
  if (pairs.some(p => idx(p[0]) < 0 || idx(p[1]) < 0)) throw new Error('Vínculo incompleto: cada coluna dos itens precisa da sua coluna nas unidades.');

  const uLast = uni.getLastRow();
  const unitRows = uLast < 2 ? [] : uni.getRange(2, 1, uLast - 1, uni.getLastColumn()).getValues();
  const units = reqadv_buildUnitMap(unitRows, idx(cfg.unitsId), pairs.map(p => idx(p[1])), idx(cfg.splitCol));

  const sLast = src.getLastRow();
  const itemRows = sLast < 2 ? [] : src.getRange(2, 1, sLast - 1, src.getLastColumn()).getValues();
  const result = reqadv_computeBlocks(itemRows, {
    descIdx: idx(cfg.colDesc), upcIdx: idx(cfg.colUpc), uomIdx: idx(cfg.colUom), qtyIdx: idx(cfg.colQty),
    linkIdx: pairs.map(p => idx(p[0])),
    filter: { colIdx: idx(cfg.filterCol), values: cfg.filterCol ? (cfg.filterValues || []) : [], terms: reqadv_parseTerms(cfg.filterText) },
    units: units
  });
  result.splitHeader = _reqadv_header(cfg.splitCol);
  return result;
}

/** Prévia: uma linha por divisão com unidades e itens (sem escrever nada). */
function previewRequestAdv(cfg) {
  try {
    saveRequestAdvConfig(cfg);
    const r = _reqadv_compute(cfg);
    return {
      success: true,
      splitHeader: r.splitHeader,
      matched: r.matched,
      unlinked: r.unlinked,
      blocks: r.blocks.map(b => ({ div: b.div, units: b.units, items: b.rows.length,
        total: b.rows.reduce((s, x) => s + x.qty, 0) }))
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ============================================================================
// ESCRITA
// ============================================================================

/**
 * GENERATED FROM resumido: um valor marcado aparece (cortado em GEN_FROM_MAX); vários
 * viram "ITEM: 4 selecionados" — a lista inteira deixava a linha enorme.
 */
function _reqadv_filterText(cfg, splitHeader, div) {
  const max = REQADV_CONFIG.GEN_FROM_MAX;
  const cut = t => (t.length > max ? t.slice(0, max - 1).trim() + '…' : t);
  const parts = [];
  const vals = cfg.filterCol ? (cfg.filterValues || []) : [];
  if (vals.length === 1) parts.push(_reqadv_header(cfg.filterCol) + ': ' + cut(String(vals[0])));
  else if (vals.length > 1) parts.push(_reqadv_header(cfg.filterCol) + ': ' + vals.length + ' selecionados');
  if (String(cfg.filterText || '').trim()) parts.push('TEXT: ' + cut(String(cfg.filterText).trim()));
  parts.push(splitHeader + ': ' + div);
  return parts.join(' | ');
}

/**
 * Um bloco a partir da linha r: cabeçalho (8 linhas, a última = UNITS) em cinza, cabeçalho
 * de colunas logo abaixo, itens e uma faixa escura fechando o bloco.
 * Retorna a linha onde o próximo bloco começa.
 */
function _reqadv_writeBlock(sheet, r, block, meta) {
  const L = REQADV_CONFIG.HEADER_LABELS;
  const nHead = L.length;
  sheet.getRange(r, 1, nHead, 6).setNumberFormat('@STRING@');
  sheet.getRange(r, 1, nHead, 1).setValues(L.map(l => [l]));
  sheet.getRange(r, 2, nHead, 1).setValues([
    [meta.project], [block.request], [block.kojo], [meta.engineer], [meta.version],
    [meta.lastUpdate], [block.generatedFrom], [block.units.join(', ')]
  ]);
  sheet.getRange(r, 5, 1, 2).setValues([['Requisition #', 'Need By']]);
  sheet.getRange(r + 2, 5, 1, 2).setValues([[meta.requisitionNum, meta.needBy]]);
  for (let i = 0; i < nHead - 1; i++) sheet.getRange(r + i, 2, 1, 3).merge();
  const unitsRow = r + nHead - 1;
  sheet.getRange(unitsRow, 2, 1, 5).merge().setWrap(true).setVerticalAlignment('top');
  const lines = Math.max(1, Math.ceil(block.units.join(', ').length / REQADV_CONFIG.UNITS_CHARS_PER_LINE));
  sheet.setRowHeight(unitsRow, Math.max(21, lines * 17 + 4));

  sheet.getRange(r, 1, nHead, 6).setBackground(REQADV_CONFIG.HEADER_BG);
  sheet.getRange(r, 1, nHead, 1).setFontWeight('bold').setWrap(true);
  sheet.getRange(r, 5, 1, 2).setFontWeight('bold').setWrap(true);

  const colHeaderRow = r + nHead;
  sheet.getRange(colHeaderRow, 1, 1, 6).setValues([REQADV_CONFIG.TABLE_HEADER]).setFontWeight('bold');
  const first = colHeaderRow + 1;
  const n = block.rows.length;
  if (n) {
    sheet.getRange(first, 2, n, 5).setValues(block.rows.map(x => [x.uom, x.desc, x.upc, x.qty, x.roundUp]));
    sheet.getRange(first, 1, n, 1).setFormulas(block.rows.map((_, i) => {
      const row = first + i;
      return ['=ROUNDUP(E' + row + '/F' + row + ')*F' + row];
    }));
  }
  _req_paintTable(sheet, colHeaderRow, n);

  try {
    const prot = sheet.getRange(r, 1, nHead, 6).protect();
    prot.setDescription('Header protegido').removeEditors(prot.getEditors());
  } catch (e) { /* sem permissão em alguns contextos */ }

  const sepRow = first + n;
  sheet.getRange(sepRow, 1, 1, 6).setBackground(REQADV_CONFIG.SEPARATOR_BG);
  return sepRow + 1;
}

function _reqadv_prepareSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    sheet.clear();
    _req_resetSheet(sheet);
    sheet.setRowHeights(1, Math.min(sheet.getMaxRows(), 500), 21);
  } else {
    sheet = ss.insertSheet(name);
  }
  sheet.setTabColor(REQUEST_CONFIG.TAB_COLOR);
  return sheet;
}

function _reqadv_sheetName(base) {
  const b = String(base || '').trim();
  const prefixed = new RegExp('^' + REQUEST_CONFIG.SHEET_PREFIX, 'i').test(b) ? b : REQUEST_CONFIG.SHEET_PREFIX + b;
  return SharedUtils_sanitizeSheetName(prefixed);
}

/**
 * Gera os requests escolhidos.
 * @param {Object} cfg - config do diálogo
 * @param {Array<{div: string, request: string, suffix: string}>} picks - divisões marcadas, na ordem
 * @returns {{success: boolean, sheets?: string[], blocks?: number, message?: string}}
 */
function generateRequestAdv(cfg, picks) {
  try {
    saveRequestAdvConfig(cfg);
    if (!picks || !picks.length) return { success: false, message: 'Marque ao menos uma divisão.' };
    const r = _reqadv_compute(cfg);
    const byDiv = {};
    r.blocks.forEach(b => { byDiv[b.div] = b; });

    const prefix = bom_buildKojoPrefix(cfg.kojoSegments || {});
    const rules = RequestConfigService.get().roundingRules || REQUEST_CONFIG.DEFAULT_RULES;
    const missing = [];
    const blocks = [];
    picks.forEach(p => {
      const b = byDiv[p.div];
      if (!b) { missing.push(p.div); return; }
      blocks.push({
        div: b.div, units: b.units,
        rows: b.rows.map(x => Object.assign({}, x, { roundUp: _req_applyRoundingRule(x.desc, rules) })),
        request: String(p.request || '').trim(),
        kojo: bom_joinKojo(prefix, p.suffix || ''),
        generatedFrom: _reqadv_filterText(cfg, r.splitHeader, b.div)
      });
    });
    if (!blocks.length) return { success: false, message: 'Nenhuma das divisões marcadas tem itens agora. Atualize a prévia.' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone();
    const meta = {
      project: cfg.project || '', engineer: cfg.engineer || '',
      version: SharedUtils_formatVersion(cfg.version || '01'),
      lastUpdate: Utilities.formatDate(new Date(), tz, 'MM/dd/yyyy'),
      requisitionNum: cfg.requisitionNum || '', needBy: cfg.needBy || ''
    };
    const tableOf = b => [REQADV_CONFIG.TABLE_HEADER].concat(b.rows.map(x => ['', x.uom, x.desc, x.upc, x.qty, x.roundUp]));

    const sheets = [];
    if (cfg.outputMode === 'many') {
      const names = blocks.map(b => _reqadv_sheetName(b.kojo || b.request || b.div));
      const dup = reqadv_duplicates(names);
      if (dup.length) return { success: false, message: 'Abas com o mesmo nome (o sufixo do KOJO precisa mudar por divisão): ' + dup.join(', ') };
      blocks.forEach((b, i) => {
        const sh = _reqadv_prepareSheet(ss, names[i]);
        _reqadv_writeBlock(sh, 1, b, meta);
        _req_fitWidths(sh, tableOf(b));
        sheets.push(names[i]);
      });
    } else {
      const name = _reqadv_sheetName(cfg.batchSheetName || (prefix ? prefix + '-LOTE' : 'LOTE'));
      const sh = _reqadv_prepareSheet(ss, name);
      let row = 1;
      blocks.forEach(b => { row = _reqadv_writeBlock(sh, row, b, meta); });
      _req_fitWidths(sh, blocks.reduce((all, b) => all.concat(tableOf(b)), []));
      sheets.push(name);
    }
    return { success: true, sheets: sheets, blocks: blocks.length, missing: missing };
  } catch (e) {
    console.error('[generateRequestAdv]', e.message, e.stack);
    return { success: false, message: e.message };
  }
}
