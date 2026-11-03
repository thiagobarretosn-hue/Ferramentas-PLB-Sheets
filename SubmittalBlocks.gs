/**
 * @fileoverview Blocos por tipo de unidade (FIXTURES/ TYPE) — 30/10/2026. Sidebar
 * "🧱 Blocos por tipo".
 *
 * O BOM de um tipo de unidade (bloco modelo, ex.: A1) e repetido uma vez por tipo da
 * lista de unidades, trocando so a coluna TYPE. O usuario seleciona linhas do bloco
 * modelo, marca os tipos e escolhe a acao:
 *   - INSERIR: bloco que ja existe recebe as linhas selecionadas que ainda nao tem, na
 *     mesma posicao relativa; tipo SEM bloco ganha o bloco modelo inteiro (antes do bloco
 *     do proximo tipo da lista; senao no fim), com 1 linha em branco depois;
 *   - ATUALIZAR: a mesma linha nos outros blocos recebe as colunas marcadas do modelo;
 *   - AJUSTAR POR TIPO: uma coluna recebe um valor so nos tipos marcados (ex.: QTD 2
 *     nos tipos B).
 * "Mesma linha" = mesma chave ITEM · ROOM · LOCATION, na ordem (_blk_matchRows). Linha
 * de bloco nunca e apagada nem trocada por outra.
 * LISTA DE UNIDADES (guardada por aba): sintetica (tabela dinamica: tipo + quantidade,
 * ex. F1:G18) ou analitica (uma linha por unidade, ex. A1:D131 — a coluna dos tipos e
 * achada pelo que casa com os blocos; quantidade = ocorrencias).
 * Copia por copyTo (valores, formulas, formato, validacao, imagem) — nunca pela area de
 * transferencia. Plano antes de aplicar; conferencia depois.
 */

var _BLK_CFG_KEY = 'BLOCOS_TIPO_V1';

function openBlocksSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('BlocksSidebar').setTitle('🧱 Blocos por tipo e unidade');
  SpreadsheetApp.getUi().showSidebar(html);
}

function _blk_readCfgAll() {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty(_BLK_CFG_KEY) || '{}'); }
  catch (e) { return {}; }
}

function _blk_saveCfg(sheet, form) {
  var all = _blk_readCfgAll();
  all[String(sheet.getSheetId())] = { kind: form.kind, typesRange: form.typesRange, typesCol: form.typesCol };
  PropertiesService.getDocumentProperties().setProperty(_BLK_CFG_KEY, JSON.stringify(all));
}

/** {col, ranges} da 1a formula da linha que aponta para uma tabela (2 faixas absolutas), ou null. */
function _blk_findQtyFormula(sheet, row) {
  var forms = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getFormulas()[0];
  for (var c = 0; c < forms.length; c++) {
    var parsed = forms[c] ? _blk_parseLookupRanges(forms[c]) : null;
    if (parsed) return { col: c + 1, ranges: parsed };
  }
  return null;
}

/** Intervalo A1 desta aba ou "'Outra aba'!A1:D131". Lanca se invalido. */
function _blk_rangeOf(sheet, a1) {
  var txt = String(a1 || '').trim();
  if (!txt) throw new Error('Informe onde está a lista de unidades.');
  try { return txt.indexOf('!') >= 0 ? sheet.getParent().getRange(txt) : sheet.getRange(txt); }
  catch (e) { throw new Error('"' + txt + '" não é um intervalo válido.'); }
}

/**
 * Lista de unidades -> {list, countOf, columns, typesCol}.
 *  sintetica: 1a coluna = tipo, 2a = quantidade; so linhas com quantidade NUMERICA (pula
 *    cabecalho e Grand Total). Com 1 coluna so, vira analitica.
 *  analitica: varias colunas -> linha 1 = cabecalho, coluna dos tipos escolhida (typesCol)
 *    ou achada pelo que casa com os blocos; 1 coluna -> cabecalho pulado se tiver "TYPE".
 */
function _blk_unitList(sheet, form, blockTypes) {
  var vals = _blk_rangeOf(sheet, form.typesRange).getDisplayValues();
  var nc = vals[0] ? vals[0].length : 0;
  if (form.kind === 'syn' && nc >= 2) {
    var types = [], counts = [];
    vals.forEach(function(r) {
      var q = String(r[1]).replace(/[,\s]/g, '');
      if (/^-?\d+(\.\d+)?$/.test(q)) { types.push(r[0]); counts.push(Number(q)); }
    });
    var s = _blk_typesFrom(types, counts);
    return { list: s.list, countOf: s.countOf, columns: [], typesCol: 0 };
  }
  if (nc >= 2) {
    var cols = [];
    for (var c = 0; c < nc; c++) {
      cols.push({ header: vals[0][c], values: vals.slice(1).map(function(r) { return r[c]; }) });
    }
    var idx = (form.typesCol !== '' && form.typesCol != null && Number(form.typesCol) >= 0 && Number(form.typesCol) < nc)
      ? Number(form.typesCol) : _blk_pickTypeColumn(cols, blockTypes);
    if (idx < 0) throw new Error('Nenhuma coluna de ' + form.typesRange + ' tem os tipos dos blocos da aba — escolha a coluna dos tipos.');
    var a = _blk_typesFrom(cols[idx].values, null);
    return { list: a.list, countOf: a.countOf, typesCol: idx,
      columns: cols.map(function(cc, i) { return { idx: i, header: String(cc.header || ('coluna ' + (i + 1))) }; }) };
  }
  var single = vals.map(function(r) { return r[0]; });
  if (single.length && /TYPE/i.test(single[0])) single = single.slice(1);
  var b = _blk_typesFrom(single, null);
  return { list: b.list, countOf: b.countOf, columns: [], typesCol: 0 };
}

/**
 * Le a aba: blocos, linhas do modelo (form.selRows = {r0, r1} ou a selecao atual), lista
 * de unidades. optionalSel: a conferencia roda sem modelo. Lanca Error para o usuario.
 */
function _blk_readState(sheet, form, optionalSel) {
  var colMap = _sub_getColumnMap(sheet);
  if (!colMap['TYPE'] || !colMap['ITEM']) throw new Error('Esta aba não tem as colunas TYPE e ITEM no cabeçalho.');
  var first = _sub_dataStartRow(colMap), last = Math.max(sheet.getLastRow(), first);
  var lastCol = sheet.getLastColumn();
  var data = sheet.getRange(first, 1, last - first + 1, lastCol).getDisplayValues();
  var at = function(row, key) { return colMap[key] ? data[row - first][colMap[key] - 1] : ''; };
  var types = data.map(function(r) { return r[colMap['TYPE'] - 1]; });
  var keyAtRow = function(row) { return _blk_rowKey(at(row, 'ITEM'), at(row, 'ROOM'), at(row, 'LOCATION')); };
  var blocks = _blk_findBlocks(types, first);

  var sel = null;
  try { sel = _blk_selection(sheet, colMap, types, first, form.selRows); } catch (e) { if (!optionalSel) throw e; }
  var tplKeys = [];
  if (sel) for (var r = sel.first; r <= sel.last; r++) tplKeys.push(keyAtRow(r));
  var qty = _blk_findQtyFormula(sheet, sel ? sel.first : first);

  var blockTypes = {};
  Object.keys(blocks).forEach(function(k) { blockTypes[k] = true; });
  var units = _blk_unitList(sheet, form, blockTypes);

  return {
    sheet: sheet, colMap: colMap, first: first, lastCol: lastCol, data: data, types: types,
    keyAtRow: keyAtRow, blocks: blocks, sel: sel, n: sel ? sel.last - sel.first + 1 : 0, tplKeys: tplKeys,
    qtyCol: qty ? qty.col : 0, units: units, typeList: units.list, countOf: units.countOf
  };
}

/** Linhas do modelo: as pedidas (selRows) ou a selecao; todas do mesmo tipo; bloco = trecho contiguo. */
function _blk_selection(sheet, colMap, types, first, selRows) {
  var r0, r1;
  if (selRows && selRows.r0) { r0 = Number(selRows.r0); r1 = Number(selRows.r1); }
  else {
    var sel = sheet.getActiveRange();
    if (!sel) throw new Error('Selecione as linhas do bloco modelo.');
    r0 = sel.getRow(); r1 = sel.getRow() + sel.getNumRows() - 1;
  }
  r0 = Math.max(r0, first); r1 = Math.min(r1, first + types.length - 1);
  if (r1 < r0) throw new Error('Selecione linhas do bloco modelo, abaixo do cabeçalho (linha ' + _sub_headerRow(colMap) + ').');
  var t0 = _blk_norm(types[r0 - first]);
  for (var r = r0; r <= r1; r++) {
    if (!t0 || _blk_norm(types[r - first]) !== t0) {
      throw new Error('As linhas ' + r0 + ' a ' + r1 + ' precisam ter o MESMO tipo na coluna TYPE, sem vazio.');
    }
  }
  var b0 = r0, b1 = r1;
  while (b0 - 1 >= first && _blk_norm(types[b0 - 1 - first]) === t0) b0--;
  while (b1 + 1 < first + types.length && _blk_norm(types[b1 + 1 - first]) === t0) b1++;
  return { r0: r0, r1: r1, type: t0, first: b0, last: b1 };
}

/** Tipos alvo: os marcados (form.types) que estao na lista; sem marcacao = todos. */
function _blk_targetTypes(st, form, includeModel) {
  var marked = null;
  if (form.types && form.types.length) {
    marked = {};
    form.types.forEach(function(t) { marked[_blk_norm(t)] = true; });
  }
  return st.typeList.filter(function(t) {
    var k = _blk_norm(t);
    if (k === st.sel.type && !includeModel) return false;
    return !marked || marked[k];
  });
}

/** Para cada tipo alvo com bloco unico: linha do bloco de cada linha selecionada do modelo. */
function _blk_matches(st, targets) {
  var out = [], problems = [], missing = 0;
  targets.forEach(function(type) {
    var k = _blk_norm(type);
    if (k === st.sel.type) {
      for (var r = st.sel.r0; r <= st.sel.r1; r++) out.push({ type: type, t: r - st.sel.first, row: r });
      return;
    }
    var runs = st.blocks[k];
    if (!runs) return;
    if (runs.length > 1) { problems.push(type + ': ' + runs.length + ' trechos na aba — não mexi; junte num bloco só.'); return; }
    var b = runs[0], blockKeys = [];
    for (var rr = b.first; rr <= b.last; rr++) blockKeys.push(st.keyAtRow(rr));
    var match = _blk_matchRows(st.tplKeys, blockKeys);
    for (var t = st.sel.r0 - st.sel.first; t <= st.sel.r1 - st.sel.first; t++) {
      if (match[t] >= 0) out.push({ type: type, t: t, row: b.first + match[t] });
      else missing++;
    }
  });
  return { rows: out, problems: problems, missing: missing };
}

/** Colunas que o "atualizar" pode levar (todas menos TYPE e a quantidade QTT). */
function _blk_updatableCols(st) {
  var head = st.sheet.getRange(_sub_headerRow(st.colMap), 1, 1, st.lastCol).getDisplayValues()[0];
  var out = [];
  for (var c = 1; c <= st.lastCol; c++) {
    if (c === st.colMap['TYPE'] || c === st.qtyCol) continue;
    out.push({ col: c, letter: SharedUtils_numberToColumnLetter(c), header: String(head[c - 1] || '').trim() });
  }
  return out;
}

// ============================================================================
// PLANO
// ============================================================================

function _blk_plan(st, form) {
  var plan = { mode: form.mode || 'insert', create: [], inserts: [], updates: [], problems: [], already: 0, missing: 0 };
  if (!st.sel) { plan.problems.push('selecione as linhas do bloco modelo.'); return plan; }

  if (plan.mode === 'update' || plan.mode === 'adjust') {
    var m = _blk_matches(st, _blk_targetTypes(st, form, plan.mode === 'adjust'));
    plan.updates = m.rows; plan.problems = m.problems; plan.missing = m.missing;
    if (plan.mode === 'update' && !(form.cols && form.cols.length)) plan.problems.push('marque as colunas a atualizar.');
    if (plan.mode === 'adjust' && !Number(form.adjCol)) plan.problems.push('escolha a coluna a ajustar.');
    return plan;
  }

  var selT = {};
  for (var r = st.sel.r0; r <= st.sel.r1; r++) selT[r - st.sel.first] = true;
  var targets = {};
  _blk_targetTypes(st, form, false).forEach(function(t) { targets[_blk_norm(t)] = true; });
  st.typeList.forEach(function(type, idx) {
    var k = _blk_norm(type);
    if (!targets[k]) return;
    var runs = st.blocks[k];
    if (!runs) {
      var before = 0;
      for (var j = idx + 1; j < st.typeList.length && !before; j++) {
        var nx = st.blocks[_blk_norm(st.typeList[j])];
        if (nx) before = nx[0].first;
      }
      plan.create.push({ type: type, before: before });
      return;
    }
    if (runs.length > 1) { plan.problems.push(type + ': ' + runs.length + ' trechos na aba — não mexi; junte num bloco só.'); return; }
    var b = runs[0], blockKeys = [];
    for (var rr = b.first; rr <= b.last; rr++) blockKeys.push(st.keyAtRow(rr));
    var ins = _blk_planInsertions(st.tplKeys, blockKeys).inserts.filter(function(i) { return selT[i.t]; });
    if (!ins.length) plan.already++;
    ins.forEach(function(i) { plan.inserts.push({ type: type, t: i.t, row: b.first + i.before }); });
  });
  return plan;
}

function _blk_count(list) {
  var by = {};
  list.forEach(function(i) { by[i.type] = (by[i.type] || 0) + 1; });
  return Object.keys(by).map(function(t) { return t + ' (' + by[t] + ')'; }).join(', ');
}

function _blk_planText(st, plan, form) {
  var L = ['Modelo: ' + st.sel.type + ' — linhas ' + st.sel.r0 + '–' + st.sel.r1 + ' (bloco ' + st.sel.first + '–' + st.sel.last + ').'];
  if (plan.mode === 'insert') {
    if (plan.inserts.length) L.push('➕ Inserir em ' + _blk_count(plan.inserts) + '.');
    if (plan.already) L.push(plan.already + ' bloco(s) já têm essas linhas.');
    if (plan.create.length) L.push('🧱 Criar bloco inteiro (' + st.n + ' linhas): ' + plan.create.map(function(c) { return c.type; }).join(', ') + '.');
    if (!plan.inserts.length && !plan.create.length) L.push('Nada a inserir.');
  } else if (plan.mode === 'update') {
    var cols = (form.cols || []).map(function(c) { return SharedUtils_numberToColumnLetter(Number(c)); });
    L.push(plan.updates.length
      ? '🔄 Atualizar ' + plan.updates.length + ' linha(s), colunas ' + cols.join(', ') + ': ' + _blk_count(plan.updates) + '.'
      : 'Nenhuma linha correspondente nos tipos marcados.');
  } else {
    L.push(plan.updates.length
      ? '🎯 ' + SharedUtils_numberToColumnLetter(Number(form.adjCol)) + ' = "' + form.adjValue + '" em ' + plan.updates.length +
        ' linha(s): ' + _blk_count(plan.updates) + '.'
      : 'Nenhuma linha correspondente nos tipos marcados.');
  }
  if (plan.missing) L.push(plan.missing + ' linha(s) não existem em algum bloco — use ➕ Inserir antes.');
  if (plan.problems.length) L.push('⚠️ ' + plan.problems.join('\n⚠️ '));
  return L.join('\n');
}

function _blk_canApply(plan) {
  if (plan.problems.some(function(p) { return /^(marque|escolha|selecione)/.test(p); })) return false;
  return plan.mode === 'insert' ? plan.inserts.length + plan.create.length > 0 : plan.updates.length > 0;
}

// ============================================================================
// SIDEBAR
// ============================================================================

function blk_getSidebarData() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var fromDest = _unt_srcOfDest(sheet); // aberta na FIXTURES/ UNIT: a origem e a aba de tipos
  if (fromDest) sheet = fromDest;
  var cfg = _blk_readCfgAll()[String(sheet.getSheetId())] || null;
  var ucfg = _unt_cfgAll()[String(sheet.getSheetId())] || {};
  var unit = {
    unitsRange: ucfg.unitsRange || (cfg && cfg.kind === 'ana' ? cfg.typesRange : ''),
    typesCol: ucfg.typesCol, idCol: ucfg.idCol, dest: ucfg.dest || _UNT_DEST_DEFAULT,
    openUnit: !!fromDest || _blk_norm(sheet.getName()) === _blk_norm(_UNT_DEST_DEFAULT),
    sheets: sheet.getParent().getSheets().filter(function(s) { return !s.isSheetHidden(); }).map(function(s) { return s.getName(); })
  };
  if (!cfg) {
    // sugestao: a tabela da formula da quantidade (=PROCX(B..;$F$2:$F$18;$G$2:$G$18)) -> F1:G18
    cfg = { kind: 'syn', typesRange: '', typesCol: '' };
    try {
      var q = _blk_findQtyFormula(sheet, sheet.getActiveRange().getRow());
      if (q) cfg.typesRange = q.ranges.types.col + Math.max(1, q.ranges.types.r0 - 1) + ':' + q.ranges.counts.col + q.ranges.counts.r1;
    } catch (e) { /* sem sugestao */ }
  }
  return { sheetName: sheet.getName(), kind: cfg.kind || 'syn', typesRange: cfg.typesRange || '', typesCol: cfg.typesCol, unit: unit };
}

/** Sidebar: intervalo da selecao atual (para "📌 usar seleção" na lista de unidades). */
function blk_selectionA1(srcName) {
  var r = SpreadsheetApp.getActiveRange();
  if (!r) throw new Error('Selecione o intervalo da lista de unidades.');
  var sh = r.getSheet();
  // Por unidade: o intervalo e lido na aba de tipos — de outra aba vai com o nome dela
  return (srcName ? sh.getName() === srcName : sh.getSheetId() === SpreadsheetApp.getActiveSheet().getSheetId())
    ? r.getA1Notation() : "'" + sh.getName().replace(/'/g, "''") + "'!" + r.getA1Notation();
}

/**
 * Sidebar: le a selecao (linhas do modelo) e a lista -> o que a sidebar mostra: modelo,
 * tipos (com bloco ou nao), colunas da lista analitica e o estado de cada coluna no atualizar.
 */
function blk_describe(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var st = _blk_readState(sheet, form);
  _blk_saveCfg(sheet, { kind: form.kind, typesRange: form.typesRange, typesCol: st.units.typesCol });

  var m = _blk_matches(st, _blk_targetTypes(st, {}, false));
  var cols = _blk_updatableCols(st).map(function(c) {
    var diff = 0;
    m.rows.forEach(function(x) {
      var mv = st.data[st.sel.first + x.t - st.first][c.col - 1];
      if (st.data[x.row - st.first][c.col - 1] !== mv) diff++;
    });
    c.state = _blk_colState(diff, m.rows.length);
    c.diff = diff; c.total = m.rows.length;
    c.sample = st.data[st.sel.r0 - st.first][c.col - 1];
    return c;
  });
  return {
    sel: { r0: st.sel.r0, r1: st.sel.r1, type: st.sel.type, first: st.sel.first, last: st.sel.last,
      items: (function() { var a = []; for (var r = st.sel.r0; r <= st.sel.r1 && a.length < 5; r++) a.push(st.data[r - st.first][st.colMap['ITEM'] - 1]); return a; })() },
    types: st.typeList.map(function(t) {
      var k = _blk_norm(t);
      return { type: t, hasBlock: !!st.blocks[k], isModel: k === st.sel.type, count: st.countOf[k] };
    }),
    unitColumns: st.units.columns, typesCol: st.units.typesCol, cols: cols
  };
}

function blk_preview(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var st = _blk_readState(sheet, form);
  var plan = _blk_plan(st, form);
  return { text: _blk_planText(st, plan, form), canApply: _blk_canApply(plan) };
}

function blk_apply(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  var st, plan;
  try {
    st = _blk_readState(sheet, form);
    plan = _blk_plan(st, form);
    if (!_blk_canApply(plan)) return { text: _blk_planText(st, plan, form) };
    if (plan.mode === 'insert') _blk_applyInsert(st, plan);
    else if (plan.mode === 'update') _blk_applyUpdate(st, plan, form.cols);
    else _blk_applyAdjust(st, plan, Number(form.adjCol), form.adjValue);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (plan.mode === 'insert') {
    // cores das linhas: as regras cobrem ate a ultima linha da aba no momento do salvar
    try {
      var cfg = _cc_getConfig(sheet);
      if (cfg && cfg.groupCols && cfg.groupCols.length) { _cc_rebuild(sheet, cfg); _cc_saveConfig(sheet, cfg); }
    } catch (eColor) { console.error('[Blocos cores] ' + eColor.message); }
  }
  var f2 = JSON.parse(JSON.stringify(form)); f2.selRows = null; // linhas podem ter andado
  return { text: '✅ Feito.\n' + _blk_planText(st, plan, form) + '\n\n— Conferência —\n' + _blk_check(sheet, f2, st.n), done: true };
}

function blk_check(form) {
  return { text: _blk_check(SpreadsheetApp.getActiveSheet(), form) };
}

// ============================================================================
// APLICAR / CONFERIR
// ============================================================================

/**
 * Inserir: de BAIXO para CIMA (inserir linha nao desloca o que ainda falta fazer acima).
 * O bloco modelo anda quando algo entra acima dele: modelFirst acompanha.
 */
function _blk_applyInsert(st, plan) {
  var sheet = st.sheet;
  var width = sheet.getMaxColumns();
  var typeCol = st.colMap['TYPE'];
  var modelFirst = st.sel.first;
  var model = function(offset, rows) { return sheet.getRange(modelFirst + offset, 1, rows, width); };
  var shift = function(at, count) { if (at <= modelFirst) modelFirst += count; };

  var ops = [];
  plan.inserts.forEach(function(i) { ops.push({ kind: 'row', row: i.row, t: i.t, type: i.type }); });
  var tail = []; // sem bloco "proximo": vao para o fim, na ordem da lista
  plan.create.forEach(function(c) {
    if (c.before) ops.push({ kind: 'block', row: c.before, type: c.type });
    else tail.push(c);
  });
  // mesma linha: o de maior t primeiro, para a ordem final seguir o modelo
  ops.sort(function(a, b) { return b.row - a.row || (b.t || 0) - (a.t || 0); });

  ops.forEach(function(op) {
    if (op.kind === 'row') {
      sheet.insertRowsAfter(op.row - 1, 1); // After: vale tambem no fim da aba
      shift(op.row, 1);
      model(op.t, 1).copyTo(sheet.getRange(op.row, 1, 1, width));
      sheet.getRange(op.row, typeCol).setValue(op.type);
    } else {
      sheet.insertRowsAfter(op.row - 1, st.n + 1);
      shift(op.row, st.n + 1);
      model(0, st.n).copyTo(sheet.getRange(op.row, 1, st.n, width));
      sheet.getRange(op.row, typeCol, st.n, 1).setValue(op.type);
      var sep = sheet.getRange(op.row + st.n, 1, 1, width);
      sep.clear(); sep.clearDataValidations();
    }
  });

  // blocos no fim: 1 linha em branco depois do ultimo; a aba cresce se faltar linha
  // (colar alem da ultima linha da aba da "Intervalo invalido")
  tail.forEach(function(c) {
    var start = sheet.getLastRow() + 2;
    var need = start + st.n - sheet.getMaxRows();
    if (need > 0) sheet.insertRowsAfter(sheet.getMaxRows(), need);
    model(0, st.n).copyTo(sheet.getRange(start, 1, st.n, width));
    sheet.getRange(start, typeCol, st.n, 1).setValue(c.type);
  });
}

/** Atualizar: copia do modelo as colunas marcadas, em faixas contiguas (copyTo: formula, chip, imagem). */
function _blk_applyUpdate(st, plan, cols) {
  var sheet = st.sheet;
  var nums = (cols || []).map(Number).filter(function(c) { return c >= 1 && c !== st.colMap['TYPE'] && c !== st.qtyCol; })
    .sort(function(a, b) { return a - b; });
  var runs = [];
  nums.forEach(function(c) {
    var last = runs[runs.length - 1];
    if (last && last.c1 === c - 1) last.c1 = c; else runs.push({ c0: c, c1: c });
  });
  plan.updates.forEach(function(u) {
    if (u.row === st.sel.first + u.t) return; // a propria linha do modelo
    runs.forEach(function(rn) {
      var w = rn.c1 - rn.c0 + 1;
      sheet.getRange(st.sel.first + u.t, rn.c0, 1, w).copyTo(sheet.getRange(u.row, rn.c0, 1, w));
    });
  });
}

/** Ajustar por tipo: um valor numa coluna. Numero vira numero; vazio limpa. */
function _blk_applyAdjust(st, plan, col, value) {
  var v = String(value == null ? '' : value).trim();
  var num = v.replace(',', '.');
  var out = /^-?\d+(\.\d+)?$/.test(num) ? Number(num) : v;
  plan.updates.forEach(function(u) { st.sheet.getRange(u.row, col).setValue(out); });
}

/** Conferencia: cada tipo com 1 bloco do tamanho do modelo, quantidade = lista, linha com ITEM sem tipo. */
function _blk_check(sheet, form, modelSize) {
  var st = _blk_readState(sheet, form, true);
  if (modelSize) st.n = modelSize;
  var out = [];
  var qtyCol = st.qtyCol;
  st.typeList.forEach(function(type) {
    var k = _blk_norm(type);
    var runs = st.blocks[k];
    if (!runs) { out.push('❌ ' + type + ': sem bloco'); return; }
    var b = runs[0];
    var size = b.last - b.first + 1;
    var q = qtyCol ? st.data[b.first - st.first][qtyCol - 1] : null;
    var expected = st.countOf[k];
    var qtyBad = qtyCol && String(q).trim() !== String(expected);
    var ok = runs.length === 1 && size >= st.n && !qtyBad; // st.n = 0 sem modelo: tamanho nao conta
    out.push((ok ? '✅ ' : '⚠️ ') + type + ': ' + b.first + '–' + b.last + ' (' + size + ')' +
      (runs.length > 1 ? ', ' + runs.length + ' trechos' : '') +
      (size < st.n ? ', menor que o modelo (' + st.n + ')' : '') +
      (qtyBad ? ', quantidade ' + q + ' ≠ ' + expected + ' da lista' : ''));
  });
  var orphan = [];
  for (var row = st.first; row < st.first + st.types.length; row++) {
    if (!_blk_norm(st.types[row - st.first]) && st.keyAtRow(row)) orphan.push(row);
  }
  if (orphan.length) out.push('⚠️ Linhas com ITEM e sem tipo: ' + orphan.slice(0, 15).join(', ') + (orphan.length > 15 ? '…' : ''));
  return out.join('\n');
}
