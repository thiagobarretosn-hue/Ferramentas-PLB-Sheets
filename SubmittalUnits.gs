/**
 * @fileoverview Lista por UNIDADE (FIXTURES/ UNIT) — 30/10/2026. Segunda etapa dos blocos;
 * aba "🏠 Por unidade" da sidebar 🧱.
 *
 * Cada unidade da lista analitica (UNIT ID + tipo, ex.: A1:D131) recebe uma copia do bloco
 * do seu tipo da aba de tipos (FIXTURES/ TYPE), numa aba propria. A coluna da quantidade por
 * tipo (A, o XLOOKUP) vira o UNIT ID; formula que usava essa coluna na mesma linha passa a
 * usar 1 (_blk_dropColRef). A aba de destino tem o mesmo cabecalho (linha 1 na aba nova;
 * numa aba montada a mao, a linha com ITEM).
 *
 * SINCRONIZAR (idempotente, plano antes):
 *   - unidade sem bloco ganha o bloco do tipo (antes da proxima unidade da lista que ja
 *     tem bloco; senao no fim), com 1 linha em branco depois;
 *   - linha nova no tipo entra nos blocos das unidades daquele tipo, na mesma posicao;
 *   - celula que mudou no tipo vai para a unidade SO se a unidade ainda tem o valor da
 *     ultima sincronizacao (aba oculta "_base <destino>") — valor mexido na unidade fica.
 * Nunca apaga: unidade fora da lista, troca de tipo e linha que saiu do tipo sao avisadas.
 */

var _UNT_DEST_DEFAULT = 'FIXTURES/ UNIT';
var _UNT_CFG_KEY = 'BLOCOS_UNIDADE_V1';
var _UNT_SEP = '\u0001';

function _unt_cfgAll() {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty(_UNT_CFG_KEY) || '{}'); }
  catch (e) { return {}; }
}

function _unt_saveCfg(src, cfg) {
  var all = _unt_cfgAll();
  all[String(src.getSheetId())] = cfg;
  PropertiesService.getDocumentProperties().setProperty(_UNT_CFG_KEY, JSON.stringify(all));
}

/** Aba de tipos que alimenta esta aba de destino (sidebar aberta na FIXTURES/ UNIT), ou null. */
function _unt_srcOfDest(sheet) {
  var all = _unt_cfgAll(), name = sheet.getName(), myId = String(sheet.getSheetId());
  var sheets = sheet.getParent().getSheets();
  var byId = function(id) { return sheets.filter(function(s) { return String(s.getSheetId()) === id; })[0] || null; };
  var ids = Object.keys(all).filter(function(id) { return all[id] && _blk_norm(all[id].dest) === _blk_norm(name); });
  if (ids.length) return byId(ids[0]);
  // 1a vez, aberta na aba destino (criada a mao): a aba que ja usou o "Por tipo" ou a FIXTURES/ TYPE
  if (_blk_norm(name) !== _blk_norm(_UNT_DEST_DEFAULT)) return null;
  var typed = Object.keys(_blk_readCfgAll()).filter(function(id) { return id !== myId && byId(id); });
  if (typed.length) return byId(typed[0]);
  return sheets.filter(function(s) { return /TYPE/i.test(s.getName()) && s.getSheetId() !== sheet.getSheetId(); })[0] || null;
}

function _unt_srcSheet(form) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = form.src ? ss.getSheetByName(form.src) : ss.getActiveSheet();
  if (!sh) throw new Error('A aba de tipos "' + form.src + '" não existe mais — feche e abra a sidebar.');
  return sh;
}

function _unt_destName(form) {
  var n = String(form.dest || '').trim() || _UNT_DEST_DEFAULT;
  if (form.src && _blk_norm(n) === _blk_norm(form.src)) {
    throw new Error('A aba de tipos e a aba destino estão iguais ("' + n + '"). Em "Aba de tipos" escolha a FIXTURES/ TYPE.');
  }
  return n;
}

// ============================================================================
// LEITURA
// ============================================================================

/** Aba de tipos: blocos, valores exibidos, formulas R1C1 e a coluna da quantidade (vira UNIT ID). */
function _unt_readSrc(src) {
  var colMap = _sub_getColumnMap(src);
  if (!colMap['TYPE'] || !colMap['ITEM']) throw new Error('A aba "' + src.getName() + '" não tem as colunas TYPE e ITEM no cabeçalho.');
  var first = _sub_dataStartRow(colMap), last = Math.max(src.getLastRow(), first), lastCol = src.getLastColumn();
  var rng = src.getRange(first, 1, last - first + 1, lastCol);
  var disp = rng.getDisplayValues(), r1c1 = rng.getFormulasR1C1();
  var types = disp.map(function(r) { return r[colMap['TYPE'] - 1]; });
  var blocks = _blk_findBlocks(types, first);
  var idCol = 0;
  Object.keys(blocks).slice(0, 5).some(function(k) {
    var q = _blk_findQtyFormula(src, blocks[k][0].first);
    if (q) idCol = q.col;
    return !!q;
  });
  var st = { sheet: src, colMap: colMap, hdr: _sub_headerRow(colMap), first: first, lastCol: lastCol,
    disp: disp, r1c1: r1c1, blocks: blocks, idCol: idCol || 1, info: {} };
  return st;
}

function _unt_key(st, disp, first, row) {
  var r = disp[row - first], m = st.colMap;
  return _blk_rowKey(r[m['ITEM'] - 1], m['ROOM'] ? r[m['ROOM'] - 1] : '', m['LOCATION'] ? r[m['LOCATION'] - 1] : '');
}

/** O que a celula do tipo vira na unidade: formula R1C1 (com a quantidade -> 1) ou o valor exibido. */
function _unt_expected(st, srcRow, c) {
  var f = st.r1c1[srcRow - st.first][c - 1];
  return f ? _blk_dropColRef(f, st.idCol, c).formula : st.disp[srcRow - st.first][c - 1];
}

function _unt_dropped(st, srcRow, c) {
  var f = st.r1c1[srcRow - st.first][c - 1];
  return !!f && _blk_dropColRef(f, st.idCol, c).changed;
}

/** Bloco unico do tipo -> {b, keys, occ, n}; null sem bloco ou com varios trechos. */
function _unt_typeInfo(st, tk) {
  if (tk in st.info) return st.info[tk];
  var runs = st.blocks[tk], info = null;
  if (runs && runs.length === 1) {
    var b = runs[0], keys = [];
    for (var r = b.first; r <= b.last; r++) keys.push(_unt_key(st, st.disp, st.first, r));
    info = { b: b, keys: keys, occ: _blk_occKeys(keys), n: b.last - b.first + 1 };
  }
  return (st.info[tk] = info);
}

/** Lista analitica -> unidades na ordem + colunas para a sidebar. */
function _unt_list(st, form) {
  var vals = _blk_rangeOf(st.sheet, form.unitsRange).getDisplayValues();
  var nc = vals[0] ? vals[0].length : 0;
  if (nc < 2) throw new Error('Por unidade precisa da lista ANALÍTICA com o UNIT ID e o tipo, linha 1 = cabeçalho (ex.: A1:D131).');
  var cols = [];
  for (var c = 0; c < nc; c++) cols.push({ header: vals[0][c], values: vals.slice(1).map(function(r) { return r[c]; }) });
  var blockTypes = {};
  Object.keys(st.blocks).forEach(function(k) { blockTypes[k] = true; });
  var ok = function(v) { return v !== '' && v != null && Number(v) >= 0 && Number(v) < nc; };
  var tIdx = ok(form.typesCol) ? Number(form.typesCol) : _blk_pickTypeColumn(cols, blockTypes);
  if (tIdx < 0) throw new Error('Nenhuma coluna de ' + form.unitsRange + ' tem os tipos dos blocos — escolha a coluna do tipo.');
  var idIdx = ok(form.idCol) && Number(form.idCol) !== tIdx ? Number(form.idCol) : _blk_unitIdColumn(cols, tIdx);
  var u = _blk_unitsFrom(cols[idIdx].values, cols[tIdx].values);
  return { units: u.units, dupes: u.dupes, typesCol: tIdx, idCol: idIdx,
    columns: cols.map(function(cc, i) { return { idx: i, header: String(cc.header || ('coluna ' + (i + 1))) }; }) };
}

/**
 * Aba de destino: blocos pelo UNIT ID abaixo do cabecalho. O cabecalho e a linha com ITEM
 * (qualquer linha — quem montou a aba a mao pode ter deixado coisa acima); aba vazia ->
 * cabecalho vai na linha 1 (empty). null se a aba nao existe.
 */
function _unt_readDest(ss, name, st) {
  var sh = ss.getSheetByName(name);
  if (!sh) return null;
  var w = st.lastCol;
  if (sh.getLastRow() < 1) return { sheet: sh, empty: true, hdr: 1, first: 2, disp: [], r1c1: [], blocks: {}, badCols: [] };
  var cm = _sub_getColumnMap(sh);
  if (!cm['ITEM']) {
    return { sheet: sh, hdr: 0, first: 2, disp: [], r1c1: [], blocks: {}, badCols: [],
      noHeader: true };
  }
  var hdr = _sub_headerRow(cm), first = hdr + 1, last = sh.getLastRow();
  var n = Math.max(0, last - first + 1);
  var rng = n ? sh.getRange(first, 1, n, w) : null;
  var disp = rng ? rng.getDisplayValues() : [], r1c1 = rng ? rng.getFormulasR1C1() : [];
  var ids = disp.map(function(r) { return r[st.idCol - 1]; });
  // cabecalho tem que bater com o da aba de tipos (alguem inseriu coluna = tudo desalinha)
  var mine = sh.getRange(hdr, 1, 1, w).getDisplayValues()[0];
  var theirs = st.sheet.getRange(st.hdr, 1, 1, w).getDisplayValues()[0];
  var badCols = [];
  for (var c = 1; c <= w; c++) {
    if (c !== st.idCol && _blk_norm(mine[c - 1]) !== _blk_norm(theirs[c - 1])) {
      badCols.push(SharedUtils_numberToColumnLetter(c) + ' ("' + (mine[c - 1] || '') + '" ≠ "' + (theirs[c - 1] || '') + '")');
    }
  }
  return { sheet: sh, hdr: hdr, first: first, disp: disp, r1c1: r1c1, blocks: _blk_findBlocks(ids, first), badCols: badCols };
}

function _unt_content(dst, row, c) {
  var i = row - dst.first;
  return dst.r1c1[i][c - 1] || dst.disp[i][c - 1];
}

function _unt_baseName(dest) { return '_base ' + dest; }

/** Ultima sincronizacao: tipo + chave#ocorrencia -> conteudo esperado por coluna. */
function _unt_readBase(ss, dest) {
  var sh = ss.getSheetByName(_unt_baseName(dest)), map = {};
  if (!sh || sh.getLastRow() < 1) return map;
  sh.getRange(1, 1, sh.getLastRow(), 3).getValues().forEach(function(r) {
    try { if (r[0] !== '') map[r[0] + _UNT_SEP + r[1]] = JSON.parse(r[2]); } catch (e) { /* linha ruim: sem base */ }
  });
  return map;
}

function _unt_writeBase(ss, dest, map) {
  var name = _unt_baseName(dest);
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name, ss.getNumSheets()); sh.hideSheet(); }
  var rows = Object.keys(map).map(function(k) {
    var p = k.split(_UNT_SEP);
    return [p[0], p[1], JSON.stringify(map[k])];
  });
  sh.clearContents();
  if (!rows.length) return;
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  var rg = sh.getRange(1, 1, rows.length, 3);
  rg.setNumberFormat('@');
  rg.setValues(rows);
}

// ============================================================================
// PLANO
// ============================================================================

function _unt_plan(st, dst, list, base, form) {
  var plan = { create: [], inserts: [], pushes: [], kept: [], conflicts: [], nobase: 0, problems: [], blocking: [],
    extra: 0, gone: [], complete: {}, units: 0, filtered: !!_blk_parseIdList(form.only) };
  var filter = _blk_parseIdList(form.only);
  var noBlock = {}, multi = {};
  if (dst && dst.noHeader) {
    plan.blocking.push('"' + dst.sheet.getName() + '" tem conteúdo mas nenhuma linha de cabeçalho com ITEM. ' +
      'Cole nela o cabeçalho da aba de tipos (a linha ' + st.hdr + ', com UNIT ID na coluna ' +
      SharedUtils_numberToColumnLetter(st.idCol) + '), deixe-a vazia, ou use outro nome de destino.');
    return plan;
  }
  if (dst && dst.badCols.length) {
    plan.blocking.push('a linha ' + dst.hdr + ' de "' + dst.sheet.getName() + '" (o cabeçalho) não bate com a linha ' + st.hdr +
      ' da aba de tipos — coluna ' + dst.badCols.slice(0, 6).join(', ') +
      '. As colunas têm que ser as mesmas, na mesma ordem (a ' + SharedUtils_numberToColumnLetter(st.idCol) +
      ' pode ser UNIT ID): copie a linha ' + st.hdr + ' da aba de tipos por cima dela, ou deixe a aba vazia e a ferramenta monta.');
    return plan;
  }
  if (list.dupes.length) plan.problems.push('UNIT ID repetido na lista (vale a 1ª): ' + list.dupes.slice(0, 10).join(', '));

  list.units.forEach(function(u, idx) {
    var tk = _blk_norm(u.type), uk = _blk_norm(u.id);
    if (!(tk in plan.complete)) plan.complete[tk] = true;
    if (!_blk_idMatches(filter, u.id)) { plan.complete[tk] = false; return; }
    var info = _unt_typeInfo(st, tk);
    if (!info) {
      plan.complete[tk] = false;
      var bag = st.blocks[tk] ? multi : noBlock;
      (bag[u.type] = bag[u.type] || []).push(u.id);
      return;
    }
    plan.units++;
    var ub = dst && dst.blocks[uk];
    if (!ub) {
      var before = 0;
      for (var j = idx + 1; j < list.units.length && !before; j++) {
        var nb = dst && dst.blocks[_blk_norm(list.units[j].id)];
        if (nb) before = nb[0].first;
      }
      plan.create.push({ id: u.id, type: u.type, tk: tk, before: before });
      return;
    }
    if (ub.length > 1) {
      plan.problems.push('unidade ' + u.id + ': ' + ub.length + ' trechos na aba — junte num bloco só.');
      plan.complete[tk] = false;
      return;
    }
    var b = ub[0];
    var curType = _blk_norm(dst.disp[b.first - dst.first][st.colMap['TYPE'] - 1]);
    if (curType !== tk) {
      plan.problems.push('unidade ' + u.id + ' está como ' + (curType || '—') + ' na aba e ' + u.type +
        ' na lista — apague o bloco dela e sincronize de novo.');
      return;
    }
    var ukeys = [];
    for (var r = b.first; r <= b.last; r++) ukeys.push(_unt_key(st, dst.disp, dst.first, r));
    var a = _blk_align(info.keys, ukeys);
    a.inserts.forEach(function(i) {
      plan.inserts.push({ id: u.id, tk: tk, t: i.t, srcRow: info.b.first + i.t, row: b.first + i.before });
    });
    plan.extra += a.extra;
    a.match.forEach(function(m, t) {
      if (m < 0) return;
      var srcRow = info.b.first + t, row = b.first + m;
      var bRow = base[tk + _UNT_SEP + info.occ[t]];
      for (var c = 1; c <= st.lastCol; c++) {
        if (c === st.idCol) continue;
        var act = _blk_unitCellAction(_unt_content(dst, row, c), _unt_expected(st, srcRow, c), bRow ? bRow[c - 1] : null);
        if (act === 'push') plan.pushes.push({ id: u.id, srcRow: srcRow, row: row, col: c });
        else if (act === 'kept') plan.kept.push({ id: u.id, row: row, col: c });
        else if (act === 'conflict') plan.conflicts.push({ id: u.id, row: row, col: c });
        else if (act === 'nobase') plan.nobase++;
      }
    });
  });

  Object.keys(noBlock).forEach(function(t) {
    plan.problems.push('tipo ' + t + ' não tem bloco em "' + st.sheet.getName() + '" — unidades ' + noBlock[t].slice(0, 8).join(', ') +
      (noBlock[t].length > 8 ? '…' : '') + ' ficaram de fora (crie o bloco na aba 🧱 Por tipo).');
  });
  Object.keys(multi).forEach(function(t) {
    plan.problems.push('tipo ' + t + ' tem mais de um trecho em "' + st.sheet.getName() + '" — junte num bloco só (unidades ' +
      multi[t].slice(0, 8).join(', ') + ' ficaram de fora).');
  });
  if (dst) {
    var listed = {};
    list.units.forEach(function(u) { listed[_blk_norm(u.id)] = true; });
    Object.keys(dst.blocks).forEach(function(k) { if (!listed[k]) plan.gone.push(k); });
  }
  return plan;
}

function _unt_ids(list) {
  var seen = {}, out = [];
  list.forEach(function(x) { if (!seen[x.id]) { seen[x.id] = true; out.push(x.id); } });
  return out;
}

function _unt_short(ids, n) { return ids.slice(0, n).join(', ') + (ids.length > n ? '… (+' + (ids.length - n) + ')' : ''); }

function _unt_colsOf(list) {
  var seen = {}, out = [];
  list.forEach(function(x) { if (!seen[x.col]) { seen[x.col] = true; out.push(x.col); } });
  return out.sort(function(a, b) { return a - b; }).map(SharedUtils_numberToColumnLetter);
}

function _unt_planText(st, dst, list, plan, destName) {
  var L = ['Origem: ' + st.sheet.getName() + ' → ' + destName + (dst ? '' : ' (aba nova)') +
    ' · coluna ' + SharedUtils_numberToColumnLetter(st.idCol) + ' = UNIT ID.'];
  L.push('Unidades na lista: ' + list.units.length + (plan.filtered ? ' · no filtro: ' + plan.units : '') + '.');
  if (plan.blocking.length) { L.push('⛔ ' + plan.blocking.join('\n⛔ ')); return L.join('\n'); }
  if (plan.create.length) L.push('🏠 Criar o bloco de ' + plan.create.length + ' unidade(s): ' + _unt_short(_unt_ids(plan.create), 15) + '.');
  if (plan.inserts.length) L.push('➕ ' + plan.inserts.length + ' linha(s) nova(s) do tipo em ' + _unt_ids(plan.inserts).length +
    ' unidade(s): ' + _unt_short(_unt_ids(plan.inserts), 12) + '.');
  if (plan.pushes.length) L.push('🔄 Atualizar ' + plan.pushes.length + ' célula(s) que mudaram no tipo, colunas ' +
    _unt_colsOf(plan.pushes).join(', ') + ', em ' + _unt_ids(plan.pushes).length + ' unidade(s).');
  if (!plan.create.length && !plan.inserts.length && !plan.pushes.length && !plan.blocking.length) L.push('✅ Nada a fazer — tudo sincronizado.');
  if (plan.kept.length) L.push('✋ Mantidos ' + plan.kept.length + ' valor(es) mexidos na própria unidade (colunas ' +
    _unt_colsOf(plan.kept).join(', ') + '; unidades ' + _unt_short(_unt_ids(plan.kept), 8) + ').');
  if (plan.conflicts.length) L.push('⚠️ ' + plan.conflicts.length + ' célula(s) mudaram no tipo E na unidade — ficou a da unidade: ' +
    plan.conflicts.slice(0, 6).map(function(x) { return x.id + ' ' + SharedUtils_numberToColumnLetter(x.col) + x.row; }).join(', ') +
    (plan.conflicts.length > 6 ? '…' : '') + '.');
  if (plan.nobase) L.push('ℹ️ ' + plan.nobase + ' célula(s) diferentes do tipo sem histórico (linha feita à mão?) — não mexi.');
  if (plan.extra) L.push('ℹ️ ' + plan.extra + ' linha(s) nas unidades que não estão no bloco do tipo — ficam; apague à mão se for o caso.');
  if (plan.gone.length) L.push('ℹ️ Na aba e fora da lista: ' + _unt_short(plan.gone, 10) + ' — não mexi.');
  if (plan.problems.length) L.push('⚠️ ' + plan.problems.join('\n⚠️ '));
  return L.join('\n');
}

function _unt_canApply(plan) {
  return !plan.blocking.length && plan.create.length + plan.inserts.length + plan.pushes.length > 0;
}

// ============================================================================
// SIDEBAR
// ============================================================================

function _unt_load(form) {
  var src = _unt_srcSheet(form);
  var st = _unt_readSrc(src);
  var list = _unt_list(st, form);
  var destName = _unt_destName({ dest: form.dest, src: src.getName() });
  var ss = src.getParent();
  var dst = _unt_readDest(ss, destName, st);
  return { src: src, st: st, list: list, destName: destName, ss: ss, dst: dst };
}

/** Sidebar: colunas da lista, contagens e a aba destino. Grava a escolha (por aba de tipos). */
function blk_unitDescribe(form) {
  var x = _unt_load(form);
  _unt_saveCfg(x.src, { unitsRange: form.unitsRange, typesCol: x.list.typesCol, idCol: x.list.idCol, dest: x.destName });
  var types = {};
  x.list.units.forEach(function(u) { types[_blk_norm(u.type)] = true; });
  return {
    columns: x.list.columns, typesCol: x.list.typesCol, idCol: x.list.idCol,
    units: x.list.units.length, types: Object.keys(types).length,
    destExists: !!x.dst, destBlocks: x.dst ? Object.keys(x.dst.blocks).length : 0,
    idColLetter: SharedUtils_numberToColumnLetter(x.st.idCol),
    sample: x.list.units.slice(0, 3).map(function(u) { return u.id + ' → ' + u.type; }),
    list: x.list.units
  };
}

function blk_unitPreview(form) {
  var x = _unt_load(form);
  var plan = _unt_plan(x.st, x.dst, x.list, x.dst ? _unt_readBase(x.ss, x.destName) : {}, form);
  return { text: _unt_planText(x.st, x.dst, x.list, plan, x.destName), canApply: _unt_canApply(plan) };
}

function blk_unitApply(form) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  var x, plan, sh;
  try {
    x = _unt_load(form);
    var base = x.dst ? _unt_readBase(x.ss, x.destName) : {};
    plan = _unt_plan(x.st, x.dst, x.list, base, form);
    if (!_unt_canApply(plan)) return { text: _unt_planText(x.st, x.dst, x.list, plan, x.destName) };
    var fresh = !x.dst || x.dst.empty;
    sh = !x.dst ? _unt_createDest(x.ss, x.st, x.destName) : x.dst.empty ? _unt_setupDest(x.dst.sheet, x.st) : x.dst.sheet;
    var dataFirst = fresh ? 2 : x.dst.first;
    _unt_applyPushes(x.st, sh, plan);
    // sem bloco ainda: o 1o comeca logo abaixo do cabecalho; senao 1 linha em branco depois do ultimo
    var hasData = !fresh && x.dst.disp.some(function(r) { return r.join('') !== ''; });
    _unt_applyRows(x.st, sh, plan, hasData ? 0 : dataFirst);
    _unt_updateBase(x.st, plan, base);
    _unt_writeBase(x.ss, x.destName, base);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (plan.create.length || plan.inserts.length) _unt_colors(x.st.sheet, sh, dataFirst);
  return { text: '✅ Feito.\n' + _unt_planText(x.st, x.dst, x.list, plan, x.destName) +
    '\n\n— Conferência —\n' + _unt_checkText(_unt_load(form)), done: true };
}

function blk_unitCheck(form) {
  return { text: _unt_checkText(_unt_load(form)) };
}

// ============================================================================
// LINHA AVULSA EM UNIDADES ESPECIFICAS
// ============================================================================

/**
 * Linhas selecionadas (na aba de tipos OU na de unidades), todas do mesmo bloco ->
 * {sheet, fromDest, r0, r1, first, last, label, keys}. form.rowSel = {sheet, r0, r1} ou a selecao atual.
 */
function _unt_rowSel(x, rowSel) {
  if (!x.dst || x.dst.empty || x.dst.noHeader) throw new Error('Sincronize a lista por unidade antes (a aba "' + x.destName + '" ainda não tem blocos).');
  var ss = x.ss, sh, r0, r1;
  if (rowSel && rowSel.r0) {
    sh = ss.getSheetByName(rowSel.sheet);
    if (!sh) throw new Error('A aba "' + rowSel.sheet + '" não existe mais — leia a seleção de novo.');
    r0 = Number(rowSel.r0); r1 = Number(rowSel.r1);
  } else {
    var rg = SpreadsheetApp.getActiveRange();
    if (!rg) throw new Error('Selecione a(s) linha(s) a levar.');
    sh = rg.getSheet(); r0 = rg.getRow(); r1 = rg.getRow() + rg.getNumRows() - 1;
  }
  var fromDest = sh.getSheetId() === x.dst.sheet.getSheetId();
  if (!fromDest && sh.getSheetId() !== x.st.sheet.getSheetId()) {
    throw new Error('Selecione a linha na "' + x.st.sheet.getName() + '" ou na "' + x.destName + '".');
  }
  var disp = fromDest ? x.dst.disp : x.st.disp, first = fromDest ? x.dst.first : x.st.first;
  var keyCol = fromDest ? x.st.idCol : x.st.colMap['TYPE'];
  r0 = Math.max(r0, first); r1 = Math.min(r1, first + disp.length - 1);
  if (r1 < r0) throw new Error('Selecione linhas de dados, abaixo do cabeçalho.');
  var lab = function(r) { return _blk_norm(disp[r - first][keyCol - 1]); };
  var l0 = lab(r0);
  for (var r = r0; r <= r1; r++) {
    if (!l0 || lab(r) !== l0) throw new Error('As linhas ' + r0 + '–' + r1 + ' precisam ser do MESMO bloco (' + (fromDest ? 'unidade' : 'tipo') + '), sem vazio.');
    if (!_unt_key(x.st, disp, first, r)) throw new Error('A linha ' + r + ' não tem ITEM.');
  }
  var b0 = r0, b1 = r1;
  while (b0 - 1 >= first && lab(b0 - 1) === l0) b0--;
  while (b1 + 1 < first + disp.length && lab(b1 + 1) === l0) b1++;
  var keys = [], items = [];
  for (var k = b0; k <= b1; k++) keys.push(_unt_key(x.st, disp, first, k));
  for (var i = r0; i <= r1 && items.length < 5; i++) items.push(disp[i - first][x.st.colMap['ITEM'] - 1]);
  return { sheet: sh, fromDest: fromDest, r0: r0, r1: r1, first: b0, last: b1, label: l0, keys: keys, items: items };
}

/** Coluna da quantidade por unidade (cabecalho QTD/QTY/QTT), 0 se nao ha. */
function _unt_qtdCol(st) {
  if (st.qtdCol != null) return st.qtdCol;
  var head = st.sheet.getRange(st.hdr, 1, 1, st.lastCol).getDisplayValues()[0];
  st.qtdCol = 0;
  for (var c = 1; c <= head.length && !st.qtdCol; c++) {
    if (c !== st.idCol && /^(QTD|QTY|QTT|QUANTITY|QUANTIDADE)$/.test(_blk_norm(head[c - 1]))) st.qtdCol = c;
  }
  return st.qtdCol;
}

/** Numero exibido ("1", "2.5", "1,000") -> Number; vazio -> 0; texto -> null. */
function _unt_num(v) {
  var t = String(v == null ? '' : v).replace(/[,\s]/g, '');
  if (!t) return 0;
  return /^-?\d+(\.\d+)?$/.test(t) ? Number(t) : null;
}

/**
 * Unidades pedidas: UNIT ID, faixa (401-425) ou tipo (B2 = todas as unidades B2).
 * Unidade que JA tem a linha (mesmo ITEM · ROOM · LOCATION), conforme existing:
 *   'sum'  soma `add` na QTD da linha que ela tem;  'dup' insere outra linha logo depois;
 *   'skip' pula.
 */
function _unt_rowPlan(x, s, targets, existing, add) {
  var plan = { ops: [], sums: [], already: [], noBlock: [], problems: [], units: [], existing: existing || 'sum' };
  var f = _blk_parseIdList(targets);
  if (!f) { plan.problems.push('marque as unidades em "Em quais unidades".'); return plan; }
  var qc = 0, addN = null;
  if (plan.existing === 'sum') {
    qc = _unt_qtdCol(x.st);
    addN = _unt_num(add);
    if (!qc) plan.problems.push('não achei a coluna QTD/QTY no cabeçalho — use "Inserir outra linha".');
    if (addN == null || !addN) plan.problems.push('informe quanto somar na QTD (ex.: 1).');
  }
  x.list.units.forEach(function(u) {
    var uk = _blk_norm(u.id);
    if (!(_blk_idMatches(f, u.id) || f.exact[_blk_norm(u.type)])) return;
    if (s.fromDest && uk === s.label) return; // a propria unidade de onde a linha vem
    var ub = x.dst.blocks[uk];
    if (!ub) { plan.noBlock.push(u.id); return; }
    if (ub.length > 1) { plan.problems.push('unidade ' + u.id + ': ' + ub.length + ' trechos — junte num bloco só.'); return; }
    var b = ub[0], dstKeys = [];
    for (var r = b.first; r <= b.last; r++) dstKeys.push(_unt_key(x.st, x.dst.disp, x.dst.first, r));
    var type = x.dst.disp[b.first - x.dst.first][x.st.colMap['TYPE'] - 1];
    var did = false;
    for (var t = s.r0 - s.first; t <= s.r1 - s.first; t++) {
      var at = dstKeys.indexOf(s.keys[t]);
      if (at >= 0) {
        if (plan.existing === 'dup') {
          plan.ops.push({ id: u.id, type: type, t: t, srcRow: s.first + t, row: b.first + dstKeys.lastIndexOf(s.keys[t]) + 1 });
          did = true;
        } else if (plan.existing === 'sum' && qc && addN) {
          var row = b.first + at, i = row - x.dst.first;
          var cur = _unt_num(x.dst.disp[i][qc - 1]);
          if (x.dst.r1c1[i][qc - 1]) plan.problems.push('unidade ' + u.id + ': a QTD (linha ' + row + ') é fórmula — não somei.');
          else if (cur == null) plan.problems.push('unidade ' + u.id + ': a QTD (linha ' + row + ') não é número — não somei.');
          else plan.sums.push({ id: u.id, row: row, col: qc, from: cur, to: Math.round((cur + addN) * 1e6) / 1e6 });
        } else if (plan.already.indexOf(u.id) < 0) plan.already.push(u.id);
        continue;
      }
      plan.ops.push({ id: u.id, type: type, t: t, srcRow: s.first + t, row: b.first + _blk_insertPos(s.keys, t, dstKeys) });
      did = true;
    }
    if (did) plan.units.push(u.id);
  });
  return plan;
}

function _unt_rowText(x, s, plan) {
  var L = ['Linha(s) ' + (s.r0 === s.r1 ? s.r0 : s.r0 + '–' + s.r1) + ' de "' + s.sheet.getName() + '" (' +
    (s.fromDest ? 'unidade ' : 'tipo ') + s.label + '): ' + s.items.join(' · ') + '.'];
  if (plan.ops.length) L.push('➕ Inserir ' + plan.ops.length + ' linha(s) em ' + plan.units.length + ' unidade(s): ' + _unt_short(plan.units, 20) + '.');
  if (plan.sums.length) {
    L.push('🔢 Somar na QTD (coluna ' + SharedUtils_numberToColumnLetter(plan.sums[0].col) + ') de ' + plan.sums.length + ' unidade(s) que já têm a linha: ' +
      _unt_short(plan.sums.map(function(m) { return m.id + ' (' + m.from + '→' + m.to + ')'; }), 12) + '.');
    L.push('   Atenção: aplicar de novo soma de novo.');
  }
  if (!plan.ops.length && !plan.sums.length && !plan.problems.length) L.push('Nada a fazer.');
  if (plan.already.length) L.push('ℹ️ Já têm a linha (mesmo ITEM · ROOM · LOCATION): ' + _unt_short(plan.already, 12) + '.');
  if (plan.noBlock.length) L.push('⚠️ Sem bloco na aba (sincronize antes): ' + _unt_short(plan.noBlock, 12) + '.');
  if (plan.problems.length) L.push('⚠️ ' + plan.problems.join('\n⚠️ '));
  if (plan.ops.length) L.push('A linha entra na mesma posição (depois da mesma linha vizinha); TYPE e UNIT ID ficam os da unidade.' +
    ' Onde a linha não existe no bloco do tipo da unidade, o 🔄 Sincronizar não mexe nela.');
  if (plan.sums.length) L.push('A QTD somada vale como ajuste da unidade: o 🔄 Sincronizar não desfaz.');
  return L.join('\n');
}

/** Sidebar: le a selecao -> descricao (a sidebar guarda aba + linhas para o plano). */
function blk_unitRowRead(form) {
  var x = _unt_load(form);
  var s = _unt_rowSel(x, null);
  var qc = _unt_qtdCol(x.st), disp = s.fromDest ? x.dst.disp : x.st.disp, first = s.fromDest ? x.dst.first : x.st.first;
  return { sheet: s.sheet.getName(), r0: s.r0, r1: s.r1, label: s.label, fromDest: s.fromDest, items: s.items,
    qtdLetter: qc ? SharedUtils_numberToColumnLetter(qc) : '', srcQtd: qc ? disp[s.r0 - first][qc - 1] : '' };
}

function blk_unitRowPreview(form) {
  var x = _unt_load(form);
  var s = _unt_rowSel(x, form.rowSel);
  var plan = _unt_rowPlan(x, s, form.rowTargets, form.rowExisting, form.rowAdd);
  return { text: _unt_rowText(x, s, plan), canApply: _unt_rowCanApply(plan) };
}

function _unt_rowCanApply(plan) {
  if (plan.problems.some(function(p) { return /^(marque|informe|não achei)/.test(p); })) return false;
  return plan.ops.length + plan.sums.length > 0;
}

function blk_unitRowApply(form) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  var x, s, plan;
  try {
    x = _unt_load(form);
    s = _unt_rowSel(x, form.rowSel);
    plan = _unt_rowPlan(x, s, form.rowTargets, form.rowExisting, form.rowAdd);
    if (!_unt_rowCanApply(plan)) return { text: _unt_rowText(x, s, plan) };
    var sh = x.dst.sheet, w = x.st.lastCol, typeCol = x.st.colMap['TYPE'];
    // somas antes das insercoes (as linhas ainda estao no lugar)
    plan.sums.forEach(function(m) { sh.getRange(m.row, m.col).setValue(m.to); });
    // de BAIXO para CIMA; mesma linha: maior t primeiro, para a ordem final seguir a origem
    plan.ops.sort(function(a, b) { return b.row - a.row || b.t - a.t; });
    var done = []; // linhas ja inseridas (coordenada original): na mesma aba, a origem anda com elas
    plan.ops.forEach(function(op) {
      sh.insertRowsAfter(op.row - 1, 1);
      var srcRow = op.srcRow;
      if (s.fromDest) {
        srcRow += done.filter(function(r) { return r <= op.srcRow; }).length + (op.row <= op.srcRow ? 1 : 0);
      }
      done.push(op.row);
      if (s.fromDest) {
        s.sheet.getRange(srcRow, 1, 1, w).copyTo(sh.getRange(op.row, 1, 1, w));
        sh.getRange(op.row, x.st.idCol).setValue(op.id);
        sh.setRowHeight(op.row, sh.getRowHeight(srcRow));
      } else {
        _unt_fill(x.st, sh, srcRow, op.row, 1, op.id);
      }
      sh.getRange(op.row, typeCol).setValue(op.type);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { text: '✅ Feito.\n' + _unt_rowText(x, s, plan), done: true };
}

// ============================================================================
// APLICAR / CONFERIR
// ============================================================================

/** Aba nova: cabecalho da aba de tipos na linha 1 (coluna da quantidade = UNIT ID), larguras, congelada. */
function _unt_createDest(ss, st, name) {
  return _unt_setupDest(ss.insertSheet(name, st.sheet.getIndex()), st);
}

/** Aba destino vazia: monta o cabecalho na linha 1. */
function _unt_setupDest(sh, st) {
  var w = st.lastCol;
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  st.sheet.getRange(st.hdr, 1, 1, w).copyTo(sh.getRange(1, 1, 1, w));
  sh.getRange(1, st.idCol).setValue('UNIT ID');
  for (var c = 1; c <= w; c++) sh.setColumnWidth(c, st.sheet.getColumnWidth(c));
  sh.setRowHeight(1, st.sheet.getRowHeight(st.hdr));
  sh.setFrozenRows(1);
  return sh;
}

/** Celulas que mudaram no tipo: copyTo em faixas; formula que usa a quantidade vai reescrita. */
function _unt_applyPushes(st, sh, plan) {
  var plain = [], dropped = [];
  plan.pushes.forEach(function(p) { (_unt_dropped(st, p.srcRow, p.col) ? dropped : plain).push(p); });
  _blk_groupCells(plain).forEach(function(r) {
    st.sheet.getRange(r.srcRow, r.col, r.n, r.w).copyTo(sh.getRange(r.row, r.col, r.n, r.w));
  });
  dropped.forEach(function(p) { sh.getRange(p.row, p.col).setFormulaR1C1(_unt_expected(st, p.srcRow, p.col)); });
}

/** Linhas copiadas do tipo (srcRow..+n-1) em dstRow: UNIT ID na coluna da quantidade; formula com ela -> 1. */
function _unt_fill(st, sh, srcRow, dstRow, n, id) {
  var w = st.lastCol;
  st.sheet.getRange(srcRow, 1, n, w).copyTo(sh.getRange(dstRow, 1, n, w));
  sh.getRange(dstRow, st.idCol, n, 1).setValue(id);
  for (var c = 1; c <= w; c++) {
    if (c === st.idCol) continue;
    var hits = [];
    for (var k = 0; k < n; k++) if (_unt_dropped(st, srcRow + k, c)) hits.push(k);
    if (!hits.length) continue;
    if (hits.length === n) {
      var col = [];
      for (var k2 = 0; k2 < n; k2++) col.push([_unt_expected(st, srcRow + k2, c)]);
      sh.getRange(dstRow, c, n, 1).setFormulasR1C1(col);
    } else {
      hits.forEach(function(k3) { sh.getRange(dstRow + k3, c).setFormulaR1C1(_unt_expected(st, srcRow + k3, c)); });
    }
  }
  var h = st.sheet.getRowHeight(srcRow);
  if (h) sh.setRowHeights(dstRow, n, h);
}

/**
 * Linhas novas e blocos novos. De BAIXO para CIMA (inserir nao desloca o que falta acima);
 * unidade sem vizinho na aba vai para o fim, na ordem da lista.
 */
function _unt_applyRows(st, sh, plan, firstRow) {
  var width = sh.getMaxColumns();
  var ops = [], tail = [];
  plan.inserts.forEach(function(i) { ops.push({ kind: 'row', row: i.row, t: i.t, srcRow: i.srcRow, id: i.id }); });
  plan.create.forEach(function(c) { if (c.before) ops.push({ kind: 'block', row: c.before, t: 0, id: c.id, tk: c.tk }); else tail.push(c); });
  ops.sort(function(a, b) { return b.row - a.row || b.t - a.t; });

  ops.forEach(function(op) {
    if (op.kind === 'row') {
      sh.insertRowsAfter(op.row - 1, 1);
      _unt_fill(st, sh, op.srcRow, op.row, 1, op.id);
    } else {
      var info = _unt_typeInfo(st, op.tk);
      sh.insertRowsAfter(op.row - 1, info.n + 1);
      _unt_fill(st, sh, info.b.first, op.row, info.n, op.id);
      var sep = sh.getRange(op.row + info.n, 1, 1, width);
      sep.clear(); sep.clearDataValidations();
    }
  });

  if (!tail.length) return;
  var start = firstRow || sh.getLastRow() + 2; // firstRow: aba sem bloco ainda
  var need = start - 1;
  tail.forEach(function(c) { need += _unt_typeInfo(st, c.tk).n + 1; });
  if (need > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  tail.forEach(function(c) {
    var info = _unt_typeInfo(st, c.tk);
    _unt_fill(st, sh, info.b.first, start, info.n, c.id);
    start += info.n + 1;
  });
}

/** Base = o tipo como esta agora, so dos tipos que tiveram TODAS as unidades sincronizadas. */
function _unt_updateBase(st, plan, base) {
  Object.keys(plan.complete).forEach(function(tk) {
    if (!plan.complete[tk]) return;
    var info = _unt_typeInfo(st, tk);
    if (!info) return;
    var pre = tk + _UNT_SEP;
    Object.keys(base).forEach(function(k) { if (k.indexOf(pre) === 0) delete base[k]; });
    info.occ.forEach(function(ok, t) {
      var row = [];
      for (var c = 1; c <= st.lastCol; c++) row.push(c === st.idCol ? '' : _unt_expected(st, info.b.first + t, c));
      base[pre + ok] = row;
    });
  });
}

/** Cores: a mesma config da aba de tipos, a partir da linha 2. */
function _unt_colors(src, sh, startRow) {
  try {
    var cfg = _cc_getConfig(sh);
    if (!cfg) {
      var s = _cc_getConfig(src);
      if (!s || !s.groupCols || !s.groupCols.length) return;
      cfg = JSON.parse(JSON.stringify(s));
      cfg.startRow = startRow || 2; cfg.cleared = true; // aba nova: nao ha fundo pintado da v1 a limpar
    }
    if (cfg.groupCols && cfg.groupCols.length) { _cc_rebuild(sh, cfg); _cc_saveConfig(sh, cfg); }
  } catch (e) { console.error('[Unidades cores] ' + e.message); }
}

/** Conferencia: cada unidade com 1 bloco, do tipo certo, do tamanho do bloco do tipo. */
function _unt_checkText(x) {
  if (!x.dst) return 'A aba "' + x.destName + '" ainda não existe — clique em 🔎 Ver plano e ▶️ Sincronizar.';
  var ok = 0, out = [];
  x.list.units.forEach(function(u) {
    var tk = _blk_norm(u.type), runs = x.dst.blocks[_blk_norm(u.id)];
    var info = _unt_typeInfo(x.st, tk);
    if (!runs) { out.push('❌ ' + u.id + ' (' + u.type + '): sem bloco'); return; }
    var b = runs[0], size = b.last - b.first + 1;
    var curType = _blk_norm(x.dst.disp[b.first - x.dst.first][x.st.colMap['TYPE'] - 1]);
    var bad = [];
    if (runs.length > 1) bad.push(runs.length + ' trechos');
    if (curType !== tk) bad.push('está como ' + (curType || '—'));
    if (info && size < info.n) bad.push(size + ' linhas, o tipo tem ' + info.n);
    if (bad.length) out.push('⚠️ ' + u.id + ' (' + u.type + ', ' + b.first + '–' + b.last + '): ' + bad.join(', '));
    else ok++;
  });
  var listed = {};
  x.list.units.forEach(function(u) { listed[_blk_norm(u.id)] = true; });
  var gone = Object.keys(x.dst.blocks).filter(function(k) { return !listed[k]; });
  if (gone.length) out.push('ℹ️ Na aba e fora da lista: ' + _unt_short(gone, 10));
  if (x.dst.badCols.length) out.push('⛔ Cabeçalho diferente da aba de tipos: coluna ' + x.dst.badCols.join(', '));
  return '✅ ' + ok + ' de ' + x.list.units.length + ' unidade(s) ok.' + (out.length ? '\n' + out.slice(0, 40).join('\n') +
    (out.length > 40 ? '\n…' : '') : '');
}
