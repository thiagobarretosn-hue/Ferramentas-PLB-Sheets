/**
 * @fileoverview Imagens dos produtos NA CELULA, pelo UPC.
 *
 * Fluxo (menu "🖼️ Atualizar imagens dos produtos"):
 *   1. Pasta das imagens: FIXA (SUBMITTAL_CFG.IMAGES_FOLDER_ID) — AMBAR SUBMITTALS/PLUMBING/IMAGENS.
 *   2. DATA BASE: em cada linha com UPC, poe a imagem do arquivo "<UPC>.jpg/png..." na
 *      coluna IMAGE (imagem DENTRO da celula, nao flutuante).
 *   3. Abas de obra com coluna IMAGE: XLOOKUP pela coluna ITEM puxa a imagem da base —
 *      igual ao PDF. So preenche celula vazia; nada que o usuario pos e sobrescrito.
 *
 * Por que imagem por data URL: =IMAGE(url) e CellImage com link do Drive exigem arquivo
 * PUBLICO; os arquivos ficam no Shared Drive da empresa. A imagem vai embutida (base64),
 * a partir da MINIATURA do Drive (pequena, cabe no limite de 2 MB do Sheets).
 *
 * Colunas: a base precisa de UPC e IMAGE; a obra, de ITEM e IMAGE. Criar a coluna IMAGE
 * onde preferir (as formulas seguem o cabecalho, nao a posicao).
 */

var SUBMITTAL_IMG = {
  COLUMN: 'IMAGE',
  MAX_BYTES: 1500000,                // acima disso a imagem nao vai para a celula
  TIME_BUDGET_MS: 5 * 60 * 1000,
  // 'formula': a obra puxa a imagem da base por XLOOKUP (padrao).
  // 'copy': a imagem e gravada direto em cada linha da obra — usar se o XLOOKUP nao
  //         mostrar a imagem no teste.
  OBRA_MODE: 'formula'
};

// ============================================================================
// PASTA DAS IMAGENS — fixa no codigo (SUBMITTAL_CFG.IMAGES_FOLDER_ID), igual para todas
// as planilhas, como a raiz dos PDFs. Nao ha configuracao por planilha.
// ============================================================================

function _sub_img_getFolderId() {
  return SUBMITTAL_CFG.IMAGES_FOLDER_ID || '';
}

/** Arquivos da pasta (e de subpastas, 1 nivel) como {name, id, file}. */
function _sub_img_listFiles(folder) {
  var out = [];
  var push = function(it) { while (it.hasNext()) { var f = it.next(); out.push({ name: f.getName(), id: f.getId(), file: f }); } };
  push(folder.getFiles());
  var subs = folder.getFolders();
  while (subs.hasNext()) push(subs.next().getFiles());
  return out;
}

// ============================================================================
// IMAGEM NA CELULA
// ============================================================================

/** CellImage embutida a partir de um arquivo de imagem do Drive (miniatura quando der). */
function _sub_img_cellImage(file, upc) {
  var blob = null;
  try { blob = file.getThumbnail(); } catch (e) { blob = null; }
  if (!blob || blob.getBytes().length === 0) {
    if (file.getSize() > SUBMITTAL_IMG.MAX_BYTES) {
      throw new Error('"' + file.getName() + '" tem ' + Math.round(file.getSize() / 1024) + ' KB e o Drive não gerou miniatura — reduza a imagem.');
    }
    blob = file.getBlob();
  }
  var bytes = blob.getBytes();
  if (bytes.length > SUBMITTAL_IMG.MAX_BYTES) throw new Error('"' + file.getName() + '" grande demais para a célula.');
  var mime = blob.getContentType() || file.getMimeType() || 'image/png';
  return SpreadsheetApp.newCellImage()
    .setSourceUrl('data:' + mime + ';base64,' + Utilities.base64Encode(bytes))
    .setAltTextTitle(String(upc))
    .setAltTextDescription(file.getName())
    .build();
}

/** CellImage embutida direto de um blob (imagem colada — evita esperar a miniatura do Drive). */
function _sub_img_cellImageFromBlob(blob, upc, name) {
  var bytes = blob.getBytes();
  if (bytes.length > SUBMITTAL_IMG.MAX_BYTES) return null;
  return SpreadsheetApp.newCellImage()
    .setSourceUrl('data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(bytes))
    .setAltTextTitle(String(upc))
    .setAltTextDescription(name || String(upc))
    .build();
}

/** True se o valor e uma imagem colada DENTRO da celula (unico valor com getContentUrl). */
function _sub_img_isCellImage(v) {
  return !!v && typeof v.getContentUrl === 'function';
}

/** True se a celula ja tem imagem dentro (ou qualquer valor/formula — nao sobrescrever). */
function _sub_img_cellTaken(value, formula) {
  if (formula) return true;
  if (value === '' || value === null || value === undefined) return false;
  return true;
}

// ============================================================================
// SINCRONIZAR
// ============================================================================

/** Menu: põe as imagens na DATA BASE e as fórmulas/imagens nas abas de obra. */
function _sub_img_sync() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var t0 = Date.now();

  var folder;
  try { folder = DriveApp.getFolderById(_sub_img_getFolderId()); } catch (e) {
    ui.alert('Pasta das imagens (AMBAR SUBMITTALS/PLUMBING/IMAGENS) inacessível com a sua conta: ' + e.message);
    return;
  }

  var files = _sub_img_listFiles(folder);
  var idx = _sub_img_index(files);
  var fileById = {};
  files.forEach(function(f) { fileById[f.id] = f.file; });
  if (!Object.keys(idx.byUpc).length) {
    ui.alert('Nenhuma imagem nomeada pelo UPC em "' + folder.getName() + '" (' + files.length + ' arquivo(s)).\n' +
      'Os nomes precisam ter o UPC, ex.: 101681.jpg');
    return;
  }

  // ── DATA BASE ──
  var db = ss.getSheetByName(SUBMITTAL_CFG.CATALOG_SHEET_NAME);
  if (!db) { ui.alert('Aba "' + SUBMITTAL_CFG.CATALOG_SHEET_NAME + '" não encontrada.'); return; }
  var dbMap = _sub_getColumnMap(db);
  var needDb = ['UPC', 'ITEM', SUBMITTAL_IMG.COLUMN].filter(function(k) { return !dbMap[k]; });
  if (needDb.length) {
    ui.alert('A DATA BASE precisa das colunas: ' + needDb.join(', ') + '.\n' +
      'Crie a coluna "' + SUBMITTAL_IMG.COLUMN + '" onde preferir (cabeçalho na mesma linha dos outros) e rode de novo.');
    return;
  }

  var rep = { dbPut: 0, dbHad: 0, dbNoImage: [], dbNoUpc: 0, errors: [], obraFormulas: 0, obraCopied: 0, sheets: [], stopped: false };
  var first = _sub_dataStartRow(dbMap);
  var last = db.getLastRow();
  var cellsByItem = {}; // item normalizado -> CellImage (modo 'copy')
  if (last >= first) {
    var n = last - first + 1;
    var upcs = db.getRange(first, dbMap['UPC'], n, 1).getDisplayValues();
    var items = db.getRange(first, dbMap['ITEM'], n, 1).getDisplayValues();
    var imgRange = db.getRange(first, dbMap[SUBMITTAL_IMG.COLUMN], n, 1);
    var imgVals = imgRange.getValues();
    var imgForm = imgRange.getFormulas();
    for (var i = 0; i < n; i++) {
      if (Date.now() - t0 > SUBMITTAL_IMG.TIME_BUDGET_MS) { rep.stopped = true; break; }
      var upc = _sub_img_normUpc(upcs[i][0]);
      var item = String(items[i][0] || '').trim();
      if (!item) continue;
      if (!upc) { rep.dbNoUpc++; continue; }
      var hit = idx.byUpc[upc];
      if (!hit) { rep.dbNoImage.push(upc + ' ' + item.substring(0, 40)); continue; }
      if (_sub_img_cellTaken(imgVals[i][0], imgForm[i][0])) {
        rep.dbHad++;
        if (SUBMITTAL_IMG.OBRA_MODE === 'copy') cellsByItem[_sub_normalizeItemKey(item)] = hit;
        continue;
      }
      try {
        db.getRange(first + i, dbMap[SUBMITTAL_IMG.COLUMN]).setValue(_sub_img_cellImage(fileById[hit.id], upc));
        rep.dbPut++;
        if (SUBMITTAL_IMG.OBRA_MODE === 'copy') cellsByItem[_sub_normalizeItemKey(item)] = hit;
      } catch (e) {
        rep.errors.push('DATA BASE linha ' + (first + i) + ' (' + upc + '): ' + e.message);
      }
    }
  }

  // ── Abas de obra com coluna IMAGE ──
  if (!rep.stopped) {
    var dbCols = _sub_dbColsFromMap(dbMap, SharedUtils_numberToColumnLetter);
    ss.getSheets().forEach(function(sh) {
      if (rep.stopped) return;
      var name = sh.getName();
      if (name === SUBMITTAL_CFG.CATALOG_SHEET_NAME) return;
      var cm = _sub_getColumnMap(sh);
      if (!cm['ITEM'] || !cm[SUBMITTAL_IMG.COLUMN]) return;
      var f0 = _sub_dataStartRow(cm);
      var l0 = sh.getLastRow();
      if (l0 < f0) return;
      var m = l0 - f0 + 1;
      var itemsO = sh.getRange(f0, cm['ITEM'], m, 1).getDisplayValues();
      var rng = sh.getRange(f0, cm[SUBMITTAL_IMG.COLUMN], m, 1);
      var vals = rng.getValues();
      var forms = rng.getFormulas();
      var itemLetter = SharedUtils_numberToColumnLetter(cm['ITEM']);
      var touched = 0;
      for (var r = 0; r < m; r++) {
        if (Date.now() - t0 > SUBMITTAL_IMG.TIME_BUDGET_MS) { rep.stopped = true; break; }
        var it = String(itemsO[r][0] || '').trim();
        if (!it || _sub_img_cellTaken(vals[r][0], forms[r][0])) continue;
        var row = f0 + r;
        if (SUBMITTAL_IMG.OBRA_MODE === 'copy') {
          var h = cellsByItem[_sub_normalizeItemKey(it)];
          if (!h) continue;
          try { sh.getRange(row, cm[SUBMITTAL_IMG.COLUMN]).setValue(_sub_img_cellImage(fileById[h.id], _sub_img_upcFromName(h.name))); rep.obraCopied++; touched++; }
          catch (e) { rep.errors.push(name + ' linha ' + row + ': ' + e.message); }
        } else {
          var fm = _sub_buildLookupFormulas(itemLetter + row, dbCols).IMAGE;
          if (fm) { sh.getRange(row, cm[SUBMITTAL_IMG.COLUMN]).setFormula(fm); rep.obraFormulas++; touched++; }
        }
      }
      if (touched) rep.sheets.push(name + ' (' + touched + ')');
    });
  }

  var msg = '';
  if (rep.stopped) msg += '⏱ Parou perto do limite de 6 min — rode de novo para continuar (o que já tem imagem é pulado).\n\n';
  msg += 'Pasta: "' + folder.getName() + '" — ' + Object.keys(idx.byUpc).length + ' UPC(s) com imagem\n\n' +
    'DATA BASE: ' + rep.dbPut + ' imagem(ns) posta(s), ' + rep.dbHad + ' já tinham, ' +
    rep.dbNoImage.length + ' sem arquivo para o UPC, ' + rep.dbNoUpc + ' sem UPC\n' +
    'Abas de obra: ' + (SUBMITTAL_IMG.OBRA_MODE === 'copy' ? rep.obraCopied + ' imagem(ns) copiada(s)' : rep.obraFormulas + ' fórmula(s) posta(s)') +
    (rep.sheets.length ? ' — ' + rep.sheets.join(', ') : '');
  if (rep.dbNoImage.length) msg += '\n\nSem imagem (UPC):\n' + rep.dbNoImage.slice(0, 15).join('\n') + (rep.dbNoImage.length > 15 ? '\n…' : '');
  var dup = Object.keys(idx.duplicates);
  if (dup.length) msg += '\n\nUPC com mais de um arquivo (usei o de nome exato): ' + dup.slice(0, 10).join(', ');
  if (rep.errors.length) msg += '\n\nErros (' + rep.errors.length + '):\n' + rep.errors.slice(0, 10).join('\n');
  ui.alert('Imagens dos produtos', msg, ui.ButtonSet.OK);
}

// ============================================================================
// IMAGEM COLADA NA CELULA → REPOSITORIO + DATA BASE (chamado pelo gatilho)
//
// Mesma logica do PDF: a DATA BASE e a fonte e o repositorio guarda o arquivo.
//   - Obra, item na base SEM imagem: salva "<UPC>.ext" no repositorio, poe na base e a
//     celula da obra volta a ser a formula que puxa da base.
//   - Obra, item na base COM imagem: vale a da base (formula volta) — avisa.
//   - Obra, item fora da base: REGISTRA o item na base pela imagem (PDF fica pendente;
//     colado depois, e anexado). Imagem e PDF nao dependem um do outro.
//   - DATA BASE: troca a imagem do UPC no repositorio (a antiga vai para a lixeira).
// ============================================================================

/** Baixa a imagem colada na celula, com o tipo real pelos bytes. Regra do LogOcorrencias. */
function _sub_img_downloadPasted(cellImage) {
  var url = cellImage.getContentUrl();
  if (!url) throw new Error('a imagem colada não tem endereço de conteúdo — cole de novo (Inserir → Imagem → Imagem na célula).');
  var blob;
  try {
    blob = UrlFetchApp.fetch(url).getBlob();
  } catch (e) {
    // getContentUrl as vezes exige o token OAuth do script
    blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
  }
  var mime = _sub_img_sniffMime(blob.getBytes()) || blob.getContentType();
  if (!_sub_img_extForMime(mime)) throw new Error('a imagem colada não é PNG/JPG/GIF/WEBP (tipo ' + mime + ').');
  return blob.setContentType(mime);
}

/** Arquivo do repositorio para um UPC (pasta e subpastas), ou null. */
function _sub_img_findRepoFile(upc) {
  var id = _sub_img_getFolderId();
  if (!id || !upc) return null;
  var files = _sub_img_listFiles(DriveApp.getFolderById(id));
  var hit = _sub_img_index(files).byUpc[upc];
  if (!hit) return null;
  for (var i = 0; i < files.length; i++) if (files[i].id === hit.id) return files[i].file;
  return null;
}

/**
 * Salva o blob no repositorio como "<UPC>.ext". replace=true manda para a LIXEIRA os
 * arquivos do mesmo UPC que estao na pasta principal (recuperaveis), para o novo ser o
 * unico — senao o indice continuaria escolhendo o antigo.
 * @returns {{file: File, replaced: number}}
 */
function _sub_img_saveToRepo(blob, upc, replace) {
  var id = _sub_img_getFolderId();
  if (!id) throw new Error('pasta das imagens não configurada no código (SUBMITTAL_CFG.IMAGES_FOLDER_ID).');
  var folder = DriveApp.getFolderById(id);
  var replaced = 0;
  if (replace) {
    var it = folder.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      if (_sub_img_isImageName(f.getName()) && _sub_img_upcFromName(f.getName()) === upc) { f.setTrashed(true); replaced++; }
    }
  }
  var ext = _sub_img_extForMime(blob.getContentType()) || '.png';
  var file = folder.createFile(blob.copyBlob().setName(upc + ext));
  return { file: file, replaced: replaced };
}

/** Le o UPC normalizado de uma linha (coluna UPC), '' se nao houver. */
function _sub_img_rowUpc(sheet, colMap, row) {
  return colMap['UPC'] ? _sub_img_normUpc(sheet.getRange(row, colMap['UPC']).getDisplayValue()) : '';
}

/**
 * Processa as linhas editadas da coluna IMAGE. So age em celula com IMAGEM COLADA (nao
 * formula, nao texto). Cada linha devolve um resultado do gatilho (nota na celula IMAGE).
 */
function _sub_img_processPastedRows(sheet, colMap, startRow, endRow, isCatalog) {
  var col = colMap[SUBMITTAL_IMG.COLUMN];
  var n = endRow - startRow + 1;
  var rng = sheet.getRange(startRow, col, n, 1);
  var vals = rng.getValues();
  var forms = rng.getFormulas();
  var out = [];
  for (var i = 0; i < n; i++) {
    var row = startRow + i;
    if (forms[i][0] || !_sub_img_isCellImage(vals[i][0])) continue; // formula/texto/vazio: nada
    out.push(_sub_trg_safeRun(sheet, colMap, row, _sub_img_bindPasted(sheet, colMap, row, vals[i][0], isCatalog)));
  }
  return out;
}

function _sub_img_bindPasted(sheet, colMap, row, cellImage, isCatalog) {
  return function() {
    var res;
    try {
      res = isCatalog
        ? _sub_img_pastedInCatalog(sheet, colMap, row, cellImage)
        : _sub_img_pastedInObra(sheet, colMap, row, cellImage);
    } catch (err) {
      res = _sub_trg_result('error', err.message, { mark: true });
    }
    res.noteKey = SUBMITTAL_IMG.COLUMN; // aviso fica na celula IMAGE, nao na PDF
    return res;
  };
}

function _sub_img_pastedInCatalog(sheet, colMap, row, cellImage) {
  var item = String(sheet.getRange(row, colMap['ITEM']).getDisplayValue() || '').trim();
  var upc = _sub_img_rowUpc(sheet, colMap, row);
  if (!upc) return _sub_trg_result('blocked', '"' + (item || 'linha ' + row) + '": sem UPC — a imagem é guardada pelo UPC. Preencha o UPC e cole de novo.', { mark: true });
  var saved = _sub_img_saveToRepo(_sub_img_downloadPasted(cellImage), upc, true);
  return _sub_trg_result('ok', 'Imagem do UPC ' + upc + ' salva no repositório (' + saved.file.getName() + ')' +
    (saved.replaced ? ' — a anterior foi para a lixeira.' : '.'), { syncItem: item });
}

function _sub_img_pastedInObra(sheet, colMap, row, cellImage) {
  var item = String(sheet.getRange(row, colMap['ITEM']).getDisplayValue() || '').trim();
  if (!item) return _sub_trg_result('blocked', 'linha ' + row + ' sem ITEM — preencha o ITEM para guardar a imagem.', { mark: true });
  var itemCell = SharedUtils_numberToColumnLetter(colMap['ITEM']) + row;

  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    // Colou a imagem e o PDF em seguida: o registro (que segurava o lock) ja levou a imagem
    // para a base e pos a formula. Sem isto, a colada era "descartada" com aviso falso.
    if (sheet.getRange(row, colMap[SUBMITTAL_IMG.COLUMN]).getFormula()) {
      return _sub_trg_result('skip', 'imagem já tratada pelo registro do item.');
    }
    var existing = _sub_catalog_lookup(item);
    var catSheet = existing ? _sub_catalog_getSheet() : null;
    var catMap = catSheet ? _sub_getColumnMap(catSheet) : null;
    var upc = _sub_img_rowUpc(sheet, colMap, row) || (catSheet ? _sub_img_rowUpc(catSheet, catMap, existing.row) : '');

    if (!existing) return _sub_img_registerItem(sheet, colMap, row, item, itemCell);

    if (!catMap[SUBMITTAL_IMG.COLUMN]) {
      return _sub_trg_result('blocked', 'a DATA BASE não tem a coluna ' + SUBMITTAL_IMG.COLUMN + ' — crie-a para guardar a imagem.', { mark: true });
    }
    var dbCell = catSheet.getRange(existing.row, catMap[SUBMITTAL_IMG.COLUMN]);
    if (_sub_img_cellTaken(dbCell.getValue(), dbCell.getFormula())) {
      _sub_restoreOneFormula(sheet, colMap, row, SUBMITTAL_IMG.COLUMN, itemCell);
      return _sub_trg_result('exists', 'a DATA BASE já tem imagem de "' + item + '" (linha ' + existing.row +
        ') — a célula voltou a mostrar a de lá. Para trocar, cole na DATA BASE.', { syncItem: item });
    }
    if (existing.held) return _sub_trg_result('blocked', '"' + item + '" está em HOLD na DATA BASE.', { mark: true });
    if (!upc) return _sub_trg_result('blocked', '"' + item + '": sem UPC na obra nem na base — a imagem é guardada pelo UPC.', { mark: true });

    var saved = _sub_img_putInCatalog(cellImage, upc, dbCell);
    _sub_restoreOneFormula(sheet, colMap, row, SUBMITTAL_IMG.COLUMN, itemCell);
    return _sub_trg_result('ok', '"' + item + '": imagem guardada no repositório (' + saved.file.getName() + ') e na DATA BASE.', { syncItem: item });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Item novo registrado PELA IMAGEM (30/10/2026): imagem e PDF sao independentes — colar
 * so a foto ja cria a linha na DATA BASE (classificacao literal da obra, PDF em branco),
 * leva a imagem e poe as formulas. O PDF colado depois cai no ramo "item na base sem
 * arquivo" do registro e e anexado. Mesmas exigencias do registro pelo PDF
 * (DISCIPLINE/FOLDER/ROOM, linha livre) + UPC. Roda DENTRO do lock.
 */
function _sub_img_registerItem(sheet, colMap, row, item, itemCell) {
  var locked = _sub_trg_lockReason(sheet, colMap, row);
  if (locked) return _sub_trg_result('blocked', '"' + item + '": ' + locked, { mark: true });

  var read = function(key) {
    return colMap[key] ? _sub_cleanClassValue(sheet.getRange(row, colMap[key]).getDisplayValue()) : '';
  };
  var discipline = colMap['DISCIPLINE'] ? read('DISCIPLINE') : SUBMITTAL_CFG.DEFAULT_DISCIPLINE;
  var folder = read('FOLDER'), room = read('ROOM'), location = read('LOCATION');
  var missing = [];
  if (!discipline) missing.push('DISCIPLINE');
  if (!folder) missing.push('FOLDER');
  if (!room) missing.push('ROOM');
  if (missing.length) {
    return _sub_trg_result('blocked', 'item novo "' + item + '": falta ' + missing.join(', ') +
      '. Digite o valor e a imagem é registrada sozinha.', { mark: true });
  }
  if (!_sub_img_rowUpc(sheet, colMap, row)) {
    return _sub_trg_result('blocked', 'item novo "' + item + '": sem UPC — a imagem é guardada pelo UPC.', { mark: true });
  }

  _sub_catalog_writeEntry({ discipline: discipline, folder: folder, room: room, location: location,
    item: item, noPdfFallback: true });
  SpreadsheetApp.flush();

  var img = _sub_img_takeObraPaste(sheet, colMap, row, item);
  // PDF com algo colado/digitado na obra nao e coberto pela formula (vai ser registrado a parte)
  var keep = [];
  if (img.status === 'failed') keep.push(SUBMITTAL_IMG.COLUMN);
  if (colMap['PDF']) {
    var pdfCell = sheet.getRange(row, colMap['PDF']);
    if (!pdfCell.getFormula() && pdfCell.getValue() !== '') keep.push('PDF');
  }
  _sub_restoreLookupFormulas(sheet, colMap, row, itemCell, keep);
  var where = [discipline, folder, room].join(' / ');
  if (img.status === 'failed') {
    return _sub_trg_result('error', '"' + item + '" registrado na DATA BASE → ' + where +
      ', mas a imagem NÃO foi: ' + img.message, { mark: true });
  }
  return _sub_trg_result('ok', '"' + item + '" registrado na DATA BASE pela imagem → ' + where + ' (PDF pendente).', { syncItem: item });
}

/**
 * Baixa a imagem colada, salva "<UPC>.ext" no repositorio e poe na celula IMAGE da base.
 * CONFERE que a base ficou com a imagem: se nao ficou, lanca — quem chama nao troca a
 * imagem colada pela formula (senao a formula puxaria vazio e a imagem sumia da planilha).
 */
function _sub_img_putInCatalog(cellImage, upc, dbCell) {
  var blob = _sub_img_downloadPasted(cellImage);
  var saved = _sub_img_saveToRepo(blob, upc, true);
  dbCell.setValue(_sub_img_cellImageFromBlob(blob, upc, saved.file.getName()) || _sub_img_cellImage(saved.file, upc));
  SpreadsheetApp.flush();
  if (!_sub_img_isCellImage(dbCell.getValue())) {
    throw new Error('a DATA BASE não aceitou a imagem (' + saved.file.getName() + ', ' +
      Math.round(blob.getBytes().length / 1024) + ' KB) — ela ficou no repositório; tente uma imagem menor.');
  }
  return saved;
}

/**
 * Registro de item novo (PDF colado na obra): se a celula IMAGE da linha tem imagem COLADA,
 * ela vai para o repositorio e a base ANTES de as formulas voltarem. Antes o registro
 * cobria a imagem com a formula e so tentava achar "<UPC>.ext" no repositorio — se a
 * colagem tinha sido bloqueada (sem UPC) ou o arquivo nao entrava, a imagem sumia.
 * Roda DENTRO do lock do registro.
 * @returns {{status: string, message: string}} 'none' (nada colado) | 'moved' | 'failed'
 */
function _sub_img_takeObraPaste(sheet, colMap, row, itemName) {
  var col = colMap[SUBMITTAL_IMG.COLUMN];
  if (!col) return { status: 'none', message: '' };
  var cell = sheet.getRange(row, col);
  var value = cell.getValue();
  if (cell.getFormula() || !_sub_img_isCellImage(value)) return { status: 'none', message: '' };

  var entry = _sub_catalog_lookup(itemName);
  if (!entry) return { status: 'failed', message: 'o item não apareceu na DATA BASE.' };
  var cat = _sub_catalog_getSheet();
  var cm = _sub_getColumnMap(cat);
  if (!cm[SUBMITTAL_IMG.COLUMN]) return { status: 'failed', message: 'a DATA BASE não tem a coluna ' + SUBMITTAL_IMG.COLUMN + '.' };
  var upc = _sub_img_rowUpc(sheet, colMap, row) || _sub_img_rowUpc(cat, cm, entry.row);
  if (!upc) return { status: 'failed', message: 'sem UPC na obra nem na base — a imagem é guardada pelo UPC.' };

  try {
    _sub_img_putInCatalog(value, upc, cat.getRange(entry.row, cm[SUBMITTAL_IMG.COLUMN]));
  } catch (e) {
    return { status: 'failed', message: e.message };
  }
  return { status: 'moved', message: '' };
}

/**
 * Item recem-registrado: se o repositorio ja tem a imagem do UPC dele e a celula IMAGE
 * da base esta vazia, poe. Devolve true se pos. Chamado dentro do lock do registro.
 */
function _sub_img_fillCatalogItem(itemName) {
  if (!_sub_img_getFolderId()) return false;
  var entry = _sub_catalog_lookup(itemName);
  if (!entry) return false;
  var cat = _sub_catalog_getSheet();
  var cm = _sub_getColumnMap(cat);
  if (!cm[SUBMITTAL_IMG.COLUMN] || !cm['UPC']) return false;
  var cell = cat.getRange(entry.row, cm[SUBMITTAL_IMG.COLUMN]);
  if (_sub_img_cellTaken(cell.getValue(), cell.getFormula())) return false;
  var upc = _sub_img_rowUpc(cat, cm, entry.row);
  var file = _sub_img_findRepoFile(upc);
  if (!file) return false;
  cell.setValue(_sub_img_cellImage(file, upc));
  return true;
}
