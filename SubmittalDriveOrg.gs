/**
 * @fileoverview Organizacao automatica de cut-sheets no Shared Drive fixo (02-PRECON).
 * Estrutura: <RAIZ FIXA>/DISCIPLINE/FOLDER/ROOM/<ITEM>.pdf
 * Raiz fixa e global — nao configuravel por obra/aba (repositorio unico e geral).
 */

function _sub_buildFolderPath(discipline, folder, room) {
  var clean = function(s) { return String(s || '').trim(); };
  var segments = [clean(discipline), clean(folder), clean(room)];
  if (segments.some(function(s) { return !s; })) {
    throw new Error('DISCIPLINE/FOLDER/ROOM incompletos — não é possível organizar o arquivo.');
  }
  return segments;
}

function _sub_getOrCreateNestedFolder(rootFolder, segments) {
  var folder = rootFolder;
  for (var i = 0; i < segments.length; i++) {
    var name = segments[i];
    var it = folder.getFoldersByName(name);
    folder = it.hasNext() ? it.next() : folder.createFolder(name);
  }
  return folder;
}

/** Pasta-destino <RAIZ>/DISCIPLINE/FOLDER/ROOM (cria os niveis que faltarem). */
function _sub_org_getTargetFolder(discipline, folder, room) {
  var segments = _sub_buildFolderPath(discipline, folder, room);
  var root = DriveApp.getFolderById(SUBMITTAL_CFG.PRECON_ROOT_FOLDER_ID);
  return _sub_getOrCreateNestedFolder(root, segments);
}

/** True se o arquivo ja tem essa pasta como pai (guard "ja feito"). */
function _sub_org_fileIsIn(file, folder) {
  var ps = file.getParents();
  var p = ps.hasNext() ? ps.next() : null;
  return !!p && p.getId() === folder.getId();
}

/** Move o arquivo pra pasta certa SE ainda nao estiver la (Shared Drive: 1 pai so). */
function _sub_org_ensureFileLocation(file, targetFolder) {
  var parents = file.getParents();
  var currentParent = parents.hasNext() ? parents.next() : null;
  if (currentParent && currentParent.getId() === targetFolder.getId()) return file;
  return file.moveTo(targetFolder);
}

/**
 * True se o arquivo esta em qualquer nivel dentro da raiz fixa do repositorio (02-PRECON).
 * Sobe a cadeia de pais (Shared Drive: 1 pai por item) ate achar a raiz ou o topo.
 */
function _sub_isUnderRoot(file) {
  var rootId = SUBMITTAL_CFG.PRECON_ROOT_FOLDER_ID;
  var seen = {};
  var stack = [];
  var ps = file.getParents();
  while (ps.hasNext()) stack.push(ps.next());
  while (stack.length) {
    var f = stack.pop();
    var id = f.getId();
    if (id === rootId) return true;
    if (seen[id]) continue;
    seen[id] = true;
    var pp = f.getParents();
    while (pp.hasNext()) stack.push(pp.next());
  }
  return false;
}

/**
 * Abre um arquivo do Drive pelo ID, com erro que diz O QUE deu errado. Antes a falha era
 * engolida e o fluxo caia no download pela web, que falhava de novo com mensagem generica.
 *   - atalho (shortcut)  -> segue para o arquivo de verdade
 *   - ID de pasta        -> erro claro (o link "open?id=" do Drive para Desktop e identico
 *                           para arquivo e para pasta; so o Drive sabe qual e)
 *   - sem acesso         -> erro lembrando que o gatilho roda com a conta de quem ATIVOU
 */
function _sub_org_openDriveFile(id) {
  var file;
  try {
    file = DriveApp.getFileById(id);
  } catch (e) {
    var isFolder = false;
    try { DriveApp.getFolderById(id); isFolder = true; } catch (e2) { /* nao e pasta */ }
    if (isFolder) throw new Error('o link é de uma PASTA do Drive, não de um arquivo. Copie o link do PDF.');
    throw new Error('sem acesso ao arquivo do Drive (' + e.message + '). A automação roda com a ' +
      'conta de quem a ativou — essa conta precisa enxergar o arquivo.');
  }

  var mime = file.getMimeType();
  if (mime === MimeType.FOLDER) {
    throw new Error('o link é de uma PASTA do Drive, não de um arquivo. Copie o link do PDF.');
  }
  if (mime === MimeType.SHORTCUT) {
    var targetId = file.getTargetId();
    if (!targetId) throw new Error('atalho do Drive sem destino: "' + file.getName() + '".');
    try {
      file = DriveApp.getFileById(targetId);
    } catch (e3) {
      throw new Error('atalho "' + file.getName() + '" aponta para um arquivo sem acesso (' + e3.message + ').');
    }
    if (file.getMimeType() === MimeType.FOLDER) {
      throw new Error('o atalho aponta para uma PASTA, não para um arquivo.');
    }
  }
  return file;
}

/**
 * Classifica um arquivo do Drive para a organizacao:
 *   'pdf'     tipo PDF
 *   'google'  Doc/Sheet/Slide nativo -> exportar como PDF
 *   'pdfraw'  tipo generico (octet-stream...) mas o CONTEUDO e PDF — comum em arquivo que
 *             subiu pelo Drive para Desktop sem extensao ou de um sistema externo
 *   'other'   nao e PDF
 */
function _sub_org_fileKind(file) {
  var mime = String(file.getMimeType() || '');
  if (mime === MimeType.PDF) return 'pdf';
  if (mime.indexOf('application/vnd.google-apps') === 0) return 'google';
  try {
    if (_sub_isPdfBytes(file.getBlob().getBytes())) return 'pdfraw';
  } catch (e) { /* arquivo grande demais pra baixar: fica como 'other' */ }
  return 'other';
}

/**
 * Coloca o arquivo referenciado por refUrl na pasta-destino <RAIZ>/DISCIPLINE/FOLDER/ROOM,
 * com o nome <ITEM>.pdf. Regra de mover vs copiar:
 *   - ja existe arquivo com esse nome no destino -> reusa (idempotente)
 *   - arquivo do Drive DENTRO da raiz -> MOVE (reorganiza) + renomeia
 *   - arquivo do Drive FORA da raiz  -> COPIA pra dentro (deixa o original onde esta)
 *   - Google Doc/Sheet/Slide         -> exporta como PDF no destino
 *   - link web (nao-Drive)           -> baixa e cria no destino
 * Arquivo do Drive que nao e PDF (nem pelo conteudo) lanca erro — antes era copiado e
 * renomeado para ".pdf" sem ser PDF, e so quebrava la na montagem do submittal.
 * Retorna o File final no destino.
 */
function _sub_org_placeRefInTarget(refUrl, itemName, discipline, folder, room) {
  var target = _sub_org_getTargetFolder(discipline, folder, room);
  var name = String(itemName || '').trim() + '.pdf';

  var byName = target.getFilesByName(name);
  if (byName.hasNext()) return byName.next();

  var driveId = _sub_extractDriveId(refUrl);
  if (driveId) {
    var file = _sub_org_openDriveFile(driveId);
    var kind = _sub_org_fileKind(file);

    if (kind === 'other') {
      throw new Error('"' + file.getName() + '" não é PDF (tipo ' + file.getMimeType() + ') — a organização exige PDF.');
    }
    if (kind === 'google') {
      return target.createFile(file.getAs('application/pdf').setName(name));
    }
    if (_sub_isUnderRoot(file)) {
      file.setName(name);
      return _sub_org_ensureFileLocation(file, target); // dentro da raiz -> move
    }
    if (kind === 'pdfraw') {
      // copia pelo conteudo, ja com o tipo certo (makeCopy carregaria o tipo generico)
      return target.createFile(file.getBlob().setContentType(MimeType.PDF).setName(name));
    }
    return file.makeCopy(name, target); // fora da raiz -> copia
  }

  var resolved = _sub_resolveBlob(refUrl); // pasta/Drive sem ID -> erro claro; web -> baixa
  if (resolved.kind !== 'pdf') {
    throw new Error('o link não devolveu um PDF ("' + resolved.name + '"). Baixe o PDF e cole o arquivo do Drive.');
  }
  return target.createFile(resolved.blob.setName(name));
}

/**
 * Monta o request de batchUpdate que escreve um SMART CHIP de arquivo do Drive numa celula.
 * A Sheets API (jun/2025+) exige: userEnteredValue com '@' de placeholder por chip +
 * chipRuns com richLinkProperties.uri. So aceita link de arquivo do Drive como chip.
 * Funcao pura (sem chamada de servico) — testavel via node.
 *
 * @param {number} sheetId - gid da aba (sheet.getSheetId())
 * @param {number} row - linha 1-indexed
 * @param {number} col - coluna 1-indexed
 * @param {string} fileUrl - URL do arquivo no Drive
 * @returns {Object} request pronto para Sheets.Spreadsheets.batchUpdate({requests:[req]}, ssId)
 */
function _sub_buildChipRequest(sheetId, row, col, fileUrl) {
  return {
    updateCells: {
      rows: [{
        values: [{
          userEnteredValue: { stringValue: '@' },
          chipRuns: [{ startIndex: 0, chip: { richLinkProperties: { uri: fileUrl } } }]
        }]
      }],
      fields: 'userEnteredValue,chipRuns',
      start: { sheetId: sheetId, rowIndex: row - 1, columnIndex: col - 1 }
    }
  };
}

/** Escreve um smart chip de arquivo do Drive na celula (row, col) da aba. */
function _sub_writeFileChip(sheet, row, col, fileUrl) {
  var ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  var req = _sub_buildChipRequest(sheet.getSheetId(), row, col, fileUrl);
  Sheets.Spreadsheets.batchUpdate({ requests: [req] }, ssId);
}

if (typeof module !== 'undefined') {
  module.exports = {
    _sub_buildFolderPath: _sub_buildFolderPath,
    _sub_buildChipRequest: _sub_buildChipRequest
  };
}
