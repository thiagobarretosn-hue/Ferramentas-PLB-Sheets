/**
 * @fileoverview Links da coluna PDF — funcoes puras (sem chamada de servico), testaveis via node.
 *
 * Trazido do LogOcorrencias (Imagens.gs), onde essas regras foram pagas em producao:
 *   - so URL do Google Drive/Docs vira ID de arquivo; link da internet nunca e tratado como Drive
 *   - PDF se reconhece pelos BYTES ("%PDF"), nao pelo tipo que o Drive ou o site informam
 */

/** True se a URL e do Google Drive/Docs (unico caso em que existe ID de arquivo). */
function _sub_isDriveUrl(url) {
  return /^https?:\/\/(drive|docs|drive\.usercontent)\.google\.com\//i.test(String(url || '').trim());
}

/**
 * Extrai o ID de um ARQUIVO a partir de uma URL do Google Drive/Docs:
 *   /file/d/ID, /document/d/ID (e spreadsheets/presentation/forms), /d/ID,
 *   open?id=ID (link do Drive para Desktop, com &usp=drive_fs), uc?id=ID.
 * Devolve null para link da internet e para link de pasta (/folders/ID).
 *
 * Antes a regex rodava em QUALQUER url: um link de fabricante com "?id=..." ou "/d/..."
 * virava "ID do Drive", o DriveApp nao achava e o download pela web nunca era tentado.
 */
function _sub_extractDriveId(url) {
  var u = String(url || '').trim();
  if (!_sub_isDriveUrl(u)) return null;
  if (/\/folders\//i.test(u)) return null;

  var m = u.match(/\/(?:file|document|spreadsheets|presentation|forms)\/d\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  m = u.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  m = u.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  return null;
}

/** True se a URL e de uma PASTA do Drive (/folders/ID) — nao serve como arquivo. */
function _sub_isDriveFolderUrl(url) {
  var u = String(url || '').trim();
  return _sub_isDriveUrl(u) && /\/folders\/[a-zA-Z0-9_-]{10,}/i.test(u);
}

/**
 * True se os bytes sao de um PDF: a assinatura "%PDF" aparece no comeco do arquivo
 * (a especificacao tolera lixo antes dela, dentro dos primeiros 1024 bytes).
 * O GAS devolve bytes com sinal — por isso o & 0xFF.
 *
 * @param {number[]} bytes
 * @returns {boolean}
 */
function _sub_isPdfBytes(bytes) {
  if (!bytes || bytes.length < 4) return false;
  var limit = Math.min(bytes.length - 3, 1024);
  for (var i = 0; i < limit; i++) {
    if ((bytes[i] & 0xFF) === 0x25 && (bytes[i + 1] & 0xFF) === 0x50 &&
        (bytes[i + 2] & 0xFF) === 0x44 && (bytes[i + 3] & 0xFF) === 0x46) return true;
  }
  return false;
}

/**
 * Valor de classificacao (DISCIPLINE/FOLDER/ROOM/LOCATION) lido da celula, limpo.
 * Erro de formula ("#N/A" do XLOOKUP de um item que ainda nao esta na base) conta como
 * VAZIO — senao o arquivo era organizado numa pasta chamada "#N/A".
 */
function _sub_cleanClassValue(v) {
  var s = String(v == null ? '' : v).trim();
  return /^#(N\/A|REF!|VALUE!|NAME\?|ERROR!|DIV\/0!|NUM!|NULL!)/i.test(s) ? '' : s;
}

/**
 * ID de PASTA do Drive a partir do que o usuario cola no campo "pasta pai":
 *   .../folders/ID, open?id=ID (link do Drive para Desktop, igual para arquivo e pasta),
 *   ou o ID puro. Devolve '' se nao reconhecer.
 */
function _sub_extractFolderId(input) {
  var u = String(input || '').trim();
  if (!u) return '';
  var m = u.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (_sub_isDriveUrl(u)) {
    m = u.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
    return m ? m[1] : '';
  }
  // ID do Drive tem 28 ou 33 caracteres; o minimo de 20 evita confundir nome de pasta
  // sem espaco ("SUBMITTALS_2026") com ID
  return /^[a-zA-Z0-9_-]{20,}$/.test(u) ? u : '';
}

/** Nome de aba para notacao A1: apostrofo dobrado ('Obra d''Agua'!A1). */
function _sub_quoteSheetName(name) {
  return "'" + String(name || '').replace(/'/g, "''") + "'";
}

if (typeof module !== 'undefined') {
  module.exports = {
    _sub_isDriveUrl: _sub_isDriveUrl,
    _sub_extractDriveId: _sub_extractDriveId,
    _sub_isDriveFolderUrl: _sub_isDriveFolderUrl,
    _sub_isPdfBytes: _sub_isPdfBytes,
    _sub_cleanClassValue: _sub_cleanClassValue,
    _sub_quoteSheetName: _sub_quoteSheetName,
    _sub_extractFolderId: _sub_extractFolderId
  };
}
