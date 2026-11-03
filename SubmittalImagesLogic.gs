/**
 * @fileoverview Imagens dos produtos — regras puras (sem servico), testaveis via node.
 * As imagens chegam numa pasta do Drive, nomeadas pelo UPC ("101681.jpg", "101681 (2).png",
 * "101681-front.jpg"...). Aqui so se decide qual arquivo e de qual UPC.
 */

var _SUB_IMG_EXT = /\.(jpe?g|png|gif|webp|bmp)$/i;

/** True se o nome e de imagem que o Sheets mostra na celula. */
function _sub_img_isImageName(name) {
  return _SUB_IMG_EXT.test(String(name || '').trim());
}

/**
 * UPC de um nome de arquivo, sem a extensao: o PRIMEIRO numero com 5+ digitos; sem ele,
 * o nome inteiro se for um codigo (letras/numeros, 5+, com letra — "MISCFRA.png"), em
 * maiusculas. Copia do Windows " (2)" nao conta.
 * "101681.jpg" -> "101681" · "UPC 101681 front.png" -> "101681" · "MISCFRA.png" -> "MISCFRA" · "foto.jpg" -> ''
 */
function _sub_img_upcFromName(name) {
  var base = String(name || '').trim().replace(_SUB_IMG_EXT, '');
  var m = base.match(/(\d{5,})/);
  if (m) return m[1];
  return _sub_img_codeOf(base.replace(/\s*\(\d+\)\s*$/, ''));
}

/** Codigo alfanumerico (30/10/2026: o 5.COST.LIST tem "MISCFRA" no lugar do UPC). '' se nao for. */
function _sub_img_codeOf(s) {
  s = String(s || '').trim().toUpperCase();
  return /^[A-Z0-9_-]{5,}$/.test(s) && /[A-Z]/.test(s) ? s : '';
}

/** UPC como aparece na planilha (numero, texto, "101681.0", codigo "MISCFRA") -> chave do arquivo. */
function _sub_img_normUpc(v) {
  var s = String(v == null ? '' : v).trim();
  if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
  if (/^\d{5,}$/.test(s)) return s;
  return _sub_img_codeOf(s);
}

/**
 * Indexa arquivos por UPC. Com varios arquivos do mesmo UPC vence o de nome exato
 * ("101681.jpg"); senao o primeiro em ordem alfabetica — e os outros viram "repetidos".
 * @param {Array<{name: string, id: string}>} files
 * @returns {{byUpc: Object, duplicates: Object, ignored: string[]}}
 */
function _sub_img_index(files) {
  var groups = {};
  var ignored = [];
  (files || []).forEach(function(f) {
    if (!_sub_img_isImageName(f.name)) { ignored.push(f.name); return; }
    var upc = _sub_img_upcFromName(f.name);
    if (!upc) { ignored.push(f.name); return; }
    (groups[upc] = groups[upc] || []).push(f);
  });
  var byUpc = {};
  var duplicates = {};
  Object.keys(groups).forEach(function(upc) {
    var g = groups[upc].slice().sort(function(a, b) {
      var ea = String(a.name).replace(_SUB_IMG_EXT, '').trim().toUpperCase() === upc ? 0 : 1;
      var eb = String(b.name).replace(_SUB_IMG_EXT, '').trim().toUpperCase() === upc ? 0 : 1;
      return ea - eb || String(a.name).localeCompare(String(b.name));
    });
    byUpc[upc] = g[0];
    if (g.length > 1) duplicates[upc] = g.map(function(x) { return x.name; });
  });
  return { byUpc: byUpc, duplicates: duplicates, ignored: ignored };
}

/**
 * Formato real da imagem pelos bytes (assinatura). O Content-Type da imagem colada na
 * celula as vezes vem generico (application/octet-stream) — regra paga no LogOcorrencias.
 * @param {number[]} bytes bytes do blob (com sinal, como o GAS devolve)
 * @returns {string} mime ou '' se nao reconhecer
 */
function _sub_img_sniffMime(bytes) {
  if (!bytes || bytes.length < 12) return '';
  var b = [];
  for (var i = 0; i < 12; i++) b.push(bytes[i] & 0xFF);
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4E && b[3] === 0x47) return 'image/png';
  if (b[0] === 0xFF && b[1] === 0xD8 && b[2] === 0xFF) return 'image/jpeg';
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x38) return 'image/gif';
  if (b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 &&
      b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'image/webp';
  if (b[0] === 0x42 && b[1] === 0x4D) return 'image/bmp';
  return '';
}

/** Extensao do arquivo pelo mime (".png", ".jpg"...); '' se nao for imagem conhecida. */
function _sub_img_extForMime(mime) {
  return ({ 'image/png': '.png', 'image/jpeg': '.jpg', 'image/jpg': '.jpg', 'image/gif': '.gif',
    'image/webp': '.webp', 'image/bmp': '.bmp' })[String(mime || '').toLowerCase()] || '';
}

if (typeof module !== 'undefined') {
  module.exports = {
    _sub_img_sniffMime: _sub_img_sniffMime,
    _sub_img_extForMime: _sub_img_extForMime,
    _sub_img_isImageName: _sub_img_isImageName,
    _sub_img_upcFromName: _sub_img_upcFromName,
    _sub_img_normUpc: _sub_img_normUpc,
    _sub_img_codeOf: _sub_img_codeOf,
    _sub_img_index: _sub_img_index
  };
}
