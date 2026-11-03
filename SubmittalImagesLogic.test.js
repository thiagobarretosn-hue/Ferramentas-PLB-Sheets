const assert = require('assert');
const { _sub_img_isImageName, _sub_img_upcFromName, _sub_img_normUpc, _sub_img_index } = require('./SubmittalImagesLogic.gs');

// --- nome -> UPC ---
assert.strictEqual(_sub_img_upcFromName('101681.jpg'), '101681');
assert.strictEqual(_sub_img_upcFromName('101681 (2).PNG'), '101681', 'copia do Windows');
assert.strictEqual(_sub_img_upcFromName('UPC 101681 front.jpeg'), '101681', 'texto em volta');
assert.strictEqual(_sub_img_upcFromName('foto.jpg'), '', 'sem numero');
assert.strictEqual(_sub_img_upcFromName('1234.jpg'), '', 'numero curto demais nao e UPC');

assert.strictEqual(_sub_img_isImageName('101681.webp'), true);
assert.strictEqual(_sub_img_isImageName('101681.pdf'), false, 'PDF nao vai para a celula');

// --- UPC da planilha ---
assert.strictEqual(_sub_img_normUpc(101681), '101681', 'numero');
assert.strictEqual(_sub_img_normUpc(' 101681 '), '101681', 'texto com espaco');
assert.strictEqual(_sub_img_normUpc('101681.0'), '101681', 'numero formatado');
assert.strictEqual(_sub_img_normUpc(''), '');
assert.strictEqual(_sub_img_normUpc('N/A'), '');

// --- 30/10: codigo alfanumerico no lugar do UPC (5.COST.LIST: "MISCFRA") ---
assert.strictEqual(_sub_img_normUpc('MISCFRA'), 'MISCFRA');
assert.strictEqual(_sub_img_normUpc(' miscfra '), 'MISCFRA', 'caixa nao importa');
assert.strictEqual(_sub_img_normUpc('#N/A'), '', 'erro de formula nao e codigo');
assert.strictEqual(_sub_img_normUpc('1234'), '', 'numero curto continua fora');
assert.strictEqual(_sub_img_upcFromName('MISCFRA.png'), 'MISCFRA');
assert.strictEqual(_sub_img_upcFromName('MISCFRA (2).png'), 'MISCFRA', 'copia do Windows');
assert.strictEqual(_sub_img_upcFromName('logo.png'), '', 'nome curto nao vira codigo');
const idx2 = _sub_img_index([{ name: 'MISCFRA (2).png', id: 'x' }, { name: 'miscfra.png', id: 'y' }]);
assert.strictEqual(idx2.byUpc['MISCFRA'].id, 'y', 'nome exato vence, sem olhar a caixa');

// --- indice ---
const idx = _sub_img_index([
  { name: '101681 (2).jpg', id: 'b' },
  { name: '101681.jpg', id: 'a' },
  { name: '101682.png', id: 'c' },
  { name: 'leia-me.txt', id: 'd' },
  { name: 'logo.png', id: 'e' },
]);
assert.strictEqual(idx.byUpc['101681'].id, 'a', 'nome exato vence a copia');
assert.strictEqual(idx.byUpc['101682'].id, 'c');
assert.deepStrictEqual(idx.duplicates['101681'], ['101681.jpg', '101681 (2).jpg'], 'repetidos listados');
assert.deepStrictEqual(idx.ignored.sort(), ['leia-me.txt', 'logo.png'], 'nao-imagem e imagem sem UPC ficam de fora');

// --- formato pelos bytes (imagem colada na celula) ---
const { _sub_img_sniffMime, _sub_img_extForMime } = require('./SubmittalImagesLogic.gs');
assert.strictEqual(_sub_img_sniffMime([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 0]), 'image/png');
assert.strictEqual(_sub_img_sniffMime([-1, -40, -1, -32, 0, 16, 74, 70, 73, 70, 0, 1]), 'image/jpeg', 'bytes com sinal (GAS)');
assert.strictEqual(_sub_img_sniffMime([0x52, 0x49, 0x46, 0x46, 0, 0, 0, 0, 0x57, 0x45, 0x42, 0x50]), 'image/webp');
assert.strictEqual(_sub_img_sniffMime([0x3C, 0x68, 0x74, 0x6D, 0x6C, 0, 0, 0, 0, 0, 0, 0]), '', 'html nao e imagem');
assert.strictEqual(_sub_img_sniffMime([1, 2]), '', 'curto demais');
assert.strictEqual(_sub_img_extForMime('image/jpeg'), '.jpg');
assert.strictEqual(_sub_img_extForMime('application/octet-stream'), '');

console.log('OK: SubmittalImagesLogic.test.js — todos os asserts passaram');
