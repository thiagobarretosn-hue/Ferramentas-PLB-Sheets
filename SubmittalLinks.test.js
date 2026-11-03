const assert = require('assert');
const {
  _sub_isDriveUrl, _sub_extractDriveId, _sub_isDriveFolderUrl,
  _sub_isPdfBytes, _sub_cleanClassValue, _sub_quoteSheetName, _sub_extractFolderId
} = require('./SubmittalLinks.gs');

const ID = '1oxWxJT8fZEc7UBYWwjS-gL_AO-ADCAOy';

// --- _sub_extractDriveId ---
assert.strictEqual(
  _sub_extractDriveId('https://drive.google.com/open?id=' + ID + '&usp=drive_fs'), ID,
  'link do Drive para Desktop (open?id=...&usp=drive_fs) — o caso do servidor H:'
);
assert.strictEqual(
  _sub_extractDriveId('https://drive.google.com/file/d/' + ID + '/view?usp=sharing'), ID, 'file/d/ID/view');
assert.strictEqual(
  _sub_extractDriveId('https://docs.google.com/document/d/' + ID + '/edit'), ID, 'Google Doc');
assert.strictEqual(
  _sub_extractDriveId('https://drive.google.com/uc?export=download&id=' + ID), ID, 'uc?id=');
assert.strictEqual(
  _sub_extractDriveId('https://drive.usercontent.google.com/download?id=' + ID), ID, 'usercontent');
assert.strictEqual(
  _sub_extractDriveId('  https://drive.google.com/open?id=' + ID + '  '), ID, 'espaco nas pontas');

// link da internet NUNCA vira ID do Drive, mesmo parecendo
assert.strictEqual(
  _sub_extractDriveId('https://files.zurn.com/download?id=1234567890abcdef'), null,
  'site de fabricante com ?id= nao e Drive');
assert.strictEqual(
  _sub_extractDriveId('https://www.site.com/d/1234567890abcdef/cutsheet.pdf'), null,
  'site com /d/ no caminho nao e Drive');
assert.strictEqual(
  _sub_extractDriveId('https://drive.google.com/drive/folders/' + ID), null, 'pasta nao e arquivo');
assert.strictEqual(_sub_extractDriveId(''), null, 'vazio');
assert.strictEqual(_sub_extractDriveId(null), null, 'null');

// --- _sub_isDriveUrl / _sub_isDriveFolderUrl ---
assert.strictEqual(_sub_isDriveUrl('https://drive.google.com/open?id=' + ID), true);
assert.strictEqual(_sub_isDriveUrl('https://www.nibco.com/x.pdf'), false);
assert.strictEqual(_sub_isDriveFolderUrl('https://drive.google.com/drive/folders/' + ID + '?usp=sharing'), true);
assert.strictEqual(_sub_isDriveFolderUrl('https://drive.google.com/file/d/' + ID + '/view'), false);

// --- _sub_isPdfBytes ---
const pdf = [0x25, 0x50, 0x44, 0x46, 0x2D, 0x31, 0x2E, 0x37];             // %PDF-1.7
const pdfSigned = [37, 80, 68, 70, 45, 49, 46, 55, -30, -29, -49, -45];   // bytes com sinal (GAS)
const pdfComLixo = [0xEF, 0xBB, 0xBF, 0x0A].concat(pdf);                   // BOM + quebra antes
const html = [0x3C, 0x21, 0x44, 0x4F, 0x43, 0x54, 0x59, 0x50, 0x45];      // <!DOCTYPE
assert.strictEqual(_sub_isPdfBytes(pdf), true, '%PDF no inicio');
assert.strictEqual(_sub_isPdfBytes(pdfSigned), true, 'bytes com sinal');
assert.strictEqual(_sub_isPdfBytes(pdfComLixo), true, 'lixo antes do %PDF');
assert.strictEqual(_sub_isPdfBytes(html), false, 'pagina html (site devolveu erro em vez do arquivo)');
assert.strictEqual(_sub_isPdfBytes([]), false, 'vazio');
assert.strictEqual(_sub_isPdfBytes(null), false, 'null');

// --- _sub_cleanClassValue ---
assert.strictEqual(_sub_cleanClassValue('  PLUMBING '), 'PLUMBING');
assert.strictEqual(_sub_cleanClassValue('#N/A'), '', 'XLOOKUP de item novo nao vira nome de pasta');
assert.strictEqual(_sub_cleanClassValue('#REF!'), '');
assert.strictEqual(_sub_cleanClassValue('#2 BATH'), '#2 BATH', 'texto comecando com # que nao e erro fica');
assert.strictEqual(_sub_cleanClassValue(null), '');

// --- _sub_quoteSheetName ---
assert.strictEqual(_sub_quoteSheetName('PYI'), "'PYI'");
assert.strictEqual(_sub_quoteSheetName("OBRA D'AGUA"), "'OBRA D''AGUA'");

// --- _sub_extractFolderId (campo "pasta pai") ---
assert.strictEqual(_sub_extractFolderId('https://drive.google.com/drive/folders/' + ID + '?usp=sharing'), ID, '/folders/');
assert.strictEqual(_sub_extractFolderId('https://drive.google.com/drive/u/0/folders/' + ID), ID, 'conta /u/0/');
assert.strictEqual(_sub_extractFolderId('https://drive.google.com/open?id=' + ID + '&usp=drive_fs'), ID, 'Drive para Desktop');
assert.strictEqual(_sub_extractFolderId('  ' + ID + ' '), ID, 'ID puro');
assert.strictEqual(_sub_extractFolderId('https://site.com/x?id=1234567890abcdef'), '', 'site da internet nao vale');
assert.strictEqual(_sub_extractFolderId('SUBMITTALS'), '', 'nome de pasta nao e ID');
assert.strictEqual(_sub_extractFolderId(''), '');

console.log('OK: SubmittalLinks.test.js — todos os asserts passaram');
