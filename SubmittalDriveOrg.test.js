const assert = require('assert');
const { _sub_buildFolderPath, _sub_buildChipRequest } = require('./SubmittalDriveOrg.gs');

assert.deepStrictEqual(
  _sub_buildFolderPath('PLUMBING', 'FIXTURES', 'BATH'),
  ['PLUMBING', 'FIXTURES', 'BATH'],
  'deve retornar os 3 segmentos limpos, na ordem DISCIPLINE > FOLDER > ROOM'
);
assert.deepStrictEqual(
  _sub_buildFolderPath('  Plumbing  ', ' Fixtures ', ' Bath '),
  ['Plumbing', 'Fixtures', 'Bath'],
  'deve aparar espaco nas pontas, mas preservar a caixa original (nome de pasta legivel)'
);

assert.throws(
  function() { _sub_buildFolderPath('', 'FIXTURES', 'BATH'); },
  /incompletos/,
  'DISCIPLINE vazio deve lancar erro'
);
assert.throws(
  function() { _sub_buildFolderPath('PLUMBING', '', 'BATH'); },
  /incompletos/,
  'FOLDER vazio deve lancar erro'
);
assert.throws(
  function() { _sub_buildFolderPath('PLUMBING', 'FIXTURES', ''); },
  /incompletos/,
  'ROOM vazio deve lancar erro'
);

// --- _sub_buildChipRequest (estrutura do smart chip pra Sheets API) ---
var chipReq = _sub_buildChipRequest(123456, 5, 15, 'https://drive.google.com/file/d/ABC/view');
var uc = chipReq.updateCells;
assert.strictEqual(uc.rows[0].values[0].userEnteredValue.stringValue, '@', 'placeholder @ obrigatorio no userEnteredValue');
assert.strictEqual(uc.rows[0].values[0].chipRuns[0].chip.richLinkProperties.uri,
  'https://drive.google.com/file/d/ABC/view', 'uri do arquivo no richLinkProperties');
assert.strictEqual(uc.rows[0].values[0].chipRuns[0].startIndex, 0, 'chip comeca no indice 0');
assert.strictEqual(uc.fields, 'userEnteredValue,chipRuns', 'fields mask deve cobrir os dois campos');
assert.strictEqual(uc.start.sheetId, 123456, 'sheetId (gid) da aba');
assert.strictEqual(uc.start.rowIndex, 4, 'rowIndex e 0-indexed (linha 5 -> 4)');
assert.strictEqual(uc.start.columnIndex, 14, 'columnIndex e 0-indexed (coluna 15 -> 14)');

console.log('OK: SubmittalDriveOrg.test.js — todos os asserts passaram');
