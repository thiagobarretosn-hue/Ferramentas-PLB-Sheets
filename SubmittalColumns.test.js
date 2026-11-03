const assert = require('assert');
const { _sub_buildColumnMap } = require('./SubmittalColumns.gs');

// header com espaço sobrando (bate com o dado real: "FOLDER " tem espaço no fim)
const headers = ['#N', '#SUBMITTAL AMBAR', 'SUBMITTAL DATE', 'SUBMITTAL TITLE',
  'DISCIPLINE', 'FOLDER ', 'ROOM', 'LOCATION', 'UPC', 'ITEM', 'CREATOR',
  'STATUS', 'STATUS DATE', 'NOTE', 'PDF', 'LINK SUBMITTAL'];

const map = _sub_buildColumnMap(headers);

assert.strictEqual(map['DISCIPLINE'], 5, 'DISCIPLINE deveria ser a coluna 5');
assert.strictEqual(map['FOLDER'], 6, 'FOLDER (com espaco sobrando no header) deveria virar coluna 6');
assert.strictEqual(map['ITEM'], 10, 'ITEM deveria ser a coluna 10');
assert.strictEqual(map['LINK SUBMITTAL'], 16, 'LINK SUBMITTAL deveria ser a coluna 16');
assert.strictEqual(map['NAO EXISTE'], undefined, 'cabecalho inexistente nao deveria aparecer no mapa');

// ordem diferente não quebra nada — é exatamente o problema que isso resolve
const headersReordenados = ['ITEM', 'DISCIPLINE', 'STATUS'];
const map2 = _sub_buildColumnMap(headersReordenados);
assert.strictEqual(map2['ITEM'], 1);
assert.strictEqual(map2['DISCIPLINE'], 2);
assert.strictEqual(map2['STATUS'], 3);

// --- cabecalho fora da linha 1 (aba FIXTURES/ TYPE: tabela de unidades em cima) ---
const { _sub_findHeaderIndex, _sub_attachHeaderRow, _sub_headerRow, _sub_dataStartRow } = require('./SubmittalColumns.gs');
const fixtures = [
  ['UNIT ID', 'UNIT TYPE ', 'FLOOR', '', 'UNIT TYPE ', 'COUNTA of UNIT ID'],
  [101, '1BDR', '1st', '', '1BDR', 1],
  ['', '', '', '', '', ''],
  ['QTT TYPE', 'TYPE', 'FOLDER ', 'ROOM', 'LOCATION', 'UPC', 'ITEM', 'QTD', 'UOM', 'COST', 'TOTAL', 'PDF', 'LINK SUBMITTAL'],
  [1, '1BDR', 'FIXTURES', 'BATH', 'SHOWER', 101681, 'SHOWER HEAD TRIM', 1, 'EACH', 13.69, 1, 'x.pdf', '']
];
assert.strictEqual(_sub_findHeaderIndex(fixtures), 3, 'cabecalho e a linha com ITEM, nao a 1');
assert.strictEqual(_sub_findHeaderIndex([['ITEM DESC', 'X'], ['a', 'ITEM']]), 1, '"ITEM DESC" nao conta, so "ITEM" exato');
assert.strictEqual(_sub_findHeaderIndex([['A', 'B']]), -1, 'sem ITEM -> -1');

const m3 = _sub_attachHeaderRow(_sub_buildColumnMap(fixtures[3]), 4);
assert.strictEqual(m3['ITEM'], 7);
assert.strictEqual(m3['FOLDER'], 3, '"FOLDER " com espaco');
assert.strictEqual(m3['DISCIPLINE'], undefined, 'FIXTURES/ TYPE nao tem DISCIPLINE');
assert.strictEqual(_sub_headerRow(m3), 4);
assert.strictEqual(_sub_dataStartRow(m3), 5);
assert.deepStrictEqual(Object.keys(m3).indexOf('_headerRow'), -1, 'linha do cabecalho nao vira coluna');
assert.strictEqual(_sub_dataStartRow(_sub_buildColumnMap(headers)), 2, 'mapa sem linha guardada -> dados na 2');

// coluna repetida: vale a primeira (UNIT TYPE aparece 2x na tabela de unidades)
assert.strictEqual(_sub_buildColumnMap(['A', 'X', 'X'])['X'], 2);

// --- 29/10: "ITEM" solto numa tabela de cima nao rouba o lugar do cabecalho com PDF ---
const { _sub_headerScore } = require('./SubmittalColumns.gs');
assert.strictEqual(_sub_headerScore(['ITEM', 'PDF']), 2);
assert.strictEqual(_sub_headerScore([' item ', 'x']), 1);
assert.strictEqual(_sub_headerScore(['PDF']), 0, 'PDF sem ITEM nao e cabecalho');
assert.strictEqual(_sub_findHeaderIndex([['ITEM', 'QTD'], ['a'], ['ITEM', 'PDF']]), 2, 'ITEM+PDF vence ITEM solto');
assert.strictEqual(_sub_findHeaderIndex([['x'], ['ITEM', 'QTD'], ['b']]), 1, 'sem PDF: o ITEM solto vale');

// --- 29/10: cabecalho na linha 132 (antes so as 30 primeiras eram lidas) ---
// simula Sheet + CacheService: mede quantas linhas cada chamada le
const { _sub_getColumnMap } = require('./SubmittalColumns.gs');
function fakeSheet(grid) {
  const s = { reads: 0, grid };
  s.getLastColumn = () => Math.max(...grid.map(r => r.length));
  s.getLastRow = () => grid.length;
  s.getSheetId = () => 7;
  s.getRange = (r, c, n, w) => ({ getValues: () => { s.reads += n; return grid.slice(r - 1, r - 1 + n).map(row => Array.from({ length: w }, (_, i) => row[c - 1 + i] ?? '')); } });
  return s;
}
const store = {};
global.CacheService = { getDocumentCache: () => ({ get: k => store[k] || null, put: (k, v) => { store[k] = v; } }) };
const grid = [];
for (let i = 1; i <= 131; i++) grid.push(i === 5 ? ['ITEM', 'QTY'] : ['nota ' + i, '']); // tabela de cima com ITEM solto
grid.push(['QTT TYPE', 'ITEM', 'QTD', 'PDF']);                                             // linha 132
for (let i = 0; i < 400; i++) grid.push([1, 'ITEM ' + i, 1, 'x.pdf']);
const sh = fakeSheet(grid);
let cm = _sub_getColumnMap(sh);
assert.strictEqual(_sub_headerRow(cm), 132, 'acha o cabecalho na 132');
assert.strictEqual(cm['PDF'], 4);
assert.strictEqual(_sub_dataStartRow(cm), 133);
sh.reads = 0;
cm = _sub_getColumnMap(sh);
assert.strictEqual(_sub_headerRow(cm), 132);
assert.strictEqual(sh.reads, 1, 'segunda vez: le so a linha lembrada');
// inseriram 3 linhas acima: a lembrada vira dado -> varre de novo e acha a 135
grid.splice(0, 0, ['a'], ['b'], ['c']);
cm = _sub_getColumnMap(sh);
assert.strictEqual(_sub_headerRow(cm), 135, 'cabecalho andou: acha de novo');
// aba sem ITEM (5.COST.LIST): varre 1 vez; depois le so a linha 1 ate o tamanho mudar
const costGrid = [];
for (let i = 0; i < 600; i++) costGrid.push(['UCS' + i, 'MATERIAL ' + i]);
const cost = fakeSheet(costGrid);
cost.getSheetId = () => 9;
_sub_getColumnMap(cost);
assert.strictEqual(cost.reads, 600, 'primeira vez varre');
cost.reads = 0;
assert.strictEqual(_sub_headerRow(_sub_getColumnMap(cost)), 1);
assert.strictEqual(cost.reads, 1, 'segunda vez: so a linha 1');
costGrid.push(['QTT', 'ITEM', 'PDF']);
assert.strictEqual(_sub_headerRow(_sub_getColumnMap(cost)), 601, 'cresceu: varre de novo e acha');
// sem cache disponivel: ainda funciona
global.CacheService = { getDocumentCache: () => { throw new Error('sem cache'); } };
assert.strictEqual(_sub_headerRow(_sub_getColumnMap(fakeSheet(grid))), 135);
delete global.CacheService;

console.log('OK: SubmittalColumns.test.js — todos os asserts passaram');
