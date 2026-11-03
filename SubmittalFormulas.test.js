const assert = require('assert');
const { _sub_buildLookupFormulas, _sub_dbColsFromMap } = require('./SubmittalFormulas.gs');

// Sem dbCols: layout historico da DATA BASE (A..G), tudo dentro de IFERROR
var f = _sub_buildLookupFormulas('J5');
assert.strictEqual(f.DISCIPLINE,
  "=IFERROR(XLOOKUP(J5,'DATA BASE SUBMITTAL'!$F:$F,'DATA BASE SUBMITTAL'!A:A),\"\")",
  'DISCIPLINE na coluna A, chave ITEM na F');
assert.strictEqual(f.FOLDER,
  "=IFERROR(XLOOKUP(J5,'DATA BASE SUBMITTAL'!$F:$F,'DATA BASE SUBMITTAL'!B:B),\"\")",
  'igual a formula real da aba FIXTURES/ TYPE (C17)');
assert.strictEqual(f.PDF,
  "=IFERROR(XLOOKUP(J5,'DATA BASE SUBMITTAL'!$F:$F,'DATA BASE SUBMITTAL'!G:G),\"\")",
  'PDF espelha o chip da coluna G da DATA BASE');
assert.strictEqual(f.IMAGE, undefined, 'sem coluna IMAGE na base, nao ha formula de imagem');
assert.strictEqual(f.UPC,
  "=IFERROR(INDEX('5.COST.LIST'!$C:$H,MATCH(J5,'5.COST.LIST'!$F:$F,0),1),\"\")",
  'UPC via INDEX/MATCH no 5.COST.LIST');

// Com dbCols vindo do cabecalho: base com IMAGE inserida na H e ITEM movido
var g = _sub_buildLookupFormulas('G17', { DISCIPLINE: 'A', FOLDER: 'B', ROOM: 'C', LOCATION: 'D', ITEM: 'G', PDF: 'H', IMAGE: 'F' });
assert.strictEqual(g.PDF,
  "=IFERROR(XLOOKUP(G17,'DATA BASE SUBMITTAL'!$G:$G,'DATA BASE SUBMITTAL'!H:H),\"\")",
  'chave e coluna seguem o cabecalho, nao a posicao antiga');
assert.strictEqual(g.IMAGE,
  "=IFERROR(XLOOKUP(G17,'DATA BASE SUBMITTAL'!$G:$G,'DATA BASE SUBMITTAL'!F:F),\"\")");

// _sub_dbColsFromMap
var letter = (n) => String.fromCharCode(64 + n);
assert.deepStrictEqual(
  _sub_dbColsFromMap({ DISCIPLINE: 1, FOLDER: 2, ROOM: 3, LOCATION: 4, UPC: 5, ITEM: 6, PDF: 7, IMAGE: 8 }, letter),
  { DISCIPLINE: 'A', FOLDER: 'B', ROOM: 'C', LOCATION: 'D', ITEM: 'F', PDF: 'G', IMAGE: 'H' });

// --- _sub_lookupFillPlan: so coluna existente, vazia e com formula disponivel ---
const { _sub_lookupFillPlan } = require('./SubmittalFormulas.gs');
var fm = _sub_buildLookupFormulas('I17', { DISCIPLINE: 'A', FOLDER: 'B', ROOM: 'C', LOCATION: 'D', ITEM: 'F', PDF: 'G', IMAGE: 'H' });
// linha real da FIXTURES/ TYPE: FOLDER digitado, PDF vazio, IMAGE vazia, sem DISCIPLINE na aba
var plan = _sub_lookupFillPlan({
  FOLDER: { value: 'FIXTURES', formula: '' },
  ROOM: { value: 'BATH', formula: '' },
  LOCATION: { value: '', formula: '' },
  UPC: { value: 101681, formula: '=IFERROR(INDEX(...))' },
  PDF: { value: '', formula: '' },
  IMAGE: { value: '', formula: '' }
}, fm);
assert.deepStrictEqual(plan, ['LOCATION', 'PDF', 'IMAGE'], 'digitado e formula ficam; vazio recebe');
assert.deepStrictEqual(_sub_lookupFillPlan({ PDF: { value: 'x.pdf', formula: '' } }, fm), [], 'chip/texto no PDF nao e sobrescrito');
assert.deepStrictEqual(_sub_lookupFillPlan({ IMAGE: { value: '', formula: '' } }, _sub_buildLookupFormulas('I17')), [],
  'base sem coluna IMAGE: nada a por');
assert.deepStrictEqual(_sub_lookupFillPlan({ UPC: { value: 0, formula: '' } }, fm), [], '0 e valor, nao vazio');

// --- 30/10: mesmo ITEM em outras linhas (copias antigas com imagem/chip colado) ---
const { _sub_sameItemTargets } = require('./SubmittalFormulas.gs');
const keys = ['TEE', 'TEE', 'ELBOW', '', 'TEE'];
const forms = { IMAGE: ['=f', '', '', '', ''], PDF: ['', '=f', '', '', ''] };
assert.deepStrictEqual(
  _sub_sameItemTargets(keys, forms, { IMAGE: { TEE: true }, PDF: {} }),
  [{ i: 1, col: 'IMAGE' }, { i: 4, col: 'IMAGE' }],
  'so o item pronto na base, so celula sem formula');
assert.deepStrictEqual(
  _sub_sameItemTargets(keys, forms, { IMAGE: { TEE: true }, PDF: { TEE: true } }, i => i === 4),
  [{ i: 0, col: 'PDF' }, { i: 1, col: 'IMAGE' }],
  'PDF tambem; linha travada fica');
assert.deepStrictEqual(_sub_sameItemTargets(keys, { PDF: forms.PDF }, { IMAGE: { TEE: true } }), [],
  'aba sem coluna IMAGE: nada');

console.log('OK: SubmittalFormulas.test.js — todos os asserts passaram');
