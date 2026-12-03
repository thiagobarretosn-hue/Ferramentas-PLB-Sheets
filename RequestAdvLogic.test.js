const assert = require('assert');
const L = require('./RequestAdvLogic.gs');

// UNITS: [UNIT ID, UNIT TYPE (NS), STAGE, FLOOR]
const units = [
  ['201', 'A1', 'TYPICAL', '2'],
  ['202', 'A1', 'TYPICAL', '2'],
  ['203', 'A2', 'TYPICAL', '2'],
  ['301', 'A1', 'TYPICAL', '3'],
  ['302', 'a2 ', 'typical', '3'],      // maiúsc./espaços não importam
  ['303', 'A2', 'UNTYPICAL', '3'],
  ['', 'A1', 'TYPICAL', '3'],          // sem ID: fora
  ['401', 'A1', 'TYPICAL', ''],        // sem andar: fora
  ['1001', 'A1', 'TYPICAL', '10'],
];
const U = L.reqadv_buildUnitMap(units, 0, [1, 2], 3);
assert.deepStrictEqual(U.splits, ['2', '3', '10'], 'ordem natural, 10 depois de 3');
assert.deepStrictEqual(U.map['A1' + L.REQADV_SEP + 'TYPICAL'], { '2': ['201', '202'], '3': ['301'], '10': ['1001'] });
assert.deepStrictEqual(U.map['A2' + L.REQADV_SEP + 'TYPICAL'], { '2': ['203'], '3': ['302'] });

// Itens: [QTT TYPE, TYPE, STAGE, FOLDER, ITEM, QTD, UOM, UPC]
const items = [
  [3, 'A1', 'TYPICAL', 'WATER HEATER', 'WATER HEATER 50 GAL', 1, 'EA', '111'],
  [2, 'A2', 'TYPICAL', 'WATER HEATER', 'WATER HEATER 50 GAL', 1, 'EA', '111'],
  [1, 'A2', 'UNTYPICAL', 'WATER HEATER', 'WATER HEATER 40 GAL', 1, 'EA', '222'],
  [3, 'A1', 'TYPICAL', 'FIXTURES, WATER HEATER', 'EXPANSION TANK', 2, 'EA', '333'],
  [3, 'A1', 'TYPICAL', 'FIXTURES', 'LAVATORY FAUCET', 1, 'EA', '444'],
  [9, 'B9', 'TYPICAL', 'WATER HEATER', 'WATER HEATER 80 GAL', 1, 'EA', '555'],  // tipo sem unidade
  [1, 'A1', 'TYPICAL', 'WATER HEATER', '', 1, 'EA', ''],                      // sem descrição
];
const base = { descIdx: 4, upcIdx: 7, uomIdx: 6, qtyIdx: 5, linkIdx: [1, 2], units: U };

// Filtro por coluna (célula com vários valores)
let r = L.reqadv_computeBlocks(items, Object.assign({}, base, { filter: { colIdx: 3, values: ['water heater'] } }));
assert.deepStrictEqual(r.blocks.map(b => b.div), ['2', '3', '10']);
const f2 = r.blocks[0];
assert.deepStrictEqual(f2.units, ['201', '202', '203']);
assert.deepStrictEqual(f2.rows, [
  { desc: 'EXPANSION TANK', upc: '333', uom: 'EA', qty: 4 },       // 2 por unidade × 2 unidades A1
  { desc: 'WATER HEATER 50 GAL', upc: '111', uom: 'EA', qty: 3 },  // 2 (A1) + 1 (A2) somados
]);
const f3 = r.blocks[1];
assert.deepStrictEqual(f3.units, ['301', '302', '303']);
assert.deepStrictEqual(f3.rows.map(x => [x.desc, x.qty]), [['EXPANSION TANK', 2], ['WATER HEATER 40 GAL', 1], ['WATER HEATER 50 GAL', 2]]);
assert.deepStrictEqual(r.unlinked, ['B9 / TYPICAL'], 'tipo sem unidade é avisado');
assert.strictEqual(r.matched, 5);

// Filtro por texto (OU entre termos) + coluna (E)
r = L.reqadv_computeBlocks(items, Object.assign({}, base, { filter: { colIdx: -1, terms: L.reqadv_parseTerms('heater 40, tank') } }));
assert.deepStrictEqual(r.blocks.map(b => [b.div, b.rows.map(x => x.desc)]),
  [['2', ['EXPANSION TANK']], ['3', ['EXPANSION TANK', 'WATER HEATER 40 GAL']], ['10', ['EXPANSION TANK']]]);
r = L.reqadv_computeBlocks(items, Object.assign({}, base, { filter: { colIdx: 3, values: ['FIXTURES'], terms: ['FAUCET'] } }));
assert.deepStrictEqual(r.blocks.map(b => [b.div, b.rows.map(x => x.desc)]),
  [['2', ['LAVATORY FAUCET']], ['3', ['LAVATORY FAUCET']], ['10', ['LAVATORY FAUCET']]]);
assert.deepStrictEqual(r.blocks[0].units, ['201', '202'], 'UNITS = só as unidades com item no bloco');

// Sem filtro: tudo
r = L.reqadv_computeBlocks(items, Object.assign({}, base, { filter: {} }));
assert.strictEqual(r.blocks.length, 3);

// Modelo de nome
const v = { div: '3', header: 'FLOOR', units: ['301', '302'], items: 4, n: 2 };
assert.strictEqual(L.reqadv_applyTemplate('WATER HEATERS - FLOOR {FLOOR}', v), 'WATER HEATERS - FLOOR 3');
assert.strictEqual(L.reqadv_applyTemplate('F{div}', v), 'F3');
assert.strictEqual(L.reqadv_applyTemplate('{UNITS}|{COUNT}|{ITEMS}|{N}|{X}', v, ','), '301,302|2|4|2|{X}');
assert.strictEqual(L.reqadv_applyTemplate('L{PAVIMENTO}', { div: '5', header: 'Pavimento' }), 'L5');

assert.deepStrictEqual(L.reqadv_duplicates(['A', 'b', 'a', 'C', 'B']), ['A', 'b']);
assert.deepStrictEqual(L.reqadv_duplicates(['A', 'B']), []);

console.log('RequestAdvLogic: ok');
