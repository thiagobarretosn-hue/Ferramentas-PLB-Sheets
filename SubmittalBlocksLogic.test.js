const assert = require('assert');
const L = require('./SubmittalBlocksLogic.gs');

// --- faixas da formula da quantidade (PT e EN: getFormula devolve em ingles) ---
const r = L._blk_parseLookupRanges('=IFERROR(XLOOKUP(B133,$F$2:$F$18,$G$2:$G$18),0)');
assert.deepStrictEqual(r, { types: { col: 'F', r0: 2, r1: 18 }, counts: { col: 'G', r0: 2, r1: 18 } });
assert.strictEqual(L._blk_parseLookupRanges('=B133*2'), null, 'sem faixas');
assert.strictEqual(L._blk_parseLookupRanges('=SUM($A$1:$C$9)'), null, 'faixa de varias colunas nao conta');

// --- lista de tipos ---
assert.deepStrictEqual(L._blk_typeList(['A1', ' A2 ', '', 'Grand Total', 'a1', 'WORK-LIVE']), ['A1', 'A2', 'WORK-LIVE']);

// --- blocos na coluna TYPE ---
const types = ['A1', 'A1', '', 'A2', 'A2', 'A2', '', 'B1', '', 'A2'];
const blocks = L._blk_findBlocks(types, 133);
assert.deepStrictEqual(blocks['A1'], [{ first: 133, last: 134 }]);
assert.deepStrictEqual(blocks['A2'], [{ first: 136, last: 138 }, { first: 142, last: 142 }], 'faixa repetida aparece');
assert.deepStrictEqual(blocks['B1'], [{ first: 140, last: 140 }]);

// --- linhas novas do template ---
// nada faltando
assert.deepStrictEqual(L._blk_planInsertions(['a', 'b', 'c'], ['a', 'b', 'c']), { inserts: [], extra: 0 });
// linha nova no meio e no fim
assert.deepStrictEqual(L._blk_planInsertions(['a', 'x', 'b', 'c', 'y'], ['a', 'b', 'c']),
  { inserts: [{ t: 1, before: 1 }, { t: 4, before: 3 }], extra: 0 });
// nova no inicio; duas seguidas no mesmo ponto
assert.deepStrictEqual(L._blk_planInsertions(['x', 'y', 'a'], ['a']),
  { inserts: [{ t: 0, before: 0 }, { t: 1, before: 0 }], extra: 0 });
// bloco com linha propria (fica) e linha movida de lugar (nao duplica)
assert.deepStrictEqual(L._blk_planInsertions(['a', 'b', 'c'], ['a', 'c', 'z', 'b']), { inserts: [], extra: 1 });
// mesmo item duas vezes no template (ROOM/LOCATION diferentes = chaves diferentes)
const k1 = L._blk_rowKey('ANGLE STOP', 'BATH', 'TOILET'), k2 = L._blk_rowKey('angle stop ', 'BATH', 'VANITY');
assert.notStrictEqual(k1, k2);
assert.deepStrictEqual(L._blk_planInsertions([k1, k2], [k1]), { inserts: [{ t: 1, before: 1 }], extra: 0 });
// chave vazia no template nao insere
assert.deepStrictEqual(L._blk_planInsertions(['a', '', 'b'], ['a', 'b']), { inserts: [], extra: 0 });
assert.strictEqual(L._blk_rowKey('', 'X', 'Y'), '');

// --- lista sintetica x analitica (sidebar) ---
const syn = L._blk_typesFrom(['A1', 'A2', 'Grand Total'], [16, 6, 22]);
assert.deepStrictEqual(syn, { list: ['A1', 'A2'], countOf: { A1: 16, A2: 6 } });
const ana = L._blk_typesFrom(['WORK-LIVE', 'B2', 'A10', 'A2', 'B2', '', 'A2', 'A2'], null);
assert.deepStrictEqual(ana.list, ['A2', 'A10', 'B2', 'WORK-LIVE'], 'ordem natural');
assert.deepStrictEqual(ana.countOf, { 'WORK-LIVE': 1, B2: 2, A10: 1, A2: 3 }, 'quantidade = ocorrencias');



// --- 30/10: linha correspondente (atualizar / ajustar por tipo) ---
assert.deepStrictEqual(L._blk_matchRows(['a', 'b', 'x', 'c'], ['a', 'z', 'c', 'b']), [0, 3, -1, 2], 'fora de ordem tambem casa');
assert.deepStrictEqual(L._blk_matchRows(['a', ''], ['a', '']), [0, -1], 'chave vazia nao casa');

// --- coluna dos tipos numa lista analitica de varias colunas ---
const blockTypes = { A1: true, B2: true, 'WORK-LIVE': true };
const cols = [
  { header: 'UNIT ID', values: [101, 102, 401] },
  { header: 'UNIT TYPE', values: ['WORK-LIVE - L', 'WORK-LIVE - L', 'B2 - L'] },
  { header: 'UNIT TYPE (NS)', values: ['WORK-LIVE', 'WORK-LIVE', 'B2'] },
  { header: 'FLOOR', values: [1, 1, 4] }
];
assert.strictEqual(L._blk_pickTypeColumn(cols, blockTypes), 2, 'a coluna que casa com os blocos');
assert.strictEqual(L._blk_pickTypeColumn([{ header: 'X', values: ['Q'] }], blockTypes), -1);

// --- estado da coluna no atualizar ---
assert.strictEqual(L._blk_colState(0, 17), 'same');
assert.strictEqual(L._blk_colState(17, 17), 'changed', 'mudou no modelo: levar');
assert.strictEqual(L._blk_colState(6, 17), 'varies', 'ajuste por tipo: nao levar');
assert.strictEqual(L._blk_colState(0, 0), 'same');

// --- 30/10: lista por unidade ---
const ucols = [
  { header: 'UNIT ID', values: [] }, { header: 'UNIT TYPE', values: [] },
  { header: 'UNIT TYPE (NS)', values: [] }, { header: 'FLOOR', values: [] }
];
assert.strictEqual(L._blk_unitIdColumn(ucols, 2), 0);
assert.strictEqual(L._blk_unitIdColumn([{ header: 'TIPO' }, { header: 'X' }], 0), 1, 'sem cabecalho conhecido: a outra');
assert.strictEqual(L._blk_unitIdColumn([{ header: 'TIPO' }], 0), -1);

const us = L._blk_unitsFrom(['101', '102', '', '401', '101', 'Grand Total'], ['WORK-LIVE', 'WORK-LIVE', 'A1', 'B2', 'A1', '']);
assert.deepStrictEqual(us.units, [{ id: '101', type: 'WORK-LIVE' }, { id: '102', type: 'WORK-LIVE' }, { id: '401', type: 'B2' }]);
assert.deepStrictEqual(us.dupes, ['101']);

assert.strictEqual(L._blk_parseIdList('  '), null);
const fl = L._blk_parseIdList('401 - 425, 501;  1001');
assert.ok(L._blk_idMatches(fl, '401') && L._blk_idMatches(fl, '425') && L._blk_idMatches(fl, '501') && L._blk_idMatches(fl, '1001'));
assert.ok(!L._blk_idMatches(fl, '426') && !L._blk_idMatches(fl, '502'));
assert.ok(L._blk_idMatches(null, 'qualquer'));

assert.deepStrictEqual(L._blk_occKeys(['a', 'b', 'a']), ['a#1', 'b#1', 'a#2']);

// formula que usa a coluna da quantidade (A) na mesma linha -> 1
assert.deepStrictEqual(L._blk_dropColRef('=R[0]C[-11]*R[0]C[-2]', 1, 12), { formula: '=1*R[0]C[-2]', changed: true });
assert.strictEqual(L._blk_dropColRef('=RC[-11]*RC[-2]', 1, 12).formula, '=1*RC[-2]');
assert.strictEqual(L._blk_dropColRef('=RC1*2', 1, 12).formula, '=1*2', 'coluna absoluta');
assert.strictEqual(L._blk_dropColRef('=RC10+RC[-10]', 1, 12).changed, false, 'outras colunas');
assert.strictEqual(L._blk_dropColRef("='FIXTURES/ TYPE'!RC[-11]", 1, 12).changed, false, 'outra aba');
assert.strictEqual(L._blk_dropColRef('=SUM(RC[-11]:RC[-2])', 1, 12).changed, false, 'faixa');
assert.strictEqual(L._blk_dropColRef('=R[-1]C[-11]', 1, 12).changed, false, 'outra linha');
assert.strictEqual(L._blk_dropColRef('=IFERROR(XLOOKUP(RC[1],R2C6:R18C6,R2C7:R18C7),0)', 1, 1).changed, false);
assert.strictEqual(L._blk_dropColRef('', 1, 12).changed, false);

// celula da unidade x tipo x base
assert.strictEqual(L._blk_unitCellAction('1', '1', '1'), 'same');
assert.strictEqual(L._blk_unitCellAction('1', '2', '1'), 'push', 'tipo mudou, unidade intacta');
assert.strictEqual(L._blk_unitCellAction('3', '1', '1'), 'kept', 'unidade mexida');
assert.strictEqual(L._blk_unitCellAction('3', '2', '1'), 'conflict');
assert.strictEqual(L._blk_unitCellAction('3', '2', null), 'nobase');

// celulas -> faixas
assert.deepStrictEqual(L._blk_groupCells([
  { srcRow: 10, row: 100, col: 3 }, { srcRow: 11, row: 101, col: 3 }, { srcRow: 10, row: 100, col: 4 },
  { srcRow: 11, row: 101, col: 4 }, { srcRow: 13, row: 103, col: 3 }, { srcRow: 10, row: 200, col: 3 }
]), [
  { srcRow: 10, row: 100, n: 2, col: 3, w: 2 },
  { srcRow: 13, row: 103, n: 1, col: 3, w: 1 },
  { srcRow: 10, row: 200, n: 1, col: 3, w: 1 }
]);

// linha avulsa em bloco de outro tipo
assert.strictEqual(L._blk_insertPos(['a', 'b', 'x', 'c'], 2, ['a', 'z', 'b', 'c']), 3, 'depois da anterior (b)');
assert.strictEqual(L._blk_insertPos(['q', 'x', 'c'], 1, ['a', 'c']), 1, 'anterior ausente: antes da seguinte (c)');
assert.strictEqual(L._blk_insertPos(['q', 'x', 'r'], 1, ['a', 'c']), 2, 'nenhuma vizinha: no fim');
assert.strictEqual(L._blk_insertPos(['x'], 0, []), 0);

console.log('OK: SubmittalBlocksLogic.test.js — 30/10 tambem (unidade)');
