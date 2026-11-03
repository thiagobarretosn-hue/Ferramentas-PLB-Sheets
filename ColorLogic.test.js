const assert = require('assert');
const L = require('./ColorLogic.gs');

// --- paleta: sem repeticao em 60 grupos ---
const cores = Array.from({ length: 60 }, (_, i) => L._cc_colorForIndex(i));
assert.strictEqual(new Set(cores).size, 60, '60 grupos = 60 cores diferentes');
assert.strictEqual(L._cc_colorForIndex(0), L._CC_PALETTE[0], 'comeca pela paleta fixa');
assert.ok(/^#[0-9a-f]{6}$/.test(L._cc_colorForIndex(40)), 'depois da paleta: hex valido');

// distancia minima entre cores da paleta fixa (nada de "quase igual")
const rgb = h => [1, 3, 5].map(i => parseInt(h.substr(i, 2), 16));
let minDist = Infinity;
for (let i = 0; i < L._CC_PALETTE.length; i++) for (let j = i + 1; j < L._CC_PALETTE.length; j++) {
  const a = rgb(L._CC_PALETTE[i]), b = rgb(L._CC_PALETTE[j]);
  minDist = Math.min(minDist, Math.hypot(a[0] - b[0], a[1] - b[1], a[2] - b[2]));
}
assert.ok(minDist > 19, 'cores da paleta bem separadas (min ' + minDist.toFixed(1) + ')');
// clara: luz >= 84% em todas (a 80/72 ficou pesada na planilha)
const luz = h => { const c = rgb(h); return (Math.max(...c) + Math.min(...c)) / 510; };
assert.ok(L._CC_PALETTE.every(h => luz(h) >= 0.83), 'paleta clara');

// --- sorteio: mesma separacao, outro visual, deterministico pelo rnd ---
const ks = ['A', 'B', 'C', '', 'D'];
const s1 = L._cc_shuffleColors(ks, 0.5), s2 = L._cc_shuffleColors(ks, 0.5), s3 = L._cc_shuffleColors(ks, 0.1);
assert.deepStrictEqual(s1, s2, 'mesmo rnd = mesmas cores');
assert.notDeepStrictEqual(s1, s3, 'outro rnd = outras cores');
assert.strictEqual(Object.keys(s1).length, 4, 'chave vazia fica de fora');
assert.strictEqual(new Set(Object.values(s1)).size, 4, 'sem repetir');

// --- chave da combinacao ---
assert.strictEqual(L._cc_keyOf([' KITCHEN ']), 'KITCHEN');
assert.strictEqual(L._cc_keyOf(['KITCHEN', 'WS']), 'KITCHEN · WS');
assert.strictEqual(L._cc_keyOf(['KITCHEN', '']), '', 'parte vazia -> sem cor');
assert.strictEqual(L._cc_keyOf([101]), '101', 'numero vira texto');

// --- atribuicao: estavel e sem repetir ---
let r = L._cc_assignColors({}, ['BATH', 'KITCHEN', 'BATH', '']);
assert.deepStrictEqual(r.added, ['BATH', 'KITCHEN'], 'cada chave uma vez; vazio ignorado');
assert.notStrictEqual(r.colors.BATH, r.colors.KITCHEN);
const antes = r.colors;
r = L._cc_assignColors(antes, ['LAUNDRY', 'BATH']);
assert.strictEqual(r.colors.BATH, antes.BATH, 'quem ja tem cor mantem');
assert.deepStrictEqual(r.added, ['LAUNDRY']);
assert.ok(!Object.values(antes).includes(r.colors.LAUNDRY), 'cor nova nao repete as existentes');
// cor trocada a mao pelo usuario continua valendo e nao e reusada
r = L._cc_assignColors({ BATH: L._CC_PALETTE[1] }, ['KITCHEN']);
assert.strictEqual(r.colors.KITCHEN, L._CC_PALETTE[0], 'pega a primeira livre');
r = L._cc_assignColors({ BATH: L._CC_PALETTE[0] }, ['KITCHEN']);
assert.strictEqual(r.colors.KITCHEN, L._CC_PALETTE[1], 'pula a que esta em uso');

// --- formula da regra ---
assert.strictEqual(L._cc_ruleFormula(['E'], 'KITCHEN', 17),
  '=(TRIM(TO_TEXT($E17))="KITCHEN")+N("CORES-PLB")');
assert.strictEqual(L._cc_ruleFormula(['E', 'D'], 'KITCHEN · WS', 17),
  '=AND(TRIM(TO_TEXT($E17))="KITCHEN",TRIM(TO_TEXT($D17))="WS")+N("CORES-PLB")');
assert.strictEqual(L._cc_ruleFormula(['B'], '1/2" PVC', 2),
  '=(TRIM(TO_TEXT($B2))="1/2"" PVC")+N("CORES-PLB")', 'aspas escapadas');
assert.strictEqual(L._cc_isManagedFormula(L._cc_ruleFormula(['A'], 'X', 2)), true);
assert.strictEqual(L._cc_isManagedFormula('=$A2="X"'), false, 'regra feita a mao nao e do script');
assert.strictEqual(L._cc_isManagedFormula('=(TRIM(TO_TEXT($E2))="K")+N("CORES-SUBMITTAL")'), true, 'regra da epoca do Submittal-GAS tambem e do script');

console.log('OK: ColorLogic.test.js — todos os asserts passaram (distancia minima ' + minDist.toFixed(1) + ')');
