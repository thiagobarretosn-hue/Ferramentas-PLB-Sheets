const assert = require('assert');
// _sub_isFrozenStatus le SUBMITTAL_CFG.STATUS_FILTER em runtime; no node injetamos o stub.
global.SUBMITTAL_CFG = { STATUS_FILTER: 'NOT COMMITTED' };
const { _sub_isFrozenStatus, _sub_isHeldValue } = require('./SubmittalGuards.gs');

// --- STATUS ---
assert.strictEqual(_sub_isFrozenStatus(''), false, 'vazio = ativo (nao congela)');
assert.strictEqual(_sub_isFrozenStatus(null), false, 'null = ativo');
assert.strictEqual(_sub_isFrozenStatus('NOT COMMITTED'), false, 'NOT COMMITTED = ativo');
assert.strictEqual(_sub_isFrozenStatus('  not committed  '), false, 'case/space-insensitive');
assert.strictEqual(_sub_isFrozenStatus('COMMITTED'), true, 'COMMITTED = congelado');
assert.strictEqual(_sub_isFrozenStatus('APPROVED'), true, 'qualquer status != NOT COMMITTED congela');

// --- HOLD ---
assert.strictEqual(_sub_isHeldValue(true), true, 'checkbox marcado');
assert.strictEqual(_sub_isHeldValue('TRUE'), true);
assert.strictEqual(_sub_isHeldValue('x'), true, 'X minusculo');
assert.strictEqual(_sub_isHeldValue('HOLD'), true);
assert.strictEqual(_sub_isHeldValue('sim'), true);
assert.strictEqual(_sub_isHeldValue('1'), true);
assert.strictEqual(_sub_isHeldValue(''), false, 'vazio nao congela');
assert.strictEqual(_sub_isHeldValue(false), false, 'checkbox desmarcado');
assert.strictEqual(_sub_isHeldValue('FALSE'), false);
assert.strictEqual(_sub_isHeldValue('NAO'), false);

console.log('OK: SubmittalGuards.test.js — todos os asserts passaram');
