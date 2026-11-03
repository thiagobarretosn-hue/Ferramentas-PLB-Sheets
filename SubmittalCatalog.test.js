const assert = require('assert');
const { _sub_normalizeItemKey } = require('./SubmittalCatalog.gs');

assert.strictEqual(
  _sub_normalizeItemKey('  Plastic Access Panel 6 in. x 6 in.  '),
  'PLASTIC ACCESS PANEL 6 IN. X 6 IN.',
  'deve remover espaco nas pontas e normalizar caixa'
);
assert.strictEqual(
  _sub_normalizeItemKey('shower   head trim'),
  'SHOWER HEAD TRIM',
  'espacos duplicados no meio devem virar um so espaco'
);
assert.strictEqual(_sub_normalizeItemKey(''), '', 'string vazia continua vazia');
assert.strictEqual(_sub_normalizeItemKey(null), '', 'null vira string vazia, nao erro');
assert.strictEqual(
  _sub_normalizeItemKey('Shower Head Trim') === _sub_normalizeItemKey('  shower  head  trim  '),
  true,
  'duas variacoes do mesmo item devem gerar a mesma chave'
);

console.log('OK: SubmittalCatalog.test.js — todos os asserts passaram');
