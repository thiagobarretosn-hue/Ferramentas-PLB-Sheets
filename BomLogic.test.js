const assert = require('assert');
const L = require('./BomLogic.gs');

// --- split ---
assert.deepStrictEqual(L.bom_splitValues(' PHASE 1, FINAL '), ['PHASE 1', 'FINAL']);
assert.deepStrictEqual(L.bom_splitValues('A, a, ,B'), ['A', 'B'], 'sem vazio e sem repetir (maiúsc./minúsc.)');
assert.deepStrictEqual(L.bom_splitValues(''), ['']);
assert.deepStrictEqual(L.bom_splitValues(null), ['']);

// --- regras ---
const rules = L.bom_parseObsRules([
  '# comentário',
  'SHOWER TRIM | PHASE 1 | (NO SHOWER HEADS)',
  '',
  'SHOWER TRIM | FINAL | ONLY SHOWER HEADS',
  'incompleta | X',
].join('\n'));
assert.strictEqual(rules.length, 2);
assert.deepStrictEqual(rules[0], { match: 'SHOWER TRIM', section: 'PHASE 1', obs: '(NO SHOWER HEADS)' });

// --- seções + observação ---
const trim = 'TUB AND SHOWER TRIM BRUSHED NICKEL GLACIER BAY [HD873X-6204]';
let s = L.bom_sectionsFor({ sectionRaw: 'PHASE 1, FINAL', manual: '', description: trim, rules, allowed: null });
assert.deepStrictEqual(s, [
  { section: 'PHASE 1', obs: '(NO SHOWER HEADS)' },
  { section: 'FINAL', obs: 'ONLY SHOWER HEADS' },
]);
s = L.bom_sectionsFor({ sectionRaw: 'phase 1, final', manual: '', description: trim, rules, allowed: null });
assert.strictEqual(s[1].obs, 'ONLY SHOWER HEADS', 'seção sem diferenciar maiúsculas');
s = L.bom_sectionsFor({ sectionRaw: 'PHASE 1', manual: '', description: trim, rules, allowed: null });
assert.deepStrictEqual(s, [{ section: 'PHASE 1', obs: '' }], 'regra só vale com o item em mais de uma seção');
s = L.bom_sectionsFor({ sectionRaw: 'PHASE 1, FINAL', manual: '', description: 'TOILET', rules, allowed: null });
assert.deepStrictEqual(s.map(x => x.obs), ['', ''], 'outra descrição');
s = L.bom_sectionsFor({ sectionRaw: '', manual: 'X', description: trim, rules, allowed: null });
assert.deepStrictEqual(s, [{ section: '', obs: 'X' }], 'sem fase: seção vazia');
// filtro de exclusão na coluna de seção
s = L.bom_sectionsFor({ sectionRaw: 'PHASE 1, FINAL', manual: '', description: trim, rules, allowed: { 'final': true } });
assert.deepStrictEqual(s, [{ section: 'FINAL', obs: 'ONLY SHOWER HEADS' }], 'excluir PHASE 1 mantém a obs da FINAL');
s = L.bom_sectionsFor({ sectionRaw: '', manual: '', description: '', rules, allowed: { 'final': true } });
assert.strictEqual(s.length, 1, 'seção vazia nunca é excluída');
// texto livre
const tagged = { description: 'X', rules, allowed: null, manual: 'PHASE 1: SÓ CORPO; FINAL: SÓ ACABAMENTO; GERAL' };
s = L.bom_sectionsFor({ ...tagged, sectionRaw: 'PHASE 1, FINAL' });
assert.deepStrictEqual(s.map(x => x.obs), ['SÓ CORPO; GERAL', 'SÓ ACABAMENTO; GERAL']);
s = L.bom_sectionsFor({ sectionRaw: 'FINAL', manual: 'NOTA: 2 PEÇAS', description: 'X', rules, allowed: null });
assert.strictEqual(s[0].obs, 'NOTA: 2 PEÇAS', '"NOTA:" não é seção da linha → vale para todas');
s = L.bom_sectionsFor({ sectionRaw: 'PHASE 1, FINAL', manual: 'only shower heads', description: trim, rules, allowed: null });
assert.strictEqual(s[1].obs, 'only shower heads', 'manual + regra iguais não duplicam');
// relatório sem seções: só o texto livre
assert.strictEqual(L.bom_observationFor({ manual: 'A; B', description: trim, section: '', rowSections: [], rules }), 'A; B');

// --- ordem das seções ---
assert.deepStrictEqual(L.bom_orderSections(['FINAL', 'PHASE 2', '', 'PHASE 1', 'PHASE 3'], []),
  ['FINAL', 'PHASE 1', 'PHASE 2', 'PHASE 3', ''], 'sem ordem: natural, vazia por último');
assert.deepStrictEqual(L.bom_orderSections(['FINAL', 'PHASE 2', 'PHASE 1', 'X'], ['phase 1', 'PHASE 2', 'FINAL']),
  ['PHASE 1', 'PHASE 2', 'FINAL', 'X'], 'ordem dada primeiro, resto depois');

// --- unidades: UNITS = [UNIT ID, UNIT TYPE, UNIT TYPE (NS), STAGE, FLOOR] ---
const units = [
  [714, 'A2 - L', 'A2', 'TYPICAL', 7],
  [614, 'A2 - L', 'A2', 'TYPICAL', 6],
  [1014, 'A2 - L', 'A2', 'TYPICAL', 10],
  [615, 'A2 - L', 'A2', 'UNTYPICAL', 6],
  ['', 'A2', 'A2', 'TYPICAL', 6],
  [709, 'A1', 'a1 ', 'typical', 7],
];
const idx = L.bom_buildUnitsIndex(units, 0, [2, 3]);
assert.deepStrictEqual(idx[L.bom_unitsKey(['A2', 'TYPICAL'], [2, 3])], ['614', '714', '1014'], 'ordem natural, sem UNTYPICAL');
assert.deepStrictEqual(idx[L.bom_unitsKey(['A1', 'TYPICAL'], [2, 3])], ['709'], 'maiúsculas e espaços não importam');
assert.strictEqual(L.bom_unitsKey(['', 'TYPICAL'], [2, 3]), null);
assert.deepStrictEqual(L.bom_buildUnitsIndex(units, 0, [2, -1])[L.bom_unitsKey(['A2', 'X'], [2, -1])],
  ['614', '615', '714', '1014'], 'nível sem ligação fica fora da busca');

// --- soma ---
const data = [
  ['A1', 'TRIM', 'EACH', 105383, 16, '(NO SHOWER HEADS)', 'TRIM'],
  ['A1', 'TOILET', 'EACH', 105401, 16, '', 'TOILET'],
  ['A1', 'TOILET', 'EACH', 105401, 16, '', 'TOILET'],
  ['A1', 'TRIM', 'EACH', 105383, 16, '', 'TRIM'],
];
assert.deepStrictEqual(L.bom_groupAndSum(data, 'asc'), [
  ['A1', 'TOILET', 'EACH', 105401, 32, ''],
  ['A1', 'TRIM', 'EACH', 105383, 16, '(NO SHOWER HEADS)'],
  ['A1', 'TRIM', 'EACH', 105383, 16, ''],
]);
assert.strictEqual(L.bom_groupAndSum(data, 'desc')[0][1], 'TRIM');

// --- tabelas por seção ---
const t = L.bom_buildSectionTables([
  ['A1', 'TRIM', 'EACH', 1, 16, 'ONLY SHOWER HEADS', 'TRIM', 'FINAL'],
  ['A1', 'TRIM', 'EACH', 1, 16, '(NO SHOWER HEADS)', 'TRIM', 'PHASE 1'],
  ['A1', 'TOILET', 'EACH', 2, 16, '', 'TOILET', 'PHASE 1'],
  ['A1', 'TOILET', 'EACH', 2, 16, '', 'TOILET', 'PHASE 1'],
], 'asc', ['PHASE 1', 'PHASE 2', 'PHASE 3', 'FINAL']);
assert.deepStrictEqual(t.map(x => x.title), ['PHASE 1', 'FINAL']);
assert.deepStrictEqual(t[0].rows.map(r => r[1] + ':' + r[4]), ['TOILET:32', 'TRIM:16']);

// --- coluna de unidades pelos valores ---
const cands = [
  { label: 'A - UNIT ID', values: [101, 614, 714] },
  { label: 'B - UNIT TYPE', values: ['A2 - L', 'A1 - R', 'WORK-LIVE - L'] },
  { label: 'C - UNIT TYPE (NS)', values: ['A2', 'A1', 'WORK-LIVE', 'A2'] },
  { label: 'D - STAGE', values: ['TYPICAL', 'UNTYPICAL'] },
  { label: 'H - STAGE', values: ['TYPICAL', 'UNTYPICAL'] },
];
assert.strictEqual(L.bom_bestColumnByValues(['A1', 'A2', 'B9'], cands), 'C - UNIT TYPE (NS)');
assert.strictEqual(L.bom_bestColumnByValues(['typical ', 'UNTYPICAL'], cands), 'D - STAGE', 'empate: a mais à esquerda');
assert.strictEqual(L.bom_bestColumnByValues(['PHASE 1', 'FINAL'], cands), '', 'nada parecido = sem ligação');
assert.strictEqual(L.bom_bestColumnByValues([], cands), '');

// --- KOJO ---
assert.strictEqual(L.bom_joinKojo('MTN.PLB.FIN.JS.B1067.', 'A2.TYPICAL'), 'MTN.PLB.FIN.JS.B1067.A2.TYPICAL');
assert.strictEqual(L.bom_joinKojo('', 'A2'), 'A2');
assert.strictEqual(L.bom_joinKojo('X', '.A2'), 'X.A2');

// --- modelo de sufixo ---
const d = { levels: ['A2', 'UNTYPICAL'], units: ['715', 615, '1015', '615'], floors: [7, 6, 10, 6] };
assert.strictEqual(L.bom_applySuffixTemplate('{N1}.{UNITS}', d), 'A2.615-715-1015');
assert.strictEqual(L.bom_applySuffixTemplate('{n1}.{units}', d, '.'), 'A2.615.715.1015', 'minúsculas e separador');
assert.strictEqual(L.bom_applySuffixTemplate('{N1}.F{FLOORS}', d), 'A2.F6-7-10');
assert.strictEqual(L.bom_applySuffixTemplate('{N1}.{N2}.{COUNT}U', d), 'A2.UNTYPICAL.3U');
assert.strictEqual(L.bom_applySuffixTemplate('{N1}.{N3}.{N2}', d), 'A2.UNTYPICAL', 'nível vazio não deixa ".."');
assert.strictEqual(L.bom_applySuffixTemplate('{N1}.{UNITS}', { levels: ['A2'], units: [] }), 'A2', 'sem unidades');
assert.strictEqual(L.bom_applySuffixTemplate('{N1}-{XYZ}', d), 'A2-{XYZ}', 'token desconhecido fica');

// --- código KOJO (exemplos do documento da regra) ---
const code = (names) => {
  const o = {};
  L.BOM_KOJO_SEGMENTS.forEach((seg, i) => {
    if (!names[i]) return;
    const it = seg.items.find(x => x[0] === names[i]);
    assert.ok(it, 'nome na tabela: ' + names[i]);
    o[seg.key] = it[1];
  });
  return L.bom_buildKojoPrefix(o);
};
assert.strictEqual(code(['PHASE 3', 'FRAMING', 'TEMPORARY FOR CONSTRUCTION', 'FACTORY', 'NÃO INDICADO', 'UNITS']), 'PH3.FRM.TMP.FAC.0.UNT');
assert.strictEqual(code(['PRINCETON GATEWAYS PH1', 'PLUMBING', 'ROUGH', 'JOB SITE', '2ND FLOOR', 'COMMON AREAS']), 'PY1.PLB.RGH.JS.F2.CA');
assert.strictEqual(code(['HOMESTEAD GARDENS', 'ELECTRICAL', 'FINISH', 'FACTORY', 'CLUB HOUSE', 'NA']), 'HG1.ELE.FIN.FAC.CH.0');
assert.strictEqual(code(['MOTION', 'PLUMBING', 'FINISH', 'JOB SITE', '', 'UNITS']), 'MTN.PLB.FIN.JS.UNT', 'vazio omitido, sem ponto duplo');
assert.strictEqual(L.bom_buildKojoPrefix({ OBRA: 'mtn', BUILDING: ' b1067. ' }), 'MTN.B1067', 'código livre limpo');
assert.strictEqual(L.bom_buildKojoPrefix({}), '');
assert.deepStrictEqual(L.bom_parseKojoPrefix('MTN.PLB.FIN.JS.B1067.'),
  { OBRA: 'MTN', TRADE: 'PLB', TASK: 'FIN', ORIGIN: 'JS', BUILDING: 'B1067' }, 'prefixo antigo por posição');
assert.deepStrictEqual(L.bom_parseKojoPrefix(''), {});
const longo = L.bom_parseKojoPrefix('VBS.PLB.RGH.JS.0.RSR.F2');
assert.strictEqual(longo.LOCATION, 'RSR.F2', 'pedaços além do 6º vão juntos no último');
assert.strictEqual(L.bom_buildKojoPrefix(longo), 'VBS.PLB.RGH.JS.0.RSR.F2', 'prefixo longo não perde pedaço');
assert.strictEqual(L.bom_buildKojoPrefix({ OBRA: 'A..B' }), 'A.B', 'sem ponto duplo dentro do código');
assert.strictEqual(L.bom_joinKojo(L.bom_buildKojoPrefix({ OBRA: 'MTN', TRADE: 'PLB' }), 'A2.TYPICAL'), 'MTN.PLB.A2.TYPICAL');

// --- nome da aba ---
assert.strictEqual(L.bom_reportSheetName('FIN', 'A2.514'), 'BOM-FIN-A2.514');
assert.strictEqual(L.bom_reportSheetName(' fin ', 'A2'), 'BOM-FIN-A2');
assert.strictEqual(L.bom_reportSheetName('', 'A2'), 'BOM-A2', 'sem TASK');
assert.strictEqual(L.bom_reportSheetName('FIN', 'bom-FIN-A2'), 'bom-FIN-A2', 'não duplica o prefixo');
assert.strictEqual(L.bom_reportSheetName('FIN', '  '), '', 'sufixo vazio = sem nome');

console.log('BomLogic: ok');
