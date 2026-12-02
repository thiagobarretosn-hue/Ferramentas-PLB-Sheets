/**
 * @fileoverview SISTEMA UNIFICADO DE RELATÓRIOS DINÂMICOS (BOM)
 * @version 3.7.0 - Seções (12/2026, MTN FIXTURES/ TYPE (MERGE), modelo Sheet10): "Seções por"
 *                  empilha um bloco por fase dentro do relatório; célula com várias fases
 *                  ("PHASE 1, FINAL") entra em cada bloco. Coluna 6 = observação (texto livre
 *                  da fonte, com trecho "FASE: texto", + regras automáticas editáveis para
 *                  item em 2+ fases). Linha UNITS = unidades da combinação, lidas da aba de
 *                  unidades. Lógica pura em BomLogic.gs (testes em BomLogic.test.js).
 *                  Código KOJO por 6 segmentos (componente KojoSegments.html, escolha
 *                  compartilhada com o Request em KojoShared.gs); modelo de sufixo com
 *                  {N1} {UNITS} {FLOORS}; aba gerada "BOM-<TASK>-<sufixo>" com cor (aba antiga
 *                  só com o sufixo é renomeada); Coluna 3 = UPC e 4 = UOM; PDF A4 com
 *                  margem 0,25" e descrição no limite da largura; erro num relatório não
 *                  derruba os outros
 * @version 3.6.0 - Nome do PDF: _reportFields é a fonte única da prévia e da exportação
 *                  (antes divergiam em L1-L3); aba não-relatório sem campos (B3 não é KOJO);
 *                  L1-L3 só do BOM_META_ (dedução pelo KOJO removida). Sidebar: prompt da
 *                  IA só com abas marcadas, campos por aba, marcadores {L2}, resposta em
 *                  blocos + regras; importação aceita @bloco/@separador, aspas e "#"
 * @version 3.5.0 - Coluna 3 = UOM e Coluna 4 = UPC (config antiga trocada na sidebar);
 *                  relatório todo alinhado à esquerda + largura das colunas pelo conteúdo;
 *                  guardas antes do clear() (fonte, aba não-relatório, nome repetido) com
 *                  lista de pulados; trim igual na prévia e no processamento; filtro de
 *                  exclusão não derruba célula vazia; 0 volta aos painéis; PDF lança erro
 *                  quando esgota tentativas e não repete 4xx; link de pasta inválido não
 *                  cria pasta; KOJO sem prefixo; lista de PDF desmarca aba não-relatório
 * @version 3.4.0 - Higiene 07/2026: ferramenta Fixadores removida (sem ponto de entrada;
 *                  código preservado em C:\DEV\_OBSOLETO\Sheets\); órfãos removidos
 *                  (testSystem, exportPDFsWithFeedback, getReportSheetNamesForHtml);
 *                  fix ConfigService.get com valores falsy
 * @version 3.3.0 - Cache de valores únicos removido (sempre fresco) + botão Atualizar na sidebar;
 *                  lista de exportação = todas as abas exceto a fonte, em ordem alfabética (natural sort);
 *                  clearOldReports protege a fonte (assinatura de cabeçalho);
 *                  banding idempotente na regeneração; autodetect col5 PROJECT→QTY; debounce de estado
 *
 * V3.0: Cada ferramenta opera de forma independente:
 * - BomSidebar gerencia suas próprias configurações via PropertiesService
 * - Todas as funções usam a aba ativa como fonte de dados
 * - Não existe mais dependência de uma aba "Config"
 */

// ============================================================================
// CONFIGURAÇÃO GLOBAL - BOM
// ============================================================================

const BOM_CONFIG = {
  KEYS: {
    // Chaves do BOM
    SOURCE_SHEET: 'Aba Origem',
    GROUP_L1: 'Agrupar por Nível 1',
    GROUP_L2: 'Agrupar por Nível 2',
    GROUP_L3: 'Agrupar por Nível 3',
    COL_1: 'Coluna 1',
    COL_2: 'Coluna 2',
    COL_3: 'Coluna 3',
    COL_4: 'Coluna 4',
    COL_5: 'Coluna 5',
    PROJECT: 'Project',
    BOM: 'BOM',
    KOJO_PREFIX: 'KOJO Prefixo',
    ENGINEER: 'Engenheiro',
    VERSION: 'Versão',
    DRIVE_FOLDER_ID: 'Pasta Drive ID',
    DRIVE_FOLDER_NAME: 'Pasta Nome',
    PDF_PREFIX: 'PDF Prefixo',
    PDF_BLOCKS: 'PDF Blocos Nome',
    SORT_BY: 'CLASSIFICAR POR',
    SORT_ORDER: 'ORDEM',

    EXCL_FILTERS: 'Filtros de Exclusão',

    // V3.7: seções (fases), observação e unidades
    SECTION_COL: 'Seção Coluna',
    SECTION_ORDER: 'Seção Ordem',      // ordem arrumada na sidebar (▲ ▼)
    KOJO_SEGMENTS: 'KOJO Segmentos',   // { OBRA: 'MTN', TRADE: 'PLB', ... } → prefixo
    COL_6: 'Coluna 6',
    OBS_RULES: 'Regras de Observação',
    UNITS_SHEET: 'Aba Unidades',
    UNITS_ID: 'Unidades Coluna ID',
    UNITS_L1: 'Unidades Nível 1',
    UNITS_L2: 'Unidades Nível 2',
    UNITS_L3: 'Unidades Nível 3',
  },
  // Valores padrão para quando nenhuma configuração existe
  DEFAULTS: {
    'Coluna 1': 'D - UNIT ID',
    'Coluna 2': 'J - DESC',
    'Coluna 3': 'M - UPC',
    'Coluna 4': 'L - UOM',
    'Coluna 5': 'O - PROJECT',
    'CLASSIFICAR POR': 'J - DESC',
    'ORDEM': 'Ascendente (A-Z, 0-9)',
    'Filtros de Exclusão': [],
    'Separador Lista Sufixo': '-',
    // Só agem com "Seções por" configurado e item em mais de uma seção
    'Regras de Observação':
      'SHOWER TRIM | PHASE 1 | (NO SHOWER HEADS)\n' +
      'SHOWER TRIM | FINAL | ONLY SHOWER HEADS',
  },
  COLORS: {
    HEADER_BG: '#2c3e50',
    SECTION_BG: '#3498db',
    INPUT_BG: '#ecf0f1',
    FONT_LIGHT: '#ffffff',
    FONT_DARK: '#2c3e50',
    FONT_SUBTLE: '#7f8c8d',
    BORDER: '#bdc3c7',
    FONT_FAMILY: 'Inter',
    PANEL_EMPTY_BG: '#95a5a6',
    PANEL_ERROR_BG: '#c0392b',
    // V3.7: blocos de seção (modelo Sheet10)
    SECTION_TITLE_BG: '#b7b7b7',
    SECTION_HEADER_BG: '#b7b7b7',
    SECTION_ZEBRA_BG: '#f3f3f3'
  },
  DELIMITER: '|||',
  TAB_COLOR: '#6fa8dc',   // V3.7: cor das abas BOM-… geradas (Request usa #f1c232)
  // V3.7: PDF A4 retrato com margem estreita. Medido no export do Sheets (12/2026): 96 px por
  // polegada → 8,27" − 2 × 0,25" = 7,77" ≈ 746 px úteis; 735 deixa folga de arredondamento.
  PDF: {
    MARGIN_IN: 0.25,
    PAGE_WIDTH_PX: 735,
    DESC_MIN_PX: 150
  }
};

// ============================================================================
// UTILITÁRIOS - BOM
// Usa funções centralizadas de lib/Shared/Utils.gs
// ============================================================================

const Utils = {
  /**
   * Extrai índice de coluna de config "A - Nome" ou "AA - Nome"
   * Usa SharedUtils para suporte a colunas AA, AB, etc.
   */
  getColumnIndex: (colConfig) => {
    return SharedUtils_getColumnIndexFromConfig(colConfig);
  },

  /**
   * Extrai nome do cabeçalho de config "A - Nome"
   */
  getColumnHeader: (colConfig) => {
    return SharedUtils_getColumnHeaderFromConfig(colConfig);
  },

  /**
   * Formata versão com zeros à esquerda: "1" → "01"
   */
  formatVersion: (input) => {
    return SharedUtils_formatVersion(input);
  },

  /**
   * Remove caracteres inválidos de nome de aba
   */
  sanitizeSheetName: (name) => {
    return SharedUtils_sanitizeSheetName(name);
  }
};

// ============================================================================
// CONFIGURAÇÃO - BOM (V3.0 - PropertiesService)
// Configurações salvas via PropertiesService, sem dependência de aba Config
// ============================================================================

const BOM_SETTINGS_KEY = 'BOM_SETTINGS_V3';

// V3.4: delega ao factory compartilhado (lib/Shared/Config.gs).
// Inicialização lazy: a ordem de avaliação dos arquivos no GAS não é garantida,
// então a chamada cross-file só acontece em runtime, nunca no load.
const ConfigService = {
  _svc: null,
  _store() {
    if (!this._svc) {
      this._svc = SharedConfig_createDocConfigService(
        BOM_SETTINGS_KEY,
        () => ({ ...BOM_CONFIG.DEFAULTS })
      );
    }
    return this._svc;
  },
  getAll() { return this._store().getAll(); },
  get(key, defaultValue = '') { return this._store().get(key, defaultValue); },
  saveAll(config) { return this._store().saveAll(config); }
};

// ============================================================================
// FUNÇÕES DE SUPORTE - BOM
// ============================================================================

/**
 * Retorna valores únicos de uma coluna para uso em filtros e painéis
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Aba de dados
 * @param {number} columnIndex - Índice da coluna (1-indexed)
 * @returns {Array} Valores únicos ordenados
 */
function getUniqueColumnValues(sheet, columnIndex, split) {
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  // Sem cache: os valores únicos são lidos sempre frescos da aba fonte.
  // O cache anterior (180s, chave sheetId+coluna) não detectava edição
  // in-place dos dados e deixava os painéis desatualizados.
  let values = sheet.getRange(2, columnIndex, lastRow - 1).getValues().flat();
  // V3.7: coluna de seção — "PHASE 1, FINAL" vira duas opções
  if (split) values = values.flatMap(v => bom_splitValues(v));
  // V3.5: descarta só célula vazia — o antigo filter(v => v) também sumia com o 0
  // e trim: "X" e "X " eram duas opções no painel
  return [...new Set(values
    .map(v => (typeof v === 'string' ? v.trim() : v))
    .filter(v => v !== null && String(v) !== ''))]
    .sort((a, b) => String(a).localeCompare(String(b), undefined, { numeric: true }));
}

// ============================================================================
// PROCESSAMENTO DE RELATÓRIOS (BOM)
// ============================================================================

/**
 * Processa relatórios BOM com configurações passadas pela sidebar HTML
 * Esta é a ÚNICA função de processamento - recebe TUDO do frontend
 *
 * @public
 * @param {Array<{combination: string, kojoSuffix: string}>} selections - Combinações a processar
 * @param {Object} reportSettings - Todas as configurações da sidebar
 * @returns {{success: boolean, message: string}}
 */
function runProcessingFromHtml(selections, reportSettings) {
  if (!selections || selections.length === 0) {
    return { success: false, message: 'Nenhuma combinação recebida do painel' };
  }

  // Salva configurações para próximo uso
  ConfigService.saveAll(reportSettings);

  return processBomCore(selections, reportSettings);
}



/**
 * Processa e gera relatórios BOM (Bill of Materials)
 * Função principal do sistema de relatórios
 *
 * Para cada combinação selecionada:
 * 1. Filtra dados da aba fonte pelo grupo
 * 2. Agrupa e soma quantidades por item
 * 3. Cria/limpa aba de destino
 * 4. Formata relatório com cabeçalhos e totais
 *
 * @public
 * @param {Array<{combination: string, kojoSuffix: string}>} combinationsToProcess - Combinações a processar
 * @param {Object} settings - Configurações da sidebar
 * @param {string} settings.Aba_Fonte - Nome da aba com dados brutos
 * @param {string} settings.Grupo_Nivel_1 - Configuração do primeiro nível de grupo
 * @param {string} [settings.Grupo_Nivel_2] - Segundo nível de grupo (opcional)
 * @param {string} [settings.Grupo_Nivel_3] - Terceiro nível de grupo (opcional)
 * @param {string} settings.Ordenar_Por - Coluna para ordenação
 * @param {string} settings.Ordem_Classificacao - 'asc' ou 'desc'
 * @returns {{success: boolean, message: string}} Resultado da operação
 */
function processBomCore(combinationsToProcess, settings) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const K = BOM_CONFIG.KEYS;

  const sourceSheet = ss.getSheetByName(settings[K.SOURCE_SHEET]);
  if (!sourceSheet) {
    return { success: false, message: `Aba de origem "${settings[K.SOURCE_SHEET]}" não encontrada` };
  }

  const levels = _bomActiveLevels(settings);
  const groupIndices = levels.map(l => Utils.getColumnIndex(l.col));

  const bomCols = {
    c1: Utils.getColumnIndex(settings[K.COL_1]),
    c2: Utils.getColumnIndex(settings[K.COL_2]),
    c3: Utils.getColumnIndex(settings[K.COL_3]),
    c4: Utils.getColumnIndex(settings[K.COL_4]),
    c5: Utils.getColumnIndex(settings[K.COL_5]),
    c6: settings[K.COL_6] ? Utils.getColumnIndex(settings[K.COL_6]) : -1
  };

  // V3.7: seções (um bloco por valor da coluna, empilhados no mesmo relatório).
  // Regras de observação só existem com seções; a coluna de observação aparece no
  // relatório se há coluna de observação escolhida ou regra ativa.
  const sectionIdx = settings[K.SECTION_COL] ? Utils.getColumnIndex(settings[K.SECTION_COL]) - 1 : -1;
  // Ordem dos blocos: a da sidebar (▲ ▼); depois a do dropdown da coluna; o resto em ordem natural
  const savedOrder = Array.isArray(settings[K.SECTION_ORDER]) ? settings[K.SECTION_ORDER] : [];
  const sectionOrder = sectionIdx >= 0 ? savedOrder.concat(_bomListValidationValues(sourceSheet, sectionIdx + 1)) : [];
  const obsRules = sectionIdx >= 0 ? bom_parseObsRules(settings[K.OBS_RULES]) : [];
  const hasObs = bomCols.c6 > 0 || obsRules.length > 0;
  const obsHeader = bomCols.c6 > 0 ? Utils.getColumnHeader(settings[K.COL_6]) : 'OBS';

  let unitsLookup = null;
  try {
    unitsLookup = _bomUnitsLookup(ss, settings, levels);
  } catch (e) {
    return { success: false, message: e.message };
  }

  const sortColumnConfig = settings[K.SORT_BY] || settings[K.COL_2];
  const sortColumnIndex = Utils.getColumnIndex(sortColumnConfig) - 1;
  const sortOrder = settings[K.SORT_ORDER] === 'Descendente (Z-A, 9-0)' ? 'desc' : 'asc';

  if(sortColumnIndex < 0) {
    return { success: false, message: `Coluna de classificação "${sortColumnConfig}" inválida.` };
  }

  const dataMap = new Map();
  combinationsToProcess.forEach(item => dataMap.set(item.combination, []));

  const lastDataRow = sourceSheet.getLastRow();
  if (lastDataRow < 2) {
    return { success: false, message: `Aba "${settings[K.SOURCE_SHEET]}" não tem dados.` };
  }
  const allData = sourceSheet.getRange(2, 1, lastDataRow - 1, sourceSheet.getLastColumn()).getValues();

  // Filtros de exclusão: vals = valores PERMITIDOS (check = manter, uncheck = excluir)
  const allExcl = (settings[K.EXCL_FILTERS] || [])
    .filter(f => f.col && Array.isArray(f.vals) && f.vals.length > 0)
    .map(f => ({
      colIdx: Utils.getColumnIndex(f.col) - 1,
      allowed: new Set(f.vals.map(v => String(v).trim().toLowerCase()))
    }))
    .filter(r => r.colIdx >= 0);
  // V3.7: filtro na coluna de seção age por seção (desmarcar PHASE 1 tira só o bloco
  // PHASE 1 de uma linha "PHASE 1, FINAL"), não na linha inteira
  const exclRules = allExcl.filter(r => r.colIdx !== sectionIdx);
  const sectionAllowed = allExcl.filter(r => r.colIdx === sectionIdx).reduce((acc, r) => {
    const o = {};
    r.allowed.forEach(v => { if (!acc || acc[v]) o[v] = true; });
    return o;
  }, null);

  // Texto com espaço sobrando vira item/combinação diferente; número e data passam intactos
  const clean = v => (typeof v === 'string' ? v.trim() : v);

  for (const row of allData) {
    // V3.5: célula vazia nunca é excluída — o painel de filtro não oferece o vazio
    // para marcar, então antes toda linha em branco na coluna filtrada sumia.
    if (exclRules.length > 0 && exclRules.some(r => {
      const val = String(row[r.colIdx] ?? '').trim().toLowerCase();
      return val !== '' && !r.allowed.has(val);
    })) continue;

    const rowCombination = groupIndices
      .map(index => String(row[index - 1] ?? '').trim())
      .join(BOM_CONFIG.DELIMITER);
    if (!dataMap.has(rowCombination)) continue;

    const manual = bomCols.c6 > 0 ? row[bomCols.c6 - 1] : '';
    const description = row[bomCols.c2 - 1];
    const sections = sectionIdx >= 0
      ? bom_sectionsFor({ sectionRaw: row[sectionIdx], manual, description, rules: obsRules, allowed: sectionAllowed })
      : [{ section: '', obs: hasObs ? bom_observationFor({ manual, description, section: '', rowSections: [], rules: [] }) : '' }];

    sections.forEach(sec => {
      dataMap.get(rowCombination).push([
        clean(row[bomCols.c1 - 1]), clean(description), clean(row[bomCols.c3 - 1]),
        clean(row[bomCols.c4 - 1]), SharedUtils_toNumber(row[bomCols.c5 - 1]),
        sec.obs,
        row[sortColumnIndex], // Valor para classificação
        sec.section
      ]);
    });
  }

  const sourceName = sourceSheet.getName();
  // TASK do nome da aba: dos segmentos; config antiga sem segmentos → do prefixo em texto
  const kojoSeg = settings[K.KOJO_SEGMENTS];
  const hasSeg = kojoSeg && typeof kojoSeg === 'object' && Object.keys(kojoSeg).some(k => kojoSeg[k]);
  const kojoTask = (hasSeg ? kojoSeg : bom_parseKojoPrefix(settings[K.KOJO_PREFIX])).TASK || '';
  const usedNames = new Set();
  const skipped = [];   // { name, reason } — mostrado na sidebar
  const warnings = [];  // V3.7: relatório criado, mas com algo a conferir
  let createdCount = 0;
  combinationsToProcess.forEach(item => {
    const { combination, kojoSuffix } = item;
    const label = String(combination).split(BOM_CONFIG.DELIMITER).join('.');
    const rawData = dataMap.get(combination);
    if (!rawData || rawData.length === 0) {
      skipped.push({ name: label, reason: 'nenhuma linha na aba fonte' });
      return;
    }

    // V3.7: aba "BOM-<TASK>-<sufixo>" (antes só o sufixo), com cor — fáceis de agrupar
    const sanitizedName = Utils.sanitizeSheetName(bom_reportSheetName(kojoTask, kojoSuffix));
    const legacyName = Utils.sanitizeSheetName(kojoSuffix);

    // V3.5: guardas antes do clear() — nunca limpar a fonte nem aba que não é relatório,
    // e duas combinações que viram o mesmo nome (ex.: "A/B" e "A:B" → "A_B") não se sobrescrevem.
    if (!sanitizedName) {
      skipped.push({ name: label, reason: 'sufixo KOJO vazio' });
      return;
    }
    if (sanitizedName === sourceName) {
      skipped.push({ name: sanitizedName, reason: 'mesmo nome da aba de dados' });
      return;
    }
    if (usedNames.has(sanitizedName)) {
      skipped.push({ name: sanitizedName, reason: 'nome repetido nesta geração' });
      return;
    }

    let targetSheet = ss.getSheetByName(sanitizedName);
    // Relatório já gerado com o nome antigo (só o sufixo): renomeia em vez de criar outra aba
    if (!targetSheet && legacyName && legacyName !== sanitizedName && legacyName !== sourceName) {
      const legacy = ss.getSheetByName(legacyName);
      if (legacy && _isGeneratedReportSheet(legacy)) {
        legacy.setName(sanitizedName);
        const docProps = PropertiesService.getDocumentProperties();
        docProps.deleteProperty('BOM_META_' + legacyName);
        targetSheet = legacy;
      }
    }
    if (targetSheet && !_isGeneratedReportSheet(targetSheet) && targetSheet.getLastRow() > 0) {
      skipped.push({ name: sanitizedName, reason: 'já existe uma aba com esse nome que não é relatório BOM' });
      return;
    }
    usedNames.add(sanitizedName);

    // Sem seções: uma tabela só (título null), como antes da V3.7
    const tables = bom_buildSectionTables(rawData, sortOrder, sectionOrder)
      .map(t => ({
        title: sectionIdx >= 0 ? (t.title || '(NO PHASE)') : null,
        rows: hasObs ? t.rows : t.rows.map(r => r.slice(0, 5))
      }));
    if (sectionIdx >= 0 && tables.some(t => t.title === '(NO PHASE)')) {
      warnings.push({ name: sanitizedName, reason: 'itens sem valor na coluna de seção' });
    }

    let unitsText = null;   // null = relatório sem a linha UNITS
    if (unitsLookup) {
      const units = unitsLookup(String(combination).split(BOM_CONFIG.DELIMITER));
      unitsText = units.join(', ');
      if (units.length === 0) warnings.push({ name: sanitizedName, reason: 'nenhuma unidade encontrada' });
    }

    // V3.7: um relatório que falha vai para a lista de pulados e os outros seguem
    // (antes a exceção derrubava a geração inteira e o resto nem era tentado)
    try {
      if (targetSheet) {
        targetSheet.clear();
      } else {
        targetSheet = ss.insertSheet(sanitizedName);
      }
      targetSheet.setTabColor(BOM_CONFIG.TAB_COLOR);
      createAndFormatReport(targetSheet, kojoSuffix, tables, settings,
        { unitsText: unitsText, obsHeader: hasObs ? obsHeader : null });
    } catch (e) {
      console.error(`[BOM] ${sanitizedName}: ${e.message}\n${e.stack}`);
      skipped.push({ name: sanitizedName, reason: 'erro: ' + e.message });
      return;
    }

    // Persiste os valores individuais de cada nível para uso no nome do PDF
    const levelValues = combination.split(BOM_CONFIG.DELIMITER);
    PropertiesService.getDocumentProperties().setProperty(
      'BOM_META_' + sanitizedName,
      JSON.stringify({ l1: levelValues[0] || '', l2: levelValues[1] || '', l3: levelValues[2] || '' })
    );

    createdCount++;
  });

  return { success: true, created: createdCount, skipped: skipped, warnings: warnings };
}

/**
 * V3.7: prefixo KOJO da configuração — pelos segmentos, se houver algum escolhido;
 * senão o texto livre antigo ("KOJO Prefixo").
 */
function _bomKojoPrefixFromSettings(settings) {
  const K = BOM_CONFIG.KEYS;
  const seg = settings[K.KOJO_SEGMENTS];
  if (seg && typeof seg === 'object' && Object.keys(seg).some(k => String(seg[k] || '').trim() !== '')) {
    return bom_buildKojoPrefix(seg);
  }
  return settings[K.KOJO_PREFIX] || '';
}

/**
 * V3.7: níveis de agrupamento configurados (vazios fora), com o número do nível.
 * @returns {Array<{level: number, col: string}>}
 */
function _bomActiveLevels(settings) {
  const K = BOM_CONFIG.KEYS;
  return [
    { level: 1, col: settings[K.GROUP_L1] },
    { level: 2, col: settings[K.GROUP_L2] },
    { level: 3, col: settings[K.GROUP_L3] },
  ].filter(l => l.col);
}

/**
 * V3.7: monta a busca de unidades a partir da aba de unidades (tabela pura, sem
 * tabela dinâmica). Cada nível de agrupamento pode ser ligado a uma coluna dessa aba;
 * nível sem ligação não entra na busca.
 *
 * @returns {null|function(string[]): string[]} null = recurso desligado
 * @throws {Error} configuração incompleta (aba ou colunas inexistentes)
 */
function _bomUnitsLookup(ss, settings, levels) {
  const K = BOM_CONFIG.KEYS;
  const sheetName = settings[K.UNITS_SHEET];
  if (!sheetName) return null;

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Aba de unidades "${sheetName}" não encontrada.`);
  const idCol = Utils.getColumnIndex(settings[K.UNITS_ID]);
  if (idCol < 1) throw new Error('Unidades: escolha a coluna do ID da unidade.');

  const levelKeys = { 1: K.UNITS_L1, 2: K.UNITS_L2, 3: K.UNITS_L3 };
  const levelIdx = levels.map(l => {
    const cfg = settings[levelKeys[l.level]];
    return cfg ? Utils.getColumnIndex(cfg) - 1 : -1;
  });
  if (levelIdx.every(i => i < 0)) {
    throw new Error('Unidades: ligue ao menos um nível de agrupamento a uma coluna da aba de unidades.');
  }

  const lastRow = sheet.getLastRow();
  const rows = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const index = bom_buildUnitsIndex(rows, idCol - 1, levelIdx);

  const lookup = parts => {
    const key = bom_unitsKey(parts, levelIdx);
    return key === null ? [] : (index[key] || []);
  };
  // Andar de cada unidade (coluna com cabeçalho FLOOR/ANDAR), para o modelo de sufixo
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h || '').trim().toUpperCase());
  const floorIdx = headers.findIndex(h => /FLOOR|ANDAR|PAVIMENTO/.test(h));
  const floorById = {};
  if (floorIdx >= 0) rows.forEach(r => { floorById[String(r[idCol - 1]).trim()] = r[floorIdx]; });
  lookup.floorsOf = ids => ids.map(id => floorById[id]).filter(v => v !== undefined && String(v).trim() !== '');
  return lookup;
}

/**
 * V3.7 (sidebar): sufixo KOJO de cada combinação a partir de um modelo com dados da
 * planilha — {N1} {N2} {N3} (valores dos níveis), {UNITS} (unidades), {FLOORS}
 * (andares dessas unidades) e {COUNT} (quantas unidades). Ex.: "{N1}.{UNITS}".
 * @param {string[]} combinations - chaves das combinações ("A2|||UNTYPICAL")
 * @param {string} template
 * @param {string} listSep - separador de {UNITS}/{FLOORS}
 * @param {Object} settings - estado da sidebar (aba de unidades e ligações)
 * @returns {{success: boolean, suffixes?: Object<string, string>, message?: string}}
 */
function buildKojoSuffixes(combinations, template, listSep, settings) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const needsUnits = /\{(UNITS|FLOORS|COUNT)\}/i.test(String(template || ''));
    const lookup = needsUnits ? _bomUnitsLookup(ss, settings, _bomActiveLevels(settings)) : null;
    if (needsUnits && !lookup) {
      return { success: false, message: 'Configure a aba de unidades (aba 2. Config.) para usar {UNITS}, {FLOORS} ou {COUNT}.' };
    }
    const suffixes = {};
    (combinations || []).forEach(combo => {
      const levels = String(combo).split(BOM_CONFIG.DELIMITER);
      const units = lookup ? lookup(levels) : [];
      suffixes[combo] = bom_applySuffixTemplate(template, {
        levels: levels, units: units, floors: lookup ? lookup.floorsOf(units) : []
      }, listSep);
    });
    return { success: true, suffixes: suffixes };
  } catch (e) {
    return { success: false, message: e.message };
  }
}


/**
 * V3.7: itens do dropdown (validação "lista de itens" ou "lista de um intervalo") da
 * coluna, na ordem da validação. Olha as primeiras linhas de dados e usa a primeira
 * validação de lista que achar. Sem dropdown → [].
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} col - 1-based
 * @returns {string[]}
 */
function _bomListValidationValues(sheet, col) {
  try {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    const rules = sheet.getRange(2, col, Math.min(lastRow - 1, 50), 1).getDataValidations();
    const T = SpreadsheetApp.DataValidationCriteria;
    for (const [rule] of rules) {
      if (!rule) continue;
      const type = rule.getCriteriaType();
      const args = rule.getCriteriaValues();
      if (type === T.VALUE_IN_LIST) return (args[0] || []).map(v => String(v).trim()).filter(Boolean);
      if (type === T.VALUE_IN_RANGE && args[0]) {
        return args[0].getValues().flat().map(v => String(v).trim()).filter(Boolean);
      }
    }
  } catch (e) {
    console.warn(`[BOM] validação da coluna ${col}: ${e.message}`);
  }
  return [];
}

/**
 * V3.7 (sidebar): seções de uma coluna — itens do dropdown na ordem dele, depois os
 * valores da aba que não estão no dropdown (células com vários valores já separadas).
 * @returns {string[]}
 */
function getSectionValues(colName, sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetName ? ss.getSheetByName(sheetName) : null;
  const col = colName ? Utils.getColumnIndex(colName) : -1;
  if (!sheet || col < 1) return [];
  const fromList = _bomListValidationValues(sheet, col);
  const found = getUniqueColumnValues(sheet, col, true).map(String);
  const seen = new Set(fromList.map(v => v.toUpperCase()));
  return fromList.concat(found.filter(v => !seen.has(v.toUpperCase())));
}

/**
 * V3.7 (sidebar): liga as colunas da aba de unidades sozinho.
 * - ID: cabeçalho com "UNIT ID" (senão "ID"; senão a coluna A);
 * - cada nível de agrupamento: a coluna cujos VALORES mais batem com os do nível
 *   (bom_bestColumnByValues), fora a do ID. Nível sem correspondência fica sem ligação.
 * @param {string} sourceSheetName
 * @param {string[]} groupCols - colunas dos níveis 1..3 na fonte ('' = nível vazio)
 * @param {string} unitsSheetName
 * @returns {{id: string, levels: string[]}}
 */
function autoDetectUnitsColumns(sourceSheetName, groupCols, unitsSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const units = ss.getSheetByName(unitsSheetName);
  const source = ss.getSheetByName(sourceSheetName);
  const result = { id: '', levels: (groupCols || []).map(() => '') };
  if (!units || units.getLastRow() < 2) return result;

  const labels = _getColumnsFromSheet(units);          // "A - UNIT ID", ...
  const data = units.getRange(2, 1, units.getLastRow() - 1, labels.length).getValues();
  const header = l => String(Utils.getColumnHeader(l) || '').trim().toUpperCase();

  result.id = labels.find(l => /UNIT\s*ID/.test(header(l)))
    || labels.find(l => /(^|\W)ID($|\W)/.test(header(l)))
    || labels[0] || '';

  const candidates = labels
    .map((label, i) => ({ label, values: data.map(r => r[i]) }))
    .filter(c => c.label !== result.id);
  result.levels = (groupCols || []).map(col => {
    const idx = col && source ? Utils.getColumnIndex(col) : -1;
    if (idx < 1) return '';
    return bom_bestColumnByValues(getUniqueColumnValues(source, idx), candidates);
  });
  return result;
}

/**
 * Escreve um relatório: cabeçalho (PROJECT..LAST UPDATE, + UNITS) e uma ou mais tabelas.
 *
 * @param {Array<{title: string|null, rows: Array<Array>}>} tables - title null = tabela
 *        única no formato antigo (linha em branco após o cabeçalho); com título, cada
 *        bloco é título mesclado + cabeçalho de colunas + itens, separados por uma linha
 *        em branco (modelo Sheet10)
 * @param {Object} [extra]
 * @param {string|null} [extra.unitsText] - lista de unidades; null = sem a linha UNITS
 * @param {string|null} [extra.obsHeader] - cabeçalho da 6ª coluna; null = relatório de 5 colunas
 */
function createAndFormatReport(sheet, kojoSuffix, tables, settings, extra) {
  const K = BOM_CONFIG.KEYS;
  const opts = extra || {};
  const nCols = opts.obsHeader ? 6 : 5;
  const sectioned = tables.some(t => t.title !== null && t.title !== undefined);

  // ✅ FIX (B4): clear() não remove banding (é objeto do Sheet, não do Range).
  // Sem isto, regerar a mesma aba lança "conflicting banding" em applyRowBanding.
  sheet.getBandings().forEach(b => b.remove());
  // V3.7: o relatório agora muda de forma (5↔6 colunas, UNITS, blocos de seção).
  // Desfaz mesclas, alturas e a proteção da geração anterior — mesclar dentro de uma
  // mescla antiga dá erro, e a proteção se acumulava a cada regeração.
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.setRowHeights(1, Math.min(sheet.getMaxRows(), 12), 21);
  sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .filter(p => p.getDescription() === 'Cabeçalho protegido')
    .forEach(p => { try { p.remove(); } catch (e) { /* sem permissão: segue */ } });

  const reportConfig = {
    project: settings[K.PROJECT],
    bom: settings[K.BOM],
    // V3.7: prefixo montado pelos 6 segmentos (OBRA.TRADE.TASK.ORIGIN.BUILDING.LOCATION);
    // config antiga sem segmentos continua usando o texto livre
    kojoPrefix: _bomKojoPrefixFromSettings(settings),
    engineer: settings[K.ENGINEER],
    version: Utils.formatVersion(settings[K.VERSION])  // ✅ FIX: aplica zero-pad na escrita
  };
  const headerRow = [
    Utils.getColumnHeader(settings[K.COL_1]),
    Utils.getColumnHeader(settings[K.COL_2]),
    Utils.getColumnHeader(settings[K.COL_3]),
    Utils.getColumnHeader(settings[K.COL_4]),
    'QTY'
  ];
  if (opts.obsHeader) headerRow.push(opts.obsHeader);

  const lastUpdate = Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'MM/dd/yyyy');
  // Sem prefixo, o KOJO é só o sufixo; prefixo terminado em "." não vira ".."
  const bomKojoComplete = bom_joinKojo(reportConfig.kojoPrefix, kojoSuffix);

  const headerValues = [
    ['PROJECT:', reportConfig.project], ['BOM:', reportConfig.bom], ['BOM KOJO:', bomKojoComplete],
    ['ENG.:', reportConfig.engineer], ['VERSION:', reportConfig.version], ['LAST UPDATE:', lastUpdate]
  ];
  // V3.7: linha 7 = unidades atendidas pela combinação (quando a aba de unidades está configurada)
  const unitsRow = opts.unitsText === null || opts.unitsText === undefined ? 0 : headerValues.length + 1;
  if (unitsRow) headerValues.push(['UNITS:', opts.unitsText]);

  sheet.getRange(1, 2, headerValues.length, 1).setNumberFormat('@STRING@');
  sheet.getRange(1, 1, headerValues.length, 2).setValues(headerValues);
  for (let r = 1; r <= headerValues.length; r++) {
    sheet.getRange(r, 2, 1, nCols - 1).merge();
  }
  sheet.getRange(1, 1, headerValues.length, nCols).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);

  // Corpo: monta tudo numa matriz e escreve de uma vez; guarda onde cada bloco caiu
  // para formatar depois. Uma linha em branco entre o cabeçalho e o corpo.
  const firstRow = headerValues.length + 2;
  const blank = () => new Array(nCols).fill('');
  const body = [];
  const blocks = [];   // { titleRow, headerRow, lastRow } (linhas da aba, 1-based)
  tables.forEach((t, i) => {
    if (i > 0) body.push(blank());
    let titleRow = 0;
    if (sectioned) {
      const tr = blank(); tr[0] = t.title;
      body.push(tr);
      titleRow = firstRow + body.length - 1;
    }
    body.push(headerRow.slice());
    const hRow = firstRow + body.length - 1;
    t.rows.forEach(r => body.push(r.slice(0, nCols)));
    blocks.push({ titleRow: titleRow, headerRow: hRow, lastRow: firstRow + body.length - 1 });
  });

  if (body.length > 0) {
    sheet.getRange(firstRow, 1, body.length, nCols).setValues(body);
    // V3.5: tudo alinhado à esquerda (número incluso — UPC e QTY vinham à direita)
    sheet.getRange(1, 1, firstRow + body.length - 1, nCols).setHorizontalAlignment('left');
  }
  if (!sectioned) {
    // Tabela única: formato antigo, com banding
    blocks.forEach(b => {
      sheet.getRange(b.headerRow, 1, b.lastRow - b.headerRow + 1, nCols)
        .applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
      sheet.getRange(b.headerRow, 1, 1, nCols).setFontWeight('bold');
    });
  } else if (body.length > 0) {
    // V3.7: blocos com cores pintadas, sem banding. Um banding por bloco falhava no 2º
    // ("não é possível adicionar cores alternadas a um intervalo que já tenha") e o
    // relatório ficava pela metade. Pinta tudo numa chamada só.
    const C = BOM_CONFIG.COLORS;
    const bgs = body.map(() => new Array(nCols).fill(null));
    blocks.forEach(b => {
      if (b.titleRow) bgs[b.titleRow - firstRow].fill(C.SECTION_TITLE_BG);
      bgs[b.headerRow - firstRow].fill(C.SECTION_HEADER_BG);
      // 1ª linha de item cinza, depois alterna (cópia editada A2.TYPICAL, 12/2026)
      for (let r = b.headerRow + 1; r <= b.lastRow; r++) {
        if ((r - b.headerRow) % 2 === 1) bgs[r - firstRow].fill(C.SECTION_ZEBRA_BG);
      }
    });
    sheet.getRange(firstRow, 1, body.length, nCols).setBackgrounds(bgs);
    blocks.forEach(b => {
      if (b.titleRow) {
        sheet.getRange(b.titleRow, 1, 1, nCols).merge()
          .setFontWeight('bold').setHorizontalAlignment('center');
      }
      sheet.getRange(b.headerRow, 1, 1, nCols).setFontWeight('bold');
    });
    // Coluna 1 e QTY centralizadas; descrição quebra linha (largura fixa, altura cresce)
    const centered = [], wrapped = [];
    blocks.forEach(b => {
      centered.push(`A${b.headerRow}:A${b.lastRow}`, `E${b.headerRow}:E${b.lastRow}`);
      if (b.lastRow > b.headerRow) wrapped.push(`B${b.headerRow + 1}:B${b.lastRow}`);
    });
    sheet.getRangeList(centered).setHorizontalAlignment('center');
    if (wrapped.length) sheet.getRangeList(wrapped).setWrap(true);
  }

  // Largura: só linhas de tabela (o título está mesclado na largura toda).
  // Com seções a descrição quebra linha, então o teto dela cai para 400 px.
  const tableValues = [];
  tables.forEach(t => { tableValues.push(headerRow); t.rows.forEach(r => tableValues.push(r)); });
  _fitReportColumns(sheet, headerValues, tableValues, nCols, sectioned ? { 1: 400 } : null);
  if (sectioned) {
    // Descrição (B) fica com o que sobra da largura útil da A4 depois das outras colunas:
    // o PDF sai em 100%, sem encolher, e a descrição quebra linha dentro disso
    let others = 0;
    for (let c = 1; c <= nCols; c++) if (c !== 2) others += sheet.getColumnWidth(c);
    sheet.setColumnWidth(2, Math.max(BOM_CONFIG.PDF.DESC_MIN_PX, BOM_CONFIG.PDF.PAGE_WIDTH_PX - others));
  }

  // Lista longa de unidades: quebra de linha. Célula mesclada não ajusta a altura
  // sozinha, então a altura sai da largura somada de B até a última coluna.
  if (unitsRow) {
    sheet.getRange(unitsRow, 2).setWrap(true).setVerticalAlignment('top');
    let widthPx = 0;
    for (let c = 2; c <= nCols; c++) widthPx += sheet.getColumnWidth(c);
    const charsPerLine = Math.max(10, Math.floor((widthPx - 8) / 7.5));
    const lines = Math.max(1, Math.ceil(String(opts.unitsText).length / charsPerLine));
    sheet.setRowHeight(unitsRow, 21 * lines);
  }

  try {
    const protection = sheet.getRange(1, 1, firstRow - 1, nCols).protect();
    protection.setDescription('Cabeçalho protegido').removeEditors(protection.getEditors());
  } catch (e) {
    Logger.log(`Aviso: ${e.message}`);
  }
}

/**
 * V3.5: largura das colunas (5, ou 6 com OBSERVATIONS) pelo conteúdo, com teto e piso.
 *
 * autoResizeColumns sozinho não serve: sem flush() ele mede a aba antes da escrita
 * e devolve largura errada, e costuma cortar o texto em negrito. Por isso a largura
 * final é o MAIOR entre o auto ajuste (após flush) e uma estimativa por caracteres,
 * limitada por coluna — o teto da DESC segura o PDF (fitw) legível.
 * Linhas do cabeçalho só contam na coluna A: o valor em B está mesclado até a última coluna.
 */
function _fitReportColumns(sheet, headerValues, tableValues, nCols, maxOverride) {
  const n = nCols || 5;
  const PX_PER_CHAR = 7.5;   // Arial 10, texto majoritariamente em maiúsculas
  const PAD = 16;
  const MIN = 50;
  const MAX = [200, 600, 160, 160, 120, 300];
  Object.keys(maxOverride || {}).forEach(k => { MAX[k] = maxOverride[k]; });

  const maxChars = new Array(n).fill(0);
  headerValues.forEach(r => { maxChars[0] = Math.max(maxChars[0], String(r[0]).length); });
  tableValues.forEach(r => r.forEach((v, c) => {
    maxChars[c] = Math.max(maxChars[c], String(v ?? '').length);
  }));

  SpreadsheetApp.flush();
  sheet.autoResizeColumns(1, n);

  for (let c = 0; c < n; c++) {
    const estimate = Math.ceil(maxChars[c] * PX_PER_CHAR) + PAD;
    const auto = sheet.getColumnWidth(c + 1) + PAD;
    sheet.setColumnWidth(c + 1, Math.min(MAX[c], Math.max(MIN, auto, estimate)));
  }
}

/**
 * Remove abas de relatório geradas
 * V3.1: Usa aba fonte configurada (não aba ativa) como proteção
 *
 * @public
 * @menuitem '🔧 Relatórios Dinâmicos' > '🗑️ Limpar Relatórios'
 * @returns {void}
 */
function clearOldReports() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ✅ FIX (B1): apaga SOMENTE abas com assinatura de relatório BOM gerado.
  // A aba de dados (fonte) e abas auxiliares nunca são tocadas.
  const reportSheets = ss.getSheets().filter(_isGeneratedReportSheet);
  if (reportSheets.length === 0) {
    ui.alert('Nada a limpar', 'Nenhuma aba de relatório BOM gerado foi encontrada.', ui.ButtonSet.OK);
    return;
  }

  const names = reportSheets.map(s => s.getName());
  const response = ui.alert(
    'Confirmação',
    `Apagar ${names.length} aba(s) de relatório BOM?\n\n${names.join(', ')}\n\n` +
    `A aba de dados e quaisquer abas auxiliares NÃO serão tocadas.`,
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  // ✅ FIX (B8): remove também a meta (BOM_META_*) de cada relatório apagado
  const docProps = PropertiesService.getDocumentProperties();
  let deletedCount = 0;
  reportSheets.forEach(sheet => {
    docProps.deleteProperty('BOM_META_' + sheet.getName());
    ss.deleteSheet(sheet);
    deletedCount++;
  });
  ui.alert('Limpeza Concluída', `${deletedCount} aba(s) de relatório removida(s).`, ui.ButtonSet.OK);
}

// ============================================================================
// COLUNAS — helpers usados pelo BomSidebar
// ============================================================================

/**
 * Retorna colunas de uma aba pelo nome (ou aba ativa se não informado)
 */
function getSheetColumnsByName(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
  return _getColumnsFromSheet(sheet);
}

function _getColumnsFromSheet(sheet) {
  return SharedUtils_getColumnLabelsFromSheet(sheet);
}

// ============================================================================
// EXPORTAÇÃO PDF (V3.1)
// ============================================================================

/**
 * Monta o nome do arquivo PDF a partir de blocos configurados no sidebar.
 * @param {Sheet} sheet - Aba do relatório
 * @param {string} blocksConfigJson - JSON com {blocks, separator, find, replace}
 * @returns {string} Nome do arquivo (sem .pdf)
 */
function _assemblePdfFilename(sheet, blocksConfigJson) {
  try {
    const config = blocksConfigJson ? JSON.parse(blocksConfigJson) : null;
    let name;
    if (!config || !config.blocks || config.blocks.length === 0) {
      const f = _reportFields(sheet, PropertiesService.getDocumentProperties());
      name = f.kojo || sheet.getName();
    } else {
      const f = _reportFields(sheet, PropertiesService.getDocumentProperties());
      const fields = { ...f, sheet_name: sheet.getName() };
      const globalSep = config.separator || '-';
      const segments = [];
      config.blocks.forEach(b => {
        const val = b.type === 'text' ? (b.value || '') : (fields[b.type] || '');
        if (!val) return;
        if (segments.length > 0) {
          segments.push((b.sep !== '' && b.sep != null) ? b.sep : globalSep);
        }
        segments.push(val);
      });
      name = segments.join('');
    }
    const rules = config ? (config.findReplaceRules || (config.find ? [{ find: config.find, replace: config.replace || '' }] : [])) : [];
    rules.forEach(r => {
      if (!r.find) return;
      if (r.regex) {
        try { name = name.replace(new RegExp(r.find, 'g'), r.replace || ''); } catch(e) {}
      } else {
        name = name.split(r.find).join(r.replace || '');
      }
    });
    return name || sheet.getName();
  } catch (e) {
    Logger.log('_assemblePdfFilename error: ' + e.message);
    return sheet.getName();
  }
}

/**
 * Exporta abas selecionadas para PDF via sidebar HTML
 * Chamada pela sidebar BomSidebar.html
 *
 * @public
 * @param {string[]} sheetNames - Nomes das abas a exportar
 * @param {string} folderInput - ID da pasta Drive ou nome para criar
 * @param {string} blocksConfigJson - JSON com blocos do nome ({blocks, separator, find, replace})
 * @returns {{success: boolean, message?: string, exported?: number, folder?: string}}
 */
const _EXPORT_PROGRESS_KEY = 'PDF_EXPORT_PROGRESS_V1';

function getExportProgress() {
  const raw = CacheService.getUserCache().get(_EXPORT_PROGRESS_KEY);
  return raw ? JSON.parse(raw) : { status: 'idle' };
}

function _setExportProgress(done, total, current, status) {
  CacheService.getUserCache().put(
    _EXPORT_PROGRESS_KEY,
    JSON.stringify({ status: status || 'running', done, total, current: current || '' }),
    600
  );
}

function runPdfExportFromHtml(sheetNames, folderInput, blocksConfigJson) {
  if (!sheetNames || sheetNames.length === 0) {
    return { success: false, message: 'Nenhuma aba selecionada' };
  }
  const folder = getFolderFromInput(folderInput, folderInput);
  if (!folder) return { success: false, message: `Pasta não encontrada ou inválida: ${folderInput}` };

  const total = sheetNames.length;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const errors = [];
  let exported = 0;

  _setExportProgress(0, total, '', 'running');

  sheetNames.forEach((sheetName, i) => {
    _setExportProgress(i, total, sheetName, 'running');
    const sheet = ss.getSheetByName(sheetName);
    if (sheet) {
      try {
        const fileName = _assemblePdfFilename(sheet, blocksConfigJson);
        exportSheetToPdf(sheet, fileName, folder);
        exported++;
      } catch(e) {
        errors.push(sheetName);
        Logger.log(`Erro ao exportar "${sheetName}": ${e.message}`);
      }
    }
  });

  _setExportProgress(total, total, '', 'done');
  return { success: true, exported, folder: folder.getName(), errors };
}

function _extractDriveFolderId(input) {
  if (!input || typeof input !== 'string') return null;
  // ?id= ou &id= (ex: https://drive.google.com/open?id=XXX)
  const idParam = input.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idParam) return idParam[1];
  // /folders/ID
  const folderPath = input.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (folderPath) return folderPath[1];
  // ID puro (só alfanum + - _)
  if (/^[a-zA-Z0-9_-]{10,}$/.test(input.trim())) return input.trim();
  return null;
}

function getFolderFromInput(folderInput, folderName) {
  try {
    if (folderInput) {
      const extractedId = _extractDriveFolderId(folderInput);
      if (extractedId) {
        try {
          const f = DriveApp.getFolderById(extractedId);
          if (f) return f;
        } catch(e) { /* ID inválido */ }
      }
      // V3.5: LINK que não abriu é erro — antes caía na busca por nome e criava na raiz
      // do Drive uma pasta chamada com o próprio link. Texto sem / ? = continua valendo
      // como nome de pasta (um nome como "PDFs_PYI_2026" também casa o formato de ID).
      if (/[\/?=]/.test(folderInput)) return null;
    }

    const nameToSearch = folderInput || folderName;
    if (nameToSearch) {
      const folders = DriveApp.getFoldersByName(nameToSearch);
      if (folders.hasNext()) return folders.next();
      return DriveApp.createFolder(nameToSearch);
    }

    const defaultName = `${SpreadsheetApp.getActiveSpreadsheet().getName()} - PDFs`;
    const folders = DriveApp.getFoldersByName(defaultName);
    return folders.hasNext() ? folders.next() : DriveApp.createFolder(defaultName);

  } catch (error) {
    Logger.log(`Erro ao acessar pasta: ${error.message}`);
    return null;
  }
}

function exportSheetToPdf(sheet, pdfName, folder) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
    `gid=${sheet.getSheetId()}&format=pdf&size=A4&portrait=true&fitw=true&` +
    `sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false` +
    // V3.7: margem estreita (antes a padrão, 0,75") — mais largura útil para as colunas
    ['top', 'bottom', 'left', 'right'].map(m => `&${m}_margin=${BOM_CONFIG.PDF.MARGIN_IN}`).join('');
  // V3.5: só 429 e 5xx são temporários e merecem nova tentativa; 4xx falha na hora.
  // Esgotadas as tentativas, LANÇA — antes o último 429 saía do laço calado e a aba
  // entrava como exportada sem arquivo no Drive.
  const MAX_ATTEMPTS = 5;
  let lastError = null;
  for (let attempt = 0, delay = 1000; attempt < MAX_ATTEMPTS; attempt++) {
    let code;
    let response;
    try {
      response = UrlFetchApp.fetch(url, {
        headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
        muteHttpExceptions: true
      });
      code = response.getResponseCode();
    } catch (error) {
      lastError = error;   // falha de rede: temporária
    }

    if (code === 200) {
      const existing = folder.getFilesByName(`${pdfName}.pdf`);
      while (existing.hasNext()) existing.next().setTrashed(true);
      folder.createFile(response.getBlob().setName(`${pdfName}.pdf`));
      return;
    }
    if (code !== undefined) {
      lastError = new Error(`Código HTTP ${code}`);
      if (code !== 429 && code < 500) throw lastError;
    }
    if (attempt < MAX_ATTEMPTS - 1) {
      Utilities.sleep(delay + Math.floor(Math.random() * 500));
      delay *= 2;
    }
  }
  throw lastError || new Error('Exportação falhou');
}

// ============================================================================
// (V2.8) Backend para Painel BOM
// ============================================================================

/**
 * Retorna dados iniciais para a BomSidebar
 * V3.0: Usa aba ativa como fonte e PropertiesService para config
 */
/**
 * Remove properties BOM_META_* sem aba correspondente (relatório apagado/renomeado).
 * Garbage collection barato (só chaves + nomes de abas, sem ler células), ao abrir o painel.
 */
function _syncReportMeta() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const existing = new Set(ss.getSheets().map(s => s.getName()));
    const docProps = PropertiesService.getDocumentProperties();
    docProps.getKeys().forEach(k => {
      if (k.indexOf('BOM_META_') === 0 && !existing.has(k.substring(9))) {
        docProps.deleteProperty(k);
      }
    });
  } catch (e) { /* não crítico */ }
}

function getBomHtmlInitData() {
  _syncReportMeta();  // sincroniza o registro de relatórios (prune + adoção de legados)
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const savedConfig = ConfigService.getAll();
  const activeSheet = ss.getActiveSheet();

  const allSheets = ss.getSheets().map(s => s.getName());

  // Pega colunas da aba ativa como referência inicial
  const targetSheet = savedConfig[BOM_CONFIG.KEYS.SOURCE_SHEET]
    ? ss.getSheetByName(savedConfig[BOM_CONFIG.KEYS.SOURCE_SHEET])
    : activeSheet;
  const allColumns = _getColumnsFromSheet(targetSheet);

  const savedState = getUserSidebarState();

  return {
    allSheets: allSheets,
    allColumns: allColumns,
    currentConfig: savedConfig,
    savedState: savedState,
    activeSheetName: activeSheet ? activeSheet.getName() : '',
    kojoSegments: BOM_KOJO_SEGMENTS,  // V3.7: tabelas do código KOJO (cópia fixa)
    sharedKojo: getSharedKojoSegments() // escolha compartilhada com o Request
  };
}

/**
 * Retorna valores únicos de uma coluna
 * V3.0: Aceita sheetName como parâmetro direto
 */
function getUniqueValuesForColumn(colName, sheetName, split) {
  if (!colName) return [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
  if (!sourceSheet) return [];
  const colIndex = Utils.getColumnIndex(colName);
  if (colIndex === -1) return [];
  return getUniqueColumnValues(sourceSheet, colIndex, !!split);
}

/**
 * Gera combinações para pré-visualização
 * V3.0: Aceita sheetName como parâmetro direto
 */
function getCombinationsForPreview(selectedGroups, groupConfigs, sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = sheetName ? ss.getSheetByName(sheetName) : ss.getActiveSheet();
  if (!sourceSheet) return [];

  const activeGroupConfigs = groupConfigs.filter(Boolean);
  if (activeGroupConfigs.length === 0) return [];

  const groupIndices = activeGroupConfigs.map(Utils.getColumnIndex);

  const panelSelections = {};
  for (const level in selectedGroups) {
    panelSelections[level] = new Set(selectedGroups[level]);
  }

  const activeSelectionLevels = Object.keys(panelSelections).filter(level => panelSelections[level].size > 0);
  if (activeSelectionLevels.length === 0) return [];

  // ✅ FIX: guard contra aba vazia
  const lastRow = sourceSheet.getLastRow();
  if (lastRow < 2) return [];
  const allData = sourceSheet.getRange(2, 1, lastRow - 1, sourceSheet.getLastColumn()).getValues();
  const existingCombinations = new Set();

  allData.forEach(row => {
    // V3.5: trim igual ao processBomCore — sem isso, célula com espaço sobrando
    // gerava combinação que o processamento não achava e o relatório sumia calado
    const combinationParts = groupIndices.map(index => String(row[index - 1] ?? '').trim());
    if (combinationParts.every(part => part !== '')) {
      existingCombinations.add(combinationParts.join(BOM_CONFIG.DELIMITER));
    }
  });

  const finalCombinations = [...existingCombinations].filter(combo => {
    const parts = combo.split(BOM_CONFIG.DELIMITER);
    return parts.every((part, i) => {
      const levelId = `NÍVEL ${i + 1}`;
      if (!panelSelections[levelId]) return false;
      return Array.from(panelSelections[levelId]).some(selected => String(selected).trim() === String(part).trim());
    });
  });

  return finalCombinations.sort((a, b) => {
    const aParts = a.split(BOM_CONFIG.DELIMITER);
    const bParts = b.split(BOM_CONFIG.DELIMITER);
    for (let i = 0; i < Math.min(aParts.length, bParts.length); i++) {
      const aIsNum = SharedUtils_isValidNumber(aParts[i]);
      const bIsNum = SharedUtils_isValidNumber(bParts[i]);
      if (aIsNum && bIsNum) {
        const aNum = SharedUtils_toNumber(aParts[i]);
        const bNum = SharedUtils_toNumber(bParts[i]);
        if (aNum !== bNum) return aNum - bNum;
      } else {
        const comparison = aParts[i].localeCompare(bParts[i], undefined, { numeric: true });
        if (comparison !== 0) return comparison;
      }
    }
    return aParts.length - bParts.length;
  });
}

// (V2.12) Salvar e Carregar Estado
const STATE_PROPERTY_KEY = 'BOM_SIDEBAR_STATE_V2_12';

function saveUserSidebarState(stateJson) {
  try {
    PropertiesService.getUserProperties().setProperty(STATE_PROPERTY_KEY, stateJson);
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getUserSidebarState() {
  try {
    const state = PropertiesService.getUserProperties().getProperty(STATE_PROPERTY_KEY);
    return state ? JSON.parse(state) : null;
  } catch (e) {
    return null;
  }
}

// ============================================================================
// TRIGGERS E UI - BOM
// ============================================================================

/**
 * Abre o painel modal do Gerador de BOM
 * Dialog maior (1100x750) com interface completa de geração de relatórios
 *
 * @public
 * @menuitem '🔧 Relatórios Dinâmicos' > '📊 Gerador de BOM (Painel)'
 * @returns {void}
 */
function openBomSidebar() {
  // V3.7: template (não HtmlOutput direto) para o include() do componente KojoSegments
  const html = HtmlService.createTemplateFromFile('BomSidebar').evaluate()
    .setTitle('Painel Gerador de BOM')
    .setWidth(1100)
    .setHeight(750);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Painel Gerador de BOM');
}

/**
 * Detecta se uma aba é um relatório BOM gerado por esta ferramenta.
 * Usa a assinatura determinística do cabeçalho escrito por createAndFormatReport
 * (A1 = "PROJECT:", A3 = "BOM KOJO:..."), em vez de "tudo que não é a fonte".
 * Protege a aba de dados e quaisquer abas auxiliares.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {boolean}
 */
function _isGeneratedReportSheet(sheet) {
  try {
    if (!sheet || sheet.getLastRow() < 3) return false;
    const colA = sheet.getRange(1, 1, 3, 1).getValues();
    const a1 = String(colA[0][0] || '').trim();
    const a3 = String(colA[2][0] || '').trim();
    return a1 === 'PROJECT:' && a3.indexOf('BOM KOJO') === 0;
  } catch (e) {
    return false;
  }
}

/**
 * V3.3: Retorna os nomes das abas de relatório, em ordem alfabética (natural sort).
 * Estratégia robusta: TODAS as abas exceto a fonte de dados — não usa assinatura de
 * cabeçalho (que variava entre versões e escondia relatórios legados).
 * Rápido: só nomes de abas, sem leitura de células.
 * @param {string} [sourceSheetName] Aba fonte a excluir (vinda do painel). Fallback: config salva.
 */
function getReportSheetNames(sourceSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = sourceSheetName || ConfigService.getAll()[BOM_CONFIG.KEYS.SOURCE_SHEET] || '';
  return ss.getSheets()
    .map(s => s.getName())
    .filter(name => name !== source)
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
}

/**
 * V3.5: campos de uma aba para o nome do PDF — FONTE ÚNICA da prévia (sidebar) e da
 * exportação (_assemblePdfFilename). Antes cada lado montava os seus e divergiam.
 *
 * - isReport: tem BOM_META_ ou a assinatura de cabeçalho (mesma do clearOldReports).
 * - Aba que não é relatório: campos vazios — a célula B3 dela não é KOJO nenhum.
 * - L1/L2/L3 só vêm do BOM_META_. A dedução antiga (KOJO quebrado nos pontos) dava
 *   lixo com prefixo ("PY1" como L1); sem meta, o bloco de nível fica vazio e é pulado.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {GoogleAppsScript.Properties.Properties} docProps
 * @returns {{project, bom, kojo, engineer, version, l1, l2, l3, isReport}}
 */
function _reportFields(sheet, docProps) {
  const empty = { project: '', bom: '', kojo: '', engineer: '', version: '', l1: '', l2: '', l3: '', isReport: false };
  const metaJson = docProps.getProperty('BOM_META_' + sheet.getName());
  let meta = {};
  try { meta = metaJson ? JSON.parse(metaJson) : {}; } catch (e) { /* meta corrompida = sem meta */ }

  const block = sheet.getRange(1, 1, 6, 2).getValues();
  const a1 = String(block[0][0] || '').trim();
  const a3 = String(block[2][0] || '').trim();
  const isReport = !!metaJson || (a1 === 'PROJECT:' && a3.indexOf('BOM KOJO') === 0);
  if (!isReport) return empty;

  const b = i => String(block[i][1] || '').trim();
  return {
    project: b(0), bom: b(1), kojo: b(2), engineer: b(3), version: b(4),
    l1: meta.l1 || '', l2: meta.l2 || '', l3: meta.l3 || '',
    isReport: true,
  };
}

/**
 * Retorna dados de header de cada aba de relatório para montar preview de nome PDF.
 * @public
 * @returns {Array<{name, project, bom, kojo, engineer, version, l1, l2, l3, isReport}>}
 */
function getReportSheetDataForHtml(sourceSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const docProps = PropertiesService.getDocumentProperties();
  return getReportSheetNames(sourceSheetName).map(name => {
    const sheet = ss.getSheetByName(name);
    try {
      return { name, ..._reportFields(sheet, docProps) };
    } catch (e) {
      return { name, project: '', bom: '', kojo: '', engineer: '', version: '', l1: '', l2: '', l3: '', isReport: false };
    }
  });
}

// Cache removido (V3.2): getUniqueColumnValues lê sempre fresco; não há mais
// cache a limpar. O botão "🔄 Atualizar" na sidebar relê os dados sob demanda.
