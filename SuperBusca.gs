/**
 * SUPER BUSCA - FERRAMENTAS PLB SHEETS
 * Versão: 2.1 - busca com "palavra exata" e -excluir; busca conservada após inserir;
 *               trocar coluna recarrega; pedaço do cache 45k (limite é em bytes)
 * Versão: 2.0 - sort, cache, persistência de estado, config dinâmica
 */

const SUPER_BUSCA_CONFIG = {
  // Defaults fixos neste projeto (nao ha AppConfig aqui). O usuario escolhe a fonte na
  // propria sidebar; estes sao so o ponto de partida.
  SOURCE_SHEET: '5.COST.LIST',
  DEFAULT_COL_INDEX: 6,
  MENU_TITLE: '🔍 Super Busca',
  CACHE_TTL: 3600,    // 1h — só backstop; o frescor real vem do lastRow na chave do cache
  USER_STATE_KEY: 'SB_USER_STATE_V1'
};

// Presets de fonte (dropdown "Fonte:" na sidebar). Evita manter versoes separadas do tool.
const SUPER_BUSCA_SOURCES = [
  { key: 'RAW',      label: 'RAW — 5.COST.LIST (materiais)',      sheet: '5.COST.LIST',         col: 6 }, // MATERIAL NAME
  { key: 'SUB_BASE', label: 'SUB BASE — DATA BASE (itens)',        sheet: 'DATA BASE SUBMITTAL', col: 6 }  // ITEM
];

/**
 * Cache por aba+coluna. IMPORTANTE: o CacheService tem limite de ~100KB POR CHAVE, e a
 * lista da 5.COST.LIST (milhares de itens) passa disso — por isso a versao antiga falhava
 * calada e relia a planilha TODA vez (a "lentidao"). Aqui gravamos em PEDACOS de 90KB +
 * uma chave _meta com a contagem, e remontamos na leitura.
 */
const SBCache = {
  _c: CacheService.getScriptCache(),
  _CHUNK: 45000,   // caracteres — o limite e 100 KB em BYTES; acento e ½ ocupam 2+ bytes
  get: function(key) {
    try {
      var meta = this._c.get(key + '_meta');
      if (!meta) return null;
      var n = parseInt(meta, 10);
      if (!n) return null;
      var keys = [];
      for (var i = 0; i < n; i++) keys.push(key + '_' + i);
      var parts = this._c.getAll(keys);
      var s = '';
      for (var j = 0; j < n; j++) {
        var p = parts[key + '_' + j];
        if (p == null) return null; // pedaco expirou -> cache invalido, relê
        s += p;
      }
      return JSON.parse(s);
    } catch (e) { return null; }
  },
  put: function(key, value) {
    try {
      var s = JSON.stringify(value);
      var n = Math.ceil(s.length / this._CHUNK) || 1;
      var obj = {};
      for (var i = 0; i < n; i++) obj[key + '_' + i] = s.substr(i * this._CHUNK, this._CHUNK);
      obj[key + '_meta'] = String(n);
      this._c.putAll(obj, SUPER_BUSCA_CONFIG.CACHE_TTL);
    } catch (e) {}
  }
};

// ============================================================================
// FUNÇÕES PRINCIPAIS (PÚBLICAS)
// ============================================================================

/**
 * Abre a sidebar do Super Busca
 * @public
 */
function abrirSuperBuscaSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('SuperBuscaSidebar.html')
    .setTitle('Busca de Materiais')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Retorna todos os dados de inicialização do sidebar em uma única chamada:
 * - defaults de config (AppConfig)
 * - lista de abas
 * - último estado salvo pelo usuário (aba + coluna)
 *
 * @public
 * @returns {{ defaultSheet: string, defaultCol: number, sheets: string[], userState: Object|null }}
 */
function getSuperBuscaInitData() {
  const defaultSheet = SUPER_BUSCA_CONFIG.SOURCE_SHEET;
  const defaultCol   = Number(SUPER_BUSCA_CONFIG.DEFAULT_COL_INDEX);
  const sheets       = SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => s.getName());

  let userState = null;
  try {
    const saved = PropertiesService.getUserProperties().getProperty(SUPER_BUSCA_CONFIG.USER_STATE_KEY);
    if (saved) userState = JSON.parse(saved);
  } catch(e) {}

  return { defaultSheet, defaultCol, sheets, userState, sources: SUPER_BUSCA_SOURCES };
}

/**
 * Persiste a última aba + coluna escolhida pelo usuário
 * Chamada automaticamente ao mudar aba ou coluna no sidebar
 *
 * @public
 * @param {string} sheetName
 * @param {number} colIndex
 */
function saveSuperBuscaState(sheetName, colIndex) {
  try {
    PropertiesService.getUserProperties().setProperty(
      SUPER_BUSCA_CONFIG.USER_STATE_KEY,
      JSON.stringify({ sheetName, colIndex: Number(colIndex) })
    );
    return { success: true };
  } catch(e) {
    return { success: false };
  }
}

/**
 * Retorna lista de nomes de todas as abas da planilha
 * @public
 * @returns {string[]}
 */
function getSheetList() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => s.getName());
}

/**
 * Retorna lista de colunas com nome e índice para o dropdown
 *
 * @public
 * @param {string} [sheetName]
 * @returns {Array<{name: string, index: number}>}
 */
function getColumnHeaders(sheetName) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName || SUPER_BUSCA_CONFIG.SOURCE_SHEET);
  if (!sheet) return [];
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return [];
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  return headers.map((h, i) => {
    const colIndex   = i + 1;
    const text       = String(h).trim();
    const letter     = indexToLetter(colIndex);
    const displayName = text ? text : `Coluna ${letter}`;
    return { name: displayName, index: colIndex };
  });
}

/**
 * Busca valores únicos de uma coluna, ordenados alfabeticamente (numeric-aware).
 *
 * Cache com FRESCOR: a chave inclui getLastRow() — adicionar itens muda o lastRow,
 * a chave muda, o cache dá miss e relê (acha os novos NA HORA). Ler o lastRow é barato
 * (metadado), nao le a lista. TTL (SUPER_BUSCA_CONFIG.CACHE_TTL) e so backstop pra
 * edicoes no MEIO da lista que nao mudam o total de linhas. force=true pula o cache.
 *
 * @public
 * @param {string} [sheetName]
 * @param {number} [colIndex]
 * @param {boolean} [force] - true forca releitura (ignora cache)
 * @returns {string[]}
 */
function getDadosParaBusca(sheetName, colIndex, force) {
  try {
    const targetSheetName = sheetName || SUPER_BUSCA_CONFIG.SOURCE_SHEET;
    const targetCol       = SharedUtils_toPositiveInteger(colIndex, SUPER_BUSCA_CONFIG.DEFAULT_COL_INDEX);

    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(targetSheetName);
    if (!sheet) {
      console.error(`[SuperBusca] Aba "${targetSheetName}" nao encontrada`);
      return [];
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    // chave inclui lastRow -> novos itens (linhas a mais) invalidam o cache automaticamente
    const cacheKey = `sb_${targetSheetName}_${targetCol}_${lastRow}`;
    if (!force) {
      const cached = SBCache.get(cacheKey);
      if (cached) return cached;
    }

    const values    = sheet.getRange(2, targetCol, lastRow - 1, 1).getDisplayValues();
    const listaLimpa = [...new Set(values.flat().filter(item => item !== ''))];

    listaLimpa.sort((a, b) => String(a).localeCompare(String(b), undefined, { numeric: true }));

    SBCache.put(cacheKey, listaLimpa);
    return listaLimpa;

  } catch (error) {
    console.error(`[SuperBusca] Erro em getDadosParaBusca: ${error.message}`);
    return [];
  }
}

/**
 * Insere itens selecionados na célula ativa, verticalmente
 * Retorna resposta padronizada — sidebar DEVE verificar result.success
 *
 * @public
 * @param {string[]} itens
 * @returns {{ success: boolean, data?: { inserted: number }, error?: string }}
 */
function inserirItensSelecionados(itens) {
  try {
    if (!itens || itens.length === 0) {
      return SharedUtils_errorResponse('Nenhum item selecionado');
    }
    const ss         = SpreadsheetApp.getActiveSpreadsheet();
    const sheet      = ss.getActiveSheet();
    const activeCell = sheet.getActiveCell();
    const row        = activeCell.getRow();
    const col        = activeCell.getColumn();

    sheet.getRange(row, col, itens.length, 1).setValues(itens.map(item => [item]));
    sheet.getRange(row + itens.length, col).activate();

    return SharedUtils_successResponse({ inserted: itens.length });
  } catch (error) {
    console.error(`[SuperBusca] Erro em inserirItensSelecionados: ${error.message}`);
    return SharedUtils_errorResponse(error);
  }
}

/**
 * Auxiliar: Converte índice numérico em letra de coluna (1→A, 27→AA)
 */
function indexToLetter(column) {
  return SharedUtils_numberToColumnLetter(column);
}
