/**
 * @fileoverview Montar Submittal — monta o pacote de submittal para o cliente
 * @version 1.0.0
 *
 * Fluxo:
 *   1. Filtra linhas com STATUS (col I) = "NOT COMMITTED" do número escolhido (col B)
 *   2. Cria pasta "SUBMITTAL <num> - MM/DD/YYYY" dentro da pasta pai configurada
 *   3. Gera a capa a partir do template Google Doc (placeholders {{...}})
 *   4. Mescla capa + PDFs dos links (col L) em um único PDF via pdf-lib
 *   5. Arquivos não-PDF/protegidos são copiados soltos para a pasta
 *   6. Escreve o link do PDF final na col M (LINK SUBMITTAL) de cada linha
 *
 * Links da col L: suporta smart chip de arquivo (Sheets API v4 avançada),
 * hyperlink normal (RichTextValue) e URL em texto puro.
 *
 * Requer no appsscript.json: enabledAdvancedServices → Sheets v4.
 */

// ============================================================================
// CONSTANTES
// ============================================================================

const SUBMITTAL_CFG = {
  SETTINGS_KEY: 'SUBMITTAL_SETTINGS_V1',
  PROGRESS_KEY: 'SUBMITTAL_PROGRESS_V1',
  STATUS_FILTER: 'NOT COMMITTED',

  // ⚠️ ID FIXO do template da capa (Google Doc com placeholders):
  // {{PROJECT_NAME}} {{PROJECT_ADDRESS}} {{TO}} {{TITLE}} {{DATE}} {{PAGES}}
  TEMPLATE_DOC_ID: '1NUhDb-rHw-cdCrrIKo1rFuWVv7k_flB3Fa8bMDFIkKo',

  // Mesma versao em dois CDNs: se o primeiro cair, a montagem usa o segundo.
  PDF_LIB_URLS: [
    'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js',
    'https://unpkg.com/pdf-lib@1.17.1/dist/pdf-lib.min.js'
  ],

  // Aba-catalogo: itens ja classificados (discipline/folder/room/location/pdf) que
  // alimentam o autofill ao digitar o ITEM numa aba de obra.
  CATALOG_SHEET_NAME: 'DATA BASE SUBMITTAL',

  // Disciplina usada no registro quando a aba nao tem coluna DISCIPLINE (FIXTURES/ TYPE).
  DEFAULT_DISCIPLINE: 'PLUMBING',

  // Raiz FIXA do repositorio geral de cut-sheets (02-PRECON, Shared Drive "AMBAR US NEW",
  // montado localmente como H:\). O script usa o ID, nunca o caminho H:\. Todas as obras
  // organizam aqui dentro: <RAIZ>/DISCIPLINE/FOLDER/ROOM/<ITEM>.pdf — sem subpasta por obra.
  PRECON_ROOT_FOLDER_ID: '1YqVuKzEDJTAl503zYCoaHXW7-vovs7ja',

  // Repositorio FIXO das imagens dos produtos (<UPC>.jpg/png), igual para todas as planilhas:
  // AMBAR SUBMITTALS/PLUMBING/IMAGENS (mesma arvore da raiz acima). Conferido 21/10/2026.
  IMAGES_FOLDER_ID: '1_TIktraDKbk4SHDeheTyJuZyPlcwQ1BA'

  // Colunas resolvidas por nome de cabecalho em runtime (_sub_getColumnMap), nao mais
  // por posicao fixa — layout novo tem 16 colunas e a ordem pode mudar sem quebrar o script.
};

// ============================================================================
// CONFIG (factory compartilhado — DocumentProperties)
// ============================================================================

const SubmittalConfigService = {
  _svc: null,
  _store: function() {
    if (!this._svc) {
      this._svc = SharedConfig_createDocConfigService(
        SUBMITTAL_CFG.SETTINGS_KEY,
        SubmittalConfigService._defaults
      );
    }
    return this._svc;
  },
  _defaults: function() {
    return {
      sourceSheet: '',
      parentFolderId: '',
      projectName: '',
      projectAddress: '',
      toName: '',
      submittalTitle: ''
    };
  },
  get: function() { return this._store().getAll(); },
  save: function(config) { return this._store().saveAll(config); }
};

function saveSubmittalConfig(config) {
  // Pasta pai: aceita /folders/ID, open?id= (Drive para Desktop) ou o ID — grava so o ID.
  // Antes so /folders/ era reconhecido e o resto era gravado cru ("pasta pai inacessivel").
  if (config && config.parentFolderId) {
    config.parentFolderId = _sub_extractFolderId(config.parentFolderId) || String(config.parentFolderId).trim();
  }
  return SubmittalConfigService.save(config);
}

// ============================================================================
// LEITURA — números, itens e links
// ============================================================================

function getSubmittalInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = SubmittalConfigService.get();
  const allSheets = ss.getSheets().map(function(s) { return s.getName(); });
  return { allSheets: allSheets, config: config, templateOk: SUBMITTAL_CFG.TEMPLATE_DOC_ID.indexOf('COLE_AQUI') < 0 };
}

/** Números de submittal (col B) com itens NOT COMMITTED, com contagem */
function getSubmittalNumbers(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const colMap = _sub_getColumnMap(sheet);
  const first = _sub_dataStartRow(colMap);
  if (lastRow < first) return [];
  _sub_requireColumns(colMap, ['#SUBMITTAL AMBAR', 'STATUS']);

  const lastNeededCol = Math.max(colMap['#SUBMITTAL AMBAR'], colMap['STATUS']);
  const data = sheet.getRange(first, 1, lastRow - first + 1, lastNeededCol).getValues();
  const counts = {};
  data.forEach(function(row) {
    const status = String(row[colMap['STATUS'] - 1] || '').trim().toUpperCase();
    if (status !== SUBMITTAL_CFG.STATUS_FILTER) return;
    const num = String(row[colMap['#SUBMITTAL AMBAR'] - 1] || '').trim();
    if (!num) return;
    counts[num] = (counts[num] || 0) + 1;
  });

  return Object.keys(counts)
    .sort(function(a, b) { return a.localeCompare(b, undefined, { numeric: true }); })
    .map(function(num) { return { num: num, count: counts[num] }; });
}

// _sub_extractDriveId mora em SubmittalLinks.gs (funcao pura, com teste).

/**
 * Lê os links da coluna L em lote, cobrindo os 3 formatos:
 *   1. smart chip de arquivo → Sheets API v4 (chipRuns.richLinkProperties.uri)
 *   2. hyperlink normal      → campo hyperlink / textFormatRuns.link
 *   3. URL em texto puro     → formattedValue
 * Retorna mapa { numeroDaLinha: { url, label } }
 */
function _sub_getLinksMap(sheetName, startRow, endRow, linkCol) {
  const ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const colLetter = SharedUtils_numberToColumnLetter(linkCol);
  const range = _sub_quoteSheetName(sheetName) + '!' + colLetter + startRow + ':' + colLetter + endRow;

  const resp = Sheets.Spreadsheets.get(ssId, {
    ranges: [range],
    fields: 'sheets(data(rowData(values(hyperlink,formattedValue,chipRuns,textFormatRuns))))'
  });

  const map = {};
  try {
    const rows = resp.sheets[0].data[0].rowData || [];
    rows.forEach(function(rd, i) {
      const rowNum = startRow + i;
      const cell = (rd && rd.values && rd.values[0]) ? rd.values[0] : null;
      if (!cell) return;

      const label = String(cell.formattedValue || '').trim();

      // 1) smart chip de arquivo
      if (cell.chipRuns && cell.chipRuns.length > 0) {
        for (let c = 0; c < cell.chipRuns.length; c++) {
          const chip = cell.chipRuns[c].chip;
          if (chip && chip.richLinkProperties && chip.richLinkProperties.uri) {
            map[rowNum] = { url: chip.richLinkProperties.uri, label: label || 'arquivo' };
            return;
          }
        }
      }

      // 2) hyperlink da célula inteira
      if (cell.hyperlink) {
        map[rowNum] = { url: cell.hyperlink, label: label || cell.hyperlink };
        return;
      }

      // 2b) hyperlink em trecho do texto (textFormatRuns)
      if (cell.textFormatRuns && cell.textFormatRuns.length > 0) {
        for (let r = 0; r < cell.textFormatRuns.length; r++) {
          const fmt = cell.textFormatRuns[r].format;
          if (fmt && fmt.link && fmt.link.uri) {
            map[rowNum] = { url: fmt.link.uri, label: label || fmt.link.uri };
            return;
          }
        }
      }

      // 3) texto puro que é URL
      if (/^https?:\/\//i.test(label)) {
        map[rowNum] = { url: label, label: label };
      }
    });
  } catch (e) {
    console.error('[Submittal] Erro ao ler links: ' + e.message);
  }
  return map;
}

/**
 * Itens NOT COMMITTED do número escolhido, com o link resolvido de cada linha.
 * Chamado pela sidebar para montar a lista.
 */
function getSubmittalItems(num, sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return { success: false, message: 'Aba "' + sheetName + '" não encontrada.' };
  const lastRow = sheet.getLastRow();
  const colMap = _sub_getColumnMap(sheet);
  const first = _sub_dataStartRow(colMap);
  if (lastRow < first) return { success: false, message: 'Aba sem dados.' };
  _sub_requireColumns(colMap, ['#SUBMITTAL AMBAR', 'SUBMITTAL DATE', 'DISCIPLINE', 'ITEM', 'STATUS', 'PDF']);

  const lastDataCol = Math.max(colMap['PDF'], colMap['ITEM'], colMap['STATUS'], colMap['#SUBMITTAL AMBAR'],
    colMap['SUBMITTAL DATE'], colMap['DISCIPLINE']);
  const data = sheet.getRange(first, 1, lastRow - first + 1, lastDataCol).getValues();
  const linksMap = _sub_getLinksMap(sheetName, first, lastRow, colMap['PDF']);

  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const items = [];
  const pending = []; // itens sem link lido na obra -> procurar na DATA BASE pelo ITEM
  data.forEach(function(row, i) {
    const rowNum = i + first;
    const status = String(row[colMap['STATUS'] - 1] || '').trim().toUpperCase();
    const rowSubNum = String(row[colMap['#SUBMITTAL AMBAR'] - 1] || '').trim();
    if (status !== SUBMITTAL_CFG.STATUS_FILTER || rowSubNum !== String(num).trim()) return;

    let dateVal = row[colMap['SUBMITTAL DATE'] - 1];
    if (dateVal instanceof Date) dateVal = Utilities.formatDate(dateVal, tz, 'MM/dd/yyyy');

    items.push({
      row: rowNum,
      item: String(row[colMap['ITEM'] - 1] || '').trim(),
      discipline: String(row[colMap['DISCIPLINE'] - 1] || '').trim(),
      date: String(dateVal || '').trim(),
      link: linksMap[rowNum] || null
    });
    if (!linksMap[rowNum]) pending.push(items[items.length - 1]);
  });

  if (pending.length) _sub_fillLinksFromCatalog(pending, sheetName);
  return { success: true, items: items };
}

/**
 * Na obra, a coluna PDF e uma FORMULA (XLOOKUP) que espelha o chip da DATA BASE — e a
 * Sheets API pode nao devolver o chip de um valor calculado. Para nao listar como
 * "sem link" um item que TEM arquivo, busca o link na propria DATA BASE pelo ITEM.
 * Uma leitura do catalogo + uma chamada da API para a coluna PDF inteira.
 */
function _sub_fillLinksFromCatalog(items, sourceSheetName) {
  if (sourceSheetName === SUBMITTAL_CFG.CATALOG_SHEET_NAME) return; // a fonte ja e a base
  try {
    const built = _sub_catalog_readIndex();
    const catSheet = _sub_catalog_getSheet();
    const lastRow = catSheet.getLastRow();
    if (lastRow < 2) return;
    const catLinks = _sub_getLinksMap(catSheet.getName(), 2, lastRow, built.colMap['PDF']);
    items.forEach(function(it) {
      const entry = built.index[_sub_normalizeItemKey(it.item)];
      const ref = entry && catLinks[entry.row];
      if (ref && ref.url) it.link = { url: ref.url, label: ref.label, fromCatalog: true };
    });
  } catch (e) {
    console.error('[Submittal] Fallback pela DATA BASE falhou: ' + e.message);
  }
}

/**
 * Item sem link na montagem: grava o link na coluna PDF E roda o mesmo registro do gatilho.
 * Edicao feita por script NAO dispara o onEdit — antes o link ficava so na celula da obra
 * (apagando a formula), sem entrar na DATA BASE nem ser organizado no Drive.
 * @returns {{success: boolean, status?: string, message: string}}
 */
function saveSubmittalItemLink(rowNum, url, label, sheetName) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) return { success: false, message: 'Aba não encontrada.' };
    const colMap = _sub_getColumnMap(sheet);
    _sub_requireColumns(colMap, ['PDF', 'ITEM']);
    const cleanUrl = String(url || '').trim();
    if (!/^https?:\/\//i.test(cleanUrl)) {
      return { success: false, message: 'URL inválida (deve começar com http/https).' };
    }
    const text = String(label || '').trim() || cleanUrl;
    const rt = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(cleanUrl).build();
    sheet.getRange(rowNum, colMap['PDF']).setRichTextValue(rt);
    SpreadsheetApp.flush();

    const r = _sub_trg_safeRun(sheet, colMap, rowNum, function() {
      return _sub_trg_runRegisterNewItem(sheet, colMap, rowNum, cleanUrl);
    });
    // 'blocked'/'error': o link fica na celula com a nota do motivo; corrigido o motivo,
    // o gatilho (ou "Processar linhas selecionadas") registra.
    return { success: r.status === 'ok' || r.status === 'exists', status: r.status, message: r.message };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ============================================================================
// PROGRESSO (sidebar faz polling — cobre execuções longas e async)
// ============================================================================

// Identifica a montagem em curso: o andamento fica 15 min no cache e, sem isso, a sidebar
// podia ler o "done" da montagem ANTERIOR antes de o servidor gravar o primeiro passo.
var _SUB_RUN_ID = '';

function _sub_setProgress(obj) {
  obj.runId = _SUB_RUN_ID;
  CacheService.getUserCache().put(SUBMITTAL_CFG.PROGRESS_KEY, JSON.stringify(obj), 900);
}

function getSubmittalProgress() {
  const raw = CacheService.getUserCache().get(SUBMITTAL_CFG.PROGRESS_KEY);
  return raw ? JSON.parse(raw) : { status: 'idle' };
}

// ============================================================================
// MONTAGEM — pasta, coleta, capa, merge
// ============================================================================

/**
 * Polyfill de timers para o pdf-lib: o V8 do GAS não tem setTimeout/setInterval
 * (erro "setTimeout is not defined" ao rodar o merge). Execução síncrona via
 * Utilities.sleep é suficiente para o uso que o pdf-lib faz.
 */
function _sub_installTimerPolyfill() {
  if (typeof globalThis.setTimeout === 'undefined') {
    globalThis.setTimeout = function(fn, ms) {
      Utilities.sleep(Math.min(ms || 0, 100));
      if (typeof fn === 'function') fn();
      return 0;
    };
    globalThis.clearTimeout = function() {};
  }
  if (typeof globalThis.setInterval === 'undefined') {
    globalThis.setInterval = function() { return 0; };
    globalThis.clearInterval = function() {};
  }
}

/**
 * Baixa uma URL da web imitando um navegador.
 *
 * ATENCAO — limite conhecido: alguns sites de fabricante (ex: files.zurn.com) respondem
 * 403 ao Apps Script mesmo com estes headers. Testado: a mesma URL baixa normal (200) de
 * uma conexao comum, ate sem User-Agent customizado — ou seja, o bloqueio e por IP DE
 * DATACENTER (o UrlFetchApp sai dos IPs do Google e o CDN/WAF recusa). Header nenhum
 * resolve isso. Nesse caso o caminho e baixar manualmente e colar o arquivo do Drive.
 *
 * Os headers abaixo ainda valem: destravam sites que bloqueiam so por User-Agent.
 * 2a tentativa sem query string (params de tracking tipo ?_gl=... as vezes expiram).
 */
function _sub_fetchWeb(url) {
  let origin = '';
  try { origin = url.split('/').slice(0, 3).join('/') + '/'; } catch (e) {}
  const opts = {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36',
      'Accept': 'application/pdf,application/octet-stream,*/*',
      'Accept-Language': 'en-US,en;q=0.9',
      'Referer': origin
    }
  };
  let resp = UrlFetchApp.fetch(url, opts);
  if (resp.getResponseCode() === 200) return resp;

  const clean = url.split('?')[0];
  if (clean !== url) {
    const retry = UrlFetchApp.fetch(clean, opts);
    if (retry.getResponseCode() === 200) return retry;
    return retry;
  }
  return resp;
}

/**
 * Resolve um link em blob. kind: 'pdf' | 'other'. Lança erro se inacessível.
 *
 * PDF se decide pelos BYTES ("%PDF"), não só pelo tipo informado: arquivo subido pelo
 * Drive para Desktop ou servido por site de fabricante chega muitas vezes como
 * "application/octet-stream" mesmo sendo PDF — antes caía como "não é PDF".
 */
function _sub_resolveBlob(url) {
  const driveId = _sub_extractDriveId(url);
  if (driveId) {
    const file = _sub_org_openDriveFile(driveId); // resolve atalho; erro claro p/ pasta e sem acesso
    const mime = file.getMimeType();
    if (mime === MimeType.PDF) return { blob: file.getBlob(), kind: 'pdf', name: file.getName() };
    if (mime.indexOf('application/vnd.google-apps') === 0) {
      // Google Doc/Sheet/Slide → converte para PDF
      return { blob: file.getAs('application/pdf'), kind: 'pdf', name: file.getName() + '.pdf' };
    }
    const dblob = file.getBlob();
    if (_sub_isPdfBytes(dblob.getBytes())) {
      let dname = file.getName();
      if (!/\.pdf$/i.test(dname)) dname += '.pdf';
      return { blob: dblob.setContentType(MimeType.PDF), kind: 'pdf', name: dname };
    }
    return { blob: dblob, kind: 'other', name: file.getName() };
  }
  if (_sub_isDriveFolderUrl(url)) {
    throw new Error('o link é de uma PASTA do Drive, não de um arquivo. Copie o link do PDF.');
  }
  if (_sub_isDriveUrl(url)) {
    throw new Error('link do Drive sem ID de arquivo reconhecível: ' + url);
  }

  // Web: precisa ser download direto
  const resp = _sub_fetchWeb(url);
  const code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error('o site recusou o download (HTTP ' + code + '). Baixe o PDF manualmente e ' +
      'cole o arquivo do Drive na célula PDF.');
  }
  const blob = resp.getBlob();
  const ct = String(blob.getContentType() || '').toLowerCase();
  const isPdf = ct.indexOf('pdf') >= 0 || _sub_isPdfBytes(blob.getBytes());
  let name = blob.getName() || url.split('/').pop().split('?')[0] || 'arquivo';
  if (isPdf) {
    blob.setContentType(MimeType.PDF);
    if (!/\.pdf$/i.test(name)) name += '.pdf';
  }
  return { blob: blob, kind: isPdf ? 'pdf' : 'other', name: name };
}

/** Baixa a pdf-lib do primeiro CDN que responder com o script de verdade. */
function _sub_fetchPdfLib() {
  const errors = [];
  for (let i = 0; i < SUBMITTAL_CFG.PDF_LIB_URLS.length; i++) {
    const url = SUBMITTAL_CFG.PDF_LIB_URLS[i];
    try {
      const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      const code = resp.getResponseCode();
      const text = code === 200 ? resp.getContentText() : '';
      if (text.indexOf('PDFDocument') >= 0) return text; // pagina de erro do CDN nao serve
      errors.push(url.split('/')[2] + ' HTTP ' + code);
    } catch (e) {
      errors.push(url.split('/')[2] + ' ' + e.message);
    }
  }
  throw new Error('não foi possível baixar a biblioteca de PDF (' + errors.join('; ') + '). Tente de novo em alguns minutos.');
}

/** Gera o PDF da capa a partir do template Doc, com placeholders substituídos */
function _sub_makeCoverPdf(fields, totalPages) {
  const tplId = SUBMITTAL_CFG.TEMPLATE_DOC_ID;
  if (tplId.indexOf('COLE_AQUI') === 0) {
    throw new Error('TEMPLATE_DOC_ID não configurado no Submittal.gs (constante SUBMITTAL_CFG.TEMPLATE_DOC_ID).');
  }
  const copy = DriveApp.getFileById(tplId).makeCopy('tmp-submittal-cover');
  try {
    const doc = DocumentApp.openById(copy.getId());
    const body = doc.getBody();
    const map = {
      'PROJECT_NAME': fields.projectName || '',
      'PROJECT_ADDRESS': fields.projectAddress || '',
      'TO': fields.toName || '',
      'TITLE': fields.title || '',
      'DATE': fields.date || '',
      'PAGES': String(totalPages)
    };
    Object.keys(map).forEach(function(key) {
      body.replaceText('\\{\\{' + key + '\\}\\}', map[key]);
    });
    doc.saveAndClose();
    return copy.getAs('application/pdf');
  } finally {
    copy.setTrashed(true);
  }
}

/**
 * Monta o submittal. ASYNC (pdf-lib é promise-based) — a sidebar NÃO usa o
 * retorno: acompanha via getSubmittalProgress() (status 'done' traz o report).
 *
 * @param {string} num - Número do submittal (col B)
 * @param {Object} coverFields - { title, date } (projectName/address/to vêm da config)
 * @param {string} sheetName - Aba fonte
 */
async function montarSubmittal(num, coverFields, sheetName, runId) {
  _SUB_RUN_ID = String(runId || '');
  try {
    _sub_setProgress({ status: 'running', step: 'Lendo itens...', done: 0, total: 0 });

    const config = SubmittalConfigService.get();
    if (!config.parentFolderId) throw new Error('Pasta pai não configurada. Preencha na seção Configuração.');

    const itemsResp = getSubmittalItems(num, sheetName);
    if (!itemsResp.success) throw new Error(itemsResp.message);
    const items = itemsResp.items;
    if (items.length === 0) throw new Error('Nenhum item "' + SUBMITTAL_CFG.STATUS_FILTER + '" para o submittal ' + num + '.');

    // Pasta: SUBMITTAL <num> - MM/DD/YYYY (data da montagem, padrão americano)
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const today = Utilities.formatDate(new Date(), tz, 'MM/dd/yyyy');
    const folderName = 'SUBMITTAL ' + num + ' - ' + today;

    let parent;
    try {
      const folderId = _sub_extractFolderId(config.parentFolderId) || String(config.parentFolderId).trim();
      parent = DriveApp.getFolderById(folderId);
    } catch (e) {
      throw new Error('Pasta pai inacessível. Confira o ID na Configuração.');
    }
    // Reusa pasta homônima se já existir (re-montagem no mesmo dia)
    const existing = parent.getFoldersByName(folderName);
    const folder = existing.hasNext() ? existing.next() : parent.createFolder(folderName);

    // ── Coleta dos arquivos ──
    const pdfEntries = [];   // { blob, name, rows: [rowNum] }
    const looseFiles = [];   // não-PDF ou erro de merge → copiados soltos
    const noLink = [];       // itens sem link
    const failed = [];       // link presente mas inacessível

    items.forEach(function(it, i) {
      _sub_setProgress({ status: 'running', step: 'Coletando: ' + it.item, done: i, total: items.length });
      if (!it.link) { noLink.push(it.item); return; }
      try {
        const r = _sub_resolveBlob(it.link.url);
        if (r.kind === 'pdf') {
          pdfEntries.push({ blob: r.blob, name: r.name, item: it.item, row: it.row });
        } else {
          folder.createFile(r.blob.setName(r.name));
          looseFiles.push(it.item + ' (' + r.name + ')');
        }
      } catch (e) {
        failed.push(it.item + ' — ' + e.message);
      }
    });

    if (pdfEntries.length === 0 && looseFiles.length === 0) {
      throw new Error('Nenhum arquivo pôde ser coletado. Sem link: ' + noLink.length + ' | Falhas: ' + failed.length);
    }

    // ── Merge com pdf-lib ──
    _sub_setProgress({ status: 'running', step: 'Carregando pdf-lib...', done: items.length, total: items.length });
    _sub_installTimerPolyfill(); // pdf-lib exige setTimeout (inexistente no GAS)
    eval(_sub_fetchPdfLib());

    // 1ª passada: carregar e contar páginas (necessário para {{PAGES}} na capa)
    const loadedDocs = [];
    let totalItemPages = 0;
    for (let i = 0; i < pdfEntries.length; i++) {
      _sub_setProgress({ status: 'running', step: 'Lendo PDF: ' + pdfEntries[i].item, done: i, total: pdfEntries.length });
      try {
        const src = await PDFLib.PDFDocument.load(
          new Uint8Array(pdfEntries[i].blob.getBytes()), { ignoreEncryption: true });
        loadedDocs.push({ doc: src, entry: pdfEntries[i] });
        totalItemPages += src.getPageCount();
      } catch (e) {
        // PDF corrompido/criptografado: vai solto para a pasta
        folder.createFile(pdfEntries[i].blob.setName(pdfEntries[i].name));
        looseFiles.push(pdfEntries[i].item + ' (não mesclável: ' + pdfEntries[i].name + ')');
      }
    }

    // 2ª passada: capa (agora com o total de páginas) + merge
    _sub_setProgress({ status: 'running', step: 'Gerando capa...', done: 0, total: loadedDocs.length + 1 });
    const coverBlob = _sub_makeCoverPdf({
      projectName: config.projectName,
      projectAddress: config.projectAddress,
      toName: config.toName,
      title: (coverFields && coverFields.title) || config.submittalTitle || '',
      date: (coverFields && coverFields.date) || today
    }, totalItemPages + 1); // +1 = a própria capa

    const merged = await PDFLib.PDFDocument.create();
    const coverDoc = await PDFLib.PDFDocument.load(new Uint8Array(coverBlob.getBytes()));
    let pages = await merged.copyPages(coverDoc, coverDoc.getPageIndices());
    pages.forEach(function(p) { merged.addPage(p); });

    for (let i = 0; i < loadedDocs.length; i++) {
      _sub_setProgress({ status: 'running', step: 'Mesclando: ' + loadedDocs[i].entry.item, done: i + 1, total: loadedDocs.length + 1 });
      pages = await merged.copyPages(loadedDocs[i].doc, loadedDocs[i].doc.getPageIndices());
      pages.forEach(function(p) { merged.addPage(p); });
    }

    const pdfName = folderName + '.pdf';
    const bytes = await merged.save();
    const mergedBlob = Utilities.newBlob([].slice.call(new Int8Array(bytes)), MimeType.PDF, pdfName);

    // Substitui PDF homônimo (re-montagem)
    const oldPdfs = folder.getFilesByName(pdfName);
    while (oldPdfs.hasNext()) oldPdfs.next().setTrashed(true);
    const pdfFile = folder.createFile(mergedBlob);

    // ── Coluna LINK SUBMITTAL em todas as linhas do submittal ──
    _sub_setProgress({ status: 'running', step: 'Gravando links na planilha...', done: loadedDocs.length + 1, total: loadedDocs.length + 1 });
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const colMap = _sub_getColumnMap(sheet);
    _sub_requireColumns(colMap, ['LINK SUBMITTAL']);

    const pdfUrl = pdfFile.getUrl();
    const linkRt = SpreadsheetApp.newRichTextValue().setText(pdfName).setLinkUrl(pdfUrl).build();
    items.forEach(function(it) {
      sheet.getRange(it.row, colMap['LINK SUBMITTAL']).setRichTextValue(linkRt);
    });

    const report = {
      total: items.length,
      merged: loadedDocs.length,
      loose: looseFiles,
      noLink: noLink,
      failed: failed,
      pages: totalItemPages + 1,
      folderUrl: folder.getUrl(),
      pdfUrl: pdfUrl,
      pdfName: pdfName
    };
    _sub_setProgress({ status: 'done', report: report });
    return report;

  } catch (e) {
    console.error('[Submittal] ' + e.message + '\n' + (e.stack || ''));
    _sub_setProgress({ status: 'error', message: e.message });
    return { success: false, message: e.message };
  }
}

// ============================================================================
// ENTRY POINT
// ============================================================================

function openSubmittalSidebar() {
  const html = HtmlService.createTemplateFromFile('SubmittalSidebar')
    .evaluate()
    .setTitle('📦 Montar Submittal')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}
