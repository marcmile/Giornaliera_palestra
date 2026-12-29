/**
 * =============================================================================
 * REGISTRO CASSA PALESTRA - BACKEND GOOGLE APPS SCRIPT (code.gs)
 * =============================================================================
 * Gestisce il database su Google Sheets ("Movimenti", "Configurazione",
 * "Riepilogo_Mensile") e fornisce le API alla Web App (index.html).
 *
 * INSTALLAZIONE RAPIDA:
 * 1. Apri il foglio Google "Registro Cassa Palestra - Database".
 * 2. Vai su Estensioni -> Apps Script.
 * 3. Sostituisci il contenuto di Codice.gs con questo file (code.gs).
 * 4. Crea un file HTML chiamato esattamente "index" e incolla index.html.
 * 5. Salva e clicca su Deploy -> Nuovo deployment -> App web:
 *    - Esegui come: Io (account amministratore proprietario del foglio)
 *    - Chi può accedere: Gli utenti autorizzati (es. staff / account Google)
 *
 * NOTA ACCESSI:
 * Impostando "Esegui come: Io", gli operatori possono usare la dashboard
 * senza avere accesso diretto al foglio Google sottostante. Gli amministratori
 * mantengono accesso completo al foglio con tutti i movimenti e il riepilogo mensile.
 */

const CONFIG = {
  // Lascia vuoto se lo script è collegato direttamente al foglio (Estensioni -> Apps Script).
  // Se usi uno script standalone, incolla qui l'ID presente nell'URL del foglio Google.
  SPREADSHEET_ID: '',
  SHEET_MOVIMENTI: 'Movimenti',
  SHEET_CONFIG: 'Configurazione',
  SHEET_RIEPILOGO: 'Riepilogo_Mensile',
  TIMEZONE: 'Europe/Rome',
  DEFAULT_SEARCH_LIMIT: 200
};

const MOVIMENTI_HEADERS = [
  'ID', 'Data', 'Ora', 'Tipo', 'Categoria', 'Descrizione',
  'Soggetto', 'Metodo', 'Importo', 'Riferimento', 'Operatore', 'Note', 'Timestamp'
];

const DEFAULT_CONFIG = {
  categorieEntrata: [
    'Rinnovo abbonamento',
    'Nuovo abbonamento',
    'Quota competizione',
    'Personal Training',
    'Iscrizione / Tesseramento',
    'Bar / Merchandising',
    'Altra entrata'
  ],
  categorieUscita: [
    'Pagamento fornitore',
    'Affitto',
    'Utenze',
    'Compensi collaboratori',
    'Acquisto attrezzature',
    'Manutenzione',
    'Spese gara / Evento',
    'Marketing / Pubblicità',
    'Assicurazione / Tasse',
    'Altra uscita'
  ],
  metodi: ['Contanti', 'Carta', 'Bonifico', 'Fattura'],
  tipi: ['Entrata', 'Uscita'],
  operatori: ['Reception', 'Amministrazione', 'Direzione'],
  nomePalestra: 'La Mia Palestra',
  valuta: 'EUR',
  timezone: 'Europe/Rome'
};

/**
 * Entry point Web App: serve il file index.html.
 */
function doGet() {
  const cfg = getAppConfig();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Registro Cassa - ' + cfg.nomePalestra)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Menu personalizzato visibile agli amministratori dentro Google Sheets.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gestione Cassa')
    .addItem('Cambia anno Riepilogo Mensile', 'menuChangeSummaryYear')
    .addItem('Verifica integrità database', 'menuCheckDatabaseIntegrity')
    .addItem('Info deployment Web App', 'menuShowDeployInfo')
    .addToUi();
}

function menuChangeSummaryYear() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(
    'Anno Riepilogo Mensile',
    'Inserisci l\'anno da visualizzare nel foglio Riepilogo_Mensile (es. 2027):',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const year = parseInt(res.getResponseText().trim(), 10);
  if (isNaN(year) || year < 2000 || year > 2100) {
    ui.alert('Anno non valido. Inserisci un anno a 4 cifre (es. 2027).');
    return;
  }
  const sheet = getSpreadsheet_().getSheetByName(CONFIG.SHEET_RIEPILOGO);
  if (!sheet) {
    ui.alert('Foglio "' + CONFIG.SHEET_RIEPILOGO + '" non trovato.');
    return;
  }
  sheet.getRange('B2').setValue(year);
  ui.alert('Riepilogo_Mensile aggiornato all\'anno ' + year + '.');
}

function menuCheckDatabaseIntegrity() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSpreadsheet_().getSheetByName(CONFIG.SHEET_MOVIMENTI);
  if (!sheet) {
    ui.alert('Foglio "' + CONFIG.SHEET_MOVIMENTI + '" non trovato.');
    return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) {
    ui.alert('Il foglio Movimenti è vuoto.');
    return;
  }
  const headers = sheet.getRange(1, 1, 1, MOVIMENTI_HEADERS.length).getValues()[0];
  const headerErrors = [];
  for (let i = 0; i < MOVIMENTI_HEADERS.length; i++) {
    if (String(headers[i]).trim() !== MOVIMENTI_HEADERS[i]) {
      headerErrors.push('Col ' + String.fromCharCode(65 + i) + ': trovato "' + headers[i] + '", atteso "' + MOVIMENTI_HEADERS[i] + '"');
    }
  }
  let duplicateIds = 0;
  let invalidDates = 0;
  let invalidAmounts = 0;
  const seen = {};
  if (lastRow >= 2) {
    const data = sheet.getRange(2, 1, lastRow - 1, MOVIMENTI_HEADERS.length).getValues();
    const tz = getTimezone_();
    data.forEach(function (row) {
      const id = String(row[0] || '').trim();
      if (!id && !row[3] && !row[5]) return;
      if (id) {
        if (seen[id]) duplicateIds++;
        seen[id] = true;
      }
      if (!formatSheetDate_(row[1], tz)) invalidDates++;
      const amt = parseAmount_(row[8]);
      if (isNaN(amt) || amt <= 0) invalidAmounts++;
    });
  }
  const report = [
    'Righe totali (esclusa intestazione): ' + Math.max(0, lastRow - 1),
    'Errori intestazioni: ' + (headerErrors.length ? headerErrors.join('; ') : 'Nessuno'),
    'ID duplicati: ' + duplicateIds,
    'Date non valide: ' + invalidDates,
    'Importi non validi/<=0: ' + invalidAmounts
  ].join('\n');
  ui.alert('Verifica Database Movimenti', report, ui.ButtonSet.OK);
}

function menuShowDeployInfo() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'Pubblicazione Dashboard',
    'Per pubblicare o aggiornare la dashboard:\n' +
    '1. Vai su Deploy -> Gestisci deployment (o Nuovo deployment -> App web)\n' +
    '2. Imposta "Esegui come: Io"\n' +
    '3. Imposta chi può accedere (es. solo account Google autorizzati)\n' +
    '4. Condividi l\'URL dell\'app web con gli operatori (senza dare accesso al foglio Google).',
    ui.ButtonSet.OK
  );
}

/* =============================================================================
 * API CHIAMATE DAL FRONTEND (google.script.run)
 * ========================================================================== */

/**
 * Restituisce la configurazione dinamica letta dal foglio "Configurazione"
 * e la data odierna nel fuso orario della palestra.
 */
function getInitialPayload() {
  const cfg = getAppConfig();
  const today = Utilities.formatDate(new Date(), cfg.timezone, 'yyyy-MM-dd');
  return {
    config: cfg,
    today: today,
    daily: getDailySummary(today)
  };
}

/**
 * Legge categorie, metodi, operatori e parametri dalla scheda Configurazione.
 */
function getAppConfig() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.SHEET_CONFIG);
  const result = {
    categorieEntrata: DEFAULT_CONFIG.categorieEntrata.slice(),
    categorieUscita: DEFAULT_CONFIG.categorieUscita.slice(),
    metodi: DEFAULT_CONFIG.metodi.slice(),
    tipi: DEFAULT_CONFIG.tipi.slice(),
    operatori: DEFAULT_CONFIG.operatori.slice(),
    nomePalestra: DEFAULT_CONFIG.nomePalestra,
    valuta: DEFAULT_CONFIG.valuta,
    timezone: getTimezone_()
  };

  if (!sheet || sheet.getLastRow() < 2) {
    return result;
  }

  const lastRow = sheet.getLastRow();
  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();

  const colA = [];
  const colB = [];
  const colC = [];
  const colD = [];
  const colE = [];

  values.forEach(function (row) {
    const a = String(row[0] || '').trim();
    const b = String(row[1] || '').trim();
    const c = String(row[2] || '').trim();
    const d = String(row[3] || '').trim();
    const e = String(row[4] || '').trim();
    const paramKey = String(row[6] || '').trim().toLowerCase();
    const paramVal = String(row[7] || '').trim();

    if (a) colA.push(a);
    if (b) colB.push(b);
    if (c) colC.push(c);
    if (d) colD.push(d);
    if (e) colE.push(e);

    if (paramKey === 'nome palestra' && paramVal) result.nomePalestra = paramVal;
    if (paramKey === 'valuta' && paramVal) result.valuta = paramVal;
    if (paramKey === 'fuso orario' && paramVal) result.timezone = paramVal;
  });

  if (colA.length) result.categorieEntrata = uniqueNonEmpty_(colA);
  if (colB.length) result.categorieUscita = uniqueNonEmpty_(colB);
  if (colC.length) result.metodi = uniqueNonEmpty_(colC);
  if (colD.length) result.tipi = uniqueNonEmpty_(colD);
  if (colE.length) result.operatori = uniqueNonEmpty_(colE);

  return result;
}

/**
 * Restituisce esclusivamente i movimenti e i totali della data specificata (YYYY-MM-DD).
 */
function getDailySummary(dateStr) {
  const cfg = getAppConfig();
  const targetDate = isValidIsoDate_(dateStr)
    ? dateStr
    : Utilities.formatDate(new Date(), cfg.timezone, 'yyyy-MM-dd');

  const all = readAllMovements_(cfg.timezone);
  const items = all.filter(function (m) {
    return m.data === targetDate;
  });

  items.sort(function (a, b) {
    const timeCmp = String(b.ora || '').localeCompare(String(a.ora || ''));
    if (timeCmp !== 0) return timeCmp;
    return String(b.timestamp || '').localeCompare(String(a.timestamp || ''));
  });

  return {
    date: targetDate,
    movements: items,
    summary: buildSummary_(items, cfg.metodi)
  };
}

/**
 * Ricerca sullo storico completo dei movimenti filtrando lato server.
 * Evita di esporre l'intero database non filtrato al client.
 */
function searchMovements(filters) {
  filters = filters || {};
  const cfg = getAppConfig();
  const q = String(filters.query || '').trim().toLowerCase();
  const dateFrom = isValidIsoDate_(filters.dateFrom) ? filters.dateFrom : '';
  const dateTo = isValidIsoDate_(filters.dateTo) ? filters.dateTo : '';
  const tipo = String(filters.tipo || '').trim();
  const categoria = String(filters.categoria || '').trim();
  const metodo = String(filters.metodo || '').trim();
  const operatore = String(filters.operatore || '').trim();
  const limit = Math.min(Math.max(parseInt(filters.limit, 10) || CONFIG.DEFAULT_SEARCH_LIMIT, 1), 1000);

  const hasFilter = Boolean(q || dateFrom || dateTo || tipo || categoria || metodo || operatore);
  const all = readAllMovements_(cfg.timezone);

  const matched = all.filter(function (m) {
    if (dateFrom && m.data < dateFrom) return false;
    if (dateTo && m.data > dateTo) return false;
    if (tipo && m.tipo !== tipo) return false;
    if (categoria && m.categoria !== categoria) return false;
    if (metodo && m.metodo !== metodo) return false;
    if (operatore && m.operatore !== operatore) return false;
    if (q) {
      const haystack = [
        m.id, m.descrizione, m.soggetto, m.categoria,
        m.metodo, m.riferimento, m.operatore, m.note, m.data
      ].join(' ').toLowerCase();
      if (haystack.indexOf(q) === -1) return false;
    }
    return true;
  });

  matched.sort(function (a, b) {
    const dateCmp = String(b.data || '').localeCompare(String(a.data || ''));
    if (dateCmp !== 0) return dateCmp;
    const timeCmp = String(b.ora || '').localeCompare(String(a.ora || ''));
    if (timeCmp !== 0) return timeCmp;
    return String(b.timestamp || '').localeCompare(String(a.timestamp || ''));
  });

  const summary = buildSummary_(matched, cfg.metodi);
  const truncated = matched.length > limit;
  const rowsToReturn = truncated ? matched.slice(0, limit) : matched;

  return {
    movements: rowsToReturn,
    totalMatches: matched.length,
    truncated: truncated,
    displayLimit: limit,
    hasFilter: hasFilter,
    summary: summary
  };
}

/**
 * Registra un nuovo movimento di cassa nel foglio Movimenti.
 */
function addMovement(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cfg = getAppConfig();
    const clean = validatePayload_(payload, cfg);
    const sheet = getMovimentiSheet_();

    const newId = generateUniqueId_(sheet, clean.data);
    const nowIso = Utilities.formatDate(new Date(), cfg.timezone, "yyyy-MM-dd'T'HH:mm:ss");
    const dateObj = isoToSheetDate_(clean.data);

    const rowValues = [[
      newId,
      dateObj,
      "'" + clean.ora,
      clean.tipo,
      clean.categoria,
      escapeFormula_(clean.descrizione),
      escapeFormula_(clean.soggetto),
      clean.metodo,
      clean.importo,
      escapeFormula_(clean.riferimento),
      escapeFormula_(clean.operatore),
      escapeFormula_(clean.note),
      "'" + nowIso
    ]];

    const targetRow = Math.max(sheet.getLastRow() + 1, 2);
    const range = sheet.getRange(targetRow, 1, 1, MOVIMENTI_HEADERS.length);
    range.setValues(rowValues);

    // Formatta data e importo per mantenere coerenza con SUMIFS in Riepilogo_Mensile
    sheet.getRange(targetRow, 2).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(targetRow, 9).setNumberFormat('#,##0.00 €');

    return {
      ok: true,
      id: newId,
      data: clean.data,
      message: 'Movimento ' + newId + ' registrato correttamente.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Aggiorna un movimento esistente cercandolo tramite ID univoco.
 */
function updateMovement(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const targetId = String((payload && payload.id) || '').trim();
    if (!targetId) {
      throw new Error('ID movimento mancante.');
    }

    const cfg = getAppConfig();
    const clean = validatePayload_(payload, cfg);
    const sheet = getMovimentiSheet_();
    const rowIndex = findRowById_(sheet, targetId);

    if (rowIndex === -1) {
      throw new Error('Movimento "' + targetId + '" non trovato nel database.');
    }

    const nowIso = Utilities.formatDate(new Date(), cfg.timezone, "yyyy-MM-dd'T'HH:mm:ss");
    const dateObj = isoToSheetDate_(clean.data);

    const rowValues = [[
      targetId,
      dateObj,
      "'" + clean.ora,
      clean.tipo,
      clean.categoria,
      escapeFormula_(clean.descrizione),
      escapeFormula_(clean.soggetto),
      clean.metodo,
      clean.importo,
      escapeFormula_(clean.riferimento),
      escapeFormula_(clean.operatore),
      escapeFormula_(clean.note),
      "'" + nowIso
    ]];

    sheet.getRange(rowIndex, 1, 1, MOVIMENTI_HEADERS.length).setValues(rowValues);
    sheet.getRange(rowIndex, 2).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(rowIndex, 9).setNumberFormat('#,##0.00 €');

    return {
      ok: true,
      id: targetId,
      data: clean.data,
      message: 'Movimento ' + targetId + ' aggiornato.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Elimina un movimento esistente cercandolo tramite ID univoco.
 */
function deleteMovement(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const targetId = String(id || '').trim();
    if (!targetId) {
      throw new Error('ID movimento mancante.');
    }

    const sheet = getMovimentiSheet_();
    const rowIndex = findRowById_(sheet, targetId);

    if (rowIndex === -1) {
      throw new Error('Movimento "' + targetId + '" non trovato (potrebbe essere già stato eliminato).');
    }

    sheet.deleteRow(rowIndex);

    return {
      ok: true,
      id: targetId,
      message: 'Movimento ' + targetId + ' eliminato.'
    };
  } finally {
    lock.releaseLock();
  }
}

/* =============================================================================
 * FUNZIONI HELPER INTERNE
 * ========================================================================== */

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  if (CONFIG.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  throw new Error('Foglio Google non collegato. Apri Estensioni -> Apps Script dal foglio oppure imposta CONFIG.SPREADSHEET_ID.');
}

function getTimezone_() {
  try {
    return getSpreadsheet_().getSpreadsheetTimeZone() || CONFIG.TIMEZONE;
  } catch (e) {
    return CONFIG.TIMEZONE;
  }
}

function getMovimentiSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(CONFIG.SHEET_MOVIMENTI);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_MOVIMENTI);
    sheet.getRange(1, 1, 1, MOVIMENTI_HEADERS.length).setValues([MOVIMENTI_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readAllMovements_(tz) {
  const sheet = getMovimentiSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, MOVIMENTI_HEADERS.length).getValues();
  const results = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const id = String(r[0] || '').trim();
    const tipo = String(r[3] || '').trim();
    const descrizione = String(r[5] || '').trim();
    if (!id && !tipo && !descrizione) continue;

    const dataFormatted = formatSheetDate_(r[1], tz);
    const oraFormatted = formatSheetTime_(r[2], tz);
    const importoNum = parseAmount_(r[8]);

    results.push({
      id: id,
      data: dataFormatted,
      ora: oraFormatted,
      tipo: tipo,
      categoria: String(r[4] || '').trim(),
      descrizione: descrizione,
      soggetto: String(r[6] || '').trim(),
      metodo: String(r[7] || '').trim(),
      importo: isNaN(importoNum) ? 0 : round2_(importoNum),
      riferimento: String(r[9] || '').trim(),
      operatore: String(r[10] || '').trim(),
      note: String(r[11] || '').trim(),
      timestamp: formatSheetTimestamp_(r[12], tz)
    });
  }

  return results;
}

function buildSummary_(items, metodiConfig) {
  let entrate = 0;
  let uscite = 0;
  const byMethod = {};

  (metodiConfig || DEFAULT_CONFIG.metodi).forEach(function (met) {
    byMethod[met] = { entrate: 0, uscite: 0, saldo: 0, count: 0 };
  });

  items.forEach(function (m) {
    const val = Number(m.importo) || 0;
    const met = m.metodo || 'Altro';
    if (!byMethod[met]) {
      byMethod[met] = { entrate: 0, uscite: 0, saldo: 0, count: 0 };
    }
    byMethod[met].count += 1;

    if (m.tipo === 'Entrata') {
      entrate += val;
      byMethod[met].entrate += val;
    } else if (m.tipo === 'Uscita') {
      uscite += val;
      byMethod[met].uscite += val;
    }
  });

  Object.keys(byMethod).forEach(function (met) {
    byMethod[met].entrate = round2_(byMethod[met].entrate);
    byMethod[met].uscite = round2_(byMethod[met].uscite);
    byMethod[met].saldo = round2_(byMethod[met].entrate - byMethod[met].uscite);
  });

  entrate = round2_(entrate);
  uscite = round2_(uscite);

  return {
    count: items.length,
    entrate: entrate,
    uscite: uscite,
    saldo: round2_(entrate - uscite),
    byMethod: byMethod
  };
}

function validatePayload_(payload, cfg) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Dati del movimento non validi.');
  }

  const data = String(payload.data || '').trim();
  if (!isValidIsoDate_(data)) {
    throw new Error('Data non valida (formato richiesto: AAAA-MM-GG).');
  }

  let ora = String(payload.ora || '').trim();
  if (!ora) {
    ora = Utilities.formatDate(new Date(), cfg.timezone, 'HH:mm');
  }
  if (!/^\d{2}:\d{2}$/.test(ora)) {
    throw new Error('Ora non valida (formato richiesto: HH:MM).');
  }

  const tipo = String(payload.tipo || '').trim();
  if (cfg.tipi.indexOf(tipo) === -1) {
    throw new Error('Tipo movimento non valido (atteso: ' + cfg.tipi.join(' / ') + ').');
  }

  const categoria = String(payload.categoria || '').trim();
  if (!categoria) {
    throw new Error('Seleziona una categoria.');
  }

  const descrizione = String(payload.descrizione || '').trim();
  if (!descrizione) {
    throw new Error('Inserisci una descrizione del movimento.');
  }

  const metodo = String(payload.metodo || '').trim();
  if (cfg.metodi.indexOf(metodo) === -1) {
    throw new Error('Metodo di pagamento non valido (atteso: ' + cfg.metodi.join(', ') + ').');
  }

  const importo = parseAmount_(payload.importo);
  if (isNaN(importo) || importo <= 0) {
    throw new Error('Inserisci un importo numerico maggiore di zero.');
  }

  return {
    data: data,
    ora: ora,
    tipo: tipo,
    categoria: categoria,
    descrizione: descrizione,
    soggetto: String(payload.soggetto || '').trim(),
    metodo: metodo,
    importo: round2_(importo),
    riferimento: String(payload.riferimento || '').trim(),
    operatore: String(payload.operatore || '').trim(),
    note: String(payload.note || '').trim()
  };
}

function generateUniqueId_(sheet, dateStr) {
  const prefix = 'MOV-' + dateStr.replace(/-/g, '') + '-';
  const lastRow = sheet.getLastRow();
  let maxSeq = 0;

  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const id = String(ids[i][0] || '').trim();
      if (id.indexOf(prefix) === 0) {
        const suffix = parseInt(id.substring(prefix.length), 10);
        if (!isNaN(suffix) && suffix > maxSeq) {
          maxSeq = suffix;
        }
      }
    }
  }

  return prefix + String(maxSeq + 1).padStart(3, '0');
}

function findRowById_(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === targetId) {
      return i + 2;
    }
  }
  return -1;
}

function isValidIsoDate_(str) {
  if (!str || !/^\d{4}-\d{2}-\d{2}$/.test(String(str).trim())) return false;
  const parts = String(str).trim().split('-').map(Number);
  const dt = new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
  return dt.getFullYear() === parts[0] && (dt.getMonth() + 1) === parts[1] && dt.getDate() === parts[2];
}

function isoToSheetDate_(isoStr) {
  const parts = isoStr.split('-').map(Number);
  // Ore 12:00 evita slittamenti di giorno legati al cambio ora legale/solare
  return new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
}

function formatSheetDate_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
  const itaMatch = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (itaMatch) return itaMatch[3] + '-' + itaMatch[2] + '-' + itaMatch[1];
  return '';
}

function formatSheetTime_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  const s = String(val || '').trim();
  const match = s.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    return String(match[1]).padStart(2, '0') + ':' + match[2];
  }
  return '';
}

function formatSheetTimestamp_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd'T'HH:mm:ss");
  }
  return String(val || '').trim();
}

function parseAmount_(raw) {
  if (typeof raw === 'number') return raw;
  let s = String(raw || '').trim().replace(/[€\s]/g, '');
  if (!s) return NaN;
  // Gestisce formati sia italiani (1.234,56) sia inglesi (1,234.56 o 1234.56)
  if (s.indexOf(',') !== -1 && s.indexOf('.') !== -1) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf(',') !== -1) {
    s = s.replace(',', '.');
  }
  return parseFloat(s);
}

function escapeFormula_(str) {
  const s = String(str || '').trim();
  if (!s) return '';
  if (/^[=+\-@\t\r]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function round2_(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function uniqueNonEmpty_(arr) {
  const out = [];
  const seen = {};
  arr.forEach(function (item) {
    const v = String(item || '').trim();
    if (v && !seen[v]) {
      seen[v] = true;
      out.push(v);
    }
  });
  return out;
}
