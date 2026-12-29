/**
 * =============================================================================
 * REGISTRO CASSA + MAGAZZINO CAPI - BACKEND GOOGLE APPS SCRIPT (codice.gs)
 * =============================================================================
 * Foglio "Movimenti" (invariato):
 *   A: Data | B: Nominativo | C: Oggetto | D: Modalità | E: Tipo | F: Importo
 *
 * Foglio "Riepilogo_Mensile" (invariato):
 *   Riepilogo automatico mensile e per modalità di pagamento.
 *
 * Foglio "Magazzino_Capi" (nuovo - database giacenze):
 *   A: Tipologia | B: Colore | C: Taglia | D: Pezzi | E: Valore Unitario (€)
 *   F: Valore Totale (€) [formula] | G: Ultimo Aggiornamento
 *
 * INSTALLAZIONE / AGGIORNAMENTO:
 * 1. Apri il foglio Google già in uso (oppure un nuovo foglio vuoto).
 * 2. Vai su Estensioni -> Apps Script.
 * 3. Sostituisci il contenuto di Codice.gs con questo file "codice.gs".
 * 4. Sostituisci il contenuto del file HTML "index" con questo file "index.html".
 *    (Il nome del file HTML in Apps Script deve corrispondere a doGet(): "index").
 * 5. Salva e aggiorna il deployment: Deploy -> Gestisci deployment -> Modifica
 *    -> Nuova versione -> Deploy (oppure Nuovo deployment -> App web).
 *
 * I fogli "Movimenti" e "Riepilogo_Mensile" esistenti NON vengono alterati.
 * Il foglio "Magazzino_Capi" viene creato automaticamente al primo avvio
 * (o dal menu "Gestione Cassa -> Inizializza / Ripara foglio Magazzino_Capi").
 */

const CONFIG = {
  // Lascia vuoto se lo script è collegato direttamente al foglio Google.
  // Se usi uno script standalone, inserisci l'ID presente nell'URL del foglio.
  SPREADSHEET_ID: '',
  SHEET_MOVIMENTI: 'Movimenti',
  SHEET_RIEPILOGO: 'Riepilogo_Mensile',
  SHEET_MAGAZZINO: 'Magazzino_Capi',
  TIMEZONE: 'Europe/Rome',
  NOME_ATTIVITA: 'La Mia Palestra',
  METODI: ['Contanti', 'Carta', 'Bonifico', 'Fattura'],
  TIPI: ['Entrata', 'Uscita'],
  DEFAULT_SEARCH_LIMIT: 200,
  MAX_SUGGESTIONS: 150,
  LOW_STOCK_THRESHOLD: 2,
  DEFAULT_TAGLIE: ['XS', 'S', 'M', 'L', 'XL', 'XXL', 'Unica']
};

const MOVIMENTI_HEADERS = [
  'Data', 'Nominativo', 'Oggetto', 'Modalità', 'Tipo', 'Importo'
];

const MAGAZZINO_HEADERS = [
  'Tipologia', 'Colore', 'Taglia', 'Pezzi', 'Valore Unitario (€)', 'Valore Totale (€)', 'Ultimo Aggiornamento'
];

/* =============================================================================
 * ENTRY POINT WEB APP & MENU GOOGLE SHEETS
 * ========================================================================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Registro Cassa - ' + CONFIG.NOME_ATTIVITA)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gestione Cassa')
    .addItem('Inizializza fogli (Movimenti + Riepilogo + Magazzino)', 'menuSetupSheets')
    .addItem('Inizializza / Ripara foglio Magazzino_Capi', 'menuSetupMagazzinoSheet')
    .addItem('Cambia anno Riepilogo Mensile', 'menuChangeSummaryYear')
    .addItem('Info deployment Web App', 'menuShowDeployInfo')
    .addToUi();
}

function menuSetupSheets() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ss = getSpreadsheet_();
    ensureMovimentiSheet_(ss);
    ensureRiepilogoSheet_(ss, true);
    ensureMagazzinoSheet_(ss);
    ui.alert(
      'Setup completato',
      'I fogli "' + CONFIG.SHEET_MOVIMENTI + '", "' + CONFIG.SHEET_RIEPILOGO + '" e "' + CONFIG.SHEET_MAGAZZINO + '" sono pronti con intestazioni, formattazione e formule aggiornate.',
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('Errore durante il setup', err.message || String(err), ui.ButtonSet.OK);
  }
}

function menuSetupMagazzinoSheet() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ss = getSpreadsheet_();
    ensureMagazzinoSheet_(ss);
    ui.alert(
      'Magazzino pronto',
      'Il foglio "' + CONFIG.SHEET_MAGAZZINO + '" è pronto. I fogli "' + CONFIG.SHEET_MOVIMENTI + '" e "' + CONFIG.SHEET_RIEPILOGO + '" non sono stati modificati.',
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('Errore durante setup Magazzino', err.message || String(err), ui.ButtonSet.OK);
  }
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
  const sheet = ensureRiepilogoSheet_(getSpreadsheet_(), false);
  sheet.getRange('B2').setValue(year);
  ui.alert('Riepilogo_Mensile aggiornato all\'anno ' + year + '.');
}

function menuShowDeployInfo() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'Pubblicazione Web App',
    'Per pubblicare o aggiornare la dashboard:\n' +
    '1. Vai su Deploy -> Gestisci deployment (o Nuovo deployment -> App web)\n' +
    '2. Imposta "Esegui come: Io"\n' +
    '3. Imposta chi può accedere (es. solo account Google autorizzati)\n' +
    '4. Condividi l\'URL con chi inserisce i movimenti o gestisce il magazzino.',
    ui.ButtonSet.OK
  );
}

/* =============================================================================
 * API CHIAMATE DAL FRONTEND - CASSA (INVARIATE)
 * ========================================================================== */

/**
 * Unica chiamata iniziale: legge i fogli una sola volta e restituisce
 * configurazione, data odierna, movimenti del giorno, suggerimenti autocomplete
 * e stato attuale del magazzino capi.
 */
function getInitialPayload() {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const sheet = ensureMovimentiSheet_(ss);
  const magSheet = ensureMagazzinoSheet_(ss);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const all = readMovementsFromSheet_(sheet, tz);
  const invItems = readInventoryFromSheet_(magSheet, tz);

  return {
    config: {
      nomeAttivita: CONFIG.NOME_ATTIVITA,
      metodi: CONFIG.METODI.slice(),
      tipi: CONFIG.TIPI.slice(),
      lowStockThreshold: CONFIG.LOW_STOCK_THRESHOLD,
      defaultTaglie: CONFIG.DEFAULT_TAGLIE.slice()
    },
    today: today,
    daily: buildDailyPayload_(all, today),
    suggestions: extractSuggestions_(all, CONFIG.MAX_SUGGESTIONS),
    inventory: buildInventoryPayload_(invItems)
  };
}

/**
 * Restituisce movimenti e totali della data specificata (YYYY-MM-DD).
 */
function getDailySummary(dateStr) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const sheet = ensureMovimentiSheet_(ss);
  const targetDate = isValidIsoDate_(dateStr)
    ? dateStr
    : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const all = readMovementsFromSheet_(sheet, tz);
  return buildDailyPayload_(all, targetDate);
}

/**
 * Ricerca sullo storico completo lato server.
 */
function searchMovements(filters) {
  filters = filters || {};
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const sheet = ensureMovimentiSheet_(ss);

  const q = String(filters.query || '').trim().toLowerCase();
  const dateFrom = isValidIsoDate_(filters.dateFrom) ? filters.dateFrom : '';
  const dateTo = isValidIsoDate_(filters.dateTo) ? filters.dateTo : '';
  const modalita = String(filters.modalita || '').trim();
  const tipo = String(filters.tipo || '').trim();
  const limit = Math.min(Math.max(parseInt(filters.limit, 10) || CONFIG.DEFAULT_SEARCH_LIMIT, 1), 1000);

  const all = readMovementsFromSheet_(sheet, tz);

  const matched = all.filter(function (m) {
    if (dateFrom && m.data < dateFrom) return false;
    if (dateTo && m.data > dateTo) return false;
    if (modalita && m.modalita !== modalita) return false;
    if (tipo && m.tipo !== tipo) return false;
    if (q) {
      const dateIt = m.data && m.data.length === 10
        ? m.data.substring(8, 10) + '/' + m.data.substring(5, 7) + '/' + m.data.substring(0, 4)
        : '';
      const haystack = [m.data, dateIt, m.nominativo, m.oggetto, m.modalita, m.tipo].join(' ').toLowerCase();
      if (haystack.indexOf(q) === -1) return false;
    }
    return true;
  });

  // Ordine: data più recente in alto, e a parità di data l'ultimo inserito in alto
  matched.sort(function (a, b) {
    if (a.data !== b.data) return String(b.data).localeCompare(String(a.data));
    return b.row - a.row;
  });

  const summary = buildSummary_(matched);
  const truncated = matched.length > limit;

  return {
    movements: truncated ? matched.slice(0, limit) : matched,
    totalMatches: matched.length,
    truncated: truncated,
    displayLimit: limit,
    summary: summary
  };
}

/**
 * Aggiunge un movimento e restituisce subito i dati aggiornati della giornata
 * in un unico round-trip client-server.
 */
function addMovement(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const clean = validatePayload_(payload);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;
  try {
    sheet = ensureMovimentiSheet_(ss);
    const targetRow = Math.max(sheet.getLastRow() + 1, 2);
    const dateObj = isoToSheetDate_(clean.data);

    const rowValues = [[
      dateObj,
      escapeFormula_(clean.nominativo),
      escapeFormula_(clean.oggetto),
      clean.modalita,
      clean.tipo,
      clean.importo
    ]];

    const range = sheet.getRange(targetRow, 1, 1, MOVIMENTI_HEADERS.length);
    range.setValues(rowValues);
    range.setNumberFormats([['yyyy-mm-dd', '@', '@', '@', '@', '#,##0.00 €']]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const all = readMovementsFromSheet_(sheet, tz);
  return {
    ok: true,
    data: clean.data,
    message: 'Movimento registrato.',
    daily: buildDailyPayload_(all, clean.data)
  };
}

/**
 * Aggiorna un movimento esistente senza usare codici ID: verifica la riga
 * indicata confrontando i valori originali (con fallback di ricerca se la
 * riga fosse slittata a seguito di modifiche concorrenti).
 */
function updateMovement(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const clean = validatePayload_(payload);
  const expectedRow = parseInt(payload && payload.row, 10);
  const original = validateSnapshot_(payload && payload.original);
  const viewDate = isValidIsoDate_(payload && payload.viewDate) ? payload.viewDate : clean.data;
  const fromHistory = Boolean(payload && payload.fromHistory);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;
  try {
    sheet = ensureMovimentiSheet_(ss);
    const foundRow = findRowBySnapshot_(sheet, expectedRow, original, tz);
    if (foundRow === -1) {
      throw new Error('Movimento non trovato (potrebbe essere stato modificato o eliminato da un altro utente). Aggiorna la vista.');
    }

    const rowValues = [[
      isoToSheetDate_(clean.data),
      escapeFormula_(clean.nominativo),
      escapeFormula_(clean.oggetto),
      clean.modalita,
      clean.tipo,
      clean.importo
    ]];

    const range = sheet.getRange(foundRow, 1, 1, MOVIMENTI_HEADERS.length);
    range.setValues(rowValues);
    range.setNumberFormats([['yyyy-mm-dd', '@', '@', '@', '@', '#,##0.00 €']]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const all = readMovementsFromSheet_(sheet, tz);
  const targetDailyDate = fromHistory ? viewDate : clean.data;

  return {
    ok: true,
    data: clean.data,
    message: 'Movimento aggiornato.',
    daily: buildDailyPayload_(all, targetDailyDate)
  };
}

/**
 * Elimina un movimento individuandolo tramite posizione e snapshot dei valori.
 */
function deleteMovement(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const expectedRow = parseInt(payload && payload.row, 10);
  const original = validateSnapshot_(payload && payload.original);
  const viewDate = isValidIsoDate_(payload && payload.viewDate) ? payload.viewDate : original.data;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;
  try {
    sheet = ensureMovimentiSheet_(ss);
    const foundRow = findRowBySnapshot_(sheet, expectedRow, original, tz);
    if (foundRow === -1) {
      throw new Error('Movimento non trovato (potrebbe essere già stato eliminato). Aggiorna la vista.');
    }
    sheet.deleteRow(foundRow);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const all = readMovementsFromSheet_(sheet, tz);
  return {
    ok: true,
    message: 'Movimento eliminato.',
    daily: buildDailyPayload_(all, viewDate)
  };
}

/* =============================================================================
 * API CHIAMATE DAL FRONTEND - MAGAZZINO CAPI (NUOVO)
 * ========================================================================== */

/**
 * Restituisce tutte le giacenze del foglio Magazzino_Capi, riepiloghi e suggerimenti.
 */
function getInventory() {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const sheet = ensureMagazzinoSheet_(ss);
  const items = readInventoryFromSheet_(sheet, tz);
  return buildInventoryPayload_(items);
}

/**
 * Inserisce un nuovo capo oppure aggiorna la giacenza di una variante già esistente
 * (chiave univoca: Tipologia + Colore + Taglia, case-insensitive).
 * Modalità supportate:
 *   - 'add'    : carica (+pezzi). Se esiste già, somma i pezzi.
 *   - 'remove' : scarica (-pezzi). Non permette di scendere sotto 0.
 *   - 'set'    : imposta la giacenza esatta (=pezzi, anche 0).
 */
function saveInventoryItem(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const clean = validateInventoryPayload_(payload);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;
  let message = '';

  try {
    sheet = ensureMagazzinoSheet_(ss);
    const existingList = readInventoryFromSheet_(sheet, tz);
    const targetKey = buildSkuKey_(clean.tipologia, clean.colore, clean.taglia);
    const match = existingList.find(function (item) {
      return buildSkuKey_(item.tipologia, item.colore, item.taglia) === targetKey;
    });
    const now = new Date();

    if (match) {
      let newQty = match.pezzi;
      if (clean.mode === 'add') {
        newQty = match.pezzi + clean.pezzi;
        message = 'Caricati +' + clean.pezzi + ' pz su ' + match.tipologia + ' ' + match.colore + ' (' + match.taglia + '). Nuova giacenza: ' + newQty + ' pz.';
      } else if (clean.mode === 'remove') {
        newQty = match.pezzi - clean.pezzi;
        if (newQty < 0) {
          throw new Error('Giacenza insufficiente per ' + match.tipologia + ' ' + match.colore + ' (' + match.taglia + '): disponibili ' + match.pezzi + ' pz.');
        }
        message = 'Scaricati −' + clean.pezzi + ' pz da ' + match.tipologia + ' ' + match.colore + ' (' + match.taglia + '). Nuova giacenza: ' + newQty + ' pz.';
      } else {
        newQty = clean.pezzi;
        message = 'Giacenza impostata a ' + newQty + ' pz per ' + match.tipologia + ' ' + match.colore + ' (' + match.taglia + ').';
      }

      const newValUnit = clean.valoreFornito ? clean.valoreUnitario : match.valoreUnitario;
      writeInventoryRow_(sheet, match.row, match.tipologia, match.colore, match.taglia, newQty, newValUnit, now);
    } else {
      if (clean.mode === 'remove') {
        throw new Error('Capo non trovato in magazzino (' + clean.tipologia + ' · ' + clean.colore + ' · ' + clean.taglia + '). Impossibile scaricare pezzi.');
      }
      const targetRow = Math.max(sheet.getLastRow() + 1, 2);
      const valUnit = clean.valoreFornito ? clean.valoreUnitario : 0;
      writeInventoryRow_(sheet, targetRow, clean.tipologia, clean.colore, clean.taglia, clean.pezzi, valUnit, now);
      message = 'Nuovo capo aggiunto: ' + clean.tipologia + ' ' + clean.colore + ' (' + clean.taglia + ') — ' + clean.pezzi + ' pz.';
    }

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const updated = readInventoryFromSheet_(sheet, tz);
  return {
    ok: true,
    message: message,
    inventory: buildInventoryPayload_(updated)
  };
}

/**
 * Variazione rapida di giacenza (+1 / -1 o delta arbitrario) sulla singola riga.
 */
function adjustInventoryQty(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const expectedRow = parseInt(payload && payload.row, 10);
  const original = validateInventorySnapshot_(payload && payload.original);
  const delta = parseInt(payload && payload.delta, 10);

  if (isNaN(delta) || delta === 0) {
    throw new Error('Variazione quantità non valida.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;
  let newQty = 0;

  try {
    sheet = ensureMagazzinoSheet_(ss);
    const foundRow = findInventoryRowBySnapshot_(sheet, expectedRow, original);
    if (foundRow === -1) {
      throw new Error('Capo non trovato (potrebbe essere stato modificato o eliminato da un altro utente). Aggiorna la vista.');
    }

    const currentQty = parseIntQty_(sheet.getRange(foundRow, 4).getValue());
    newQty = currentQty + delta;
    if (newQty < 0) {
      throw new Error('Giacenza già a 0: impossibile scendere sotto zero.');
    }

    const now = new Date();
    sheet.getRange(foundRow, 4).setValue(newQty).setNumberFormat('#,##0');
    sheet.getRange(foundRow, 6)
      .setFormula('=IF(OR(D' + foundRow + '="",E' + foundRow + '=""),0,D' + foundRow + '*E' + foundRow + ')')
      .setNumberFormat('#,##0.00 €');
    sheet.getRange(foundRow, 7).setValue(now).setNumberFormat('yyyy-mm-dd hh:mm');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const updated = readInventoryFromSheet_(sheet, tz);
  const sign = delta > 0 ? '+' : '−';
  return {
    ok: true,
    message: original.tipologia + ' ' + original.colore + ' (' + original.taglia + '): ' + sign + Math.abs(delta) + ' pz → ' + newQty + ' pz.',
    inventory: buildInventoryPayload_(updated)
  };
}

/**
 * Aggiorna completamente una riga esistente del magazzino (anagrafica, giacenza, valore).
 */
function updateInventoryItem(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const expectedRow = parseInt(payload && payload.row, 10);
  const original = validateInventorySnapshot_(payload && payload.original);
  const clean = validateInventoryPayload_(Object.assign({}, payload, { mode: 'set' }));

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;

  try {
    sheet = ensureMagazzinoSheet_(ss);
    const foundRow = findInventoryRowBySnapshot_(sheet, expectedRow, original);
    if (foundRow === -1) {
      throw new Error('Capo non trovato (potrebbe essere stato modificato o eliminato da un altro utente). Aggiorna la vista.');
    }

    // Impedisce di creare un duplicato Tipologia + Colore + Taglia su un'altra riga
    const existingList = readInventoryFromSheet_(sheet, tz);
    const targetKey = buildSkuKey_(clean.tipologia, clean.colore, clean.taglia);
    const duplicate = existingList.find(function (item) {
      return item.row !== foundRow && buildSkuKey_(item.tipologia, item.colore, item.taglia) === targetKey;
    });
    if (duplicate) {
      throw new Error(
        'Esiste già la variante "' + duplicate.tipologia + ' · ' + duplicate.colore + ' · ' + duplicate.taglia +
        '" alla riga ' + duplicate.row + ' (' + duplicate.pezzi + ' pz). Modifica quella riga oppure elimina il duplicato.'
      );
    }

    const valUnit = clean.valoreFornito ? clean.valoreUnitario : 0;
    writeInventoryRow_(sheet, foundRow, clean.tipologia, clean.colore, clean.taglia, clean.pezzi, valUnit, new Date());
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const updated = readInventoryFromSheet_(sheet, tz);
  return {
    ok: true,
    message: 'Capo aggiornato: ' + clean.tipologia + ' ' + clean.colore + ' (' + clean.taglia + ') — ' + clean.pezzi + ' pz.',
    inventory: buildInventoryPayload_(updated)
  };
}

/**
 * Elimina definitivamente una variante dal magazzino capi.
 */
function deleteInventoryItem(payload) {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const expectedRow = parseInt(payload && payload.row, 10);
  const original = validateInventorySnapshot_(payload && payload.original);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let sheet;

  try {
    sheet = ensureMagazzinoSheet_(ss);
    const foundRow = findInventoryRowBySnapshot_(sheet, expectedRow, original);
    if (foundRow === -1) {
      throw new Error('Capo non trovato (potrebbe essere già stato eliminato). Aggiorna la vista.');
    }
    sheet.deleteRow(foundRow);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const updated = readInventoryFromSheet_(sheet, tz);
  return {
    ok: true,
    message: 'Capo eliminato dal magazzino.',
    inventory: buildInventoryPayload_(updated)
  };
}

/* =============================================================================
 * SETUP AUTOMATICO DEI FOGLI
 * ========================================================================== */

function ensureMovimentiSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEET_MOVIMENTI);
  let createdNew = false;

  if (!sheet) {
    const sheets = ss.getSheets();
    if (sheets.length === 1 && sheets[0].getLastRow() === 0) {
      sheet = sheets[0];
      sheet.setName(CONFIG.SHEET_MOVIMENTI);
    } else {
      sheet = ss.insertSheet(CONFIG.SHEET_MOVIMENTI);
    }
    createdNew = true;
    try {
      ss.setSpreadsheetTimeZone(CONFIG.TIMEZONE);
    } catch (e) { /* ignora se non consentito */ }
  }

  const lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    formatMovimentiSheet_(sheet);
    createdNew = true;
  } else {
    const firstHeader = String(sheet.getRange(1, 1).getValue() || '').trim();
    if (firstHeader === 'ID') {
      throw new Error(
        'Questo foglio utilizza ancora la vecchia struttura con colonna "ID". ' +
        'Crea un nuovo foglio Google vuoto (consigliato) oppure rinomina la vecchia scheda "Movimenti" prima di proseguire.'
      );
    }
  }

  if (createdNew) {
    ensureRiepilogoSheet_(ss, false);
  }

  return sheet;
}

function formatMovimentiSheet_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, MOVIMENTI_HEADERS.length);
  headerRange.setValues([MOVIMENTI_HEADERS]);
  headerRange
    .setFontWeight('bold')
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  const widths = [115, 220, 290, 130, 100, 120];
  widths.forEach(function (w, idx) {
    sheet.setColumnWidth(idx + 1, w);
  });

  const maxRows = Math.max(sheet.getMaxRows(), 1000);
  if (sheet.getMaxRows() < maxRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), maxRows - sheet.getMaxRows());
  }
  sheet.getRange(2, 1, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 6, maxRows - 1, 1).setNumberFormat('#,##0.00 €');

  const metodoRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.METODI, true)
    .setAllowInvalid(false)
    .build();
  const tipoRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.TIPI, true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, 4, maxRows - 1, 1).setDataValidation(metodoRule);
  sheet.getRange(2, 5, maxRows - 1, 1).setDataValidation(tipoRule);
}

function ensureRiepilogoSheet_(ss, forceRebuild) {
  let sheet = ss.getSheetByName(CONFIG.SHEET_RIEPILOGO);
  if (sheet && !forceRebuild) return sheet;

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_RIEPILOGO);
  } else {
    sheet.clear();
  }

  const metodi = CONFIG.METODI;
  const totalCols = 4 + metodi.length;
  const currentYear = parseInt(Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy'), 10);

  sheet.getRange(1, 1, 1, totalCols).merge()
    .setValue('RIEPILOGO MENSILE CASSA - ' + CONFIG.NOME_ATTIVITA.toUpperCase())
    .setFontWeight('bold')
    .setFontSize(13)
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 32);

  sheet.getRange('A2').setValue('Anno:').setFontWeight('bold').setHorizontalAlignment('right');
  sheet.getRange('B2').setValue(currentYear)
    .setFontWeight('bold')
    .setBackground('#dbeafe')
    .setHorizontalAlignment('center');

  const headers = ['Mese', 'Entrate Totali', 'Uscite Totali', 'Saldo Netto'].concat(
    metodi.map(function (m) { return m + ' (Saldo)'; })
  );
  sheet.getRange(4, 1, 1, totalCols)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#e2e8f0')
    .setFontColor('#0f172a')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(4, 26);

  const mesi = [
    'Gennaio', 'Febbraio', 'Marzo', 'Aprile', 'Maggio', 'Giugno',
    'Luglio', 'Agosto', 'Settembre', 'Ottobre', 'Novembre', 'Dicembre'
  ];
  const mSheet = "'" + CONFIG.SHEET_MOVIMENTI + "'";
  const dataRows = [];

  for (let i = 0; i < 12; i++) {
    const m = i + 1;
    const r = 5 + i;
    const startDt = 'DATE($B$2,' + m + ',1)';
    const endDt = 'EOMONTH(DATE($B$2,' + m + ',1),0)';

    const fIn = '=SUMIFS(' + mSheet + '!$F$2:$F,' + mSheet + '!$E$2:$E,"Entrata",' + mSheet + '!$A$2:$A,">="&' + startDt + ',' + mSheet + '!$A$2:$A,"<="&' + endDt + ')';
    const fOut = '=SUMIFS(' + mSheet + '!$F$2:$F,' + mSheet + '!$E$2:$E,"Uscita",' + mSheet + '!$A$2:$A,">="&' + startDt + ',' + mSheet + '!$A$2:$A,"<="&' + endDt + ')';
    const fNet = '=B' + r + '-C' + r;

    const row = [mesi[i], fIn, fOut, fNet];
    metodi.forEach(function (met) {
      const fMet =
        '=SUMIFS(' + mSheet + '!$F$2:$F,' + mSheet + '!$E$2:$E,"Entrata",' + mSheet + '!$D$2:$D,"' + met + '",' + mSheet + '!$A$2:$A,">="&' + startDt + ',' + mSheet + '!$A$2:$A,"<="&' + endDt + ')' +
        '-SUMIFS(' + mSheet + '!$F$2:$F,' + mSheet + '!$E$2:$E,"Uscita",' + mSheet + '!$D$2:$D,"' + met + '",' + mSheet + '!$A$2:$A,">="&' + startDt + ',' + mSheet + '!$A$2:$A,"<="&' + endDt + ')';
      row.push(fMet);
    });
    dataRows.push(row);
  }

  sheet.getRange(5, 1, 12, totalCols).setValues(dataRows);

  const totRow = ['TOTALE ANNO'];
  for (let c = 2; c <= totalCols; c++) {
    const colLetter = columnIndexToLetter_(c);
    totRow.push('=SUM(' + colLetter + '5:' + colLetter + '16)');
  }
  sheet.getRange(17, 1, 1, totalCols)
    .setValues([totRow])
    .setFontWeight('bold')
    .setBackground('#f1f5f9')
    .setBorder(true, false, true, false, false, false, '#0f172a', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(5, 2, 13, totalCols - 1).setNumberFormat('#,##0.00 €');
  sheet.setColumnWidth(1, 120);
  for (let c = 2; c <= totalCols; c++) {
    sheet.setColumnWidth(c, 135);
  }
  sheet.setFrozenRows(4);

  return sheet;
}

function ensureMagazzinoSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEET_MAGAZZINO);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_MAGAZZINO);
  }
  if (sheet.getLastRow() === 0) {
    formatMagazzinoSheet_(sheet);
  }
  return sheet;
}

function formatMagazzinoSheet_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, MAGAZZINO_HEADERS.length);
  headerRange.setValues([MAGAZZINO_HEADERS]);
  headerRange
    .setFontWeight('bold')
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  const widths = [190, 145, 95, 90, 145, 145, 155];
  widths.forEach(function (w, idx) {
    sheet.setColumnWidth(idx + 1, w);
  });

  const maxRows = Math.max(sheet.getMaxRows(), 500);
  if (sheet.getMaxRows() < maxRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), maxRows - sheet.getMaxRows());
  }

  sheet.getRange(2, 1, maxRows - 1, 3).setNumberFormat('@');
  sheet.getRange(2, 4, maxRows - 1, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 5, maxRows - 1, 2).setNumberFormat('#,##0.00 €');
  sheet.getRange(2, 7, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm');

  // Formattazione condizionale visiva nel foglio Google per esauriti / scorta bassa
  const qtyRange = sheet.getRange(2, 4, maxRows - 1, 1);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(0)
      .setBackground('#fef2f2')
      .setFontColor('#b91c1c')
      .setRanges([qtyRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(1, CONFIG.LOW_STOCK_THRESHOLD)
      .setBackground('#fffbeb')
      .setFontColor('#92400e')
      .setRanges([qtyRange])
      .build()
  ];
  sheet.setConditionalFormatRules(rules);

  const qtyValidation = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setAllowInvalid(false)
    .setHelpText('Inserisci una giacenza intera maggiore o uguale a 0.')
    .build();
  qtyRange.setDataValidation(qtyValidation);
}

/* =============================================================================
 * FUNZIONI HELPER INTERNE - CASSA
 * ========================================================================== */

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  if (CONFIG.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  throw new Error('Foglio Google non collegato. Apri Estensioni -> Apps Script dal foglio oppure imposta CONFIG.SPREADSHEET_ID.');
}

function getTimezone_(ss) {
  try {
    return (ss || getSpreadsheet_()).getSpreadsheetTimeZone() || CONFIG.TIMEZONE;
  } catch (e) {
    return CONFIG.TIMEZONE;
  }
}

function readMovementsFromSheet_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, MOVIMENTI_HEADERS.length).getValues();
  const out = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const data = formatSheetDate_(r[0], tz);
    const nominativo = String(r[1] || '').trim();
    const oggetto = String(r[2] || '').trim();
    const modalita = String(r[3] || '').trim();
    const tipo = String(r[4] || '').trim();
    const importoNum = parseAmount_(r[5]);

    if (!data && !nominativo && !oggetto && !tipo) continue;

    out.push({
      row: i + 2,
      data: data,
      nominativo: nominativo,
      oggetto: oggetto,
      modalita: modalita,
      tipo: tipo,
      importo: isNaN(importoNum) ? 0 : round2_(importoNum)
    });
  }

  return out;
}

function buildDailyPayload_(all, targetDate) {
  const items = all.filter(function (m) {
    return m.data === targetDate;
  });
  items.sort(function (a, b) {
    return b.row - a.row;
  });
  return {
    date: targetDate,
    movements: items,
    summary: buildSummary_(items)
  };
}

function buildSummary_(items) {
  let entrate = 0;
  let uscite = 0;
  const byMethod = {};

  CONFIG.METODI.forEach(function (met) {
    byMethod[met] = { entrate: 0, uscite: 0, saldo: 0, count: 0 };
  });

  items.forEach(function (m) {
    const val = Number(m.importo) || 0;
    const met = m.modalita || 'Altro';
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

function extractSuggestions_(all, maxCount) {
  const nominativi = [];
  const oggetti = [];
  const seenNom = {};
  const seenOgg = {};

  for (let i = all.length - 1; i >= 0; i--) {
    const m = all[i];
    if (m.nominativo && !seenNom[m.nominativo.toLowerCase()] && nominativi.length < maxCount) {
      seenNom[m.nominativo.toLowerCase()] = true;
      nominativi.push(m.nominativo);
    }
    if (m.oggetto && !seenOgg[m.oggetto.toLowerCase()] && oggetti.length < maxCount) {
      seenOgg[m.oggetto.toLowerCase()] = true;
      oggetti.push(m.oggetto);
    }
    if (nominativi.length >= maxCount && oggetti.length >= maxCount) break;
  }

  return { nominativi: nominativi, oggetti: oggetti };
}

function validatePayload_(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Dati del movimento non validi.');
  }

  const data = String(payload.data || '').trim();
  if (!isValidIsoDate_(data)) {
    throw new Error('Data non valida (formato richiesto: AAAA-MM-GG).');
  }

  const nominativo = String(payload.nominativo || '').trim();
  if (!nominativo) {
    throw new Error('Inserisci il nominativo.');
  }

  const oggetto = String(payload.oggetto || '').trim();
  if (!oggetto) {
    throw new Error('Inserisci l\'oggetto della transazione.');
  }

  const modalita = String(payload.modalita || '').trim();
  if (CONFIG.METODI.indexOf(modalita) === -1) {
    throw new Error('Modalità di pagamento non valida (attesa: ' + CONFIG.METODI.join(', ') + ').');
  }

  const tipo = String(payload.tipo || '').trim();
  if (CONFIG.TIPI.indexOf(tipo) === -1) {
    throw new Error('Tipo movimento non valido (atteso: ' + CONFIG.TIPI.join(' / ') + ').');
  }

  const importo = parseAmount_(payload.importo);
  if (isNaN(importo) || importo <= 0) {
    throw new Error('Inserisci un importo numerico maggiore di zero.');
  }

  return {
    data: data,
    nominativo: nominativo,
    oggetto: oggetto,
    modalita: modalita,
    tipo: tipo,
    importo: round2_(importo)
  };
}

function validateSnapshot_(snap) {
  if (!snap || typeof snap !== 'object') {
    throw new Error('Dati originali del movimento mancanti.');
  }
  const imp = parseAmount_(snap.importo);
  return {
    data: String(snap.data || '').trim(),
    nominativo: String(snap.nominativo || '').trim(),
    oggetto: String(snap.oggetto || '').trim(),
    modalita: String(snap.modalita || '').trim(),
    tipo: String(snap.tipo || '').trim(),
    importo: isNaN(imp) ? 0 : round2_(imp)
  };
}

function findRowBySnapshot_(sheet, expectedRow, original, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  if (!isNaN(expectedRow) && expectedRow >= 2 && expectedRow <= lastRow) {
    const vals = sheet.getRange(expectedRow, 1, 1, MOVIMENTI_HEADERS.length).getValues()[0];
    if (snapshotsMatch_(normalizeRow_(vals, tz), original)) {
      return expectedRow;
    }
  }

  const allVals = sheet.getRange(2, 1, lastRow - 1, MOVIMENTI_HEADERS.length).getValues();
  for (let i = allVals.length - 1; i >= 0; i--) {
    if (snapshotsMatch_(normalizeRow_(allVals[i], tz), original)) {
      return i + 2;
    }
  }
  return -1;
}

function normalizeRow_(vals, tz) {
  const imp = parseAmount_(vals[5]);
  return {
    data: formatSheetDate_(vals[0], tz),
    nominativo: String(vals[1] || '').trim(),
    oggetto: String(vals[2] || '').trim(),
    modalita: String(vals[3] || '').trim(),
    tipo: String(vals[4] || '').trim(),
    importo: isNaN(imp) ? 0 : round2_(imp)
  };
}

function snapshotsMatch_(a, b) {
  return (
    a.data === b.data &&
    a.nominativo === b.nominativo &&
    a.oggetto === b.oggetto &&
    a.modalita === b.modalita &&
    a.tipo === b.tipo &&
    Math.abs((Number(a.importo) || 0) - (Number(b.importo) || 0)) < 0.005
  );
}

/* =============================================================================
 * FUNZIONI HELPER INTERNE - MAGAZZINO CAPI
 * ========================================================================== */

function readInventoryFromSheet_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, MAGAZZINO_HEADERS.length).getValues();
  const out = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const tipologia = String(r[0] || '').trim();
    const colore = String(r[1] || '').trim();
    const taglia = String(r[2] || '').trim();
    const pezzi = parseIntQty_(r[3]);
    const valUnitRaw = parseAmount_(r[4]);
    const valoreUnitario = isNaN(valUnitRaw) || valUnitRaw < 0 ? 0 : round2_(valUnitRaw);
    const updatedAt = formatSheetDateTime_(r[6], tz);

    if (!tipologia && !colore && !taglia) continue;

    out.push({
      row: i + 2,
      tipologia: tipologia,
      colore: colore,
      taglia: taglia,
      pezzi: pezzi,
      valoreUnitario: valoreUnitario,
      valoreTotale: round2_(pezzi * valoreUnitario),
      updatedAt: updatedAt
    });
  }

  out.sort(compareInventoryItems_);
  return out;
}

function writeInventoryRow_(sheet, rowIdx, tipologia, colore, taglia, pezzi, valoreUnitario, now) {
  const rowVals = [[
    escapeFormula_(tipologia),
    escapeFormula_(colore),
    escapeFormula_(taglia),
    pezzi,
    round2_(valoreUnitario),
    '=IF(OR(D' + rowIdx + '="",E' + rowIdx + '=""),0,D' + rowIdx + '*E' + rowIdx + ')',
    now
  ]];
  const range = sheet.getRange(rowIdx, 1, 1, MAGAZZINO_HEADERS.length);
  range.setValues(rowVals);
  range.setNumberFormats([['@', '@', '@', '#,##0', '#,##0.00 €', '#,##0.00 €', 'yyyy-mm-dd hh:mm']]);
}

function buildInventoryPayload_(items) {
  let totalPieces = 0;
  let totalValue = 0;
  let outOfStock = 0;
  let lowStock = 0;
  let pricedVariants = 0;

  const byTypeMap = {};
  const tipologieSet = {};
  const coloriSet = {};
  const taglieSet = {};

  items.forEach(function (item) {
    totalPieces += item.pezzi;
    totalValue += item.valoreTotale;
    if (item.pezzi === 0) outOfStock += 1;
    else if (item.pezzi <= CONFIG.LOW_STOCK_THRESHOLD) lowStock += 1;
    if (item.valoreUnitario > 0) pricedVariants += 1;

    const tKey = item.tipologia || 'Altro';
    if (!byTypeMap[tKey]) {
      byTypeMap[tKey] = { tipologia: tKey, varianti: 0, pezzi: 0, valoreTotale: 0, esauriti: 0 };
    }
    byTypeMap[tKey].varianti += 1;
    byTypeMap[tKey].pezzi += item.pezzi;
    byTypeMap[tKey].valoreTotale = round2_(byTypeMap[tKey].valoreTotale + item.valoreTotale);
    if (item.pezzi === 0) byTypeMap[tKey].esauriti += 1;

    if (item.tipologia) tipologieSet[item.tipologia.toLowerCase()] = item.tipologia;
    if (item.colore) coloriSet[item.colore.toLowerCase()] = item.colore;
    if (item.taglia) taglieSet[item.taglia.toLowerCase()] = item.taglia;
  });

  const byType = Object.keys(byTypeMap)
    .map(function (k) { return byTypeMap[k]; })
    .sort(function (a, b) {
      return a.tipologia.localeCompare(b.tipologia, 'it', { sensitivity: 'base' });
    });

  const tipologie = Object.keys(tipologieSet)
    .map(function (k) { return tipologieSet[k]; })
    .sort(function (a, b) { return a.localeCompare(b, 'it', { sensitivity: 'base' }); });

  const colori = Object.keys(coloriSet)
    .map(function (k) { return coloriSet[k]; })
    .sort(function (a, b) { return a.localeCompare(b, 'it', { sensitivity: 'base' }); });

  const taglieMap = {};
  CONFIG.DEFAULT_TAGLIE.forEach(function (t) { taglieMap[t.toLowerCase()] = t; });
  Object.keys(taglieSet).forEach(function (k) { taglieMap[k] = taglieSet[k]; });
  const taglie = Object.keys(taglieMap)
    .map(function (k) { return taglieMap[k]; })
    .sort(compareTaglie_);

  return {
    items: items,
    summary: {
      varianti: items.length,
      tipologieCount: tipologie.length,
      totalPieces: totalPieces,
      totalValue: round2_(totalValue),
      outOfStock: outOfStock,
      lowStock: lowStock,
      pricedVariants: pricedVariants,
      lowStockThreshold: CONFIG.LOW_STOCK_THRESHOLD,
      byType: byType
    },
    suggestions: {
      tipologie: tipologie,
      colori: colori,
      taglie: taglie
    }
  };
}

function validateInventoryPayload_(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Dati del capo non validi.');
  }

  const tipologia = String(payload.tipologia || '').trim();
  if (!tipologia) throw new Error('Inserisci la tipologia del capo.');

  const colore = String(payload.colore || '').trim();
  if (!colore) throw new Error('Inserisci il colore del capo.');

  const taglia = String(payload.taglia || '').trim();
  if (!taglia) throw new Error('Inserisci la taglia del capo.');

  const modeRaw = String(payload.mode || 'add').trim();
  const mode = (modeRaw === 'add' || modeRaw === 'remove' || modeRaw === 'set') ? modeRaw : 'add';

  const rawQty = String(payload.pezzi == null ? '' : payload.pezzi).trim();
  if (!/^\d+$/.test(rawQty)) {
    throw new Error('Inserisci un numero intero di pezzi valido (es. 5).');
  }
  const pezzi = parseInt(rawQty, 10);
  if (mode === 'set' && pezzi < 0) {
    throw new Error('La giacenza non può essere negativa.');
  }
  if ((mode === 'add' || mode === 'remove') && pezzi <= 0) {
    throw new Error('Per carico o scarico inserisci almeno 1 pezzo.');
  }

  const rawVal = String(payload.valoreUnitario == null ? '' : payload.valoreUnitario).trim();
  let valoreFornito = false;
  let valoreUnitario = 0;
  if (rawVal !== '') {
    const parsed = parseAmount_(rawVal);
    if (isNaN(parsed) || parsed < 0) {
      throw new Error('Il valore unitario (€) non è valido (inserisci un numero ≥ 0 oppure lascia vuoto).');
    }
    valoreFornito = true;
    valoreUnitario = round2_(parsed);
  }

  return {
    tipologia: tipologia,
    colore: colore,
    taglia: taglia,
    mode: mode,
    pezzi: pezzi,
    valoreFornito: valoreFornito,
    valoreUnitario: valoreUnitario
  };
}

function validateInventorySnapshot_(snap) {
  if (!snap || typeof snap !== 'object') {
    throw new Error('Dati originali del capo mancanti.');
  }
  const val = parseAmount_(snap.valoreUnitario);
  return {
    tipologia: String(snap.tipologia || '').trim(),
    colore: String(snap.colore || '').trim(),
    taglia: String(snap.taglia || '').trim(),
    pezzi: parseIntQty_(snap.pezzi),
    valoreUnitario: isNaN(val) || val < 0 ? 0 : round2_(val)
  };
}

function findInventoryRowBySnapshot_(sheet, expectedRow, original) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  if (!isNaN(expectedRow) && expectedRow >= 2 && expectedRow <= lastRow) {
    const vals = sheet.getRange(expectedRow, 1, 1, 5).getValues()[0];
    if (inventorySnapshotsMatch_(normalizeInventoryRow_(vals), original)) {
      return expectedRow;
    }
  }

  const allVals = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  for (let i = allVals.length - 1; i >= 0; i--) {
    if (inventorySnapshotsMatch_(normalizeInventoryRow_(allVals[i]), original)) {
      return i + 2;
    }
  }
  return -1;
}

function normalizeInventoryRow_(vals) {
  const valUnit = parseAmount_(vals[4]);
  return {
    tipologia: String(vals[0] || '').trim(),
    colore: String(vals[1] || '').trim(),
    taglia: String(vals[2] || '').trim(),
    pezzi: parseIntQty_(vals[3]),
    valoreUnitario: isNaN(valUnit) || valUnit < 0 ? 0 : round2_(valUnit)
  };
}

function inventorySnapshotsMatch_(a, b) {
  return (
    a.tipologia === b.tipologia &&
    a.colore === b.colore &&
    a.taglia === b.taglia &&
    a.pezzi === b.pezzi &&
    Math.abs((Number(a.valoreUnitario) || 0) - (Number(b.valoreUnitario) || 0)) < 0.005
  );
}

function buildSkuKey_(tipologia, colore, taglia) {
  return [tipologia, colore, taglia]
    .map(function (s) { return String(s || '').trim().toLowerCase(); })
    .join('||');
}

function parseIntQty_(val) {
  if (typeof val === 'number' && !isNaN(val)) {
    return Math.max(0, Math.round(val));
  }
  const s = String(val || '').trim().replace(/\s/g, '');
  if (!s) return 0;
  const n = parseInt(s, 10);
  return isNaN(n) || n < 0 ? 0 : n;
}

function compareTaglie_(a, b) {
  const order = {
    'xxxs': 1, 'xxs': 2, 'xs': 3, 's': 4, 'm': 5, 'l': 6,
    'xl': 7, 'xxl': 8, '2xl': 8, 'xxxl': 9, '3xl': 9,
    '4xl': 10, '5xl': 11, 'unica': 99, 'one size': 99, 'tu': 99
  };
  const ka = String(a || '').trim().toLowerCase();
  const kb = String(b || '').trim().toLowerCase();
  const oa = order[ka] || 50;
  const ob = order[kb] || 50;
  if (oa !== ob) return oa - ob;
  const na = parseFloat(ka.replace(',', '.'));
  const nb = parseFloat(kb.replace(',', '.'));
  if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
  return String(a || '').localeCompare(String(b || ''), 'it', { sensitivity: 'base' });
}

function compareInventoryItems_(a, b) {
  const ct = a.tipologia.localeCompare(b.tipologia, 'it', { sensitivity: 'base' });
  if (ct !== 0) return ct;
  const cc = a.colore.localeCompare(b.colore, 'it', { sensitivity: 'base' });
  if (cc !== 0) return cc;
  return compareTaglie_(a.taglia, b.taglia);
}

/* =============================================================================
 * UTILITÀ CONDIVISE
 * ========================================================================== */

function isValidIsoDate_(str) {
  if (!str || !/^\d{4}-\d{2}-\d{2}$/.test(String(str).trim())) return false;
  const parts = String(str).trim().split('-').map(Number);
  const dt = new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
  return dt.getFullYear() === parts[0] && (dt.getMonth() + 1) === parts[1] && dt.getDate() === parts[2];
}

function isoToSheetDate_(isoStr) {
  const parts = isoStr.split('-').map(Number);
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

function formatSheetDateTime_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm');
  }
  return String(val || '').trim();
}

function parseAmount_(raw) {
  if (typeof raw === 'number') return raw;
  let s = String(raw || '').trim().replace(/[€\s]/g, '');
  if (!s) return NaN;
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

function columnIndexToLetter_(col) {
  let letter = '';
  let temp = col;
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter;
}
