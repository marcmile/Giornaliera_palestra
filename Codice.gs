/**
 * =============================================================================
 * REGISTRO CASSA SEMPLIFICATO - BACKEND GOOGLE APPS SCRIPT (registro_cassa_code.js)
 * =============================================================================
 * Versione snellita senza codici ID, categorie, operatori o campi superflui.
 * Colonne del foglio "Movimenti":
 *   A: Data | B: Nominativo | C: Oggetto | D: Modalità | E: Tipo | F: Importo
 *
 * INSTALLAZIONE RAPIDA (CONSIGLIATO: PARTIRE DA UN NUOVO FOGLIO GOOGLE VUOTO):
 * 1. Crea un nuovo foglio Google (es. "Registro Cassa - Database").
 * 2. Vai su Estensioni -> Apps Script.
 * 3. Sostituisci il contenuto di Codice.gs con il contenuto di questo file.
 * 4. Crea un file HTML chiamato esattamente "index" e incolla registro_cassa_index.html.
 * 5. Salva e clicca su Deploy -> Nuovo deployment -> App web:
 *    - Esegui come: Io (account proprietario del foglio)
 *    - Chi può accedere: Gli utenti autorizzati (es. staff / account Google)
 *
 * Al primo avvio (oppure dal menu "Gestione Cassa -> Inizializza fogli")
 * lo script crea e formatta automaticamente i fogli "Movimenti" e
 * "Riepilogo_Mensile" con formule, menu a tendina e formattazione valuta/data.
 */

const CONFIG = {
  // Lascia vuoto se lo script è collegato direttamente al foglio Google.
  // Se usi uno script standalone, inserisci l'ID presente nell'URL del foglio.
  SPREADSHEET_ID: '',
  SHEET_MOVIMENTI: 'Movimenti',
  SHEET_RIEPILOGO: 'Riepilogo_Mensile',
  TIMEZONE: 'Europe/Rome',
  NOME_ATTIVITA: 'La Mia Palestra',
  METODI: ['Contanti', 'Carta', 'Bonifico', 'Fattura'],
  TIPI: ['Entrata', 'Uscita'],
  DEFAULT_SEARCH_LIMIT: 200,
  MAX_SUGGESTIONS: 150
};

const MOVIMENTI_HEADERS = [
  'Data', 'Nominativo', 'Oggetto', 'Modalità', 'Tipo', 'Importo'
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
    .addItem('Inizializza fogli (Movimenti + Riepilogo)', 'menuSetupSheets')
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
    ui.alert(
      'Setup completato',
      'I fogli "' + CONFIG.SHEET_MOVIMENTI + '" e "' + CONFIG.SHEET_RIEPILOGO + '" sono pronti con intestazioni, formattazione e formule aggiornate.',
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('Errore durante il setup', err.message || String(err), ui.ButtonSet.OK);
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
    '4. Condividi l\'URL con chi inserisce i movimenti.',
    ui.ButtonSet.OK
  );
}

/* =============================================================================
 * API CHIAMATE DAL FRONTEND (google.script.run)
 * ========================================================================== */

/**
 * Unica chiamata iniziale: legge il foglio una sola volta e restituisce
 * configurazione, data odierna, movimenti del giorno e suggerimenti autocomplete.
 */
function getInitialPayload() {
  const ss = getSpreadsheet_();
  const tz = getTimezone_(ss);
  const sheet = ensureMovimentiSheet_(ss);
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const all = readMovementsFromSheet_(sheet, tz);

  return {
    config: {
      nomeAttivita: CONFIG.NOME_ATTIVITA,
      metodi: CONFIG.METODI.slice(),
      tipi: CONFIG.TIPI.slice()
    },
    today: today,
    daily: buildDailyPayload_(all, today),
    suggestions: extractSuggestions_(all, CONFIG.MAX_SUGGESTIONS)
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
