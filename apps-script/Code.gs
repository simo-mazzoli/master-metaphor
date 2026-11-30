/**
 * API del dataset metafore (Apps Script collegato al Google Sheet).
 *
 * Il Sheet ha 4 fogli:
 *   metafore     una riga per metafora: solo proprietà della metafora (si modifica anche dal sito)
 *   studi        un paper/esperimento per riga: citazione, link, task, n. partecipanti
 *   dati_studio  misure e dati legati a uno studio: una riga per metafora x studio x campo
 *                (id_metafora, id_studio, campo, valore, scala, n_partecipanti, note)
 *   legenda      colori e spiegazioni dei tipi (campo, valore, etichetta, colore, descrizione, esempio, pattern, ...)
 *   interpretazioni  interpretazioni raccolte, una riga ciascuna, senza identificativi dei partecipanti.
 *                RISERVATO: non è nella lettura pubblica, si legge solo con WRITE_TOKEN (POST action "interpretazioni").
 *
 * SETUP (una volta sola):
 *  1. Nel Sheet: Estensioni > Apps Script, incolla questo file al posto di Code.gs.
 *  2. Impostazioni progetto (ingranaggio) > Proprietà script > aggiungi:
 *       WRITE_TOKEN = una password lunga a tua scelta (serve per scrivere dal sito)
 *  3. Distribuisci > Gestisci distribuzioni > matita > Versione: "Nuova versione" > Distribuisci.
 *     (L'URL /exec resta lo stesso. Una prima volta: Nuova distribuzione > App web,
 *      Esegui come: Me, Chi ha accesso: Chiunque.)
 *
 * Le colonne si leggono dalla riga 1 di ogni foglio: per aggiungere un campo basta
 * aggiungere una colonna nel Sheet (e poi, se serve, mostrarla nell'interfaccia).
 *
 * Lettura: pubblica (GET).  Scrittura (solo foglio "metafore"): richiede WRITE_TOKEN (POST).
 */

const MAIN_SHEET = 'metafore';
const READ_SHEETS = ['metafore', 'studi', 'dati_studio', 'legenda'];
// Campi gestiti dallo script: non modificabili dal sito.
const AUTO_FIELDS = ['id', 'data_inserimento'];

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || (name === MAIN_SHEET ? ss.getSheets()[0] : null);
}

function headers_(sh) {
  if (sh.getLastColumn() < 1) return [];
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(h => String(h).trim()).filter(h => h !== '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Evita che un valore tipo "=IMPORTXML(...)" venga eseguito come formula.
function safe_(v) {
  const s = String(v == null ? '' : v).slice(0, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Tabella compatta: {headers, rows: [[...], ...]}
function table_(name) {
  const sh = sheet_(name);
  if (!sh) return { headers: [], rows: [] };
  const H = headers_(sh);
  const last = sh.getLastRow();
  if (!H.length || last < 2) return { headers: H, rows: [] };
  const rows = sh.getRange(2, 1, last - 1, H.length).getDisplayValues()
    .filter(r => r.some(c => c !== ''));
  return { headers: H, rows: rows };
}

function readMetafore_() {
  const t = table_(MAIN_SHEET);
  return t.rows.map(r => {
    const o = {};
    t.headers.forEach((h, i) => { o[h] = r[i]; });
    return o;
  });
}

function doGet() {
  try {
    const tables = {};
    READ_SHEETS.forEach(n => { tables[n] = table_(n); });
    return json_({ ok: true, tables: tables });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    const expected = PropertiesService.getScriptProperties().getProperty('WRITE_TOKEN');
    if (!expected || body.token !== expected) {
      return json_({ ok: false, error: 'Token non valido' });
    }
    // Lettura riservata: le interpretazioni dei partecipanti non sono nella lettura pubblica (GET),
    // si leggono solo con la password di scrittura.
    if (body.action === 'interpretazioni') {
      return json_({ ok: true, table: table_('interpretazioni') });
    }

    lock.waitLock(10000);

    const sh = sheet_(MAIN_SHEET);
    const H = headers_(sh);
    const rec = body.record || {};
    const today = Utilities.formatDate(new Date(), 'Europe/Rome', 'yyyy-MM-dd');

    if (body.action === 'add') {
      if (!String(rec.metafora || '').trim()) {
        return json_({ ok: false, error: 'Il campo "metafora" è obbligatorio' });
      }
      const ids = readMetafore_().map(r => Number(r.id) || 0);
      const id = (ids.length ? Math.max.apply(null, ids) : 0) + 1;
      const row = H.map(h => {
        if (h === 'id') return id;
        if (h === 'data_inserimento') return today;
        return safe_(rec[h]);
      });
      sh.appendRow(row);
      return json_({ ok: true, id: id });
    }

    if (body.action === 'update') {
      const last = sh.getLastRow();
      const idCol = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
      const idx = idCol.findIndex(r => String(r[0]) === String(rec.id));
      if (idx < 0) return json_({ ok: false, error: 'ID non trovato' });
      const rowNum = idx + 2;
      const current = sh.getRange(rowNum, 1, 1, H.length).getValues()[0];
      const out = H.map((h, i) => {
        if (AUTO_FIELDS.indexOf(h) >= 0) return current[i];
        return (h in rec) ? safe_(rec[h]) : current[i];
      });
      sh.getRange(rowNum, 1, 1, H.length).setValues([out]);
      return json_({ ok: true, id: rec.id });
    }

    return json_({ ok: false, error: 'Azione sconosciuta' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
