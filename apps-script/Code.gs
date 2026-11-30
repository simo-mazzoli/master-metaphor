/**
 * API del dataset metafore (Apps Script collegato al Google Sheet).
 *
 * SETUP (una volta sola):
 *  1. Nel Sheet: Estensioni > Apps Script, incolla questo file al posto di Code.gs.
 *  2. Impostazioni progetto (icona ingranaggio) > Proprietà script > Aggiungi proprietà:
 *       WRITE_TOKEN = una password lunga a tua scelta (serve per scrivere dal sito)
 *  3. Distribuisci > Nuova distribuzione > tipo "App web":
 *       Esegui come: Me   |   Chi ha accesso: Chiunque
 *     Copia l'URL che finisce in /exec e incollalo in API_URL dentro index.html.
 *  4. Ogni volta che modifichi questo codice: Distribuisci > Gestisci distribuzioni > matita > Nuova versione.
 *
 * Le colonne vengono lette dalla riga 1 del primo foglio: per aggiungere un campo basta
 * aggiungere una colonna nel Sheet (e poi mostrarla nell'interfaccia).
 *
 * Lettura: pubblica (GET).  Scrittura: richiede WRITE_TOKEN (POST).
 */

// Campi che l'interfaccia può modificare. Gli altri (id, data_inserimento) sono gestiti dallo script.
const AUTO_FIELDS = ['id', 'data_inserimento'];

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function headers_() {
  const sh = sheet_();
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

function readAll_() {
  const sh = sheet_();
  const H = headers_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, H.length).getDisplayValues();
  return values
    .filter(r => r[0] !== '' || r[1] !== '')
    .map(r => {
      const o = {};
      H.forEach((h, i) => { o[h] = r[i]; });
      return o;
    });
}

function doGet() {
  try {
    return json_({ ok: true, headers: headers_(), rows: readAll_() });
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
    lock.waitLock(10000);

    const sh = sheet_();
    const H = headers_();
    const rec = body.record || {};
    const today = Utilities.formatDate(new Date(), 'Europe/Rome', 'yyyy-MM-dd');

    if (body.action === 'add') {
      if (!String(rec.metafora || '').trim()) {
        return json_({ ok: false, error: 'Il campo "metafora" è obbligatorio' });
      }
      const ids = readAll_().map(r => Number(r.id) || 0);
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
        // se il campo non è nel form, lascia il valore com'è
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
