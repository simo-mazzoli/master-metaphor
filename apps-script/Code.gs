/**
 * API del dataset metafore (Apps Script collegato al Google Sheet).
 *
 * Fogli:
 *   metafore         una riga per metafora: solo proprietà della metafora (si modifica anche dal sito)
 *   studi            un paper/esperimento per riga: citazione, link, task, n. partecipanti
 *   dati_studio      misure e dati legati a uno studio (id_metafora, id_studio, campo, valore, scala, n_partecipanti, note, variante)
 *   legenda          colori e spiegazioni dei tipi (campo, valore, etichetta, colore, descrizione, esempio, pattern, ...)
 *   schemi           etichette degli schemi di annotazione: schema, piano, genitore, codice, etichetta, descrizione,
 *                    esempi, casi_limite, colore, selezionabile, ordine   (gerarchia con "genitore", piani coordinati con "piano")
 *   piani            un piano per riga: schema, piano, descrizione, selezione (una/più), ordine
 *   interpretazioni  RISERVATO. Interpretazioni raccolte, senza identificativi dei partecipanti.
 *   unita            RISERVATO. Predicati (porzioni di testo) annotati dentro un'interpretazione.
 *   annotazioni      RISERVATO. Etichette assegnate ai predicati.
 *
 * SETUP (una volta sola):
 *  1. Nel Sheet: Estensioni > Apps Script, incolla questo file al posto di Code.gs.
 *  2. Impostazioni progetto (ingranaggio) > Proprietà script > aggiungi:
 *       WRITE_TOKEN = una password lunga a tua scelta (serve per scrivere e per leggere le parti riservate)
 *  3. Distribuisci > Gestisci distribuzioni > matita > Versione: "Nuova versione" > Distribuisci.
 *     (L'URL /exec resta lo stesso. Una prima volta: Nuova distribuzione > App web,
 *      Esegui come: Me, Chi ha accesso: Chiunque.)
 *
 * Le colonne si leggono dalla riga 1 di ogni foglio: per aggiungere un campo basta aggiungere una colonna nel Sheet.
 *
 * Lettura pubblica (GET): metafore, studi, dati_studio, legenda, schemi, piani.
 * Tutto il resto richiede WRITE_TOKEN (POST).
 */

const MAIN_SHEET = 'metafore';
const READ_SHEETS = ['metafore', 'studi', 'dati_studio', 'legenda', 'schemi', 'piani'];
const AUTO_FIELDS = ['id', 'data_inserimento'];

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || (name === MAIN_SHEET ? ss.getSheets()[0] : null);
}

// Crea il foglio con le intestazioni se non esiste.
function ensure_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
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
const cell_ = v => (typeof v === 'number' ? v : safe_(v));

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

// Legge un foglio come oggetti, ricordando il numero di riga.
function objs_(name) {
  const sh = sheet_(name);
  if (!sh) return { sh: null, H: [], list: [] };
  const H = headers_(sh), last = sh.getLastRow();
  const vals = (H.length && last > 1) ? sh.getRange(2, 1, last - 1, H.length).getValues() : [];
  const list = vals.map((r, i) => { const o = { _row: i + 2 }; H.forEach((h, j) => { o[h] = r[j]; }); return o; });
  return { sh: sh, H: H, list: list };
}

// Inserisce o aggiorna una riga identificata da una chiave (uno o più campi).
function upsert_(name, keyFields, rec) {
  const { sh, H, list } = objs_(name);
  if (!sh) throw new Error('Foglio mancante: ' + name);
  const keyOf = o => keyFields.map(k => String(o[k] == null ? '' : o[k]).trim()).join('|');
  const key = keyOf(rec);
  const found = list.find(o => keyOf(o) === key);
  if (found) {
    const out = H.map(h => (h in rec) ? cell_(rec[h]) : found[h]);
    sh.getRange(found._row, 1, 1, H.length).setValues([out]);
    return 'aggiornata';
  }
  sh.appendRow(H.map(h => cell_(rec[h] == null ? '' : rec[h])));
  return 'creata';
}

// Elimina le righe che soddisfano il predicato (dal basso verso l'alto).
function deleteWhere_(name, pred) {
  const { sh, list } = objs_(name);
  if (!sh) return 0;
  const rowsToDel = list.filter(pred).map(o => o._row).sort((a, b) => b - a);
  rowsToDel.forEach(n => sh.deleteRow(n));
  return rowsToDel.length;
}

function appendRows_(name, headers, rows) {
  if (!rows.length) return;
  const sh = ensure_(name, headers);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
}

const UNITA_H = ['id_unita', 'id_interpretazione', 'inizio', 'fine', 'testo', 'nota', 'metodo', 'data'];
const ANN_H = ['id_unita', 'id_interpretazione', 'schema', 'piano', 'codice', 'metodo', 'confidenza', 'data'];

/* Cache del JSON pubblico (a pezzi, il limite è 100 KB per chiave). Si svuota a ogni scrittura dal sito
   e scade da sola dopo 5 minuti, così le modifiche fatte a mano nel Foglio compaiono comunque. */
const CACHE_TTL = 300;
function cacheGet_() {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('pub_n') || 0);
  if (!n) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push('pub_' + i);
  const got = c.getAll(keys);
  let s = ''; for (const k of keys) { if (got[k] == null) return null; s += got[k]; }
  return s;
}
function cachePut_(s) {
  const c = CacheService.getScriptCache(), size = 90000, put = {};
  const n = Math.ceil(s.length / size);
  for (let i = 0; i < n; i++) put['pub_' + i] = s.substr(i * size, size);
  put.pub_n = String(n);
  c.putAll(put, CACHE_TTL);
}
function cacheClear_() { try { CacheService.getScriptCache().remove('pub_n'); } catch (_) {} }

function doGet() {
  try {
    let s = null;
    try { s = cacheGet_(); } catch (_) {}
    if (!s) {
      const tables = {};
      READ_SHEETS.forEach(n => { tables[n] = table_(n); });
      s = JSON.stringify({ ok: true, tables: tables });
      try { cachePut_(s); } catch (_) {}
    }
    return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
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

    // ----- letture riservate -----
    if (body.action === 'interpretazioni') {
      return json_({ ok: true, table: table_('interpretazioni') });
    }
    if (body.action === 'annotazioni') {
      return json_({ ok: true, unita: table_('unita'), annotazioni: table_('annotazioni') });
    }

    lock.waitLock(10000);
    const rec = body.record || {};
    const today = Utilities.formatDate(new Date(), 'Europe/Rome', 'yyyy-MM-dd');

    // ----- annotazione di un'interpretazione: sostituisce i predicati e le etichette di quel metodo -----
    if (body.action === 'annota') {
      const idI = String(rec.id_interpretazione || '').trim();
      if (!idI) return json_({ ok: false, error: 'Manca id_interpretazione' });
      const metodo = String(rec.metodo || 'manuale');
      const sig = o => String(o.id_interpretazione) === idI && String(o.metodo) === metodo;
      ensure_('unita', UNITA_H); ensure_('annotazioni', ANN_H);
      deleteWhere_('annotazioni', sig);
      deleteWhere_('unita', sig);
      const U = [], A = [];
      (rec.unita || []).forEach((u, n) => {
        const id = idI + '-' + (metodo === 'manuale' ? 'm' : metodo.charAt(0)) + (n + 1);
        U.push([id, idI, Number(u.inizio) || 0, Number(u.fine) || 0, safe_(u.testo), safe_(u.nota), metodo, today]);
        (u.etichette || []).forEach(l => A.push([id, idI, safe_(l.schema), safe_(l.piano), safe_(l.codice), metodo, l.confidenza == null ? '' : l.confidenza, today]));
      });
      appendRows_('unita', UNITA_H, U);
      appendRows_('annotazioni', ANN_H, A);
      return json_({ ok: true, unita: U.length, annotazioni: A.length });
    }

    // ----- schemi di annotazione: etichette -----
    if (body.action === 'schema_etichetta') {
      if (!String(rec.codice || '').trim() || !String(rec.schema || '').trim()) return json_({ ok: false, error: 'Servono schema e codice' });
      if (rec.genitore && String(rec.genitore) === String(rec.codice)) return json_({ ok: false, error: 'Un\'etichetta non può essere genitore di se stessa' });
      // niente cicli: il genitore non può essere un discendente
      const all = objs_('schemi').list;
      let p = rec.genitore, guard = 0;
      while (p && guard++ < 50) { if (String(p) === String(rec.codice)) return json_({ ok: false, error: 'Ciclo nella gerarchia' }); const x = all.find(o => String(o.codice) === String(p)); p = x ? x.genitore : ''; }
      return json_({ ok: true, esito: upsert_('schemi', ['codice'], rec) });
    }
    // colori di molte etichette in una sola scrittura: rec.items = [[codice, "#rrggbb"], …]
    if (body.action === 'schema_colori') {
      const { sh, H, list } = objs_('schemi');
      if (!sh) return json_({ ok: false, error: 'Foglio mancante: schemi' });
      const col = H.indexOf('colore') + 1;
      if (!col) return json_({ ok: false, error: 'Manca la colonna colore' });
      const byCode = {}; list.forEach(o => { byCode[String(o.codice)] = o; });
      let n = 0;
      (rec.items || []).forEach(it => {
        const o = byCode[String(it[0])], hex = String(it[1] || '');
        if (o && /^#[0-9a-fA-F]{6}$/.test(hex)) { sh.getRange(o._row, col).setValue(hex); n++; }
      });
      return json_({ ok: true, aggiornate: n });
    }
    if (body.action === 'schema_elimina') {
      const codice = String(rec.codice || '').trim();
      const figli = objs_('schemi').list.filter(o => String(o.genitore) === codice).length;
      if (figli) return json_({ ok: false, error: 'L\'etichetta ha ' + figli + ' sotto-etichette: spostale o eliminale prima' });
      const usi = objs_('annotazioni').list.filter(o => String(o.codice) === codice).length;
      if (usi) return json_({ ok: false, error: 'L\'etichetta è usata in ' + usi + ' annotazioni' });
      return json_({ ok: true, eliminate: deleteWhere_('schemi', o => String(o.codice) === codice) });
    }

    // ----- schemi di annotazione: piani -----
    if (body.action === 'piano_salva') {
      if (!String(rec.schema || '').trim() || !String(rec.piano || '').trim()) return json_({ ok: false, error: 'Servono schema e piano' });
      ensure_('piani', ['schema', 'piano', 'descrizione', 'selezione', 'ordine']);
      return json_({ ok: true, esito: upsert_('piani', ['schema', 'piano'], rec) });
    }
    if (body.action === 'piano_rinomina') {
      const a = String(rec.da), b = String(rec.a || '').trim(), s = String(rec.schema);
      if (!b) return json_({ ok: false, error: 'Nome vuoto' });
      if (objs_('piani').list.some(o => String(o.schema) === s && String(o.piano) === b)) return json_({ ok: false, error: 'Esiste già un piano con questo nome' });
      [['piani', 'piano'], ['schemi', 'piano'], ['annotazioni', 'piano']].forEach(([n, f]) => {
        const { sh, H, list } = objs_(n); if (!sh) return;
        const c = H.indexOf(f) + 1, sc = H.indexOf('schema') + 1;
        list.filter(o => String(o.schema) === s && String(o[f]) === a).forEach(o => sh.getRange(o._row, c).setValue(b));
      });
      return json_({ ok: true });
    }
    if (body.action === 'piano_elimina') {
      const s = String(rec.schema), pn = String(rec.piano);
      const n = objs_('schemi').list.filter(o => String(o.schema) === s && String(o.piano) === pn).length;
      if (n) return json_({ ok: false, error: 'Il piano contiene ' + n + ' etichette: eliminale o spostale prima' });
      return json_({ ok: true, eliminati: deleteWhere_('piani', o => String(o.schema) === s && String(o.piano) === pn) });
    }

    // ----- metafore -----
    const sh = sheet_(MAIN_SHEET);
    const H = headers_(sh);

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
    cacheClear_();
    try { lock.releaseLock(); } catch (_) {}
  }
}
