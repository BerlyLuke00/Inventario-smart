/**
 * API Inventario per l'app Android.
 *
 * INSTALLAZIONE
 * 1) Apri il Foglio Google dell'inventario > Estensioni > Apps Script.
 * 2) Cancella il contenuto di Code.gs e incolla questo file.
 * 3) Cambia TOKEN qui sotto con una password a tua scelta (la stessa va messa nell'app).
 * 4) Salva, poi Esegui il deployment > Nuovo deployment > tipo "Applicazione web":
 *      - Esegui come: Me
 *      - Chi ha accesso: Chiunque
 *    Autorizza quando richiesto e copia l'URL che finisce con /exec: va incollato nell'app.
 *
 * Il foglio deve avere in riga 1 le intestazioni. Vengono riconosciute da sole, ad es.:
 *   Cod Art | Descrizione | Qtà contata | Qtà gestionale | (facoltative) Data conteggio | Operatore
 */

const TOKEN = 'cambia-questa-password';
const SHEET_NAME = '';   // nome della scheda da usare; vuoto = la prima scheda
const HEADER_ROW = 1;    // riga delle intestazioni

function doGet() {
  return ContentService.createTextOutput('API Inventario attiva. Usa l\'app per leggere e scrivere.');
}

function doPost(e) {
  let p = {};
  try {
    p = JSON.parse(e.postData.contents);
  } catch (err) {
    return out_({ ok: false, error: 'Richiesta non valida' });
  }
  if (String(p.token || '') !== TOKEN) return out_({ ok: false, error: 'Password (token) non valida' });

  try {
    switch (p.action) {
      case 'ping': return out_(ping_());
      case 'list': return out_(list_());
      case 'set':
      case 'add':
      case 'clear': return out_(update_(p));
      default: return out_({ ok: false, error: 'Azione sconosciuta: ' + p.action });
    }
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('Scheda "' + SHEET_NAME + '" non trovata');
  return sh;
}

/** Trova le colonne dalle intestazioni (numeri 1-based, 0 = assente). */
function cols_(sh) {
  const lastCol = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0]
    .map(function (h) { return String(h).toLowerCase().trim(); });

  // prova le parole chiave in ordine di priorità
  function find(keys, exclude) {
    for (let k = 0; k < keys.length; k++) {
      for (let i = 0; i < head.length; i++) {
        const h = head[i];
        if (!h) continue;
        if (exclude && exclude.some(function (x) { return h.indexOf(x) >= 0; })) continue;
        if (h.indexOf(keys[k]) >= 0) return i + 1;
      }
    }
    return 0;
  }

  const c = {
    code: find(['cod art', 'cod. art', 'codice art', 'codice', 'cod'], ['barre', 'ean']),
    desc: find(['descr']),
    counted: find(['contat', 'conteggiat', 'conta', 'inventar'], ['data', 'ora', 'operat']),
    gest: find(['gestion', 'giacen', 'teoric', 'sistema', 'contabil']),
    when: find(['data cont', 'data inv', 'ultimo cont', 'aggiornat']),
    who: find(['operat', 'utente', 'contato da'])
  };
  if (!c.code || !c.counted || !c.gest) {
    throw new Error('Intestazioni non trovate in riga ' + HEADER_ROW +
      ': servono colonne tipo "Cod Art", "Qtà contata", "Qtà gestionale" (trovate: ' + head.join(' | ') + ')');
  }
  c.head = head;
  return c;
}

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const x = typeof v === 'number' ? v : parseFloat(String(v).replace(',', '.'));
  return isNaN(x) ? null : x;
}

function norm_(s) {
  return String(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function ping_() {
  const sh = sheet_();
  const c = cols_(sh);
  const name = function (i) { return i ? c.head[i - 1] : '(assente)'; };
  return {
    ok: true,
    sheet: sh.getName(),
    rows: Math.max(0, sh.getLastRow() - HEADER_ROW),
    columns: {
      codice: name(c.code), descrizione: name(c.desc), contata: name(c.counted),
      gestionale: name(c.gest), data: name(c.when), operatore: name(c.who)
    }
  };
}

function list_() {
  const sh = sheet_();
  const c = cols_(sh);
  const n = sh.getLastRow() - HEADER_ROW;
  if (n <= 0) return { ok: true, rows: [] };
  const data = sh.getRange(HEADER_ROW + 1, 1, n, sh.getLastColumn()).getValues();
  const codes = sh.getRange(HEADER_ROW + 1, c.code, n, 1).getDisplayValues();
  const rows = [];
  for (let i = 0; i < n; i++) {
    const code = String(codes[i][0]).trim();
    if (!code) continue;
    rows.push([
      code,
      c.desc ? String(data[i][c.desc - 1]) : '',
      num_(data[i][c.counted - 1]),
      num_(data[i][c.gest - 1])
    ]);
  }
  return { ok: true, rows: rows };
}

function update_(p) {
  const code = String(p.code || '').trim();
  if (!code) throw new Error('Codice mancante');

  // Evita di applicare due volte la stessa operazione (es. ritentata dopo un errore di rete)
  const cache = CacheService.getScriptCache();
  const opKey = p.id ? 'op_' + p.id : null;
  if (opKey) {
    const done = cache.get(opKey);
    if (done) return JSON.parse(done);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const c = cols_(sh);
    const n = sh.getLastRow() - HEADER_ROW;
    const codes = n > 0 ? sh.getRange(HEADER_ROW + 1, c.code, n, 1).getDisplayValues() : [];
    const key = norm_(code);
    let idx = -1;
    for (let i = 0; i < codes.length; i++) {
      if (norm_(codes[i][0]) === key) { idx = i; break; }
    }
    if (idx < 0) throw new Error('Codice ' + code + ' non trovato nel foglio');
    const row = HEADER_ROW + 1 + idx;

    const cell = sh.getRange(row, c.counted);
    let val;
    if (p.action === 'clear') {
      val = '';
    } else {
      const q = Number(p.qty);
      if (!isFinite(q)) throw new Error('Quantità non valida');
      val = p.action === 'add' ? (num_(cell.getValue()) || 0) + q : q;
      val = Math.round(val * 1000) / 1000;
    }
    cell.setValue(val);
    if (c.when) sh.getRange(row, c.when).setValue(new Date());
    if (c.who && p.operator) sh.getRange(row, c.who).setValue(p.operator);
    SpreadsheetApp.flush();

    const res = { ok: true, code: String(codes[idx][0]).trim(), counted: val === '' ? null : val };
    if (opKey) cache.put(opKey, JSON.stringify(res), 21600);
    return res;
  } finally {
    lock.releaseLock();
  }
}
