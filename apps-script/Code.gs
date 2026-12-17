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
 * Lo stesso URL /exec, aperto nel browser (Safari su iPhone/iPad, Chrome su PC),
 * mostra la web app dell'inventario.
 *
 * Il foglio deve avere in riga 1 le intestazioni. Vengono riconosciute da sole, ad es.:
 *   Cod Art | Descrizione | Qtà contata | Qtà gestionale | (facoltative) Data conteggio | Operatore
 */

const TOKEN = 'cambia-questa-password';
const SHEET_NAME = '';   // nome della scheda da usare; vuoto = la prima scheda
const HEADER_ROW = 1;    // riga delle intestazioni

/** Web app per iPhone/iPad/PC: apri l'URL /exec nel browser */
function doGet(e) {
  const k = (e && e.parameter && e.parameter.k) || '';
  const tok = JSON.stringify(String(k)).replace(/</g, '\\u003c');
  const html = WEBAPP_HTML.replace('%%TOKEN%%', function () { return tok; });
  return HtmlService.createHtmlOutput(html)
    .setTitle('Inventario')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

function check_(token) {
  if (String(token || '') !== TOKEN) throw new Error('Password (token) non valida');
}

/** Chiamate dalla web app (google.script.run) */
function webList(token) {
  check_(token);
  return list_();
}

function webUpdate(token, op) {
  check_(token);
  op = op || {};
  return update_({ action: op.action, code: op.code, qty: op.qty, id: op.id, operator: op.operator });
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

// ===== PAGINA WEB (non modificare sotto questa riga) =====
const WEBAPP_HTML = String.raw`<!DOCTYPE html>
<html lang="it">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1">
<style>
  :root { --blue:#0000AA; --blue2:#00007A; --orange:#FF5000; --ok:#2E7D32; --okbg:#E8F5E9; --bad:#C62828; --badbg:#FFEBEE; --muted:#6b6b6b; }
  * { box-sizing:border-box; -webkit-tap-highlight-color:transparent; }
  html, body { margin:0; padding:0; background:#F2F3F7; font-family:-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif; color:#1d1d1f; }
  header { position:sticky; top:0; z-index:5; background:var(--blue); color:#fff; padding:10px 12px 12px; box-shadow:0 2px 6px rgba(0,0,0,.2); }
  .top { display:flex; align-items:center; gap:8px; }
  .top h1 { font-size:20px; margin:0; flex:1; font-weight:700; }
  .icon { background:transparent; border:0; color:#fff; font-size:22px; width:40px; height:40px; border-radius:20px; cursor:pointer; }
  .icon:active { background:rgba(255,255,255,.2); }
  .searchrow { display:flex; gap:8px; margin-top:8px; }
  .sbox { flex:1; position:relative; }
  #q { width:100%; font-size:20px; padding:12px 40px 12px 12px; border:0; border-radius:10px; outline:none; text-transform:uppercase; }
  #q::placeholder { text-transform:none; color:#999; }
  #clear { position:absolute; right:4px; top:50%; transform:translateY(-50%); border:0; background:#ddd; color:#555; width:28px; height:28px; border-radius:14px; font-size:16px; display:none; }
  .btn-photo { background:var(--orange); color:#fff; border:0; border-radius:10px; padding:0 14px; font-size:16px; font-weight:600; white-space:nowrap; }
  .hint { font-size:12px; opacity:.85; margin-top:6px; display:none; }
  .filters { display:flex; gap:6px; margin-top:8px; }
  .filters button { flex:1; border:1px solid rgba(255,255,255,.6); background:transparent; color:#fff; border-radius:18px; padding:7px 4px; font-size:14px; }
  .filters button.on { background:#fff; color:var(--blue); font-weight:700; }
  #status { font-size:12.5px; color:var(--muted); padding:8px 14px 2px; }
  #list { padding:6px 8px 90px; }
  .card { background:#fff; border-radius:12px; padding:12px; margin:6px 0; display:flex; gap:10px; box-shadow:0 1px 2px rgba(0,0,0,.08); cursor:pointer; }
  .card.ok { background:var(--okbg); }
  .card.bad { background:var(--badbg); }
  .card .l { flex:1; min-width:0; }
  .code { font-size:20px; font-weight:700; word-break:break-all; }
  .desc { font-size:15px; color:#444; margin-top:2px; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }
  .r { text-align:right; min-width:88px; }
  .cnt { font-size:26px; font-weight:700; }
  .card.none .cnt { color:#aaa; }
  .card.ok .cnt, .card.ok .df { color:var(--ok); }
  .card.bad .cnt, .card.bad .df { color:var(--bad); }
  .gest { font-size:13px; color:var(--muted); }
  .df { font-size:14px; font-weight:700; color:var(--muted); }
  .more { display:block; margin:10px auto; padding:10px 18px; border-radius:20px; border:1px solid var(--blue); background:#fff; color:var(--blue); font-size:15px; }
  .empty { text-align:center; color:var(--muted); padding:40px 20px; }
  .overlay { position:fixed; inset:0; background:rgba(0,0,0,.45); z-index:20; display:none; align-items:flex-end; justify-content:center; }
  .overlay.show { display:flex; }
  .sheet { background:#fff; width:100%; max-width:560px; border-radius:18px 18px 0 0; padding:18px 18px 22px; max-height:92vh; overflow:auto; }
  @media (min-width:700px) { .overlay { align-items:center; } .sheet { border-radius:18px; } }
  .sheet h2 { margin:0; font-size:24px; word-break:break-all; }
  .sheet .sd { color:#444; margin-top:4px; font-size:16px; }
  .two { display:flex; justify-content:space-between; margin-top:12px; font-size:16px; }
  .qrow { display:flex; gap:10px; align-items:center; margin-top:14px; }
  .qrow button { width:64px; height:64px; border-radius:14px; border:2px solid var(--blue); background:#fff; color:var(--blue); font-size:30px; font-weight:700; }
  #qty { flex:1; min-width:0; font-size:34px; font-weight:700; text-align:center; padding:10px; border:2px solid #ccc; border-radius:14px; outline:none; }
  #qty:focus { border-color:var(--blue); }
  .link { display:block; margin:10px auto 0; background:none; border:0; color:var(--blue); font-size:16px; font-weight:600; padding:8px; }
  .actions { display:flex; gap:8px; margin-top:14px; }
  .actions button { flex:1; padding:14px 6px; border-radius:12px; font-size:17px; font-weight:700; border:0; }
  .b-cancel { background:#eee; color:#333; }
  .b-add { background:#fff; color:var(--blue) !important; border:2px solid var(--blue) !important; }
  .b-set { background:var(--orange); color:#fff; }
  .field { margin-top:12px; }
  .field label { display:block; font-size:14px; color:var(--muted); margin-bottom:4px; }
  .field input { width:100%; font-size:18px; padding:12px; border:2px solid #ccc; border-radius:10px; outline:none; }
  .err { color:var(--bad); font-size:14px; margin-top:8px; min-height:18px; }
  .chips { display:flex; flex-wrap:wrap; gap:8px; margin-top:12px; }
  .chips button { border:1px solid var(--blue); color:var(--blue); background:#fff; border-radius:18px; padding:9px 14px; font-size:16px; }
  #toast { position:fixed; left:50%; top:14px; transform:translateX(-50%); background:#323232; color:#fff; padding:12px 18px; border-radius:10px; font-size:15px; z-index:30; opacity:0; transition:opacity .25s; pointer-events:none; max-width:90%; text-align:center; }
  #toast.show { opacity:1; }
  .spin { display:inline-block; width:18px; height:18px; border:3px solid #ddd; border-top-color:var(--blue); border-radius:50%; animation:sp 1s linear infinite; vertical-align:middle; margin-right:8px; }
  @keyframes sp { to { transform:rotate(360deg); } }
</style>
</head>
<body>
<header>
  <div class="top">
    <h1>Inventario</h1>
    <button class="icon" id="bRefresh" title="Aggiorna dal foglio">&#x21bb;</button>
    <button class="icon" id="bSettings" title="Impostazioni">&#x2699;</button>
  </div>
  <div class="searchrow">
    <div class="sbox">
      <input id="q" type="search" placeholder="Codice o descrizione" autocomplete="off" autocorrect="off" autocapitalize="characters" spellcheck="false" enterkeyhint="search">
      <button id="clear" aria-label="Cancella">&#x2715;</button>
    </div>
    <button class="btn-photo" id="bPhoto">&#x1F4F7; Foto</button>
    <input id="file" type="file" accept="image/*" capture="environment" style="display:none">
  </div>
  <div class="hint" id="iosHint">Per leggere un'etichetta: tieni premuto nella casella di ricerca &rarr; <b>Scansiona testo</b></div>
  <div class="filters">
    <button data-f="0" class="on">Tutti</button>
    <button data-f="1">Da contare</button>
    <button data-f="2">Differenze</button>
  </div>
</header>

<div id="status"></div>
<div id="list"></div>

<!-- conteggio -->
<div class="overlay" id="ovCount">
  <div class="sheet">
    <h2 id="cCode"></h2>
    <div class="sd" id="cDesc"></div>
    <div class="two"><span id="cGest"></span><span id="cCounted"></span></div>
    <div class="qrow">
      <button id="cMinus">&minus;</button>
      <input id="qty" type="text" inputmode="decimal" placeholder="Quantit&agrave;" autocomplete="off" enterkeyhint="done">
      <button id="cPlus">+</button>
    </div>
    <div class="err" id="cErr"></div>
    <button class="link" id="cEq">Uguale al gestionale</button>
    <div class="actions">
      <button class="b-cancel" id="cCancel">Annulla</button>
      <button class="b-add" id="cAdd">Aggiungi</button>
      <button class="b-set" id="cSet">Imposta</button>
    </div>
  </div>
</div>

<!-- risultato foto -->
<div class="overlay" id="ovPhoto">
  <div class="sheet">
    <h2 style="font-size:20px" id="pTitle">Lettura foto</h2>
    <div class="sd" id="pMsg"></div>
    <div class="chips" id="pChips"></div>
    <div class="actions"><button class="b-cancel" id="pClose">Chiudi</button></div>
  </div>
</div>

<!-- accesso / impostazioni -->
<div class="overlay" id="ovLogin">
  <div class="sheet">
    <h2 style="font-size:20px">Impostazioni</h2>
    <div class="field"><label>Password (TOKEN dello script)</label><input id="lPwd" type="password" autocomplete="current-password"></div>
    <div class="field"><label>Nome operatore (facoltativo)</label><input id="lOp" type="text" autocapitalize="words"></div>
    <div class="err" id="lErr"></div>
    <div class="actions">
      <button class="b-cancel" id="lCancel">Chiudi</button>
      <button class="b-set" id="lOk">Salva e carica</button>
    </div>
  </div>
</div>

<div id="toast"></div>

<script>
var TOKEN = %%TOKEN%%;

// ---------- memoria locale (con riserva in RAM se il browser la blocca) ----------
var LS = (function () {
  try { localStorage.setItem('_t', '1'); localStorage.removeItem('_t'); return localStorage; }
  catch (e) {
    var m = {};
    return { getItem: function (k) { return k in m ? m[k] : null; }, setItem: function (k, v) { m[k] = String(v); }, removeItem: function (k) { delete m[k]; } };
  }
})();
function lsGet(k, def) { try { var v = LS.getItem(k); return v === null ? def : v; } catch (e) { return def; } }
function lsSet(k, v) { try { LS.setItem(k, v); } catch (e) {} }

if (!TOKEN) TOKEN = lsGet('inv_token', '');
var OPERATOR = lsGet('inv_operator', '');

var items = [], byKey = {}, byFuzzy = {};
var pending = [];
try { pending = JSON.parse(lsGet('inv_pending', '[]')) || []; } catch (e) { pending = []; }
var filter = 0, syncing = false, flushing = false, lastSync = 0, shown = 150, results = [];

// ---------- utilità ----------
function $(id) { return document.getElementById(id); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function norm(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
var FZ = { O: '0', Q: '0', I: '1', L: '1', Z: '2', S: '5', B: '8', G: '6' };
function fuzzy(s) { return norm(s).split('').map(function (c) { return FZ[c] || c; }).join(''); }
function fmt(d) {
  if (d === null || d === undefined || d === '') return '—';
  return Number(d).toLocaleString('it-IT', { maximumFractionDigits: 3 });
}
function plain(d) { if (d === null || d === undefined) return ''; return String(Math.round(d * 1000) / 1000).replace('.', ','); }
function parseQty(s) { s = String(s).trim().replace(',', '.'); if (s === '' || isNaN(Number(s))) return null; return Number(s); }
var toastTimer = null;
function toast(msg) { var t = $('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.remove('show'); }, 2600); }
function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 10); }

function makeItem(r) {
  var code = String(r[0]).trim();
  var desc = String(r[1] || '');
  return { code: code, desc: desc, counted: r[2] === null || r[2] === undefined ? null : Number(r[2]), gest: r[3] === null || r[3] === undefined ? null : Number(r[3]), key: norm(code), fz: fuzzy(code), dl: desc.toLowerCase() };
}
function setItems(list) {
  items = list; byKey = {}; byFuzzy = {};
  list.forEach(function (it) { byKey[it.key] = it; (byFuzzy[it.fz] = byFuzzy[it.fz] || []).push(it); });
}
function isCounted(it) { return it.counted !== null; }
function hasDiff(it) { return it.counted !== null && it.counted !== (it.gest === null ? 0 : it.gest); }
function findOcr(tok) {
  var n = norm(tok); if (n.length < 3) return null;
  if (byKey[n]) return byKey[n];
  var f = byFuzzy[fuzzy(n)]; return f && f.length === 1 ? f[0] : null;
}

function search(q) {
  var base = filter === 1 ? items.filter(function (i) { return !isCounted(i); }) : filter === 2 ? items.filter(hasDiff) : items;
  var n = norm(q);
  if (!n) return base;
  var f = fuzzy(n);
  var words = q.toLowerCase().split(' ').filter(function (w) { return w; });
  var out = [];
  for (var k = 0; k < base.length; k++) {
    var it = base[k], s = -1;
    if (it.key === n) s = 0;
    else if (it.key.indexOf(n) === 0) s = 1;
    else if (it.key.indexOf(n) > 0) s = 2;
    else if (words.every(function (w) { return it.dl.indexOf(w) >= 0; })) s = 3;
    else if (n.length >= 3 && it.fz.indexOf(f) >= 0) s = 4;
    if (s >= 0) out.push([s, it]);
  }
  out.sort(function (a, b) { return a[0] - b[0] || a[1].key.length - b[1].key.length || (a[1].key < b[1].key ? -1 : a[1].key > b[1].key ? 1 : 0); });
  return out.map(function (x) { return x[1]; });
}

// ---------- disegno ----------
function render() {
  var q = $('q').value;
  $('clear').style.display = q ? 'block' : 'none';
  results = search(q);
  var html = '';
  var lim = Math.min(results.length, shown);
  for (var i = 0; i < lim; i++) {
    var it = results[i], cls = 'none', df = 'da contare';
    if (isCounted(it)) {
      if (hasDiff(it)) { cls = 'bad'; var d = it.counted - (it.gest || 0); df = (d > 0 ? '+' : '') + fmt(d); }
      else { cls = 'ok'; df = '✓ OK'; }
    }
    html += '<div class="card ' + cls + '" data-i="' + i + '"><div class="l"><div class="code">' + esc(it.code) + '</div>' +
      (it.desc ? '<div class="desc">' + esc(it.desc) + '</div>' : '') + '</div><div class="r"><div class="cnt">' + fmt(it.counted) +
      '</div><div class="gest">gestionale ' + fmt(it.gest) + '</div><div class="df">' + df + '</div></div></div>';
  }
  if (results.length > lim) html += '<button class="more" id="bMore">Mostra altri (' + (results.length - lim) + ')</button>';
  if (!results.length) html = '<div class="empty">' + (items.length ? 'Nessun articolo trovato' : (syncing ? '<span class="spin"></span>Caricamento articoli…' : 'Nessun articolo caricato')) + '</div>';
  $('list').innerHTML = html;
  updateStatus();
}
function updateStatus() {
  var c = 0, d = 0;
  items.forEach(function (i) { if (isCounted(i)) c++; if (hasDiff(i)) d++; });
  var s = items.length + ' articoli · contati ' + c + ' · differenze ' + d;
  if (pending.length) s += ' · ⏳ ' + pending.length + ' da inviare';
  if (syncing) s += ' · aggiornamento…';
  else if (lastSync) s += ' · agg. ' + new Date(lastSync).toLocaleTimeString('it-IT', { hour: '2-digit', minute: '2-digit' });
  $('status').textContent = s;
}

// ---------- server ----------
function call(fn, args) {
  return new Promise(function (resolve, reject) {
    var r = google.script.run
      .withSuccessHandler(resolve)
      .withFailureHandler(function (e) { reject(e && e.message ? e : new Error(String(e))); });
    r[fn].apply(r, args);
  });
}
function isPermanent(e) { return /non trovato|non valida|mancante|sconosciuta/i.test(e.message || ''); }

function saveCache() {
  try {
    lsSet('inv_cache', JSON.stringify({ t: lastSync, rows: items.map(function (i) { return [i.code, i.desc, i.counted, i.gest]; }) }));
  } catch (e) {}
}
function loadCache() {
  try {
    var o = JSON.parse(lsGet('inv_cache', 'null'));
    if (o && o.rows) { lastSync = o.t || 0; setItems(o.rows.map(makeItem)); }
  } catch (e) {}
}
function savePending() { lsSet('inv_pending', JSON.stringify(pending)); }

function applyLocal(op) {
  var it = byKey[norm(op.code)]; if (!it) return;
  if (op.action === 'set') it.counted = op.qty;
  else if (op.action === 'add') it.counted = Math.round(((it.counted || 0) + op.qty) * 1000) / 1000;
  else if (op.action === 'clear') it.counted = null;
}

async function flush() {
  if (flushing || !TOKEN) return;
  flushing = true;
  try {
    while (pending.length) {
      var op = pending[0];
      try {
        var r = await call('webUpdate', [TOKEN, op]);
        var it = byKey[norm(r.code)];
        if (it) it.counted = r.counted === null || r.counted === undefined ? null : Number(r.counted);
      } catch (e) {
        if (isPermanent(e)) toast(op.code + ': ' + e.message);
        else break; // rete assente: riprovo più tardi
      }
      pending.shift();
      savePending();
      render();
    }
  } finally {
    flushing = false;
    updateStatus();
  }
}

async function sync() {
  if (syncing) return;
  if (!TOKEN) { showLogin(); return; }
  syncing = true; render();
  try {
    await flush();
    var r = await call('webList', [TOKEN]);
    setItems((r.rows || []).map(makeItem));
    pending.forEach(applyLocal);
    lastSync = Date.now();
    saveCache();
  } catch (e) {
    if (/password|token/i.test(e.message)) showLogin(e.message);
    else toast('Aggiornamento non riuscito: ' + e.message);
  } finally {
    syncing = false;
    render();
  }
}

// ---------- conteggio ----------
var cur = null;
function openCount(it) {
  cur = it;
  $('cCode').textContent = it.code;
  $('cDesc').textContent = it.desc;
  $('cGest').textContent = 'Gestionale: ' + fmt(it.gest);
  $('cCounted').textContent = 'Contata: ' + fmt(it.counted);
  $('qty').value = '';
  $('cErr').textContent = '';
  $('ovCount').classList.add('show');
  setTimeout(function () { $('qty').focus(); }, 80);
}
function closeCount() { $('ovCount').classList.remove('show'); $('qty').blur(); cur = null; }
function doSave(action) {
  if (!cur) return;
  var q = parseQty($('qty').value);
  if (q === null) { $('cErr').textContent = 'Scrivi una quantità valida'; return; }
  var op = { action: action, code: cur.code, qty: q, id: uid(), operator: OPERATOR };
  applyLocal(op);
  pending.push(op);
  savePending();
  var it = cur;
  closeCount();
  render();
  saveCache();
  toast(it.code + ': contata ' + fmt(it.counted));
  flush();
}
function step(delta) {
  var v = parseQty($('qty').value) || 0;
  $('qty').value = plain(v + delta);
}

// ---------- foto + lettura testo ----------
var worker = null;
function loadScript(src) {
  return new Promise(function (res, rej) { var s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = function () { rej(new Error('download non riuscito')); }; document.head.appendChild(s); });
}
async function getWorker() {
  if (worker) return worker;
  if (!window.Tesseract) await loadScript('https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js');
  worker = await Tesseract.createWorker('eng');
  await worker.setParameters({ tessedit_char_whitelist: 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-/. ' });
  return worker;
}
function fileToCanvas(file) {
  return new Promise(function (res, rej) {
    var img = new Image();
    var url = URL.createObjectURL(file);
    img.onload = function () {
      var max = 1600, w = img.naturalWidth, h = img.naturalHeight, k = Math.min(1, max / Math.max(w, h));
      var c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url); res(c);
    };
    img.onerror = function () { rej(new Error('immagine non leggibile')); };
    img.src = url;
  });
}
function showPhoto(title, msg, chips) {
  $('pTitle').textContent = title;
  $('pMsg').innerHTML = msg;
  var box = $('pChips'); box.innerHTML = '';
  (chips || []).forEach(function (c) {
    var b = document.createElement('button'); b.textContent = c.label;
    b.onclick = function () { $('ovPhoto').classList.remove('show'); c.act(); };
    box.appendChild(b);
  });
  $('ovPhoto').classList.add('show');
}
async function readPhoto(file) {
  showPhoto('Lettura foto', '<span class="spin"></span>Leggo il testo… (la prima volta scarica il lettore, qualche secondo)', []);
  try {
    var canvas = await fileToCanvas(file);
    var w = await getWorker();
    var r = await w.recognize(canvas);
    var text = (r && r.data && r.data.text) || '';
    var lines = text.split(String.fromCharCode(10));
    var found = {}, cands = {};
    lines.forEach(function (line) {
      var toks = line.split(' ').filter(function (t) { return t; });
      var tries = [line];
      for (var i = 0; i < toks.length; i++) { tries.push(toks[i]); if (i + 1 < toks.length) tries.push(toks[i] + toks[i + 1]); }
      tries.forEach(function (t) {
        var n = norm(t); if (n.length < 3 || n.length > 30) return;
        var it = findOcr(n);
        if (it) found[it.key] = it; else if (/[0-9]/.test(n)) cands[n] = true;
      });
    });
    var list = Object.keys(found).map(function (k) { return found[k]; });
    if (list.length === 1) { $('ovPhoto').classList.remove('show'); $('q').value = list[0].code; render(); openCount(list[0]); return; }
    if (list.length > 1) {
      showPhoto('Ho trovato più codici', 'Tocca quello giusto:', list.map(function (it) { return { label: it.code, act: function () { $('q').value = it.code; render(); openCount(it); } }; }));
      return;
    }
    var cl = Object.keys(cands).slice(0, 10);
    showPhoto('Codice non trovato nel foglio', cl.length ? 'Testo letto, tocca per cercarlo:' : 'Non ho letto testo utile. Riprova più vicino e con più luce.',
      cl.map(function (c) { return { label: c, act: function () { $('q').value = c; render(); } }; }));
  } catch (e) {
    showPhoto('Lettura non riuscita', esc(e.message || e) + '<br><br>Su iPhone/iPad puoi usare <b>Scansiona testo</b>: tieni premuto nella casella di ricerca.', []);
  }
}

// ---------- accesso ----------
function showLogin(msg) {
  $('lPwd').value = TOKEN;
  $('lOp').value = OPERATOR;
  $('lErr').textContent = msg || '';
  $('ovLogin').classList.add('show');
}

// ---------- eventi ----------
$('q').addEventListener('input', function () { shown = 150; render(); });
$('q').addEventListener('keydown', function (e) {
  if (e.key === 'Enter') {
    e.preventDefault();
    var ex = byKey[norm($('q').value)];
    if (ex) openCount(ex); else if (results.length === 1) openCount(results[0]);
    $('q').blur();
  }
});
$('clear').onclick = function () { $('q').value = ''; shown = 150; render(); $('q').focus(); };
$('list').addEventListener('click', function (e) {
  if (e.target.id === 'bMore') { shown += 300; render(); return; }
  var c = e.target.closest('.card'); if (c) openCount(results[Number(c.getAttribute('data-i'))]);
});
document.querySelectorAll('.filters button').forEach(function (b) {
  b.onclick = function () {
    document.querySelectorAll('.filters button').forEach(function (x) { x.classList.remove('on'); });
    b.classList.add('on'); filter = Number(b.getAttribute('data-f')); shown = 150; render();
  };
});
$('bRefresh').onclick = sync;
$('bSettings').onclick = function () { showLogin(''); };
$('bPhoto').onclick = function () { $('file').value = ''; $('file').click(); };
$('file').onchange = function () { if (this.files && this.files[0]) readPhoto(this.files[0]); };
$('pClose').onclick = function () { $('ovPhoto').classList.remove('show'); };
$('cMinus').onclick = function () { step(-1); };
$('cPlus').onclick = function () { step(1); };
$('cEq').onclick = function () { if (cur) $('qty').value = plain(cur.gest || 0); };
$('cCancel').onclick = closeCount;
$('cAdd').onclick = function () { doSave('add'); };
$('cSet').onclick = function () { doSave('set'); };
$('qty').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); doSave('set'); } });
$('ovCount').addEventListener('click', function (e) { if (e.target === this) closeCount(); });
$('lCancel').onclick = function () { $('ovLogin').classList.remove('show'); };
$('lOk').onclick = function () {
  TOKEN = $('lPwd').value.trim();
  OPERATOR = $('lOp').value.trim();
  lsSet('inv_token', TOKEN); lsSet('inv_operator', OPERATOR);
  $('ovLogin').classList.remove('show');
  pending.forEach(function (p) { p.operator = p.operator || OPERATOR; });
  sync();
};
window.addEventListener('online', function () { flush(); });
setInterval(function () { if (pending.length && !flushing) flush(); }, 30000);

if (/iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)) {
  $('iosHint').style.display = 'block';
}

loadCache();
render();
if (TOKEN) sync(); else showLogin('Inserisci la password impostata nello script');
</script>
</body>
</html>
`;
