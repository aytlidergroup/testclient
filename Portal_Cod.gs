/**
 * PORTAL COMENZI - script separat.
 * Toate numele încep cu PO_ ca să nu se ciocnească de alte scripturi.
 * Singura excepție este doPost: numele este impus de Google (unul singur per proiect).
 * Rulați o dată PO_setup() după ce completați PO_CFG.
 *
 * LEGĂTURA CU SISTEMUL (foaia „Comenzi”):
 *  - fiecare comandă din portal se scrie și în foaia „Comenzi” a sistemului, cu șoferul „null”
 *    (coloana nouă „portal” păstrează numărul comenzii din portal);
 *  - cât timp șoferul rămâne „null”, clientul poate modifica sau șterge comanda;
 *  - când în sistem se alege un șofer (altul decât „null”) sau începe scanarea de ieșire pentru
 *    acel client în ziua livrării, comanda se blochează pentru client (status „Preluată”);
 *  - pentru produse în plus, clientul trimite o comandă nouă pentru aceeași zi: cea veche rămâne
 *    blocată, cea nouă apare în sistem cu șoferul „null”.
 */
const PO_CFG = {
  SHEET_ID: '1TOFOQcTNPzsLOIr-YpSxl2Cq2uALfNgpkFQI4Vis0Zs', // verificați: ID-ul din adresa /d/ID/edit
  GOOGLE_CLIENT_ID: '',  // opțional: xxxx.apps.googleusercontent.com
  ADMIN_EMAIL: '',       // opțional: primește un e-mail la fiecare comandă
  BRAND: 'Portal Comenzi',
  CLIENTI: 'Clienti',
  PRODUSE_CLIENT: 'ProduseClient',
  PRODUSE: 'Produse',
  DONER: 'DimensiuniDoner',
  BURGER: 'DimensiuniBurger',
  FOLDER_IMAGINI: '',    // opțional: ID dosar Drive cu poze numite după cod (ex. 001.jpg)
  COMENZI: 'PO_Comenzi', // se creează automat
  CONTURI: 'PO_Conturi', // se creează automat
  ACCES: 'PO_Acces',     // utilizator + parolă pentru clienții fără e-mail
  ERP_COMENZI: 'Comenzi',        // comenzile din sistem (aici se adaugă și comenzile din portal)
  ERP_SCANARI: 'Scanari',        // scanările de intrare/ieșire ale sistemului
  SOFER_NECUNOSCUT: 'null',      // șoferul pus comenzilor din portal până se alege șoferul (sau ridicare de către client)
  SCAN_RANDURI: 3000,            // câte rânduri recente din Scanari se verifică
  SESSION_DAYS: 30
};

const PO_COMENZI_HEAD = ['Data', 'Nr comanda', 'Client', 'Email', 'Cod', 'Produs', 'Tip', 'UM',
  'Greutate', 'Cantitate', 'Total kg', 'Data livrare', 'Observatii', 'Status', 'RequestId'];
const PO_CONTURI_HEAD = ['Email', 'Salt', 'Hash'];
const PO_ACCES_HEAD = ['Client', 'Utilizator', 'Parola'];
const PO_ERP_COLS = ['id', 'data', 'client', 'sofer', 'produs', 'cantitate', 'unitate', 'portal'];

/* ---------- Instalare și verificare ---------- */

function PO_setup() {
  // verifică întâi foile, ca să nu creeze nimic într-un fișier greșit
  [PO_CFG.CLIENTI, PO_CFG.PRODUSE_CLIENT, PO_CFG.PRODUSE].forEach(PO_rows_);
  PO_sheet_(PO_CFG.COMENZI, PO_COMENZI_HEAD);
  PO_sheet_(PO_CFG.CONTURI, PO_CONTURI_HEAD);
  PO_secret_();
  MailApp.getRemainingDailyQuota(); // cere permisiunea de e-mail
  PO_coloanaEmail_();
  PO_coloanaImagine_();
  PO_erp_();          // adaugă coloana „portal” în Comenzi dacă lipsește
  PO_soferNull_();    // șoferul „null” în foaia Soferi
  PO_genereazaAcces();
  PO_verifica();
}

/** Adaugă șoferul „null” în foaia Soferi dacă lipsește. */
function PO_soferNull_() {
  const sheet = PO_find_(PO_book_(), 'Soferi');
  if (!sheet) return;
  const has = sheet.getDataRange().getDisplayValues().slice(1)
    .some(r => PO_norm_(r[0]) === PO_norm_(PO_CFG.SOFER_NECUNOSCUT));
  if (!has) sheet.appendRow([PO_CFG.SOFER_NECUNOSCUT]);
}

/** Adaugă antetul "Email" în Clienti, după ultima coloană, dacă lipsește. */
function PO_coloanaEmail_() {
  const sheet = PO_find_(PO_book_(), PO_CFG.CLIENTI);
  const head = PO_rows_(PO_CFG.CLIENTI)[0].map(PO_norm_);
  if (!head.some(h => h.indexOf('mail') >= 0)) sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Email');
}

/** Adaugă antetul "Imagine" în Produse dacă lipsește. */
function PO_coloanaImagine_() {
  const sheet = PO_find_(PO_book_(), PO_CFG.PRODUSE);
  const head = PO_rows_(PO_CFG.PRODUSE)[0].map(PO_norm_);
  if (head.indexOf('imagine') < 0) sheet.getRange(1, sheet.getLastColumn() + 1).setValue('Imagine');
}

/**
 * Leagă pozele din dosarul Drive de produse: numele fișierului = codul produsului.
 * Pozele găsite devin vizibile oricui are linkul (altfel portalul nu le poate afișa).
 */
function PO_leagaImagini() {
  if (!PO_CFG.FOLDER_IMAGINI) throw new Error('Completati PO_CFG.FOLDER_IMAGINI');
  PO_coloanaImagine_();
  const files = DriveApp.getFolderById(PO_CFG.FOLDER_IMAGINI).getFiles();
  const byCode = {};
  while (files.hasNext()) {
    const f = files.next();
    if (String(f.getMimeType()).indexOf('image/') === 0) byCode[PO_norm_(f.getName().replace(/\.[^.]+$/, ''))] = f;
  }
  const sheet = PO_find_(PO_book_(), PO_CFG.PRODUSE);
  const rows = PO_rows_(PO_CFG.PRODUSE);
  const col = rows[0].map(PO_norm_).indexOf('imagine') + 1;
  let linked = 0;
  const missing = [];
  rows.forEach((r, i) => {
    const code = String(r[0]).trim();
    if (!i || !code) return;
    const f = byCode[PO_norm_(code)];
    if (!f) { if (!String(r[col - 1] || '').trim()) missing.push(code); return; }
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    sheet.getRange(i + 1, col).setValue('https://drive.google.com/file/d/' + f.getId() + '/view');
    linked++;
  });
  Logger.log('Poze legate: %s | produse fara poza: %s', linked, missing.join(', ') || '-');
}

/** Creează utilizator și parolă pentru clienții fără e-mail. Se poate rula de mai multe ori. */
function PO_genereazaAcces() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = PO_sheet_(PO_CFG.ACCES, PO_ACCES_HEAD);
    const old = sheet.getDataRange().getDisplayValues().slice(1);
    const has = {};
    let last = 0;
    old.forEach(r => {
      has[PO_norm_(r[0])] = true;
      last = Math.max(last, Number(String(r[1]).replace(/\D/g, '')) || 0);
    });
    const rows = [];
    PO_clients_().forEach(c => {
      const key = PO_norm_(c.name);
      if (c.emails.length || has[key]) return;
      has[key] = true;
      rows.push([PO_safe_(c.name), 'C' + ('000' + (++last)).slice(-4), PO_parola_()]);
    });
    if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
    Logger.log('Conturi noi fara e-mail: %s', rows.length);
  } finally {
    lock.releaseLock();
  }
}

function PO_parola_() {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  const hex = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  let out = '';
  for (let i = 0; i < 8; i++) out += chars[parseInt(hex.substr(i * 4, 4), 16) % chars.length];
  return out;
}

function PO_acces_(user) {
  const rows = PO_sheet_(PO_CFG.ACCES, PO_ACCES_HEAD).getDataRange().getDisplayValues().slice(1);
  const r = rows.filter(x => PO_email_(x[1]) === user)[0];
  return r ? { name: r[0], password: String(r[2]).trim() } : null;
}

/** Cheia legată de sesiune: se schimbă când se schimbă parola. */
function PO_key_(id) {
  const a = id.indexOf('@') > 0 ? PO_account_(id) : PO_acces_(id);
  return a ? (a.hash || a.password) : '';
}

function PO_clientById_(id) {
  if (id.indexOf('@') > 0) return PO_clientByEmail_(id);
  const a = PO_acces_(id);
  return a ? PO_clients_().filter(c => PO_norm_(c.name) === PO_norm_(a.name))[0] || null : null;
}

/** Scrie în jurnal problemele din date. Rulați după orice modificare mare. */
function PO_verifica() {
  const clients = PO_clients_();
  const products = PO_products_();
  const names = {};
  clients.forEach(c => names[PO_norm_(c.name)] = true);
  const noClient = {}, noProduct = {};
  PO_rows_(PO_CFG.PRODUSE_CLIENT).slice(1).forEach(r => {
    const name = String(r[1] || '').trim(), code = String(r[2] || '').trim();
    if (name && !names[PO_norm_(name)]) noClient[name] = true;
    if (code && !products[PO_norm_(code)]) noProduct[code] = true;
  });
  const noSize = Object.keys(products).map(k => products[k])
    .filter(p => p.doner && !p.weights.length).map(p => p.code);
  const soferi = PO_find_(PO_book_(), 'Soferi');
  const hasNull = !!soferi && soferi.getDataRange().getDisplayValues().slice(1)
    .some(r => PO_norm_(r[0]) === PO_norm_(PO_CFG.SOFER_NECUNOSCUT));
  Logger.log('Clienti: %s | cu e-mail: %s', clients.length, clients.filter(c => c.emails.length).length);
  Logger.log('Produse: %s', Object.keys(products).length);
  Logger.log('Nume din ProduseClient care lipsesc in Clienti: %s', Object.keys(noClient).join('; ') || '-');
  Logger.log('Coduri din ProduseClient care lipsesc in Produse: %s', Object.keys(noProduct).join(', ') || '-');
  Logger.log('Produse doner/burger fara dimensiuni: %s', noSize.join(', ') || '-');
  Logger.log('Sofer "%s" in foaia Soferi: %s', PO_CFG.SOFER_NECUNOSCUT, hasNull ? 'da' : 'NU');
  Logger.log('E-mailuri ramase azi: %s', MailApp.getRemainingDailyQuota());
}

/* ---------- API ---------- */

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const api = {
      requestCode: PO_requestCode_, verifyCode: PO_verifyCode_, setPassword: PO_setPassword_,
      login: PO_login_, googleLogin: PO_googleLogin_, getCatalog: PO_getCatalog_, placeOrder: PO_placeOrder_,
      updateOrder: PO_updateOrder_, deleteOrder: PO_deleteOrder_
    };
    if (!Object.prototype.hasOwnProperty.call(api, req.fn)) throw new Error('PO:fail');
    out = api[req.fn].apply(null, req.args || []);
  } catch (err) {
    const m = String(err && err.message || err);
    if (m.indexOf('PO:') !== 0) console.error(err && err.stack || m);
    out = { error: m.indexOf('PO:') === 0 ? m.slice(3) : 'fail' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function PO_fail_(code) { throw new Error('PO:' + code); }

/* ---------- Autentificare ---------- */

function PO_requestCode_(email) {
  email = PO_email_(email);
  if (!PO_clientByEmail_(email)) PO_fail_('notcustomer');
  const cache = CacheService.getScriptCache();
  if (cache.get('PO_wait_' + email)) PO_fail_('wait');
  if (MailApp.getRemainingDailyQuota() < 1) PO_fail_('quota');
  const code = String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000);
  cache.put('PO_code_' + email, JSON.stringify({ code: code, tries: 0, until: Date.now() + 600000 }), 600);
  cache.put('PO_wait_' + email, '1', 60);
  MailApp.sendEmail({
    to: email,
    subject: PO_CFG.BRAND + ' - codul dumneavoastră de verificare',
    body: 'Codul de verificare este: ' + code + '\n\nCodul este valabil 10 minute.\n' +
      'Dacă nu ați cerut acest cod, ignorați mesajul.'
  });
  return { ok: true };
}

function PO_verifyCode_(email, code) {
  email = PO_email_(email);
  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) PO_fail_('busy');
  try {
    const saved = JSON.parse(cache.get('PO_code_' + email) || 'null');
    if (!saved || saved.tries >= 5 || Date.now() > saved.until) PO_fail_('code');
    if (saved.code !== String(code).trim()) {
      saved.tries++;
      cache.put('PO_code_' + email, JSON.stringify(saved), Math.max(1, Math.ceil((saved.until - Date.now()) / 1000)));
      PO_fail_('code');
    }
    cache.remove('PO_code_' + email);
    const setupToken = Utilities.getUuid();
    cache.put('PO_setup_' + setupToken, email, 900);
    return { setupToken: setupToken };
  } finally {
    lock.releaseLock();
  }
}

function PO_setPassword_(setupToken, password) {
  const cache = CacheService.getScriptCache();
  const email = cache.get('PO_setup_' + setupToken);
  if (!email) PO_fail_('expired');
  password = String(password || '');
  if (password.length < 8 || password.length > 100) PO_fail_('weak');
  const salt = Utilities.getUuid();
  const hash = PO_hash_(password, salt);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) PO_fail_('busy');
  try {
    const sheet = PO_sheet_(PO_CFG.CONTURI, PO_CONTURI_HEAD);
    const account = PO_account_(email);
    const row = account ? account.row : sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, 3).setValues([[email, salt, hash]]);
  } finally {
    lock.releaseLock();
  }
  cache.remove('PO_setup_' + setupToken);
  cache.remove('PO_fail_' + email);
  return { token: PO_token_(email) };
}

function PO_login_(email, password) {
  email = PO_email_(email);
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('PO_fail_' + email) || 0);
  if (fails >= 5) PO_fail_('locked');
  let ok;
  if (email.indexOf('@') > 0) {
    const account = PO_account_(email);
    ok = account && PO_hash_(String(password), account.salt) === account.hash;
  } else {
    const access = PO_acces_(email);
    ok = access && access.password && access.password === String(password).trim();
  }
  if (!ok || !PO_clientById_(email)) {
    cache.put('PO_fail_' + email, String(fails + 1), 900);
    PO_fail_('login');
  }
  cache.remove('PO_fail_' + email);
  return { token: PO_token_(email) };
}

function PO_googleLogin_(credential) {
  if (!PO_CFG.GOOGLE_CLIENT_ID) PO_fail_('google');
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' +
    encodeURIComponent(credential), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) PO_fail_('google');
  const info = JSON.parse(res.getContentText());
  if (info.aud !== PO_CFG.GOOGLE_CLIENT_ID || String(info.email_verified) !== 'true') PO_fail_('google');
  const email = PO_email_(info.email);
  if (!PO_clientByEmail_(email)) PO_fail_('notcustomer');
  return { token: PO_token_(email) };
}

function PO_secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('PO_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PO_SECRET', s);
  }
  return s;
}

function PO_sign_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, PO_secret_(), Utilities.Charset.UTF_8));
}

function PO_hash_(password, salt) {
  let h = PO_sign_(salt + '|' + password);
  for (let i = 0; i < 500; i++) h = PO_sign_(h + salt);
  return 'h' + h; // prefixul împiedică interpretarea ca formulă în Sheet
}

/** Sesiune semnată: expiră singură și se anulează când se schimbă parola. */
function PO_token_(email) {
  const exp = Date.now() + PO_CFG.SESSION_DAYS * 86400000;
  const body = Utilities.base64EncodeWebSafe(email, Utilities.Charset.UTF_8) + '~' + exp;
  return body + '~' + PO_sign_(body + '~' + PO_key_(email));
}

function PO_session_(token) {
  const p = String(token || '').split('~');
  if (p.length !== 3 || !(Number(p[1]) > Date.now())) PO_fail_('auth');
  const email = Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString('UTF-8');
  if (PO_sign_(p[0] + '~' + p[1] + '~' + PO_key_(email)) !== p[2]) PO_fail_('auth');
  const client = PO_clientById_(email);
  if (!client) PO_fail_('auth');
  return { email: email, client: client };
}

/* ---------- Catalog și comenzi ---------- */

function PO_getCatalog_(token) {
  const s = PO_session_(token);
  return {
    business: s.client.name,
    email: s.email,
    products: PO_allowed_(s.client),
    orders: PO_orders_(s.client)
  };
}

/* O singură comandă DESCHISĂ pentru fiecare dată de livrare: ce se trimite din nou pentru aceeași dată se adaugă la ea.
   Clientul o poate modifica sau șterge până în ziua livrării inclusiv, cât timp are statusul "Nouă" și nu a fost
   preluată (șofer ales în sistem sau scanare de ieșire începută). Dacă toate comenzile zilei sunt preluate,
   ce trimite clientul formează o comandă NOUĂ pentru aceeași zi. */

function PO_placeOrder_(token, items, requestId, delivery, note) {
  const s = PO_session_(token);
  const input = PO_input_(s, items, requestId, delivery, note);
  const out = PO_withLock_(() => {
    const data = PO_read_(s.client);
    const done = PO_done_(data, requestId);
    if (done) return { orderId: done };

    const day = data.mine.filter(r => PO_date_(r.v[11]) === input.delivery);
    const open = day.filter(r => PO_free_(data, r.v[1], input.delivery));
    const orderId = open.length ? open[open.length - 1].v[1] : PO_newId_();
    const old = open.filter(r => r.v[1] === orderId);

    const lines = old.map(PO_line_);
    input.lines.forEach(n => {
      const same = lines.filter(l => l.id === n.id && l.weight === n.weight)[0];
      if (!same) return lines.push(n);
      same.qty += n.qty;
      if (same.qty > 10000) PO_fail_('items');
      if (n.kg !== '') same.kg = Math.round((Number(same.kg || 0) + n.kg) * 1000) / 1000;
    });

    const first = old[0];
    const oldNote = first ? first.v[12] : '';
    const newNote = !input.note || input.note === oldNote ? oldNote : oldNote ? oldNote + ' | ' + input.note : input.note;
    PO_save_(data, s, orderId, lines, old, input.delivery, newNote, requestId);
    PO_erpPut_(data, s, orderId, lines, input.delivery);
    return { orderId: orderId, added: old.length > 0, mail: { lines: lines, delivery: input.delivery, note: newNote } };
  });
  if (out.mail) PO_notify_(out.added ? 'Comandă completată' : 'Comandă nouă', out.orderId, s, out.mail);
  return { orderId: out.orderId, added: !!out.added };
}

/** Înlocuiește conținutul (și eventual data) unei comenzi. */
function PO_updateOrder_(token, orderId, rev, items, requestId, delivery, note) {
  const s = PO_session_(token);
  const input = PO_input_(s, items, requestId, delivery, note);
  const out = PO_withLock_(() => {
    const data = PO_read_(s.client);
    if (PO_done_(data, requestId)) return {};
    const old = PO_editable_(data, orderId);
    if (old[0].v[14] !== String(rev)) PO_fail_('changed'); // modificată între timp
    // alta comandă DESCHISĂ pe aceeași dată = conflict (cele preluate nu contează)
    if (data.mine.some(r => r.v[1] !== orderId && PO_date_(r.v[11]) === input.delivery &&
        PO_free_(data, r.v[1], input.delivery))) PO_fail_('datebusy');
    PO_save_(data, s, orderId, input.lines, old, input.delivery, input.note, requestId);
    PO_erpPut_(data, s, orderId, input.lines, input.delivery);
    return { mail: input };
  });
  if (out.mail) PO_notify_('Comandă modificată', orderId, s, out.mail);
  return { orderId: orderId };
}

function PO_deleteOrder_(token, orderId) {
  const s = PO_session_(token);
  const deleted = PO_withLock_(() => {
    const data = PO_read_(s.client);
    if (!data.mine.some(r => r.v[1] === orderId)) return false; // deja ștearsă
    const rows = PO_editable_(data, orderId);
    PO_remove_(data.sheet, rows);
    PO_erpDel_(PO_erpOf_(data), orderId);
    return true;
  });
  if (deleted) PO_notify_('Comandă ȘTEARSĂ de client', orderId, s, { lines: [], delivery: '', note: '' });
  return { orderId: orderId };
}

function PO_input_(s, items, requestId, delivery, note) {
  if (!/^[\w-]{8,60}$/.test(String(requestId))) PO_fail_('fail');
  if (!Array.isArray(items) || !items.length || items.length > 300) PO_fail_('items');
  delivery = String(delivery || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(delivery) || delivery < PO_today_()) PO_fail_('date');
  const allowed = {};
  PO_allowed_(s.client).forEach(p => allowed[p.id] = p);
  const seen = {};
  const lines = items.map(it => {
    const p = allowed[String(it.id)];
    const qty = Number(it.qty);
    const weight = String(it.weight || '');
    const size = p && p.weights.filter(w => w.label === weight)[0];
    const key = JSON.stringify([it.id, weight]);
    const sizeOk = p && (p.doner ? !!size : weight === '');
    if (!sizeOk || seen[key] || !(qty > 0 && qty <= 10000 && Math.floor(qty) === qty)) PO_fail_('items');
    seen[key] = true;
    return { id: p.id, name: p.name, type: p.type, unit: p.unit, weight: weight, qty: qty,
      kg: size ? Math.round(size.kg * qty * 1000) / 1000 : '' };
  });
  return { lines: lines, delivery: delivery, note: String(note || '').slice(0, 500) };
}

function PO_withLock_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) PO_fail_('busy');
  try {
    const out = work();
    SpreadsheetApp.flush();
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** Rândurile clientului, cu numărul rândului din foaie. */
function PO_read_(client) {
  const sheet = PO_sheet_(PO_CFG.COMENZI, PO_COMENZI_HEAD);
  const mine = PO_norm_(client.name);
  return {
    sheet: sheet,
    client: client,
    erp: null,
    mine: sheet.getDataRange().getDisplayValues().map((v, i) => ({ row: i + 1, v: v }))
      .slice(1).filter(r => PO_norm_(r.v[2]) === mine)
  };
}

function PO_newId_() {
  return 'C' + Utilities.formatDate(new Date(), 'Europe/Bucharest', 'yyMMdd-HHmmss') + '-' +
    Utilities.getUuid().slice(0, 3).toUpperCase();
}

function PO_today_() {
  return Utilities.formatDate(new Date(), 'Europe/Bucharest', 'yyyy-MM-dd');
}

/** Data din foaie ca aaaa-ll-zz (acceptă și zz.ll.aaaa, dacă a fost scrisă manual). */
function PO_date_(v) {
  const m = String(v).trim().match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : String(v).trim();
}

/** Ca PO_date_, dar acceptă și obiecte Date (valori brute din foaie). */
function PO_day_(v) {
  return v instanceof Date ? Utilities.formatDate(v, PO_book_().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : PO_date_(v);
}

function PO_isOpen_(data, orderId) {
  return data.mine.filter(r => r.v[1] === orderId).every(r => PO_norm_(r.v[13]) === 'noua');
}

/** Comandă deschisă = status „Nouă” și încă nepreluată în sistem. */
function PO_free_(data, orderId, delivery) {
  return PO_isOpen_(data, orderId) && !PO_blocat_(PO_erpOf_(data), orderId, data.client.name, delivery);
}

function PO_editable_(data, orderId) {
  const rows = data.mine.filter(r => r.v[1] === orderId);
  if (!rows.length) PO_fail_('closed');
  const delivery = PO_date_(rows[0].v[11]);
  if (!(delivery >= PO_today_()) || !PO_free_(data, orderId, delivery)) PO_fail_('closed');
  return rows;
}

/** Aceeași cerere trimisă de două ori (internet slab) nu dublează cantitățile. */
function PO_done_(data, requestId) {
  const found = data.mine.filter(r => String(r.v[14]).split(' ').indexOf(requestId) >= 0)[0];
  return found ? found.v[1] : CacheService.getScriptCache().get('PO_req_' + requestId);
}

function PO_line_(r) {
  return { id: r.v[4], name: r.v[5], type: r.v[6], unit: r.v[7], weight: r.v[8], qty: Number(r.v[9]),
    kg: r.v[10] === '' ? '' : Number(String(r.v[10]).replace(',', '.')) };
}

/** Face loc pentru n rânduri noi (foaia nu poate scrie în afara rândurilor existente). */
function PO_room_(sheet, n) {
  const need = sheet.getLastRow() + n - sheet.getMaxRows();
  if (need > 0) sheet.insertRowsAfter(sheet.getMaxRows(), need);
}

/** Scrie întâi rândurile noi și abia apoi le șterge pe cele vechi. */
function PO_save_(data, s, orderId, lines, old, delivery, note, requestId) {
  const sheet = data.sheet;
  const created = old.length ? sheet.getRange(old[0].row, 1).getValue() : new Date();
  const revs = (old.length ? old[0].v[14] + ' ' : '') + requestId;
  const rows = lines.map(l => [created, orderId, PO_safe_(s.client.name), s.email, PO_safe_(l.id),
    PO_safe_(l.name), PO_safe_(l.type), PO_safe_(l.unit), l.weight, l.qty, l.kg,
    delivery, PO_safe_(note), 'Nouă', revs]);
  PO_room_(sheet, rows.length);
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, PO_COMENZI_HEAD.length);
  range.offset(0, 4, rows.length, 1).setNumberFormat('@');  // cod cu zerouri
  range.offset(0, 11, rows.length, 1).setNumberFormat('@'); // data livrării ca text
  range.setValues(rows);
  CacheService.getScriptCache().put('PO_req_' + requestId, orderId, 21600);
  PO_remove_(sheet, old);
}

function PO_remove_(sheet, rows) {
  if (!rows.length) return;
  // Sheets nu permite ștergerea tuturor rândurilor de sub antet
  if (sheet.getMaxRows() - rows.length <= 1) sheet.insertRowAfter(sheet.getMaxRows());
  rows.map(r => r.row).sort((a, b) => b - a).forEach(n => sheet.deleteRow(n));
}

function PO_notify_(what, orderId, s, order) {
  if (!PO_CFG.ADMIN_EMAIL) return;
  try {
    MailApp.sendEmail(PO_CFG.ADMIN_EMAIL, what + ' ' + orderId + ' - ' + s.client.name,
      order.lines.map(l => l.id + '  ' + l.name + ' ' + l.weight + '  x ' + l.qty).join('\n') +
      '\n\nLivrare: ' + (order.delivery || '-') + '\nObservații: ' + (order.note || '-'));
  } catch (e) { console.warn(e); } // comanda rămâne salvată
}

function PO_orders_(client) {
  const rows = PO_sheet_(PO_CFG.COMENZI, PO_COMENZI_HEAD).getDataRange().getDisplayValues().slice(1);
  const mine = PO_norm_(client.name);
  const ids = [], byId = {};
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (PO_norm_(r[2]) !== mine) continue;
    if (!byId[r[1]]) {
      ids.push(r[1]);
      byId[r[1]] = { id: r[1], date: r[0], delivery: PO_date_(r[11]), note: r[12], status: r[13], rev: r[14],
        editable: PO_date_(r[11]) >= PO_today_(), locked: false, items: [] };
    }
    if (PO_norm_(r[13]) !== 'noua') { byId[r[1]].editable = false; byId[r[1]].status = r[13]; }
    byId[r[1]].items.unshift({ id: r[4], name: r[5], weight: r[8], qty: Number(r[9]) });
  }
  // preluată în sistem (șofer ales sau scanare începută) = clientul nu mai poate modifica
  const erp = PO_erpMap_();
  const list = ids.map(id => byId[id]);
  list.forEach(o => {
    if (!PO_blocat_(erp, o.id, client.name, o.delivery)) return;
    o.locked = true;
    o.editable = false;
    if (PO_norm_(o.status) === 'noua') o.status = 'Preluată';
  });
  // cele mai noi date de livrare primele
  return list.sort((a, b) => b.delivery.localeCompare(a.delivery)).slice(0, 60);
}

/* ---------- Legătura cu foaia „Comenzi” a sistemului ---------- */

/** Foaia Comenzi și harta antetului; adaugă coloana „portal” dacă lipsește. */
function PO_erp_() {
  const sheet = PO_find_(PO_book_(), PO_CFG.ERP_COMENZI);
  if (!sheet) throw new Error('Lipseste foaia "' + PO_CFG.ERP_COMENZI + '" (comenzile din sistem). Verificati PO_CFG.SHEET_ID.');
  const head = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(h => String(h).trim());
  PO_ERP_COLS.forEach(c => {
    if (head.indexOf(c) < 0) { sheet.getRange(1, head.length + 1).setValue(c); head.push(c); }
  });
  return { sheet: sheet, head: head };
}

function PO_erpOf_(data) {
  return data.erp || (data.erp = PO_erpMap_());
}

/** Rândurile din Comenzi care vin din portal: { nrComandă: [{ row, sofer }] }. Citește doar 2 coloane. */
function PO_erpMap_() {
  const e = PO_erp_(), n = e.sheet.getLastRow() - 1, map = {};
  if (n > 0) {
    const ip = e.head.indexOf('portal') + 1, is = e.head.indexOf('sofer') + 1;
    const p = e.sheet.getRange(2, ip, n, 1).getValues();
    const s = e.sheet.getRange(2, is, n, 1).getValues();
    for (let i = 0; i < n; i++) {
      const id = String(p[i][0] || '').trim();
      if (id) (map[id] = map[id] || []).push({ row: i + 2, sofer: String(s[i][0] || '').trim() });
    }
  }
  return { e: e, map: map, scans: {} };
}

/** Comandă preluată: în sistem are un șofer ales (altul decât „null”) sau ieșirea a început. */
function PO_blocat_(erp, orderId, clientName, delivery) {
  const nul = PO_norm_(PO_CFG.SOFER_NECUNOSCUT);
  if ((erp.map[orderId] || []).some(r => r.sofer && PO_norm_(r.sofer) !== nul)) return true;
  return PO_scanat_(erp, clientName, delivery);
}

/** A început scanarea de ieșire pentru clientul acesta în ziua livrării (se verifică ultimele rânduri din Scanari). */
function PO_scanat_(erp, clientName, delivery) {
  if (delivery !== PO_today_()) return false; // scanări pot exista doar pentru azi
  const key = PO_norm_(clientName) + '|' + delivery;
  if (key in erp.scans) return erp.scans[key];
  let found = false;
  const sheet = PO_find_(PO_book_(), PO_CFG.ERP_SCANARI);
  if (sheet && sheet.getLastRow() > 1) {
    const head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const iD = head.indexOf('data'), iT = head.indexOf('tip'), iC = head.indexOf('client');
    if (iD >= 0 && iT >= 0 && iC >= 0) {
      const n = Math.min(PO_CFG.SCAN_RANDURI, sheet.getLastRow() - 1);
      const v = sheet.getRange(sheet.getLastRow() - n + 1, 1, n, head.length).getValues();
      found = v.some(r => PO_norm_(r[iT]) === 'iesire' && PO_norm_(r[iC]) === PO_norm_(clientName) && PO_day_(r[iD]) === delivery);
    }
  }
  return erp.scans[key] = found;
}

/** Unitatea de comandă din sistem: 'cutii' | 'kg' | 'doner <kg>' | 'burger <g> buc'. */
function PO_unit_(l) {
  const t = PO_norm_(l.type);
  const m = String(l.weight || '').match(/^(\d+(?:[.,]\d+)?)\s*(kg|g)$/i);
  if (m) {
    const n = Number(m[1].replace(',', '.')), gram = m[2].toLowerCase() === 'g';
    if (t === 'burger' || (t !== 'doner' && gram)) return 'burger ' + Math.round(gram ? n : n * 1000) + ' buc';
    return 'doner ' + (gram ? n / 1000 : n);
  }
  return t === 'kg' ? 'kg' : 'cutii';
}

/** Înlocuiește în Comenzi rândurile comenzii din portal (șofer „null”). Scrie întâi cele noi, apoi le șterge pe cele vechi. */
function PO_erpPut_(data, s, orderId, lines, delivery) {
  const erp = PO_erpOf_(data), e = erp.e, old = erp.map[orderId] || [];
  const base = Date.now().toString(36);
  const rows = lines.map((l, i) => {
    const o = { id: 'P' + base + i + Math.random().toString(36).slice(2, 5), data: delivery,
      client: PO_safe_(s.client.name), sofer: PO_CFG.SOFER_NECUNOSCUT, produs: PO_safe_(l.id),
      cantitate: l.qty, unitate: PO_unit_(l), portal: orderId };
    return e.head.map(h => o[h] === undefined ? '' : o[h]);
  });
  PO_room_(e.sheet, rows.length);
  const range = e.sheet.getRange(e.sheet.getLastRow() + 1, 1, rows.length, e.head.length);
  ['id', 'data', 'produs', 'unitate'].forEach(h => range.offset(0, e.head.indexOf(h), rows.length, 1).setNumberFormat('@'));
  range.setValues(rows);
  PO_remove_(e.sheet, old);
  PO_reactiveaza_(s.client.name);
}

/** Șterge din Comenzi rândurile unei comenzi din portal. */
function PO_erpDel_(erp, orderId) {
  PO_remove_(erp.e.sheet, erp.map[orderId] || []);
}

/** Un client „Inactiv” care comandă redevine „Activ” (ca la comenzile introduse în sistem). */
function PO_reactiveaza_(name) {
  const sheet = PO_find_(PO_book_(), PO_CFG.CLIENTI);
  if (!sheet) return;
  const v = sheet.getDataRange().getValues(), ia = v[0].map(PO_norm_).indexOf('activ');
  if (ia < 0) return;
  for (let i = 1; i < v.length; i++) {
    if (PO_norm_(v[i][1]) !== PO_norm_(name)) continue;
    if (PO_norm_(v[i][ia]) === 'inactiv') sheet.getRange(i + 1, ia + 1).setValue('Activ');
    break;
  }
}

/* ---------- Citirea tabelelor ---------- */

function PO_book_() {
  return PO_CFG.SHEET_ID ? SpreadsheetApp.openById(PO_CFG.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

/** Găsește foaia chiar dacă diferă literele mari/mici sau spațiile. */
function PO_find_(book, name) {
  return book.getSheetByName(name) ||
    book.getSheets().filter(s => PO_norm_(s.getName()) === PO_norm_(name))[0] || null;
}

function PO_rows_(name) {
  const book = PO_book_();
  const sheet = PO_find_(book, name);
  if (!sheet) {
    throw new Error('Lipseste foaia "' + name + '" in fisierul "' + book.getName() + '". Foi existente: ' +
      book.getSheets().map(s => '"' + s.getName() + '"').join(', ') + '. Verificati PO_CFG.SHEET_ID.');
  }
  return sheet.getDataRange().getDisplayValues();
}

function PO_sheet_(name, head) {
  const book = PO_book_();
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.appendRow(head);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Clienti: B = nume. Coloana de e-mail este găsită după antet (conține "mail"). */
function PO_clients_() {
  const rows = PO_rows_(PO_CFG.CLIENTI);
  const col = rows[0].map(PO_norm_).findIndex(h => h.indexOf('mail') >= 0);
  return rows.slice(1).filter(r => String(r[1]).trim()).map(r => ({
    name: String(r[1]).trim(),
    emails: String(col < 0 ? '' : r[col]).toLowerCase().split(/[\s,;]+/).filter(x => x.indexOf('@') > 0)
  }));
}

/** Un e-mail folosit de doi clienți diferiți este refuzat, ca să nu vadă datele altcuiva. */
function PO_clientByEmail_(email) {
  const found = PO_clients_().filter(c => c.emails.indexOf(email) >= 0);
  const names = found.map(c => PO_norm_(c.name));
  return found.length && names.every(n => n === names[0]) ? found[0] : null;
}

function PO_account_(email) {
  const rows = PO_sheet_(PO_CFG.CONTURI, PO_CONTURI_HEAD).getDataRange().getDisplayValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === email) return { row: i + 1, salt: rows[i][1], hash: rows[i][2] };
  }
  return null;
}

/** Produse: A = cod, B = produs, C = tip, D = UM. Opțional: coloana "Imagine". */
function PO_products_() {
  const rows = PO_rows_(PO_CFG.PRODUSE);
  const head = rows[0].map(PO_norm_);
  const img = head.indexOf('imagine');
  const doner = PO_sizes_(PO_CFG.DONER, false);
  const burger = PO_sizes_(PO_CFG.BURGER, true);
  const out = {};
  rows.slice(1).forEach(r => {
    const code = String(r[0]).trim();
    if (!code) return;
    const key = PO_norm_(code);
    const type = PO_norm_(r[2]);
    // un produs are dimensiuni dacă tipul o cere sau dacă apare codul în foaia de dimensiuni
    const source = type.indexOf('burger') >= 0 || burger.byCode[key] ? burger
      : /doner|shaorma|saorma|kebab/.test(type) || doner.byCode[key] ? doner : null;
    out[key] = {
      id: code, code: code, name: String(r[1]).trim(), type: String(r[2]).trim(), unit: String(r[3]).trim(),
      image: img >= 0 ? String(r[img]).trim() : '', doner: !!source,
      weights: source ? (source.byCode[key] || source.all) : []
    };
  });
  return out;
}

/**
 * Citește o foaie de dimensiuni. Coloana cu antet "Cod" (altfel A) = codul produsului;
 * greutățile sunt în coloanele cu antet kg / gram / gramaj / greutate / dimensiune
 * (dacă nu există astfel de antet: toate coloanele de după cod).
 * Foaie fără coduri (doar o listă de greutăți) = valabilă pentru toate produsele de acel tip.
 */
function PO_sizes_(name, defaultGrams) {
  const result = { byCode: {}, all: [] };
  const sheet = PO_find_(PO_book_(), name);
  if (!sheet) return result;
  const rows = sheet.getDataRange().getDisplayValues();
  const head = rows[0].map(PO_norm_);
  let codeCol = head.findIndex(h => /^cod/.test(h));
  const isWeight = h => /kg|gr|greutate|dimensi/.test(h);
  // listă simplă: fără antet "cod", iar prima coloană conține greutăți
  const global = codeCol < 0 && isWeight(head[0]);
  if (!global && codeCol < 0) codeCol = 0;
  let cols = head.map((h, i) => i).filter(i => i !== codeCol && isWeight(head[i]));
  if (!cols.length) cols = head.map((h, i) => i).filter(i => i > codeCol);
  const add = (list, w) => { if (!list.some(x => x.label === w.label)) list.push(w); };
  rows.slice(1).forEach(r => {
    const code = global ? '' : PO_norm_(r[codeCol]);
    if (!global && !code) return;
    const list = global ? result.all : (result.byCode[code] = result.byCode[code] || []);
    cols.forEach(c => {
      const re = /(\d+(?:[.,]\d+)?)\s*(kg|gr|g)?/gi;
      let m;
      while ((m = re.exec(String(r[c])))) {
        const n = Number(m[1].replace(',', '.'));
        let grams;
        if (m[2]) grams = m[2].toLowerCase() !== 'kg';
        else if (/kg/.test(head[c])) grams = false;
        else if (/gr|\(g\)|^g$/.test(head[c])) grams = true;
        else grams = defaultGrams;
        const kg = grams ? n / 1000 : n;
        if (kg > 0) add(list, { label: kg < 1 ? Math.round(kg * 1000) + ' g' : String(kg).replace('.', ',') + ' kg', kg: kg });
      }
    });
    list.sort((a, b) => a.kg - b.kg);
  });
  return result;
}

/** Numai produsele alocate clientului în ProduseClient (B = client, C = cod). */
function PO_allowed_(client) {
  const all = PO_products_();
  const mine = PO_norm_(client.name);
  const seen = {};
  return PO_rows_(PO_CFG.PRODUSE_CLIENT).slice(1)
    .filter(r => PO_norm_(r[1]) === mine)
    .map(r => all[PO_norm_(r[2])])
    .filter(p => p && !seen[p.id] && (seen[p.id] = true));
}

/* ---------- Utilitare ---------- */

function PO_norm_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim().toLowerCase();
}

function PO_email_(v) { return String(v || '').trim().toLowerCase(); }

function PO_safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
