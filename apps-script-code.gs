const SHEET_NAME = 'KV';

// Az admin belépéshez tartozó jelszót NEM ebben a fájlban tároljuk (mert ez a
// fájl publikus GitHub-repóban van), hanem az Apps Script projekt Script
// Properties beállításánál: Project Settings (fogaskerék ikon) → Script
// Properties → "Add script property" → kulcs: ADMIN_PASSWORD, érték: a jelszó.

function getSheet(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if(!sheet){
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['key','value','updated_at']);
  }
  return sheet;
}

function findRow(sheet, key){
  const data = sheet.getDataRange().getValues();
  for(let i=1;i<data.length;i++){
    if(data[i][0] === key) return i+1;
  }
  return -1;
}

function jsonOut(obj){
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getKvValue(sheet, key){
  const row = findRow(sheet, key);
  if(row === -1) return null;
  return sheet.getRange(row,2).getValue();
}

// ---------------------------------------------------------------------------
// ADATVÉDELEM ÉS JOGOSULTSÁG (2026-11-30)
// - Nyilvánosan (GET) csak az oldal megjelenítéséhez szükséges kulcsok olvashatók;
//   a foglalásokból csak a helyszámításhoz kellő mezők (név/email/telefon NEM),
//   a véleményekből csak a jóváhagyottak.
// - A teljes adatot (és a History-t) csak az admin kapja meg, jelszóval (POST).
// - Írni (key/value mentés) csak admin jelszóval lehet.
// - A vendégek foglalását / jelentkezését / véleményét / utalvány-rendelését a
//   szkript maga fűzi hozzá a listához (add-booking, append-item), ellenőrzés után.
// ---------------------------------------------------------------------------
var PUBLIC_KEYS = ['kostolo-esemenyek','kostolo-csomagok','kostolo-extrak','kostolo-idosavok',
  'kostolo-rolunk','kostolo-rolunk-en','kostolo-rolunk-kep','kostolo-galeria','kostolo-velemenyek','kostolo-foglalasok','kostolo-borok','kostolo-oldaltartalom'];
var GUEST_APPEND_KEYS = ['kostolo-erdeklodok','kostolo-utalvanyok','kostolo-velemenyek','kostolo-ajanlatkeresek','kostolo-hirlevel'];
var SITE_URL = 'https://vialtumwines.hu';
var PHOTO_FOLDER_NAME = 'Vialtum weboldal képek';
var BACKUP_FOLDER_NAME = 'Vialtum biztonsági mentések';
var BACKUPS_TO_KEEP = 12;

function L(lang, hu, en){ return lang === 'en' ? en : hu; }

// A kóstoló saját aloldalának címe: /kostolo/<cím-ékezetek-nélkül>-<dátum>
function eventSlug(ev){
  const base = String(ev.title || 'kostolo').toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60);
  return (base || 'kostolo') + '-' + ev.date;
}
var VOUCHER_VALID_MONTHS = 12;
var VOUCHER_MIN_AMOUNT = 5000;

function isAdmin(password){
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  return !!real && typeof password === 'string' && password === real;
}

function publicView(key, value){
  if(value === null || value === undefined || value === '') return value;
  try{
    if(key === 'kostolo-foglalasok'){
      return JSON.stringify(JSON.parse(value).map(function(b){
        return { id:b.id, eventId:b.eventId, eventDate:b.eventDate, letszam:b.letszam, idopont:b.idopont || null,
                 isPrivate:!!b.isPrivate, confirmed:!!b.confirmed, blocksWholeDay:!!b.blocksWholeDay };
      }));
    }
    if(key === 'kostolo-velemenyek'){
      return JSON.stringify(JSON.parse(value).filter(function(t){ return t.approved !== false; }).map(function(t){
        return { id:t.id, quote:t.quote, author:t.anonymous ? '' : t.author, anonymous:!!t.anonymous, ratings:t.ratings, approved:true };
      }));
    }
  }catch(err){
    return '[]';
  }
  return value;
}

function readKv(sheet, key){
  const row = findRow(sheet, key);
  if(row === -1) return {value:null, updated_at:null};
  const updatedAt = sheet.getRange(row,3).getValue();
  return {value: sheet.getRange(row,2).getValue(), updated_at: updatedAt ? String(updatedAt) : null};
}

// Írás History-naplóval + új updated_at (a kliens ütközés-védelme erre épül)
function writeKv(sheet, key, value){
  const row = findRow(sheet, key);
  const now = new Date().toISOString();
  if(row === -1){
    sheet.appendRow([key, value, now]);
  } else {
    logHistory(key, sheet.getRange(row,2).getValue(), value, now);
    sheet.getRange(row,2).setValue(value);
    sheet.getRange(row,3).setValue(now);
  }
  return now;
}

function doGet(e){
  const key = e.parameter.key;
  if(e.parameter.calendar){
    return ContentService.createTextOutput(buildCalendarFeed()).setMimeType(ContentService.MimeType.ICAL);
  }
  if(e.parameter.unsubscribe){
    return handleUnsubscribe(String(e.parameter.unsubscribe));
  }
  if(e.parameter.history){
    return jsonOut({error:'forbidden'});
  }
  if(!key){
    return jsonOut({error:'missing key'});
  }
  if(PUBLIC_KEYS.indexOf(key) === -1){
    return jsonOut({error:'forbidden'});
  }
  const kv = readKv(getSheet(), key);
  return jsonOut({value: publicView(key, kv.value), updated_at: kv.updated_at});
}

// A History munkalapról adott kulcshoz tartozó bejegyzéseket adja vissza
// (legújabb elöl), hogy egy véletlen felülírás után kézzel visszakereshető
// legyen egy korábbi állapot ?history=<kulcs> paraméterrel.
function getHistoryFor(key){
  try{
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hist = ss.getSheetByName('History');
    if(!hist) return [];
    const data = hist.getDataRange().getValues();
    const entries = [];
    for(let i=1;i<data.length;i++){
      if(data[i][1] === key){
        entries.push({timestamp: data[i][0], old_value: data[i][2], new_value: data[i][3]});
      }
    }
    entries.reverse();
    return entries;
  }catch(err){
    return [];
  }
}

// Ütközés-védelem: a kliens minden GET-nél megjegyzi a kapott updated_at-ot, és
// visszaküldi expected_updated_at-ként a következő mentésnél. Ha időközben más
// session már mentett (tehát a Sheet-ben lévő updated_at eltér az elvárttól),
// a mentést elutasítjuk ahelyett, hogy csendben felülírnánk a köztes változást
// (ez okozta korábban, hogy egy régebbi admin-fül mentése eltüntetett eseményeket).
//
// FONTOS: ha a kulcshoz már van mentett adat, az expected_updated_at KÖTELEZŐ —
// ha hiányzik (pl. mert egy még régebbi, e védelem előtti kódot futtató,
// napok/hetek óta nyitva hagyott admin-fül küldte a kérést), a mentést EZ IS
// ütközésként utasítja el, nem csak akkor, ha ténylegesen eltér az időbélyeg.
// E nélkül a szigorítás nélkül pont egy ilyen "néma" régi fül tudta kétszer is
// csendben felülírni/eltüntetni a friss adatokat (2026-07-28, 2026-07-29).
function doPost(e){
  let body;
  try{ body = JSON.parse(e.postData.contents); }catch(err){ return jsonOut({ok:false, error:'bad-request'}); }

  if(body.action === 'admin-login'){
    return handleAdminLogin(body.password);
  }
  if(body.action === 'add-booking'){
    return withLock(function(){ return handleAddBooking(body.booking); });
  }
  if(body.action === 'append-item'){
    return withLock(function(){ return handleAppendItem(body.key, body.item); });
  }
  if(body.action === 'admin-get'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    const kv = readKv(getSheet(), String(body.key || ''));
    return jsonOut({value: kv.value, updated_at: kv.updated_at});
  }
  if(body.action === 'admin-history'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return jsonOut({entries: getHistoryFor(String(body.key || ''))});
  }
  if(body.action === 'confirm-booking'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return withLock(function(){ return handleConfirmBooking(String(body.bookingId || ''), !!body.confirmed); });
  }
  if(body.action === 'send-payment-email'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return handleSendPaymentEmail(body.kind === 'voucher' ? 'voucher' : 'booking', String(body.id || ''), true);
  }
  if(body.action === 'upload-image'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return handleUploadImage(body);
  }
  if(body.action === 'upload-video'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return handleUploadVideo(body);
  }
  if(body.action === 'send-newsletter'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return handleSendNewsletter(String(body.subject || ''), String(body.text || ''), !!body.testOnly);
  }
  if(body.action === 'mail-quota'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return jsonOut({ok:true, remaining: MailApp.getRemainingDailyQuota()});
  }
  if(body.action === 'quiz-board'){
    return handleQuizBoard();
  }
  if(body.action === 'quiz-start'){
    return handleQuizStart();
  }
  if(body.action === 'quiz-submit'){
    return withLock(function(){ return handleQuizSubmit(body); });
  }
  if(body.action === 'quiz-admin'){
    if(!isAdmin(body.password)) return jsonOut({ok:false, error:'unauthorized'});
    return handleQuizAdmin(String(body.week || ''));
  }
  if(body.action === 'notify-new-booking'){
    // Régi oldalverzió hívhatja még: az értesítéseket mostantól a mentéskor
    // maga a szkript küldi, ezért ez már semmit nem csinál.
    return jsonOut({ok:true, skipped:true});
  }
  if(body.action){
    return jsonOut({ok:false, error:'unknown-action'});
  }

  // --- általános kulcs/érték mentés: CSAK adminnak ---
  if(!isAdmin(body.password)){
    return jsonOut({ok:false, error:'unauthorized'});
  }
  const key = body.key;
  if(!key || typeof key !== 'string'){
    return jsonOut({ok:false, error:'missing key'});
  }
  return withLock(function(){
    const sheet = getSheet();
    const row = findRow(sheet, key);
    if(row !== -1){
      const currentUpdatedAt = sheet.getRange(row,3).getValue();
      const currentUpdatedAtStr = currentUpdatedAt ? String(currentUpdatedAt) : '';
      const expected = body.expected_updated_at ? String(body.expected_updated_at) : '';
      if(expected !== currentUpdatedAtStr){
        return jsonOut({
          ok:false,
          error:'conflict',
          current_value: sheet.getRange(row,2).getValue(),
          current_updated_at: currentUpdatedAt ? String(currentUpdatedAt) : null
        });
      }
    }
    const now = writeKv(sheet, key, body.value);
    return jsonOut({ok:true, updated_at: now});
  });
}

// Egyszerre csak egy mentés futhat (két egyszerre érkező foglalás se írja felül egymást)
function withLock(fn){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(20000);
  }catch(err){
    return jsonOut({ok:false, error:'busy'});
  }
  try{
    return fn();
  }finally{
    lock.releaseLock();
  }
}

function cleanStr(v, max){
  if(v === null || v === undefined) return '';
  return String(v).trim().slice(0, max || 300);
}
function newId(prefix){
  return prefix + Date.now() + '_' + Math.random().toString(36).slice(2,7);
}
function todayISO(){
  return Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd');
}

// Vendég foglalása: a szkript ellenőrzi a helyet / időpontot, az árat és a
// címet a tárolt kóstolóból / csomagból veszi (nem a böngészőből), menti,
// majd kiküldi az értesítést és a visszaigazolást.
function handleAddBooking(input){
  if(!input || typeof input !== 'object') return jsonOut({ok:false, error:'invalid'});
  const sheet = getSheet();
  const eventsRaw = getKvValue(sheet, 'kostolo-esemenyek');
  const events = eventsRaw ? JSON.parse(eventsRaw) : [];
  const bookingsRaw = getKvValue(sheet, 'kostolo-foglalasok');
  const bookings = bookingsRaw ? JSON.parse(bookingsRaw) : [];

  const b = {
    id: newId('b_'),
    eventId: cleanStr(input.eventId, 120),
    eventDate: cleanStr(input.eventDate, 10),
    nev: cleanStr(input.nev, 120),
    telefon: cleanStr(input.telefon, 40),
    email: cleanStr(input.email, 160),
    cim: cleanStr(input.cim, 200),
    adoszam: cleanStr(input.adoszam, 40),
    letszam: Math.floor(Number(input.letszam)),
    voucherCode: cleanStr(input.voucherCode, 20).toUpperCase() || null,
    lang: input.lang === 'en' ? 'en' : 'hu',
    isPrivate: false,
    idopont: null,
    addons: [],
    confirmed: false,
    created: new Date().toISOString()
  };
  if(!b.eventId || !b.nev || !b.telefon || !b.cim || !/^\S+@\S+\.\S+$/.test(b.email)) return jsonOut({ok:false, error:'invalid'});
  if(!(b.letszam >= 1 && b.letszam <= 60)) return jsonOut({ok:false, error:'invalid'});

  let allowedAddons = [];
  if(b.eventId.indexOf('custom-') === 0){
    // egyéni csomag: custom-<dátum>-<csomag id>
    if(!/^\d{4}-\d{2}-\d{2}$/.test(b.eventDate) || b.eventId.indexOf('custom-' + b.eventDate + '-') !== 0) return jsonOut({ok:false, error:'invalid'});
    if(b.eventDate < todayISO()) return jsonOut({ok:false, error:'past'});
    const pkgId = b.eventId.slice(('custom-' + b.eventDate + '-').length);
    const pkgsRaw = getKvValue(sheet, 'kostolo-csomagok');
    const pkg = (pkgsRaw ? JSON.parse(pkgsRaw) : []).find(function(p){ return p.id === pkgId; });
    if(!pkg) return jsonOut({ok:false, error:'invalid'});
    if(events.some(function(e){ return e.date === b.eventDate; })) return jsonOut({ok:false, error:'slot-taken'});
    if(b.letszam < (pkg.minGroup || 1)) return jsonOut({ok:false, error:'invalid'});
    b.isPrivate = true;
    b.idopont = cleanStr(input.idopont, 5);
    if(!/^\d{2}:\d{2}$/.test(b.idopont)) return jsonOut({ok:false, error:'invalid'});
    const sameDay = bookings.filter(function(x){ return x.eventDate === b.eventDate; });
    const dayLocked = sameDay.some(function(x){ return x.confirmed && x.blocksWholeDay; });
    const slotTaken = sameDay.some(function(x){ return (x.isPrivate || String(x.eventId).indexOf('custom-') === 0) && x.idopont === b.idopont; });
    if(dayLocked || slotTaken) return jsonOut({ok:false, error:'slot-taken'});
    b.eventTitle = pkg.title + ' – Egyéni foglalás';
    b.price = Number(pkg.price) || 0;
    b.flatPrice = !!pkg.flatPrice;
    b.blocksWholeDay = !!pkg.blocksWholeDay;
    b.startTime = null;
    const extrasRaw = getKvValue(sheet, 'kostolo-extrak');
    allowedAddons = (extrasRaw ? JSON.parse(extrasRaw) : []).concat(pkg.options || []);
  } else {
    const ev = events.find(function(e){ return e.id === b.eventId; });
    if(!ev) return jsonOut({ok:false, error:'invalid'});
    if(ev.date < todayISO()) return jsonOut({ok:false, error:'past'});
    const taken = bookings.filter(function(x){ return x.eventId === ev.id; })
      .reduce(function(sum, x){ return sum + Number(x.letszam || 0); }, 0);
    if(ev.manualFull || b.letszam > Number(ev.capacity) - taken) return jsonOut({ok:false, error:'full'});
    b.eventTitle = ev.title;
    b.eventDate = ev.date;
    b.price = Number(ev.price) || 0;
    b.flatPrice = false;
    b.blocksWholeDay = false;
    b.startTime = ev.startTime || null;
  }

  // extrák: csak a valóban létező tételek, a tárolt áron
  (Array.isArray(input.addons) ? input.addons : []).forEach(function(a){
    const label = cleanStr(a && a.label, 120);
    const known = allowedAddons.find(function(x){ return x && x.label === label; });
    if(known) b.addons.push({label: known.label, price: Number(known.price) || 0});
  });

  bookings.push(b);
  writeKv(sheet, 'kostolo-foglalasok', JSON.stringify(bookings));
  try{ handleNotifyNewBooking(b.id); }catch(err){ /* a foglalás ettől még sikeres */ }
  return jsonOut({ok:true, id:b.id});
}

// Vendég jelentkezése (várólista/érdeklődés), utalvány-rendelése vagy véleménye
function handleAppendItem(key, input){
  if(GUEST_APPEND_KEYS.indexOf(key) === -1 || !input || typeof input !== 'object') return jsonOut({ok:false, error:'invalid'});
  const sheet = getSheet();
  let item;
  if(key === 'kostolo-erdeklodok'){
    const eventsRaw = getKvValue(sheet, 'kostolo-esemenyek');
    const ev = (eventsRaw ? JSON.parse(eventsRaw) : []).find(function(e){ return e.id === input.eventId; });
    if(!ev) return jsonOut({ok:false, error:'invalid'});
    item = {
      id: newId('i_'), kind: input.kind === 'waitlist' ? 'waitlist' : 'newdate',
      eventId: ev.id, eventTitle: ev.title, eventDate: ev.date,
      nev: cleanStr(input.nev, 120), email: cleanStr(input.email, 160), telefon: cleanStr(input.telefon, 40),
      letszam: Math.max(1, Math.min(20, Math.floor(Number(input.letszam) || 1))),
      created: new Date().toISOString()
    };
    if(!item.nev || !/^\S+@\S+\.\S+$/.test(item.email)) return jsonOut({ok:false, error:'invalid'});
  } else if(key === 'kostolo-utalvanyok'){
    const amount = Math.round(Number(input.amount));
    if(!(amount >= VOUCHER_MIN_AMOUNT && amount <= 1000000)) return jsonOut({ok:false, error:'invalid'});
    const valid = new Date(); valid.setMonth(valid.getMonth() + VOUCHER_VALID_MONTHS);
    item = {
      id: newId('v_'), code: generateVoucherCode(sheet), amount: amount,
      recipient: cleanStr(input.recipient, 120), message: cleanStr(input.message, 160),
      delivery: input.delivery === 'personal' ? 'personal' : 'email',
      nev: cleanStr(input.nev, 120), email: cleanStr(input.email, 160), telefon: cleanStr(input.telefon, 40), cim: cleanStr(input.cim, 200),
      created: new Date().toISOString(),
      validUntil: Utilities.formatDate(valid, 'Europe/Budapest', 'yyyy-MM-dd'),
      paid: false, redeemed: false
    };
    if(!item.recipient || !item.nev || !item.telefon || !item.cim || !/^\S+@\S+\.\S+$/.test(item.email)) return jsonOut({ok:false, error:'invalid'});
  } else if(key === 'kostolo-ajanlatkeresek'){
    const types = ['ceges','szuletesnap','ballagas','pinceberles','privat','bor','egyeb'];
    item = {
      id: newId('q_'),
      type: types.indexOf(input.type) !== -1 ? input.type : 'egyeb',
      nev: cleanStr(input.nev, 120), ceg: cleanStr(input.ceg, 120),
      email: cleanStr(input.email, 160), telefon: cleanStr(input.telefon, 40),
      datum: cleanStr(input.datum, 40), letszam: cleanStr(input.letszam, 10),
      igenyek: (Array.isArray(input.igenyek) ? input.igenyek : []).slice(0, 10).map(function(x){ return cleanStr(x, 60); }),
      bor: cleanStr(input.bor, 120), mennyiseg: cleanStr(input.mennyiseg, 40),
      uzenet: cleanStr(input.uzenet, 2000),
      lang: input.lang === 'en' ? 'en' : 'hu',
      status: 'uj', created: new Date().toISOString()
    };
    if(!item.nev || !/^\S+@\S+\.\S+$/.test(item.email)) return jsonOut({ok:false, error:'invalid'});
  } else if(key === 'kostolo-hirlevel'){
    const email = cleanStr(input.email, 160).toLowerCase();
    if(!/^\S+@\S+\.\S+$/.test(email)) return jsonOut({ok:false, error:'invalid'});
    const rawList = getKvValue(sheet, key);
    const subs = rawList ? JSON.parse(rawList) : [];
    if(subs.some(function(x){ return x.email === email; })) return jsonOut({ok:true, id:'exists'});
    item = {
      id: newId('n_'), email: email, nev: cleanStr(input.nev, 120),
      lang: input.lang === 'en' ? 'en' : 'hu',
      token: Utilities.getUuid().replace(/-/g, ''), created: new Date().toISOString()
    };
  } else {
    const ratings = {};
    const r = input.ratings || {};
    Object.keys(r).slice(0, 10).forEach(function(k){ const n = Math.round(Number(r[k])); if(n >= 1 && n <= 5) ratings[cleanStr(k, 30)] = n; });
    item = {
      id: newId('testi_'), quote: cleanStr(input.quote, 2000), author: cleanStr(input.author, 120),
      anonymous: !!input.anonymous, ratings: ratings, approved: false, created: new Date().toISOString()
    };
    if(!item.quote || (!item.anonymous && !item.author)) return jsonOut({ok:false, error:'invalid'});
  }

  const raw = getKvValue(sheet, key);
  const list = raw ? JSON.parse(raw) : [];
  list.push(item);
  writeKv(sheet, key, JSON.stringify(list));
  try{
    if(key === 'kostolo-erdeklodok') handleNotifyInterest(item.id);
    if(key === 'kostolo-utalvanyok') handleNotifyVoucher(item.id);
    if(key === 'kostolo-ajanlatkeresek') handleNotifyQuote(item);
  }catch(err){ /* a mentés ettől még sikeres */ }
  return jsonOut({ok:true, id:item.id});
}

function generateVoucherCode(sheet){
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const raw = getKvValue(sheet, 'kostolo-utalvanyok');
  const existing = (raw ? JSON.parse(raw) : []).map(function(v){ return v.code; });
  for(let tries = 0; tries < 20; tries++){
    let c = 'VP-';
    for(let i = 0; i < 6; i++) c += chars[Math.floor(Math.random() * chars.length)];
    if(existing.indexOf(c) === -1) return c;
  }
  return 'VP-' + Date.now().toString(36).toUpperCase().slice(-6);
}

// Minden felülírás előtt elmenti a régi értéket egy külön "History" munkalapra,
// hogy egy jövőbeli véletlen/ütközéses felülírás esetén vissza lehessen keresni
// és kézzel visszaállítani a korábbi állapotot. Ha a naplózás elhasal, a mentést
// nem akasztja meg.
function logHistory(key, oldValue, newValue, timestamp){
  try{
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hist = ss.getSheetByName('History');
    if(!hist){
      hist = ss.insertSheet('History');
      hist.appendRow(['timestamp','key','old_value','new_value']);
    }
    hist.appendRow([timestamp, key, oldValue, newValue]);
  }catch(err){
    // szándékosan elnyelve, a mentés a napló nélkül is menjen át
  }
}

function handleAdminLogin(password){
  const props = PropertiesService.getScriptProperties();
  const realPassword = props.getProperty('ADMIN_PASSWORD');
  if(!realPassword){
    return jsonOut({ok:false, error:'not-configured'});
  }
  if(password !== realPassword){
    return jsonOut({ok:false, error:'wrong-password'});
  }
  return jsonOut({ok:true});
}

function handleNotifyNewBooking(bookingId){
  try{
    const sheet = getSheet();

    const settingsRaw = getKvValue(sheet, 'kostolo-ertesites-beallitasok');
    const settings = settingsRaw ? JSON.parse(settingsRaw) : {};

    const bookingsRaw = getKvValue(sheet, 'kostolo-foglalasok');
    const bookings = bookingsRaw ? JSON.parse(bookingsRaw) : [];
    const booking = bookings.find(function(b){ return b.id === bookingId; });
    if(!booking){
      return jsonOut({ok:false, error:'booking-not-found'});
    }

    // 1) értesítés nektek
    if(settings.enabled && settings.email){
      const subject = 'Új foglalás – ' + booking.eventTitle + ' (' + booking.eventDate + ')';
      const lines = [
        'Új foglalás érkezett a weboldalról:',
        '',
        'Kóstoló/csomag: ' + booking.eventTitle,
        'Dátum: ' + booking.eventDate + (booking.idopont ? ', ' + booking.idopont : ''),
        'Név: ' + booking.nev,
        'Telefon: ' + booking.telefon,
        'Email: ' + booking.email,
        'Létszám: ' + booking.letszam + ' fő'
      ];
      if(booking.voucherCode){
        lines.push('Ajándékutalvány kód: ' + booking.voucherCode);
      }
      if(booking.addons && booking.addons.length){
        lines.push('Extrák: ' + booking.addons.map(function(a){ return a.label; }).join(', '));
      }
      MailApp.sendEmail(settings.email, subject, lines.join('\n'));
    }

    // 2) visszaigazolás a vendégnek (alapból bekapcsolva; foglalásonként csak egyszer)
    if(settings.guestConfirmEnabled !== false && booking.email){
      const logRaw = getKvValue(sheet, 'kostolo-visszaigazolas-log');
      const sentLog = logRaw ? JSON.parse(logRaw) : [];
      if(sentLog.indexOf(booking.id) === -1){
        const eventsRaw = getKvValue(sheet, 'kostolo-esemenyek');
        const events = eventsRaw ? JSON.parse(eventsRaw) : [];
        const ev = events.find(function(e){ return e.id === booking.eventId; }) || null;
        MailApp.sendEmail({
          to: booking.email,
          subject: L(booking.lang, 'Foglalás rögzítve – ', 'Booking received – ') + booking.eventTitle + ' (' + dateText(booking.eventDate, booking.lang) + ')',
          body: guestConfirmationBody(booking, ev),
          name: 'Vialtum Pince',
          replyTo: settings.email || 'vialtumwines@gmail.com'
        });
        sentLog.push(booking.id);
        setKvValueRaw(sheet, 'kostolo-visszaigazolas-log', JSON.stringify(sentLog));
      }
    }
    return jsonOut({ok:true});
  }catch(e){
    return jsonOut({ok:false, error:'send-failed'});
  }
}

var VENUE_MAPS_URL = 'https://www.google.com/maps/place/VIALTUM+PINCE/@46.814408,18.9194054,17z';

function huDateText(iso){
  return dateText(iso, 'hu');
}
var EN_MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
var EN_DAYS = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
function dateText(iso, lang){
  const p = String(iso).split('-');
  const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  if(lang === 'en') return EN_DAYS[d.getDay()] + ', ' + Number(p[2]) + ' ' + EN_MONTHS[d.getMonth()] + ' ' + p[0];
  return p[0] + '. ' + HU_MONTHS[d.getMonth()] + ' ' + Number(p[2]) + '. (' + HU_DAYS[d.getDay()] + ')';
}
function fmtFt(n){
  return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' Ft';
}
function googleCalendarLink(title, iso, time){
  const ymd = String(iso).replace(/-/g, '');
  let dates;
  if(time){
    const hm = time.split(':');
    const startH = Number(hm[0]), startM = Number(hm[1] || 0);
    const endH = startH + 3;
    const pad = function(n){ return (n < 10 ? '0' : '') + n; };
    dates = ymd + 'T' + pad(startH) + pad(startM) + '00/' + ymd + 'T' + pad(Math.min(endH, 23)) + pad(endH > 23 ? 59 : startM) + '00';
  } else {
    const p = String(iso).split('-');
    const next = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + 1);
    dates = ymd + '/' + Utilities.formatDate(next, 'Europe/Budapest', 'yyyyMMdd');
  }
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE'
    + '&text=' + encodeURIComponent(title + ' – Vialtum Pince')
    + '&dates=' + dates
    + '&location=' + encodeURIComponent('Vialtum Pince, Dunaföldvár')
    + '&details=' + encodeURIComponent('Útvonal: ' + VENUE_MAPS_URL)
    + '&ctz=Europe/Budapest';
}

function guestConfirmationBody(b, ev){
  const lang = b.lang;
  const time = b.idopont || (ev && ev.startTime) || b.startTime || '';
  const total = bookingTotal(b, ev);
  const addons = b.addons || [];
  const lines = [
    L(lang, 'Kedves ' + b.nev + '!', 'Dear ' + b.nev + ','),
    '',
    L(lang, 'Köszönjük a foglalásodat, megkaptuk! A részletek:', 'Thank you for your booking — we have received it. The details:'),
    '',
    L(lang, 'Kóstoló: ', 'Tasting: ') + b.eventTitle,
    L(lang, 'Időpont: ', 'Date: ') + dateText(b.eventDate, lang) + (time ? ', ' + time : ''),
    L(lang, 'Létszám: ', 'Guests: ') + b.letszam + L(lang, ' fő', '')
  ];
  if(addons.length){
    lines.push(L(lang, 'Extrák: ', 'Extras: ') + addons.map(function(a){ return a.label + (a.price ? ' (+' + fmtFt(a.price) + ')' : ''); }).join(', '));
  }
  if(total !== null){
    lines.push(L(lang, 'Fizetendő összesen: ', 'Total to pay: ') + fmtFt(total) + (b.voucherCode ? L(lang, ' (ajándékutalvány nélkül számolva)', ' (before gift voucher)') : ''));
  }
  if(b.voucherCode){
    lines.push(L(lang, 'Megadott ajándékutalvány: ', 'Gift voucher code: ') + b.voucherCode);
  }
  lines.push('');
  if(ev && ev.paymentLink){
    lines.push(L(lang, 'A hely véglegesítéséhez kérjük, fizesd be a részvételi díjat itt:', 'To confirm your place, please pay the fee here:'));
    lines.push(ev.paymentLink);
  } else {
    lines.push(L(lang, 'A fizetési tudnivalókat hamarosan külön emailben küldjük. A foglalás a részvételi díj beérkezése után válik véglegessé.',
                       'We will send the payment details in a separate email shortly. Your booking is final once the fee has arrived.'));
  }
  lines.push('');
  lines.push(L(lang, 'Mentsd el a naptáradba: ', 'Add it to your calendar: ') + googleCalendarLink(b.eventTitle, b.eventDate, time));
  lines.push(L(lang, 'Helyszín: Vialtum Pince, Dunaföldvár — útvonal: ', 'Venue: Vialtum Pince, Dunaföldvár, Hungary — directions: ') + VENUE_MAPS_URL);
  lines.push('');
  lines.push(L(lang, 'Kérdésed van, vagy változott valami? Válaszolj erre az emailre, vagy hívj minket:', 'Questions or changes? Just reply to this email or call us:'));
  contactLines().forEach(function(l){ lines.push(l); });
  lines.push('');
  lines.push(L(lang, 'Általános Szerződési Feltételek: ', 'Terms and conditions: ') + SITE_URL + '/#aszf');
  lines.push('');
  lines.push(L(lang, 'Várunk szeretettel!', 'We look forward to seeing you!'));
  lines.push('Vialtum Pince');
  return lines.join('\n');
}

// Fizetendő összeg (ugyanúgy, mint az admin felületen)
function bookingTotal(b, ev){
  const price = (typeof b.price === 'number') ? b.price : (ev ? Number(ev.price) : null);
  if(price === null || isNaN(price)) return null;
  const addonsTotal = (b.addons || []).reduce(function(s, a){ return s + (Number(a.price) || 0); }, 0);
  return b.flatPrice ? price + addonsTotal : price * Number(b.letszam) + addonsTotal;
}


/* ---------- Értesítés: érdeklődő / várólista, utalvány-rendelés ---------- */
function getAdminNotifySettings(sheet){
  const raw = getKvValue(sheet, 'kostolo-ertesites-beallitasok');
  const settings = raw ? JSON.parse(raw) : null;
  if(!settings || !settings.enabled || !settings.email) return null;
  return settings;
}

function findInList(sheet, key, id){
  const raw = getKvValue(sheet, key);
  const list = raw ? JSON.parse(raw) : [];
  return list.find(function(x){ return x.id === id; }) || null;
}

function handleNotifyInterest(itemId){
  try{
    const sheet = getSheet();
    const settings = getAdminNotifySettings(sheet);
    if(!settings) return jsonOut({ok:true, skipped:true});
    const item = findInList(sheet, 'kostolo-erdeklodok', itemId);
    if(!item) return jsonOut({ok:false, error:'not-found'});
    const isWait = item.kind === 'waitlist';
    const subject = (isWait ? 'Várólista – ' : 'Érdeklődő új időpontra – ') + item.eventTitle + ' (' + item.eventDate + ')';
    const lines = [
      isWait ? 'Valaki feliratkozott a várólistára (betelt kóstoló):' : 'Valakit érdekelne egy újabb időpont:',
      '',
      'Kóstoló: ' + item.eventTitle + ' (' + item.eventDate + ')',
      'Név: ' + item.nev,
      'Email: ' + item.email,
      'Telefon: ' + (item.telefon || '–'),
      'Létszám: ' + item.letszam + ' fő',
      '',
      'Az összes jelentkező: weboldal → Admin → Érdeklődők fül.'
    ];
    MailApp.sendEmail(settings.email, subject, lines.join('\n'));
    return jsonOut({ok:true});
  }catch(e){
    return jsonOut({ok:false, error:'send-failed'});
  }
}

function handleNotifyVoucher(itemId){
  try{
    const sheet = getSheet();
    const settings = getAdminNotifySettings(sheet);
    if(!settings) return jsonOut({ok:true, skipped:true});
    const v = findInList(sheet, 'kostolo-utalvanyok', itemId);
    if(!v) return jsonOut({ok:false, error:'not-found'});
    const subject = 'Új ajándékutalvány-rendelés – ' + v.amount + ' Ft (' + v.recipient + ')';
    const lines = [
      'Új ajándékutalvány-rendelés érkezett a weboldalról:',
      '',
      'Összeg: ' + v.amount + ' Ft',
      'Kinek: ' + v.recipient,
      'Üzenet: ' + (v.message || '–'),
      'Átvétel: ' + (v.delivery === 'personal' ? 'személyesen a pincében' : 'emailben'),
      'Vevő: ' + v.nev,
      'Email: ' + v.email,
      'Telefon: ' + v.telefon,
      'Számlázási cím: ' + v.cim,
      'Kód: ' + v.code,
      '',
      'Teendő: weboldal → Admin → Utalványok fül → "Fizetési adatok küldése".'
    ];
    MailApp.sendEmail(settings.email, subject, lines.join('\n'));
    return jsonOut({ok:true});
  }catch(e){
    return jsonOut({ok:false, error:'send-failed'});
  }
}

/* ---------- Emlékeztető email a vendégeknek a kóstoló előtti napon ---------- */
// Időzített trigger futtatja naponta egyszer (ld. installReminderTrigger).
// Az elküldött foglalás-azonosítókat külön kulcsban (kostolo-emlekezteto-log)
// tartjuk nyilván, így egy foglalás sosem kap két emlékeztetőt, és a
// foglalások listáját (amit az admin is szerkeszt) nem kell módosítani.
var HU_MONTHS = ['január','február','március','április','május','június','július','augusztus','szeptember','október','november','december'];
var HU_DAYS = ['vasárnap','hétfő','kedd','szerda','csütörtök','péntek','szombat'];

function sendDailyReminders(){
  try{ quizWeeklyJob(); }catch(err){ /* a kvíz hibája ne állítsa meg az emlékeztetőket */ }
  const sheet = getSheet();
  const settingsRaw = getKvValue(sheet, 'kostolo-ertesites-beallitasok');
  const settings = settingsRaw ? JSON.parse(settingsRaw) : {};
  if(settings.reviewRequestEnabled) sendReviewRequests(sheet, settings);
  if(!settings.reminderEnabled) return;

  const tz = 'Europe/Budapest';
  const tomorrow = Utilities.formatDate(new Date(Date.now() + 24*3600*1000), tz, 'yyyy-MM-dd');

  const bookingsRaw = getKvValue(sheet, 'kostolo-foglalasok');
  const bookings = bookingsRaw ? JSON.parse(bookingsRaw) : [];
  const eventsRaw = getKvValue(sheet, 'kostolo-esemenyek');
  const events = eventsRaw ? JSON.parse(eventsRaw) : [];
  const logRaw = getKvValue(sheet, 'kostolo-emlekezteto-log');
  const sentLog = logRaw ? JSON.parse(logRaw) : [];


  let sentCount = 0;
  bookings.forEach(function(b){
    if(b.eventDate !== tomorrow || !b.email || sentLog.indexOf(b.id) !== -1) return;
    const ev = events.find(function(e){ return e.id === b.eventId; });
    const time = b.idopont || (ev && ev.startTime) || b.startTime || '';
    const lang = b.lang;
    const body = [
      L(lang, 'Kedves ' + b.nev + '!', 'Dear ' + b.nev + ','),
      '',
      L(lang, 'Szeretettel emlékeztetünk, hogy holnap vár a(z) „' + b.eventTitle + '” a Vialtum Pincében.',
              'A friendly reminder: "' + b.eventTitle + '" at Vialtum Pince is tomorrow.'),
      '',
      L(lang, 'Időpont: ', 'Date: ') + dateText(tomorrow, lang) + (time ? ', ' + time : ''),
      L(lang, 'Létszám: ', 'Guests: ') + b.letszam + L(lang, ' fő', ''),
      L(lang, 'Helyszín: Vialtum Pince, Dunaföldvár', 'Venue: Vialtum Pince, Dunaföldvár, Hungary'),
      L(lang, 'Útvonal: ', 'Directions: ') + VENUE_MAPS_URL,
      '',
      L(lang, 'Ha bármi közbejött, kérjük, jelezd nekünk minél előbb:', 'If anything has changed, please let us know as soon as possible:'),
    ].concat(contactLines()).concat([
      siteContacts().email,
      '',
      L(lang, 'Várunk szeretettel!', 'See you tomorrow!'),
      'Vialtum Pince'
    ]).join('\n');
    try{
      MailApp.sendEmail({
        to: b.email,
        subject: L(lang, 'Holnap találkozunk – ', 'See you tomorrow – ') + b.eventTitle,
        body: body,
        name: 'Vialtum Pince',
        replyTo: settings.email || 'vialtumwines@gmail.com'
      });
      sentLog.push(b.id);
      sentCount++;
    }catch(err){
      // ha egy cím hibás, a többieknek attól még menjen ki
    }
  });

  if(sentCount > 0){
    setKvValueRaw(sheet, 'kostolo-emlekezteto-log', JSON.stringify(sentLog));
  }
}

// Közvetlen írás (ütközés-ellenőrzés nélkül) — csak a szkript saját,
// vendégek/admin által nem szerkesztett kulcsaihoz használjuk.
function setKvValueRaw(sheet, key, value){
  const row = findRow(sheet, key);
  const now = new Date().toISOString();
  if(row === -1){
    sheet.appendRow([key, value, now]);
  } else {
    sheet.getRange(row,2).setValue(value);
    sheet.getRange(row,3).setValue(now);
  }
}

// EGYSZER kell lefuttatni a szerkesztőből (Run gomb): beállítja, hogy a
// sendDailyReminders minden reggel 9 körül automatikusan fusson.
function installReminderTrigger(){
  installTriggers();
}

// EGYSZER kell lefuttatni a szerkesztőből (Run gomb): beállítja a napi
// emlékeztetőt (reggel 9) és a heti biztonsági mentést (hétfő hajnal 3).
function installTriggers(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    const fn = t.getHandlerFunction();
    if(fn === 'sendDailyReminders' || fn === 'weeklyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyReminders').timeBased().everyDays(1).atHour(9).inTimezone('Europe/Budapest').create();
  ScriptApp.newTrigger('weeklyBackup').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).inTimezone('Europe/Budapest').create();
}

// Kóstoló utáni napon: rövid köszönő email egy "Írj véleményt" linkkel.
// Egy email-cím naponta csak egy levelet kap, és foglalásonként csak egyszer megy ki.
function sendReviewRequests(sheet, settings){
  const tz = 'Europe/Budapest';
  const yesterday = Utilities.formatDate(new Date(Date.now() - 24*3600*1000), tz, 'yyyy-MM-dd');
  const bookingsRaw = getKvValue(sheet, 'kostolo-foglalasok');
  const bookings = bookingsRaw ? JSON.parse(bookingsRaw) : [];
  const logRaw = getKvValue(sheet, 'kostolo-velemenykeres-log');
  const sentLog = logRaw ? JSON.parse(logRaw) : [];
  const emailedToday = {};
  let changed = false;

  bookings.forEach(function(b){
    if(b.eventDate !== yesterday || !b.email || sentLog.indexOf(b.id) !== -1) return;
    sentLog.push(b.id); changed = true;
    const key = String(b.email).toLowerCase();
    if(emailedToday[key]) return;
    emailedToday[key] = true;
    const lang = b.lang;
    const body = [
      L(lang, 'Kedves ' + b.nev + '!', 'Dear ' + b.nev + ','),
      '',
      L(lang, 'Nagyon köszönjük, hogy tegnap velünk tartottál a(z) „' + b.eventTitle + '” alkalmával!',
              'Thank you so much for joining us yesterday at "' + b.eventTitle + '"!'),
      '',
      L(lang, 'Sokat segítene nekünk, ha egy percben megírnád, hogy érezted magad — a véleményed a weboldalunkon is megjelenhet (névvel vagy névtelenül, ahogy szeretnéd):',
              'It would mean a lot if you could take a minute to tell us how you enjoyed it — your review may appear on our website (with your name or anonymously):'),
      SITE_URL + (lang === 'en' ? '/?lang=en' : '/') + '#irj-velemenyt',
      '',
      L(lang, 'Ha készítettél fotót, jelölj meg minket Instagramon: @vialtumwines', 'If you took photos, tag us on Instagram: @vialtumwines'),
      L(lang, 'A következő kóstolóinkat itt találod: ', 'Our upcoming tastings: ') + SITE_URL + '/#kostolok',
      '',
      L(lang, 'Reméljük, hamarosan újra találkozunk!', 'We hope to see you again soon!'),
      L(lang, 'Gallai József és Adrián', 'József and Adrián Gallai'),
      'Vialtum Pince'
    ].join('\n');
    try{
      MailApp.sendEmail({
        to: b.email,
        subject: L(lang, 'Köszönjük, hogy nálunk jártál! 🍷', 'Thank you for visiting us! 🍷'),
        body: body,
        name: 'Vialtum Pince',
        replyTo: settings.email || 'vialtumwines@gmail.com'
      });
    }catch(err){ /* egy hibás cím ne állítsa meg a többit */ }
  });

  if(changed) setKvValueRaw(sheet, 'kostolo-velemenykeres-log', JSON.stringify(sentLog));
}


/* ======================================================================
   AUTOMATIKUS FIZETÉSI EMAIL
   A bankadatokat az admin az "Értesítések" fülön adja meg
   (kostolo-fizetesi-adatok kulcs, csak adminnak olvasható).
   ====================================================================== */
function getPaymentSettings(sheet){
  const raw = getKvValue(sheet, 'kostolo-fizetesi-adatok');
  const ps = raw ? JSON.parse(raw) : {};
  return {
    name: cleanStr(ps.name, 120), account: cleanStr(ps.account, 60),
    deadlineDays: Math.max(1, Math.min(30, Number(ps.deadlineDays) || 5)),
    autoEmail: ps.autoEmail !== false
  };
}

function handleConfirmBooking(bookingId, confirmed){
  const sheet = getSheet();
  const raw = getKvValue(sheet, 'kostolo-foglalasok');
  const bookings = raw ? JSON.parse(raw) : [];
  const b = bookings.find(function(x){ return x.id === bookingId; });
  if(!b) return jsonOut({ok:false, error:'not-found'});
  b.confirmed = confirmed;
  const updatedAt = writeKv(sheet, 'kostolo-foglalasok', JSON.stringify(bookings));
  let emailSent = false, emailError = null;
  if(confirmed){
    const ps = getPaymentSettings(sheet);
    if(ps.autoEmail){
      const r = sendPaymentEmailInternal(sheet, 'booking', b, false);
      emailSent = r.sent; emailError = r.error || null;
    }
  }
  return jsonOut({ok:true, updated_at: updatedAt, emailSent: emailSent, emailError: emailError});
}

function handleSendPaymentEmail(kind, id, force){
  const sheet = getSheet();
  const key = kind === 'voucher' ? 'kostolo-utalvanyok' : 'kostolo-foglalasok';
  const raw = getKvValue(sheet, key);
  const item = (raw ? JSON.parse(raw) : []).find(function(x){ return x.id === id; });
  if(!item) return jsonOut({ok:false, error:'not-found'});
  const r = sendPaymentEmailInternal(sheet, kind, item, force);
  return jsonOut({ok: r.sent, error: r.error || null});
}

// Egy tételhez a fizetési email csak egyszer megy ki automatikusan;
// az admin "Fizetési adatok küldése" gombja (force) újra elküldheti.
function sendPaymentEmailInternal(sheet, kind, item, force){
  const ps = getPaymentSettings(sheet);
  if(!ps.name || !ps.account) return {sent:false, error:'no-bank-details'};
  if(!item.email) return {sent:false, error:'no-email'};
  const logRaw = getKvValue(sheet, 'kostolo-fizetesi-email-log');
  const log = logRaw ? JSON.parse(logRaw) : [];
  if(!force && log.indexOf(item.id) !== -1) return {sent:false, error:'already-sent'};

  const lang = item.lang;
  let amount, reference, subject, intro;
  if(kind === 'voucher'){
    amount = Number(item.amount);
    reference = 'Utalvány ' + item.code;
    subject = L(lang, 'Ajándékutalvány – fizetési adatok', 'Gift voucher – payment details');
    intro = L(lang,
      'Köszönjük, hogy a Vialtum Pince ajándékutalványát választottad (' + fmtFt(amount) + ', ' + item.recipient + ' részére). Kérjük, utald át az összeget az alábbi adatokra:',
      'Thank you for choosing a Vialtum Pince gift voucher (' + fmtFt(amount) + ' for ' + item.recipient + '). Please transfer the amount to:');
  } else {
    const evRaw = getKvValue(sheet, 'kostolo-esemenyek');
    const ev = (evRaw ? JSON.parse(evRaw) : []).find(function(e){ return e.id === item.eventId; }) || null;
    amount = bookingTotal(item, ev);
    if(amount === null) return {sent:false, error:'no-amount'};
    let voucherNote = '';
    if(item.voucherCode){
      const vRaw = getKvValue(sheet, 'kostolo-utalvanyok');
      const v = (vRaw ? JSON.parse(vRaw) : []).find(function(x){ return x.code === item.voucherCode && x.paid; });
      if(v){
        amount = Math.max(0, amount - Number(v.amount));
        voucherNote = L(lang, ' (a(z) ' + v.code + ' ajándékutalvány ' + fmtFt(v.amount) + ' értékével csökkentve)',
                              ' (reduced by gift voucher ' + v.code + ', ' + fmtFt(v.amount) + ')');
      }
    }
    reference = item.nev + ' – ' + item.eventDate;
    subject = L(lang, 'Fizetési adatok – ', 'Payment details – ') + item.eventTitle + ' (' + dateText(item.eventDate, lang) + ')';
    intro = L(lang,
      'Visszaigazoljuk a foglalásodat a(z) „' + item.eventTitle + '” kóstolóra (' + dateText(item.eventDate, lang) + ', ' + item.letszam + ' fő)' + voucherNote + '. A hely véglegesítéséhez kérjük, utald át a részvételi díjat:',
      'We confirm your booking for "' + item.eventTitle + '" (' + dateText(item.eventDate, lang) + ', ' + item.letszam + ' guests)' + voucherNote + '. To secure your place, please transfer the fee:');
    if(amount === 0){
      intro = L(lang, 'Visszaigazoljuk a foglalásodat a(z) „' + item.eventTitle + '” kóstolóra' + voucherNote + '. Fizetendő összeg nincs — várunk szeretettel!',
                      'We confirm your booking for "' + item.eventTitle + '"' + voucherNote + '. Nothing to pay — see you there!');
    }
  }
  const due = new Date(); due.setDate(due.getDate() + ps.deadlineDays);
  const dueText = dateText(Utilities.formatDate(due, 'Europe/Budapest', 'yyyy-MM-dd'), lang);
  const rows = amount === 0 ? [] : [
    [L(lang, 'Kedvezményezett', 'Beneficiary'), ps.name],
    [L(lang, 'Számlaszám', 'Account number'), ps.account],
    [L(lang, 'Összeg', 'Amount'), fmtFt(amount)],
    [L(lang, 'Közlemény', 'Reference'), reference],
    [L(lang, 'Fizetési határidő', 'Please pay by'), dueText]
  ];
  const text = [L(lang, 'Kedves ' + item.nev + '!', 'Dear ' + item.nev + ','), '', intro, '']
    .concat(rows.map(function(r){ return r[0] + ': ' + r[1]; }))
    .concat(['', L(lang, 'Kérdés esetén válaszolj erre az emailre, vagy hívj minket: ' + siteContacts().phone1, 'Questions? Reply to this email or call ' + siteContacts().phone1),
             '', L(lang, 'Köszönjük, várunk szeretettel!', 'Thank you — we look forward to seeing you!'), 'Vialtum Pince']).join('\n');
  const esc = function(t){ return String(t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); };
  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:#1f1a17;max-width:560px">' +
    '<p>' + esc(L(lang, 'Kedves ' + item.nev + '!', 'Dear ' + item.nev + ',')) + '</p><p>' + esc(intro) + '</p>' +
    (rows.length ? '<table cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%;background:#f6f0e6;border-radius:10px">' +
      rows.map(function(r){
        return '<tr><td style="padding:10px 14px;color:#6f655c;white-space:nowrap">' + esc(r[0]) + '</td>' +
               '<td style="padding:10px 14px;font-weight:bold;font-size:16px">' + esc(r[1]) + '</td></tr>';
      }).join('') + '</table>' : '') +
    '<p style="color:#6f655c;font-size:13px">' + esc(L(lang, 'Tipp: a számlaszámot és a közleményt hosszan megnyomva kimásolhatod a banki appodba.', 'Tip: long-press the account number and reference to copy them into your banking app.')) + '</p>' +
    '<p>' + esc(L(lang, 'Kérdés esetén válaszolj erre az emailre, vagy hívj minket: ' + siteContacts().phone1, 'Questions? Reply to this email or call ' + siteContacts().phone1)) + '</p>' +
    '<p>' + esc(L(lang, 'Köszönjük, várunk szeretettel!', 'Thank you — we look forward to seeing you!')) + '<br><b>Vialtum Pince</b></p></div>';
  const notify = getKvValue(sheet, 'kostolo-ertesites-beallitasok');
  const replyTo = (notify ? JSON.parse(notify).email : '') || 'vialtumwines@gmail.com';
  try{
    MailApp.sendEmail({ to: item.email, subject: subject, body: text, htmlBody: html, name: 'Vialtum Pince', replyTo: replyTo });
  }catch(err){
    return {sent:false, error:'send-failed'};
  }
  if(log.indexOf(item.id) === -1){
    log.push(item.id);
    setKvValueRaw(sheet, 'kostolo-fizetesi-email-log', JSON.stringify(log));
  }
  return {sent:true};
}

/* ======================================================================
   KÉPFELTÖLTÉS A TELEFONRÓL / GÉPRŐL
   A képek a Drive "Vialtum weboldal képek" mappájába kerülnek, link-alapú
   megosztással, és a weboldal a lh3.googleusercontent.com címen jeleníti meg.
   ====================================================================== */
function getOrCreateFolder(name){
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function handleUploadImage(body){
  const mime = String(body.mime || '');
  if(['image/jpeg','image/png','image/webp'].indexOf(mime) === -1) return jsonOut({ok:false, error:'bad-type'});
  const data = String(body.data || '');
  if(!data || data.length > 14 * 1024 * 1024) return jsonOut({ok:false, error:'too-big'});
  const name = cleanStr(body.name, 80).replace(/[^\w.\- ]+/g, '') || 'kep';
  try{
    const blob = Utilities.newBlob(Utilities.base64Decode(data), mime,
      Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd_HHmm') + '_' + name);
    const file = getOrCreateFolder(PHOTO_FOLDER_NAME).createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return jsonOut({ok:true, url:'https://lh3.googleusercontent.com/d/' + file.getId(), id: file.getId()});
  }catch(err){
    return jsonOut({ok:false, error:'upload-failed'});
  }
}

/* ======================================================================
   HETI BIZTONSÁGI MENTÉS — a teljes táblázat másolata a Drive-ra,
   a legutóbbi 12 mentés marad meg.
   ====================================================================== */
function weeklyBackup(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folder = getOrCreateFolder(BACKUP_FOLDER_NAME);
  const stamp = Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd');
  DriveApp.getFileById(ss.getId()).makeCopy('Vialtum mentés ' + stamp, folder);
  const files = [];
  const it = folder.getFiles();
  while(it.hasNext()) files.push(it.next());
  files.sort(function(a, b){ return b.getDateCreated() - a.getDateCreated(); });
  files.slice(BACKUPS_TO_KEEP).forEach(function(f){ f.setTrashed(true); });
}

/* ======================================================================
   AJÁNLATKÉRÉS — értesítés nektek
   ====================================================================== */
var QUOTE_TYPES = {ceges:'Céges rendezvény', szuletesnap:'Születésnap', ballagas:'Ballagás', pinceberles:'Pincebérlés', privat:'Privát kóstoló', bor:'Bor iránti érdeklődés', egyeb:'Egyéb'};
function handleNotifyQuote(q){
  const sheet = getSheet();
  const settings = getAdminNotifySettings(sheet);
  if(!settings) return;
  const lines = [
    'Új ajánlatkérés érkezett a weboldalról:', '',
    'Típus: ' + (QUOTE_TYPES[q.type] || q.type),
    'Név: ' + q.nev + (q.ceg ? ' (' + q.ceg + ')' : ''),
    'Email: ' + q.email,
    'Telefon: ' + (q.telefon || '–'),
    'Tervezett dátum: ' + (q.datum || '–'),
    'Létszám: ' + (q.letszam || '–')
  ];
  if(q.bor) lines.push('Bor: ' + q.bor + (q.mennyiseg ? ', ' + q.mennyiseg : ''));
  if(q.igenyek && q.igenyek.length) lines.push('Igények: ' + q.igenyek.join(', '));
  lines.push('', 'Üzenet:', q.uzenet || '–', '', 'Összes ajánlatkérés: weboldal → Admin → Ajánlatkérések fül.');
  MailApp.sendEmail({ to: settings.email, subject: 'Ajánlatkérés – ' + (QUOTE_TYPES[q.type] || q.type) + ' – ' + q.nev, body: lines.join('\n'), replyTo: q.email });
}

/* ======================================================================
   HÍRLEVÉL — kiküldés egyenként (személyes leiratkozó linkkel)
   ====================================================================== */
function handleSendNewsletter(subject, text, testOnly){
  subject = cleanStr(subject, 150); text = String(text || '').slice(0, 20000);
  if(!subject || !text.trim()) return jsonOut({ok:false, error:'empty'});
  const sheet = getSheet();
  const settings = getAdminNotifySettings(sheet) || {};
  const raw = getKvValue(sheet, 'kostolo-hirlevel');
  let subs = raw ? JSON.parse(raw) : [];
  if(testOnly){
    if(!settings.email) return jsonOut({ok:false, error:'no-admin-email'});
    subs = [{email: settings.email, nev: 'Teszt', token: 'teszt', lang: 'hu'}];
  }
  const remaining = MailApp.getRemainingDailyQuota();
  if(subs.length > remaining) return jsonOut({ok:false, error:'quota', remaining: remaining, needed: subs.length});
  let sent = 0;
  subs.forEach(function(sub){
    const unsub = ScriptApp.getService().getUrl() + '?unsubscribe=' + encodeURIComponent(sub.token);
    const body = text + '\n\n—\n' + L(sub.lang, 'Ha nem szeretnél több levelet kapni, itt leiratkozhatsz: ', 'To unsubscribe: ') + unsub;
    try{
      MailApp.sendEmail({ to: sub.email, subject: subject, body: body, name: 'Vialtum Pince', replyTo: settings.email || 'vialtumwines@gmail.com' });
      sent++;
    }catch(err){ /* egy hibás cím ne állítsa meg a többit */ }
  });
  return jsonOut({ok:true, sent: sent});
}

function handleUnsubscribe(token){
  let done = false;
  withLock(function(){
    const sheet = getSheet();
    const raw = getKvValue(sheet, 'kostolo-hirlevel');
    const subs = raw ? JSON.parse(raw) : [];
    const rest = subs.filter(function(s){ return s.token !== token; });
    if(rest.length !== subs.length){ writeKv(sheet, 'kostolo-hirlevel', JSON.stringify(rest)); done = true; }
    return jsonOut({ok:true});
  });
  const msg = done ? 'Sikeresen leiratkoztál a Vialtum Pince hírleveléről. / You have been unsubscribed.'
                   : 'Ez a feliratkozás már nem aktív. / This subscription is no longer active.';
  return HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;max-width:520px;margin:60px auto;font-size:17px;line-height:1.6">' +
    '<h2 style="font-family:Georgia,serif;color:#6d1a2a">Vialtum Pince</h2><p>' + msg + '</p><p><a href="' + SITE_URL + '">vialtumwines.hu</a></p></div>')
    .setTitle('Vialtum Pince – hírlevél');
}

/* ======================================================================
   NAPTÁR-FELIRATKOZÁS (iCalendar feed) — a közelgő kóstolók
   ====================================================================== */
function icsEsc(t){ return String(t || '').replace(/\\/g,'\\\\').replace(/;/g,'\\;').replace(/,/g,'\\,').replace(/\r?\n/g,'\\n'); }
function buildCalendarFeed(){
  const sheet = getSheet();
  const raw = getKvValue(sheet, 'kostolo-esemenyek');
  const events = (raw ? JSON.parse(raw) : []).filter(function(e){ return e.date >= todayISO(); });
  const stamp = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const lines = ['BEGIN:VCALENDAR','VERSION:2.0','PRODID:-//Vialtum Pince//Program//HU','CALSCALE:GREGORIAN','METHOD:PUBLISH',
    'X-WR-CALNAME:Vialtum Pince – kóstolók','X-WR-TIMEZONE:Europe/Budapest','REFRESH-INTERVAL;VALUE=DURATION:PT12H','X-PUBLISHED-TTL:PT12H',
    'BEGIN:VTIMEZONE','TZID:Europe/Budapest',
    'BEGIN:DAYLIGHT','TZOFFSETFROM:+0100','TZOFFSETTO:+0200','TZNAME:CEST','DTSTART:19700329T020000','RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU','END:DAYLIGHT',
    'BEGIN:STANDARD','TZOFFSETFROM:+0200','TZOFFSETTO:+0100','TZNAME:CET','DTSTART:19701025T030000','RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU','END:STANDARD',
    'END:VTIMEZONE'];
  events.forEach(function(ev){
    const ymd = ev.date.replace(/-/g, '');
    lines.push('BEGIN:VEVENT', 'UID:' + ev.id + '@vialtumwines.hu', 'DTSTAMP:' + stamp);
    if(ev.startTime && /^\d{2}:\d{2}$/.test(ev.startTime)){
      const h = Number(ev.startTime.slice(0,2)), m = ev.startTime.slice(3,5);
      const endH = Math.min(23, h + 3);
      lines.push('DTSTART;TZID=Europe/Budapest:' + ymd + 'T' + ev.startTime.replace(':','') + '00');
      lines.push('DTEND;TZID=Europe/Budapest:' + ymd + 'T' + (endH < 10 ? '0' : '') + endH + m + '00');
    } else {
      const p = ev.date.split('-');
      const next = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + 1);
      lines.push('DTSTART;VALUE=DATE:' + ymd, 'DTEND;VALUE=DATE:' + Utilities.formatDate(next, 'Europe/Budapest', 'yyyyMMdd'));
    }
    const url = SITE_URL + '/kostolo/' + eventSlug(ev);
    lines.push('SUMMARY:' + icsEsc(ev.title + ' – Vialtum Pince'));
    lines.push('LOCATION:' + icsEsc('Vialtum Pince, Dunaföldvár'));
    lines.push('DESCRIPTION:' + icsEsc((ev.description ? ev.description + '\n\n' : '') + 'Foglalás / Booking: ' + url));
    lines.push('URL:' + url, 'END:VEVENT');
  });
  lines.push('END:VCALENDAR');
  // 75 karakteres sortörés (RFC 5545)
  return lines.map(function(l){
    if(l.length <= 74) return l;
    const parts = []; let rest = l;
    parts.push(rest.slice(0, 74)); rest = rest.slice(74);
    while(rest.length){ parts.push(' ' + rest.slice(0, 73)); rest = rest.slice(73); }
    return parts.join('\r\n');
  }).join('\r\n') + '\r\n';
}


/* ======================================================================
   ELÉRHETŐSÉGEK — az admin az oldalon szerkeszti (kostolo-oldaltartalom),
   az emailek is ezt használják.
   ====================================================================== */
var DEFAULT_CONTACTS = { email:'vialtumwines@gmail.com', phone1Name:'Gallai Adrián', phone1:'+36 30 971 8911', phone2Name:'Gallai József', phone2:'+36 30 204 8133' };
var _contactsCache = null;
function siteContacts(){
  if(_contactsCache) return _contactsCache;
  let c = {};
  try{
    const raw = getKvValue(getSheet(), 'kostolo-oldaltartalom');
    c = raw ? (JSON.parse(raw).contacts || {}) : {};
  }catch(err){ c = {}; }
  _contactsCache = {};
  Object.keys(DEFAULT_CONTACTS).forEach(function(k){ _contactsCache[k] = (c[k] && String(c[k]).trim()) || DEFAULT_CONTACTS[k]; });
  return _contactsCache;
}
function contactLines(){
  const c = siteContacts();
  const out = [];
  if(c.phone1) out.push((c.phone1Name ? c.phone1Name + ': ' : '') + c.phone1);
  if(c.phone2) out.push((c.phone2Name ? c.phone2Name + ': ' : '') + c.phone2);
  return out;
}

/* ======================================================================
   VIDEÓ FELTÖLTÉS (max. kb. 25 MB) — a Drive "Vialtum weboldal képek" mappájába
   ====================================================================== */
function handleUploadVideo(body){
  const mime = String(body.mime || '');
  if(['video/mp4','video/quicktime','video/webm','video/x-m4v'].indexOf(mime) === -1) return jsonOut({ok:false, error:'bad-type'});
  const data = String(body.data || '');
  if(!data || data.length > 36 * 1024 * 1024) return jsonOut({ok:false, error:'too-big'});
  const name = cleanStr(body.name, 80).replace(/[^\w.\- ]+/g, '') || 'video';
  try{
    const blob = Utilities.newBlob(Utilities.base64Decode(data), mime,
      Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd_HHmm') + '_' + name);
    const file = getOrCreateFolder(PHOTO_FOLDER_NAME).createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return jsonOut({ok:true, id: file.getId()});
  }catch(err){
    return jsonOut({ok:false, error:'upload-failed'});
  }
}

/* ======================================================================
   NAPI BORKVÍZ (2026-12-01)
   - Naponta 5 kérdés a kérdésbankból (QUIZ_BANK + az adminban felvitt saját
     kérdések), mindenkinek ugyanaz; a válaszokat csak a szkript ismeri.
   - Egy email-cím naponta egyszer játszhat; pont = helyes válasz × 10,
     holtversenyben a rövidebb összidő nyer.
   - A heti (hétfő–vasárnap) ranglistán csak a becenév látszik.
   - Hétfő reggel (a napi időzítővel) a szkript kihirdeti a múlt heti nyertest,
     emailt küld nektek és a nyertesnek, és törli a 12 hétnél régebbi sorokat.
   - Eredmények: külön „Kviz” munkalapon (soronként egy játék).
   - Beállítások (heti nyeremények, kizárt címek, nyertesek):
     kostolo-kviz-beallitasok; saját kérdések: kostolo-kviz-sajat-kerdesek.
   ====================================================================== */
var QUIZ_SHEET = 'Kviz';
var QUIZ_PER_DAY = 5;
var QUIZ_START_DAY = '2026-12-01';
var QUIZ_POINTS = 10;
var QUIZ_MAX_SECONDS = 900;
var QUIZ_KEEP_DAYS = 84;

function quizSheet(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(QUIZ_SHEET);
  if(!sh){
    sh = ss.insertSheet(QUIZ_SHEET);
    sh.getRange('A:B').setNumberFormat('@'); // a dátum szövegként maradjon
    sh.appendRow(['day','week','email','nick','correct','points','secs','at']);
  }
  return sh;
}
function quizSecret(){
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('QUIZ_SECRET');
  if(!s){ s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('QUIZ_SECRET', s); }
  return s;
}
function quizSettings(sheet){
  try{ const raw = getKvValue(sheet, 'kostolo-kviz-beallitasok'); return raw ? JSON.parse(raw) : {}; }catch(e){ return {}; }
}
function isoWeek(ds){
  const d = new Date(ds + 'T12:00:00Z');
  const dayNum = (d.getUTCDay() + 6) % 7;
  d.setUTCDate(d.getUTCDate() - dayNum + 3);
  const y = d.getUTCFullYear();
  const jan4 = new Date(Date.UTC(y, 0, 4));
  const wk = 1 + Math.round(((d - jan4) / 86400000 - 3 + ((jan4.getUTCDay() + 6) % 7)) / 7);
  return y + '-W' + (wk < 10 ? '0' : '') + wk;
}
function addDaysISO(ds, n){
  const d = new Date(ds + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
function weekRange(ds){
  const d = new Date(ds + 'T12:00:00Z');
  const mon = addDaysISO(ds, -((d.getUTCDay() + 6) % 7));
  return [mon, addDaysISO(mon, 6)];
}
function seededRandom(seed){
  let a = seed >>> 0;
  return function(){
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
function seededShuffle(n, seed){
  const rnd = seededRandom(seed);
  const arr = []; for(let i = 0; i < n; i++) arr.push(i);
  for(let i = n - 1; i > 0; i--){ const j = Math.floor(rnd() * (i + 1)); const t = arr[i]; arr[i] = arr[j]; arr[j] = t; }
  return arr;
}
function quizBank(sheet){
  let custom = [];
  try{
    const raw = getKvValue(sheet, 'kostolo-kviz-sajat-kerdesek');
    custom = (raw ? JSON.parse(raw) : []).filter(function(q){ return q && q.q && q.a && q.a.length === 4 && q.a.every(function(x){ return String(x).trim(); }); })
      .map(function(q){ return [String(q.q), String(q.a[0]), String(q.a[1]), String(q.a[2]), String(q.a[3])]; });
  }catch(e){ custom = []; }
  return QUIZ_BANK.concat(custom);
}
// Az adott nap kérdései: [{q, options[4], correct}] — mindenkinek ugyanaz
function quizQuestionsFor(sheet, day){
  const bank = quizBank(sheet);
  const n = bank.length;
  const dayIndex = Math.max(0, Math.round((new Date(day + 'T12:00:00Z') - new Date(QUIZ_START_DAY + 'T12:00:00Z')) / 86400000));
  const perms = {};
  const out = [];
  for(let i = 0; i < QUIZ_PER_DAY; i++){
    const k = dayIndex * QUIZ_PER_DAY + i;
    const cycle = Math.floor(k / n);
    if(!perms[cycle]) perms[cycle] = seededShuffle(n, 20261201 + cycle * 7919);
    const item = bank[perms[cycle][k % n]];
    const order = seededShuffle(4, dayIndex * 31 + i * 7 + 13);
    out.push({ q: item[0], options: order.map(function(o){ return item[1 + o]; }), correct: order.indexOf(0) });
  }
  return out;
}
function quizSign(payload){
  const sig = Utilities.computeHmacSha256Signature(payload, quizSecret());
  return Utilities.base64EncodeWebSafe(sig).slice(0, 22);
}
function quizRows(){
  const sh = quizSheet();
  const data = sh.getDataRange().getValues();
  const rows = [];
  for(let i = 1; i < data.length; i++){
    const r = data[i];
    if(!r[0]) continue;
    const day = r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Budapest', 'yyyy-MM-dd') : String(r[0]);
    rows.push({ row: i + 1, day: day, week: String(r[1]), email: String(r[2]).toLowerCase(), nick: String(r[3]),
                correct: Number(r[4]) || 0, points: Number(r[5]) || 0, secs: Number(r[6]) || 0, at: String(r[7] || '') });
  }
  return rows;
}
function quizBoardFor(rows, week, banned){
  const by = {};
  rows.forEach(function(r){
    if(r.week !== week || banned.indexOf(r.email) !== -1) return;
    const p = by[r.email] || (by[r.email] = { email: r.email, nick: r.nick, points: 0, secs: 0, days: 0 });
    p.points += r.points; p.secs += r.secs; p.days += 1; p.nick = r.nick;
  });
  return Object.keys(by).map(function(k){ return by[k]; })
    .sort(function(a, b){ return b.points - a.points || a.secs - b.secs; });
}
function quizPublicInfo(sheet, rows){
  const settings = quizSettings(sheet);
  const day = todayISO();
  const week = isoWeek(day);
  const banned = (settings.banned || []).map(function(e){ return String(e).toLowerCase(); });
  const board = quizBoardFor(rows, week, banned);
  const lastWeek = isoWeek(addDaysISO(weekRange(day)[0], -1));
  const w = (settings.winners || {})[lastWeek];
  return {
    ok: true, enabled: settings.enabled !== false, day: day, week: week, weekRange: weekRange(day),
    prize: (settings.prizes || {})[week] || '',
    players: board.length,
    board: board.slice(0, 10).map(function(p){ return { nick: p.nick, points: p.points, days: p.days }; }),
    lastWinner: w ? { nick: w.nick, points: w.points, prize: w.prize || '' } : null
  };
}
function handleQuizBoard(){
  return jsonOut(quizPublicInfo(getSheet(), quizRows()));
}
function handleQuizStart(){
  const sheet = getSheet();
  const info = quizPublicInfo(sheet, quizRows());
  if(!info.enabled) return jsonOut({ ok: false, error: 'disabled' });
  const day = info.day;
  const ts = Date.now();
  info.token = day + '.' + ts + '.' + quizSign(day + '.' + ts);
  info.questions = quizQuestionsFor(sheet, day).map(function(q){ return { q: q.q, options: q.options }; });
  return jsonOut(info);
}
function handleQuizSubmit(body){
  const parts = String(body.token || '').split('.');
  if(parts.length !== 3 || quizSign(parts[0] + '.' + parts[1]) !== parts[2]) return jsonOut({ ok: false, error: 'bad-token' });
  const day = parts[0];
  if(day !== todayISO()) return jsonOut({ ok: false, error: 'expired' });
  const secs = Math.min(QUIZ_MAX_SECONDS, Math.max(1, Math.round((Date.now() - Number(parts[1])) / 1000)));
  const email = cleanStr(body.email, 160).toLowerCase();
  const nick = cleanStr(body.nick, 20).replace(/[<>]/g, '');
  if(!/^\S+@\S+\.\S+$/.test(email) || nick.length < 2) return jsonOut({ ok: false, error: 'invalid' });
  const answers = Array.isArray(body.answers) ? body.answers.slice(0, QUIZ_PER_DAY).map(function(a){ return Math.floor(Number(a)); }) : [];
  const sheet = getSheet();
  const settings = quizSettings(sheet);
  if(settings.enabled === false) return jsonOut({ ok: false, error: 'disabled' });
  const rows = quizRows();
  const week = isoWeek(day);
  const mine = rows.find(function(r){ return r.day === day && r.email === email; });
  const qs = quizQuestionsFor(sheet, day);
  const solution = qs.map(function(q){ return q.correct; });
  if(mine){
    return jsonOut({ ok: false, error: 'already', result: { correct: mine.correct, points: mine.points, secs: mine.secs }, solution: solution });
  }
  const nickLower = nick.toLowerCase();
  if(rows.some(function(r){ return r.week === week && r.email !== email && r.nick.toLowerCase() === nickLower; })){
    return jsonOut({ ok: false, error: 'nick-taken' });
  }
  let correct = 0;
  qs.forEach(function(q, i){ if(answers[i] === q.correct) correct++; });
  const points = correct * QUIZ_POINTS;
  quizSheet().appendRow([day, week, email, nick, correct, points, secs, new Date().toISOString()]);
  if(body.newsletter){
    try{
      const raw = getKvValue(sheet, 'kostolo-hirlevel');
      const subs = raw ? JSON.parse(raw) : [];
      if(!subs.some(function(x){ return x.email === email; })){
        subs.push({ id: newId('n_'), email: email, nev: nick, lang: 'hu', source: 'kviz', token: Utilities.getUuid().replace(/-/g, ''), created: new Date().toISOString() });
        writeKv(sheet, 'kostolo-hirlevel', JSON.stringify(subs));
      }
    }catch(e){ /* a játék ettől még érvényes */ }
  }
  const all = rows.concat([{ day: day, week: week, email: email, nick: nick, correct: correct, points: points, secs: secs }]);
  const banned = (settings.banned || []).map(function(e){ return String(e).toLowerCase(); });
  const board = quizBoardFor(all, week, banned);
  const rank = board.findIndex(function(p){ return p.email === email; }) + 1;
  const me = board.find(function(p){ return p.email === email; });
  const info = quizPublicInfo(sheet, all);
  info.result = { correct: correct, points: points, secs: secs, rank: rank, weekPoints: me ? me.points : points };
  info.solution = solution;
  return jsonOut(info);
}
// Admin: egy hét teljes listája email-címekkel, és a hetek listája
function handleQuizAdmin(week){
  const sheet = getSheet();
  const rows = quizRows();
  const day = todayISO();
  const settings = quizSettings(sheet);
  const weeks = [];
  rows.forEach(function(r){ if(weeks.indexOf(r.week) === -1) weeks.push(r.week); });
  if(weeks.indexOf(isoWeek(day)) === -1) weeks.push(isoWeek(day));
  weeks.sort().reverse();
  const w = week && weeks.indexOf(week) !== -1 ? week : isoWeek(day);
  const banned = (settings.banned || []).map(function(e){ return String(e).toLowerCase(); });
  const board = quizBoardFor(rows, w, []).map(function(p){ p.banned = banned.indexOf(p.email) !== -1; return p; });
  return jsonOut({ ok: true, week: w, weeks: weeks, board: board, today: day, todayQuestions: quizQuestionsFor(sheet, day), bankSize: quizBank(sheet).length });
}
// Hétfő reggel: a múlt heti nyertes kihirdetése + régi sorok törlése
function quizWeeklyJob(){
  const day = todayISO();
  const dow = new Date(day + 'T12:00:00Z').getUTCDay();
  if(dow !== 1) return;
  const sheet = getSheet();
  const settings = quizSettings(sheet);
  const lastWeek = isoWeek(addDaysISO(day, -1));
  settings.winners = settings.winners || {};
  if(!settings.winners[lastWeek]){
    const banned = (settings.banned || []).map(function(e){ return String(e).toLowerCase(); });
    const board = quizBoardFor(quizRows(), lastWeek, banned);
    if(board.length){
      const win = board[0];
      const prize = (settings.prizes || {})[lastWeek] || '';
      settings.winners[lastWeek] = { nick: win.nick, email: win.email, points: win.points, days: win.days, prize: prize, at: new Date().toISOString() };
      setKvValueRaw(sheet, 'kostolo-kviz-beallitasok', JSON.stringify(settings));
      const notify = getAdminNotifySettings(sheet) || {};
      const top = board.slice(0, 5).map(function(p, i){ return (i + 1) + '. ' + p.nick + ' – ' + p.points + ' pont (' + p.days + ' nap) – ' + p.email; }).join('\n');
      try{
        if(notify.email){
          MailApp.sendEmail({ to: notify.email, subject: 'Borkvíz – a múlt heti nyertes: ' + win.nick, name: 'Vialtum Pince weboldal',
            body: 'A ' + lastWeek + ' hét borkvízének eredménye:\n\n' + top + '\n\nNyeremény: ' + (prize || '(nem volt megadva)') +
                  '\n\nA nyertes automatikus gratuláló emailt kapott; a nyeremény átadásáról vegyétek fel vele a kapcsolatot.' });
        }
        MailApp.sendEmail({ to: win.email, subject: 'Gratulálunk, te nyerted a Vialtum borkvízt! 🍷', name: 'Vialtum Pince', replyTo: notify.email || 'vialtumwines@gmail.com',
          body: 'Kedves ' + win.nick + '!\n\nGratulálunk! A múlt heti napi borkvízben ' + win.points + ' ponttal te lettél az első.\n' +
                (prize ? 'A nyereményed: ' + prize + '\n' : '') +
                '\nHamarosan felvesszük veled a kapcsolatot a nyeremény átadásáról. Ha addig kérdésed van, válaszolj erre a levélre.\n\nEgészségedre!\nVialtum Pince\n' + SITE_URL });
      }catch(e){ /* az eredmény ettől még mentve */ }
    }
  }
  // 12 hétnél régebbi játékok törlése (alulról felfelé, hogy a sorszámok ne csússzanak)
  const limit = addDaysISO(day, -QUIZ_KEEP_DAYS);
  const sh = quizSheet();
  quizRows().filter(function(r){ return r.day < limit; }).map(function(r){ return r.row; })
    .sort(function(a, b){ return b - a; }).forEach(function(row){ sh.deleteRow(row); });
}

/* --- Kérdésbank: [kérdés, HELYES válasz, rossz, rossz, rossz] — a sorrendet a szkript keveri, a válaszokat is --- */
var QUIZ_BANK = [
// --- Magyar borvidékek ---
['Hány borvidéke van Magyarországnak?', '22', '12', '18', '30'],
['Melyik a legnagyobb területű magyar borvidék?', 'Kunsági', 'Tokaji', 'Egri', 'Villányi'],
['Melyik borvidékhez kötődik a világhírű aszú?', 'Tokaji', 'Somlói', 'Egri', 'Mátrai'],
['Melyik szőlőfajta a tokaji aszú legfontosabb alapja?', 'Furmint', 'Olaszrizling', 'Kadarka', 'Kékfrankos'],
['Melyik évben került fel a tokaji borvidék az UNESCO világörökségi listájára?', '2002', '1987', '1995', '2011'],
['Melyik híres mondás szól a tokaji borról?', '„A királyok bora, a borok királya”', '„A bor az élet vize”', '„In vino veritas”', '„A bor öröme a szív öröme”'],
['Melyik francia uralkodónak tulajdonítják a „Vinum regum, rex vinorum” mondást a tokajiról?', 'XIV. Lajos', 'Napóleon', 'IV. Henrik', 'XVI. Lajos'],
['Melyik nemzeti versünkben szerepel a „Tokaj szőlővesszein nektárt csepegtettél” sor?', 'Himnusz', 'Szózat', 'Nemzeti dal', 'Talpra magyar'],
['Melyik borvidék leghíresebb vörös házasítása a Bikavér?', 'Egri', 'Soproni', 'Pannonhalmi', 'Neszmélyi'],
['Az egri Bikavér mellett melyik borvidék is készíthet hivatalosan Bikavért?', 'Szekszárdi', 'Villányi', 'Tokaji', 'Badacsonyi'],
['Mi az Egri csillag?', 'Egri fehér házasítás', 'Egri vörös fajta', 'Egri pezsgőmárka', 'Egri pálinka'],
['Melyik borvidékről származik a „Villányi Franc”?', 'Villányi', 'Szekszárdi', 'Egri', 'Mátrai'],
['Milyen szőlőfajtából készül a Villányi Franc?', 'Cabernet franc', 'Kékfrankos', 'Merlot', 'Pinot noir'],
['Melyik a legkisebb magyar borvidékek egyike, a „nászéjszakák bora” hazája?', 'Somlói', 'Kunsági', 'Egri', 'Tokaji'],
['Melyik szőlőfajta a somlói borvidék jellegzetessége?', 'Juhfark', 'Kadarka', 'Kéknyelű', 'Cirfandli'],
['Melyik fajta a badacsonyi borvidék különlegessége?', 'Kéknyelű', 'Juhfark', 'Ezerjó', 'Cirfandli'],
['Melyik vörös fajta kötődik leginkább Szekszárdhoz?', 'Kadarka', 'Zweigelt', 'Syrah', 'Pinot noir'],
['Melyik fehér fajtáról híres a móri borvidék?', 'Ezerjó', 'Juhfark', 'Furmint', 'Kéknyelű'],
['Melyik fajta a pécsi borvidék ritkasága?', 'Cirfandli', 'Kéknyelű', 'Juhfark', 'Zéta'],
['Melyik hazai borvidéken van a híres Debrői hárslevelű?', 'Mátrai', 'Egri', 'Tokaji', 'Somlói'],
['Melyik vörös fajta a soproni borvidék zászlóshajója?', 'Kékfrankos', 'Kadarka', 'Merlot', 'Portugieser'],
['Melyik borvidéken működik bencés apátsági pincészet?', 'Pannonhalmi', 'Villányi', 'Kunsági', 'Szekszárdi'],
['Melyik pincefaluja a legnagyobb Magyarországon, több mint ezer présházzal?', 'Hajós', 'Villánykövesd', 'Palkonya', 'Noszvaj'],
['Melyik borvidék a pezsgőalapborairól is ismert, Budapesthez közel?', 'Etyek-Budai', 'Tokaji', 'Somlói', 'Villányi'],
['Melyik a Balaton északi partjának egyik fő fehérszőlője?', 'Olaszrizling', 'Kadarka', 'Kékoportó', 'Merlot'],
['Melyik balatoni település borászai alkották meg a „Csopaki Kódex”-et?', 'Csopak', 'Tihany', 'Badacsony', 'Szigliget'],
['Melyik vármegyében található a Vialtum Pince otthona, Dunaföldvár?', 'Tolna', 'Fejér', 'Baranya', 'Pest'],
['Melyik folyó partján fekszik Dunaföldvár?', 'Duna', 'Tisza', 'Dráva', 'Rába'],
['Melyik vulkanikus tanúhegyről kapta nevét a kéknyelűről híres balatoni borvidék?', 'Badacsony', 'Gellért-hegy', 'Mecsek', 'Bükk'],
['Mi a Tokaj-hegyaljai „dűlő”?', 'Egy jól körülhatárolt szőlőterület', 'Egy hordótípus', 'Egy borkészítési eljárás', 'Egy pincefajta'],
['Melyik tokaji fajta szinonimája a „Muscat Lunel”?', 'Sárgamuskotály', 'Hárslevelű', 'Kövérszőlő', 'Zéta'],
['Melyik NEM tokaji engedélyezett szőlőfajta?', 'Kadarka', 'Furmint', 'Hárslevelű', 'Zéta'],
['Hány literes a hagyományos tokaji gönci hordó?', '136', '225', '500', '50'],
['Mi a Tokaji Eszencia?', 'Az aszúszemekből magától lecsorgó, nagyon édes nedű', 'Egy száraz furmint', 'Egy tokaji pálinka', 'Egy tokaji pezsgő'],
['Legalább hány gramm cukor van literenként a Tokaji Eszenciában?', '450', '120', '60', '250'],
['Mit jelent a „puttony” a tokaji aszúnál?', 'Az aszúszemek hagyományos mértékegysége', 'A hordó neve', 'A pince mélysége', 'Az érlelés éveinek száma'],
['Ma legalább hány puttonyos lehet a tokaji aszú?', '5', '3', '2', '7'],
['Mi a szamorodni?', 'Egész fürtökből, aszúszemekkel együtt készült tokaji bor', 'Egy vörösbor-fajta', 'Egy szekszárdi házasítás', 'Egy pezsgőfajta'],
['Mit jelent a lengyel eredetű „szamorodni” szó?', '„Ahogy termett”', '„Édes nedű”', '„Királyi bor”', '„Késői szüret”'],
['Melyik Mátra alatti település híres a hárslevelűről?', 'Debrő', 'Tokaj', 'Villány', 'Mór'],
// --- Szőlőfajták ---
['Németországban a Blaufränkisch mellett milyen néven ismert a kékfrankos?', 'Lemberger', 'Spätburgunder', 'Trollinger', 'Dornfelder'],
['Mi a pinot gris magyar neve?', 'Szürkebarát', 'Tramini', 'Ezerjó', 'Leányka'],
['Mi a Welschriesling magyar neve?', 'Olaszrizling', 'Rajnai rizling', 'Királyleányka', 'Zöldveltelini'],
['Melyik a legtöbbet telepített vörösszőlő-fajta Magyarországon?', 'Kékfrankos', 'Cabernet sauvignon', 'Merlot', 'Kadarka'],
['Melyik két fajta keresztezése a Cserszegi fűszeres?', 'Irsai Olivér × Tramini', 'Furmint × Hárslevelű', 'Kadarka × Kékfrankos', 'Olaszrizling × Chardonnay'],
['Mire jellemző az Irsai Olivér?', 'Korán érő, illatos, muskotályos fehér', 'Testes, tanninos vörös', 'Késői, botritiszes fajta', 'Csak pezsgőhöz használják'],
['Melyik fajta virága „nővirágú”, ezért beporzó fajta kell mellé?', 'Kéknyelű', 'Furmint', 'Olaszrizling', 'Chardonnay'],
['Melyik szülőfajtákból született a cabernet sauvignon?', 'Cabernet franc × Sauvignon blanc', 'Merlot × Malbec', 'Pinot noir × Gouais', 'Syrah × Grenache'],
['Mi a syrah másik, Ausztráliában használt neve?', 'Shiraz', 'Grenache', 'Mourvèdre', 'Carignan'],
['Melyik olasz fajtával azonos a kaliforniai zinfandel?', 'Primitivo', 'Sangiovese', 'Nebbiolo', 'Barbera'],
['Melyik ország jelképévé vált a malbec?', 'Argentína', 'Chile', 'Spanyolország', 'Új-Zéland'],
['Melyik fajta lett Chile különlegessége, miután Bordeaux-ban szinte eltűnt?', 'Carménère', 'Malbec', 'Petit verdot', 'Tannat'],
['Melyik fajta Dél-Afrika saját keresztezése?', 'Pinotage', 'Chenin blanc', 'Shiraz', 'Colombard'],
['A pinotage melyik két fajta keresztezése?', 'Pinot noir × Cinsault', 'Pinot gris × Syrah', 'Pinot blanc × Merlot', 'Pinot noir × Gamay'],
['Melyik fajtából készül a Barolo?', 'Nebbiolo', 'Sangiovese', 'Barbera', 'Dolcetto'],
['Melyik fajta a Chianti alapja?', 'Sangiovese', 'Nebbiolo', 'Corvina', 'Aglianico'],
['Melyik a Rioja legfontosabb vörösszőlője?', 'Tempranillo', 'Garnacha', 'Monastrell', 'Mencía'],
['Mi a grenache spanyol neve?', 'Garnacha', 'Tempranillo', 'Monastrell', 'Graciano'],
['Melyik fajta Ausztria nemzeti fehérszőlője?', 'Zöldveltelini', 'Furmint', 'Chardonnay', 'Riesling'],
['Melyik fajtáról híres a Mosel-völgy?', 'Rizling', 'Chardonnay', 'Pinot noir', 'Gewürztraminer'],
['Melyik fajtából készül a Sancerre fehérbor?', 'Sauvignon blanc', 'Chardonnay', 'Chenin blanc', 'Muscadet'],
['Melyik új-zélandi régió híres a sauvignon blanc-ról?', 'Marlborough', 'Napa', 'Barossa', 'Mendoza'],
['Melyik fajtából készül a Chablis?', 'Chardonnay', 'Sauvignon blanc', 'Aligoté', 'Pinot blanc'],
['Melyik a burgundi vörösborok fajtája?', 'Pinot noir', 'Gamay', 'Merlot', 'Syrah'],
['Melyik fajtából készül a Beaujolais?', 'Gamay', 'Pinot noir', 'Merlot', 'Cinsault'],
['Melyik a Pomerol és Saint-Émilion uralkodó fajtája?', 'Merlot', 'Cabernet sauvignon', 'Malbec', 'Syrah'],
['Mi a tramini illatos változatának neve?', 'Gewürztraminer', 'Riesling', 'Muscadelle', 'Viognier'],
['Milyen illatáról híres a Gewürztraminer?', 'Rózsa és licsi', 'Fekete bors és bőr', 'Zöldpaprika', 'Füst és kátrány'],
['Milyen jellegzetes illata van gyakran a cabernet sauvignonnak?', 'Feketeribizli', 'Banán', 'Licsi', 'Mézes dinnye'],
['Mi a Zéta régi neve?', 'Oremus', 'Bouvier', 'Kabar', 'Zenit'],
['Melyik két fajta keresztezése a Zéta?', 'Bouvier × Furmint', 'Furmint × Hárslevelű', 'Tramini × Hárslevelű', 'Olaszrizling × Furmint'],
['Melyik fajta a pezsgők egyik fő szőlője a chardonnay és a pinot noir mellett?', 'Pinot meunier', 'Riesling', 'Merlot', 'Syrah'],
['Melyik fajtából készül a Prosecco?', 'Glera', 'Chardonnay', 'Trebbiano', 'Moscato'],
['Melyik a Sauternes fő szőlőfajtája?', 'Sémillon', 'Chardonnay', 'Riesling', 'Viognier'],
['Melyik fajta a sherry legfontosabb szőlője?', 'Palomino', 'Tempranillo', 'Albariño', 'Verdejo'],
['Melyik fajtából készül a legtöbb Amarone?', 'Corvina', 'Sangiovese', 'Nebbiolo', 'Primitivo'],
['Mi a portugieser magyar neve?', 'Kékoportó', 'Kékfrankos', 'Kadarka', 'Zweigelt'],
['Melyik fajta Albariño néven Spanyolországban, Alvarinho néven Portugáliában ismert?', 'Ugyanaz a fajta', 'Két külön fajta', 'Egy vörösszőlő', 'Egy almafajta'],
['Melyik fehérszőlő a Loire-völgy Vouvray borainak alapja?', 'Chenin blanc', 'Sauvignon blanc', 'Chardonnay', 'Melon de Bourgogne'],
['Melyik fajta Argentínában a jellegzetes illatos fehér?', 'Torrontés', 'Verdejo', 'Grüner Veltliner', 'Furmint'],
// --- Borkészítés ---
['Mi alakítja a cukrot alkohollá az erjedés során?', 'Az élesztő', 'A tannin', 'A kén', 'A tölgyfa'],
['Mi keletkezik az alkohol mellett az erjedéskor?', 'Szén-dioxid', 'Oxigén', 'Nitrogén', 'Kén'],
['Hogyan hívják a borkészítésben leggyakrabban használt élesztőfajt?', 'Saccharomyces cerevisiae', 'Botrytis cinerea', 'Penicillium roqueforti', 'Lactobacillus'],
['Mi a „nemes rothadás” tudományos neve?', 'Botrytis cinerea', 'Saccharomyces cerevisiae', 'Oidium', 'Peronoszpóra'],
['Mitől lesz piros a vörösbor?', 'A szőlő héjából kioldott színanyagoktól', 'A szőlő levétől', 'A hordótól', 'Hozzáadott festéktől'],
['Hogyan készül a vörösbor a fehérrel szemben?', 'Héjon erjesztik', 'Hamarabb szüretelik', 'Csak tölgyfahordóban készül', 'Cukrot adnak hozzá'],
['Hogyan készül jellemzően a rozé?', 'Kékszőlőből, rövid héjon áztatással', 'Fehér- és vörösbor keverésével', 'Fehérszőlőből festékkel', 'Ribizlilé hozzáadásával'],
['Melyik bornál szabad hagyományosan fehér- és vörösbort összekeverni rozé készítéséhez?', 'Rozé pezsgő (Champagne)', 'Provence-i rozé', 'Tavel', 'Egyiknél sem'],
['Mi a „narancsbor”?', 'Héjon erjesztett fehérbor', 'Narancsból készült bor', 'Narancslével kevert bor', 'Késői szüretelésű vörös'],
['Mi az almasavbontás (malolaktikus erjedés)?', 'Az almasav lágyabb tejsavvá alakulása', 'A cukor alkohollá alakulása', 'A bor szűrése', 'A hordó kiégetése'],
['Mi a „cefre”?', 'A zúzott szőlő héjjal, levével, maggal', 'A kész bor', 'A szűrés utáni üledék', 'A hordó belseje'],
['Mi a törköly?', 'A préselés után visszamaradó héj és mag', 'A bor alján lévő seprő', 'A hordó dongája', 'A szőlő levele'],
['Mi a „must”?', 'A kipréselt, még nem erjedt szőlőlé', 'A kész vörösbor', 'A pezsgő buborékja', 'A szőlő szára'],
['Mit mér a magyar mustfok?', 'A must cukortartalmát', 'A bor alkoholfokát', 'A pince hőmérsékletét', 'A savtartalmat'],
['Mi az a seprő?', 'Az erjedés után leülepedő elhalt élesztő', 'A szőlő szára', 'A dugó darabja', 'A hordó kérge'],
['Mit jelent a „sur lie” vagy seprőn érlelés?', 'A bort az élesztő üledékén érlelik', 'A bort szabad ég alatt érlelik', 'A bort agyagedényben erjesztik', 'A bort fagyasztják'],
['Hány literes a klasszikus bordeaux-i barrique hordó?', '225', '136', '500', '1000'],
['Milyen fából készül a legtöbb borászati hordó?', 'Tölgy', 'Bükk', 'Akác', 'Fenyő'],
['Mit ad a tölgyfahordó a bornak?', 'Vaníliás, fűszeres jegyeket és tannint', 'Buborékot', 'Cukrot', 'Savat'],
['Mi a borkő?', 'A borkősav kristályosodott sója', 'Egy ásvány a szőlő talajából', 'Egy pincei kőzet', 'A dugó lerakódása'],
['Melyik a szőlő és a bor legfontosabb sava?', 'Borkősav', 'Citromsav', 'Ecetsav', 'Szénsav'],
['Miből származik a bor tanninja?', 'A szőlő héjából, magjából és a hordóból', 'Az élesztőből', 'A cukorból', 'A víz ásványaiból'],
['Mi a jégbor?', 'Fagyott szőlőből préselt édes bor', 'Jégkockával tálalt bor', 'Hűtőben erjesztett bor', 'Szódával kevert bor'],
['Hány fokos fagyban kell legalább szüretelni a jégborhoz Magyarországon?', '–7 °C', '0 °C', '–2 °C', '–15 °C'],
['Mit jelent a „késői szüretelésű” bor?', 'A szokásosnál később, túlérett szőlőből készül', 'Éjszaka szüretelték', 'Egy évvel később palackozták', 'Télen erjesztették'],
['Mi az „appassimento”, amivel az Amarone készül?', 'Szőlőszemek aszalása préselés előtt', 'Hordóban füstölés', 'Tengervízben érlelés', 'Fagyasztás'],
['Mi a dekantálás?', 'A bor áttöltése egy másik edénybe levegőztetés vagy üledék miatt', 'A bor melegítése', 'A dugó cseréje', 'A palack rázása'],
['Mi a „dugóízű” bor hibájának fő okozója?', 'TCA (triklóranizol)', 'A túl sok cukor', 'A túl hideg tárolás', 'A szénsav'],
['Mire szolgál a kén a borászatban?', 'Tartósít és véd az oxidációtól', 'Édesít', 'Színez', 'Buborékot ad'],
['Mit jelent az évjárat a címkén?', 'A szőlő szüretének évét', 'A palackozás évét', 'A pincészet alapítási évét', 'A forgalomba hozatal évét'],
['Hogyan hívják a szőlő gyűjtését?', 'Szüret', 'Metszés', 'Kapálás', 'Kötözés'],
['Mi a metszés célja a szőlőben?', 'A tőke alakítása és a termés szabályozása', 'A szüret', 'A bor szűrése', 'A hordó tisztítása'],
['Melyik kártevő pusztította el a 19. században Európa szőlőinek nagy részét?', 'Filoxéra', 'Szöcske', 'Molylepke', 'Csiga'],
['Hogyan menekült meg az európai szőlő a filoxérától?', 'Amerikai alanyra oltással', 'Vegyszeres permetezéssel', 'Homokba ültetéssel', 'Fagyasztással'],
['Miért élte túl a filoxérát sok homoki szőlő?', 'A homokban a kártevő nem tud terjedni', 'Mert sósak a homokos talajok', 'Mert ott nem volt szőlő', 'Mert korábban szüretelnek'],
['Melyik a borszőlő faja?', 'Vitis vinifera', 'Vitis labrusca', 'Vitis riparia', 'Vitis amurensis'],
['Kb. hány kilogramm szőlő kell egy palack (0,75 l) borhoz?', 'Kb. 1–1,2 kg', 'Kb. 0,2 kg', 'Kb. 5 kg', 'Kb. 10 kg'],
['Mit jelent a „bio” vagy „organikus” bor?', 'Szintetikus vegyszerek nélkül termelt szőlőből készül', 'Alkoholmentes bor', 'Cukor nélküli bor', 'Csak kézzel szüretelt bor'],
['Mi a biodinamikus szőlőművelés egyik alapja?', 'A Hold és a természet ritmusához igazodó munka', 'Mesterséges öntözés', 'Üvegházas termesztés', 'Géppel szüretelés'],
['Mi a „házasítás” a borászatban?', 'Több fajta vagy tétel összekeverése', 'Két pincészet egyesülése', 'A bor lefejtése', 'A szőlő oltása'],
['Mi a „cuvée”?', 'Házasított bor vagy pezsgőalap', 'Egy hordótípus', 'Egy pohárfajta', 'Egy szőlőkártevő'],
['Mit jelent a „száraz” bor?', 'Kevés maradékcukrot tartalmaz', 'Alacsony az alkoholtartalma', 'Nincs benne sav', 'Porított bor'],
['Hány gramm maradékcukor alatt számít száraznak egy csendes bor (általában)?', '4 g/l', '20 g/l', '45 g/l', '100 g/l'],
['Milyen alkoholtartalmú általában egy csendes bor?', '11–15%', '2–4%', '20–25%', '35–40%'],
// --- Pezsgő ---
['Mi a „tradicionális” (champagne-i) pezsgőkészítés lényege?', 'A második erjedés a palackban történik', 'Szénsavat adnak a borhoz', 'Tartályban erjesztik', 'Fagyasztják'],
['Hogyan készül a Prosecco legtöbbször?', 'Tartályos (Charmat) eljárással', 'Palackos erjesztéssel', 'Szódásszifonnal', 'Hordóban'],
['Melyik országból származik a Cava?', 'Spanyolország', 'Olaszország', 'Franciaország', 'Portugália'],
['Mi a Crémant?', 'Champagne-on kívüli francia, palackban erjesztett pezsgő', 'Egy olasz habzóbor', 'Egy édes desszertbor', 'Egy pezsgőspohár'],
['Melyik szerzetes nevéhez kötik legendásan a pezsgő „feltalálását”?', 'Dom Pérignon', 'Szent Benedek', 'Gregor Mendel', 'Szent Márton'],
['Mit jelent a „brut” felirat a pezsgőn?', 'Száraz', 'Édes', 'Rozé', 'Évjáratos'],
['Melyik a legszárazabb pezsgőkategória?', 'Brut nature', 'Brut', 'Extra dry', 'Demi-sec'],
['Melyik az édesebb: az „extra dry” vagy a „brut”?', 'Extra dry', 'Brut', 'Egyformák', 'Attól függ, milyen fajta'],
['Mit jelent a „demi-sec” pezsgő?', 'Félédes', 'Teljesen száraz', 'Rozé', 'Szénsavmentes'],
['Mi a remuage (rázatás)?', 'A palack forgatása, hogy a seprő a nyakba gyűljön', 'A pezsgő pohárba töltése', 'A szüret', 'A dugó beütése'],
['Mi a degorzsálás?', 'A seprő eltávolítása a palack nyakából', 'A pezsgő hűtése', 'A címkézés', 'A második erjesztés'],
['Mi az expedíciós likőr (dosage)?', 'Degorzsálás után a pezsgőhöz adott bor-cukor keverék', 'Egy koktél', 'Egy pezsgőmárka', 'A pezsgő alapbora'],
['Mekkora nyomás uralkodik egy palack pezsgőben?', 'Kb. 5–6 bar', 'Kb. 0,5 bar', 'Kb. 20 bar', 'Kb. 50 bar'],
['Mit jelent a „blanc de blancs” pezsgő?', 'Csak fehérszőlőből készült', 'Csak kékszőlőből készült', 'Rozé', 'Édes'],
['Mit jelent a „blanc de noirs” pezsgő?', 'Fehér pezsgő kékszőlőből', 'Fekete színű pezsgő', 'Vörös habzóbor', 'Fehérszőlős pezsgő'],
['Mi a „sabrage”?', 'A pezsgő felnyitása szablyával', 'A pezsgő hűtése jégben', 'Egy pezsgős koktél', 'A pezsgő palackozása'],
['Hány literes a magnum palack?', '1,5', '0,75', '3', '6'],
['Hány literes a Jeroboam pezsgős palack?', '3', '1,5', '6', '9'],
['Melyik híres magyar pezsgőgyártó alapított pezsgőpincét Budafokon a 19. században?', 'Törley József', 'Zwack József', 'Gerbeaud Emil', 'Dreher Antal'],
['Milyen hőmérsékleten érdemes a pezsgőt felszolgálni?', '6–8 °C', '14–16 °C', '18–20 °C', '0 °C alatt'],
['Hogyan érdemes pezsgőt nyitni, hogy ne durranjon?', 'A dugót fogva a palackot lassan elforgatni', 'A dugót hirtelen kirántani', 'A palackot előtte felrázni', 'A dugót késsel kifeszíteni'],
['Milyen pohár őrzi meg leginkább a pezsgő buborékait?', 'Karcsú, magas pohár (flûte vagy tulipán)', 'Széles, lapos kehely', 'Bögre', 'Whiskys pohár'],
// --- Nemzetközi borvidékek és borok ---
['Melyik országban van a Douro-völgy, a portói hazája?', 'Portugália', 'Spanyolország', 'Olaszország', 'Görögország'],
['Mi a portói bor?', 'Szeszezett (pálinkával dúsított) bor', 'Pezsgő', 'Rozé', 'Gyöngyözőbor'],
['Melyik spanyol városról kapta nevét a sherry?', 'Jerez', 'Sevilla', 'Malaga', 'Valencia'],
['Melyik szigetről származik a Madeira bor?', 'Madeira (Portugália)', 'Szicília', 'Ciprus', 'Mallorca'],
['Melyik olasz szigethez kötődik a Marsala?', 'Szicília', 'Szardínia', 'Korzika', 'Capri'],
['Melyik bordeaux-i bor híres botritiszes édes fehérboráról?', 'Sauternes', 'Médoc', 'Pomerol', 'Graves vörös'],
['Mi a fekete kakas jelentése a Chianti Classico palackján?', 'A Chianti Classico eredetvédelmi jelképe', 'A borász családi címere', 'A szüret napja', 'Egy díj'],
['Melyik a hosszabb érlelésű kategória Riojában?', 'Gran Reserva', 'Crianza', 'Joven', 'Reserva'],
['Melyik évben készült a híres bordeaux-i borok osztályozása?', '1855', '1789', '1900', '1955'],
['Melyik kaliforniai völgy a legismertebb borvidék?', 'Napa Valley', 'Death Valley', 'Silicon Valley', 'Yosemite Valley'],
['Melyik ausztrál borvidék híres a shirazról?', 'Barossa Valley', 'Marlborough', 'Mendoza', 'Stellenbosch'],
['Melyik dél-afrikai borvidék a legismertebb?', 'Stellenbosch', 'Rioja', 'Wachau', 'Toscana'],
['Melyik osztrák borvidék híres a zöldveltelini és rizling boráról a Duna mentén?', 'Wachau', 'Burgenland', 'Steiermark', 'Tirol'],
['Mi volt az 1976-os „párizsi ítélet”?', 'Vakkóstoló, ahol kaliforniai borok legyőzték a franciákat', 'Egy borhamisítási per', 'A bordeaux-i osztályozás', 'A pezsgő elnevezésének jogi védelme'],
['Melyik bordeaux-i pincészet világhírű merlot-ja?', 'Château Pétrus', 'Château Margaux cabernet-je', 'Moët & Chandon', 'Sassicaia'],
['Melyik olasz bort nevezik „szupertoszkán”-nak?', 'Nemzetközi fajtákkal készült toszkán vörösbort', 'Egy pezsgőt', 'Egy édes desszertbort', 'Egy fehér házasítást'],
['Melyik ország termeli évente a legtöbb bort a világon (általában)?', 'Olaszország', 'Kína', 'Németország', 'Argentína'],
['Melyik ország a legnagyobb szőlőterületű a világon?', 'Spanyolország', 'Franciaország', 'Chile', 'Ausztrália'],
['Melyik ország területén van a legrégebbi ismert borkészítés nyoma (kb. 8000 éve)?', 'Grúzia', 'Franciaország', 'Olaszország', 'Magyarország'],
['Mi a grúz „qvevri”?', 'Földbe ásott agyagedény bor erjesztésére', 'Egy grúz szőlőfajta', 'Egy borospohár', 'Egy ünnepi tánc'],
['Melyik ország bora a Retsina, ami fenyőgyantás ízű?', 'Görögország', 'Ciprus', 'Törökország', 'Bulgária'],
['Melyik ország a Vinho Verde hazája?', 'Portugália', 'Brazília', 'Spanyolország', 'Mexikó'],
['Mikor kerül piacra a Beaujolais Nouveau?', 'November harmadik csütörtökén', 'Január elsején', 'Húsvétkor', 'Szent Iván éjjelén'],
['Melyik pezsgőt csak egy francia régióban, szigorú szabályok szerint szabad készíteni?', 'Champagne', 'Prosecco', 'Cava', 'Sekt'],
['Melyik ország habzóbora a Sekt?', 'Németország és Ausztria', 'Olaszország', 'Spanyolország', 'Franciaország'],
['Melyik ország a Tokaji mellett az egyik legrégebbi édes bor, a Constantia hazája?', 'Dél-Afrika', 'Ausztrália', 'Chile', 'Portugália'],
// --- Kóstolás, felszolgálás ---
['Milyen hőmérsékleten ideális egy testes vörösbort felszolgálni?', '16–18 °C', '6–8 °C', '22–24 °C', '2–4 °C'],
['Milyen hőmérsékleten jó egy könnyű, friss fehérbor?', '8–10 °C', '18–20 °C', '0–2 °C', '24 °C'],
['Miért a talpánál fogjuk a borospoharat?', 'Hogy kezünk ne melegítse a bort', 'Mert így elegánsabb, más oka nincs', 'Hogy ne törjön el', 'Hogy jobban látszódjon a címke'],
['Mi a „lecsengés” a kóstolásban?', 'Az íz megmaradása a nyelés után', 'A pohár koccintásának hangja', 'A bor színe', 'Az első korty'],
['Mi a bor „orra”?', 'Az illata', 'A savtartalma', 'A színe', 'A dugója'],
['Mit nevezünk a pohár falán lefutó bor „lábának” vagy „könnyének”?', 'Az alkohol és glicerin okozta csíkokat', 'A bor hibáját', 'A dugó darabjait', 'A borkövet'],
['Miért forgatjuk meg a bort a pohárban?', 'Hogy levegőzzön és jobban kiáradjon az illata', 'Hogy kihűljön', 'Hogy szénsavas legyen', 'Hogy ne üljön le a cukor'],
['Mit jelent, ha egy bor „testes”?', 'Telt, gazdag, súlyos érzetű a szájban', 'Sok benne a szénsav', 'Nagyon savas', 'Alacsony az alkoholtartalma'],
['Mit érzünk a tanninból a szájban?', 'Összehúzó, fanyar érzést', 'Édességet', 'Bizsergést', 'Sósságot'],
['Ki a sommelier?', 'Borszakértő, aki borokat ajánl és szolgál fel', 'A pince tulajdonosa', 'A szőlő szüretelője', 'A hordókészítő mester'],
['Mi a „Master of Wine” (MW)?', 'A borszakma egyik legrangosabb képesítése', 'Egy borverseny díja', 'Egy pezsgőmárka', 'Egy hordótípus'],
['Hogyan tároljuk a dugós borospalackot hosszú távon?', 'Fektetve, hűvös, sötét helyen', 'Állítva, napfényen', 'Fagyasztóban', 'A konyhában a tűzhely mellett'],
['Miért fektetve tároljuk a parafadugós bort?', 'Hogy a dugó ne száradjon ki', 'Hogy kevesebb helyet foglaljon', 'Hogy könnyebb legyen kinyitni', 'Hogy ne ülepedjen a seprő'],
['Mi a vakkóstolás?', 'Kóstolás úgy, hogy nem tudjuk, melyik bort isszuk', 'Kóstolás sötétben', 'Kóstolás bekötött szemmel, csak vízzel', 'Kóstolás étel nélkül'],
['Mit jelent, ha egy bor „ásványos”?', 'Kőre, sósságra, talajra emlékeztető jegyek érezhetők benne', 'Ásványvízzel keverték', 'Fémes íze van a hibától', 'Kőpalackban érlelték'],
['Milyen sorrendben érdemes borokat kóstolni egy este?', 'Könnyűtől a testesig, szárazból az édes felé', 'Édestől a szárazig', 'Vöröstől a fehérig', 'Mindegy a sorrend'],
['Mire jó a kóstolók közti víz és kenyér?', 'Semlegesíti a szájat a következő bor előtt', 'Csak a jóllakottságot szolgálja', 'Felerősíti az alkoholt', 'Édesebbé teszi a bort'],
['Mit jelent a „köpőcsésze” egy borkóstolón?', 'Edény, amibe a kóstolt bort ki lehet köpni', 'Egy borospohár-fajta', 'A dekantáló neve', 'A jégvödör'],
['Milyen az ideális borospince hőmérséklete?', 'Kb. 10–14 °C', 'Kb. 20–24 °C', 'Kb. 0–2 °C', 'Kb. 30 °C'],
// --- Bor és gasztronómia ---
['Melyik klasszikus párosítás a tokaji aszú mellé?', 'Libamáj', 'Halászlé', 'Rántott hús', 'Saláta'],
['Melyik sajttal párosítják klasszikusan a Sauternes-t?', 'Roquefort', 'Mozzarella', 'Trappista', 'Feta'],
['Melyik bor illik klasszikusan az osztrigához?', 'Chablis vagy pezsgő', 'Testes cabernet', 'Portói', 'Tokaji aszú'],
['Melyik bor illik klasszikusan a kecskesajthoz?', 'Sauvignon blanc (pl. Sancerre)', 'Portói', 'Amarone', 'Barolo'],
['Melyik bor illik klasszikusan a Stilton kéksajthoz?', 'Portói', 'Prosecco', 'Pinot grigio', 'Rozé'],
['Melyik bor illik jobban egy grillezett marhasteakhez?', 'Testes vörös, pl. cabernet sauvignon', 'Könnyű muskotály', 'Édes rizling', 'Moscato d’Asti'],
['Melyik bort ajánlanák klasszikusan a magyar halászléhez?', 'Kadarkát vagy könnyű vöröset', 'Tokaji aszút', 'Portóit', 'Édes pezsgőt'],
['Milyen bort érdemes csípős, fűszeres ételhez választani?', 'Gyümölcsös, kicsit édeskés fehéret', 'Nagyon tanninos vöröset', 'Magas alkoholú szeszezett bort', 'Erősen tölgyes chardonnay-t'],
['Mi a fröccs?', 'Bor és szódavíz keveréke', 'Bor és ásványvíz keveréke', 'Bor és gyümölcslé keveréke', 'Forralt bor'],
['Mennyi bor és szóda van egy kisfröccsben?', '1 dl bor + 1 dl szóda', '2 dl bor + 1 dl szóda', '1 dl bor + 2 dl szóda', '3 dl bor + 2 dl szóda'],
['Mennyi bor és szóda van egy nagyfröccsben?', '2 dl bor + 1 dl szóda', '1 dl bor + 1 dl szóda', '1 dl bor + 2 dl szóda', '3 dl bor + 1 dl szóda'],
['Mi a hosszúlépés?', '1 dl bor + 2 dl szóda', '2 dl bor + 1 dl szóda', '3 dl bor + 2 dl szóda', '1 dl bor + 9 dl szóda'],
['Mi a házmester?', '3 dl bor + 2 dl szóda', '2 dl bor + 3 dl szóda', '1 dl bor + 1 dl szóda', '5 dl bor + 1 dl szóda'],
['Mi a viceházmester?', '2 dl bor + 3 dl szóda', '3 dl bor + 2 dl szóda', '4 dl bor + 1 dl szóda', '1 dl bor + 4 dl szóda'],
['Ki találta fel a szódavizet gyártó eljárást Magyarországon?', 'Jedlik Ányos', 'Bláthy Ottó', 'Eötvös Loránd', 'Puskás Tivadar'],
['Melyik költőnek tulajdonítják a „fröccs” szó megalkotását?', 'Vörösmarty Mihály', 'Petőfi Sándor', 'Arany János', 'Ady Endre'],
['Mi a forralt bor alapja Magyarországon általában?', 'Vörösbor fűszerekkel', 'Pezsgő mézzel', 'Pálinka vízzel', 'Sör fahéjjal'],
['Melyik híres olasz koktél alapja a Prosecco és az Aperol?', 'Aperol Spritz', 'Negroni', 'Bellini', 'Mojito'],
['Melyik koktél készül Proseccóból és őszibarackpüréből?', 'Bellini', 'Mimosa', 'Kir', 'Sangria'],
['Mi a Mimosa?', 'Pezsgő narancslével', 'Bor kólával', 'Vodka narancslével', 'Rum mentával'],
['Mi a Kir?', 'Fehérbor feketeribizli-likőrrel', 'Vörösbor kólával', 'Pezsgő eperrel', 'Rozé szódával'],
['Melyik spanyol italban keverik a vörösbort gyümölcsökkel?', 'Sangria', 'Sherry', 'Cava', 'Horchata'],
['Mi a vegán bor?', 'Állati eredetű derítőszer nélkül készült bor', 'Szőlő nélkül készült bor', 'Alkoholmentes bor', 'Növényi édesítőszeres bor'],
['Mivel derítették hagyományosan a bort, ami miatt nem minden bor vegán?', 'Tojásfehérjével vagy zselatinnal', 'Cukorral', 'Liszttel', 'Sóval'],
// --- Néphagyomány, ünnepek ---
['Melyik szent napján kóstolják hagyományosan az újbort?', 'Szent Márton (november 11.)', 'Szent István (augusztus 20.)', 'Szent Iván (június 24.)', 'Szent Miklós (december 6.)'],
['Ki a szőlőművesek és a szőlő védőszentje, akinek napja május 25.?', 'Szent Orbán', 'Szent Márton', 'Szent Flórián', 'Szent Kristóf'],
['Melyik szent napjához (január 22.) kötődik a mondás: „Ha megcsordul Vince, tele lesz a pince”?', 'Szent Vince', 'Szent Orbán', 'Szent Pál', 'Szent Antal'],
['Mit jelent a „Vince-napi vesszővágás” hagyománya?', 'Vesszőt vágnak, és a rügyfakadásból jósolják a termést', 'Ekkor kezdik a szüretet', 'Ekkor töltik hordóba az újbort', 'Ekkor ültetnek új szőlőt'],
['Mi a szüreti bál?', 'A szüret befejezését ünneplő mulatság', 'Az újbor kóstolója', 'A szőlőtelepítés ünnepe', 'Egy borverseny'],
['Mi a présház?', 'A szőlő préselésére és a bor tárolására szolgáló épület a pince előtt', 'A pince alatti pihenő', 'A szőlőtőkék sora', 'A borkereskedés'],
['Mi a lopó?', 'Üveg- vagy tökeszköz bor kiemelésére a hordóból', 'Szőlőtolvaj', 'Egy kosárfajta', 'Egy bortároló polc'],
['Mi a „puttony” eredeti jelentése a szüreten?', 'Háton hordott szüreti edény', 'Egy bortípus', 'A hordó dugója', 'A pince ajtaja'],
['Mit jelent a „koccintás” egyik népi magyarázata?', 'Hogy a bort minden érzékszervünk, a fülünk is élvezze', 'Hogy kiderüljön, tele van-e a pohár', 'Hogy a bor hamarabb hűljön', 'Hogy elijessze a darazsakat'],
['Melyik római isten volt a bor istene?', 'Bacchus', 'Mars', 'Neptunus', 'Merkúr'],
['Hogyan hívták a görögök a bor istenét?', 'Dionüszosz', 'Zeusz', 'Apollón', 'Hermész'],
['Mit jelent a latin mondás: „In vino veritas”?', 'Borban az igazság', 'A bor az élet', 'Igyunk a barátságra', 'A bor öröme a szívé'],
// --- Különleges tudnivalók ---
['Mi a „gyöngyözőbor”?', 'Enyhén szénsavas bor, kisebb nyomással a pezsgőnél', 'Gyöngyökkel díszített palack', 'Egy édes desszertbor', 'Fehér vermut'],
['Mit jelent a „DHC” (Districtus Hungaricus Controllatus) jelölés?', 'Magyar eredetvédett, szabályozott borvidéki bor', 'Dunántúli házi cuvée', 'Díjnyertes hordós bor', 'Desszertbor-kategória'],
['Mit jelent az „OEM” jelölés a magyar borcímkén?', 'Oltalom alatt álló eredetmegjelölés', 'Országos export minőség', 'Organikus előállítás', 'Olaszrizling egyedi minőség'],
['Mi az „újbor”?', 'Az adott évi szüretből készült, fiatalon fogyasztott bor', 'Egy új szőlőfajta bora', 'Egy újonnan alapított pincészet bora', 'Egy alkoholmentes bor'],
['Mit jelent a „siller”?', 'Rozé és vörös közötti, rövid héjon áztatással készült bor', 'Egy pezsgőfajta', 'Egy fehér házasítás', 'Egy desszertbor'],
['Mi a vermut?', 'Fűszernövényekkel ízesített, szeszezett bor', 'Egy szőlőfajta', 'Egy pezsgőmárka', 'Egy pálinkafajta'],
['Mi a „pezsgősüveg alján lévő bemélyedés” neve?', 'Punt (fenékbehúzás)', 'Dugóház', 'Nyakgyűrű', 'Muselet'],
['Mi a pezsgős dugót tartó dróthálós kosárka neve?', 'Muselet (drótkosár)', 'Punt', 'Kapszula', 'Lopó'],
['Mi az a „terroir”?', 'A talaj, éghajlat, fekvés és emberi munka együttese, ami a bor jellegét adja', 'Egy francia hordótípus', 'Egy francia borospohár', 'A szüret kezdőnapja'],
['Melyik égtáj felé néző domboldal kap a legtöbb napfényt az északi féltekén?', 'Déli', 'Északi', 'Keleti', 'Nyugati'],
['Miért jó a szőlőnek a nagy tavak, folyók közelsége?', 'Kiegyenlítik a hőmérsékletet és visszaverik a fényt', 'Mert öntözni lehet belőlük', 'Mert távol tartják a madarakat', 'Mert sós a levegő'],
['Mi a „zöldszüret”?', 'A fürtök egy részének eltávolítása nyáron a jobb minőségért', 'A zöld szőlő szürete', 'A szüret utáni kerti munka', 'A szőlőlevél gyűjtése'],
['Mit jelent a „tőkénkénti terhelés”?', 'Hány fürtöt hagynak egy szőlőtőkén', 'A tőke súlyát', 'A permetszer mennyiségét', 'A hordó töltöttségét'],
['Mi a peronoszpóra?', 'Egy gombás szőlőbetegség', 'Egy szőlőfajta', 'Egy borhiba', 'Egy hordótípus'],
['Mi a lisztharmat?', 'Egy gombás szőlőbetegség, fehér bevonattal', 'Egy lisztes borhiba', 'Egy desszertbor', 'Egy pincepenész, ami jót tesz a bornak'],
['Mi a nemespenész a tokaji pincék falán?', 'Cladosporium cellare, ami szabályozza a pince páratartalmát', 'Káros gomba, amit el kell távolítani', 'A szőlő betegsége', 'Mesterséges festék'],
['Mi a borkősav kristályosodását megelőző eljárás neve?', 'Hidegstabilizálás', 'Derítés', 'Kénezés', 'Dekantálás'],
['Melyik ország adja a világ parafadugóinak nagy részét?', 'Portugália', 'Franciaország', 'Olaszország', 'Görögország'],
['Miből készül a parafadugó?', 'A paratölgy kérgéből', 'Műanyagból', 'Bükkfából', 'Gumiból'],
['Milyen zárás terjedt el Új-Zélandon és Ausztráliában a dugó helyett?', 'Csavaros kupak', 'Viaszpecsét', 'Üvegdugó', 'Koronazár'],
['Mi az „en primeur” vásárlás Bordeaux-ban?', 'A bor megvásárlása még palackozás előtt', 'Csak első osztályú borok vásárlása', 'Vásárlás a szüret napján', 'Vásárlás aukción'],
['Mikor metszik a szőlőt?', 'Télen, kora tavasszal, a nyugalmi időszakban', 'Nyáron, érés közben', 'Ősszel, szüret előtt', 'Virágzáskor'],
['Mikor virágzik általában a szőlő Magyarországon?', 'Május végén, június elején', 'Márciusban', 'Augusztusban', 'Októberben'],
['Mikor kezdődik általában a szüret Magyarországon?', 'Augusztus végétől októberig', 'Májusban', 'Decemberben', 'Februárban'],
['Mi a „zsendülés”?', 'Amikor a szőlőszem színt vált és puhulni kezd', 'A virágzás kezdete', 'A rügyfakadás', 'A lombhullás'],
['Hány évet kell várni egy újonnan telepített szőlő első jó terméséig?', 'Kb. 3 évet', 'Fél évet', '1 hónapot', 'Kb. 15 évet'],
['Kb. hány évig ad jó termést egy szőlőtőke?', 'Akár több évtizedig', 'Csak 2–3 évig', 'Csak egyszer terem', 'Pontosan 5 évig'],
['Mit jelent a címkén az „ó-tőkés” (old vines) kifejezés?', 'Idős szőlőtőkékről szüretelt bort', 'Régi recept szerint készült bort', 'Régóta palackban érlelt bort', 'Egy pincészet régi márkáját']
];
