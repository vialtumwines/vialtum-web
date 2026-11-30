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
