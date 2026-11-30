// Vialtum Pince – Cloudflare Worker
//
// A weboldal továbbra is egyetlen index.html; ez a kis "előtét" csak néhány
// címet szolgál ki okosabban:
//   /kostolo/<cím>-<dátum>  → ugyanaz az oldal, de a kóstoló saját címével,
//                             leírásával és képével (Facebook/Messenger/Google
//                             előnézethez), és a Google számára esemény-adatokkal
//   /                        → a főoldal, a közelgő kóstolók esemény-adataival
//   /sitemap.xml, /robots.txt → a keresőknek
//   /naptar.ics              → naptár-feliratkozás (a Google táblázatból)
// Minden más fájlt (képek, ikonok…) a Cloudflare közvetlenül ad ki.

const APPS_URL = 'https://script.google.com/macros/s/AKfycbzdPAZIq3GRCsQIAxnTF1qWYRhLijNftM0rRphKZF-u1I6pDKZBvzo3T0f3SPR-RPD-ng/exec';
const SITE = 'https://vialtumwines.hu';
const DEFAULT_IMAGE = SITE + '/og-kep.jpg';
const CACHE_SECONDS = 600;

export function eventSlug(ev){
  const base = String(ev.title || 'kostolo').toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60);
  return (base || 'kostolo') + '-' + ev.date;
}

export function escAttr(s){
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// Budapesti idő eltolása az adott napon (CET +01:00, nyári időszámítás CEST +02:00:
// március utolsó vasárnapjától október utolsó vasárnapjáig)
export function budapestOffset(dateISO){
  const [y, m, d] = dateISO.split('-').map(Number);
  const lastSunday = (month) => { const dt = new Date(Date.UTC(y, month, 0)); return dt.getUTCDate() - dt.getUTCDay(); };
  const md = m * 100 + d;
  const start = 300 + lastSunday(3), end = 1000 + lastSunday(10);
  return (md >= start && md < end) ? '+02:00' : '+01:00';
}

export function plainText(s, max){
  const t = String(s || '').replace(/\s+/g, ' ').trim();
  return t.length > max ? t.slice(0, max - 1).replace(/\s+\S*$/, '') + '…' : t;
}

export function eventJsonLd(ev, seatsTaken){
  const url = SITE + '/kostolo/' + eventSlug(ev);
  const full = !!ev.manualFull || (Number(ev.capacity) - (seatsTaken || 0)) <= 0;
  const start = ev.startTime && /^\d{2}:\d{2}$/.test(ev.startTime)
    ? `${ev.date}T${ev.startTime}:00${budapestOffset(ev.date)}` : ev.date;
  const obj = {
    '@context': 'https://schema.org',
    '@type': 'Event',
    name: ev.title,
    startDate: start,
    eventStatus: 'https://schema.org/EventScheduled',
    eventAttendanceMode: 'https://schema.org/OfflineEventAttendanceMode',
    location: {
      '@type': 'Place',
      name: 'Vialtum Pince',
      address: { '@type': 'PostalAddress', addressLocality: 'Dunaföldvár', postalCode: '7020', addressCountry: 'HU' }
    },
    image: [ev.image || DEFAULT_IMAGE],
    description: plainText(ev.description, 400) || `${ev.title} – borkóstoló a Vialtum Pincében, Dunaföldváron.`,
    offers: {
      '@type': 'Offer',
      url,
      price: String(ev.price || 0),
      priceCurrency: 'HUF',
      availability: full ? 'https://schema.org/SoldOut' : 'https://schema.org/InStock'
    },
    organizer: { '@type': 'Organization', name: 'Vialtum Pince', url: SITE },
    url
  };
  return obj;
}

function jsonLdScript(data){
  return '<script type="application/ld+json">' + JSON.stringify(data).replace(/</g, '\\u003c') + '</script>';
}

const HU_MONTHS = ['január','február','március','április','május','június','július','augusztus','szeptember','október','november','december'];
function huDate(iso){ const [y, m, d] = iso.split('-').map(Number); return `${y}. ${HU_MONTHS[m - 1]} ${d}.`; }

// A főoldal HTML-jébe beírja a kóstoló saját címét / leírását / képét, és az esemény-adatokat.
export function injectMeta(html, opts){
  let out = html;
  const setMeta = (re, value) => { out = out.replace(re, (m, a, b) => a + escAttr(value) + b); };
  if(opts.title){
    out = out.replace(/<title>[^<]*<\/title>/, '<title>' + escAttr(opts.title) + '</title>');
    setMeta(/(<meta property="og:title" content=")[^"]*(")/, opts.title);
  }
  if(opts.description){
    setMeta(/(<meta name="description" content=")[^"]*(")/, opts.description);
    setMeta(/(<meta property="og:description" content=")[^"]*(")/, opts.description);
  }
  if(opts.url){
    setMeta(/(<link rel="canonical" href=")[^"]*(")/, opts.url);
    setMeta(/(<meta property="og:url" content=")[^"]*(")/, opts.url);
  }
  if(opts.image){
    setMeta(/(<meta property="og:image" content=")[^"]*(")/, opts.image);
    setMeta(/(<meta name="twitter:image" content=")[^"]*(")/, opts.image);
    if(opts.image !== DEFAULT_IMAGE){
      out = out.replace(/<meta property="og:image:width"[^>]*>\s*/, '').replace(/<meta property="og:image:height"[^>]*>\s*/, '');
    }
  }
  if(opts.jsonLd && opts.jsonLd.length){
    out = out.replace('</head>', opts.jsonLd.map(jsonLdScript).join('\n') + '\n</head>');
  }
  return out;
}

async function fetchKey(key, ctx){
  const cache = caches.default;
  const cacheKey = new Request(SITE + '/__data/' + key);
  const hit = await cache.match(cacheKey);
  if(hit) return hit.json();
  let value = [];
  try{
    const res = await fetch(APPS_URL + '?key=' + encodeURIComponent(key), { redirect: 'follow' });
    const data = await res.json();
    value = data && data.value ? JSON.parse(data.value) : [];
  }catch(e){ value = []; }
  const resp = new Response(JSON.stringify(value), { headers: { 'content-type': 'application/json', 'cache-control': `max-age=${CACHE_SECONDS}` } });
  if(ctx) ctx.waitUntil(cache.put(cacheKey, resp.clone()));
  return value;
}

function todayBudapest(){
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Budapest' }).format(new Date());
}

async function loadEventsWithSeats(ctx){
  const [events, bookings] = await Promise.all([fetchKey('kostolo-esemenyek', ctx), fetchKey('kostolo-foglalasok', ctx)]);
  const taken = {};
  (bookings || []).forEach(b => { taken[b.eventId] = (taken[b.eventId] || 0) + Number(b.letszam || 0); });
  return { events: Array.isArray(events) ? events : [], taken };
}

async function indexHtml(env, request){
  const res = await env.ASSETS.fetch(new Request(new URL('/', request.url), { method: 'GET', headers: request.headers }));
  return res.text();
}

function htmlResponse(html, status){
  return new Response(html, { status: status || 200, headers: { 'content-type': 'text/html; charset=utf-8', 'cache-control': 'public, max-age=60' } });
}

export default {
  async fetch(request, env, ctx){
    const url = new URL(request.url);
    const path = url.pathname;

    if(path === '/naptar.ics'){
      const res = await fetch(APPS_URL + '?calendar=1', { redirect: 'follow' });
      return new Response(await res.text(), { headers: { 'content-type': 'text/calendar; charset=utf-8', 'cache-control': 'public, max-age=1800' } });
    }

    if(path === '/robots.txt'){
      return new Response(`User-agent: *\nAllow: /\nSitemap: ${SITE}/sitemap.xml\n`, { headers: { 'content-type': 'text/plain; charset=utf-8' } });
    }

    if(path === '/sitemap.xml'){
      const { events } = await loadEventsWithSeats(ctx);
      const today = todayBudapest();
      const urls = [`<url><loc>${SITE}/</loc><changefreq>daily</changefreq><priority>1.0</priority></url>`]
        .concat(events.filter(e => e.date >= today).map(e => `<url><loc>${SITE}/kostolo/${eventSlug(e)}</loc><changefreq>weekly</changefreq></url>`));
      return new Response(`<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">${urls.join('')}</urlset>`,
        { headers: { 'content-type': 'application/xml; charset=utf-8', 'cache-control': 'public, max-age=3600' } });
    }

    if(path === '/' || path === '/index.html' || path.startsWith('/kostolo/')){
      const [html, data] = await Promise.all([indexHtml(env, request), loadEventsWithSeats(ctx)]);
      const today = todayBudapest();
      if(path.startsWith('/kostolo/')){
        const slug = decodeURIComponent(path.slice('/kostolo/'.length).replace(/\/+$/, ''));
        const ev = data.events.find(e => eventSlug(e) === slug);
        if(!ev) return htmlResponse(html, 404);
        const title = `${ev.title} – ${huDate(ev.date)} | Vialtum Pince`;
        const desc = plainText(ev.description, 180) || `Borkóstoló a Vialtum Pincében, Dunaföldváron — ${huDate(ev.date)}${ev.startTime ? ', ' + ev.startTime : ''}. ${Number(ev.price).toLocaleString('hu-HU')} Ft/fő. Foglalj helyet online!`;
        return htmlResponse(injectMeta(html, {
          title, description: desc, url: SITE + '/kostolo/' + eventSlug(ev), image: ev.image || DEFAULT_IMAGE,
          jsonLd: ev.date >= today ? [eventJsonLd(ev, data.taken[ev.id])] : []
        }));
      }
      const upcoming = data.events.filter(e => e.date >= today).sort((a, b) => a.date.localeCompare(b.date)).slice(0, 20);
      return htmlResponse(injectMeta(html, { jsonLd: upcoming.map(e => eventJsonLd(e, data.taken[e.id])) }));
    }

    // Videók: részleges letöltés (Range) támogatása — az iPhone Safari enélkül
    // nem játssza le a videót. A statikus kiszolgáló a teljes fájlt adja, ebből
    // vágjuk ki a kért darabot.
    if(path.startsWith('/kepek/video/') && /\.mp4$/i.test(path)){
      const res = await env.ASSETS.fetch(new Request(url.toString(), { method: 'GET' }));
      if(!res.ok) return res;
      const headers = { 'content-type': 'video/mp4', 'accept-ranges': 'bytes', 'cache-control': 'public, max-age=604800' };
      const range = request.headers.get('range');
      const m = range && /^bytes=(\d*)-(\d*)$/.exec(range.trim());
      if(!m || request.method === 'HEAD'){
        if(request.method === 'HEAD'){ headers['content-length'] = res.headers.get('content-length') || ''; return new Response(null, { status: 200, headers }); }
        return new Response(res.body, { status: 200, headers });
      }
      const buf = await res.arrayBuffer();
      const size = buf.byteLength;
      let start, end;
      if(m[1] === ''){ const n = Number(m[2]); start = Math.max(0, size - n); end = size - 1; }
      else { start = Number(m[1]); end = m[2] === '' ? size - 1 : Math.min(Number(m[2]), size - 1); }
      if(!(start <= end) || start >= size){
        return new Response(null, { status: 416, headers: { 'content-range': `bytes */${size}`, 'accept-ranges': 'bytes' } });
      }
      headers['content-range'] = `bytes ${start}-${end}/${size}`;
      headers['content-length'] = String(end - start + 1);
      return new Response(buf.slice(start, end + 1), { status: 206, headers });
    }

    return env.ASSETS.fetch(request);
  }
};
