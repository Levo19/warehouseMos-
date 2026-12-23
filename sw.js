// ============================================================
// warehouseMos — Service Worker
// Cambia VERSION en cada deploy para invalidar caché
// ============================================================

// ── Firebase Cloud Messaging (background push) ─────────────
importScripts('https://www.gstatic.com/firebasejs/10.12.0/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/10.12.0/firebase-messaging-compat.js');

firebase.initializeApp({
  apiKey:            'AIzaSyA_gfynRxAmlbGgHWoioaj5aeaxnnywP88',
  projectId:         'proyectomos-push',
  messagingSenderId: '328735199478',
  appId:             '1:328735199478:web:947f338ae9716a7c049cd7'
});

const _fcmMsg = firebase.messaging();
// ⚠️ [740/755] NO llamar showNotification aquí para los avisos VISIBLES: llegaban DOS veces.
// El SDK de Firebase, al recibir un push cuyo payload trae `notification`, PRIMERO la muestra
// él mismo y RECIÉN DESPUÉS invoca este handler (firebase-messaging-compat 10.12.0). Mostrarla
// aquí otra vez la duplicaba. Este handler queda SOLO para los comandos data-only
// (audio_start, audio_stop, gps_locate), que el SDK no muestra: se reenvían al cliente.
_fcmMsg.onBackgroundMessage(payload => {
  if (payload.data && payload.data.action) {
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(clients => {
      clients.forEach(c => c.postMessage({ type: 'mos_command', data: payload.data }));
    });
  }
  // Aviso visible → ya lo mostró el SDK. No hacer nada más.
});

const VERSION = '2.13.616';
const CACHE   = 'warehouse-v' + VERSION;
// [egress] Cache dedicado de imágenes de Supabase Storage. Nombre que NO empieza con `warehouse-v` → el
//   cleanup por prefijo del activate NO lo borra → las fotos sobreviven a los updates de la app y NO se
//   re-descargan en cada deploy/sesión. Las fotos de WH tienen path ÚNICO (sin upsert) → URL inmutable.
const IMG_CACHE = 'wh-img-v1';

// Solo assets locales — CDN se cachea en el fetch handler al primer uso
const LOCAL_ASSETS = [
  './',
  './index.html',
  './reporte.html',
  './manifest.json',
  './version.json',
  // [perf sueltos] app.js/api.js/offline.js con el MISMO ?v= que index.html (== VERSION: bumpear juntos). Antes se
  // precacheaba './js/app.js' sin query y la pagina pide 'js/app.js?v=<version>' => el match exacto fallaba y solo
  // el ignoreSearch del fallback lo salvaba. Los demas js llevan su propio ?v= en index.html: los precachea con la
  // URL EXACTA _assetsVersionadosDe() (y su entrada sin query de abajo se descarta cuando aparece la versionada).
  './js/app.js?v=' + VERSION,
  './js/api.js?v=' + VERSION,
  './js/impresion-directa.js',
  // [FASE 3 storage] espejo-cola.js con el MISMO ?v= que index.html (== VERSION): se carga ANTES de offline.js.
  './js/espejo-cola.js?v=' + VERSION,
  './js/offline.js?v=' + VERSION,
  './js/scanner.js',
  './js/sounds.js',
  // [534] faltaban: sin ellos, un arranque sin red dejaba `Photos`/`Voice` inexistentes
  // → los onclick de foto (lightbox) lanzaban ReferenceError y el handler moría.
  './js/photos.js',
  './js/familia.js',
  './js/voice.js',
  './cargadores.html',
  './js/qrcode-generator.js',
  './js/sharesheet.js',
  './js/voucher.js',
  './js/cargadores.js',
  './js/chat-almacen.js',
];

// ── Instalar: cachear secuencial con reporte de progreso ──
// Cada asset cacheado dispara postMessage al cliente para mostrar
// barra de progreso real en el banner de update. Un fallo individual
// no aborta el install (Promise.allSettled mental).
// [perf sueltos] Assets propios VERSIONADOS que pide index.html (<script src> / <link href> relativos con ?v=): se
// precachean con la URL EXACTA (mismo query) y se descarta su gemela sin query de LOCAL_ASSETS. Si index.html no
// baja (sin red), devuelve [] y el install sigue con la lista fija de siempre.
async function _assetsVersionadosDe(pagina) {
  try {
    const res = await fetch(new Request(pagina, { cache: 'no-store' }));
    if (!res || !res.ok) return [];
    const html = await res.text();
    const out = [];
    const re = /<(?:script|link)\b[^>]*?\b(?:src|href)\s*=\s*"([^"]+)"/gi;
    let m;
    while ((m = re.exec(html))) {
      const u = m[1];
      if (/^(?:[a-z]+:|\/\/|\/|#)/i.test(u) || u.indexOf('?v=') === -1) continue;   // solo relativos propios con ?v=
      const rel = u.startsWith('./') ? u : './' + u;
      if (out.indexOf(rel) === -1) out.push(rel);
    }
    return out;
  } catch (_) { return []; }
}
// Ultimo recurso SIN RED: mismo path en NUESTRA cache aunque el ?v= difiera (solo cuando la red ya fallo).
async function _matchMismoPath(req) {
  try { if (new URL(req.url).pathname.endsWith('version.json')) return null; } catch (_) { return null; }   // version.json: nunca ignoreSearch
  try { const c = await caches.open(CACHE); return (await c.match(req, { ignoreSearch: true })) || null; } catch (_) { return null; }
}

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    let lista = LOCAL_ASSETS.slice();
    const desc = await _assetsVersionadosDe('./index.html');
    for (const u of desc) {
      const sinQ = u.split('?')[0];
      lista = lista.filter(x => x !== sinQ);
      if (lista.indexOf(u) === -1) lista.push(u);
    }
    const total = lista.length;
    let done = 0;
    async function _broadcast(payload) {
      const cs = await self.clients.matchAll({ includeUncontrolled: true, type: 'window' });
      cs.forEach(c => { try { c.postMessage(payload); } catch(_){} });
    }
    await _broadcast({ type: 'sw-install-progress', done: 0, total, version: VERSION });
    for (const url of lista) {
      try {
        await cache.add(new Request(url, { cache: 'no-store' }));
      } catch (err) {
        console.warn('[SW] No se pudo cachear:', url, err);
      }
      done++;
      await _broadcast({ type: 'sw-install-progress', done, total, version: VERSION });
    }
    await _broadcast({ type: 'sw-install-done', total, version: VERSION });
    // [v2.13.23] Auto-skipWaiting: el SW nuevo toma el lugar del viejo
    // SIN esperar mensaje desde la app. Esto evita "SW pegado" cuando el
    // frontend no manda SKIP_WAITING (por ejemplo si la app crasheó antes
    // de mostrar el banner, o el operador ignora el aviso varias veces).
    self.skipWaiting();
  })());
});

// ── Activar: borrar cachés viejos y reclamar clientes ───────
// [534 · BUG DE IDENTIDAD] Antes borraba TODA caché que no fuera la nuestra
// (`k !== CACHE`), y eso incluía `da-device-cache`: la TERCERA réplica del deviceId
// que mantiene device-auth (localStorage → IndexedDB → Cache Storage) justamente para
// sobrevivir a un "borrar datos del sitio". O sea: CADA update de versión le arrancaba
// una de las tres patas a la identidad del equipo. Si después se perdían localStorage e
// IndexedDB, el equipo generaba un deviceId NUEVO → quedaba PENDIENTE_APROBACION →
// mint-wh devuelve 401 → la app abre pero sin NINGÚN dato (catálogo/stock vacíos) y sin
// explicación. Ese es uno de los caminos a "a este equipo no le carga nada / no puedo
// ajustar stock" después de una actualización.
// Ahora solo purgamos NUESTRAS cachés versionadas; lo de terceros no se toca.
const _CACHE_PREFIX = 'warehouse-v';
self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys.filter(k => k.startsWith(_CACHE_PREFIX) && k !== CACHE).map(k => caches.delete(k))
      ))
      // [sin-transform] soltar las entradas del transformador que ya nadie pide (el resto de IMG_CACHE se conserva:
      // renombrarlo obligaría a re-descargar todas las fotos).
      .then(() => caches.open(IMG_CACHE))
      .then(c => c.keys().then(rs => Promise.all(rs.filter(r => r.url.includes('/storage/v1/render/image/')).map(r => c.delete(r)))))
      .catch(() => {})
      .then(() => self.clients.claim())
  );
});

// ── Fetch: caché primero, red como fallback ──────────────────
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);

  // [egress] Imágenes de Supabase Storage → CACHE-FIRST en IMG_CACHE dedicado. Las fotos de WH tienen path
  //   ÚNICO (sin upsert) → URL inmutable → cache-first coherente. Cada equipo baja cada thumbnail UNA vez, no
  //   en cada sesión (WH muestra listas con fotos todo el día = grueso del egress). SOLO /storage/v1/
  //   (imágenes); el resto de Supabase (datos/API) cae a la exclusión de abajo = SIEMPRE en vivo, jamás cacheado.
  if ((url.hostname.includes('supabase.co') || url.hostname.includes('supabase.in')) && url.pathname.startsWith('/storage/v1/')) {
    e.respondWith((async () => {
      try {
        const cache = await caches.open(IMG_CACHE);
        const hit = await cache.match(e.request);
        if (hit) return hit;
        // [sin-transform] se pide con CORS (el depósito es público) para ver el status REAL: una respuesta opaca
        // oculta un 404 de miniatura, quedaba cacheada para siempre y además infla la cuota. Si CORS falla, como antes.
        let res;
        try { res = await fetch(e.request.url, { mode: 'cors', credentials: 'omit' }); }
        catch (_) { res = await fetch(e.request); }
        try { if (res && (res.status === 200 || (res.status === 0 && !url.pathname.endsWith('.mini')))) cache.put(e.request, res.clone()).catch(() => {}); } catch (_) {}
        return res;
      } catch (_) {
        try { const c = await caches.open(IMG_CACHE); const h = await c.match(e.request); if (h) return h; } catch (_) {}
        return Response.error();
      }
    })());
    return;
  }

  // No interceptar GAS ni Supabase (son datos dinámicos / API). Supabase SIEMPRE va a la red
  // → evita servir datos VIEJOS cacheados (ej. la lista de pickup que mostraba "ayer").
  if (url.hostname.includes('google.com') || url.hostname.includes('googleusercontent.com') ||
      url.hostname.includes('supabase.co') || url.hostname.includes('supabase.in')) return;

  // version.json: siempre desde red. Si falla red, devolver caché o respuesta
  // de error explícita (NUNCA undefined — eso rompe respondWith).
  if (url.pathname.endsWith('version.json')) {
    e.respondWith(
      fetch(e.request).catch(async () => {
        const cached = await caches.match(e.request);
        return cached || new Response('{"version":"offline"}', {
          status: 503, headers: { 'Content-Type': 'application/json' }
        });
      })
    );
    return;
  }

  // [v2.13.343] CRÍTICOS (HTML/JS/manifest same-origin) = NETWORK-FIRST con timeout → así un
  // deploy nuevo llega en el siguiente refresh online y NO se queda pegado en cache (era cache-first).
  const path = url.pathname;
  const esCritico = url.origin === self.location.origin && (
    path === '/' || path.endsWith('/') || path.endsWith('.html') ||
    path.endsWith('.js') || path.endsWith('manifest.json')
  );
  if (esCritico) {
    // [perf sueltos] Mismo criterio que MOS:
    //   1) red con tope de 3 s;
    //   2) red lenta => SOLO la URL EXACTA de la cache (nunca un js de otra version bajo un HTML nuevo);
    //   3) sin match exacto => esperar la red completa (tope 15 s);
    //   4) la red fallo DE VERDAD => mismo path con otro ?v= en nuestra cache (_matchMismoPath, nunca version.json);
    //   5) documento => index.html cacheado; si no, Response.error().
    // (version.json no entra aqui: tiene su rama propia network-first arriba.)
    e.respondWith((async () => {
      const _guardar = (net) => {
        try {
          if (net && net.status === 200 && (net.type === 'basic' || net.type === 'cors')) {
            const clone = net.clone();
            caches.open(CACHE).then(c => c.put(e.request, clone)).catch(() => {});
          }
        } catch (_) {}
      };
      const netPromise = fetch(e.request).catch(() => null);   // nunca rechaza: null = la red fallo
      const _conTope = (p, ms) => Promise.race([p, new Promise(r => setTimeout(() => r(undefined), ms))]);   // undefined = tope
      try {
        const net = await _conTope(netPromise, 3000);
        if (net) { _guardar(net); return net; }
        const exacto = await caches.match(e.request);
        if (exacto) return exacto;
        const netFull = (net === undefined) ? await _conTope(netPromise, 15000) : null;
        if (netFull) { _guardar(netFull); return netFull; }
        // La red fallo de verdad (o supero 3 s + 15 s sin responder).
        const mismo = await _matchMismoPath(e.request);
        if (mismo) return mismo;
        if (e.request.destination === 'document') return (await caches.match('./index.html')) || Response.error();
        return Response.error();
      } catch (_) {
        const cached = (await caches.match(e.request)) || (await _matchMismoPath(e.request));
        if (cached) return cached;
        if (e.request.destination === 'document') return (await caches.match('./index.html')) || Response.error();
        return Response.error();
      }
    })());
    return;
  }

  // RESTO (imágenes, fuentes, CDN same-origin/cors) = cache-first (rápido + offline).
  e.respondWith(
    caches.match(e.request).then(cached => {
      if (cached) return cached;
      return fetch(e.request).then(res => {
        if (!res) return Response.error();
        if (res.status !== 200) return res;
        if (res.type !== 'basic' && res.type !== 'cors') return res;
        const clone = res.clone();
        caches.open(CACHE).then(c => c.put(e.request, clone)).catch(() => {});  // defensivo: nunca uncaught
        return res;
      }).catch(async () => {
        if (e.request.destination === 'document') {
          const indexCached = await caches.match('./index.html');
          return indexCached || Response.error();
        }
        return Response.error();
      });
    })
  );
});

// ── Mensaje SKIP_WAITING desde la app ───────────────────────
self.addEventListener('message', e => {
  if (e.data === 'SKIP_WAITING') self.skipWaiting();
});
