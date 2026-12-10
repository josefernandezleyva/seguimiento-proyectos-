/* Seguimiento de Proyectos · Grupo Gloria — uso sin señal.
   Guarda la página (index.html) la última vez que se abrió con conexión y la sirve si no hay red.
   · Primero la red: si hay señal siempre se carga la versión publicada más reciente (no hay versiones viejas atascadas).
   · Solo se interceptan las pantallas de la aplicación (raíz o index.html). El complemento de Outlook, el servicio de datos
     (Apps Script, otro origen) y cualquier otra petición pasan sin tocarse. */
const CACHE = 'gloria-shell-v1';
self.addEventListener('install', e => { self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('gloria-shell-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET' || r.mode !== 'navigate') return;
  const u = new URL(r.url); if (u.origin !== self.location.origin) return;
  const p = u.pathname; if (!(p.endsWith('/') || p.endsWith('/index.html'))) return;        // p. ej. /outlook/panel.html no se toca
  const key = new URL('./index.html', self.registration.scope).href;
  e.respondWith(fetch(r).then(res => {
    if (res && res.ok && res.type === 'basic') { const cp = res.clone(); caches.open(CACHE).then(c => c.put(key, cp)).catch(() => {}); }
    return res;
  }).catch(() => caches.open(CACHE).then(c => c.match(key)).then(m => m || new Response('<!doctype html><meta charset="utf-8"><p style="font:16px system-ui;margin:24px">Sin conexión y la aplicación aún no se guardó en este equipo. Ábrela una vez con señal.</p>', { status: 503, headers: { 'Content-Type': 'text/html; charset=utf-8' } }))));
});
