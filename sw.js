// Service worker: guarda la app en el celu para que funcione sin internet.
// Con internet trae siempre la última versión (y la guarda); sin internet usa la guardada.
const VERSION = 'pharmapp-v31';
const INBOX = 'pharmapp-compartido'; // lo que llega con "Compartir → Pharmapp" (v28)
const FILES = [
  './', 'index.html', 'styles.css', 'app.js', 'util.js', 'db.js', 'excel.js', 'drive.js', 'datos.js', 'visa.js', 'rendicion.js',
  'manifest.webmanifest', 'vendor/exceljs.min.js', 'vendor/jszip.min.js',
  'templates/rendicion.xlsx', 'templates/logo.jpeg',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/maskable-512.png', 'icons/apple-touch-icon.png'
];
self.addEventListener('install', e => {
  // cache: 'reload' evita copiar archivos viejos que el navegador tenga guardados
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION && k !== INBOX).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
// Compartir → Pharmapp (WhatsApp u otra app): guarda texto y archivos y abre la app para elegir cliente/equipo
async function recibirCompartido(req) {
  const id = Date.now().toString(36);
  try {
    const fd = await req.formData();
    const c = await caches.open(INBOX);
    const files = fd.getAll('files').filter(f => f && typeof f !== 'string' && f.size);
    const meta = { id, ts: Date.now(), title: String(fd.get('title') || ''), text: String(fd.get('text') || ''), url: String(fd.get('url') || ''),
      files: files.map((f, i) => ({ i, name: f.name || '', type: f.type || '', size: f.size })) };
    for (const [i, f] of files.entries()) await c.put(`./__compartido/${id}/${i}`, new Response(f, { headers: { 'content-type': f.type || 'application/octet-stream' } }));
    await c.put(`./__compartido/${id}/meta`, new Response(JSON.stringify(meta), { headers: { 'content-type': 'application/json' } }));
  } catch (err) { /* si falla, la app abre igual */ }
  return Response.redirect(new URL(`./?compartido=${id}`, self.registration.scope).href, 303);
}
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method === 'POST' && new URL(req.url).pathname.endsWith('/share-target')) { e.respondWith(recibirCompartido(req)); return; }
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith((async () => {
    const cache = await caches.open(VERSION);
    try {
      const ctrl = new AbortController();
      const t = setTimeout(() => ctrl.abort(), 4000); // con poca señal no esperamos de más
      const res = await fetch(req, { cache: 'no-cache', signal: ctrl.signal });
      clearTimeout(t);
      if (res.ok) cache.put(req, res.clone());
      return res;
    } catch (err) {
      return (await cache.match(req, { ignoreSearch: true })) || (await cache.match('index.html'));
    }
  })());
});
