// Guarda toda la app en el equipo para usarla sin internet.
// Si cambias cualquier archivo, sube el número de VERSION para que los equipos se actualicen.
const VERSION = 'grapa-4';
const ARCHIVOS = [
  './',
  'css/app.css',
  'fonts/bricolage.woff2',
  'fonts/instrument.woff2',
  'icons/adaptable-512.png',
  'icons/apple-180.png',
  'icons/icono-192.png',
  'icons/icono-512.png',
  'icons/icono.svg',
  'icons/logo.svg',
  'icons/rf.webp',
  'js/app.js',
  'js/imagen.js',
  'js/pdf-word.js',
  'js/pdf.js',
  'js/tema.js',
  'js/util.js',
  'js/word-pdf.js',
  'js/word-unir.js',
  'manifest.webmanifest',
  'vendor/docx-preview.min.js',
  'vendor/jszip.min.js',
  'vendor/pdf-lib.min.js',
  'vendor/pdf.min.js',
  'vendor/pdf.worker.min.js',
  'vendor/sortable.min.js',
  'vendor/standard_fonts/FoxitDingbats.pfb',
  'vendor/standard_fonts/FoxitFixed.pfb',
  'vendor/standard_fonts/FoxitFixedBold.pfb',
  'vendor/standard_fonts/FoxitFixedBoldItalic.pfb',
  'vendor/standard_fonts/FoxitFixedItalic.pfb',
  'vendor/standard_fonts/FoxitSerif.pfb',
  'vendor/standard_fonts/FoxitSerifBold.pfb',
  'vendor/standard_fonts/FoxitSerifBoldItalic.pfb',
  'vendor/standard_fonts/FoxitSerifItalic.pfb',
  'vendor/standard_fonts/FoxitSymbol.pfb',
  'vendor/standard_fonts/LiberationSans-Bold.ttf',
  'vendor/standard_fonts/LiberationSans-BoldItalic.ttf',
  'vendor/standard_fonts/LiberationSans-Italic.ttf',
  'vendor/standard_fonts/LiberationSans-Regular.ttf',
  'index.html',
];

self.addEventListener('install', e => e.waitUntil(caches.open(VERSION).then(c => c.addAll(ARCHIVOS.map(a => new Request(a, { cache: 'reload' }))))));
self.addEventListener('activate', e => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (k.startsWith('grapa-') && k !== VERSION) await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener('message', e => { if (e.data === 'actualizar') self.skipWaiting(); });
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith((async () => {
    const c = await caches.open(VERSION);
    const r = await c.match(e.request, { ignoreSearch: true });
    if (r) return r;
    if (e.request.mode === 'navigate') return fetch(e.request).catch(() => c.match('index.html'));
    return fetch(e.request);
  })());
});
