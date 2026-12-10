const CACHE_NAME = 'reportgen-v9';
const ASSETS = [
  './',
  './index.html',
  './style.css',
  './logo.png',
  './logo.svg',
  './logo-maskable.png',
  './js/report-generator.js',
  './js/app.js',
  './manifest.json',
  './Templates/MVPanel.docx',
  './Templates/VCB.docx',
  './Templates/VCB_Tym.docx',
  './Templates/Ct1.docx',
  './Templates/Ct5.docx',
  './Templates/BbDlro.docx',
  './Templates/BbIr.docx',
  './Templates/Vt.docx',
  './Templates/Relay.docx',
  'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
  'https://cdn.jsdelivr.net/npm/pizzip@3.1.7/dist/pizzip.min.js',
  'https://cdn.jsdelivr.net/npm/docxtemplater@3.49.1/build/docxtemplater.js',
  'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js',
  'https://cdn.jsdelivr.net/npm/file-saver@2.0.5/dist/FileSaver.min.js'
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS)));
  self.skipWaiting();
});

// Remove old caches so the new design is served instead of the old cached files
self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  e.respondWith(
    caches.match(e.request).then((res) => res || fetch(e.request))
  );
});