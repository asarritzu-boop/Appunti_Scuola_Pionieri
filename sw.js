/* Service worker - Appunti Scuola Pionieri
   Per forzare l'aggiornamento dell'app sui dispositivi, cambia il numero di VERSIONE
   ogni volta che modifichi i file. */
const VERSIONE = 'v5';
const CACHE = 'appunti-sp-' + VERSIONE;

// Percorsi relativi alla posizione di sw.js (funziona nella sottocartella di GitHub Pages)
const FILE_BASE = [
  './',
  './index.html',
  './manifest.json',
  './icona-192.png',
  './icona-512.png',
  './firebase-bundle.js',
  './esporta.js'
];

// Installazione: salva i file di base per l'uso offline
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE)
      .then((cache) => cache.addAll(FILE_BASE))
      .then(() => self.skipWaiting())
  );
});

// Attivazione: elimina le vecchie versioni della cache
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((chiavi) => Promise.all(
        chiavi
          .filter((k) => k.startsWith('appunti-sp-') && k !== CACHE)
          .map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

// Richieste: prima la rete per le pagine (così vedi sempre l'ultima versione),
// prima la cache per tutto il resto (più veloce, funziona offline)
self.addEventListener('fetch', (event) => {
  const richiesta = event.request;

  if (richiesta.method !== 'GET') return;
  if (new URL(richiesta.url).origin !== self.location.origin) return;

  if (richiesta.mode === 'navigate') {
    event.respondWith(
      fetch(richiesta)
        .then((risposta) => {
          const copia = risposta.clone();
          caches.open(CACHE).then((cache) => cache.put('./index.html', copia));
          return risposta;
        })
        .catch(() => caches.match('./index.html'))
    );
    return;
  }

  event.respondWith(
    caches.match(richiesta).then((salvato) => {
      if (salvato) return salvato;
      return fetch(richiesta).then((risposta) => {
        if (risposta && risposta.ok) {
          const copia = risposta.clone();
          caches.open(CACHE).then((cache) => cache.put(richiesta, copia));
        }
        return risposta;
      });
    })
  );
});
