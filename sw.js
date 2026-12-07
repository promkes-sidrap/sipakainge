/* SIPAKAINGE - Service Worker (offline-first)
 * Tujuan: aplikasi tetap bisa DIBUKA saat tidak ada internet / sinyal lemah.
 * Data anak & antrean kirim disimpan aplikasi di IndexedDB (bukan di sini).
 * Naikkan VERSION setiap kali Anda mengganti file HTML di hosting.
 */
const VERSION = 'sipakainge-v15';
const CACHE = VERSION + '-shell';

const CDN_FIREBASE = [
  'https://www.gstatic.com/firebasejs/10.12.5/firebase-app-compat.js',
  'https://www.gstatic.com/firebasejs/10.12.5/firebase-firestore-compat.js'
];

self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    // File aplikasi (abaikan yang tidak ada)
    await Promise.all(['./', './index.html', './peta.js', './lokasi.html', './manifest.json', './icons/icon-192.png', './icons/icon-512.png', './icons/icon-maskable-192.png', './icons/icon-maskable-512.png', './icons/apple-touch-icon.png', './icons/favicon-64.png'].map(async u => {
      try {
        const r = await fetch(new Request(u, { cache: 'reload' }));
        if (r && r.ok) await cache.put(u, r);
      } catch (e) {}
    }));
    // Library Firebase dari CDN (perlu CORS agar bisa disimpan)
    await Promise.all(CDN_FIREBASE.map(async u => {
      try {
        const r = await fetch(u, { mode: 'cors' });
        if (r && r.ok) await cache.put(u, r);
      } catch (e) {}
    }));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k.startsWith('sipakainge-') && k !== CACHE).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});

// Halaman mengirim alamatnya sendiri supaya pasti ikut tersimpan (apa pun nama file HTML-nya)
self.addEventListener('message', event => {
  const d = event.data || {};
  if (d.type === 'CACHE_PAGE' && d.url) {
    event.waitUntil((async () => {
      try {
        const cache = await caches.open(CACHE);
        const r = await fetch(new Request(d.url, { cache: 'reload' }));
        if (r && r.ok) await cache.put(d.url, r);
      } catch (e) {}
    })());
  }
  if (d.type === 'SKIP_WAITING') self.skipWaiting();
});

function timeout(ms) {
  return new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), ms));
}

async function halamanDariCache(request) {
  return (
    (await caches.match(request, { ignoreSearch: true })) ||
    (await caches.match('./')) ||
    (await caches.match('./index.html')) ||
    Response.error()
  );
}

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Jangan campuri API data: Firestore, Apps Script, dsb.
  if (url.hostname.endsWith('googleapis.com') && !url.hostname.startsWith('fonts.')) return;
  if (url.hostname === 'script.google.com' || url.hostname.endsWith('googleusercontent.com')) return;

  // 1) Membuka halaman: coba internet maksimal 4 detik, kalau lambat/mati pakai salinan tersimpan
  if (req.mode === 'navigate') {
    event.respondWith((async () => {
      try {
        const r = await Promise.race([fetch(req), timeout(4000)]);
        // lokasi.html dibuka dengan tautan berbeda untuk tiap anak (?id=...): jangan simpan satu per satu
        if (r && r.ok && !url.pathname.endsWith('/lokasi.html')) {
          const copy = r.clone();
          caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {});
        }
        return r;
      } catch (e) {
        return halamanDariCache(req);
      }
    })());
    return;
  }

  // 2) Library Firebase CDN: pakai salinan tersimpan dulu
  if (url.hostname === 'www.gstatic.com' && url.pathname.includes('/firebasejs/')) {
    event.respondWith((async () => {
      const hit = await caches.match(req);
      if (hit) return hit;
      try {
        const r = await fetch(req);
        if (r && (r.ok || r.type === 'opaque')) {
          const copy = r.clone();
          caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {});
        }
        return r;
      } catch (e) {
        return Response.error();
      }
    })());
    return;
  }

  // 3) File lain dari situs yang sama (manifest, ikon, peta.js, dll): tampilkan cepat dari cache, perbarui di belakang
  if (url.origin === self.location.origin) {
    event.respondWith((async () => {
      const cache = await caches.open(CACHE);
      const hit = await cache.match(req);
      const jaringan = fetch(req).then(r => {
        if (r && r.ok) cache.put(req, r.clone());
        return r;
      }).catch(() => null);
      return hit || (await jaringan) || Response.error();
    })());
  }
});