/* peta.js - Halaman "Peta" untuk SIPAKAINGE (kode terpisah dari index.html)
 *
 * Isi halaman:
 *  - Mode "Posyandu": penanda kotak berisi jumlah sasaran, warna = kategori risiko posyandu
 *    (hasil buildMesinRekap/calcIRW aplikasi), jadi selalu mengikuti data aplikasi.
 *  - Mode "Sasaran": titik rumah (hijau/kuning/merah/hitam) + rute + daftar yang belum bertitik.
 *  - Mode "Keduanya".
 *
 * Koordinat posyandu: titik awal dari Excel (TITIK_AWAL, di bawah) + titik GPS petugas di Firestore
 * (koleksi Lokasi_Posyandu, hanya ~32 dokumen) yang menggantikan titik awal. Nama posyandu, jumlah
 * sasaran, dan risiko TIDAK disimpan di sini: selalu dihitung dari data aplikasi.
 *
 * Koordinat rumah sasaran disimpan sebagai field di dokumen anak (Lat_Rumah, Lng_Rumah, Akurasi_Rumah,
 * Tgl_Lokasi, Sumber_Lokasi), jadi ikut sinkronisasi bertahap aplikasi dan halaman Peta TIDAK membaca
 * Firestore untuk titik sasaran (nol bacaan tambahan).
 */
(function () {
  'use strict';

  const KOL_ANAK = 'Lokasi_Sasaran';
  const KOL_POS = 'Lokasi_Posyandu';
  const LF_JS = 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.js';
  const LF_CSS = 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.css';
  const WARNA = { HIJAU: '#10b981', KUNING: '#f59e0b', MERAH: '#ef4444', HITAM: '#16213a' };
  const URUT = ['HIJAU', 'KUNING', 'MERAH', 'HITAM'];
  const MAKS_RUTE = 9;       // batas titik per rute Google Maps
  const MAKS_DAFTAR = 60;    // batas kartu sasaran yang digambar
  const LIMIT_TITIK = 150;   // di mode Sasaran, tanpa pilihan posyandu, titik sebanyak ini disembunyikan
  const JARAK_CURIGA = 40;   // meter: dua posyandu sedekat ini ditandai "perlu dicek"

  // Titik awal posyandu dari file Excel: "DESA|POSYANDU" -> [lat, lng]
  const TITIK_AWAL = {"ARAWA|PYD SERUNI 1-ARAWA":[-3.9090756,119.757208],"ARAWA|PYD SERUNI 2-ARAWA":[-3.910512,119.755224],"ARAWA|PYD SERUNI 3-ARAWA":[-3.903187,119.761733],"BANGKAI|PYD ANGGREK 1-BANGKAI":[-3.905022,119.733954],"BANGKAI|PYD ANGGREK 2-BANGKAI":[-3.905022,119.733954],"BANGKAI|PYD ANGGREK 3-BANGKAI":[-3.881546,119.737805],"BANGKAI|PYD ANGGREK 4-BANGKAI":[-3.868228,119.744377],"BANGKAI|PYD ANGGREK 5-BANGKAI":[-3.913434,119.736278],"BATU LAPPA|PYD TERATAI 1-BATULAPPA":[-3.912994,119.760588],"BATU LAPPA|PYD TERATAI 2-BATULAPPA":[-3.942818,119.762622],"BATU LAPPA|PYD TERATAI 3-BATULAPPA":[-3.9172207,119.7624854],"BATU LAPPA|PYD TERATAI 4-BATULAPPA":[-3.9136218,119.7684196],"BUAE|PYD CEMPAKA 1-BUAE":[-3.870724,119.776523],"BUAE|PYD CEMPAKA 2-BUAE":[-3.978931,119.769134],"BUAE|PYD CEMPAKA 3-BUAE":[-3.975682,119.769299],"BUAE|PYD CEMPAKA 4-BUAE":[-3.971002,119.770118],"CARAWALI|PYD BANSAI 2-CARAWALI":[-3.8709402,119.7923621],"CARAWALI|PYD BONSAI 1-CARAWALI":[-3.870683,119.776521],"CIRO-CIROE|PYD KAMBOJA 1-CIRO-CIROE":[-3.8803274,119.7507986],"CIRO-CIROE|PYD KAMBOJA 2-CIRO-CIROE":[-3.88277,119.756042],"LAINUNGAN|PYD MELATI 1-LAINUNGAN":[-3.942458,119.688226],"LAINUNGAN|PYD MELATI 2-LAINUNGAN":[-3.942458,119.688226],"LAWAWOI|PYD ASOKA 1-LAWAWOI":[-3.901433,119.72857],"LAWAWOI|PYD ASOKA 2-LAWAWOI":[-3.901433,119.72857],"LAWAWOI|PYD ASOKA 3-LAWAWOI":[-3.913793,119.711955],"LAWAWOI|PYD ASOKA 4-LAWAWOI":[-3.920377,119.720706],"MATTIROTASI|PYD DAHLIA 1-MATTIROTASI":[-3.961446,119.670774],"MATTIROTASI|PYD DAHLIA 2-MATTIROTASI":[-3.9572837,119.6812101],"MATTIROTASI|PYD DAHLIA 3-MATTIROTASI":[-3.990292,119.726578],"ULUALE|PYD MAWAR 1-ULUALE":[-3.900639,119.744043],"ULUALE|PYD MAWAR 2-ULUALE":[-3.906156,119.742973],"ULUALE|PYD MAWAR 3-ULUALE":[-3.909335,119.73892]};

  let peta = null, lapisAnak = null, lapisPos = null, kanvas = null;
  let lokasi = {};           // APP_ID -> {lat,lng,acc,t}
  let lokPos = {};           // id dokumen posyandu -> {lat,lng,acc,t,src}
  let lokasiDimuat = false, kerangkaSiap = false;
  let terlihat = [], posTerlihat = [], posIndex = {};
  let mode = 'POSYANDU';     // POSYANDU | SASARAN | KEDUANYA
  const filter = { desa: 'SEMUA', pos: 'SEMUA', warna: new Set(URUT), kat: 'SEMUA' };

  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const pc = s => (typeof window.properCase === 'function' ? window.properCase(s) : String(s || ''));
  const info = msg => (typeof window.toast === 'function' ? window.toast(msg) : alert(msg));
  const norm = s => String(s == null ? '' : s).toUpperCase().replace(/\s+/g, ' ').trim();
  const kunci = (d, p) => norm(d) + '|' + norm(p);
  const idDok = k => k.replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
  const kelompokUsia = a => (typeof kategoriUmur === 'function' ? kategoriUmur(a.UMUR_BULAN) : 'BALITA');

  function jarakM(p, q) {
    const R = 6371000, rad = Math.PI / 180;
    const dLat = (q.lat - p.lat) * rad, dLng = (q.lng - p.lng) * rad;
    const h = Math.sin(dLat / 2) ** 2 + Math.cos(p.lat * rad) * Math.cos(q.lat * rad) * Math.sin(dLng / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
  }

  /* ---------- data sasaran dari aplikasi lama ---------- */
  function sasaran() {
    const data = (typeof anakData !== 'undefined') ? anakData : [];
    return data.filter(a => {
      if (typeof isNoBukuValid === 'function' && !isNoBukuValid(a.No_Buku)) return false;
      if (typeof kategoriUmur === 'function' && kategoriUmur(a.UMUR_BULAN) === 'LAINNYA') return false;
      return true;
    });
  }
  function warna(a) {
    try { const w = String(getStatus(a)).toUpperCase(); return WARNA[w] ? w : 'HIJAU'; }
    catch (e) { return 'HIJAU'; }
  }

  /* ---------- Firestore ---------- */
  function db() {
    if (typeof initFirebase === 'function') initFirebase();
    if (typeof firebase === 'undefined' || !firebase.apps.length) throw new Error('Firebase belum siap');
    return firebase.firestore();
  }
  // Hanya titik posyandu (sekitar 32 dokumen). Titik rumah sasaran sudah ada di data anak aplikasi.
  async function muatLokasi() {
    const sp = await db().collection(KOL_POS).get();
    const p = {};
    sp.forEach(x => { const v = x.data(); if (typeof v.lat === 'number' && typeof v.lng === 'number') p[x.id] = v; });
    lokPos = p; lokasiDimuat = true;
  }
  async function siapkanBackup() { if (!lokasiDimuat) await muatLokasi(); }

  // titik rumah dari field di dokumen anak
  function lokasiAnak(a) {
    if (a.Lat_Rumah === '' || a.Lat_Rumah == null || a.Lng_Rumah === '' || a.Lng_Rumah == null) return null;
    const la = Number(a.Lat_Rumah), ln = Number(a.Lng_Rumah);
    if (!isFinite(la) || !isFinite(ln)) return null;
    return { lat: la, lng: ln, acc: Number(a.Akurasi_Rumah) || 0, t: a.Tgl_Lokasi || null, src: a.Sumber_Lokasi || '' };
  }
  function bangunLokasi(semua) {
    const m = {};
    semua.forEach(a => { const l = lokasiAnak(a); if (l) m[a.APP_ID] = l; });
    lokasi = m;
  }
  function tglDari(t) {
    try { if (!t) return null; const d = t.toDate ? t.toDate() : new Date(t); return isNaN(d) ? null : d; } catch (e) { return null; }
  }

  // Sekali jalan (opsional): pindahkan titik lama dari koleksi Lokasi_Sasaran ke field di dokumen anak.
  // Cara pakai: buka Console browser lalu ketik  PetaSasaran.migrasiLokasiLama()
  async function migrasiLokasiLama() {
    const d = db();
    const koleksi = (typeof FIRESTORE_COLLECTION !== 'undefined') ? FIRESTORE_COLLECTION : 'Imunisasi_YA';
    const snap = await d.collection(KOL_ANAK).get();
    let ok = 0, lewat = 0;
    for (const x of snap.docs) {
      const v = x.data();
      if (typeof v.lat !== 'number' || typeof v.lng !== 'number') { lewat++; continue; }
      let iso = new Date().toISOString();
      try { if (v.t && v.t.toDate) iso = v.t.toDate().toISOString(); } catch (e) { }
      try {
        await d.collection(koleksi).doc(x.id).update({ Lat_Rumah: v.lat, Lng_Rumah: v.lng, Akurasi_Rumah: v.acc || 0, Tgl_Lokasi: iso, Sumber_Lokasi: v.src || 'SASARAN', Updated_At: new Date().toISOString() });
        ok++;
      } catch (e) { lewat++; }
    }
    info(`Migrasi selesai: ${ok} titik dipindahkan, ${lewat} dilewati.`);
    return { ok, lewat };
  }

  /* ---------- Leaflet (dimuat hanya saat halaman Peta dibuka) ---------- */
  let janjiLeaflet = null;
  function muatLeaflet() {
    if (window.L) return Promise.resolve();
    if (janjiLeaflet) return janjiLeaflet;
    janjiLeaflet = new Promise((ok, gagal) => {
      const css = document.createElement('link');
      css.rel = 'stylesheet'; css.href = LF_CSS; document.head.appendChild(css);
      const js = document.createElement('script');
      js.src = LF_JS; js.onload = ok;
      js.onerror = () => { janjiLeaflet = null; gagal(new Error('Leaflet gagal dimuat')); };
      document.head.appendChild(js);
    });
    return janjiLeaflet;
  }

  /* ---------- tampilan ---------- */
  function suntikCSS() {
    const st = document.createElement('style');
    st.textContent = `
      .bottom-nav{grid-template-columns:repeat(5,1fr)!important}
      #ptMap{height:56vh;min-height:320px;border-radius:12px;border:1px solid var(--border);margin:8px 0;position:relative;z-index:0}
      .pt-modes{display:grid;grid-template-columns:repeat(3,1fr);gap:0;margin-bottom:8px;border:1px solid var(--blue);border-radius:10px;overflow:hidden}
      .pt-modes button{border:0;background:#fff;color:var(--blue);padding:9px 4px;font-size:13px;font-weight:900}
      .pt-modes button.aktif{background:var(--blue);color:#fff}
      .pt-bar{display:grid;grid-template-columns:1fr auto auto;gap:7px;margin-bottom:8px}
      .pt-bar2{display:grid;grid-template-columns:1fr;gap:7px;margin-bottom:8px}
      .pt-chips{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:6px}
      .pt-chip{display:inline-flex;align-items:center;gap:5px;border:1px solid var(--border);background:#fff;border-radius:999px;padding:5px 10px;font-size:12px;font-weight:900}
      .pt-chip input{width:auto;margin:0;padding:0}
      .pt-dot{width:11px;height:11px;border-radius:999px;display:inline-block;border:1px solid #fff;box-shadow:0 0 0 1px #cbd5e1}
      .pt-info{font-size:12px;color:#475569;font-weight:700;margin:2px 0 4px;line-height:1.5}
      .pt-rute{display:grid;grid-template-columns:1fr auto;gap:7px}
      .pt-btn{border:1px solid var(--border);background:#f8fafc;color:var(--blue);border-radius:8px;padding:7px 10px;font-size:12px;font-weight:900}
      .pt-btn.utama{background:var(--blue);border-color:var(--blue);color:#fff}
      .pt-pos{width:34px;height:34px;border-radius:9px;display:flex;align-items:center;justify-content:center;font:900 13px Arial,sans-serif;border:3px solid #fff;box-shadow:0 1px 5px rgba(0,0,0,.45)}
      .pt-pos.u{border:2px dashed #0f172a;opacity:.92}
      .pt-pos.w{box-shadow:0 0 0 3px #f97316,0 1px 5px rgba(0,0,0,.4)}
      .pt-note{font-size:11px;font-weight:800;margin-top:2px}
    `;
    document.head.appendChild(st);
  }

  function buatKerangka() {
    if (kerangkaSiap) return;
    kerangkaSiap = true;
    $('viewPeta').innerHTML = `<main>
      <div class="pt-modes" id="ptModes">
        <button data-mode="POSYANDU" class="aktif">Posyandu</button>
        <button data-mode="SASARAN">Sasaran</button>
        <button data-mode="KEDUANYA">Keduanya</button>
      </div>
      <div class="pt-bar">
        <select id="ptDesa"><option value="SEMUA">Semua Desa/Kelurahan</option></select>
        <button class="icon-btn" id="ptRefresh" title="Muat ulang titik">↻</button>
        <button class="icon-btn" id="ptSalinPos" title="Salin daftar posyandu (untuk ditempel ke Excel)">📋</button>
      </div>
      <div class="pt-bar2"><select id="ptPos"><option value="SEMUA">Semua Posyandu</option></select></div>
      <div id="ptTerpilih" style="display:none;margin-bottom:6px"></div>
      <div class="pt-bar2" id="ptKatWrap">
        <select id="ptKat">
          <option value="SEMUA">Risiko: semua usia</option>
          <option value="BAYI">Risiko: bayi saja</option>
          <option value="BADUTA">Risiko: baduta saja</option>
          <option value="BALITA">Risiko: balita saja</option>
        </select>
      </div>
      <div class="pt-chips" id="ptChips">${URUT.map(w =>
        `<label class="pt-chip"><input type="checkbox" value="${w}" checked><span class="pt-dot" style="background:${WARNA[w]}"></span>${w.charAt(0) + w.slice(1).toLowerCase()}</label>`).join('')}</div>
      <div class="pt-info" id="ptInfo">Memuat…</div>
      <div id="ptMap"></div>
      <div class="pt-rute">
        <button class="pt-btn utama" id="ptRute">🧭 Rute kunjungan (titik yang tampil)</button>
        <select id="ptKel" style="width:auto"></select>
      </div>

      <div id="ptPanelPos">
        <div class="section-small" id="ptPosJudul" style="margin-top:12px">POSYANDU</div>
        <section id="ptPosList"></section>
      </div>

      <div id="ptPanelAnak">
        <input id="ptCari" placeholder="🔍 Cari nama anak / orang tua / no. buku untuk tandai atau perbarui titik" style="margin:10px 0 6px">
        <div class="section-small" id="ptBelumJudul">BELUM ADA TITIK</div>
        <section id="ptBelum"></section>
      </div>
    </main>`;

    $('ptModes').onclick = e => {
      const b = e.target.closest('button[data-mode]'); if (!b) return;
      setMode(b.dataset.mode);
      render(true);
    };
    $('ptDesa').onchange = e => { filter.desa = e.target.value; filter.pos = 'SEMUA'; render(true); };
    $('ptPos').onchange = e => {
      filter.pos = e.target.value;
      if (filter.pos !== 'SEMUA' && mode === 'POSYANDU') setMode('KEDUANYA');
      render(true);
    };
    $('ptTerpilih').onclick = e => { if (e.target.closest('button')) { filter.pos = 'SEMUA'; render(true); } };
    $('ptKat').onchange = e => { filter.kat = e.target.value; render(false); };
    $('ptChips').onchange = () => {
      filter.warna = new Set([...document.querySelectorAll('#ptChips input:checked')].map(i => i.value));
      render(false);
    };
    $('ptRefresh').onclick = async () => {
      try {
        if (typeof tarikFirestore === 'function') await tarikFirestore();   // sinkron bertahap: hanya data yang berubah
        await muatLokasi();                                                  // titik posyandu (kecil)
        info('Titik diperbarui.');
      } catch (e) { info('Gagal memuat titik: ' + (e.message || e)); }
      render(true);
    };
    $('ptRute').onclick = rute;
    $('ptSalinPos').onclick = salinDaftarPosyandu;
    let tunda = null;
    $('ptCari').oninput = () => { clearTimeout(tunda); tunda = setTimeout(() => render(false), 250); };

    $('ptBelum').onclick = e => {
      const b = e.target.closest('button[data-aksi]'); if (!b) return;
      const a = sasaran().find(x => String(x.APP_ID) === b.dataset.id); if (!a) return;
      if (b.dataset.aksi === 'tandai') tandaiPetugas(a);
      else if (b.dataset.aksi === 'wa') kirimWA(a);
      else salinTautan(a);
    };
    $('ptPosList').onclick = e => {
      const b = e.target.closest('button[data-aksi]'); if (!b) return;
      const it = posIndex[b.dataset.k]; if (!it) return;
      if (b.dataset.aksi === 'tandai') tandaiPos(it);
      else if (b.dataset.aksi === 'rute') window.open(gmaps(it.titik), '_blank', 'noopener');
      else if (b.dataset.aksi === 'lihat') lihatSasaran(it);
      else if (b.dataset.aksi === 'sasaran') tampilkanSasaran(it);
      else if (b.dataset.aksi === 'peta') { if (it.titik) peta.setView([it.titik.lat, it.titik.lng], 17); window.scrollTo({ top: 0, behavior: 'smooth' }); }
    };
  }

  function setMode(m) {
    mode = m;
    document.querySelectorAll('#ptModes button').forEach(x => x.classList.toggle('aktif', x.dataset.mode === m));
  }
  function tampilkanSasaran(it) {
    filter.desa = it.desa; filter.pos = it.k;
    setMode('KEDUANYA');
    if (peta) peta.closePopup();
    render(true);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function siapkanPeta() {
    if (peta) return;
    peta = L.map('ptMap').setView([-3.9, 119.75], 12);
    L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap' }).addTo(peta);
    kanvas = L.canvas({ padding: 0.5 });
    lapisAnak = L.layerGroup().addTo(peta);
    lapisPos = L.layerGroup().addTo(peta);
    peta.on('popupopen', e => {
      const root = e.popup.getElement(); if (!root) return;
      const el = root.querySelector('.pt-detail');
      if (el) el.onclick = ev => { ev.preventDefault(); if (typeof openDetailAnak === 'function') openDetailAnak(el.dataset.id); };
      const pb = root.querySelector('.pt-perbarui');
      if (pb) pb.onclick = ev => { ev.preventDefault(); const a = sasaran().find(x => String(x.APP_ID) === pb.dataset.id); if (a) tandaiPetugas(a); };
      const pp = root.querySelector('.pt-upos');
      if (pp) pp.onclick = ev => { ev.preventDefault(); const it = posIndex[pp.dataset.k]; if (it) tandaiPos(it); };
      const pt = root.querySelector('.pt-tampil');
      if (pt) pt.onclick = ev => { ev.preventDefault(); const it = posIndex[pt.dataset.k]; if (it) tampilkanSasaran(it); };
      const pl = root.querySelector('.pt-lihat');
      if (pl) pl.onclick = ev => { ev.preventDefault(); const it = posIndex[pl.dataset.k]; if (it) lihatSasaran(it); };
    });
  }

  function isiDesa(semua) {
    const sel = $('ptDesa');
    const daftar = [...new Set(semua.map(a => a.DESA).filter(Boolean))].sort((a, b) => String(a).localeCompare(String(b), 'id'));
    sel.innerHTML = '<option value="SEMUA">Semua Desa/Kelurahan</option>' + daftar.map(d => `<option value="${esc(d)}">${esc(d)}</option>`).join('');
    sel.value = daftar.includes(filter.desa) ? filter.desa : 'SEMUA';
    filter.desa = sel.value;
  }

  function isiPos(semua) {
    const sel = $('ptPos');
    const ada = {};
    semua.filter(a => filter.desa === 'SEMUA' || a.DESA === filter.desa).forEach(a => { ada[kunci(a.DESA, a.POSYANDU)] = a.POSYANDU || '-'; });
    const daftar = Object.entries(ada).sort((x, y) => String(x[1]).localeCompare(String(y[1]), 'id', { numeric: true }));
    sel.innerHTML = '<option value="SEMUA">Semua Posyandu</option>' + daftar.map(([k, n]) => `<option value="${esc(k)}">${esc(n)}</option>`).join('');
    if (!ada[filter.pos]) filter.pos = 'SEMUA';
    sel.value = filter.pos;
  }

  function gmaps(l) {
    return `https://www.google.com/maps/dir/?api=1&destination=${l.lat},${l.lng}&travelmode=driving`;
  }

  /* ---------- POSYANDU: titik, risiko, jumlah sasaran ---------- */
  function titikPos(desa, pos) {
    const k = kunci(desa, pos);
    const v = lokPos[idDok(k)];
    if (v) return { lat: v.lat, lng: v.lng, acc: v.acc || 0, t: v.t, verif: v.src === 'PETUGAS', asal: v.src === 'PETUGAS' ? 'PETUGAS' : 'AWAL' };
    const a = TITIK_AWAL[k];
    if (a) return { lat: a[0], lng: a[1], acc: 0, t: null, verif: false, asal: 'AWAL' };
    return null;
  }

  // posyandu yang titiknya hampir sama dengan posyandu lain (kemungkinan salah salin)
  function cariKembar(semuaKey) {
    const daftar = semuaKey.map(x => ({ k: x.k, nama: x.pos, t: x.titik })).filter(x => x.t);
    const hasil = {};
    for (let i = 0; i < daftar.length; i++) for (let j = i + 1; j < daftar.length; j++) {
      if (jarakM(daftar[i].t, daftar[j].t) < JARAK_CURIGA) {
        (hasil[daftar[i].k] = hasil[daftar[i].k] || []).push(daftar[j].nama);
        (hasil[daftar[j].k] = hasil[daftar[j].k] || []).push(daftar[i].nama);
      }
    }
    return hasil;
  }

  function hitungRekap(data) {
    // memakai rekap bawaan aplikasi supaya warna/persentase sama dengan halaman Pantau
    const rek = {};
    try {
      const mesin = buildMesinRekap(data);
      Object.entries(mesin.desa).forEach(([d, dv]) => Object.entries(dv.posyandu).forEach(([p, pv]) => { rek[kunci(d, p)] = pv; }));
      return rek;
    } catch (e) { /* cadangan di bawah */ }
    const grup = {};
    data.forEach(a => {
      const k = kunci(a.DESA, a.POSYANDU);
      const g = grup[k] || (grup[k] = { total: 0, status: { HITAM: 0, MERAH: 0, KUNING: 0, HIJAU: 0 } });
      g.total++; g.status[warna(a)]++;
    });
    Object.values(grup).forEach(g => {
      const r = (typeof calcIRW === 'function') ? calcIRW(g.status) : { cakupan: 0, irw: 0, kategori: 'HITAM' };
      g.pidl = r.cakupan; g.irw = r.irw; g.kategori = r.kategori;
    });
    return grup;
  }

  function dataPosyandu() {
    const semuaSasaran = sasaran();
    // daftar posyandu mengikuti data aplikasi (bukan file Excel)
    const infoPos = {};
    semuaSasaran.forEach(a => {
      const k = kunci(a.DESA, a.POSYANDU);
      const r = infoPos[k] || (infoPos[k] = { k, desa: a.DESA || '-', pos: a.POSYANDU || '-', bayi: 0, baduta: 0, balita: 0, total: 0, adaTitik: 0 });
      const kt = kelompokUsia(a);
      if (kt === 'BAYI') r.bayi++; else if (kt === 'BADUTA') r.baduta++; else r.balita++;
      r.total++; if (lokasi[a.APP_ID]) r.adaTitik++;
    });
    Object.values(infoPos).forEach(r => { r.titik = titikPos(r.desa, r.pos); });
    const kembar = cariKembar(Object.values(infoPos));

    const dipakai = filter.kat === 'SEMUA' ? semuaSasaran : semuaSasaran.filter(a => kelompokUsia(a) === filter.kat);
    const rek = hitungRekap(dipakai);
    return Object.values(infoPos)
      .filter(r => filter.desa === 'SEMUA' || r.desa === filter.desa)
      .map(r => {
        const pv = rek[r.k] || null;
        r.w = pv ? pv.kategori : null;
        r.pidl = pv ? Number(pv.pidl || 0) : 0;
        r.status = pv ? pv.status : null;
        r.nSasaranDipakai = pv ? pv.total : 0;
        r.kembar = kembar[r.k] || null;
        return r;
      });
  }

  function ikonPos(it) {
    const bg = it.w ? WARNA[it.w] : '#94a3b8';
    const fg = it.w === 'KUNING' ? '#1f2937' : '#fff';
    const cls = 'pt-pos ' + (it.titik && it.titik.verif ? 'v' : 'u') + (it.kembar ? ' w' : '');
    return L.divIcon({ className: '', html: `<div class="${cls}" style="background:${bg};color:${fg}">${it.total}</div>`, iconSize: [34, 34], iconAnchor: [17, 17], popupAnchor: [0, -18] });
  }

  function catatTitik(it) {
    if (!it.titik) return '<span style="color:#9f1239">Belum ada titik. Tandai saat berkunjung ke posyandu.</span>';
    let s;
    if (it.titik.verif) {
      let tgl = '';
      try { const d = tglDari(it.titik.t); if (d) tgl = ' · ' + d.toLocaleDateString('id-ID'); } catch (e) { }
      s = `<span style="color:#059669">✓ Titik GPS petugas (±${Math.round(it.titik.acc || 0)} m${esc(tgl)})</span>`;
    } else {
      s = '<span style="color:#64748b">Titik awal dari Excel, belum diverifikasi</span>';
    }
    if (it.kembar) s += `<br><span style="color:#c2410c">⚠ Perlu dicek: titik hampir sama dengan ${esc(it.kembar.join(', '))}</span>`;
    return s;
  }

  function popupPos(it) {
    const st = it.status || {};
    const w = it.w;
    return `<div style="min-width:210px;font-size:12px;line-height:1.45">
      <b>${esc(it.pos)}</b><br><span style="color:#475569">${esc(pc(it.desa))}</span><br>
      ${w ? `<span style="font-weight:900;color:${WARNA[w]}">● ${w}</span> · capaian ${it.pidl.toFixed(1).replace('.', ',')}%` : '<span style="color:#64748b">Tidak ada sasaran pada pilihan usia ini</span>'}<br>
      <b>${it.total}</b> sasaran: ${it.bayi} bayi · ${it.baduta} baduta · ${it.balita} balita<br>
      ${w ? `Risiko: ${['HIJAU', 'KUNING', 'MERAH', 'HITAM'].map(x => `<span style="color:${WARNA[x]};font-weight:900">${st[x] || 0}</span>`).join(' · ')} <span style="color:#64748b">(hijau·kuning·merah·hitam)</span><br>` : ''}
      Titik rumah terisi: ${it.adaTitik} dari ${it.total}<br>
      <div class="pt-note">${catatTitik(it)}</div>
      <div style="margin-top:7px;display:flex;flex-wrap:wrap;gap:12px;font-weight:900">
        ${it.titik ? `<a href="${gmaps(it.titik)}" target="_blank" rel="noopener">🧭 Rute</a>` : ''}
        <a href="#" class="pt-tampil" data-k="${esc(it.k)}">🎯 Tampilkan sasarannya</a>
        <a href="#" class="pt-lihat" data-k="${esc(it.k)}">📋 Daftar anak</a>
        <a href="#" class="pt-upos" data-k="${esc(it.k)}">📍 ${it.titik ? 'Perbarui' : 'Tandai'} titik</a>
      </div></div>`;
  }

  function lihatSasaran(it) {
    if (typeof showChildren === 'function') showChildren(it.desa, it.pos, 'SEMUA');
    else info('Fitur daftar sasaran tidak ditemukan di aplikasi.');
  }

  function buatTautanPos(it) {
    const u = new URL('lokasi.html', location.href);
    const prm = { jenis: 'posyandu', id: idDok(it.k), n: it.pos, d: it.desa, p: it.pos, s: 'petugas' };
    if (it.titik) { prm.lat0 = String(it.titik.lat); prm.lng0 = String(it.titik.lng); }
    u.search = new URLSearchParams(prm).toString();
    return u.toString();
  }
  function tandaiPos(it) { window.open(buatTautanPos(it), '_blank'); }

  function daftarPosyandu(list) {
    $('ptPosJudul').textContent = `POSYANDU (${list.length})`;
    const urut = list.slice().sort((a, b) => {
      const ra = a.w ? URUT.indexOf(a.w) : -1, rb = b.w ? URUT.indexOf(b.w) : -1;
      return (rb - ra) || (a.pidl - b.pidl) || a.pos.localeCompare(b.pos, 'id', { numeric: true });
    });
    $('ptPosList').innerHTML = urut.map(it => `
      <div class="card">
        <div class="card-head"><div class="card-title">${esc(it.pos)}</div>${it.w ? `<span class="risk-chip ${it.w}">${it.w} ${it.pidl.toFixed(0)}%</span>` : ''}</div>
        <div style="font-size:11px;color:#475569">${esc(pc(it.desa))} · ${it.total} sasaran (${it.bayi} bayi, ${it.baduta} baduta, ${it.balita} balita)</div>
        <div class="pt-note">${catatTitik(it)}</div>
        <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:8px">
          <button class="pt-btn utama" data-aksi="tandai" data-k="${esc(it.k)}">📍 ${it.titik ? 'Perbarui titik' : 'Tandai titik'}</button>
          ${it.titik ? `<button class="pt-btn" data-aksi="peta" data-k="${esc(it.k)}">Lihat di peta</button><button class="pt-btn" data-aksi="rute" data-k="${esc(it.k)}">🧭 Rute</button>` : ''}
          <button class="pt-btn" data-aksi="sasaran" data-k="${esc(it.k)}">🎯 Tampilkan sasarannya</button>
          <button class="pt-btn" data-aksi="lihat" data-k="${esc(it.k)}">📋 Daftar anak</button>
        </div>
      </div>`).join('') || '<div class="placeholder">Belum ada data posyandu pada filter ini.</div>';
  }

  /* ---------- render utama ---------- */
  function render(fit) {
    if (!kerangkaSiap) return;
    const semua = sasaran();
    bangunLokasi(semua);
    isiDesa(semua);
    isiPos(semua);

    // sasaran (titik rumah), dipersempit oleh desa dan posyandu
    const f = semua
      .filter(a => (filter.desa === 'SEMUA' || a.DESA === filter.desa) && (filter.pos === 'SEMUA' || kunci(a.DESA, a.POSYANDU) === filter.pos))
      .map(a => ({ a, w: warna(a) }));
    const denganTitik = f.filter(x => lokasi[x.a.APP_ID]);
    const terlihatSemua = denganTitik.filter(x => filter.warna.has(x.w));
    let petunjuk = '';
    if (mode === 'KEDUANYA' && filter.pos === 'SEMUA') {
      terlihat = [];
      petunjuk = 'Titik sasaran muncul setelah Anda memilih posyandu (menu Posyandu, atau klik posyandu lalu "Tampilkan sasarannya").';
    } else if (mode === 'SASARAN' && filter.pos === 'SEMUA' && terlihatSemua.length > LIMIT_TITIK) {
      terlihat = [];
      petunjuk = `Ada ${terlihatSemua.length} titik sasaran, terlalu banyak untuk digambar sekaligus. Pilih desa atau posyandu dulu.`;
    } else {
      terlihat = terlihatSemua;
    }
    const kata = ($('ptCari').value || '').trim().toLowerCase();
    const urutRisiko = (p, q) => URUT.indexOf(q.w) - URUT.indexOf(p.w);
    const belum = kata
      ? f.filter(x => [x.a.NAMA, x.a.ORTU, x.a.No_Buku].some(v => String(v || '').toLowerCase().includes(kata))).sort(urutRisiko)
      : f.filter(x => !lokasi[x.a.APP_ID] && filter.warna.has(x.w)).sort(urutRisiko);

    // posyandu
    const dp = dataPosyandu();
    posIndex = {}; dp.forEach(it => { posIndex[it.k] = it; });
    const dpTampil = dp.filter(it => !it.w || filter.warna.has(it.w));
    posTerlihat = dpTampil.filter(it => it.titik);

    // info
    const baris = [];
    if (mode !== 'SASARAN') {
      const verif = dp.filter(it => it.titik && it.titik.verif).length;
      const bertitik = dp.filter(it => it.titik).length;
      const cek = dp.filter(it => it.kembar).length;
      baris.push(`<b>${dp.length}</b> posyandu · bertitik <b>${bertitik}</b> (diverifikasi petugas <b>${verif}</b>)${cek ? ` · <span style="color:#c2410c">perlu dicek <b>${cek}</b></span>` : ''}`);
    }
    if (mode !== 'POSYANDU') baris.push(`<b>${denganTitik.length}</b> dari <b>${f.length}</b> sasaran sudah punya titik rumah · tampil: <b>${terlihat.length}</b>`);
    if (mode !== 'POSYANDU' && petunjuk) baris.push(`<span style="color:#c2410c">${esc(petunjuk)}</span>`);
    $('ptInfo').innerHTML = baris.join('<br>');

    const tp = $('ptTerpilih'), dipilih = posIndex[filter.pos];
    if (filter.pos !== 'SEMUA' && dipilih) {
      tp.style.display = ''; tp.innerHTML = `<button class="pt-btn utama">Posyandu: ${esc(dipilih.pos)} ✕</button>`;
    } else { tp.style.display = 'none'; tp.innerHTML = ''; }

    // tampilkan/sembunyikan bagian sesuai mode
    $('ptKatWrap').style.display = mode === 'SASARAN' ? 'none' : '';
    $('ptPanelPos').style.display = mode === 'SASARAN' ? 'none' : '';
    $('ptPanelAnak').style.display = mode === 'POSYANDU' ? 'none' : '';
    $('ptRute').textContent = mode === 'POSYANDU' ? '🧭 Rute kunjungan posyandu (yang tampil)' : '🧭 Rute kunjungan sasaran (yang tampil)';

    gambar(fit);
    daftarPosyandu(dpTampil);
    daftarBelum(belum, !!kata);
    isiKelompok();
  }

  /* ---------- gambar di peta ---------- */
  function popupAnak(a, w, l) {
    let rek = '';
    try { rek = typeof rekomendasiRingkas === 'function' ? rekomendasiRingkas(a) : ''; } catch (e) { }
    let tgl = '';
    try { const d = tglDari(l.t); if (d) tgl = ' · ' + d.toLocaleDateString('id-ID'); } catch (e) { }
    return `<div style="min-width:190px;font-size:12px;line-height:1.4">
      <b>${esc(pc(a.NAMA))}</b><br>
      <span style="color:#475569">${esc(pc(a.ORTU || '-'))} · ${esc(a.POSYANDU || '-')}</span><br>
      <span style="font-weight:900;color:${WARNA[w]}">● ${w}</span>${rek ? ' · ' + esc(rek) : ''}<br>
      <span style="color:#64748b">Akurasi ±${Math.round(l.acc || 0)} m${esc(tgl)}</span>
      <div style="margin-top:7px;display:flex;gap:14px;font-weight:900">
        <a href="${gmaps(l)}" target="_blank" rel="noopener">🧭 Rute</a>
        <a href="#" class="pt-detail" data-id="${esc(a.APP_ID)}">Detail</a>
        <a href="#" class="pt-perbarui" data-id="${esc(a.APP_ID)}">📍 Perbarui</a>
      </div></div>`;
  }

  function gambar(fit) {
    if (!peta) return;
    lapisAnak.clearLayers(); lapisPos.clearLayers();
    const pts = [];
    if (mode !== 'POSYANDU') {
      // risiko tinggi digambar paling akhir supaya tidak tertutup titik hijau
      terlihat.slice().sort((p, q) => URUT.indexOf(p.w) - URUT.indexOf(q.w)).forEach(({ a, w }) => {
        const l = lokasi[a.APP_ID];
        L.circleMarker([l.lat, l.lng], { renderer: kanvas, radius: mode === 'KEDUANYA' ? 7 : 9, color: '#fff', weight: 2, fillColor: WARNA[w], fillOpacity: 0.95 })
          .bindPopup(() => popupAnak(a, w, l)).addTo(lapisAnak);
        pts.push([l.lat, l.lng]);
      });
    }
    if (mode !== 'SASARAN') {
      posTerlihat.forEach(it => {
        L.marker([it.titik.lat, it.titik.lng], { icon: ikonPos(it), zIndexOffset: 1000 })
          .bindTooltip(it.pos, { direction: 'top', offset: [0, -16] })
          .bindPopup(() => popupPos(it)).addTo(lapisPos);
        if (mode === 'POSYANDU' || it.k === filter.pos) pts.push([it.titik.lat, it.titik.lng]);
      });
    }
    if (fit && pts.length) peta.fitBounds(pts, { padding: [30, 30], maxZoom: 17 });
  }

  /* ---------- sasaran yang belum punya titik ---------- */
  function buatTautan(a, md) {
    const u = new URL('lokasi.html', location.href);
    const prm = { id: String(a.APP_ID), n: pc(a.NAMA) };
    if (md === 'petugas') prm.s = 'petugas';
    u.search = new URLSearchParams(prm).toString();
    return u.toString();
  }
  function tandaiPetugas(a) { window.open(buatTautan(a, 'petugas'), '_blank'); }
  function pesan(a) {
    return `Assalamualaikum, Bapak/Ibu ${pc(a.ORTU || '')}. Mohon bantu bagikan lokasi rumah ${pc(a.NAMA)} lewat tautan berikut (cukup buka lalu tekan tombol "Bagikan Lokasi") agar petugas UPT Puskesmas Lawawoi mudah menjangkau untuk imunisasi: ${buatTautan(a)}`;
  }
  function kirimWA(a) {
    let n = String(a.NO_HP || '').replace(/\D/g, '');
    if (n.startsWith('0')) n = '62' + n.slice(1);
    const dasar = n.length >= 9 ? `https://wa.me/${n}` : 'https://wa.me/';
    window.open(`${dasar}?text=${encodeURIComponent(pesan(a))}`, '_blank', 'noopener');
  }
  async function salinTautan(a) {
    const t = buatTautan(a);
    try { await navigator.clipboard.writeText(t); info('Tautan disalin.'); }
    catch (e) { prompt('Salin tautan ini:', t); }
  }
  function daftarBelum(list, cari) {
    $('ptBelumJudul').textContent = cari ? `HASIL PENCARIAN (${list.length})` : `BELUM ADA TITIK (${list.length})`;
    const kartu = list.slice(0, MAKS_DAFTAR).map(({ a, w }) => `
      <div class="card">
        <div class="card-head"><div class="card-title">${esc(pc(a.NAMA))}</div><span class="risk-chip ${w}">${w}</span></div>
        ${lokasi[a.APP_ID] ? '<div style="font-size:11px;font-weight:900;color:#059669">✓ Sudah ada titik</div>' : ''}
        <div style="font-size:11px;color:#475569">${esc(pc(a.ORTU || '-'))} · ${esc(a.DESA || '-')} · ${esc(a.POSYANDU || '-')}${a.NO_HP ? ' · ' + esc(a.NO_HP) : ''}</div>
        <div style="display:flex;gap:6px;margin-top:8px">
          <button class="pt-btn utama" data-aksi="tandai" data-id="${esc(a.APP_ID)}">${lokasi[a.APP_ID] ? '📍 Perbarui titik' : '📍 Tandai titik'}</button>
          <button class="pt-btn" data-aksi="wa" data-id="${esc(a.APP_ID)}">WhatsApp</button>
          <button class="pt-btn" data-aksi="salin" data-id="${esc(a.APP_ID)}">Salin tautan</button>
        </div>
      </div>`).join('');
    $('ptBelum').innerHTML = kartu
      ? kartu + (list.length > MAKS_DAFTAR ? `<div class="placeholder">Menampilkan ${MAKS_DAFTAR} dari ${list.length}. Pilih desa atau warna untuk mempersempit.</div>` : '')
      : '<div class="placeholder">Semua sasaran pada filter ini sudah punya titik.</div>';
  }

  /* ---------- daftar posyandu untuk dipasangkan dengan file koordinat ---------- */
  async function salinDaftarPosyandu() {
    const grup = {};
    sasaran().forEach(a => {
      const k = kunci(a.DESA, a.POSYANDU);
      const r = grup[k] || (grup[k] = { desa: a.DESA || '', pos: a.POSYANDU || '', bayi: 0, baduta: 0, balita: 0 });
      const kt = kelompokUsia(a);
      if (kt === 'BAYI') r.bayi++; else if (kt === 'BADUTA') r.baduta++; else r.balita++;
    });
    const baris = Object.values(grup).sort((x, y) => (x.desa + x.pos).localeCompare(y.desa + y.pos, 'id', { numeric: true }));
    if (!baris.length) { info('Belum ada data sasaran. Sinkronkan dulu.'); return; }
    const teks = baris.map(r => [r.desa, r.pos, '', '', `${r.bayi} bayi, ${r.baduta} baduta, ${r.balita} balita`].join('\t')).join('\n');
    try { await navigator.clipboard.writeText(teks); info(`Disalin ${baris.length} posyandu. Tempel ke Excel mulai kolom Desa.`); }
    catch (e) { prompt('Salin teks ini lalu tempel ke Excel:', teks); }
  }

  /* ---------- cadangan titik posyandu ke Google Sheet ---------- */
  const HEADER_BACKUP_POS = ['KUNCI', 'Kelurahan atau Desa', 'Posyandu', 'Latitude', 'Longitude', 'Akurasi_m', 'Sumber_Titik', 'Tanggal_Titik', 'Terakhir_Backup'];
  function sheetBackupPosyandu() {
    const grup = {};
    sasaran().forEach(a => { const k = kunci(a.DESA, a.POSYANDU); if (!grup[k]) grup[k] = { desa: a.DESA || '', pos: a.POSYANDU || '' }; });
    const rows = [];
    Object.keys(grup).forEach(k => {
      const g = grup[k], t = titikPos(g.desa, g.pos); if (!t) return;
      const d = tglDari(t.t);
      rows.push({
        'KUNCI': k, 'Kelurahan atau Desa': g.desa, 'Posyandu': g.pos,
        'Latitude': t.lat, 'Longitude': t.lng, 'Akurasi_m': Math.round(t.acc || 0),
        'Sumber_Titik': t.asal === 'PETUGAS' ? 'PETUGAS (GPS)' : 'EXCEL (awal)',
        'Tanggal_Titik': d ? d.toISOString().slice(0, 10) : '', 'Terakhir_Backup': new Date().toISOString()
      });
    });
    return { header: HEADER_BACKUP_POS, rows };
  }

  /* ---------- rute kunjungan ---------- */
  function posisi() {
    return new Promise((ok, gagal) => {
      if (!navigator.geolocation) return gagal(new Error('tanpa GPS'));
      navigator.geolocation.getCurrentPosition(p => ok({ lat: p.coords.latitude, lng: p.coords.longitude }), gagal, { enableHighAccuracy: true, timeout: 7000 });
    });
  }
  function titikRute() {
    return mode === 'POSYANDU'
      ? posTerlihat.map(it => ({ lat: it.titik.lat, lng: it.titik.lng }))
      : terlihat.map(x => ({ lat: lokasi[x.a.APP_ID].lat, lng: lokasi[x.a.APP_ID].lng }));
  }
  function urutTerdekat(titik, awal) {
    const sisa = titik.slice(), hasil = []; let cur = awal;
    const jarak = (p, q) => { const dx = (p.lng - q.lng) * Math.cos(p.lat * Math.PI / 180), dy = p.lat - q.lat; return dx * dx + dy * dy; };
    while (sisa.length) {
      let bi = 0, bd = Infinity;
      sisa.forEach((p, i) => { const d = jarak(cur, p); if (d < bd) { bd = d; bi = i; } });
      cur = sisa.splice(bi, 1)[0]; hasil.push(cur);
    }
    return hasil;
  }
  function isiKelompok() {
    const sel = $('ptKel'); const lama = Number(sel.value || 0);
    const jml = titikRute().length;
    const n = Math.max(1, Math.ceil(jml / MAKS_RUTE));
    sel.innerHTML = Array.from({ length: n }, (_, i) => {
      const m = Math.min(MAKS_RUTE, jml - i * MAKS_RUTE);
      return `<option value="${i}">Kelompok ${i + 1} (${Math.max(m, 0)} titik)</option>`;
    }).join('');
    sel.value = String(Math.min(lama, n - 1));
  }
  async function rute() {
    const titik = titikRute();
    if (!titik.length) { info('Belum ada titik yang tampil.'); return; }
    let awal = null; try { awal = await posisi(); } catch (e) { }
    const urut = urutTerdekat(titik, awal || titik[0]);
    const k = Math.min(Number($('ptKel').value || 0), Math.ceil(urut.length / MAKS_RUTE) - 1);
    const grup = urut.slice(k * MAKS_RUTE, (k + 1) * MAKS_RUTE);
    const tujuan = grup[grup.length - 1];
    let url = `https://www.google.com/maps/dir/?api=1&destination=${tujuan.lat},${tujuan.lng}&travelmode=driving`;
    if (k > 0) { const sebelum = urut[k * MAKS_RUTE - 1]; url += `&origin=${sebelum.lat},${sebelum.lng}`; }
    const via = grup.slice(0, -1).map(p => p.lat + ',' + p.lng).join('|');
    if (via) url += `&waypoints=${encodeURIComponent(via)}`;
    window.open(url, '_blank', 'noopener');
  }

  /* ---------- masuk ke halaman ---------- */
  async function tampil() {
    buatKerangka();
    try { await muatLeaflet(); }
    catch (e) { $('ptInfo').textContent = 'Peta tidak bisa dimuat (butuh internet).'; return; }
    siapkanPeta();
    if (!lokasiDimuat) {
      try { await muatLokasi(); } catch (e) { info('Gagal memuat titik: ' + (e.message || e)); }
    }
    render(true);
    setTimeout(() => peta && peta.invalidateSize(), 80);
  }

  function mulai() {
    suntikCSS();
    let view = $('viewPeta');
    const nav = document.querySelector('.bottom-nav');
    const app = document.querySelector('.app');
    if (!view) {
      view = document.createElement('section');
      view.id = 'viewPeta'; view.className = 'view';
    }
    // halaman harus berada DI DALAM .app seperti halaman lain; kalau tidak, ada ruang kosong
    // setinggi layar di atas peta dan bagian bawah tertutup menu
    if (app && view.parentNode !== app) app.appendChild(view);
    else if (!view.parentNode) nav.parentNode.insertBefore(view, nav);
    const tombol = document.createElement('button');
    tombol.className = 'nav'; tombol.textContent = 'Peta';
    tombol.onclick = () => { if (typeof setPage === 'function') setPage('Peta', tombol); };
    nav.appendChild(tombol);

    const cek = () => {
      if (view.classList.contains('active')) {
        document.querySelectorAll('.nav').forEach(n => n.classList.remove('active'));
        tombol.classList.add('active');
        tampil();
      }
    };
    new MutationObserver(cek).observe(view, { attributes: true, attributeFilter: ['class'] });
    cek();
  }

  window.PetaSasaran = { tampil, muatLokasi, buatTautan, siapkanBackup, sheetBackupPosyandu, migrasiLokasiLama };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mulai); else mulai();
})();