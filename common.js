// Logika bersama dashboard & aplikasi lapangan
const CFG = window.APP_CONFIG;
const LS = {
  get: (k, d) => { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
  set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
};
const apiUrl = () => LS.get('api_url', '') || CFG.API_URL || '';
const BULAN = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
function tgl(s) { if (!s) return '-'; const [y, m, d] = String(s).slice(0, 10).split('-'); return `${+d} ${BULAN[+m]} ${y}`; }
function esc(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function mapsLink(lat, lon) { return lat ? `https://www.google.com/maps?q=${lat},${lon}` : ''; }

// Status: sama dengan aturan di Petunjuk sheet
const STATUS = {
  'Menunggu Keputusan': { cls: 'st-kep', label: 'Menunggu keputusan PPK', pin: '#d92d20' },
  'Ditangani': { cls: 'st-pan', label: 'Diputuskan ditangani', pin: '#e89b00' },
  'Dalam Penanganan': { cls: 'st-pan', label: 'Dalam penanganan', pin: '#e89b00' },
  'Selesai': { cls: 'st-ok', label: 'Selesai', pin: '#1f9d55' },
  'Tidak Perlu': { cls: 'st-ok', label: 'Tidak perlu penanganan', pin: '#1f9d55' }
};
function usulanStatus(u) {
  if (!u) return 'Menunggu Keputusan';
  if (u.rusak === 'Tidak' || u.penanganan_lap === 'Sudah' || u.penanganan_lap === 'Direlokasi/pihak lain') return 'Tidak Perlu';
  return 'Menunggu Keputusan';
}
function hitungStatus(f) {
  const ups = f.updates, last = ups[ups.length - 1];
  const keps = f.keputusanList || [];
  const dec = [...keps].reverse().find(k => ['Ditangani', 'Tidak perlu', 'Tunda'].includes(k.keputusan));
  const prog = [...keps].reverse().find(k => k.progres !== '' && k.progres != null);
  f.progres = prog ? Number(prog.progres) : null;
  f.keputusan = dec || null;
  if (dec) {
    if (dec.keputusan === 'Tidak perlu') return 'Tidak Perlu';
    if (dec.keputusan === 'Tunda') return 'Menunggu Keputusan';
    if (f.progres >= 100) return 'Selesai';
    return ups.some(u => u.tanggal >= dec.tanggal) ? 'Dalam Penanganan' : 'Ditangani';
  }
  return usulanStatus(last);
}

// Gabung seed (repo) + data live (Apps Script). Live sudah memuat baris seed (diimpor ke Sheet).
async function muatData(kab, key) {
  const seed = await fetch(`data/${kab}.json`, { cache: 'no-cache' }).then(r => r.json());
  let live = null, err = null;
  const url = apiUrl();
  if (url && navigator.onLine) {
    try {
      const r = await fetch(`${url}?action=data&kab=${kab}&key=${encodeURIComponent(key || '')}`);
      live = await r.json(); if (!live.ok) { err = live.error; live = null; }
    } catch (e) { err = 'Gagal menghubungi server'; }
  }
  const seedById = Object.fromEntries(seed.fasum.map(f => [f.id, f]));
  let fasum;
  if (live) {
    fasum = live.fasum.map(r => {
      const s = seedById[r.id] || {};
      return { id: r.id, kab: r.kab, nama: r.nama, jenis: r.jenis, desa: r.desa, kec: r.kec,
        lat: r.lat === '' ? null : Number(r.lat), lon: r.lon === '' ? null : Number(r.lon),
        foto: [...(s.foto || [])], updates: [], keputusanList: [] };
    });
    const by = Object.fromEntries(fasum.map(f => [f.id, f]));
    live.updates.forEach(u => { const f = by[u.id_fasum]; if (f) f.updates.push({ ...u, catatan: u.catatan_khusus, tanggal: String(u.tanggal).slice(0, 10) }); });
    live.foto.forEach(p => { const f = by[p.id_fasum]; if (f) f.foto.unshift({ driveId: p.file_id, tanggal: p.tanggal }); });
    live.keputusan.forEach(k => { const f = by[k.id_fasum]; if (f) f.keputusanList.push({ ...k, tanggal: String(k.tanggal).slice(0, 10) }); });
  } else {
    fasum = seed.fasum.map(f => ({ ...f, keputusanList: f.keputusan ? [f.keputusan] : [] }));
  }
  fasum.forEach(f => {
    f.updates.sort((a, b) => a.tanggal < b.tanggal ? -1 : 1);
    f.keputusanList.sort((a, b) => (a.tanggal + (a.dicatat || '')) < (b.tanggal + (b.dicatat || '')) ? -1 : 1);
    f.status = hitungStatus(f);
    const last = f.updates[f.updates.length - 1] || {};
    f.last = last; f.perhatian = last.perhatian === 'Ya' || last.perhatian === true;
    f.update_terakhir = last.tanggal || '';
    if (f.lat == null && last.lat) { f.lat = Number(last.lat); f.lon = Number(last.lon); }
    f.link = mapsLink(f.lat, f.lon);
  });
  const tanggal = fasum.map(f => f.update_terakhir).sort().pop();
  return { kab: seed.kab, kec: seed.kec, fasum, tanggal_data: tanggal, sumber: live ? 'live' : 'seed', error: err };
}

const fotoCache = {};
async function fotoSrc(p, key) {
  if (p.src) return p.src;
  if (fotoCache[p.driveId]) return fotoCache[p.driveId];
  const r = await fetch(`${apiUrl()}?action=foto&id=${p.driveId}&key=${encodeURIComponent(key || '')}`).then(r => r.json());
  return (fotoCache[p.driveId] = r.ok ? `data:${r.mime};base64,${r.b64}` : '');
}
