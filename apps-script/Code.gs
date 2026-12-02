/**
 * Backend Paparan Harian MK Penanganan Keadaan Darurat Pasca Bencana Aceh 3
 * Dipasang pada Google Sheet master (Ekstensi > Apps Script). Lihat PANDUAN_PASANG.md.
 * Sheet: Fasum, Update_Harian, Foto, Keputusan_PPK.
 * Script Properties: PIN_PPK (wajib), KODE_LAPANGAN (wajib), KODE_BACA (opsional), FOLDER_FOTO (otomatis).
 */
const SH = {
  Fasum: ['id','kab','nama','jenis','desa','kec','lat','lon','link_maps','dibuat','sumber'],
  Update_Harian: ['uid','tanggal','waktu_input','kab','id_fasum','rusak','penanganan_lap','kondisi','usulan','kendala','catatan_khusus','perhatian','lat','lon','akurasi_m','pelapor','foto_ids','diterima'],
  Foto: ['id_fasum','tanggal','file_id','keterangan','uid'],
  Keputusan_PPK: ['id_fasum','keputusan','tanggal','catatan','progres','dicatat']
};
const P = PropertiesService.getScriptProperties();

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Paparan Aceh 3')
    .addItem('1. Siapkan sheet & folder foto', 'setup')
    .addItem('2. Atur PIN & kode', 'aturKode')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SH).forEach(n => {
    let s = ss.getSheetByName(n);
    if (!s) s = ss.insertSheet(n);
    if (s.getLastRow() === 0) s.appendRow(SH[n]);
    s.setFrozenRows(1);
  });
  if (!P.getProperty('FOLDER_FOTO')) {
    const f = DriveApp.createFolder('Foto Paparan Harian Aceh 3');
    P.setProperty('FOLDER_FOTO', f.getId());
  }
  SpreadsheetApp.getUi().alert('Siap. Folder foto: ' + DriveApp.getFolderById(P.getProperty('FOLDER_FOTO')).getUrl());
}

function aturKode() {
  const ui = SpreadsheetApp.getUi();
  [['PIN_PPK','PIN keputusan PPK (hanya untuk PPK)'],['KODE_LAPANGAN','Kode tim lapangan (dibagikan ke personil)'],['KODE_BACA','Kode akses dashboard (kosongkan jika tidak perlu)']].forEach(([k,lab]) => {
    const r = ui.prompt(lab, 'Isi baru (biarkan kosong = tidak diubah):', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() === ui.Button.OK && r.getResponseText().trim()) P.setProperty(k, r.getResponseText().trim());
  });
  ui.alert('Tersimpan.');
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function rows_(name) {
  const v = SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getValues();
  const h = v.shift();
  return v.filter(r => r.join('') !== '').map(r => Object.fromEntries(h.map((k, i) => [k, r[i] instanceof Date ? Utilities.formatDate(r[i], 'Asia/Jakarta', 'yyyy-MM-dd') : r[i]])));
}
function cekBaca_(key) { const k = P.getProperty('KODE_BACA'); return !k || key === k; }

function doGet(e) {
  const a = (e.parameter.action || 'data');
  if (!cekBaca_(e.parameter.key)) return out_({ok:false, error:'Kode akses salah'});
  if (a === 'data') {
    const kab = e.parameter.kab;
    const f = x => !kab || x.kab === kab || String(x.id_fasum || x.id || '').indexOf(kab + '-') === 0;
    return out_({ok:true, waktu:new Date().toISOString(),
      fasum: rows_('Fasum').filter(f), updates: rows_('Update_Harian').filter(f),
      foto: rows_('Foto').filter(f), keputusan: rows_('Keputusan_PPK').filter(f)});
  }
  if (a === 'foto') {
    const file = DriveApp.getFileById(e.parameter.id);
    if (!isInFolder_(file)) return out_({ok:false, error:'tidak diizinkan'});
    const b = file.getBlob();
    return out_({ok:true, mime:b.getContentType(), b64:Utilities.base64Encode(b.getBytes())});
  }
  return out_({ok:false, error:'aksi tidak dikenal'});
}
function isInFolder_(file) {
  const id = P.getProperty('FOLDER_FOTO'); const it = file.getParents();
  while (it.hasNext()) { const p = it.next(); if (p.getId() === id) return true; const it2 = p.getParents(); while (it2.hasNext()) if (it2.next().getId() === id) return true; }
  return false;
}

function doPost(e) {
  let d; try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ok:false, error:'format salah'}); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (d.action === 'lapor') return out_(lapor_(d));
    if (d.action === 'keputusan') return out_(keputusan_(d));
    return out_({ok:false, error:'aksi tidak dikenal'});
  } finally { lock.releaseLock(); }
}

function lapor_(d) {
  if (d.kode !== P.getProperty('KODE_LAPANGAN')) return {ok:false, error:'Kode tim lapangan salah'};
  const r = d.record || {}; const ss = SpreadsheetApp.getActive();
  const up = ss.getSheetByName('Update_Harian');
  // idempoten: uid sudah ada -> abaikan (antrean offline bisa terkirim ulang)
  const uids = up.getRange(1, 1, Math.max(up.getLastRow(), 1), 1).getValues().flat();
  if (uids.indexOf(r.uid) >= 0) return {ok:true, duplikat:true, uid:r.uid};
  let id = r.id_fasum;
  const fs = ss.getSheetByName('Fasum');
  if (!id) { // fasum baru
    const ids = fs.getRange(1, 1, Math.max(fs.getLastRow(), 1), 1).getValues().flat().filter(x => String(x).indexOf(r.kab + '-') === 0);
    const n = ids.map(x => parseInt(String(x).split('-')[1], 10) || 0).reduce((a, b) => Math.max(a, b), 0) + 1;
    id = r.kab + '-' + ('0' + n).slice(-2);
    fs.appendRow([id, r.kab, r.nama_baru || '(tanpa nama)', r.jenis || '', r.desa || '', r.kec || '', r.lat || '', r.lon || '', r.lat ? 'https://www.google.com/maps?q=' + r.lat + ',' + r.lon : '', new Date(), 'aplikasi lapangan']);
  } else if (r.lat) { // isi koordinat fasum bila masih kosong
    const v = fs.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) if (v[i][0] === id && !v[i][6]) { fs.getRange(i + 1, 7, 1, 3).setValues([[r.lat, r.lon, 'https://www.google.com/maps?q=' + r.lat + ',' + r.lon]]); break; }
  }
  // foto
  const root = DriveApp.getFolderById(P.getProperty('FOLDER_FOTO'));
  const sub = (root.getFoldersByName(id).hasNext() ? root.getFoldersByName(id).next() : root.createFolder(id));
  const fids = [];
  (d.photos || []).forEach((p, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(p.b64), 'image/jpeg', id + '_' + r.tanggal + '_' + r.uid.slice(-6) + '_' + (i + 1) + '.jpg');
    const f = sub.createFile(blob); fids.push(f.getId());
    ss.getSheetByName('Foto').appendRow([id, r.tanggal, f.getId(), p.ket || '', r.uid]);
  });
  up.appendRow([r.uid, r.tanggal, r.waktu || '', r.kab, id, r.rusak, r.penanganan_lap, r.kondisi || '', r.usulan || '', r.kendala || '', r.catatan || '', r.perhatian ? 'Ya' : '', r.lat || '', r.lon || '', r.akurasi || '', r.pelapor || '', fids.join(','), new Date()]);
  return {ok:true, uid:r.uid, id_fasum:id, foto:fids.length};
}

function keputusan_(d) {
  if (!P.getProperty('PIN_PPK') || d.pin !== P.getProperty('PIN_PPK')) return {ok:false, error:'PIN PPK salah'};
  const ok = ['Ditangani','Tidak perlu','Tunda','Progres'];
  if (ok.indexOf(d.keputusan) < 0) return {ok:false, error:'keputusan tidak valid'};
  SpreadsheetApp.getActive().getSheetByName('Keputusan_PPK').appendRow([d.id_fasum, d.keputusan, d.tanggal || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'), d.catatan || '', d.progres === '' || d.progres == null ? '' : Number(d.progres), new Date()]);
  return {ok:true};
}
