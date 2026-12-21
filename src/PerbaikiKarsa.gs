/** v228c — perbaikan proyek KARSA SEWA SSP (NPP 264C 1824 JL), sekali pakai.
 *  Kasus: PO awal 026/PO/KENT/X/2026 (invoice 0227, Okt, NPP cadangan 264C 0011 JL) dan PO 035/PO/KENT/XI/2026 (invoice 0247, Nov)
 *  tercatat sebagai dua baris Master Proyek dengan NPP yang sama. Hasil yang dituju: SATU proyek 264C 1824 JL
 *    kontrak awal PO 026 = 6.840.000 · Adendum I (tambah) PO 035 = 47.880.000 · invoice 0227 & 0247 di NPP 264C 1824 JL.
 *
 *  1) Jalankan cekPerbaikanKarsa  → hanya MEMBACA, menampilkan rencana perubahan di Log eksekusi.
 *  2) Bila rencana sudah benar, jalankan perbaikiKarsa → mengubah data sesuai rencana yang sama.
 */
var KARSA_ = { npp: '264C 1824 JL', nppLama: '264C 0011 JL', poAwal: '026/PO/KENT/X/2026', poAdd: '035/PO/KENT/XI/2026', tglAdd: '2026-11-20', nilaiAdd: 47880000,
  catAdd: 'PO 035/PO/KENT/XI/2026 — Sewa Steel Sheet Pile Type III (6 Meter 140 Batang)', alasan: 'Satukan PO 026 (awal) & PO 035 (adendum) dalam satu proyek 264C 1824 JL; invoice 0227 pindah dari NPP cadangan 264C 0011 JL' };

function cekPerbaikanKarsa() { return karsaFix_(false); }
function perbaikiKarsa() { return karsaFix_(true); }

function karsaFix_(jalan) {
  var acc = arRequireMaker_(), ss = arSpreadsheet_(), K = KARSA_, L = [], E = ENGINE, now = arNow_(), log = [];
  var up = function (v) { return String(v || '').toUpperCase().trim(); };
  L.push(jalan ? '=== PERBAIKI (data diubah) ===' : '=== CEK SAJA (tidak ada yang diubah) ===');

  // ---------- 1. Master Proyek: dua baris NPP 264C 1824 JL → satu
  var all = arMdRead_(ss), shP = ss.getSheetByName(E.MPRO.sheet);
  var rows = all.pro.filter(function (r) { return up(r.npp) === K.npp; });
  var a = rows.filter(function (r) { return /026/.test(r.singkat + ' ' + r.kontrak); })[0], b = rows.filter(function (r) { return /035/.test(r.singkat + ' ' + r.kontrak) && r !== a; })[0];
  var lamaDiMaster = all.pro.filter(function (r) { return up(r.npp) === K.nppLama; });
  if (lamaDiMaster.length) throw new Error('NPP ' + K.nppLama + ' masih ada di Master Proyek baris ' + lamaDiMaster.map(function (r) { return r._row; }).join(', ') + ' — berhenti, kabari saya.');
  if (!a) throw new Error('Baris SSP 026 (NPP ' + K.npp + ') tidak ditemukan di Master Proyek — berhenti.');
  if (rows.length > 2) throw new Error('NPP ' + K.npp + ' dipakai ' + rows.length + ' baris — berhenti, kabari saya.');
  L.push('Master Proyek: dipertahankan baris ' + a._row + ' (' + a.singkat + ' · ' + a.kontrak + ' · nilai awal ' + a.nilai + ')');
  var isi = {};
  if (b) {
    L.push('Master Proyek: dihapus baris ' + b._row + ' (' + b.singkat + ' · ' + b.kontrak + ' · nilai ' + b.nilai + ')');
    var jangan = ['npp', 'singkat', 'deskripsi', 'kontrak', 'tgl_kontrak', 'nilai', 'add_tambah', 'add_kurang', 'nilai_ok', 'dok_dasar', 'tgl_selesai', 'tunda_kontrak', 'tunda_ket', 'catatan'];
    E.MPRO.cols.forEach(function (c) { var k = c[0]; if (jangan.indexOf(k) >= 0) return;
      var va = a[k], vb = b[k], sa = String(va === null || va === undefined ? '' : va).trim(), sb = String(vb === null || vb === undefined ? '' : vb).trim();
      if (sb && !sa) { isi[k] = vb; L.push('   salin ke baris ' + a._row + ': ' + c[1] + ' = "' + sb + '" (kosong di SSP 026)'); }
      else if (sb && sa && sa !== sb) L.push('   beda (tidak diubah, baris 026 dipakai): ' + c[1] + ' · 026 "' + sa + '" · 035 "' + sb + '"'); });
  } else L.push('Master Proyek: baris SSP 035 sudah tidak ada (lewati hapus).');

  // ---------- 2. Ganti NPP cadangan 264C 0011 JL → 264C 1824 JL (seperti menu Ganti NPP proyek)
  var target = [['Monitoring Invoice', E.REG, E.REG_ALIAS], ['Riwayat Adendum', E.ADD, null], ['Input Tagbrut', E.TAG, null], ['Input Tagbrut', E.NOTE, null]], sel = [];
  target.forEach(function (x) { var sh = ss.getSheetByName(x[0]); if (!sh) return; var col = colMap_(sh, x[1], x[2]).npp, last = sh.getLastRow(); if (!col || last < x[1].firstRow) return;
    var v = sh.getRange(x[1].firstRow, col, last - x[1].firstRow + 1, 1).getValues();
    v.forEach(function (r, i) { if (String(r[0]).trim() === K.nppLama) sel.push([sh, x[1].firstRow + i, col, x[0]]); }); });
  L.push('Ganti NPP ' + K.nppLama + ' → ' + K.npp + ': ' + sel.length + ' sel' + (sel.length ? ' (' + sel.map(function (s) { return s[3] + ' baris ' + s[1]; }).join(', ') + ')' : ''));
  var mi = ss.getSheetByName('Monitoring Invoice'), mic = colMap_(mi, E.REG, E.REG_ALIAS);
  sel.filter(function (s) { return s[3] === 'Monitoring Invoice'; }).forEach(function (s) { L.push('   invoice ' + mi.getRange(s[1], mic.nomor).getDisplayValue() + ' · tgl ' + mi.getRange(s[1], mic.tgl).getDisplayValue()); });

  // ---------- 3. Adendum I = PO 035 (pakai baris adendum ke-1 yang dibatalkan bila ada, agar tetap "Adendum I")
  var shA = ss.getSheetByName(E.ADD.sheet), adds = all.add.filter(function (r) { return up(r.npp) === K.npp || up(r.npp) === K.nppLama; });
  var sudah = adds.filter(function (r) { return String(r.nodok).indexOf('035') >= 0 && up(r.status) !== 'BATAL'; })[0];
  var ke1 = adds.filter(function (r) { return Number(r.ke) === 1; })[0], aktifLain = adds.filter(function (r) { return up(r.status) !== 'BATAL'; });
  var rencanaAdd = null;
  if (sudah) L.push('Adendum PO 035 sudah tercatat (ke-' + sudah.ke + ', baris ' + sudah._row + ') — lewati.');
  else if (aktifLain.length) throw new Error('Ada adendum aktif lain untuk NPP ini (' + aktifLain.map(function (r) { return 'ke-' + r.ke + ' ' + r.nodok; }).join('; ') + ') — berhenti, kabari saya.');
  else {
    var dataAdd = { npp: K.npp, ke: 1, nodok: K.poAdd, tgl: K.tglAdd, jenis: 'TAMBAH', nilai: K.nilaiAdd, catatan: K.catAdd, status: '' };
    if (ke1) { var fl = String(ke1.file || ''), nm = '';
      try { if (fl) nm = DriveApp.getFileById((/[-\w]{25,}/.exec(fl) || [])[0]).getName(); } catch (e) { }
      if (fl && !/035/.test(nm)) dataAdd.file = '';
      dataAdd.ubah = (String(ke1.ubah || '') + (ke1.ubah ? ' · ' : '') + 'DIPAKAI ULANG ' + now + ' ' + acc.email + ': ' + K.alasan).slice(0, 480);
      rencanaAdd = ke1._row;
      L.push('Adendum I: baris ' + ke1._row + ' (dulu "' + ke1.nodok + '", BATAL) diisi ulang → TAMBAH ' + K.nilaiAdd + ' · ' + K.poAdd + ' · ' + K.tglAdd + (fl ? (dataAdd.file === '' ? ' · link file lama ("' + (nm || '?') + '") dikosongkan, upload PO 035 di tab Kontrak & Adendum' : ' · file "' + nm + '" dipakai') : ' · file: upload PO 035 di tab Kontrak & Adendum'));
    } else { rencanaAdd = 0; L.push('Adendum I: baris baru → TAMBAH ' + K.nilaiAdd + ' · ' + K.poAdd + ' · ' + K.tglAdd + ' · file: upload PO 035 di tab Kontrak & Adendum'); }
  }
  L.push('Hasil yang dituju: nilai kontrak 6.840.000 + 47.880.000 = 54.720.000 · invoice 0227 (Okt) & 0247 (Nov) di kartu ' + K.npp + '.');

  if (!jalan) { L.push('', 'Bila rencana di atas sudah benar → jalankan fungsi perbaikiKarsa.'); Logger.log(L.join('\n')); return L.join('\n'); }

  // ---------- eksekusi (urutan: isi baris 026 → ganti NPP → adendum → hapus baris 035 paling akhir agar nomor baris lain tidak bergeser)
  var lock = arLock_(); lock.waitLock(28000);
  try {
    if (Object.keys(isi).length) { arMdWrite_(shP, E.MPRO, E.MPRO_ALIAS, a._row, isi); Object.keys(isi).forEach(function (k) { log.push([now, acc.email, 'PROYEK', K.npp, k, '', String(isi[k]), '', K.alasan]); }); }
    sel.forEach(function (s) { s[0].getRange(s[1], s[2]).setNumberFormat('@').setValue(K.npp); });
    if (sel.length) log.push([now, acc.email, 'PROYEK', K.npp, 'GANTI NPP', K.nppLama, K.npp, 'YA', K.alasan + ' (' + sel.length + ' sel)']);
    if (rencanaAdd !== null) { arMdWrite_(shA, E.ADD, null, rencanaAdd, dataAdd); log.push([now, acc.email, 'ADENDUM', K.npp, 'ADENDUM KE-1 (TAMBAH)', '', '+' + E.fmtRp(K.nilaiAdd) + ' · ' + K.poAdd, 'YA', K.alasan]); }
    if (b) { var cekNpp = String(shP.getRange(b._row, colMap_(shP, E.MPRO, E.MPRO_ALIAS).npp).getValue()).trim().toUpperCase();
      if (cekNpp !== K.npp) throw new Error('Baris ' + b._row + ' Master Proyek berubah sebelum dihapus — berhenti (perubahan lain sudah tersimpan, kabari saya).');
      shP.deleteRow(b._row); log.push([now, acc.email, 'PROYEK', K.npp, 'HAPUS BARIS DUPLIKAT', b.singkat + ' · ' + b.kontrak, '', 'YA', K.alasan]); }
    var kp = ss.getSheetByName('Kartu Piutang'); if (kp && String(kp.getRange('C5').getValue()).trim() === K.nppLama) kp.getRange('C5').setValue(K.npp);
    try { var rm = JSON.parse(arProps_().getProperty('NPP_RENAME') || '{}'); rm[K.nppLama] = K.npp; arProps_().setProperty('NPP_RENAME', JSON.stringify(rm)); } catch (e) { }
  } finally { lock.releaseLock(); }
  arMdFinish_(ss, log, [], '');
  try { rebuildAll(); L.push('Laporan diperbarui.'); } catch (e) { L.push('Laporan belum diperbarui (' + (e.message || e) + ') — jalankan menu AR CSU › Perbarui semua laporan.'); }
  L.push('', 'SELESAI. Buka aplikasi (muat ulang) › Pelanggan › Proyek › 264C 1824 JL dan Kartu Piutang untuk memeriksa.');
  Logger.log(L.join('\n')); return L.join('\n');
}
