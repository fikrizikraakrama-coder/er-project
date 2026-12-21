/**
 * v228 — Berita Acara Pembayaran (BAP) dibuat oleh kita, diaktifkan per proyek lewat sheet Parameter (tanpa kolom / sheet baru):
 *   A "BAP_BAYAR <NPP>"     B = YA           C = teks rekening pembayaran (opsional; kosong = rekening di invoice)
 *   A "BAP_BAYAR_P1 <NPP>"  B = nama Pihak Pertama (pelanggan)   C = "jabatan | tempat kedudukan"  (kosong = Master Pelanggan › WAKIL/JABATAN UNTUK BAP)
 *   A "BAP_BAYAR_P2 <NPP>"  B = nama Pihak Kedua (WIKA Beton)    C = "jabatan | tempat kedudukan"  (kosong = penandatangan invoice)
 * BAP ikut tercetak di Buat Invoice (tab BAP, Cetak BAP / Cetak semua) dan di paket arsip invoice. Proyek lain: tambah baris yang sama dengan NPP-nya.
 * Jalankan aktifkanBapSai sekali (kuasa sesuai Perjanjian SE.01.01/WB-4C.0016/2026). Baris yang sudah ada tidak ditulis ulang.
 */
var BAP_SAI_ = [
  ['BAP_BAYAR 264C 1744 JT', 'YA', 'Bank Mandiri No. 006-00-9704-5854 a.n. PT Wijaya Karya Beton Tbk'],
  ['BAP_BAYAR_P1 264C 1744 JT', 'Vikash Kumar Dugar', 'Presiden Direktur | Gedung Sainath Tower Lantai 19, Suite 1902, Jl. Selangit B-9 No. 7, Gunung Sahari Selatan, Kemayoran, Jakarta Pusat 10610'],
  ['BAP_BAYAR_P2 264C 1744 JT', 'Yusqi Audah Firdaus', 'Manager of Concrete Service Unit | Tamansari Hive Office Lantai 3-5, Jl. D.I. Panjaitan Kav. 2, Cipinang Cempedak, Jatinegara, Jakarta Timur 13340']
];
function aktifkanBapSai() {
  var par = sheet_('Parameter'), L = [];
  if (!par) throw new Error('Sheet Parameter tidak ditemukan.');
  var v = par.getRange('A4:C120').getValues(), ada = {}, last = 3;
  v.forEach(function (r, i) { var k = String(r[0] || '').trim(); if (k) { last = 4 + i; ada[k.toUpperCase().replace(/\s+/g, ' ')] = true; } });
  BAP_SAI_.forEach(function (x) {
    if (ada[x[0].toUpperCase()]) { L.push('• sudah ada: ' + x[0]); return; }
    if (last + 1 > 120) { L.push('✗ tabel Parameter A4:C120 penuh — ' + x[0] + ' tidak ditulis'); return; }
    last++;
    par.getRange(last, 1, 1, 3).setNumberFormat('@').setValues([x]);
    L.push('✓ baris ' + last + ': ' + x[0] + ' = ' + x[1]);
  });
  var pro = compute_().ctx.M.pro['264C 1744 JT'];
  L.push(pro ? '✓ Proyek 264C 1744 JT ada di Master Proyek (' + pro.singkat + ' · template ' + (pro.template || 'UMUM') + ' · UM ' + Math.round(pro.um || 0) + ' · retensi ' + ((pro.ret_pct || 0) * 100) + '%)'
    : '✗ NPP 264C 1744 JT belum ada di Master Proyek — BAP baru muncul setelah proyeknya didaftarkan.');
  try { arMarkDirty_(); } catch (e) { }
  L.push('Selesai. Buka aplikasi → Muat ulang → Buat Invoice proyek SAI → tab BAP.');
  Logger.log(L.join('\n'));
  return L.join('\n');
}
