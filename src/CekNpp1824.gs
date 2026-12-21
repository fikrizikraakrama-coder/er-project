/** v228c (baca saja, tidak mengubah apa pun): cek kasus NPP 264C 1824 JL KARSA — PO awal 026 (NPP cadangan) & PO 035
 *  Jalankan dari editor Apps Script: pilih fungsi cekNpp1824 → Jalankan → lihat Log eksekusi. */
function cekNpp1824() {
  var ss = arSpreadsheet_(), L = [], npp = '264C 1824 JL', E = ENGINE;
  var hit = function (row) { var s = row.join(' | ').toUpperCase(); return s.indexOf('1824') >= 0 || /SSP 0?26|SSP 0?35|026\/PO\/KENT|035\/PO\/KENT/.test(s); };
  function dump(nm, hdrRow, firstRow, cols) {
    var sh = ss.getSheetByName(nm); if (!sh) { L.push('Sheet ' + nm + ' tidak ada'); return; }
    var lc = sh.getLastColumn(), last = sh.getLastRow(); if (last < firstRow) return;
    var hdr = sh.getRange(hdrRow, 1, 1, lc).getDisplayValues()[0], v = sh.getRange(firstRow, 1, last - firstRow + 1, lc).getDisplayValues(), n = 0;
    L.push('== ' + nm + ' ==');
    v.forEach(function (row, i) { if (!hit(row)) return; n++;
      L.push('  baris ' + (firstRow + i) + ': ' + hdr.map(function (h, j) { return cols && cols.indexOf(String(h).toUpperCase()) < 0 ? '' : (row[j] !== '' ? h + '=' + row[j] : ''); }).filter(String).join(' · ')); });
    if (!n) L.push('  (tidak ada baris terkait)');
  }
  dump('Master Proyek', E.MPRO.headerRow, E.MPRO.firstRow, ['NPP', 'NAMA PELANGGAN', 'NAMA PROYEK (SINGKAT)', 'NO. KONTRAK / SPK', 'TGL KONTRAK / SPK', 'NILAI KONTRAK AWAL (EXCL. PPN)', 'NILAI KONTRAK (EXCL. PPN)', 'TOTAL ADENDUM TAMBAH (OTOMATIS)', 'NILAI OK / SETELAH ADENDUM (OTOMATIS)', 'AKTIF', 'NPP ADENDUM TERPISAH (TAGIHAN TETAP DI NPP INI)', 'CATATAN']);
  dump('Riwayat Adendum', E.ADD.headerRow, E.ADD.firstRow, null);
  var ctx = compute_().ctx;
  L.push('== Invoice PT KARSA EKA NEO TEKNIK (Okt–Des 2026) ==');
  ctx.invs.filter(function (i) { return /KARSA/i.test(i.pelanggan || '') && String(i.tgl || '') >= '2026-10-01'; }).forEach(function (i) {
    L.push('  ' + i.nomor + ' · baris ' + i._row + ' · tgl ' + i.tgl + ' · NPP "' + i.npp + '" · ' + (i.jenis || '') + ' ke-' + (i.invke || '') + ' · DPP ' + Math.round(i._a.netto || 0) + ' · total ' + Math.round((i._a.netto || 0) + (i._a.ppn || 0)) + (i._batal ? ' · BATAL' : '') + ' · FP ' + (i.no_fp || '-'));
  });
  var k = E.kartuPlain(ctx, npp, ctx.today);
  L.push('== Kartu ' + npp + ' hari ini: ' + (k ? k.groups.length + ' invoice · saldo ' + Math.round(k.T.saldo) : 'tidak bisa dibuat'));
  try { L.push('NPP_RENAME tercatat: ' + (arProps_().getProperty('NPP_RENAME') || '{}')); } catch (e) { }
  Logger.log(L.join('\n')); return L.join('\n');
}
