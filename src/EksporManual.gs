/**
 * v227r — Isi file "Rencana, realisasi, dan Rencana Tindak Lanjut HAD & Piutang" dari data sistem.
 * Jalankan fungsi eksporInkasoRari dari editor Apps Script (pilih fungsi di atas → Jalankan).
 * Membuat SPREADSHEET BARU (di folder yang sama dengan spreadsheet sistem) berisi 2 sheet dengan format file manual:
 *   INKASO CSU <tahun>      — per bulan: target, realisasi, kurang/lebih, satu baris per transfer, WIKA/BUMN/SWASTA/JO, bulan ini / s.d. bulan lalu / s.d. bulan ini
 *   RARI TERMIN CSU <tahun> — per bulan: RA (invoice, nilai RA, umur, penjelasan, rencana tgl cair) | RI (nominal & tanggal cair)
 * Hanya membaca data sistem; tidak ada sheet / data sistem yang diubah. Link file baru tampil di Log eksekusi.
 */
function eksporInkasoRari() {
  var out = compute_(), ctx = out.ctx, today = out.today || ctx.today, y = +String(today).slice(0, 4), mUp = +String(today).slice(5, 7);
  var D = ENGINE.manualInkasoRari(ctx, y, mUp);
  var ss = SpreadsheetApp.create('Rencana, realisasi, dan Rencana Tindak Lanjut HAD & Piutang ' + y + ' (dari Sistem AR ' + today + ')');
  try { var src = DriveApp.getFileById(SpreadsheetApp.getActive().getId()), dir = src.getParents(); if (dir.hasNext()) DriveApp.getFileById(ss.getId()).moveTo(dir.next()); } catch (e) { }
  var sh1 = ss.getSheets()[0].setName('INKASO CSU ' + y), sh2 = ss.insertSheet('RARI TERMIN CSU ' + y);
  emInkaso_(sh1, D, y); emRari_(sh2, D, y);
  SpreadsheetApp.flush();
  Logger.log('Selesai: ' + D.length + ' bulan · ' + ss.getUrl());
  return ss.getUrl();
}
function emDate_(s) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ''))) return ''; var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
var EM_RP_ = '#,##0;(#,##0);"-"', EM_PCT_ = '0.00%', EM_TGL_ = 'dd mmmm yyyy';
function emInkaso_(sh, D, y) {
  sh.setColumnWidths(1, 1, 40); sh.setColumnWidth(2, 330); sh.setColumnWidth(3, 120); sh.setColumnWidths(4, 3, 140); sh.setColumnWidth(7, 150); sh.setColumnWidth(8, 130); sh.setColumnWidths(9, 4, 140);
  sh.getRange('A:L').setFontFamily('Arial').setFontSize(10);
  var r = 2;
  D.forEach(function (b) {
    var BL = b.label.toUpperCase();
    sh.getRange(r, 1, 1, 7).merge().setValue('Periode : 01  s/d ' + b.end.slice(8) + ' ' + BL + ' ' + y).setFontWeight('bold').setHorizontalAlignment('center');
    var k = r + 2;
    sh.getRange(k, 2, 3, 3).setValues([['TARGET ' + BL, b.target || '', b.target ? 1 : ''], ['REALISASI ' + BL, b.real, b.target ? b.real / b.target : ''], ['TERMIN KURANG/ LEBIH', b.target ? b.real - b.target : '', b.target ? (b.real - b.target) / b.target : '']]).setFontWeight('bold');
    sh.getRange(k, 3, 3, 1).setNumberFormat(EM_RP_); sh.getRange(k, 4, 3, 1).setNumberFormat(EM_PCT_).setHorizontalAlignment('center');
    sh.getRange(k + 1, 3).setBorder(null, null, true, null, null, null);
    var h = k + 4;
    sh.getRange(h, 1, 2, 1).merge().setValue('NO'); sh.getRange(h, 2, 2, 1).merge().setValue('NAMA PELANGGAN'); sh.getRange(h, 3, 2, 1).merge().setValue('NPP');
    sh.getRange(h, 4, 1, 3).merge().setValue('REALISASI PENERIMAAN'); sh.getRange(h + 1, 4, 1, 3).setValues([['NETTO', 'PPN', 'JUMLAH']]); sh.getRange(h, 7, 2, 1).merge().setValue('TANGGAL');
    ['WIKA', 'BUMN', 'SWASTA', 'JO'].forEach(function (t, i) { sh.getRange(h, 9 + i, 2, 1).merge().setValue(t); });
    [sh.getRange(h, 1, 2, 7), sh.getRange(h, 9, 2, 4)].forEach(function (g) { g.setBackground('#FFFF00').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(true, true, true, true, true, true); });
    var d = h + 2, V = b.rows.map(function (g, i) { return [i + 1, g.pel, g.npp, g.n || '', g.p || '', g.j, emDate_(g.tgl), '', g.jenis === 'WIKA' ? g.j : '', g.jenis === 'BUMN' ? g.j : '', g.jenis === 'SWASTA' ? g.j : '', g.jenis === 'JO' ? g.j : '']; });
    if (V.length) {
      sh.getRange(d, 1, V.length, 12).setValues(V);
      sh.getRange(d, 1, V.length, 7).setBorder(true, true, true, true, true, true); sh.getRange(d, 9, V.length, 4).setBorder(true, true, true, true, true, true);
      sh.getRange(d, 1, V.length, 1).setHorizontalAlignment('center'); sh.getRange(d, 3, V.length, 1).setHorizontalAlignment('center');
      sh.getRange(d, 4, V.length, 3).setNumberFormat(EM_RP_); sh.getRange(d, 9, V.length, 4).setNumberFormat(EM_RP_); sh.getRange(d, 7, V.length, 1).setNumberFormat(EM_TGL_);
    }
    var t = d + V.length, tot = function (row, lbl, o, bg) {
      sh.getRange(row, 1, 1, 12).setValues([['', lbl, '', o.n, o.p, o.j, '', lbl, o.WIKA, o.BUMN, o.SWASTA, o.JO]]);
      [sh.getRange(row, 1, 1, 7), sh.getRange(row, 8, 1, 5)].forEach(function (g) { g.setBackground(bg).setFontWeight('bold').setBorder(true, true, true, true, true, true); });
      sh.getRange(row, 2).setHorizontalAlignment('center'); sh.getRange(row, 8).setHorizontalAlignment('center');
      sh.getRange(row, 4, 1, 3).setNumberFormat(EM_RP_); sh.getRange(row, 9, 1, 4).setNumberFormat(EM_RP_);
    };
    tot(t, 'BULAN INI', b.bi, '#DCEAF2'); tot(t + 2, 'S/D BULAN LALU', b.lalu, '#D9E4C4'); tot(t + 4, 'S/D BULAN INI', b.sdIni, '#F8C89A');
    r = t + 9;
  });
  sh.setFrozenRows(0);
}
function emRari_(sh, D, y) {
  var W = [40, 260, 280, 110, 110, 200, 150, 90, 220, 110, 140, 110]; W.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A:L').setFontFamily('Arial').setFontSize(10);
  var r = 2;
  D.forEach(function (b) {
    var BL = b.label.toUpperCase();
    sh.getRange(r, 3).setValue(emDate_(b.start)).setNumberFormat('dd/mm/yyyy');
    sh.getRange(r + 1, 1, 1, 9).merge().setValue('RA TERMIN ' + BL); sh.getRange(r + 1, 10, 1, 3).merge().setValue('RI TERMIN ' + BL);
    sh.getRange(r + 1, 1, 1, 12).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#FFFF00').setBorder(true, true, true, true, true, true);
    var H = ['NO', 'PELANGGAN', 'PROYEK', 'NPP', 'TANGGAL INVOICE', 'NO INVOICE', 'NILAI INVOICE\nRA TERMIN ' + BL, 'UMUR TAGIHAN (HARI)', 'PENJELASAN', 'RA TANGGAL CAIR', 'NOMINAL\nCAIR', 'TANGGAL\nCAIR'];
    sh.getRange(r + 2, 1, 1, 12).setValues([H]); sh.getRange(r + 3, 1, 1, 12).setValues([H.map(function (x, i) { return i + 1; })]);
    sh.getRange(r + 2, 1, 2, 12).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true).setBackground('#FFFF00').setBorder(true, true, true, true, true, true);
    var d = r + 4, V = b.ra.map(function (x, i) { return [i + 1, x.pel, x.proyek, x.npp, emDate_(x.tglInv), x.nomor, x.nilai === '' ? '-' : x.nilai, x.umur, x.ket, emDate_(x.rtgl) || '-', x.ri === '' ? '' : x.ri, emDate_(x.ritgl)]; });
    if (V.length) {
      sh.getRange(d, 1, V.length, 12).setValues(V).setBorder(true, true, true, true, true, true).setVerticalAlignment('middle');
      sh.getRange(d, 3, V.length, 1).setWrap(true); sh.getRange(d, 9, V.length, 1).setWrap(true);
      sh.getRange(d, 5, V.length, 1).setNumberFormat('dd/mm/yyyy'); sh.getRange(d, 10, V.length, 1).setNumberFormat('dd/mm/yyyy'); sh.getRange(d, 12, V.length, 1).setNumberFormat('dd/mm/yyyy');
      sh.getRange(d, 7, V.length, 1).setNumberFormat(EM_RP_); sh.getRange(d, 11, V.length, 1).setNumberFormat(EM_RP_);
      sh.getRange(d, 1, V.length, 1).setHorizontalAlignment('center'); sh.getRange(d, 8, V.length, 1).setHorizontalAlignment('center');
    }
    var t = d + V.length;
    sh.getRange(t, 1, 1, 12).setValues([['TOTAL', '', '', '', '', '', b.raTot, '', '', '', b.riTot, b.raTot ? b.riTot / b.raTot : '']]).setFontWeight('bold').setBackground('#DCEAF2').setBorder(true, true, true, true, true, true);
    sh.getRange(t, 7).setNumberFormat(EM_RP_); sh.getRange(t, 11).setNumberFormat(EM_RP_); sh.getRange(t, 12).setNumberFormat(EM_PCT_);
    r = t + 3;
  });
}
