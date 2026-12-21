/**
 * v227t/v227u — Cek penerimaan Kartu Piutang (Log Penerimaan) Januari–November 2026 terhadap file manual
 * "Rencana, realisasi, dan Rencana Tindak Lanjut HAD & Piutang 2026" (sheet INKASO CSU 2026 & RARI TERMIN CSU 2026).
 * Jalankan fungsi cekInkasoKartuPiutang dari editor Apps Script (pilih fungsi di atas → Jalankan).
 * HANYA MEMBACA: tidak ada data sistem yang diubah. Hasilnya SPREADSHEET BARU (di folder spreadsheet sistem), link di Log eksekusi:
 *   Ringkasan   — per bulan: INKASO manual vs penerimaan sistem, selisih, jumlah yang beda
 *   Detail INKASO — tiap transfer: COCOK / BEDA BULAN / BEDA NILAI / HANYA DI MANUAL / HANYA DI SISTEM + saran perbaikan
 *   Cek RA-RI   — tiap invoice RA manual: RI manual vs uang masuk invoice itu di Kartu Piutang
 */
var CI_TAHUN_ = 2026, CI_SAMPAI_ = 11, CI_KECUALI_ = /\bJF\s*$/i;
// [bulan, tanggal, pelanggan, NPP, jumlah] — baris transfer sheet INKASO CSU 2026 (Okt–Nov di file manual tanpa tanggal)
var CI_INK_ = [
  [1, "2026-01-06", "PT FAJARPUTERA DINASTI", "254C 1140 JT", 1941079799],
  [1, "2026-01-06", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 1484326359],
  [1, "2026-01-06", "PT FAJARPUTERA DINASTI", "254C 1141 JT", 371640102],
  [1, "2026-01-08", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 320000000],
  [1, "2026-01-09", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 306575509],
  [1, "2026-01-15", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 1484301359],
  [1, "2026-01-19", "PT HARAPAN INTI PERSADA INDAH", "264C 0087 JT", 110517000],
  [1, "2026-01-19", "PT HARAPAN INTI PERSADA INDAH", "264C 0088 JT", 448127282],
  [1, "2026-01-21", "PT BARRYCALLEBAUT INDONESIA", "254C 0569 JT", 2449122283],
  [1, "2026-01-22", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 2571701195],
  [1, "2026-01-23", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 3234745967],
  [1, "2026-01-27", "WIKA - WITON, KSO", "", 125283200],
  [1, "2026-01-30", "WIKA - WITON, KSO", "", 14062400],
  [2, "2026-02-05", "PT BARRY CALLEBAUT INDONESIA", "254C 0569 JT", 5114768501],
  [2, "2026-02-11", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 1484326359],
  [2, "2026-02-11", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 28572428],
  [2, "2026-02-12", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 2156327402],
  [2, "2026-02-20", "WIKA - WITON, KSO", "", 14062400],
  [2, "2026-02-25", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 2845441760],
  [2, "2026-02-26", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 320000000],
  [2, "2026-02-27", "KIDOH - WTON, KSO", "244C 0407 JF", 365768850],
  [2, "2026-02-27", "PT WIJAYA KARYA (Persero) Tbk", "244C 2045 JT", 1000000000],
  [3, "2026-03-04", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 5651884570],
  [3, "2026-03-09", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 556195200],
  [3, "2026-03-11", "WIKA - WITON, KSO", "", 125283200],
  [3, "2026-03-16", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 1357422832],
  [3, "2026-03-16", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 1809872108],
  [3, "2026-03-16", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 1809872108],
  [3, "2026-03-16", "PT FAJARPUTERA DINASTI", "254C 1141 JT", 3580059],
  [3, "2026-03-16", "PT WIJAYA KARYA (Persero) Tbk", "254C 1645 JT", 1040746514],
  [3, "2026-03-17", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 484918200],
  [3, "2026-03-31", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 1809897108],
  [3, "2026-03-31", "PT FAJARPUTERA DINASTI", "254C 1140 JT", 1941079799],
  [4, "2026-04-07", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 1896810907],
  [4, "2026-04-08", "PT FAJARPUTERA DINASTI", "264C 0089 JT", 1527211322],
  [4, "2026-04-08", "PT FAJARPUTERA DINASTI", "264C 0089 JT", 763618161],
  [4, "2026-04-08", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 1809872108],
  [4, "2026-04-08", "PT FAJARPUTERA DINASTI", "254C 1777 JT", 34869961],
  [4, "2026-04-09", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 2514929010],
  [4, "2026-04-10", "WIKA - WITON, KSO", "", 125283200],
  [4, "2026-04-15", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 1869438492],
  [4, "2026-04-15", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 2219732701],
  [4, "2026-04-23", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 3767651151],
  [4, "2026-04-24", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 311003339],
  [4, "2026-04-27", "WIKA - WITON, KSO", "", 14062400],
  [4, "2026-04-29", "PT WIJAYA KARYA (Persero) Tbk", "254C 1645 JT", 1000000000],
  [4, "2026-04-29", "PT WIJAYA KARYA (Persero) Tbk", "254C 1645 JT", 1000000000],
  [4, "2026-04-29", "PT WIJAYA KARYA (Persero) Tbk", "254C 1645 JT", 658768000],
  [5, "2026-05-07", "PT FAJAR PUTERA DINASTI", "244C 1876 JT", 6187265691],
  [5, "2026-05-07", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 138929700],
  [5, "2026-05-13", "PT FAJAR PUTERA DINASTI", "264C 0089 JT", 4581683967],
  [5, "2026-05-18", "WIKA - WITON, KSO", "", 125283200],
  [5, "2026-05-19", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 1676485756],
  [5, "2026-05-25", "WASKITA - RINENGGO, ANTARAKSA, KSO", "264C 0285 JL", 1765800000],
  [5, "2026-05-26", "WIKA - WITON, KSO", "", 14062400],
  [5, "2026-05-26", "WIKA - WITON, KSO", "", 14062400],
  [5, "2026-05-26", "PT ANDALAN INDAH PERTIWI", "244C 0660 JT", 557191617],
  [5, "2026-05-26", "PT HARAPAN INTI PERSADA INDAH", "264C 0087 JT", 264660586],
  [5, "2026-05-29", "KIDOH - WITON, KSO", "244C 0407 JF", 100000000],
  [5, "2026-05-29", "PT WIJAYA KARYA (PERSERO)", "244C 2045 JT", 1317536000],
  [6, "2026-06-02", "PT CAHAYA GEMILANG INDAH", "244C 0818 JT", 1610493068],
  [6, "2026-06-03", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 3855139619],
  [6, "2026-06-03", "PT FAJARPUTERA DINASTI", "254C 0611 JT", 48091896],
  [6, "2026-06-05", "PT MULIA BOGA RAYA", "254C 1975 JT", 975147100],
  [6, "2026-06-09", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 27087500],
  [6, "2026-06-09", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 91265625],
  [6, "2026-06-09", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 3597509540],
  [6, "2026-06-09", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 2282456481],
  [6, "2026-06-09", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 1427361566],
  [6, "2026-06-10", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 403887665],
  [6, "2026-06-10", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 319868071],
  [6, "2026-06-10", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 235316329],
  [6, "2026-06-10", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 205160226],
  [6, "2026-06-10", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 58778659],
  [6, "2026-06-15", "PT MUSTIKA INDAH PERMAI", "264C 0404 JT", 8084524140],
  [6, "2026-06-18", "WIKA - WITON, KSO", "", 125283200],
  [6, "2026-06-18", "WIKA - WITON, KSO", "", 125283200],
  [6, "2026-06-26", "PT HARAPAN INTI PERSADA INDAH", "264C 0088 JT", 93435144],
  [6, "2026-06-26", "PT HARAPAN INTI PERSADA INDAH", "264C 0087 JT", 140784843],
  [6, "2026-06-29", "PT FAJARPUTERA DINASTI", "264C 0089 JT", 3818065806],
  [6, "2026-06-30", "PT WIJAYA KARYA (Persero) Tbk", "234C 1520 JF", 2098559885],
  [6, "2026-06-30", "PT WIJAYA KARYA (Persero) Tbk", "234C 1519 JF", 92034153],
  [7, "2026-07-02", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 4638610387],
  [7, "2026-07-16", "KIDOH - WITON, KSO", "244C 0407 JF", 326825249],
  [7, "2026-07-21", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 3092166165],
  [7, "2026-07-23", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 3780263304],
  [7, "2026-07-27", "WIKA - WITON, KSO", "", 14062400],
  [7, "2026-07-27", "WIKA - WITON, KSO", "", 14062400],
  [7, "2026-07-28", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 301953839],
  [7, "2026-07-29", "PT FAJARPUTERA DINASTI", "244C 1872 JT", 2356092045],
  [7, "2026-07-29", "PT FAJARPUTERA DINASTI", "244C 1872 JT", 55708870],
  [7, "2026-07-31", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 4055758841],
  [7, "2026-07-31", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 2955817490],
  [7, "2026-07-31", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 618369416],
  [8, "2026-08-05", "PT FAJARPUTERA DINASTI", "254C 1140 JT", 2260817143],
  [8, "2026-08-05", "PT FAJARPUTERA DINASTI", "254C 1140 JT", 38669614],
  [8, "2026-08-05", "PT MUSTIKA INDAH PERMAI", "264C 0404 JT", 7105488267],
  [8, "2026-08-11", "PT WIJAYA KARYA (PERSERO)", "244C 2045 JT", 1976304000],
  [8, "2026-08-13", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 1442992145],
  [8, "2026-08-18", "PT BUMI SERPONG DAMAI", "254C 1092 JT", 1915292252],
  [8, "2026-08-18", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 2116104294],
  [8, "2026-08-22", "PT KARSA EKA NEO TEKNIK", "", 52189200],
  [8, "2026-08-24", "KIDOH - WITON, KSO", "244C 0407 JF", 505314937],
  [8, "2026-08-27", "PT BARRYCALLEBAUT INDONESIA", "254C 0569 JT", 255048686],
  [9, "2026-09-01", "WIKA - WITON, KSO", "", 125283200],
  [9, "2026-09-02", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 951000000],
  [9, "2026-09-02", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 345000000],
  [9, "2026-09-10", "PT HARAPAN INTI PERSADA INDAH", "264C 0087 JT", 91046505],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 251219521],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 445105983],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 282399539],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 176601942],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 329140252],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 211574773],
  [9, "2026-09-11", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 1335 JT", 290587706],
  [9, "2026-09-15", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 1043887286],
  [9, "2026-09-17", "PT KARSA EKA NEO TEKNIK", "264C 1501 JL", 145384200],
  [9, "2026-08-22", "PT KARSA EKA NEO TEKNIK", "264C 1284 JL", 52189200],
  [9, "2026-09-24", "PT MUSTIKA INDAH PERMAI", "264C 0404 JT", 4623084150],
  [9, "2026-09-24", "PT HARAPAN INTI PERSADA INDAH", "264C 0088 JT", 125057349],
  [9, "2026-09-25", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 1410609407],
  [9, "2026-09-28", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 2519978093],
  [9, "2026-09-28", "WIKA - WITON, KSO", "", 14062400],
  [9, "2026-09-30", "WIKA - WITON, KSO", "", 95972802],
  [9, "2026-09-30", "KIDOH - WITON, KSO", "244C 0407 JF", 542827853],
  [10, "", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 1201000000],
  [10, "", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 137404387],
  [10, "", "PT HARAPAN INTI PERSADA INDAH", "264C 0088 JT", 300646796],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 0397 JT", 191478800],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 0397 JT", 239348513],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 0089 JT", 5224132582],
  [10, "", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "254C 0823 JT", 5766264127],
  [10, "", "PT FAJARPUTERA DINASTI", "244C 1876 JT", 6187290691],
  [10, "", "PT INDAH KIAT PULP & PAPER", "254C 0824 JT", 695885511],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 1235 JT", 2782416794],
  [10, "", "PT MUSTIKA INDAH PERMAI", "264C 0404 JT", 3453003745],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 0397 JT", 239348513],
  [10, "", "PT FAJARPUTERA DINASTI", "264C 0397 JT", 243034695],
  [10, "", "WIKA - WITON, KSO", "", 250566400],
  [10, "", "WASKITA - RINENGGO - ANTARAKSA, KSO", "264C 0285 JL", 1324350000],
  [10, "", "PT ASTAKONA MEGAHTAMA", "254C 0166 JT", 585000000],
  [10, "", "PT KARSA EKA NEO TEKNIK", "", 7455600],
  [10, "", "PT KARSA EKA NEO TEKNIK", "", 52189200],
  [11, "", "KIDOH - WITON, KSO", "254C 0166 JT", 269395935],
  [11, "", "PT ASTAKONAMEGAHTAMA", "264C 0088 JT", 375478433],
  [11, "", "PT ASTAKONAMEGAHTAMA", "264C 0397 JT", 234189081],
  [11, "", "PT HARAPAN INTIPERSADA INDAH", "264C 0397 JT", 250000000],
  [11, "", "PT MUSTIKA INDAH PERMAI", "264C 0089 JT", 9866465454],
  [11, "", "PT KARSA EKA NEOTEKNIK", "244C 1876 JT", 145384200],
  [11, "", "PT INDAH KIAT PULP &PAPER", "264C 0718 JT", 4937031137],
  [11, "", "PT WIJAYA KARYA (PERSERO) TBk", "264C 0397 JT", 5291520000],
  [11, "", "PT SAI APPAREL INDUSTRIES", "264C 0397 JT", 158182440],
  [11, "", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "", 2998252],
  [11, "", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", "264C 0285 JL", 3560063],
  [11, "", "PT ASTAKONAMEGAHTAMA", "254C 0166 JT", 99062514],
  [11, "", "PT WIJAYA KARYA (PERSERO) TBk", "", 426471808],
  [11, "", "WIKA - WITON, KSO", "", 28124800],
  [11, "", "PT KARSA EKA NEO TEKNIK", "", 52189200],
  [11, "", "PT HARAPAN INTIPERSADA INDAH", "", 92886612],
  [11, "", "PT HARAPAN INTIPERSADA INDAH", "", 250000000]
];
// [bulan, nomor invoice, pelanggan, nilai RA, nominal cair (RI), tanggal cair] — sheet RARI TERMIN CSU 2026
var CI_RA_ = [
  [1, "KU.02.02/WB.4C.0111/2025", "PT ASTAKONA MEGAHTAMA", 1029238888, 320000000, "2026-01-08"],
  [1, "KU.02.02/WB-4C.0122/2025", "PT BARRY CALLEBAUT INDONESIA", 2206416472, 2449122283, "2026-01-21"],
  [1, "KU.02.02/WB-4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 329140252, 0, ""],
  [1, "KU.02.02/WB.4C.0129/2025", "PT ASTAKONA MEGAHTAMA", 437114017, 0, ""],
  [1, "KU.02.02/WB-4C.0152/2025", "PT FAJARPUTERA DINASTI", 1791513428, 1941079799, "2026-01-06"],
  [1, "KU.02.02/WB-4C.0154/2025", "PT FAJARPUTERA DINASTI", 1369936650, 1484326359, "2026-01-06"],
  [1, "KU.02.02/WB-4C.0155/2025", "PT FAJARPUTERA DINASTI", 1369936650, 1484301359, "2026-01-15"],
  [1, "KU.02.02/WB-4C.0158/2025", "PT FAJARPUTERA DINASTI", 342999632, 371640102, "2026-01-06"],
  [1, "KU.02.02/WB-4C.0168/2025", "KIDOH - WTON, KSO", 731537701, 0, ""],
  [1, "KU.02.02/WB-4C.0169/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 2641706415, 2571701195, "2026-01-22"],
  [1, "KU.02.02/WB.4C.0175/2025", "PT ASTAKONA MEGAHTAMA", 346182443, 0, ""],
  [1, "KU.02.02/WB-4C.0177/2025", "PT FAJARPUTERA DINASTI", 1369936649, 0, ""],
  [1, "KU.02.02/WB.4C.0180/2025", "WIKA - WITON KSO", 127840000, 125283200, "2026-01-27"],
  [1, "KU.02.02/WB.4C.0181/2025", "PT ASTAKONA MEGAHTAMA", 314073664, 306575509, "2026-01-09"],
  [1, "KU.02.02/WB.4C.004/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 269844108, 0, ""],
  [2, "KU.02.02/WB-4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 329140252, 0, ""],
  [2, "KU.02.02/WB-4C.0168/2025", "KIDOH - WTON, KSO", 731537701, 365768850, "2026-02-27"],
  [2, "KU.02.02/WB.4C.0169/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 290587706, 0, ""],
  [2, "KU.02.02/WB.4C.0175/2025", "PT ASTAKONA MEGAHTAMA", 346182443, 320000000, "2026-02-26"],
  [2, "KU.02.02/WB.4C.0176/2025", "PT BARRY CALLEBAUT INDONESIA", 4607899550, 5114768501, "2026-02-05"],
  [2, "KU.02.02/WB-4C.0177/2025", "PT FAJARPUTERA DINASTI", 1369936649, 1484326359, "2026-02-11"],
  [2, "KU.02.02/WB.4C.0191/2025", "PT INDAH KIAT PULP & PAPER", 3382250462, 2156327402, "2026-02-12"],
  [2, "KU.02.02/WB.4C.0193/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 1923407030, 0, ""],
  [2, "KU.02.02/WB.4C.002/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 25000000, 0, ""],
  [2, "KU.02.02/WB.4C.003/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 93750000, 0, ""],
  [2, "KU.02.02/WB.4C.004/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 269844108, 0, ""],
  [2, "KU.02.02/WB-4C.009/2026", "PT FAJARPUTERA DINASTI", 1252812950, 0, ""],
  [2, "KU.02.02/WB.4C.0015/2026", "PT INDAH KIAT PULP & PAPER", 3248049163, 2845441760, "2026-02-25"],
  [2, "KU.02.02/WB.4C.0013/2026", "WIKA - WITON, KSO", 127840000, 0, ""],
  [2, "", "PT WIJAYA KARYA", 500000000, 1000000000, "2026-02-27"],
  [3, "KU.02.02/WB.4C.0175/2025", "PT ASTAKONA MEGAHTAMA", 320000000, 0, ""],
  [3, "KU.02.02/WB-4C.0168/2025", "KIDOH - WTON, KSO", 365768851, 0, ""],
  [3, "KU.02.02/WB.4C.0013/2026", "WIKA - WITON, KSO", 127840000, 125283200, "2026-03-11"],
  [3, "KU.02.02/WB.4C.0193/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 1923407030, 0, ""],
  [3, "KU.02.02/WB.4C.0014/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 2283813830, 0, ""],
  [3, "KU.02.02/WB.4C.0169/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 290587705, 0, ""],
  [3, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 329140252, 0, ""],
  [3, "KU.02.02/WB.4C.0091/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 269844108, 0, ""],
  [3, "KU.02.02/WB-4C.009/2026", "PT FAJARPUTERA DINASTI", 1252812950, 1357422832, "2026-03-16"],
  [3, "KU.02.02/WB-4C.0010/2026", "PT FAJARPUTERA DINASTI", 1670417267, 1809872108, "2026-03-16"],
  [3, "KU.02.02/WB-4C.0016/2026", "PT FAJARPUTERA DINASTI", 1670417267, 1809872108, "2026-03-16"],
  [3, "KU.02.02/WB-4C.0033/2026", "PT FAJARPUTERA DINASTI", 704769877, 0, ""],
  [3, "KU.02.02/WB-4C.0034/2026", "PT FAJARPUTERA DINASTI", 1409539752, 0, ""],
  [3, "KU.02.02/WB-4C.0026/2026", "PT FAJARPUTERA DINASTI", 1791513428, 1941104799, "2026-03-31"],
  [3, "KU.02.02/WB.4C.0191/2025", "PT INDAH KIAT PULP & PAPER", 762982798, 0, ""],
  [3, "KU.02.02/WB.4C.0015/2026", "PT INDAH KIAT PULP & PAPER", 2567973511, 0, ""],
  [3, "", "PT WIJAYA KARYA", 1000000000, 1040746514, "2026-03-16"],
  [4, "KU.02.02/WB.4C.0027/2026", "PT FAJARPUTERA DINASTI", 1670417267, 1809872108, "2026-04-08"],
  [4, "KU.02.02/WB.4C.0027/2026", "PT FAJARPUTERA DINASTI", 45936475, 34869961, "2026-04-08"],
  [4, "KU.02.02/WB.4C.0033/2026", "PT FAJARPUTERA DINASTI", 704769877, 763618161, "2026-04-08"],
  [4, "KU.02.02/WB.4C.0034/2026", "PT FAJARPUTERA DINASTI", 1409539752, 1527211322, "2026-04-08"],
  [4, "KU.02.02/WB.4C.0032/2026", "PT FAJARPUTERA DINASTI", 5710466721, 0, ""],
  [4, "KU.02.02/WB.4C.0111/2025", "PT ASTAKONA MEGAHTAMA", 311003339, 311003339, "2026-04-24"],
  [4, "KU.02.02/WB.4C.0175/2025", "PT ASTAKONA MEGAHTAMA", 319868071, 0, ""],
  [4, "KU.02.02/WB.4C.0038/2026", "PT ASTAKONA MEGAHTAMA", 235316329, 0, ""],
  [4, "KU.02.02/WB.4C.0046/2026", "PT ASTAKONA MEGAHTAMA", 205160226, 0, ""],
  [4, "KU.02.02/WB.4C.0191/2025", "PT INDAH KIAT PULP & PAPER", 616061637, 0, ""],
  [4, "KU.02.02/WB.4C.0015/2026", "PT INDAH KIAT PULP & PAPER", 2438734318, 1896810907, "2026-04-07"],
  [4, "KU.02.02/WB.4C.0031/2026", "PT INDAH KIAT PULP & PAPER", 4844007290, 3767651151, "2026-04-23"],
  [4, "KU.02.02/WB.4C.0193/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 1923407030, 1869438492, "2026-04-15"],
  [4, "KU.02.02/WB.4C.0014/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 2283813830, 2219732701, "2026-04-15"],
  [4, "KU.02.02/WB.4C.0169/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 290587705, 0, ""],
  [4, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 329140252, 0, ""],
  [4, "KU.02.02/WB.4C.0091/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 269844108, 0, ""],
  [4, "KU.02.02/WB-4C.0045/2025", "PT FAJARPUTERA DINASTI", 1486408000, 0, ""],
  [5, "KU.02.02/WB.4C.0032/2026", "PT FAJARPUTERA DINASTI", 5559139353, 6187265640, "2026-05-07"],
  [5, "KU.02.02/WB.4C.0041/2026", "PT FAJARPUTERA DINASTI", 4116560849, 4581683967, "2026-05-13"],
  [5, "KU.02.02/WB.4C.0055/2026", "PT FAJARPUTERA DINASTI", 3463777348, 0, ""],
  [5, "KU.02.02/WB.4C.0059/2026", "PT MULIA BOGA RAYA", 900000000, 0, ""],
  [5, "KU.02.02/WB.4C.0043/2026", "WIKA - WITON, KSO", 125283200, 125283200, "2026-05-18"],
  [5, "KU.02.02/WB.4C.0168/2025", "KIDOH - WITON, KSO", 446237998, 100000000, "2026-05-29"],
  [5, "KU.02.02/WB.4C.0063/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 3939187950, 0, ""],
  [5, "KU.02.02/WB.4C.0067/2026", "WASKITA - RINENGGO - ANTARAKSA, KSO", 1620000000, 1765800000, "2026-05-25"],
  [5, "KU.02.02/WB.4C.0053/2026", "PT HARAPAN INTI PERSADA INDAH", 237791491, 264660586, "2026-05-26"],
  [5, "KU.02.02/WB.4C.0054/2026", "PT HARAPAN INTI PERSADA INDAH", 86234558, 0, ""],
  [5, "KU.02.02/WB.4C.0045/2026", "PT CAHAYA GEMILANG INDAH", 1486408000, 0, ""],
  [5, "KU.02.02/WB.4C.0052/2026", "PT INDAH KIAT PULP & PAPER", 500000000, 1676485756, "2026-05-19"],
  [6, "KU.02.02/WB.4C.0109/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 134394666, 0, ""],
  [6, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 135449442, 0, ""],
  [6, "KU.02.02/WB.4C.0129/2025", "PT ASTAKONA MEGAHTAMA", 403887664, 403887665, "2026-06-10"],
  [6, "KU.02.02/WB.4C.0129/2025", "PT ASTAKONA MEGAHTAMA", 319868071, 319868071, "2026-06-10"],
  [6, "KU.02.02/WB.4C.0188/2026", "PT FAJARPUTERA DINASTI", 342509163, 0, ""],
  [6, "KU.02.02/WB.4C.0187/2025", "PT FAJARPUTERA DINASTI", 42874954, 0, ""],
  [6, "KU.02.02/WB.4C.002/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 24337500, 27087500, "2026-06-09"],
  [6, "KU.02.02/WB.4C.003/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 91265625, 91265625, "2026-06-09"],
  [6, "KU.02.02/WB.4C.0045/2026", "PT CAHAYA GEMILANG INDAH", 1486408000, 1610493068, "2026-06-02"],
  [6, "KU.02.02/WB.4C.0055/2026", "PT FAJARPUTERA DINASTI", 3463777348, 3855139619, "2026-06-03"],
  [6, "KU.02.02/WB.4C.0054/2026", "PT HARAPAN INTI PERSADA INDAH", 86234558, 93435144, "2026-06-26"],
  [6, "KU.02.02/WB.4C.0063/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 3939187950, 3597509540, "2026-06-09"],
  [6, "KU.02.02/WB.4C.0064/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 555590795, 0, ""],
  [6, "KU.02.02/WB.4C.0070/2026", "PT FAJARPUTERA DINASTI", 3430467374, 3818065806, "2026-06-29"],
  [6, "KU.02.02/WB.4C.0087/2026", "PT INDAH KIAT PULP & PAPER", 4127813470, 0, ""],
  [6, "KU.02.02/WB.4C.0093/2026", "PT MUSTIKA INDAH PERMAI", 7000000000, 8084524140, "2026-06-15"],
  [6, "KU.02.02/WB.4C.0064/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 500000000, 0, ""],
  [6, "KU.02.02/WB.4C.0110/2025", "PT WIJAYA KARYA (PERSERO) TBK", 1000000000, 0, ""],
  [7, "KU.02.02/WB.4C.0109/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 134394666, 0, ""],
  [7, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 135449442, 0, ""],
  [7, "KU.02.02/WB.4C.0193/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 2998252, 0, ""],
  [7, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 3560063, 0, ""],
  [7, "KU.02.02/WB.4C.0064/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 555590795, 618369416, "2026-07-31"],
  [7, "KU.02.02/WB.4C.0090/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 3609205734, 4055758841, "2026-07-31"],
  [7, "KU.02.02/WB.4C.0099/2026", "PT FAJARPUTERA DINASTI", 2116894883, 2356092045, "2026-07-29"],
  [7, "KU.02.02/WB.4C.0083/2026", "PT ASTAKONA MEGAHTAMA", 131956755, 301953839, "2026-07-28"],
  [7, "KU.02.02/WB.4C.0084/2026", "PT ASTAKONA MEGAHTAMA", 630601551, 0, ""],
  [7, "KU.02.02/WB.4C.0105/2026", "PT ASTAKONA MEGAHTAMA", 579683930, 0, ""],
  [7, "KU.02.02/WB.4C.060/2026", "PT BUMI SERPONG DAMAI", 1720846338, 0, ""],
  [7, "KU.02.02/WB.4C.0087/2026", "PT INDAH KIAT PULP & PAPER", 4052903655, 4638610387, "2026-07-02"],
  [7, "KU.02.02/WB.4C.0168/2025", "KIDOH - WITON, KSO", 265768851, 326825249, "2026-07-16"],
  [7, "KU.02.02/WB.4C.0011/2026", "KIDOH - WITON, KSO", 454013929, 0, ""],
  [7, "KU.02.02/WB.4C.0103/2026", "PT FAJARPUTERA DINASTI", 2000000000, 0, ""],
  [7, "KU.02.02/WB.4C.0106/2027", "PT INDAH KIAT PULP & PAPER", 2992131157, 3780263304, "2026-07-23"],
  [7, "KU.02.02/WB.4C.0062/2026", "KIDOH - WITON, KSO", 100000000, 0, ""],
  [8, "KU.02.02/WB.4C.0109/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 134394666, 0, ""],
  [8, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 135449442, 0, ""],
  [8, "KU.02.02/WB.4C.0193/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 2998252, 0, ""],
  [8, "KU.02.02/WB.4C.0131/2025", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 3560063, 0, ""],
  [8, "KU.02.02/WB.4C.0103/2026", "PT FAJARPUTERA DINASTI", 2031292560, 2299486757, "2026-08-05"],
  [8, "KU.02.02/WB.4C.0084/2026", "PT ASTAKONA MEGAHTAMA", 630601551, 1442992145, "2026-08-13"],
  [8, "KU.02.02/WB.4C.0105/2026", "PT ASTAKONA MEGAHTAMA", 579683930, 0, ""],
  [8, "KU.02.02/WB.4C.0112/2026", "PT ASTAKONA MEGAHTAMA", 210815392, 0, ""],
  [8, "KU.02.02/WB.4C.060/2026", "PT BUMI SERPONG DAMAI", 1720846338, 1915292252, "2026-08-18"],
  [8, "KU.02.02/WB.4C.0106/2027", "PT INDAH KIAT PULP & PAPER", 2461255872, 0, ""],
  [8, "KU.02.02/WB.4C.0132/2026", "PT INDAH KIAT PULP & PAPER", 1526511712, 2116104294, "2026-08-18"],
  [8, "KU.02.02/WB.4C.0111/2026", "PT MUSTIKA INDAH PERMAI", 6384118900, 7105488267, "2026-08-05"],
  [8, "KU.02.02/WB.4C.0081/2026", "PT HARAPAN INTI PERSADA INDAH", 82916602, 0, ""],
  [8, "KU.02.02/WB.4C.0116/2026", "PT HARAPAN INTI PERSADA INDAH", 112431263, 0, ""],
  [8, "KU.02.02/WB.4C.0117/2026", "PT HARAPAN INTI PERSADA INDAH", 270124279, 0, ""],
  [8, "KU.02.02/WB.4C.0011/2026", "KIDOH - WITON, KSO", 454013929, 505314937, "2026-08-24"],
  [8, "KU.02.02/WB-4C.0138/2026", "PT FAJARPUTERA DINASTI", 3000000000, 0, ""],
  [8, "KU.02.02/WB.4C.0176/2025", "PT BARRY CALLEBAUT INDONESIA", 461257637, 255048686, "2026-08-27"],
  [9, "KU.02.02/WB.4C.0084/2026", "PT ASTAKONA MEGAHTAMA", 630601551, 951000000, "2026-09-02"],
  [9, "KU.02.02/WB.4C.0105/2026", "PT ASTAKONA MEGAHTAMA", 579683930, 345000000, "2026-09-02"],
  [9, "KU.02.02/WB.4C.0112/2026", "PT ASTAKONA MEGAHTAMA", 210815392, 0, ""],
  [9, "KU.02.02/WB-4C.0124/2026", "PT FAJARPUTERA DINASTI", 176722483, 0, ""],
  [9, "KU.02.02/WB-4C.0125/2026", "PT FAJARPUTERA DINASTI", 220903104, 0, ""],
  [9, "KU.02.02/WB-4C.0135/2026", "PT FAJARPUTERA DINASTI", 220903104, 0, ""],
  [9, "KU.02.02/WB-4C.0144/2026", "PT MUSTIKA INDAH PERMAI", 4153735550, 4623084200, "2026-09-24"],
  [9, "KU.02.02/WB.4C.0081/2026", "PT HARAPAN INTI PERSADA INDAH", 82916603, 91046505, "2026-09-10"],
  [9, "KU.02.02/WB.4C.0116/2026", "PT HARAPAN INTI PERSADA INDAH", 112431263, 125057249, "2026-09-24"],
  [9, "KU.02.02/WB.4C.0117/2026", "PT HARAPAN INTI PERSADA INDAH", 270124279, 0, ""],
  [9, "KU.02.02/WB.4C.0106/2026", "PT INDAH KIAT PULP & PAPER", 2379965700, 2519978093, "2026-09-28"],
  [9, "KU.02.02/WB.4C.0132/2026", "PT INDAH KIAT PULP & PAPER", 1421308539, 1410609407, "2026-09-25"],
  [9, "KU.02.02/WB.4C.0153/2026", "PT INDAH KIAT PULP & PAPER", 1026103013, 1043887286, "2026-09-15"],
  [9, "KU.02.02/WB.4C.0133/2026", "KIDOH - WITON, KSO", 519694721, 542827853, "2026-09-30"],
  [9, "KU.02.02/WB.4C.0141/2026", "WIJAYA KARYA REKAYASA KONSTRUKSI", 7422473509, 0, ""],
  [9, "KU.02.02/WB.4C.0114/2026", "WIKA - WITON, KSO", 125283200, 125283200, "2026-09-01"],
  [10, "KU.02.02/WB.4C.004/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 269844108, 0, ""],
  [10, "KU.02.02/WB.4C.0855/2026", "KIDOH - WTON, KSO", 494714939, 0, ""],
  [10, "KU.02.02/WB.4C.0104/2026", "PT FAJARPUTERA DINASTI", 451128224, 0, ""],
  [10, "KU.02.02/WB-4C.0105/2026", "PT ASTAKONA MEGAHTAMA", 407921145, 1201000000, "2026-10-27"],
  [10, "KU.02.02/WB-4C.0112/2026", "PT ASTAKONA MEGAHTAMA", 149292925, 137404387, "2026-10-22"],
  [10, "KU.02.02/WB-4C.0117/2026", "PT HARAPAN INTI PERSADA INDAH", 270124279, 300646796, "2026-10-23"],
  [10, "KU.02.02/WB-4C.0124/2026", "PT FAJARPUTERA DINASTI", 172039337, 191478800, "2026-10-01"],
  [10, "KU.02.02/WB.4C.0125/2026", "PT FAJARPUTERA DINASTI", 215049172, 239348513, "2026-10-01"],
  [10, "KU.02.02/WB.4C.0137/2026", "PT ASTAKONA MEGAHTAMA", 289296459, 0, ""],
  [10, "KU.02.02/WB.4C.0138/2026", "PT FAJARPUTERA DINASTI", 4693786254, 5224132582, "2026-10-19"],
  [10, "KU.02.02/WB.4C.0141/2026", "PT WIJAYA KARYA REKAYASA KONSTRUKSI", 7433473509, 5766264127, "2026-10-23"],
  [10, "KU.02.02/WB.4C.0145/2026", "PT ASTAKONA MEGAHTAMA", 152106692, 0, ""],
  [10, "KU.02.02/WB.4C.0149/2026", "PT WIJAYA KARYA (PERSERO) Tbk", 591888000, 0, ""],
  [10, "KU.02.02/WB.4C.0151/2026", "PT FAJARPUTERA DINASTI", 5559139352, 6187290691, "2026-10-28"],
  [10, "KU.02.02/WB.4C.0153/2026", "PT INDAH KIAT PULP & PAPER", 739319163, 695885511, "2026-10-26"],
  [10, "KU.02.02/WB.4C.0159/2026", "PT FAJARPUTERA DINASTI", 145466587, 2782416794, "2026-10-26"],
  [10, "KU.02.02/WB.4C.0160/2026", "PT FAJARPUTERA DINASTI", 519333541, 0, ""],
  [10, "KU.02.02/WB.4C.0161/2026", "PT FAJARPUTERA DINASTI", 136099130, 0, ""],
  [10, "-", "PT HUTAMA KARYA INFRASTRUKTUR", 270351600, 0, ""],
  [10, "KU.02.02/WB.4C.0194/2026", "PT MUSTIKA INDAH PERMAI", 9106105634, 3453003745, "2026-10-27"],
  [11, "KU.02.02/WB.4C.004/2026", "KIDOH - WITON, KSO", 480505915, 269395935, "2026-11-06"],
  [11, "KU.02.02/WB.4C.0855/2026", "KIDOH - WITON, KSO", 340847958, 0, ""],
  [11, "KU.02.02/WB.4C.0104/2026", "PT ASTAKONAMEGAHTAMA", 375478433, 375478433, "2026-11-06"],
  [11, "KU.02.02/WB-4C.0137/2026", "PT ASTAKONAMEGAHTAMA", 234189081, 234189081, "2026-11-18"],
  [11, "KU.02.02/WB-4C.0112/2026", "PT HARAPAN INTIPERSADA INDAH", 802238225, 250000000, "2026-11-20"],
  [11, "KU.02.02/WB-4C.0117/2026", "PT HARAPAN INTIPERSADA INDAH", 177082900, 0, ""],
  [11, "KU.02.02/WB-4C.0124/2026", "PT MUSTIKA INDAH PERMAI", 8864793835, 9866465454, "2026-11-05"],
  [11, "KU.02.02/WB.4C.0125/2026", "PT FAJARPUTERADINASTI", 1558000624, 0, ""],
  [11, "KU.02.02/WB.4C.0137/2026", "PT FAJARPUTERADINASTI", 1558000624, 0, ""],
  [11, "KU.02.02/WB.4C.0138/2026", "PT FAJARPUTERADINASTI", 145466587, 0, ""],
  [11, "KU.02.02/WB.4C.0141/2026", "PT KARSA EKA NEOTEKNIK", 130712400, 145384200, "2026-11-11"],
  [11, "KU.02.02/WB.4C.0145/2026", "PT FAJARPUTERADINASTI", 408297389, 0, ""],
  [11, "KU.02.02/WB.4C.0149/2026", "PT HUTAMA KARYAINFRASTRUKTUR", 237105660, 0, ""],
  [11, "KU.02.02/WB.4C.0151/2026", "PT INDAH KIAT PULP &PAPER", 4378422227, 4937031137, "2026-11-17"],
  [11, "KU.02.02/WB.4C.0153/2026", "WASKITA - RINENGGO -ANTARAKSA, KSO", 595350000, 0, ""],
  [11, "KU.02.02/WB.4C.0159/2026", "PT WIJAYA KARYAREKAYASA KONSTRUKSI", 134394666, 0, ""],
  [11, "KU.02.02/WB.4C.0160/2026", "PT WIJAYA KARYAREKAYASA KONSTRUKSI", 135449442, 0, ""],
  [11, "KU.02.02/WB.4C.0149/2025", "PT WIJAYA KARYA (PERSERO) TBk", 5291000000, 5291520000, "2026-11-02"],
  [11, "KU.02.02/WB-4C.0112/2026", "PT HARAPAN INTIPERSADA INDAH", 802238225, 92886612, "2026-11-30"],
  [11, "KU.02.02/WB-4C.0112/2026", "PT HARAPAN INTIPERSADA INDAH", 802238225, 250000000, "2026-11-30"]
];

function cekInkasoKartuPiutang() {
  var out = compute_(), ctx = out.ctx;
  var R = ciCompare_(ctx, ENGINE, CI_TAHUN_, CI_SAMPAI_, CI_INK_, CI_RA_);
  var ss = SpreadsheetApp.create('Cek INKASO & RA-RI ' + CI_TAHUN_ + ' — Kartu Piutang vs file manual (' + (out.today || ctx.today) + ')');
  try { var src = DriveApp.getFileById(SpreadsheetApp.getActive().getId()), dir = src.getParents(); if (dir.hasNext()) DriveApp.getFileById(ss.getId()).moveTo(dir.next()); } catch (e) { }
  var s1 = ss.getSheets()[0].setName('Ringkasan'), s2 = ss.insertSheet('Detail INKASO'), s3 = ss.insertSheet('Cek RA-RI');
  ciWrite_(s1, R.sum, { money: [2, 3, 4, 8, 10, 11, 12], widths: [110, 150, 150, 140, 70, 80, 90, 150, 90, 150, 150, 140] });
  ciWrite_(s2, R.det, { money: [7, 8, 9], date: [3, 4], widths: [90, 150, 95, 95, 260, 110, 140, 140, 120, 260, 150, 420], color: 2 });
  ciWrite_(s3, R.rari, { money: [4, 5, 6, 9], date: [7], widths: [90, 230, 250, 140, 140, 140, 110, 160, 140, 190, 380], color: 10 });
  SpreadsheetApp.flush();
  Logger.log('Selesai · ' + R.det.length + ' baris INKASO, ' + R.rari.length + ' baris RA · ' + ss.getUrl());
  return ss.getUrl();
}

function ciWrite_(sh, rows, o) {
  var nc = rows[0].length;
  sh.getRange(1, 1, rows.length, nc).setValues(rows).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('top');
  sh.getRange(1, 1, 1, nc).setBackground('#FFFF00').setFontWeight('bold').setWrap(true).setHorizontalAlignment('center');
  sh.setFrozenRows(1);
  (o.money || []).forEach(function (c) { if (rows.length > 1) sh.getRange(2, c, rows.length - 1, 1).setNumberFormat('#,##0;(#,##0);"-"'); });
  (o.date || []).forEach(function (c) { if (rows.length > 1) sh.getRange(2, c, rows.length - 1, 1).setNumberFormat('dd/mm/yyyy'); });
  (o.widths || []).forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  if (o.color) {
    var C = { 'DIKECUALIKAN': '#eeeeee', 'COCOK': '#d9ead3', 'SAMA': '#d9ead3', 'BEDA': '#fff2cc', 'HANYA': '#f4cccc', 'TIDAK': '#f4cccc', 'BELUM': '#eeeeee', 'TANPA': '#eeeeee' };
    var bg = rows.slice(1).map(function (r) { var s = String(r[o.color - 1]), k = Object.keys(C).filter(function (x) { return s.indexOf(x) === 0; })[0]; return [k ? C[k] : null]; });
    if (bg.length) sh.getRange(2, o.color, bg.length, 1).setBackgrounds(bg);
  }
  var last = rows[rows.length - 1];
  if (String(last[0]) === 'TOTAL') sh.getRange(rows.length, 1, 1, nc).setFontWeight('bold').setBackground('#eeeeee');
}

function ciDate_(s) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ''))) return ''; var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }

/** Inti perbandingan (murni, tanpa SpreadsheetApp) — dipakai juga oleh uji otomatis. */
function ciCompare_(ctx, E, y, mUp, INK, RA) {
  var BL = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var pk = function (v) { return String(v || '').toUpperCase().replace(/\b(PT|TBK|PERSERO|CV)\b/g, '').replace(/[^A-Z0-9]/g, ''); };
  var ym = function (t) { return String(t || '').slice(0, 7); }, mon = function (t) { return +String(t).slice(5, 7); };
  var rp = function (n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  var TOL = 1000, eq = function (a, b) { return Math.abs(a - b) <= TOL; };
  var y0 = y + '-01-01', y1 = y + '-' + (mUp < 10 ? '0' : '') + mUp + '-31';
  // --- penerimaan sistem per transfer (Log Penerimaan / Kartu Piutang): uang masuk, tanpa pindah buku & kompensasi
  var G = {}, ord = [];
  ctx.pays.forEach(function (p) {
    if (!p.tgl || p.tgl < y0 || p.tgl > y1 || !(p.nominal > 0) || p._nk) return;
    var i = p._inv, pel = i ? i.pelanggan : (p.pelanggan || ''), k = p.tgl + '|' + (String(p.ref || '').trim() || '#' + p._row) + '|' + pk(pel);
    var g = G[k]; if (!g) { g = G[k] = { tgl: p.tgl, m: mon(p.tgl), pel: pel, k: pk(pel), npp: i ? String(i.npp || '') : '', j: 0, inv: [], idp: [], ref: String(p.ref || ''), cat: [] }; ord.push(k); }
    g.j += p.nominal; var no = i ? i.nomor : (p.inv || '(tanpa nomor)'); if (g.inv.indexOf(no) < 0) g.inv.push(no); g.idp.push(p.idp);
    if (!i) g.cat.push('invoice tidak ditemukan di sistem'); if (p._migr) g.cat.push('baris MIGRASI');
  });
  // v227x: sama dengan INKASO aplikasi — penerimaan yang invoicenya tidak ada di Monitoring Invoice TIDAK dihitung (ditampilkan terpisah)
  var NOI = [], SY = [];
  ord.forEach(function (k) { var g = G[k]; g.j = Math.round(g.j); g.used = false; (g.cat.indexOf('invoice tidak ditemukan di sistem') >= 0 ? NOI : SY).push(g); });
  // v227w: penerimaan di luar sistem (Parameter INKASO_LUAR) ikut sebagai penerimaan sistem
  (E.inkLuar ? E.inkLuar(ctx, y0, y1) : []).forEach(function (x) { SY.push({ tgl: x.tgl, m: mon(x.tgl), pel: x.pel, k: pk(x.pel), npp: x.npp, j: x.nominal, inv: ['(di luar sistem · Parameter INKASO_LUAR)'], idp: [], ref: '', cat: [], used: false }); });
  var MA = INK.filter(function (r) { return r[0] <= mUp; }).map(function (r) { return { m: r[0], tgl: r[1], pel: r[2], k: pk(r[2]), npp: r[3], j: r[4], used: false }; });
  var pairs = [];
  var pass = function (st, f) { MA.forEach(function (a) { if (a.used) return; var b = SY.filter(function (s) { return !s.used && f(a, s); })[0]; if (b) { a.used = b.used = true; pairs.push({ st: st, a: a, b: b }); } }); };
  pass('COCOK', function (a, s) { return a.k === s.k && eq(a.j, s.j) && (a.tgl ? a.tgl === s.tgl : a.m === s.m); });
  pass('COCOK · tanggal beda', function (a, s) { return a.k === s.k && eq(a.j, s.j) && a.m === s.m; });
  pass('COCOK · nama pelanggan beda', function (a, s) { return eq(a.j, s.j) && a.m === s.m && (!a.tgl || a.tgl === s.tgl); });
  pass('BEDA BULAN', function (a, s) { return a.k === s.k && eq(a.j, s.j); });
  MA.forEach(function (a) { if (!a.used && CI_KECUALI_.test(a.npp) && /WIJAYA ?KARYA \(PERSERO\)/i.test(a.pel)) { a.used = true; pairs.push({ st: 'DIKECUALIKAN', a: a }); } });
  // digabung / dipecah: per pelanggan per bulan, sisa manual = sisa sistem
  var grp = function (L, k) { var o = {}; L.forEach(function (x) { if (!x.used) (o[x.k + '|' + x.m] = o[x.k + '|' + x.m] || []).push(x); }); return o; };
  var gA = grp(MA), gS = grp(SY);
  Object.keys(gA).forEach(function (k) {
    var la = gA[k], ls = gS[k]; if (!ls) return;
    var sa = la.reduce(function (t, x) { return t + x.j; }, 0), ss = ls.reduce(function (t, x) { return t + x.j; }, 0);
    if (Math.abs(sa - ss) <= 100000) { la.forEach(function (x) { x.used = true; }); ls.forEach(function (x) { x.used = true; }); pairs.push({ st: eq(sa, ss) ? 'COCOK · digabung/dipecah' : 'COCOK · digabung/dipecah, selisih adm bank', A: la, B: ls }); }
    else if (la.length === 1 && ls.length === 1) { la[0].used = ls[0].used = true; pairs.push({ st: 'BEDA NILAI', a: la[0], b: ls[0] }); }
  });
  MA.forEach(function (a) { if (!a.used) pairs.push({ st: 'HANYA DI MANUAL', a: a }); });
  SY.forEach(function (s) { if (!s.used) pairs.push({ st: 'HANYA DI SISTEM', b: s }); });
  NOI.forEach(function (s) { pairs.push({ st: 'TANPA INVOICE · tidak dihitung', b: s }); });
  var saran = function (p) {
    var a = p.a, b = p.b;
    switch (p.st) {
      case 'DIKECUALIKAN': return 'Readymix limpahan divisi yang bubar 2023 (NPP JF) — tidak ada di sistem. Jalankan isiInkasoLuarJF agar tercatat di Parameter INKASO_LUAR.';
      case 'COCOK': case 'COCOK · nama pelanggan beda': case 'COCOK · digabung/dipecah': return '';
      case 'COCOK · digabung/dipecah, selisih adm bank': return 'Selisih kecil (adm bank). ';
      case 'COCOK · tanggal beda': return a.tgl ? 'Samakan tanggal: sistem ' + b.tgl + ', manual ' + a.tgl : '';
      case 'BEDA BULAN': return 'Bulan berbeda: sistem ' + BL[b.m - 1] + ' (' + b.tgl + '), manual ' + BL[a.m - 1] + '. Cek tanggal rekening koran, lalu betulkan TANGGAL BAYAR di Log Penerimaan atau di file manual.';
      case 'BEDA NILAI': return 'Nilai berbeda ' + rp(b.j - a.j) + '. Cek apakah ada transfer yang belum dicatat / salah ketik nominal.';
      case 'HANYA DI MANUAL': return 'Tidak ada di Kartu Piutang. Bila memang uang termin: catat di Log Penerimaan (tanggal, ref, nomor invoice). Bila bukan pembayaran invoice (titipan / uang muka belum ditagih / lain-lain), memang tidak masuk sistem.';
      case 'HANYA DI SISTEM': return 'Tidak ada di INKASO manual. Cek apakah lupa dimasukkan ke file manual, atau tanggal bayarnya salah tahun/bulan.' + (b.cat.length ? ' Catatan: ' + b.cat.filter(function (x, i, z) { return z.indexOf(x) === i; }).join(', ') + '.' : '');
      case 'TANPA INVOICE · tidak dihitung': return 'Ada di Log Penerimaan tetapi invoicenya tidak ada di Monitoring Invoice, jadi TIDAK ikut INKASO aplikasi (tidak dijumlah di kolom sistem).' + (b.cat.indexOf('baris MIGRASI') >= 0 ? ' Baris MIGRASI — bila nominalnya hanya asumsi, hapus barisnya.' : ' Bila uang termin sungguhan (invoice sebelum sistem), catat lewat Parameter INKASO_LUAR (isiInkasoLuarLama).');
      default: return '';
    }
  };
  var det = [['BULAN', 'STATUS', 'TGL MANUAL', 'TGL SISTEM', 'PELANGGAN', 'NPP', 'JUMLAH MANUAL', 'JUMLAH SISTEM', 'SELISIH (SISTEM − MANUAL)', 'INVOICE (SISTEM)', 'ID PENERIMAAN', 'SARAN']];
  var ordSt = { 'DIKECUALIKAN': 8, 'HANYA DI MANUAL': 0, 'HANYA DI SISTEM': 1, 'BEDA BULAN': 2, 'BEDA NILAI': 3, 'COCOK · tanggal beda': 4, 'COCOK · nama pelanggan beda': 5, 'COCOK · digabung/dipecah': 6, 'COCOK · digabung/dipecah, selisih adm bank': 6, 'COCOK': 7, 'TANPA INVOICE · tidak dihitung': 9 };
  var lines = [];
  pairs.forEach(function (p) {
    var A = p.A || (p.a ? [p.a] : []), B = p.B || (p.b ? [p.b] : []);
    var m = A.length ? A[0].m : B[0].m, ja = A.reduce(function (t, x) { return t + x.j; }, 0), jb = B.reduce(function (t, x) { return t + x.j; }, 0);
    lines.push({ m: m, o: ordSt[p.st], t: (A[0] || B[0]).tgl || (B[0] || {}).tgl || '', r: [BL[m - 1], p.st, ciDate_(A.length === 1 ? A[0].tgl : ''), ciDate_(B.length === 1 ? B[0].tgl : ''),
      A.length ? A[0].pel : B[0].pel, (A[0] && A[0].npp) || (B[0] && B[0].npp) || '', A.length ? ja : '', B.length ? jb : '', /^TANPA/.test(p.st) ? '' : A.length && B.length ? jb - ja : (B.length ? jb : -ja),
      [].concat.apply([], B.map(function (x) { return x.inv; })).filter(function (x, i, z) { return z.indexOf(x) === i; }).join(', '), [].concat.apply([], B.map(function (x) { return x.idp; })).join(', '), saran(p) + (p.A ? A.length + ' transfer manual = ' + B.length + ' transfer sistem.' : '')] });
  });
  lines.sort(function (x, z) { return x.m - z.m || x.o - z.o || (x.t < z.t ? -1 : x.t > z.t ? 1 : 0); });
  lines.forEach(function (l) { det.push(l.r); });
  // --- ringkasan per bulan
  var sum = [['BULAN', 'INKASO MANUAL', 'PENERIMAAN SISTEM (KARTU PIUTANG)', 'SELISIH (SISTEM − MANUAL)', 'COCOK', 'BEDA BULAN / NILAI', 'HANYA DI MANUAL', 'Rp HANYA DI MANUAL', 'HANYA DI SISTEM', 'Rp HANYA DI SISTEM', 'Rp DIKECUALIKAN (JF)', 'SELISIH TANPA JF']], T = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
  for (var m = 1; m <= mUp; m++) {
    var L = lines.filter(function (l) { return l.m === m; }).map(function (l) { return l.r; });
    var ma = MA.filter(function (a) { return a.m === m; }).reduce(function (t, a) { return t + a.j; }, 0), sy = SY.filter(function (s) { return s.m === m; }).reduce(function (t, s) { return t + s.j; }, 0);
    var c = function (re) { return L.filter(function (r) { return re.test(r[1]); }); };
    var v = [ma, sy, sy - ma, c(/^COCOK/).length, c(/^BEDA/).length, c(/^HANYA DI MANUAL/).length, -c(/^HANYA DI MANUAL/).reduce(function (t, r) { return t + r[8]; }, 0), c(/^HANYA DI SISTEM/).length, c(/^HANYA DI SISTEM/).reduce(function (t, r) { return t + r[8]; }, 0)];
    var kx = -c(/^DIKECUALIKAN/).reduce(function (t, r) { return t + r[8]; }, 0); v.push(kx, sy - ma + kx);
    v.forEach(function (x, i) { T[i] += x; }); sum.push([BL[m - 1]].concat(v));
  }
  sum.push(['TOTAL'].concat(T));
  // --- RA-RI: tiap invoice RA manual vs uang masuk invoice itu di bulan yang sama
  var byNo = {}; ctx.invs.forEach(function (i) { byNo[E.normInv(i.nomor)] = i; });
  var payInv = {}; ctx.pays.forEach(function (p) { if (p._inv && p.tgl && p.nominal > 0 && !p._nk) (payInv[E.normInv(p._inv.nomor)] = payInv[E.normInv(p._inv.nomor)] || []).push(p); });
  var rari = [['BULAN', 'NO INVOICE', 'PELANGGAN', 'NILAI RA', 'RI MANUAL', 'RI SISTEM (BULAN INI)', 'TGL CAIR MANUAL', 'TGL BAYAR SISTEM', 'SELISIH (SISTEM − MANUAL)', 'STATUS', 'KETERANGAN']];
  RA.filter(function (r) { return r[0] <= mUp; }).forEach(function (r) {
    var m = r[0], no = r[1], k = no ? E.normInv(no) : '', i = k ? byNo[k] : null, mm = y + '-' + (m < 10 ? '0' : '') + m;
    var P = (k && payInv[k]) || [], inM = P.filter(function (p) { return ym(p.tgl) === mm; }), ri = Math.round(inM.reduce(function (t, p) { return t + p.nominal; }, 0));
    var lain = P.filter(function (p) { return ym(p.tgl) !== mm && p.tgl >= y0; }).map(function (p) { return p.tgl; });
    var st, ket = '';
    if (!no) { st = 'TIDAK ADA NOMOR INVOICE'; ket = 'RA tanpa nomor invoice di file manual — tidak bisa dicocokkan.'; }
    else if (!i) { st = 'TIDAK ADA DI SISTEM'; ket = 'Nomor invoice tidak ditemukan di Monitoring Invoice.'; }
    else if (!r[4] && !ri) { st = 'BELUM CAIR (keduanya)'; }
    else if (eq(r[4], ri)) { st = 'SAMA'; if (r[5] && inM.length && inM.map(function (p) { return p.tgl; }).indexOf(r[5]) < 0) ket = 'Nominal sama, tanggal beda.'; }
    else if (r[4] && !ri) { st = 'HANYA CAIR DI MANUAL'; ket = lain.length ? 'Di sistem invoice ini dibayar tanggal ' + lain.join(', ') + ' (bulan lain).' : 'Belum ada penerimaan invoice ini di Kartu Piutang.'; }
    else if (!r[4] && ri) { st = 'HANYA CAIR DI SISTEM'; ket = 'Di file manual RI kosong — isi nominal & tanggal cair.'; }
    else { st = 'BEDA NILAI'; ket = 'Manual ' + rp(r[4]) + ', sistem ' + rp(ri) + '. RI manual mungkin satu transfer untuk beberapa invoice, atau ada cicilan lain.'; }
    rari.push([BL[m - 1], no, r[2], r[3], r[4] || '', ri || '', ciDate_(r[5]), inM.map(function (p) { return p.tgl.split('-').reverse().join('/'); }).filter(function (x, i, z) { return z.indexOf(x) === i; }).join(', '), (r[4] || ri) ? ri - (r[4] || 0) : '', st, ket]);
  });
  return { sum: sum, det: det, rari: rari };
}

/**
 * v227u — Perbaikan tanggal bayar PT WIJAYA KARYA REKAYASA KONSTRUKSI.
 * Hasil cek: 3 transfer (445.105.983 · 282.399.539 · 176.601.942) tercatat di Log Penerimaan tanggal 09/06/2026,
 * padahal menurut INKASO manual masuk 11/09/2026. Jalankan perbaikiTanggalWRK sekali:
 *  - hanya baris WRK bertanggal 09/06/2026 yang nominalnya cocok (± Rp 100.000, selisih adm bank) yang dipindah ke 11/09/2026;
 *  - bila satu baris berisi gabungan beberapa transfer di atas, baris itu dipindah utuh bila jumlahnya cocok;
 *  - baris yang ragu (lebih dari satu kandidat / nominal tergabung dengan transfer Juni) TIDAK diubah, hanya dilaporkan di Log eksekusi;
 *  - kolom KETERANGAN baris yang dipindah diberi catatan; aman dijalankan ulang (baris yang sudah dipindah tidak ditemukan lagi).
 */
var CI_WRK_ = { dari: '2026-06-09', ke: '2026-09-11', nominal: [445105983, 282399539, 176601942], tol: 100000 };
function perbaikiTanggalWRK() {
  var out = compute_(), ctx = out.ctx;
  var C = ctx.pays.filter(function (p) { return p.tgl === CI_WRK_.dari && p.nominal > 0 && !p._nk && p._inv && /WIJAYA\s*KARYA\s*REKAYASA/i.test(p._inv.pelanggan); });
  var plan = ciWrkPlan_(C, CI_WRK_.nominal, CI_WRK_.tol), L = [];
  L.push('Baris WRK tanggal ' + CI_WRK_.dari + ' di Log Penerimaan: ' + C.length);
  C.forEach(function (p) { L.push('  ' + p.idp + ' · baris ' + p._row + ' · ' + p._inv.nomor + ' · ' + Math.round(p.nominal) + (plan.move.indexOf(p) >= 0 ? '  → DIPINDAH ke ' + CI_WRK_.ke : '')); });
  if (plan.sisa.length) L.push('TIDAK DITEMUKAN baris terpisah untuk: ' + plan.sisa.join(', ') + ' — kirim screenshot Log eksekusi ini, nanti dibantu.');
  if (plan.move.length) {
    var lock = arLock_(); lock.waitLock(28000);
    try {
      var sh = sheet_('Log Penerimaan'), map = colMap_(sh, ENGINE.LOG), R = logRows_(sh, map), p2 = CI_WRK_.ke.split('-');
      plan.move.forEach(function (p) {
        var r = R.filter(function (x) { return String(x.idp).trim() === p.idp; })[0];
        if (!r) { L.push('  ' + p.idp + ' tidak ditemukan di sheet — dilewati'); return; }
        var t = r.tgl instanceof Date ? Utilities.formatDate(r.tgl, ssTz_(), 'yyyy-MM-dd') : String(r.tgl).slice(0, 10);
        if (t !== CI_WRK_.dari) { L.push('  ' + p.idp + ' tanggalnya sudah ' + t + ' — dilewati'); return; }
        sh.getRange(r._row, map.tgl).setValue(dateAt_(+p2[0], +p2[1], +p2[2]));
        if (map.ket) sh.getRange(r._row, map.ket).setValue((String(r.ket || '').trim() ? String(r.ket).trim() + ' · ' : '') + 'Tgl bayar dikoreksi dari 09/06/2026 sesuai rekening/INKASO (' + Utilities.formatDate(new Date(), ssTz_(), 'dd/MM/yyyy') + ')');
        L.push('  ✓ ' + p.idp + ' (baris ' + r._row + ') → ' + CI_WRK_.ke);
      });
      try { arMarkDirty_(); } catch (e) { }
    } finally { lock.releaseLock(); }
    L.push('Selesai. Buka aplikasi → Muat ulang / Perbarui laporan agar laporan Juni & September ikut berubah.');
  } else if (!plan.sisa.length) L.push('Tidak ada yang perlu dipindah.');
  Logger.log(L.join('\n'));
  return L.join('\n');
}
/** pilih baris yang dipindah: (1) satu baris = satu nominal; (2) sisanya: gabungan baris yang jumlahnya = jumlah nominal sisa. Hanya bila kandidatnya tunggal. */
function ciWrkPlan_(C, targets, tol) {
  var move = [], sisa = [];
  targets.forEach(function (t) {
    var m = C.filter(function (p) { return move.indexOf(p) < 0 && Math.abs(p.nominal - t) <= tol; });
    if (m.length === 1) move.push(m[0]); else sisa.push(t);
  });
  if (sisa.length) {
    var rest = C.filter(function (p) { return move.indexOf(p) < 0; }), goal = sisa.reduce(function (a, b) { return a + b; }, 0), hit = [];
    if (rest.length <= 16) for (var k = 1; k < (1 << rest.length); k++) {
      var s = 0, pick = []; for (var j = 0; j < rest.length; j++) if (k & (1 << j)) { s += rest[j].nominal; pick.push(rest[j]); }
      if (Math.abs(s - goal) <= tol) hit.push(pick);
    }
    if (hit.length === 1) { move = move.concat(hit[0]); sisa = []; }
  }
  return { move: move, sisa: sisa };
}

/**
 * v227v — Pecah baris WRK 09/06/2026 yang tergabung dengan transfer 11/09/2026 (hasil perbaikiTanggalWRK: tidak ada baris terpisah).
 * Jalankan pecahBarisWRK sekali. Untuk tiap baris di bawah: nominal baris Juni dikurangi menjadi nilai INKASO manual Juni,
 * selisihnya dibuat baris BARU tanggal 11/09/2026 (invoice, rekening, jenis sama; ID penerimaan baru dibuat otomatis).
 * Hanya berjalan bila ID, tanggal, invoice dan nominal baris masih persis seperti di bawah — aman dijalankan ulang.
 */
var CI_PECAH_ = [
  { idp: 'PNR-00239', inv: '0063/2026', awal: 4042615523, juni: 3597509540 },
  { idp: 'PNR-00240', inv: '0065/2026', awal: 2564796020, juni: 2282456481 },
  { idp: 'PNR-00241', inv: '0075/2026', awal: 1603963508, juni: 1427361566 }
];
function pecahBarisWRK() {
  var L = [], lock = arLock_(); lock.waitLock(28000);
  try {
    var sh = sheet_('Log Penerimaan'), map = colMap_(sh, ENGINE.LOG), R = logRows_(sh, map), tz = ssTz_();
    var ymd = function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '').slice(0, 10); };
    var p2 = CI_WRK_.ke.split('-'), tglKe = dateAt_(+p2[0], +p2[1], +p2[2]), hari = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy');
    // REF transfer September: pakai REF baris WRK 11/09 yang sudah ada bila semuanya sama
    var sep = R.filter(function (x) { return ymd(x.tgl) === CI_WRK_.ke && /WIJAYA\s*KARYA\s*REKAYASA/i.test(String(x.pelanggan || '')); });
    var refs = sep.map(function (x) { return String(x.ref || '').trim(); }).filter(function (x, i, z) { return x && z.indexOf(x) === i; });
    var refSep = refs.length === 1 && !sep.some(function (x) { return Number(x.transfer) > 0; }) ? refs[0] : '';
    var baru = [];
    CI_PECAH_.forEach(function (c) {
      var r = R.filter(function (x) { return String(x.idp).trim() === c.idp; })[0], sisa = c.awal - c.juni;
      if (!r) { L.push('✗ ' + c.idp + ' tidak ditemukan — dilewati'); return; }
      var nom = Math.round(Number(r.nominal) || 0);
      if (nom === c.juni) { L.push('• ' + c.idp + ' sudah ' + c.juni + ' (sudah dipecah sebelumnya) — dilewati'); return; }
      if (ymd(r.tgl) !== CI_WRK_.dari || nom !== c.awal || String(r.inv).indexOf(c.inv) < 0) { L.push('✗ ' + c.idp + ' isinya berubah (tgl ' + ymd(r.tgl) + ', ' + nom + ', ' + r.inv + ') — dilewati, tidak diubah'); return; }
      if (Number(r.transfer) > 0) L.push('  ! ' + c.idp + ' punya NOMINAL TRANSFER ' + r.transfer + ' — periksa setelah dipecah');
      sh.getRange(r._row, map.nominal).setValue(c.juni);
      if (map.ket) sh.getRange(r._row, map.ket).setValue((String(r.ket || '').trim() ? String(r.ket).trim() + ' · ' : '') + 'Dipecah ' + hari + ': ' + sisa + ' dipindah ke 11/09/2026 sesuai INKASO');
      var n = {}; ENGINE.LOG.cols.forEach(function (k) { n[k[0]] = r[k[0]]; });
      n.idp = ''; n.tgl = tglKe; n.nominal = sisa; n.transfer = ''; n.sap_doc = ''; n.bupot = ''; n.pph_bupot = '';
      n.ref = refSep || String(r.ref || '');
      n.ket = 'Pecahan dari ' + c.idp + ' (semula tercatat 09/06/2026) — dipecah ' + hari;
      if (String(r.lunas || '').trim() && map.lunas) { sh.getRange(r._row, map.lunas).setValue(''); L.push('  tanda PELUNASAN TERAKHIR ' + c.idp + ' dipindah ke baris 11/09'); } else n.lunas = '';
      baru.push(n);
      L.push('✓ ' + c.idp + ' (' + r.inv + '): Juni ' + nom + ' → ' + c.juni + ', baris baru 11/09/2026 ' + sisa);
    });
    if (baru.length) { appendLog_(sh, map, baru); try { arMarkDirty_(); } catch (e) { } L.push('REF baris baru: ' + (refSep || 'sama dengan baris Juni') + '. Buka aplikasi → Muat ulang agar laporan Juni & September ikut berubah.'); }
  } finally { lock.releaseLock(); }
  Logger.log(L.join('\n'));
  return L.join('\n');
}

/**
 * v227w — Catat penerimaan readymix NPP JF (limpahan divisi yang bubar 2023, tidak ada invoicenya di sistem) di sheet Parameter
 * sebagai INKASO_LUAR, supaya ikut realisasi INKASO (sheet INKASO & ekspor file manual). Tidak menyentuh piutang / Kartu Piutang / jurnal.
 * Jalankan isiInkasoLuarJF sekali; baris yang sudah ada tidak ditulis ulang. Transfer JF berikutnya: tambah baris di Parameter dengan format yang sama.
 */
var CI_LUAR_ = [
  ['INKASO_LUAR 2026-06-30 234C 1520 JF', 2098559885, 'PT WIJAYA KARYA (Persero) Tbk · readymix limpahan divisi 2023 (tidak ada di sistem)'],
  ['INKASO_LUAR 2026-06-30 234C 1519 JF', 92034153, 'PT WIJAYA KARYA (Persero) Tbk · readymix limpahan divisi 2023 (tidak ada di sistem)'],
  ['INKASO_LUAR 2026-09-30 REIMBURSEMENT', 95972802, 'WIKA - WITON, KSO · reimbursement premi jaminan uang muka Cisumdawu, KU.02.02/WB.4C.0155/2026 (bukan tagihan jasa manajemen)']
];
function isiInkasoLuarJF() {
  var par = sheet_('Parameter'), L = [];
  if (!par) throw new Error('Sheet Parameter tidak ditemukan.');
  var v = par.getRange('A4:C120').getValues(), ada = {}, last = 3;
  v.forEach(function (r, i) { var k = String(r[0] || '').trim(); if (k) { last = 4 + i; ada[k.toUpperCase().replace(/\s+/g, ' ')] = true; } });
  CI_LUAR_.forEach(function (x) {
    if (ada[x[0].toUpperCase()]) { L.push('• sudah ada: ' + x[0]); return; }
    if (last + 1 > 120) { L.push('✗ tabel Parameter A4:C120 penuh — ' + x[0] + ' tidak ditulis'); return; }
    last++;
    par.getRange(last, 1).setNumberFormat('@').setValue(x[0]);
    par.getRange(last, 2).setNumberFormat('#,##0').setValue(x[1]);
    par.getRange(last, 3).setNumberFormat('@').setValue(x[2]);
    L.push('✓ baris ' + last + ': ' + x[0] + ' = ' + x[1]);
  });
  try { arMarkDirty_(); } catch (e) { }
  L.push('Selesai. Buka aplikasi → Muat ulang / Perbarui laporan.');
  Logger.log(L.join('\n'));
  return L.join('\n');
}

/** v227w — Lihat isi penerimaan PNR-00242 (10/06/2026, 791.511.529, invoice 0006/2026) di Log Penerimaan & Monitoring Invoice. Hanya membaca. */
function cekPNR00242() {
  var out = compute_(), ctx = out.ctx, L = [], p = ctx.pays.filter(function (x) { return x.idp === 'PNR-00242'; })[0];
  var all = (out.raw && out.raw.log) || null;
  if (!p) L.push('PNR-00242 tidak ada di data penerimaan yang dihitung (mungkin baris dilewati / arsip).');
  else {
    var i = p._inv || {};
    L.push('Log Penerimaan baris ' + p._row + ': tgl ' + p.tgl + ' · nominal ' + p.nominal + ' · invoice "' + p.inv + '" · ref "' + (p.ref || '') + '" · ket "' + (p.ket || '') + '" · rekening "' + (p.rekening || '') + '"');
    L.push('Invoice di Monitoring Invoice: nomor "' + (i.nomor || '-') + '" · pelanggan "' + (i.pelanggan || '') + '" · NPP "' + (i.npp || '') + '" · tgl ' + (i.tgl || '') + ' · status ' + (i._res ? i._res.status : '-') + (i._batal ? ' · BATAL' : '') + ' · baris ' + (i._row || '-'));
  }
  Logger.log(L.join('\n'));
  return L.join('\n');
}

/**
 * v227x/v227y — Penerimaan termin atas invoice SEBELUM sistem dibangun (proyek sudah selesai, invoicenya tidak ada di Monitoring Invoice):
 * baris Log Penerimaan-nya ada tetapi tidak ikut INKASO aplikasi. Fungsi ini menyalin tanggal & nominalnya ke sheet Parameter sebagai
 * INKASO_LUAR (per tanggal transfer per invoice) supaya ikut realisasi INKASO. Log Penerimaan, piutang, Kartu Piutang tidak diubah.
 * Jalankan isiInkasoLuarLama sekali; baris yang sudah ada di Parameter dilewati. Penerimaan tanpa invoice lain hanya DILAPORKAN di Log.
 * PERHATIAN: bila kelak invoicenya didaftarkan di Monitoring Invoice, hapus baris INKASO_LUAR-nya agar tidak terhitung dua kali.
 */
var CI_LAMA_ = {
  'KU.02.02/WB-4C.0122/2025': ['PT BARRY CALLEBAUT INDONESIA', '254C 0569 JT'],
  'KU.02.02/WB-4C.0176/2025': ['PT BARRY CALLEBAUT INDONESIA', '254C 0569 JT'],
  'KU.02.02/WB-4C.0059/2026': ['PT MULIA BOGA RAYA', '254C 1975 JT'],
  'KU.02.02/WB-4C.0068/2026': ['PT ANDALAN INDAH PERTIWI', '244C 0660 JT'],
  'KU.02.02/WB-4C.0107/2026': ['PT BARRY CALLEBAUT INDONESIA', '254C 0569 JT', 'di RA manual tercatat invoice KU.02.02/WB.4C.0176/2025']
};
function isiInkasoLuarLama() {
  var ctx = compute_().ctx, E = ENGINE, L = [], G = {}, ord = [], lain = [];
  ctx.pays.forEach(function (p) {
    if (p._inv || !p.tgl || String(p.tgl).slice(0, 4) !== String(CI_TAHUN_) || !(p.nominal > 0) || p._nk) return;
    var no = E.normInv(p.inv), d = CI_LAMA_[no];
    if (!d) { lain.push('  ' + p.idp + ' · baris ' + p._row + ' · ' + p.tgl + ' · ' + no + ' · ' + Math.round(p.nominal) + (p._migr ? ' · MIGRASI' : '')); return; }
    var k = p.tgl + '|' + no;
    if (!G[k]) { G[k] = { tgl: p.tgl, no: no, pel: d[0], npp: d[1], cat: d[2] || '', j: 0, idp: [] }; ord.push(k); }
    G[k].j += p.nominal; G[k].idp.push(p.idp);
  });
  var rows = ord.map(function (k) {
    var g = G[k];
    return ['INKASO_LUAR ' + g.tgl + ' ' + g.npp, Math.round(g.j), g.pel + ' · invoice ' + g.no + ' sebelum sistem (proyek selesai), dari Log Penerimaan ' + g.idp.join(', ') + (g.cat ? ' (' + g.cat + ')' : '')];
  });
  if (!rows.length) L.push('Tidak ada penerimaan ' + CI_TAHUN_ + ' untuk invoice lama (CI_LAMA_) tanpa data di Monitoring Invoice. (Mungkin invoicenya sudah didaftarkan.)');
  else {
    var par = sheet_('Parameter');
    if (!par) throw new Error('Sheet Parameter tidak ditemukan.');
    var v = par.getRange('A4:C120').getValues(), ada = {}, last = 3;
    v.forEach(function (r, i) { var k = String(r[0] || '').trim(); if (k) { last = 4 + i; ada[k.toUpperCase().replace(/\s+/g, ' ')] = Math.round(Number(r[1]) || 0); } });
    rows.forEach(function (x) {
      var key = x[0].toUpperCase();
      if (key in ada) { L.push('• sudah ada: ' + x[0] + (ada[key] !== x[1] ? ' (nilai di Parameter ' + ada[key] + ', Log ' + x[1] + ' — cek manual)' : '')); return; }
      if (last + 1 > 120) { L.push('✗ tabel Parameter A4:C120 penuh — ' + x[0] + ' tidak ditulis'); return; }
      last++; ada[key] = x[1];
      par.getRange(last, 1).setNumberFormat('@').setValue(x[0]);
      par.getRange(last, 2).setNumberFormat('#,##0').setValue(x[1]);
      par.getRange(last, 3).setNumberFormat('@').setValue(x[2]);
      L.push('✓ baris ' + last + ': ' + x[0] + ' = ' + x[1] + ' · ' + x[2]);
    });
    try { arMarkDirty_(); } catch (e) { }
  }
  if (lain.length) L.push('Penerimaan ' + CI_TAHUN_ + ' lain yang invoicenya tidak ada di Monitoring Invoice (TIDAK ditulis, tidak ikut INKASO):\n' + lain.join('\n'));
  L.push('Selesai. Buka aplikasi → Muat ulang / Perbarui laporan.');
  Logger.log(L.join('\n'));
  return L.join('\n');
}

/**
 * v227z — Cek setelah baris PNR-00242 dihapus dari Log Penerimaan. HANYA MEMBACA.
 * Membandingkan sidik (fingerprint) setiap persetujuan terakhir (Invoice, Penerimaan, Kartu Piutang, Tutup Manual) dengan data sekarang:
 * bila ada Kartu Piutang / penerimaan / invoice yang berubah sejak disetujui, akan terdaftar di Log. Juga cek ID penerimaan ganda / kosong.
 */
function cekSetelahHapusPNR() {
  var ctx = compute_().ctx, E = ENGINE, L = [], last = {};
  var p242 = ctx.pays.filter(function (p) { return p.idp === 'PNR-00242' || E.normInv(p.inv) === 'KU.02.02/WB-4C.0006/2026'; });
  L.push(p242.length ? '✗ PNR-00242 / invoice 0006/2026 MASIH ADA di Log Penerimaan (baris ' + p242.map(function (p) { return p._row; }).join(', ') + ')' : '✓ PNR-00242 sudah tidak ada di Log Penerimaan');
  var ids = {}, dup = [], kosong = [];
  ctx.pays.forEach(function (p) { var k = String(p.idp || '').trim(); if (!k) kosong.push(p._row); else if (ids[k]) dup.push(k + ' (baris ' + ids[k] + ' & ' + p._row + ')'); else ids[k] = p._row; });
  L.push(dup.length ? '✗ ID penerimaan ganda: ' + dup.join('; ') : '✓ Tidak ada ID penerimaan ganda');
  L.push(kosong.length ? '• Baris tanpa ID PENERIMAAN: ' + kosong.join(', ') : '✓ Semua baris penerimaan punya ID');
  var A = E.approvalsPlain(ctx), nama = {}, n = {}, ubah = [];
  A.forEach(function (r) { if (String(r.status).toUpperCase() !== 'DIBATALKAN') last[r.jenis + '|' + r.ref] = r; });
  Object.keys(last).forEach(function (k) {
    var r = last[k]; if (!/DISETUJUI|MENUNGGU/.test(String(r.status).toUpperCase())) return;
    var j = String(r.jenis).toUpperCase(); n[j] = (n[j] || 0) + 1;
    if (!r.berubah) return;
    var now = '', rinci = '';
    try {
      if (/PENERIMAAN/.test(j) && !/PEMBALIKAN/.test(j)) { var pk = E.payPackage(ctx, r.ref); if (pk) { now = pk.nilai; rinci = pk.rows.map(function (x) { return x.idp + ' ' + x.tgl + ' ' + x.nomor.replace(/^KU\.02\.02\/WB-4C\./, '') + ' ' + Math.round(x.nominal) + (x.pph ? ' pph ' + Math.round(x.pph) : '') + (x.adm ? ' adm ' + Math.round(x.adm) : ''); }).join(' | '); } else {
          var rk = String(r.ref).replace(/^REF\s+/, '').replace(/\s+/g, '').toUpperCase();
          var cari = ctx.pays.filter(function (p) { return p.idp === r.ref || String(p.ref || '').replace(/\s+/g, '').toUpperCase() === rk; });
          now = '(paket ini sudah tidak ada dengan kunci yang sama)';
          rinci = cari.length ? 'baris terkait sekarang: ' + cari.map(function (p) { return p.idp + ' baris ' + p._row + ' ' + p.tgl + ' ref "' + (p.ref || '') + '" ' + (p._inv ? p._inv.nomor.replace(/^KU\.02\.02\/WB-4C\./, '') : 'INVOICE TIDAK ADA: ' + p.inv) + ' ' + Math.round(p.nominal) + (p._nk ? ' (pindah buku/kompensasi)' : ''); }).join(' | ') : 'tidak ada baris penerimaan dengan ID/REF itu (mungkin dihapus atau dibalik)';
        } }
      else if (/KARTU PIUTANG/.test(j)) { var xp = String(r.ref).split('|'), kp = E.kartuPlain(ctx, xp[0], xp[1]); if (kp) { now = kp.T.saldo; rinci = kp.groups.map(function (g) { return g.nomor.replace(/^KU\.02\.02\/WB-4C\./, '') + ' ' + Math.round(g.saldo); }).join(' | '); } }
    } catch (e) { rinci = 'gagal dibaca: ' + e.message; }
    ubah.push('  ' + (nama[j] || j) + ' · ' + r.ref + ' · ' + r.status + ' ' + String(r.putus_waktu || r.waktu || '').slice(0, 10) + (r.label ? ' · ' + r.label : '') +
      '\n      nilai saat disetujui ' + Math.round(Number(r.nilai) || 0) + ' → sekarang ' + (typeof now === 'number' ? Math.round(now) + (Math.round(now) === Math.round(Number(r.nilai) || 0) ? ' (SAMA)' : ' (BEDA ' + (Math.round(now) - Math.round(Number(r.nilai) || 0)) + ')') : now) +
      (rinci ? '\n      sekarang: ' + rinci : ''));
  });
  L.push('Persetujuan aktif yang dicek: ' + Object.keys(n).map(function (j) { return (nama[j] || j) + ' ' + n[j]; }).join(' · '));
  L.push(ubah.length ? '✗ ' + ubah.length + ' persetujuan datanya BERUBAH sejak diajukan/disetujui:\n' + ubah.join('\n') : '✓ Tidak ada Kartu Piutang / Penerimaan / Invoice yang berubah sejak disetujui');
  Logger.log(L.join('\n'));
  return L.join('\n');
}

/** v227z — Kenapa Kartu Piutang 264C 1856 JT per 11/12/2026 kosong? HANYA MEMBACA. Daftar invoice NPP itu + syarat masuk kartu. */
function cekKartuMLI() {
  var ctx = compute_().ctx, E = ENGINE, L = [], npp = '264C 1856 JT', asOf = '2026-12-11', pro = ctx.M.pro[npp];
  L.push('Master Proyek ' + npp + ': ' + (pro ? 'ada · pelanggan "' + pro.pelanggan + '" · ' + pro.singkat : 'TIDAK ADA (cek penulisan NPP)'));
  ctx.invs.filter(function (i) { return String(i.npp || '').replace(/\s+/g, '').indexOf('1856') >= 0 || /\b1856\b/.test(String(i.npp || '')); }).forEach(function (i) {
    var why = [];
    if (i.npp !== npp) why.push('NPP tertulis "' + i.npp + '"');
    if (i._batal) why.push('BATAL');
    if (i.tgl && i.tgl > asOf) why.push('tanggal invoice ' + i.tgl + ' > ' + asOf);
    if (pro && pro.pelanggan && i.pelanggan !== pro.pelanggan) why.push('pelanggan invoice "' + i.pelanggan + '" ≠ Master Proyek "' + pro.pelanggan + '"');
    L.push('• ' + i.nomor + ' · baris ' + i._row + ' · tgl ' + i.tgl + ' · NPP "' + i.npp + '" · ' + i.pelanggan + ' · tagihan ' + Math.round(i._a.netto + i._a.ppn) + ' · FP ' + (i.no_fp || '-') +
      '\n    ' + (why.length ? 'TIDAK masuk kartu per ' + asOf + ': ' + why.join('; ') : 'masuk kartu per ' + asOf));
  });
  [asOf, ctx.today].forEach(function (d) { var k = E.kartuPlain(ctx, npp, d); L.push('Kartu per ' + d + ': ' + (k ? k.groups.length + ' invoice · saldo ' + Math.round(k.T.saldo) : 'tidak bisa dibuat')); });
  Logger.log(L.join('\n'));
  return L.join('\n');
}
