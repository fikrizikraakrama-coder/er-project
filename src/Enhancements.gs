/**
 * AR CSU v2.8.0 — pembaruan kompatibel v2.7.1.
 * Sistem dirancang & dikembangkan oleh Fikri Zikra Akrama.
 * Tidak mengubah saldo pelanggan berdasarkan nama / menghapus transaksi lama.
 */
var AR28_LOCK_DEPTH_ = 0, AR28_NATIVE_LOCK_ = null, AR28_SS_ = null;
// Akun pengguna tidak ditulis di kode: PEMBUAT / PENYETUJU / delegasi diatur di Parameter ▸ Pengguna & Peran.
function arMakerEmails_(p) { return (p || arParameters_()).users.filter(function(u){return u.email&&/^(PEMBUAT|KOORDINATOR)/.test(u.peran);}).map(function(u){return u.email;}); }
function arSpreadsheet_() {
  if (AR28_SS_) return AR28_SS_;
  var id = PropertiesService.getScriptProperties().getProperty('AR_SOURCE_ID');
  if (id) return AR28_SS_ = SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActive();
  if (!ss || !ss.getSheetByName('Monitoring Invoice')) throw new Error('Jalankan "Pasang pembaruan v2.8" dari spreadsheet utama terlebih dahulu.');
  return AR28_SS_ = ss;
}
var AR28_LOCK_T0_ = 0, AR28_LOCK_WHO_ = '';
/** v2.15 nama fungsi pemegang kunci (untuk Catatan diagnosa) — fungsi api / jadwal pertama di tumpukan panggilan */
function arLockWho_(d) { try { var L = String(new Error().stack || '').split('\n'), out = ''; L.forEach(function (x) { var m = /at (\w+)/.exec(x); if (m && !/^(arLock|arLockWho|waitLock|tryLock|Object|new|__)/.test(m[1])) out = m[1]; }); return (out || d).slice(0, 24); } catch (e) { return d; } }
// Script lock works for both web app and triggers. Depth handles internal sync -> rebuild.
function arLock_() {
  var held = false;
  return {
    // v2.8.7: tunggu sampai 90 detik — pembaruan laporan (pengguna lain / jadwal 5 menit) bisa memegang kunci lebih dari 28 detik
    waitLock: function(ms) { if (held) return; if (!AR28_LOCK_DEPTH_) { AR28_NATIVE_LOCK_ = LockService.getScriptLock(); var tw = Date.now(); try { AR28_NATIVE_LOCK_.waitLock(Math.max(ms || 0, 90000)); if (Date.now() - tw > 1500) arPerfLog_('⏳ antre kunci', Date.now() - tw, arLockWho_('')); AR28_LOCK_T0_ = Date.now(); AR28_LOCK_WHO_ = arLockWho_(''); } catch (e) { arPerfLog_('⛔ kunci penuh', Date.now() - tw, '');  AR28_NATIVE_LOCK_ = null; throw new Error('Sistem sedang memperbarui laporan. Langkah ini belum tersimpan — coba lagi dalam 1 menit.'); } } AR28_LOCK_DEPTH_++; held = true; },
    tryLock: function(ms) { if (held) return true; if (!AR28_LOCK_DEPTH_) { AR28_NATIVE_LOCK_ = LockService.getScriptLock(); if (!AR28_NATIVE_LOCK_.tryLock(ms)) return false; AR28_LOCK_T0_ = Date.now(); AR28_LOCK_WHO_ = arLockWho_(''); } AR28_LOCK_DEPTH_++; held = true; return true; },
    releaseLock: function(noBust) { if (!held) return; held = false; AR28_LOCK_DEPTH_--; if (!AR28_LOCK_DEPTH_ && AR28_NATIVE_LOCK_) { try { SpreadsheetApp.flush(); } finally { AR28_NATIVE_LOCK_.releaseLock(); AR28_NATIVE_LOCK_ = null; if (!noBust) arBootBust_(); try { var dur = Date.now() - AR28_LOCK_T0_; if (AR28_LOCK_T0_ && dur > 20000) arPerfLog_("🔒 kunci dipegang", dur, AR28_LOCK_WHO_); } catch (e) { } AR28_LOCK_T0_ = 0; } } }
  };
}
// Keep legacy document properties readable; new prefixed properties also work in web apps.
function arProps_() {
  var s = PropertiesService.getScriptProperties(), d = null;
  try { d = PropertiesService.getDocumentProperties(); } catch (e) {}
  return {
    getProperty: function(k) { var v = s.getProperty('AR28_' + k); return v !== null ? v : d ? d.getProperty(k) : null; },
    // hanya ditulis ke Script Properties; Document Properties lama tetap terbaca sampai dibersihkan arPropsCleanup_
    setProperty: function(k,v) { s.setProperty('AR28_' + k, String(v)); return this; },
    deleteProperty: function(k) { s.deleteProperty('AR28_' + k); if (d) d.deleteProperty(k); return this; }
  };
}
function arParameters_() {
  // v2.9.2: isi Parameter untuk cek akses disimpan 2 menit (setiap klik tidak lagi membaca sheet); gugur saat ada penyimpanan
  var key = 'ACCPAR_' + (PropertiesService.getScriptProperties().getProperty('BOOT_VER') || '0'), c = null, raw = null;
  try { c = CacheService.getScriptCache(); raw = c.get(key); } catch (e) { }
  var v = raw ? JSON.parse(raw) : null;
  if (!v) { var p = sheet_('Parameter'); v = [rangeVals_(p,'A4:C120'), rangeVals_(p,'U4:Y40')]; try { c.put(key, JSON.stringify(v), 120); } catch (e) { } }
  return ENGINE.readParams(v[0], [], [], [], v[1], [], []);
}
/** view: true untuk API yang hanya membaca — peran MANAJEMEN (LIHAT) boleh, selain itu ditolak (tidak bisa mengubah apa pun) */
function arRequireAccess_(view) {
  var email = email_(), p = arParameters_(), u = ENGINE.userBy(p,email);
  if (email && u && /^MANAJEMEN/.test(u.peran)) { if (!view) throw new Error('Akun ini hanya untuk melihat (MANAJEMEN). Tidak bisa mengisi atau mengubah data.'); return { email:email, maker:false, approver:false, viewer:true, role:u.peran }; }
  if (!email) throw new Error('Identitas Google Anda tidak terbaca. Masuk dengan akun terdaftar; deployment harus berjalan sebagai pengguna yang mengakses aplikasi.');
  // delegasi aktif (bukan PEMBUAT — dijaga ENGINE.delegasiFor) hanya membuka mode Otorisasi Dokumen
  if (u && !/^(PEMBUAT|PENYETUJU|KOORDINATOR)/.test(u.peran) && ENGINE.delegasiFor(p,email,null,arToday_())) return { email:email, maker:false, approver:false, delegate:true, role:u.peran };
  if (!u || !/^(PEMBUAT|PENYETUJU|KOORDINATOR)/.test(u.peran)) throw new Error('Akun ini tidak punya akses ke aplikasi AR. Hubungi Pembuat (AR).');
  // v2.11: KOORDINATOR (asisten Section Head) = bisa mengisi seperti AR dan menyetujui a.n. Section Head, kecuali pengajuannya sendiri
  return { email:email, maker:/^(PEMBUAT|KOORDINATOR)/.test(u.peran), approver:/^(PENYETUJU|KOORDINATOR)/.test(u.peran), coord:/^KOORDINATOR/.test(u.peran), role:u.peran };
}
function arRequireMaker_() { var a = arRequireAccess_(); if (!a.maker) throw new Error('Tindakan ini hanya untuk Pembuat (AR). Section Head memakai menu Persetujuan.'); return a; }
function arRequireOwner_() {
  var email = email_(), ss = arSpreadsheet_(), owner = ss.getOwner();
  if (!email || !(owner && owner.getEmail().toLowerCase() === email)) throw new Error('Instalasi dan pengaturan jadwal harus dilakukan pemilik spreadsheet utama.');
}
function arValidDate_(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  var d = new Date(s + 'T00:00:00Z'); return !isNaN(d.getTime()) && d.toISOString().slice(0,10) === s;
}
function arNow_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function arToday_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function arDigest_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(function(b) { return ('0'+(b&255).toString(16)).slice(-2); }).join(''); }
function arSafeCell_(v) { return typeof v === 'string' && /^[=+@]/.test(v) ? "'" + v : v; }
function arValidateInvoice_(p) {
  if (!p || !arValidDate_(p.tgl)) throw new Error('Tanggal invoice tidak valid.');
  // v2.20 invoice boleh bertanggal maju, maks. INV_TGL_MAJU_MAKS_HARI hari (bawaan 31)
  var mx = paramKV_('INV_TGL_MAJU_MAKS_HARI'), maks = ENGINE.invMajuMaks({ INV_TGL_MAJU_MAKS_HARI: mx ? mx.val : '' });
  if (p.tgl > ENGINE.addDays(arToday_(), maks)) throw new Error('Tanggal invoice terlalu jauh ke depan (maks. ' + maks + ' hari dari hari ini).');
  ['dpp','ppn','bruto','umk','retensi'].forEach(function(k) { if (p[k] !== undefined && (!isFinite(Number(p[k])) || Number(p[k]) < 0)) throw new Error('Tidak valid: ' + k + ' value.'); });
  if (!(Number(p.dpp) > 0) || !String(p.uraian || '').trim()) throw new Error('DPP dan uraian tagihan wajib diisi.');
}
function arValidatePayments_(rows, input) {
  checkPayRows_(rows);
  if (rows.length > 100) throw new Error('Maksimal 100 alokasi per simpan.');
  var computed = ENGINE.compute(Object.assign({},input,{light:true}));
  var today = input.today, by = {}, p = computed.params, groups = {}, ctx = computed.ctx;
  ctx.invs.forEach(function(i) { by[ENGINE.normInv(i.nomor)] = i; });
  rows.forEach(function(r,i) {
    var n = Number(r.nominal), inv = by[ENGINE.normInv(r.inv)], jt = String(r.jenis_trx || '').toUpperCase(), pb = jt === 'PINDAH BUKU', kom = jt === 'KOMPENSASI', px = Number(r.pph_bupot) || 0;
    if (!isFinite(n) || !Number.isSafeInteger(n) || Math.abs(n) > 1e15) throw new Error('Baris '+(i+1)+': amount must be a valid whole rupiah value.');
    if (!arValidDate_(r.tgl) || r.tgl > today) throw new Error('Baris '+(i+1)+': invalid or future date.');
    if (!inv || inv._batal) throw new Error('Baris '+(i+1)+': invoice not found or cancelled.');
    if (inv.tgl && r.tgl < inv.tgl) throw new Error('Tanggal bayar sebelum tanggal invoice.');
    if (inv._closedManual) throw new Error('Invoice sudah ditutup manual. Selesaikan tutup manual sebelum mencatat penerimaan baru.');
    if (r.jenis_trx && !pb && !kom && jt !== 'TRANSFER') throw new Error('Jenis transaksi tidak dikenal.');
    if (kom && !(n > 0)) throw new Error('Baris '+(i+1)+': compensation amount must be positive.');
    if (kom && String(r.ref || '').trim().length < 3) throw new Error('Baris '+(i+1)+': isi nomor BA / memo kompensasi sebagai referensi.');
    if (kom && String(r.rekening || '').trim()) throw new Error('Baris '+(i+1)+': a compensation has no receiving bank account.');
    if (r.pph_bupot !== undefined && r.pph_bupot !== '' && (!isFinite(px) || px < 0 || !Number.isSafeInteger(px))) throw new Error('Baris '+(i+1)+': WHT per withholding slip must be a whole rupiah amount ≥ 0.');
    if (px > 0 && pb) throw new Error('PPh per bukti potong tidak bisa diisi di baris pindah buku.');
    if (px > 0 && inv._a && px > inv._a.netto) throw new Error('Baris '+(i+1)+': PPh per bukti potong melebihi netto invoice.');
    if (r.alokasi && ENGINE.OPT.alokasi.indexOf(String(r.alokasi).toUpperCase()) < 0) throw new Error('Alokasi harus OTOMATIS, NETTO atau PPN.');
    if (!pb && !kom && !ENGINE.rekOf(p,r.rekening)) throw new Error('Rekening bank tidak ditemukan di Parameter.');
    if (r.transfer !== undefined && r.transfer !== '' && (!isFinite(Number(r.transfer)) || Number(r.transfer) < 0)) throw new Error('Nilai transfer tidak valid.');
    if (String(r.ref || '').toUpperCase() === 'MIGRASI') throw new Error('Referensi MIGRASI khusus untuk data lama.');
    if (pb && !String(r.ref || '').trim()) throw new Error('Referensi pindah buku wajib diisi.');
    var key = (pb ? 'PB|' : kom ? 'KOM|' : 'TRF|') + String(r.ref || '_TANPA_REF_').trim(), g = groups[key] || (groups[key] = {pb:pb,kom:kom,rows:[],total:0});
    g.rows.push(r); g.total += n; r.nominal = n;
  });
  Object.keys(groups).forEach(function(k) {
    var g = groups[k], a = g.rows, first = a[0];
    if (a.some(function(r) { return r.tgl !== first.tgl || (!g.pb && !g.kom && ENGINE.rekOf(p,r.rekening).label !== ENGINE.rekOf(p,first.rekening).label); })) throw new Error('Semua baris dalam satu referensi harus bertanggal dan berekening sama.');
    if (g.pb) {
      var invoices = {}; a.forEach(function(r) { invoices[r.inv]=1; });
      if (a.length < 2 || Object.keys(invoices).length < 2 || Math.abs(g.total) > 1 || !a.some(function(r){return r.nominal<0;}) || !a.some(function(r){return r.nominal>0;})) throw new Error('Setiap referensi pindah buku harus seimbang dengan invoice asal dan tujuan yang berbeda.');
    } else if (!g.kom) {
      var totals = a.map(function(r) { return Number(r.transfer) || 0; }).filter(function(v){return v>0;});
      if (a.length > 1 && (!String(first.ref || '').trim() || !totals.length)) throw new Error('Transfer untuk beberapa invoice wajib mengisi referensi bank dan total transfer.');
      if (totals.some(function(v) { return Math.abs(v-g.total)>1; })) throw new Error('Total alokasi berbeda dengan nilai transfer.');
    }
  });
}
/** baris UTANG_KOMPENSASI di Parameter ▸ Pemetaan Akun SAP (GL menunggu konfirmasi Akuntansi) */
function arEnsureAkunKompensasi_() {
  var par=sheet_('Parameter'); if(!par||norm_(par.getRange('O3').getValue())!=='KODE') return;
  var ak=par.getRange('O4:O80').getValues().map(function(r){return norm_(r[0]);}),last=3; if(ak.indexOf('UTANG_KOMPENSASI')>=0) return;
  ak.forEach(function(k,i){if(k)last=4+i;}); if(last>=80) return;
  par.getRange(last+1,15,1,5).setNumberFormat('@').setValues([['UTANG_KOMPENSASI','Utang Usaha (kompensasi dengan piutang)','','','MOHON KONFIRMASI Akuntansi — akun utang ke pelanggan yang dikompensasi (mis. klaim solar)']]);
}
function arPaymentCanonical_(rows) {
  var keys = ENGINE.LOG.cols.filter(function(c) { return colType_(c)==='manual'; }).map(function(c){return c[0];});
  return JSON.stringify(rows.map(function(r) { return keys.map(function(k) { var v=r[k]; if (['nominal','transfer','pph_bupot'].indexOf(k)>=0) return Number(v)||0; return v === undefined || v === null ? '' : String(v).trim(); }); }));
}
function arSavePayments_(rows, requestId, opt) {
  var access = arRequireMaker_(), lock = arLock_(), saved, npps = [], months = [];
  rows = JSON.parse(JSON.stringify(rows || []));
  rows.forEach(function(r) { r.inv = ENGINE.normInv(r.inv); });
  // ditandai sebelum sidik dihitung, agar pengiriman ulang dengan alasan yang sama tetap dikenali sebagai permintaan yang sama
  var koreksi = arCheckPeriod_(rows.map(function(r){return r.tgl;}), (opt||{}).periodeAlasan, 'Cash receipt');
  if (koreksi) rows.forEach(function(r) { r.ket = (koreksi + ' ' + String(r.ket || '')).trim(); });
  var hash = arDigest_(arPaymentCanonical_(rows)), token = requestId || 'legacy-' + hash;
  if (!/^[A-Za-z0-9_-]{12,100}$/.test(token)) throw new Error('ID permintaan tidak valid. Muat ulang aplikasi.');
  lock.waitLock(28000);
  try {
    var sh = sheet_('Log Penerimaan');
    // v2.8.7: kolom PPh SESUAI BUPOT & akun UTANG_KOMPENSASI dibuat otomatis saat pertama dipakai
    if (!colMap_(sh,ENGINE.LOG).pph_bupot && rows.some(function(r){return Number(r.pph_bupot)>0;})) ensureSchema_(sh,ENGINE.LOG,null,4);
    if (rows.some(function(r){return String(r.jenis_trx||'').toUpperCase()==='KOMPENSASI';})) arEnsureAkunKompensasi_();
    var input = readAll_(), map = colMap_(sh,ENGINE.LOG), cols = ENGINE.LOG.cols;
    if (!map.request_id || !map.request_hash || !map.request_user) throw new Error('Pembaruan v2.8 belum dipasang di spreadsheet.');
    var ix = function(k) { return ENGINE.colIndex(ENGINE.LOG,k); };
    var existing = input.log.filter(function(r) { return String(r[ix('request_id')] || '') === token; });
    if (existing.length) {
      if (existing.length !== rows.length || existing.some(function(r) { return r[ix('request_hash')] !== hash || r[ix('request_user')] !== access.email; })) throw new Error('ID simpan ini sudah dipakai untuk data lain / tidak lengkap. Periksa sheet Log Penerimaan; jangan dicatat ulang sebagai transaksi baru.');
      var stored = existing.map(function(r){var o={};cols.forEach(function(c,j){o[c[0]]=r[j];});return o;});
      if (arDigest_(arPaymentCanonical_(stored)) !== hash) throw new Error('Transaksi tersimpan tetapi kemudian diubah. Periksa sheet Log Penerimaan.');
      saved = {ok:true,saved:true,duplicate:true,requestId:token,invoices:[],payments:[],key:ENGINE.payKey(stored[stored.length-1])};
    } else {
      if (arProps_().getProperty('VOID_'+token)) throw new Error('Permintaan sebelumnya dibatalkan. Kirim ulang.');
      arValidatePayments_(rows,input);
      // Existing bank references identify a transfer, including all split allocations.
      var refs = {}; rows.forEach(function(r){if(r.ref) refs[String(r.ref).trim()]=true;});
      if (input.log.some(function(r) { return refs[String(r[ix('ref')] || '').trim()]; })) throw new Error('Referensi bank ini sudah tercatat. Periksa sheet Log Penerimaan sebelum mencatat ulang.');
      if (input.log.some(function(r) { return r[ix('request_hash')] === hash; })) throw new Error('Data penerimaan yang sama sudah tercatat. Periksa transaksi sebelumnya.');
      var maxId = 0;
      input.log.forEach(function(r) { var m=String(r[ix('idp')] || '').match(/^PNR-(\d+)$/); if(m) maxId=Math.max(maxId,+m[1]); });
      // Include legacy blank IDs deterministically, so new IDs do not collide after rebuild.
      input.log.forEach(function(r) { if (!r[ix('idp')] && r.some(function(v){return v!=='' && v!==null && v!==undefined;})) maxId++; });
      var target = lastDataRow_(sh,ENGINE.LOG.firstRow,[map.tgl,map.inv,map.nominal])+1, width=sh.getLastColumn();
      if(target+rows.length-1>sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(),target+rows.length-sh.getMaxRows()+10);
      var values=rows.map(function(r) {
        r.idp='PNR-'+('00000'+(++maxId)).slice(-Math.max(5,String(maxId).length)); r.request_id=token;r.request_hash=hash;r.request_user=access.email;
        var a=Array(width).fill(''); cols.forEach(function(c) { var j=map[c[0]]; if(j && (colType_(c)==='manual' || ['idp','request_id','request_hash','request_user'].indexOf(c[0])>=0)) a[j-1]=arSafeCell_(toCell_(r[c[0]],colFmt_(c))); }); return a;
      });
      if (map.ref) sh.getRange(target,map.ref,values.length,1).setNumberFormat('@'); // referensi bank tetap teks (nol di depan tidak hilang)
      sh.getRange(target,1,values.length,width).setValues(values);
      // v2.8.7: tanggal bayar dibaca ulang — bila kosong / bukan tanggal ditulis lagi per sel (kasus: tanggal tidak muncul di sheet),
      // dan dicadangkan agar pembaruan laporan bisa memulihkannya
      if (map.tgl) try { SpreadsheetApp.flush(); var tg0=sh.getRange(target,map.tgl,rows.length,1).getValues(), bad=[];
        rows.forEach(function(r,k){ if(!isDate_(tg0[k][0])) { bad.push((target+k)+':'+String(tg0[k][0])); sh.getRange(target+k,map.tgl).setNumberFormat(NUMF.date).setValue(toCell_(r.tgl,'date')); } });
        arTglBackup_(rows.map(function(r){return [r.idp,r.tgl];}));
        if (bad.length) { SpreadsheetApp.flush(); var tg1=sh.getRange(target,map.tgl,rows.length,1).getValues(); AR_TGL_NOTE_='Payment date was not written on the first attempt (row '+bad.join(', ')+'); it was rewritten — please check the TANGGAL BAYAR cell.'; arDiag_('TGL_BAYAR', bad.join(', ')+' → '+tg1.map(function(x){return isDate_(x[0])?'ok':'GAGAL:'+String(x[0]);}).join(',')); } } catch(e) { arDiag_('TGL_BAYAR', 'error '+e.message); }
      // Metadata and all allocations are in the same write; retries use those persisted rows.
      saved={ok:true,saved:true,duplicate:false,requestId:token,invoices:[],payments:[],key:ENGINE.payKey(rows[rows.length-1])};
    }
    months=rows.map(function(r){return r.tgl.slice(0,7);});
    var keys=rows.map(function(r){return r.inv;});
    var ctx=ENGINE.compute(Object.assign({},input,{light:true})).ctx;
    npps=ctx.invs.filter(function(i){return keys.indexOf(ENGINE.normInv(i.nomor))>=0;}).map(function(i){return i.npp;});
    // v2.8.7: NAMA PELANGGAN & NPP (kolom otomatis) langsung diisi — baris baru tidak tersembunyi oleh filter yang menyembunyikan sel kosong
    if (!saved.duplicate && typeof target==='number') try { var byN={}; ctx.invs.forEach(function(i){byN[ENGINE.normInv(i.nomor)]=i;});
      rows.forEach(function(r,k){var i=byN[ENGINE.normInv(r.inv)];if(!i)return;if(map.pelanggan)sh.getRange(target+k,map.pelanggan).setValue(i.pelanggan);if(map.npp)sh.getRange(target+k,map.npp).setNumberFormat('@').setValue(i.npp);}); } catch(e) {}
  } finally { lock.releaseLock(); }
  var post=arQueueAfterSave_(npps,months); saved.reportPending=post.reportPending;saved.background=post.background;saved.warnings=post.warnings;
  if (AR_TGL_NOTE_) { saved.warnings=saved.warnings.concat([AR_TGL_NOTE_]); AR_TGL_NOTE_=''; }
  if (koreksi && !saved.duplicate) { var rf=arRefreshClosedMonths_(rows.map(function(r){return r.tgl;}),koreksi); saved.warnings=saved.warnings.concat(rf.warnings); saved.snapshots=rf.ids;
    var nw=arNotify_('Koreksi periode tertutup — penerimaan '+rows[0].tgl,['Pembuat: '+access.email,'Tanda: '+koreksi,'ID permintaan: '+token,'Snapshot direvisi: '+(rf.ids.join(', ')||'-'),''].concat(rows.map(function(r){return '• '+r.tgl+' · '+r.inv+' · Rp '+ENGINE.fmtRp(r.nominal)+(r.ref?' · ref '+r.ref:'');}))); if(nw) saved.warnings.push(nw); }
  try { var b=ENGINE.bootstrap(computeLight_(),access.email); saved.invoices=b.invoices.filter(function(i){return keys.indexOf(ENGINE.normInv(i.nomor))>=0;}); saved.payments=b.payments.filter(function(p){return (rows[0].ref && p.ref===rows[0].ref) || (!rows[0].ref && p.key===saved.key);}); } catch(e) { saved.reportPending=true;saved.warnings.push('Summary not loaded yet: '+e.message); }
  return plain_(saved);
}
/** cadangan tanggal bayar per ID penerimaan (maks. 400 terakhir) — dipakai arRepairPayDates_ bila sel tanggal kosong */
var AR_TGL_NOTE_ = '';
function arTglBackup_(pairs) {
  var pr=arProps_(), m={}; try{m=JSON.parse(pr.getProperty('PAY_TGL')||'{}');}catch(e){m={};}
  pairs.forEach(function(x){ if(x[0]&&x[1]) m[x[0]]=x[1]; });
  var k=Object.keys(m).sort(); if(k.length>400) k.slice(0,k.length-400).forEach(function(x){delete m[x];});
  try{pr.setProperty('PAY_TGL',JSON.stringify(m));}catch(e){}
}
/** catatan diagnosa singkat (Script Properties DIAG_LOG, 30 terakhir) */
function arDiag_(tag,msg) { var pr=arProps_(),L=[]; try{L=JSON.parse(pr.getProperty('DIAG_LOG')||'[]');}catch(e){} L.push(arNow_()+' '+tag+' '+String(msg).slice(0,300)); try{pr.setProperty('DIAG_LOG',JSON.stringify(L.slice(-30)));}catch(e){} }
function arLihatDiagnosa() { arRequireMaker_(); var L=[]; try{L=JSON.parse(arProps_().getProperty('DIAG_LOG')||'[]');}catch(e){}
  SpreadsheetApp.getUi().alert('Catatan diagnosa', arPerfText_() + '\n\n— Catatan tanggal bayar —\n' + (L.length ? L.slice().reverse().join('\n') : 'Belum ada catatan. Bila tanggal bayar sempat tidak tertulis, kejadiannya dicatat di sini.'), SpreadsheetApp.getUi().ButtonSet.OK); }
// ---------------- v2.9.2: kinerja — catatan waktu per layar/aksi, cache hasil hitungan, cache parameter akses
/** catat satu kejadian (maks. 90 terakhir) di Script Properties PERF_LOG: [waktu, akun, fungsi, ms, sumber] */
function arPerfLog_(fn, ms, src) { try { var pr = PropertiesService.getScriptProperties(), L = []; try { L = JSON.parse(pr.getProperty('PERF_LOG') || '[]'); } catch (e) { } L.push([arNow_().slice(5, 16), (email_() || '-').split('@')[0].slice(0, 14), String(fn).slice(0, 24), Math.round(ms), src || '']); pr.setProperty('PERF_LOG', JSON.stringify(L.slice(-90))); } catch (e) { } }
function arPerfText_() {
  var L = []; try { L = JSON.parse(PropertiesService.getScriptProperties().getProperty('PERF_LOG') || '[]'); } catch (e) { }
  if (!L.length) return '— Kecepatan aplikasi —\nBelum ada catatan.';
  var G = {}; L.forEach(function (x) { var k = x[2] + (x[4] === 'cache' ? ' (cache)' : ''), g = G[k] || (G[k] = { n: 0, t: 0, mx: 0 }); g.n++; g.t += x[3]; g.mx = Math.max(g.mx, x[3]); });
  var s = function (ms) { return (ms / 1000).toFixed(1).replace('.', ',') + ' dtk'; };
  return '— Kecepatan aplikasi (' + L.length + ' kejadian terakhir) —\n' + Object.keys(G).sort(function (a, b) { return G[b].t / G[b].n - G[a].t / G[a].n; }).map(function (k) { var g = G[k]; return k + ': rata-rata ' + s(g.t / g.n) + ' · terlama ' + s(g.mx) + ' · ' + g.n + '×'; }).join('\n') +
    '\n\n— 12 terakhir —\n' + L.slice(-12).reverse().map(function (x) { return x[0] + ' ' + x[1] + ' · ' + x[2] + ' ' + s(x[3]) + (x[4] ? ' · ' + x[4] : ''); }).join('\n');
}
/** hasil layar baca-saja disimpan 5 menit per akun; gugur otomatis setiap ada penyimpanan (BOOT_VER ikut berubah) */
function arCached_(name, fn, ttl) {
  var t0 = Date.now(), key = arBootKey_(email_() + '|' + name + '|' + arToday_()), hit = arCacheGet_(key);
  if (hit) { arPerfLog_(name, Date.now() - t0, 'cache'); return JSON.parse(hit); }
  var out = fn(); try { arCachePut_(key, JSON.stringify(out), ttl || 300); } catch (e) { }
  arPerfLog_(name, Date.now() - t0, 'hitung'); return out;
}
/** TANGGAL BAYAR kosong pada baris dari aplikasi → diisi dari cadangan (dipanggil rebuildAll_) */
function arRepairPayDates_(ss) {
  var sh=ss.getSheetByName('Log Penerimaan'); if(!sh) return 0; var map=colMap_(sh,ENGINE.LOG), f0=ENGINE.LOG.firstRow, last=sh.getLastRow();
  if(!map.tgl||!map.idp||last<f0) return 0;
  var m={}; try{m=JSON.parse(arProps_().getProperty('PAY_TGL')||'{}');}catch(e){return 0;}
  var n=last-f0+1, tg=sh.getRange(f0,map.tgl,n,1).getValues(), id=sh.getRange(f0,map.idp,n,1).getValues(), fixed=0;
  for(var i=0;i<n;i++){ var k=String(id[i][0]||'').trim(); if(k && m[k] && (tg[i][0]===''||tg[i][0]===null)) { sh.getRange(f0+i,map.tgl).setNumberFormat(NUMF.date).setValue(toCell_(m[k],'date')); fixed++; } }
  if(fixed) arDiag_('TGL_BAYAR','dipulihkan saat pembaruan: '+fixed+' baris');
  return fixed;
}
function arAfterSave_(npps,months,noDerived) {
  var out={reportPending:false,warnings:[]};
  // v2.8.7: tanpa merapikan format sheet sumber (berat; dikerjakan jadwal harian 06.00 & menu) → kunci dilepas lebih cepat
  try { rebuildAll_({ format: false }); } catch(e) { out.reportPending=true;out.warnings.push('Main reports: '+e.message); }
  if (!noDerived) try {
    var a=paramKV_('FILE_AKUNTANSI_ID'),b=paramKV_('FILE_PE_ID'),c=paramKV_('FILE_PAJAK_ID');
    // sinkron lain sedang berjalan bukan kegagalan: file Akuntansi/P&E/Pajak ikut diperbarui oleh sinkron itu / jadwal berikutnya
    if ((a&&a.val)||(b&&b.val)||(c&&c.val)) { var r=syncTurunan_({npps:npps,months:months,noPull:true}),re=r.err.filter(function(x){return !/another sync is running|system busy|Sistem sedang memperbarui/.test(x);}); if(re.length) {out.reportPending=true;out.warnings=out.warnings.concat(re);} }
  } catch(e) {out.reportPending=true;out.warnings.push('Derived files: '+e.message);}
  return out;
}
function apiRefreshReports() { arRequireMaker_(); return arAfterSave_(null,null); }
// ---------------- v2.8.4: simpan cepat — laporan & file turunan diperbarui di latar belakang (apiAfterSave dipanggil aplikasi tanpa menunggu)
function arQueueAfterSave_(npps,months) {
  var pr=PropertiesService.getScriptProperties(),q={npps:[],months:[]};
  try{q=JSON.parse(pr.getProperty('AFTER_SAVE')||'{"npps":[],"months":[]}');}catch(e){}
  (npps||[]).forEach(function(n){if(n&&q.npps.indexOf(n)<0)q.npps.push(n);});(months||[]).forEach(function(m){if(m&&q.months.indexOf(m)<0)q.months.push(m);});
  try{pr.setProperty('AFTER_SAVE',JSON.stringify(q).slice(0,8000));}catch(e){}
  arMarkDirty_(); // jadwal 5 menit tetap memperbarui bila aplikasi ditutup sebelum selesai
  return {reportPending:false,background:true,warnings:[]};
}
function apiAfterSave() {
  // v2.8.6: juga dipanggil aplikasi Section Head setelah Approve/Reject; file turunan (Akuntansi, P&E, Pajak) hanya dari akun Pembuat
  //   (Section Head belum tentu punya akses ke file itu — jadwal per jam tetap memperbarui)
  var acc=arRequireAccess_(),pr=PropertiesService.getScriptProperties(),q=null,t=pr.getProperty(AR_DIRTY_KEY_);
  try{q=JSON.parse(pr.getProperty('AFTER_SAVE')||'null');}catch(e){}
  if(!q&&!t){arWarmInput_();return {reportPending:false,warnings:[],skipped:true};} // sudah diperbarui oleh panggilan lain
  pr.deleteProperty('AFTER_SAVE');
  var t0=Date.now(),out=arAfterSave_(q&&q.npps.length?q.npps:null,q&&q.months.length?q.months:null,!acc.maker); arPerfLog_('update laporan',Date.now()-t0,'latar');
  if(!out.reportPending&&t&&pr.getProperty(AR_DIRTY_KEY_)===t)pr.deleteProperty(AR_DIRTY_KEY_);
  return out;
}
// ---------------- v2.8.4: cache data aplikasi (CacheService, dipecah per 30.000 karakter)
function arBootBust_(){try{PropertiesService.getScriptProperties().setProperty('BOOT_VER',String(Date.now()));}catch(e){}}
function arBootKey_(email){var v='0';try{v=PropertiesService.getScriptProperties().getProperty('BOOT_VER')||'0';}catch(e){}return 'BOOT_'+arDigest_(String(email||'-')).slice(0,48)+'_'+v;} // v2.20: sidik SHA-256 dari teks lengkap — sebelumnya base64 dipotong 60 karakter sehingga 'lembar INV|<nomor>' semua invoice berbagi kunci cache yang sama (dokumen yang terbuka tertukar)
function arCacheGet_(key){try{var c=CacheService.getScriptCache(),n=c.get(key+'#n');if(!n)return null;var ks=[];for(var i=0;i<+n;i++)ks.push(key+'#'+i);var m=c.getAll(ks),s='';for(var j=0;j<ks.length;j++){if(m[ks[j]]==null)return null;s+=m[ks[j]];}return s;}catch(e){return null;}}
function arCachePut_(key,s,ttl){try{var c=CacheService.getScriptCache(),o={},n=Math.ceil(s.length/30000);if(!n||n>90)return;for(var i=0;i<n;i++)o[key+'#'+i]=s.substr(i*30000,30000);o[key+'#n']=String(n);c.putAll(o,ttl||300);}catch(e){}}
function arChartsCached_(){try{var j=arProps_().getProperty('DASH_CHARTS');return j?JSON.parse(j):null;}catch(e){return null;}}
function arDashboard_(ctx) {
  var open=0,overdue=0,received=0,month=ctx.today.slice(0,7),pending=0;
  ctx.invs.forEach(function(i){if(!i._batal&&!i._res.closed){open+=i._res.sisa;if(i._res.jt&&i._res.jt<ctx.today)overdue+=i._res.sisa;}});
  ctx.pays.forEach(function(p){if(p._inv&&!p._inv._batal&&!p._pb&&p.nominal>0&&p.tgl.slice(0,7)===month)received+=p.nominal;});
  ctx.appr.forEach(function(a){if(a.status==='MENUNGGU')pending++;});
  return {open:open,overdue:overdue,received:received,pending:pending};
}

// ---------------- Formatting: values/formulas are never rewritten here.
function arLeftLabel_(value) {
  var label=String(value||'').toUpperCase().replace(/\s+/g,' ').trim();
  return /^(NO\.?|NOMOR)\s+INVOICE(?:$|[\s.(·])/.test(label) || /^(REF\s*\/\s*BUKTI|BUKTI\s*\/\s*REF)$/.test(label) || /^(URAIAN|DESKRIPSI|PRODUK)(?:$|\s)/.test(label) || /^(NAMA )?PELANGGAN(?:$|\s*\()/.test(label) || /^(NAMA )?PROYEK(?:$|\s*\()/.test(label) || /^INVOICE\s+KE(?:[\s\-:]|$)/.test(label) || /^NAMA DI INVOICE(?:$|\s*\()/.test(label);
}
/** perataan laporan: NO di tengah · kolom berisi tulisan rata kiri · tanggal, jumlah (bilangan bulat) & persen di tengah · nilai uang rata kanan.
 *  Laporan ditulis ulang setiap pembaruan, jadi aturan ini (bukan perataan manual) yang berlaku. */
function arAlignBlock_(sh,b,vals,pw,fmts) {
  var headers={},special={},labels={},tile=/tile/.test(JSON.stringify(b.styles));
  b.styles.forEach(function(s){for(var k=0;k<(s.n||1);k++){if(s.s==='hdr')headers[s.r+k]=true;if(s.s==='lbl')labels[s.r+k]=true;if(['title','note','stamp','signname','lbl'].indexOf(s.s)>=0)special[s.r+k]=true;if(s.s==='band'&&(b.rows[s.r+k]||[]).filter(function(v){return v!==''&&v!==null&&v!==undefined;}).length===1)special[s.r+k]=true;}});
  var hdrTxt={};Object.keys(headers).forEach(function(r){(b.rows[r]||[]).forEach(function(v,j){var c=physCol_(b,j)-b.c;if(String(v).trim())hdrTxt[c]=String(v).replace(/\s+/g,' ').trim().toUpperCase();});});
  var fmtOf=function(c){for(var j=0;j<vals[0].length;j++)if(physCol_(b,j)-b.c===c)return b.fmt[j]||'';return '';};
  var isDate=function(v){return v instanceof Date||/^\d{4}-\d{2}-\d{2}$/.test(String(v))||/^\d{1,2}[-\/ ](\d{1,2}|[A-Za-z]{3,9})[-\/ ]\d{4}$/.test(String(v));};
  var colAl={};
  for(var c=0;c<pw;c++){
    var num=0,txt=0,dt=0,ints=0,big=false,f=fmtOf(c),h=hdrTxt[c]||'';
    vals.forEach(function(row,r){if(headers[r]||special[r])return;var v=row[c];if(v===''||v===null||v===undefined)return;
      if(typeof v==='number'){num++;if(Math.round(v)===v)ints++;if(Math.abs(v)>=100000)big=true;}
      else if(isDate(v))dt++;else if(/^Rp\s?-?[\d.]+/.test(String(v)))num++,big=true;else if(!/^[-–—]$/.test(String(v).trim()))txt++;});
    if(/^NO\.?$/.test(h)||h==='#')colAl[c]='center';
    else if(f==='date'||(dt&&dt>=num&&dt>=txt))colAl[c]='center';
    else if(num>txt){colAl[c]=f==='money'||f==='money0'||f==='num2'||(!f&&(big||ints<num))?'right':'center';}
    else if(txt)colAl[c]='left';
    else colAl[c]='center';
  }
  var align=vals.map(function(row,r){return row.map(function(v,c){
    if(headers[r]||tile)return 'center';
    if(b.align&&b.align[c])return b.align[c];
    if(labels[r]&&[0,1,3,7,8].indexOf(c)>=0)return 'left';
    if(special[r]&&c===0)return 'left';
    if(typeof v==='string'&&/^TOTAL\b/i.test(v.trim()))return 'left';
    return colAl[c];});});
  sh.getRange(b.r,b.c,vals.length,pw).setHorizontalAlignments(align).setVerticalAlignment('middle');
  Object.keys(labels).forEach(function(r){[0,1,3,7,8].forEach(function(c){if(c<pw)sh.getRange(b.r+(+r),b.c+c,1,1).setWrap(true);});});
  Object.keys(colAl).forEach(function(c){if(colAl[c]==='left'&&!tile&&/CATATAN|KETERANGAN|TINDAK LANJUT|URAIAN|MASALAH|SARAN/.test(hdrTxt[c]||''))sh.getRange(b.r,b.c+(+c),vals.length,1).setWrap(true);});
}
function arFormatSourceSheets_(ss) {
  var schemas=[ENGINE.REG,ENGINE.LOG,ENGINE.MPEL,ENGINE.MPRO,ENGINE.ADD,ENGINE.TAG,ENGINE.NOTE,ENGINE.APPR,ENGINE.MEMO,ENGINE.PEREF];
  schemas.forEach(function(sc){var sh=ss.getSheetByName(sc.sheet);if(!sh||sh.getLastRow()<sc.firstRow)return;var n=sh.getLastRow()-sc.firstRow+1,map=colMap_(sh,sc,sc===ENGINE.REG?ENGINE.REG_ALIAS:sc===ENGINE.MPRO?ENGINE.MPRO_ALIAS:null);
    sh.getRange(sc.firstRow,1,n,sh.getLastColumn()).setVerticalAlignment('middle');
    sc.cols.forEach(function(c){var j=map[c[0]];if(!j)return;var rg=sh.getRange(sc.firstRow,j,n,1),f=colFmt_(c),numeric=/^(money|money0|pct|int|num2)$/.test(f||'')||['nilai','nilai_ok','add_tambah','add_kurang','um','um_awal','ret_pct','tarif','top','adm','top_ret','limit'].indexOf(c[0])>=0;
      // NO & tanggal di tengah · nilai uang rata kanan · jumlah/persen/hari di tengah · tulisan rata kiri
      var al=c[0]==='no'||f==='date'||['lunas','tutup','ke'].indexOf(c[0])>=0?'center':/^(money|money0|num2)$/.test(f||'')||['nilai','nilai_ok','add_tambah','add_kurang','um','um_awal','adm','limit'].indexOf(c[0])>=0?'right':numeric?'center':'left';
      rg.setHorizontalAlignment(al);
      if(al==='left'&&(arLeftLabel_(c[1])||/catatan|ket$|alasan|uraian/.test(c[0])))rg.setWrap(true);
    });
  });
  ['Parameter','Data LK (Tempel)','Tempel SAP','Riwayat Revisi'].forEach(function(n){var sh=ss.getSheetByName(n);if(sh&&sh.getLastRow())arFormatGeneric_(sh);});
  try{arGroupRegister_(ss);}catch(e){}
  // judul kolom lama → judul baru (kolom tetap dikenali lewat ENGINE.HDR_LAMA)
  [ENGINE.REG,ENGINE.LOG].forEach(function(sc){try{var sh=ss.getSheetByName(sc.sheet);if(!sh)return;var lc=sh.getLastColumn(),h=sh.getRange(sc.headerRow,1,1,lc).getValues()[0];
    sc.cols.forEach(function(c){var old=(ENGINE.HDR_LAMA[sc.sheet+'|'+c[0]]||[]);h.forEach(function(v,j){if(old.indexOf(String(v).replace(/\s+/g,' ').trim().toUpperCase())>=0)sh.getRange(sc.headerRow,j+1).setValue(c[1]);});});}catch(e){}});
  // pilihan AKTIF Master Proyek selalu mengikuti daftar terbaru (termasuk ARSIP)
  try{var mp=ss.getSheetByName(ENGINE.MPRO.sheet),pm=mp?colMap_(mp,ENGINE.MPRO,ENGINE.MPRO_ALIAS):{};
    if(pm.aktif)mp.getRange(ENGINE.MPRO.firstRow,pm.aktif,Math.max(mp.getMaxRows()-ENGINE.MPRO.firstRow+1,1),1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ENGINE.OPT.aktif_pro,true).setAllowInvalid(true)
      .setHelpText('YA = aktif · TIDAK = bukan proyek AR · SELESAI = selesai & lunas (tidak muncul di aplikasi) · ARSIP = selesai & lunas sebelum sistem dipakai: invoice, penerimaan & tagbrut-nya diabaikan dan barisnya disembunyikan (tidak dihapus).').build());}catch(e){}
}
/** sheet isian bebas (Parameter, Data LK, Tempel SAP, Riwayat Revisi): judul kiri · judul kolom tengah · tulisan kiri ·
 *  kode / tahun / bulan / persen / jumlah di tengah · nilai uang (format ribuan) rata kanan · tanggal tengah */
function arFormatGeneric_(sh) {
  var rg=sh.getDataRange(),v=rg.getValues(),nf=rg.getNumberFormats(),R=v.length,W=R?v[0].length:0;if(!R)return;
  var hr=-1,best=1;
  for(var i=0;i<Math.min(8,R);i++){var n=v[i].filter(function(x){return typeof x==='string'&&x.trim()&&x===x.toUpperCase()&&x.length<60;}).length;if(n>best){best=n;hr=i;}}
  var money=function(i,j){return /#,##0|#.##0/.test(nf[i][j])&&!/%/.test(nf[i][j]);},col={};
  for(var c=0;c<W;c++){var num=0,txt=0,mon=0,dt=0;
    for(var r=hr+1;r<R;r++){var x=v[r][c];if(x===''||x===null)continue;if(x instanceof Date)dt++;else if(typeof x==='number'){num++;if(money(r,c)&&Math.abs(x)>=1000)mon++;}else if(!/^[-–—]$/.test(String(x).trim()))txt++;}
    col[c]=txt>num+dt?'left':dt>=num&&dt?'center':mon&&mon*2>=num?'right':'center';}
  var al=v.map(function(row,r){return row.map(function(x,c){
    if(r<hr)return 'left';if(r===hr)return 'center';
    if(col[c]==='left')return 'left';
    if(typeof x==='string'&&x.trim()&&!/^[-–—]$/.test(x.trim()))return 'left';
    return col[c];});});
  rg.setVerticalAlignment('middle').setHorizontalAlignments(al);
  Object.keys(col).forEach(function(c){if(col[c]==='left'&&hr>=0&&R>hr+1)sh.getRange(hr+2,+c+1,R-hr-1,1).setWrap(true);});
}
function arOrderNamed_(ss,names) {
  var active=ss.getActiveSheet(),at=1;
  names.forEach(function(n){var sh=ss.getSheetByName(n);if(sh){ss.setActiveSheet(sh);ss.moveActiveSheet(at++);}});
  if(active)ss.setActiveSheet(active);
}
function arOrderSheets_(ss) {
  arOrderNamed_(ss,['Dashboard Summary','Kinerja & Peringatan Dini','Analisis Bulanan AR','Kartu Piutang','Aging Piutang','INKASO','RA-RI Termin','Pareto','Monitoring UM & Retensi','Monitoring Tagbrut','Rekap Invoice Keluar','Monitoring Invoice','Log Penerimaan','Input Tagbrut','Log Persetujuan','Riwayat Revisi','Memorial AR','Usulan Jurnal SAP','CKPN','Rekon SAP','Rekonsiliasi Saldo','Data LK (Tempel)','Tempel SAP','Master Pelanggan','Master Proyek','Riwayat Adendum','Referensi P&E','Parameter','Cek Data','Arsip Analisis AR']);
}
function arBlock_(r,rows,fmt) {return {r:r,c:1,rows:rows,fmt:fmt||{},styles:[{r:0,s:'hdr'}]};}
function arDashboardCharts_(res) {
  var out={asOf:res.ctx.today,aging:null,rari:null,inkaso:null},ag=res.reports['Aging Piutang'],rr=res.reports['RA-RI Termin'],ik=res.reports.INKASO;
  if(ag){var t=ag.blocks[0].rows.slice(-1)[0];out.aging={period:'Posisi '+res.ctx.today,rows:['Tanpa jatuh tempo','Belum jatuh tempo','Lewat 0–30 hari','Lewat 31–90 hari','Lewat 91–180 hari','Lewat >180 hari'].map(function(label,i){return [label,Number(t[5+i])||0];})};}
  if(rr){var sm=rr.blocks[1].rows;out.rari={period:sm[0][0],note:rr.blocks[0].rows[1][0],rows:[['RA awal',sm[1][1]],['RA final',sm[4][1]],['RI atas RA final',sm[5][1]],['Total RI',sm[8][1]]]};}
  if(ik){var tr=ik.blocks[3].rows;out.inkaso={period:tr[0][0],rows:tr.slice(2,14).map(function(r){return[r[0],r[1],r[2]];})};}
  return out;
}
function arEnrichReports_(res) {
  var ctx=res.ctx;
  function add(name,rows,title,type){var rep=res.reports[name];if(!rep)return;var bottom=rep.from;rep.blocks.forEach(function(b){bottom=Math.max(bottom,b.r+b.rows.length+2);});var bk=arBlock_(bottom,rows,{1:'num2',2:'num2'});bk.c=2;rep.blocks.push(bk);rep.charts=(rep.charts||[]).concat([{title:title+' (Rp juta)',type:type,range:[bottom,2,rows.length,rows[0].length],row:bottom+rows.length+1,col:2,w:760,h:300,colors:['#137C8B','#1F3864','#D89532'],legend:rows[0].length>2?'bottom':'none'}]);}
  var data=arDashboardCharts_(res);
  function juta(rows){return rows.map(function(r){return r.map(function(v,i){return i?v/1e6:v;});});}
  if(data.aging)add('Aging Piutang',[['Kelompok umur','Saldo kas']].concat(juta(data.aging.rows)),'AR CSU · Aging piutang','BAR');
  if(data.inkaso)add('INKASO',[['Bulan','Target','Realisasi']].concat(juta(data.inkaso.rows)),'AR CSU · Target dan realisasi INKASO','COLUMN');
  if(data.rari)add('RA-RI Termin',[['Komponen','Nilai']].concat(juta(data.rari.rows)),'AR CSU · Rencana dan realisasi penerimaan','COLUMN');
}
function arWriteReconciliation_(res) {
  var sh=sheet_('Rekonsiliasi Saldo');if(!sh)return;
  sh.getRange('A1').setValue('REKONSILIASI SALDO — PEMERIKSAAN TANPA MENGUBAH TRANSAKSI');
  sh.getRange('A2').setValue('Cocokkan invoice, kas, PPh diakui, bukti potong dan LK/SAP. Selisih basis kas vs buku pembantu tidak otomatis berarti salah.');
  sh.getRange('A3').setValue('Posisi '+res.today+' · '+arNow_()+' · tidak menolkan saldo berdasarkan nama pelanggan.');
  var hdr=['PELANGGAN','NPP','INVOICE','STATUS SISTEM','TAGIHAN DICATAT','KAS DITERIMA','PPh PERHITUNGAN','PPh DIAKUI','SALDO BUKU PEMBANTU','SISA KAS','BEDA BASIS','TINDAK LANJUT','BUKTI POTONG','NO DOK SAP'];
  var rec=[hdr].concat(ENGINE.reconciliationRows(res.ctx)),bp=ENGINE.bupotPendingRows(res.ctx),r2=5+rec.length+3;
  var bpRows=[['PPh SUDAH DIAKUI — BUKTI POTONG BELUM DICATAT ('+bp.length+' penerimaan). Isi kolom BUKTI POTONG di Log Penerimaan setelah bupot diterima; tanpa bupot PPh tidak bisa dikreditkan.'],['PELANGGAN','NPP','INVOICE','TGL BAYAR','REF','JENIS PPh','PPh DIAKUI','UMUR (HARI)','ID PENERIMAAN']].concat(bp.length?bp:[['Tidak ada — semua PPh yang diakui sudah memiliki nomor bukti potong.']]);
  var b2=arBlock_(r2,bpRows,{6:'money0',7:'int'});b2.styles=[{r:0,s:'title'},{r:1,s:'hdr'}];
  writeReport_(sh,{from:5,blocks:[arBlock_(5,rec,{4:'money0',5:'money0',6:'money0',7:'money0',8:'money0',9:'money0',10:'money0'}),b2],wrapCols:[12,13],minW:{1:28,3:28,12:48}},'Rekonsiliasi Saldo');
  sh.setFrozenRows(5); sh.setHiddenGridlines(true);
}

// ---------------- P&E: existing per-project tabs retained, protected date selectors.
function arPECutoff_(sh,fallback,today) {
  var mode=String(sh.getRange('E4').getValue()||'IKUT RINGKASAN'),raw=sh.getRange('C4').getValue(),date=isDate_(raw)?dstr_(raw,sh.getParent().getSpreadsheetTimeZone()):String(raw||'');
  if(['HARI INI','IKUT RINGKASAN','PILIH TANGGAL','AKHIR BULAN'].indexOf(mode)<0)throw new Error('Pilihan cutoff tidak dikenali.');
  if(mode==='HARI INI')return today;
  if(mode==='IKUT RINGKASAN')return fallback||today;
  if(!arValidDate_(date))throw new Error('Tanggal cutoff '+sh.getName()+' tidak valid. Isi C4 sebagai tanggal.');
  if(mode==='AKHIR BULAN'){var p=date.split('-');date=new Date(Date.UTC(+p[0],+p[1],0)).toISOString().slice(0,10);}
  if(date>today)throw new Error('Cutoff belum terjadi. Pilih tanggal sampai '+today+' atau mode HARI INI.');
  return date;
}
/** baris status A3 file P&E: merah bila posisi bukan hari ini */
function arPEStatus_(sh,text,alert){var r=sh.getRange('A3:H3');r.setBackground(alert?'#FDECEA':null).setFontColor(alert?'#B42318':'#4A5A72').setFontWeight(alert?'bold':'normal');sh.getRange('A3').setValue(text);}
/** pagi hari: semua tab P&E kembali ke HARI INI / IKUT RINGKASAN (tanggal pilihan manual hanya sementara) */
function arPEResetCutoff_() {
  var id=paramKV_('FILE_PE_ID');if(!id||!id.val)return 0;
  var ss=SpreadsheetApp.openById(id.val),today=Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd'),n=0;
  var rr=ss.getSheetByName(PE_RARI_NAME);if(rr){var cm=today.substring(0,7)<PE_RARI_MULAI?PE_RARI_MULAI:today.substring(0,7),want=ENGINE.monthLabel(+cm.substring(0,4),+cm.substring(5,7));if(String(rr.getRange('C4').getValue())!==want){rr.getRange('C4').setValue(want);n++;}} // v2.20 RA-RI kembali ke bulan berjalan setiap pagi
  ss.getSheets().forEach(function(sh){var nm=sh.getName();if(nm!=='RINGKASAN'&&!/^\d{3}C \d{4} [A-Z]{2}/.test(nm))return;
    var m=String(sh.getRange('E4').getValue()||''),want=nm==='RINGKASAN'?'HARI INI':'IKUT RINGKASAN';
    if(m===want&&!/^⚠/.test(String(sh.getRange('A3').getValue())))return;
    sh.getRange('E4').setValue(want);sh.getRange('C4').setValue(toCell_(today,'date'));
    arPEStatus_(sh,'MENUNGGU PEMBARUAN — posisi dikembalikan ke HARI INI ('+today+'); isi kartu diperbarui pada sinkron berikutnya (paling lambat 1 jam).',false);n++;});
  return n;
}
function arPESelectors_(sh,isSummary,today) {
  if(sh.getMaxColumns()<24)sh.insertColumnsAfter(sh.getMaxColumns(),24-sh.getMaxColumns());
  var c=sh.getRange('C4'),mode=sh.getRange('E4');
  if(!c.getValue())c.setValue(toCell_(today,'date'));
  if(!mode.getValue())mode.setValue(isSummary?'HARI INI':'IKUT RINGKASAN');
  sh.getRange('B4').setValue('Tanggal posisi');
  c.setNumberFormat(NUMF.date).setBackground('#FFF2CC').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  sh.getRange('D4').setValue('Pilihan cutoff');
  var opts=['HARI INI','PILIH TANGGAL','AKHIR BULAN'];if(!isSummary)opts.unshift('IKUT RINGKASAN');
  mode.setBackground('#FFF2CC').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(opts,true).setAllowInvalid(false).build());
  sh.getRange('A4:G4').setVerticalAlignment('middle').setHorizontalAlignment('center');
  var owner=sh.getParent().getOwner(),editors=[];if(owner)editors.push(owner.getEmail());
  var effective=Session.getEffectiveUser().getEmail();if(effective)editors.push(effective);
  var desc='AR CSU v2.8 — pilihan cutoff P&E',old=sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).filter(function(p){return p.getDescription()===desc;});
  var pr=old[0]||sh.protect().setDescription(desc);
  pr.setUnprotectedRanges([c,mode]);pr.removeEditors(pr.getEditors());if(editors.length)pr.addEditors(editors);if(pr.canDomainEdit())pr.setDomainEdit(false);
}
/** v2.20 sheet "RA-RI TERMIN" (paling depan) di file P&E: RA yang sudah disetujui Section Head + RI bulan itu; pilihan bulan di C4 (mulai Desember 2026) */
var PE_RARI_NAME='RA-RI TERMIN',PE_RARI_MULAI='2026-12';
function arPERariMonths_(today){var o=[],y=+PE_RARI_MULAI.substring(0,4),m=+PE_RARI_MULAI.substring(5,7),ty=+today.substring(0,4),tm=+today.substring(5,7)+1;if(tm>12){tm=1;ty++;}
  while(y<ty||(y===ty&&m<=tm)){o.push([y+'-'+('0'+m).slice(-2),ENGINE.monthLabel(y,m)]);m++;if(m>12){m=1;y++;}}return o;}
function arPERari_(ss,res,stamp){
  var today=res.ctx.today,sh=ss.getSheetByName(PE_RARI_NAME)||ss.insertSheet(PE_RARI_NAME,0),M=arPERariMonths_(today),labels=M.map(function(x){return x[1];});
  var cur=today.substring(0,7)<PE_RARI_MULAI?PE_RARI_MULAI:today.substring(0,7),c4=sh.getRange('C4'),pick=String(c4.getValue()||'').trim(),ref='';
  M.forEach(function(x){if(x[1]===pick)ref=x[0];});
  if(!ref){ref=cur;M.forEach(function(x){if(x[0]===cur)c4.setValue(x[1]);});}
  if(sh.getMaxColumns()<12)sh.insertColumnsAfter(sh.getMaxColumns(),12-sh.getMaxColumns());
  sh.getRange('B4').setValue('PILIH BULAN ▸').setFontWeight('bold').setHorizontalAlignment('right');
  c4.setBackground('#FFF2CC').setFontWeight('bold').setHorizontalAlignment('center').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(labels,true).setAllowInvalid(false).build());
  var pe=ENGINE.peRARI(res.ctx,ref),y=+ref.substring(0,4),m=+ref.substring(5,7);
  sh.getRange('A1').setValue('RENCANA & REALISASI TERMIN (RA–RI) · '+ENGINE.monthLabel(y,m).toUpperCase()).setFontSize(14).setFontWeight('bold').setFontColor(C.navy);
  sh.getRange('A2').setValue('PT Wijaya Karya Beton Tbk · Concrete Services Unit · RA = rencana cair yang disetujui Section Head · RI = uang yang benar-benar masuk bulan itu');
  sh.getRange('A3').setValue('Diperbarui otomatis '+stamp+' WIB · Sistem AR CSU v'+ENGINE.VERSION+' · isi sheet ini ditimpa sistem; ubah hanya sel kuning (pilih bulan).').setFontColor('#4A5A72');
  sh.getRange('D4').setValue(pe.status).setFontWeight('bold').setFontColor(pe.ok?'#0A5A0A':'#9C6500').setBackground(pe.ok?'#E2EFDA':'#FFF4D6').setHorizontalAlignment('left');
  var key='PE_RARI_'+ss.getId(),dg=ENGINE.hash(JSON.stringify(pe.ok?pe.block.rows:pe.status)+'|'+ref+'|'+ENGINE.VERSION+'|R1');
  if(arProps_().getProperty(key)!==dg){
    if(pe.ok) writeReport_(sh,{from:5,blocks:[pe.block],wrapCols:[]},'PE_RARI',{key:key});
    else { var mr=sh.getMaxRows(); if(mr>=5){var cl=sh.getRange(5,1,mr-4,sh.getMaxColumns());try{cl.breakApart();}catch(e){}cl.clear();} sh.getRange('A6').setValue(pe.status).setFontStyle('italic').setFontColor('#4A5A72'); }
    arProps_().setProperty(key,dg);
  }
  sh.setFrozenRows(5);sh.setHiddenGridlines(true);
  var owner=ss.getOwner(),ed=[];if(owner)ed.push(owner.getEmail());var me=Session.getEffectiveUser().getEmail();if(me)ed.push(me);
  var desc='AR CSU v2.20 — RA-RI P&E',old=sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).filter(function(p){return p.getDescription()===desc;}),pr=old[0]||sh.protect().setDescription(desc);
  pr.setUnprotectedRanges([c4]);pr.removeEditors(pr.getEditors());if(ed.length)pr.addEditors(ed);if(pr.canDomainEdit())pr.setDomainEdit(false);
}
function arPushPE_(res,npps,onlyName) {
  var ss=derivedFile_('FILE_PE_ID','KARTU PIUTANG CSU — P&E'),today=res.ctx.today,stamp=arNow_(),rs=sheetIn_(ss,'RINGKASAN',0),cache={};
  if(ss.getSpreadsheetTimeZone()!==TZ)ss.setSpreadsheetTimeZone(TZ);
  if(!onlyName||onlyName===PE_RARI_NAME){try{arPERari_(ss,res,stamp);}catch(e){arDiag_('P&E','Sheet RA-RI TERMIN gagal diperbarui: '+e.message);}if(onlyName===PE_RARI_NAME)return 1;}
  arPESelectors_(rs,true,today);
  var cutoff=arPECutoff_(rs,today,today);
  var at=function(d){return cache[d]||(cache[d]=d===today?res:ENGINE.computeAt(res.ctx._input||readAll_(),d));};
  if(!onlyName||onlyName==='RINGKASAN'){
    var sr=at(cutoff),sum=ENGINE.peSummaryBlocks(sr.ctx,6);
    rs.getRange('A1').setValue('KARTU PIUTANG PROYEK — CONCRETE SERVICES UNIT').setFontSize(14).setFontWeight('bold').setFontColor(C.navy);
    rs.getRange('A2').setValue('P&E · ubah sel kuning untuk memilih cutoff. Pilihan pada file ini digunakan bersama.');
    arPEStatus_(rs,cutoff<today?'⚠ POSISI PER '+cutoff+' — BUKAN HARI INI ('+today+'). Pilih HARI INI di E4 untuk posisi terbaru; setiap pagi pilihan tanggal kembali ke HARI INI.':'Posisi '+cutoff+' (hari ini) · diperbarui '+stamp+' WIB · berdasarkan data sumber terkini; bukan arsip master historis.',cutoff<today);
    writeReport_(rs,sum,'RINGKASAN',{key:'PE28_'+ss.getId()+'_RINGKASAN'});rs.setFrozenRows(7); rs.setHiddenGridlines(true);
  }
  var all=ss.getSheets(),list=ENGINE.proyekAR(res.ctx).sort(),names=[PE_RARI_NAME,'RINGKASAN'],count=0,start=Date.now();
  arPERenamed_(ss,res,all);
  list.forEach(function(n,ix){
    var p=res.ctx.M.pro[n];if(!p)return;
    var name=(n+' '+p.singkat).replace(/[\[\]*?\/\\:']/g,'-').slice(0,90),sh=all.filter(function(s){return s.getName().indexOf(n)===0;})[0];
    if(!sh){sh=ss.insertSheet(name,Math.min(ix+1,ss.getSheets().length));all.push(sh);}names.push(sh.getName());
    if(onlyName&&onlyName!=='RINGKASAN'&&sh.getName()!==onlyName)return;
    // A global date change only refreshes tabs that follow the summary date.
    if(onlyName==='RINGKASAN'&&sh.getRange('E4').getValue()&&sh.getRange('E4').getValue()!=='IKUT RINGKASAN')return;
    if(npps&&npps.indexOf(n)<0&&sh.getLastRow()>6)return;
    arPESelectors_(sh,false,today);
    if(Date.now()-start>200000){sh.getRange('A3').setValue('MENUNGGU PEMBARUAN · belum selesai '+stamp+' · jadwal berikutnya akan melanjutkan.');return;}
    var date;
    try {date=arPECutoff_(sh,cutoff,today);}catch(e){sh.getRange('A3').setValue('PILIHAN TANGGAL TIDAK VALID — '+e.message);return;}
    var hctx=at(date).ctx,kb=ENGINE.kartuBlocks(hctx,n,6,date),key='PE28_'+ss.getId()+'_'+n,digest=ENGINE.hash(JSON.stringify(kb.blocks.map(function(b){return b.rows;}))+'|'+date+'|'+ENGINE.VERSION+'|FORMAT-20261013-04');
    var wr=ENGINE.posisiWarning(res.ctx,n,date,'pilih HARI INI atau IKUT RINGKASAN di E4 untuk posisi terbaru; setiap pagi pilihan tanggal kembali otomatis');
    if(arProps_().getProperty(key)===digest){arPEStatus_(sh,wr||'Posisi '+date+' (hari ini) · data diperiksa '+stamp+' WIB · berdasarkan data sumber terkini.',!!wr);return;}
    sh.getRange('A1').setValue('KARTU PIUTANG PROYEK · '+n).setFontSize(13).setFontWeight('bold').setFontColor(C.navy);
    sh.getRange('A2').setValue(p.pelanggan+' · '+(p.nama_pe||p.singkat)+(p.selesai?' · PROYEK SELESAI':''));
    arPEStatus_(sh,wr||'Posisi '+date+' (hari ini) · diperbarui '+stamp+' WIB · berdasarkan data sumber terkini.',!!wr);
    writeReport_(sh,kb,'PE_'+n,{key:key});sh.setHiddenGridlines(true); sh.setFrozenRows(4);
    arProps_().setProperty(key,digest);count++;
  });
  // Never delete old project tabs: closed projects remain available for historical review.
  ss.getSheets().forEach(function(sheet){if(names.indexOf(sheet.getName())>=0&&sheet.getName()!==PE_RARI_NAME){sheet.setColumnWidth(5,Math.max(190,sheet.getColumnWidth(5)));sheet.getRange('E4').setWrap(true);}});
  // proyek ARSIP (selesai sebelum sistem): tab kartunya disembunyikan, tidak dihapus
  var arsipN=Object.keys(res.ctx.M.arsip||{});
  if(arsipN.length)ss.getSheets().forEach(function(sheet){var nm=sheet.getName();if(arsipN.some(function(n){return nm.indexOf(n)===0;})&&!sheet.isSheetHidden()){try{sheet.hideSheet();}catch(e){}}});
  arOrderNamed_(ss,names);dropDefaultSheet_(ss);
  return count;
}
/** v2.9.3: NPP yang diganti (menu Ganti NPP proyek / diketik di Master Proyek) — tab kartu NPP lama diganti nama ke NPP baru bila tab baru belum ada;
 *  tab NPP yang tidak ada lagi di Master Proyek diberi tanda jelas (tidak diperbarui) dan disembunyikan, supaya P&E tidak membaca kartu yang berhenti */
function arPERenamed_(ss,res,all){
  var rm={};try{rm=JSON.parse(arProps_().getProperty('NPP_RENAME')||'{}');}catch(e){}
  var pro=res.ctx.M.pro||{},arsip=res.ctx.M.arsip||{},nppOf=function(nm){var m=String(nm).match(/^(\d{3}[A-Z] \d{4} [A-Z]{2})/);return m?m[1]:'';};
  Object.keys(rm).forEach(function(o){var n=rm[o],p=pro[n];if(!p)return;var so=all.filter(function(s){return nppOf(s.getName())===o;})[0],sn=all.filter(function(s){return nppOf(s.getName())===n;})[0];
    if(so&&!sn){try{so.setName((n+' '+p.singkat).replace(/[\[\]*?\/\\:']/g,'-').slice(0,90));arProps_().deleteProperty('PE28_'+ss.getId()+'_'+o);}catch(e){}}});
  all.forEach(function(s){var n=nppOf(s.getName());if(!n||pro[n]||arsip[n])return;
    try{s.getRange('A3').setValue('⚠ NPP '+n+' TIDAK ADA LAGI DI MASTER PROYEK'+(rm[n]?' — sudah diganti menjadi '+rm[n]+', lihat tab '+rm[n]:' (kemungkinan NPP diganti)')+' · tab ini tidak diperbarui lagi').setFontColor('#B42318').setFontWeight('bold');if(!s.isSheetHidden())s.hideSheet();}catch(e){}});
}
function arEnablePE() {
  arRequireOwner_();var lock=arLock_();lock.waitLock(28000);try {
  var res=compute_(),ss=derivedFile_('FILE_PE_ID','KARTU PIUTANG CSU — P&E');
  arPushPE_(res);
  var emails=res.params.users.filter(function(u){return /^P&E/.test(u.peran)&&u.email;}).map(function(u){return u.email;}),file=DriveApp.getFileById(ss.getId());
  file.setShareableByEditors(false);
  // Deliberate promotion: only protected C4/E4 are editable in generated tabs.
  if(emails.length)file.addEditors(emails);
  ScriptApp.getProjectTriggers().forEach(function(t){if(t.getHandlerFunction()==='onPEEditV28')ScriptApp.deleteTrigger(t);});
  var trigger=ScriptApp.newTrigger('onPEEditV28').forSpreadsheet(ss).onEdit().create();
  PropertiesService.getScriptProperties().setProperty('AR_PE_TRIGGER_ID',trigger.getUniqueId());
  return {ok:true,url:ss.getUrl(),editors:emails};
  }finally{lock.releaseLock();}
}
function onPEEditV28(e) {
  if(!e||!e.range||!e.source||!e.triggerUid||String(e.triggerUid)!==PropertiesService.getScriptProperties().getProperty('AR_PE_TRIGGER_ID'))return;
  var id=paramKV_('FILE_PE_ID');if(!id||e.source.getId()!==id.val)return;
  var r=e.range,sh=r.getSheet(),name=sh.getName();
  if(name===PE_RARI_NAME){if(r.getRow()!==4||r.getColumn()>3||r.getLastColumn()<3)return;var lk=arLock_();if(!lk.tryLock(25000)){sh.getRange('A3').setValue('MENUNGGU PEMBARUAN — sistem sibuk; dicoba pada sinkron berikutnya.');return;}
    try{sh.getRange('A3').setValue('MEMPERBARUI — bulan baru sedang dihitung… ('+arNow_()+')');arPushPE_(compute_(),null,PE_RARI_NAME);}catch(err){sh.getRange('A3').setValue('BELUM DIPERBARUI — '+err.message);}finally{lk.releaseLock();}return;}
  if(name!=='RINGKASAN'&&!/^\d{3}C \d{4} [A-Z]{2}/.test(name))return;
  if(r.getRow()>4||r.getLastRow()<4||r.getColumn()>5||r.getLastColumn()<3)return;
  var lock=arLock_();if(!lock.tryLock(25000)){sh.getRange('A3').setValue('MENUNGGU PEMBARUAN — sistem sibuk; akan dicoba pada sinkron berikutnya.');return;}
  try {
    if(r.getColumn()<=3&&r.getLastColumn()>=3)sh.getRange('E4').setValue('PILIH TANGGAL');
    sh.getRange('A3').setValue('MEMPERBARUI — pilihan cutoff baru sedang dihitung… (dimulai '+arNow_()+'; bila belum berubah, sinkron otomatis per jam melanjutkan)');
    arPushPE_(compute_(),null,name);
  }catch(err){sh.getRange('A3').setValue('BELUM DIPERBARUI — '+err.message);}finally{lock.releaseLock();}
}

// ---------------- Monthly snapshots: immutable revisions; AI is opt-in and aggregate-only.
function arMonthEnd_(month) {if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))throw new Error('Bulan harus berformat yyyy-mm.');var p=month.split('-');return new Date(Date.UTC(+p[0],+p[1],0)).toISOString().slice(0,10);}
function arMonthlyArchive_() {
  var sh=sheet_('Arsip Analisis AR');if(!sh)throw new Error('Pasang pembaruan v2.8 terlebih dahulu.');return sh;
}
function arMonthlyRows_() {var sh=arMonthlyArchive_();return sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,12).getValues():[];}
function arMonthlyNarrative_(m) {
  var pct=m.raFinal?Math.round((m.totalRI||m.riAtasRA)/m.raFinal*10000)/100:null,lines=[];
  lines.push('Posisi '+m.cutoff+': saldo buku pembantu Rp '+ENGINE.fmtRp(m.saldo)+', berubah Rp '+ENGINE.fmtRp(m.perubahan)+' dari akhir bulan sebelumnya.');
  lines.push('Penerimaan kas bulan ini Rp '+ENGINE.fmtRp(m.penerimaan)+'. RA final (DPP − PPh) Rp '+ENGINE.fmtRp(m.raFinal)+'; total RI Rp '+ENGINE.fmtRp(m.totalRI||0)+' (RI atas RA Rp '+ENGINE.fmtRp(m.riAtasRA)+')'+(pct===null?'; pencapaian belum dapat dihitung karena RA nol.':'; pencapaian (total RI ÷ RA final) '+pct+'%.'));
  lines.push('Sisa kas lewat jatuh tempo Rp '+ENGINE.fmtRp(m.overdue)+'. Selisih basis saldo buku pembantu dan kas harus dibaca bersama potongan PPh/adm.');
  if(m.top.length)lines.push('Prioritas menurut saldo buku pembantu: '+m.top.map(function(x){return x.pelanggan+' (Rp '+ENGINE.fmtRp(x.saldo)+')';}).join('; ')+'.');
  if(m.bedaStatus)lines.push(m.bedaStatus+' invoice berstatus selesai namun kartu bersaldo: cocokkan rincian pembayaran dan potongan sebelum penagihan.');
  lines.push('Tindakan '+m.nextMonth+': Minggu 1 — AR Officer mengonfirmasi jadwal bayar dan bukti penerimaan/PPh; AR bersama Akuntansi mencocokkan selisih dengan LK/SAP. Minggu 2 — Section Head mengevaluasi rencana dan realisasi. Alasan keterlambatan perlu dikonfirmasi kepada PIC; tidak disimpulkan dari angka saja.');
  return lines.join('\n\n');
}
function arAINarrative_(metrics) {
  var p=PropertiesService.getScriptProperties();
  if(p.getProperty('AR_AI_ENABLED')!=='YA')return {status:'NONAKTIF — analisis berbasis aturan',text:''};
  var key=p.getProperty('AR_AI_API_KEY'),model=p.getProperty('AR_AI_MODEL');
  if(!key||!model)return {status:'BELUM DIKONFIGURASI — API key / model kosong',text:''};
  // Only aggregate metrics leave the spreadsheet; no emails, invoices, bank accounts, customer names or free text.
  var safe={cutoff:metrics.cutoff,nextMonth:metrics.nextMonth,opening:metrics.opening,saldo:metrics.saldo,perubahan:metrics.perubahan,kasTerbuka:metrics.kasTerbuka,overdue:metrics.overdue,penerimaan:metrics.penerimaan,targetInkaso:metrics.targetInkaso,raAwal:metrics.raAwal,raFinal:metrics.raFinal,riAtasRA:metrics.riAtasRA,totalRI:metrics.totalRI,aging:metrics.aging,bedaStatus:metrics.bedaStatus};
  try {
    var response=UrlFetchApp.fetch('https://api.openai.com/v1/responses',{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+key},muteHttpExceptions:true,payload:JSON.stringify({model:model,store:false,max_output_tokens:1600,instructions:'Anda membantu analisis AR. Tulis bahasa Indonesia maksimal 350 kata, hanya berdasarkan JSON. Jangan menebak penyebab, menyatakan telah melakukan tindakan, atau menyarankan penghapusan saldo. Bedakan saldo buku pembantu dan sisa kas. Nyatakan keterbatasan dan usulkan tindak lanjut bulan berikutnya. Jika pembagi nol jangan hitung persentase. Narasi perlu ditinjau pengguna.',input:JSON.stringify(safe)})});
    if(response.getResponseCode()!==200)return {status:'GAGAL HTTP '+response.getResponseCode()+' — analisis aturan tetap tersedia',text:''};
    var data=JSON.parse(response.getContentText()),text=[];
    (data.output||[]).forEach(function(x){(x.content||[]).forEach(function(c){if(c.type==='output_text'&&c.text)text.push(c.text);});});
    if(data.status!=='completed'||!text.length)return {status:'RESPONS BELUM LENGKAP — analisis aturan tetap tersedia',text:''};
    return {status:'AI — PERLU DITINJAU',text:text.join('\n').slice(0,20000)};
  }catch(e){return {status:'GAGAL KONEKSI AI — analisis aturan tetap tersedia',text:''};}
}
function arCreateMonthly_(month,revise,reason) {
  var cutoff=arMonthEnd_(month);if(cutoff>=arToday_())throw new Error('Snapshot hanya bisa dibuat setelah bulan berakhir.');
  var lock=arLock_();lock.waitLock(28000);
  try {
    var rows=arMonthlyRows_(),old=rows.filter(function(r){return r[1]===month;});
    if(old.length&&!revise){arRenderMonthly_(old[old.length-1]);return {created:false,id:old[old.length-1][0]};}
    if(revise&&String(reason||'').trim().length<10)throw new Error('Alasan revisi minimal 10 karakter.');
    var input=readAll_(),m=ENGINE.monthlyMetrics(input,cutoff),n=arMonthlyNarrative_(m),ai=arAINarrative_(m),rev=old.length,id=month+'-Rev.'+('0'+rev).slice(-2),digest=arDigest_(JSON.stringify(m));
    var row=[id,month,rev,cutoff,arNow_(),email_()||Session.getEffectiveUser().getEmail(),digest,reason||'Snapshot otomatis akhir bulan',JSON.stringify(m),n,ai.text,ai.status],sh=arMonthlyArchive_();
    roomFor_(sh,sh.getLastRow()+1);sh.getRange(sh.getLastRow()+1,1,1,12).setNumberFormat('@').setValues([row.map(arSafeCell_)]);
    arRenderMonthly_(row);
    return {created:true,id:id,ai:ai.status};
  }finally{lock.releaseLock();}
}
function arRenderMonthly_(r) {
  var sh=sheet_('Analisis Bulanan AR');if(!sh||!r)return;var m=JSON.parse(r[8]),rows=[['UKURAN','NILAI'],['Saldo buku pembantu awal',m.opening],['Saldo buku pembantu akhir',m.saldo],['Perubahan saldo',m.perubahan],['Sisa kas terbuka',m.kasTerbuka],['Kas lewat jatuh tempo',m.overdue],['Penerimaan bulan ini',m.penerimaan],['Target INKASO',m.targetInkaso],['RA awal',m.raAwal],['RA final',m.raFinal],['RI atas RA final',m.riAtasRA],['Total RI',m.totalRI]];
  sh.getRange('A1').setValue('ANALISIS BULANAN AR — '+r[0]).setFontSize(14).setFontWeight('bold').setFontColor(C.navy);
  sh.getRange('A2').setValue('Cutoff '+m.cutoff+' · tindak lanjut '+m.nextMonth+' · dibuat '+r[4]);
  sh.getRange('A3').setValue('Snapshot tersimpan; revisi baru tidak menimpa arsip sebelumnya.');
  sh.getRange('B5').setValue('Pilih snapshot');sh.getRange('C5').setValue(r[0]).setBackground('#FFF2CC').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(arMonthlyRows_().map(function(x){return x[0];}),true).setAllowInvalid(false).build());
  var nar=String(r[9]).split('\n\n').map(function(s){return[s];}),blocks=[arBlock_(7,rows,{1:'money0'}),arBlock_(21,[['ANALISIS OTOMATIS BERBASIS ATURAN']].concat(nar),{})];
  var ar=24+nar.length;blocks.push(arBlock_(ar,[['NARASI AI — '+r[11]],[r[10]||'Belum diaktifkan. Analisis angka dan tindak lanjut di atas tetap dibuat otomatis.'],[m.basis]],{}));
  writeReport_(sh,{from:7,blocks:blocks,widths:{1:85,2:25,3:25},wrapCols:[1],minW:{}},'Analisis Bulanan AR');
  blocks.slice(1).forEach(function(b){sh.getRange(b.r,1,b.rows.length,3).mergeAcross().setWrap(true).setHorizontalAlignment('left').setVerticalAlignment('middle');sh.autoResizeRows(b.r,b.rows.length);});
  sh.setHiddenGridlines(true); sh.setFrozenRows(5);
}
// Snapshot otomatis dibuat setelah bulan itu tutup buku (tanggal 3 bulan berikutnya, jadwal harian 06.00).
function arMonthlyDue_(month) { var st=arPeriodState_(); return !!st.tutup && st.tutup>=arMonthEnd_(month); }
/** refresh setelah koreksi berizin di periode tertutup: snapshot bulan terdampak yang sudah ada direvisi (arsip lama tetap) */
function arRefreshClosedMonths_(dates, alasan) {
  var st=arPeriodState_(),done=[],warn=[],seen={};
  (dates||[]).forEach(function(d){
    d=String(d||'').slice(0,10); if(!arValidDate_(d)||!st.tutup||d>st.tutup)return; var m=d.slice(0,7); if(seen[m])return; seen[m]=1;
    if(!arMonthlyRows_().some(function(r){return r[1]===m;}))return;
    try{var r=arCreateMonthly_(m,true,'Koreksi periode tertutup — '+String(alasan||'').slice(0,300));done.push(r.id);}catch(e){warn.push('Snapshot '+m+' not revised: '+e.message);}
  });
  return {ids:done,warnings:warn};
}
function arMonthlyAuto_(){if(!sheet_('Arsip Analisis AR'))return;var month=ENGINE.prevMonthEnd(arToday_()).slice(0,7);if(!arMonthlyDue_(month))return;try{arCreateMonthly_(month,false,'');arProps_().setProperty('MONTHLY_ERROR','');}catch(e){arProps_().setProperty('MONTHLY_ERROR',arNow_()+' '+e.message);var sh=sheet_('Analisis Bulanan AR');if(sh)sh.getRange('A3').setValue('Analisis otomatis belum berhasil: '+e.message);}}
function arMonthlyMenu(){arRequireMaker_();var ui=SpreadsheetApp.getUi(),mo=ENGINE.prevMonthEnd(arToday_()).slice(0,7);if(!arPeriodState_().tutup||arPeriodState_().tutup<arMonthEnd_(mo)){if(ui.alert('Periode belum ditutup','Bulan '+mo+' belum ditutup (PERIODE_DITUTUP_SAMPAI). Snapshot sekarang bisa belum memuat penerimaan akhir bulan yang terlambat diinput. Tetap buat?',ui.ButtonSet.OK_CANCEL)!==ui.Button.OK)return;}var r=arCreateMonthly_(ENGINE.prevMonthEnd(arToday_()).slice(0,7),false,'');SpreadsheetApp.getUi().alert('Analisis tersedia: '+r.id);}
function arMonthlyRevisionMenu(){arRequireMaker_();var ui=SpreadsheetApp.getUi(),m=ui.prompt('Revisi snapshot','Bulan yyyy-mm (bulan yang sudah selesai)',ui.ButtonSet.OK_CANCEL);if(m.getSelectedButton()!==ui.Button.OK)return;var a=ui.prompt('Alasan revisi','Contoh: koreksi bukti potong sudah diverifikasi Akuntansi.',ui.ButtonSet.OK_CANCEL);if(a.getSelectedButton()!==ui.Button.OK)return;var r=arCreateMonthly_(m.getResponseText().trim(),true,a.getResponseText());ui.alert('Tersimpan '+r.id);}

// ---------------- Installation: backup succeeds before schema / data formatting changes.
function applyV28() {
  var active=SpreadsheetApp.getActive();if(!active||!active.getSheetByName('Monitoring Invoice'))throw new Error('Jalankan dari spreadsheet utama AR.');
  AR28_SS_=active;arRequireOwner_();
  var lock=arLock_();lock.waitLock(28000);
  try {
    var dp=PropertiesService.getScriptProperties(),old=dp.getProperty('AR_SOURCE_ID');
    if(old&&old!==active.getId())throw new Error('Proyek script terikat ke file sumber lain. Periksa AR_SOURCE_ID sebelum instalasi.');
    var stamp=arNow_().replace(/[: ]/g,'-'),backup=[];
    [active.getId()].concat(['FILE_PE_ID','FILE_AKUNTANSI_ID'].map(function(k){var x=paramKV_(k);return x&&x.val;}).filter(Boolean)).forEach(function(id){var f=DriveApp.getFileById(id),b=f.makeCopy(f.getName()+' — BACKUP sebelum v2.8 '+stamp);backup.push({source:id,backup:b.getId(),url:b.getUrl()});});
    dp.setProperty('AR28_BACKUP_'+stamp,JSON.stringify(backup));
    dp.setProperty('AR_SOURCE_ID',active.getId());
    var legacy=PropertiesService.getDocumentProperties();if(legacy){var lp=legacy.getProperties();Object.keys(lp).forEach(function(k){if(dp.getProperty('AR28_'+k)===null)dp.setProperty('AR28_'+k,lp[k]);});}
    ensureSchema_(sheet_('Log Penerimaan'),ENGINE.LOG,null,4);
    ['Rekonsiliasi Saldo','Analisis Bulanan AR'].forEach(function(n){var sh=sheetIn_(active,n);sh.setTabColor('#137C8B');});
    var arch=sheetIn_(active,'Arsip Analisis AR');
    if(!arch.getLastRow())arch.getRange(1,1,1,12).setValues([['ID SNAPSHOT','BULAN','REVISI','CUTOFF','DIBUAT','OLEH','SIDIK','ALASAN REVISI','METRIK JSON','ANALISIS ATURAN','NARASI AI','STATUS AI']]);
    var pr=arch.getProtections(SpreadsheetApp.ProtectionType.SHEET).filter(function(p){return p.getDescription()==='AR CSU v2.8 — arsip analisis';})[0]||arch.protect().setDescription('AR CSU v2.8 — arsip analisis');pr.removeEditors(pr.getEditors());pr.addEditors([email_()].concat(arMakerEmails_()).filter(Boolean));if(pr.canDomainEdit())pr.setDomainEdit(false);
    arOrderSheets_(active);arFormatSourceSheets_(active);
    arInstallTriggers_(active);
    secret_();rebuildAll();
    arProps_().setProperty('V28_DONE','1');
    // Derived files and the first monthly snapshot run separately to avoid the execution limit.
    SpreadsheetApp.getUi().alert('Pembaruan v2.8 terpasang.\nBackup:\n'+backup.map(function(b){return b.url;}).join('\n')+'\n\nLanjutkan menu Aktifkan pilihan tanggal P&E, lalu Perbarui file Akuntansi & P&E, dan Buat / lihat analisis bulan lalu (satu per satu). Deploy versi web baru. Saldo pelanggan tidak dinolkan otomatis; cocokkan rincian PPh pada Rekonsiliasi Saldo.');
  }finally{lock.releaseLock();}
}
function apiResolvePayment(requestId) {
  var a=arRequireMaker_();if(!/^[A-Za-z0-9_-]{12,100}$/.test(requestId||''))throw new Error('ID tidak valid.');
  var l=arLock_();l.waitLock(28000);
  try {
    var rows=readSchema_(sheet_('Log Penerimaan'),ENGINE.LOG),ri=ENGINE.colIndex(ENGINE.LOG,'request_id'),ui=ENGINE.colIndex(ENGINE.LOG,'request_user'),found=rows.filter(function(r){return r[ri]===requestId;});
    if(found.some(function(r){return r[ui]!==a.email;}))throw new Error('Permintaan ini milik pengguna lain.');
    if(found.length)return {saved:true,count:found.length};
    // Cancel outstanding writes with this token under the same lock; a delayed RPC cannot commit later.
    arProps_().setProperty('VOID_'+requestId,a.email+'|'+arToday_());
    return {saved:false,canceled:true};
  }finally{l.releaseLock();}
}

// ---------------- Trigger: tanpa identitas pengedit; pembaruan berat ditandai lalu dikerjakan satu per satu.
var AR_DIRTY_KEY_ = 'AR_REBUILD_DIRTY';
/** benar hanya bila dipanggil oleh trigger terpasang proyek ini (event google.script.run tidak memiliki triggerUid yang terdaftar) */
function arFromTrigger_(e) {
  var uid = e && e.triggerUid ? String(e.triggerUid) : '';
  if (!uid) return false;
  try { return ScriptApp.getProjectTriggers().some(function(t){return String(t.getUniqueId())===uid;}); } catch (x) { return false; }
}
function arInstallTriggers_(ss) {
  var managed=['onEditInstalled','dailyRebuild','syncTurunanAuto','rebuildIfDirty','onChangeInstalled'];
  ScriptApp.getProjectTriggers().forEach(function(t){if(managed.indexOf(t.getHandlerFunction())>=0)ScriptApp.deleteTrigger(t);});
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('dailyRebuild').timeBased().everyDays(1).atHour(6).inTimezone(TZ).create();
  ScriptApp.newTrigger('syncTurunanAuto').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('rebuildIfDirty').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('onChangeInstalled').forSpreadsheet(ss).onChange().create();
}
function arMarkDirtyQuiet_() { PropertiesService.getScriptProperties().setProperty(AR_DIRTY_KEY_, Date.now() + '-' + Math.random().toString(36).slice(2, 8)); }
function arMarkDirty_() { PropertiesService.getScriptProperties().setProperty(AR_DIRTY_KEY_, Date.now() + '-' + Math.random().toString(36).slice(2, 8)); arBootBust_(); }
/** kerjakan bila ditandai; bila lock dipegang proses lain, tanda dibiarkan untuk jadwal 5 menit (tidak ada "Lock timeout" bagi pengedit) */
function arRebuildIfDirty_(waitMs, quietMs) {
  var sp = PropertiesService.getScriptProperties();
  var t0 = sp.getProperty(AR_DIRTY_KEY_); if (!t0) return false;
  // v2.9.2: jadwal 5 menit menunggu 90 detik tenang setelah penyimpanan terakhir (simpan beruntun tidak antre di belakang pembaruan laporan)
  if (quietMs && Date.now() - (+String(t0).split('-')[0] || 0) < quietMs) return false;
  // v2.10: rebuildAll_ memegang kunci utama hanya saat membaca & menghitung (fase 1)
  var t = sp.getProperty(AR_DIRTY_KEY_); if (!t) return false;
  var r = rebuildAll_({ format: false }); if (r && r.deferred) return false;
  if (sp.getProperty(AR_DIRTY_KEY_) === t) sp.deleteProperty(AR_DIRTY_KEY_); // edit selama pembaruan → tanda baru tetap ada
  return true;
}
function arEditRebuild_() { arMarkDirty_(); arRebuildIfDirty_(2000); }

// ---------------- Notifikasi email: bukti keputusan di luar spreadsheet & proyek Apps Script.
function arNotify_(subject, lines) {
  var P = arParameters_(), to = P.users.filter(function(u){return /^(PENYETUJU|KOORDINATOR)/.test(u.peran)&&u.email;}).map(function(u){return u.email;});
  String(P.NOTIF_PERSETUJUAN_CC || '').split(/[,;\s]+/).forEach(function(x){ x=x.trim().toLowerCase(); if(/^[^@\s]+@[^@\s]+$/.test(x)) to.push(x); });
  to = to.filter(function(v,i,a){return a.indexOf(v)===i;});
  if (!to.length) return 'Email notifikasi tidak dikirim: email PENYETUJU belum diisi di Parameter.';
  try {
    MailApp.sendEmail({ to: to.join(','), subject: '[AR CSU] ' + subject,
      body: lines.join('\n') + '\n\n— Email otomatis Sistem AR CSU (' + arNow_() + ' WIB). Simpan email ini: ini bukti di luar sistem. Bila Log Persetujuan berbeda dengan email ini, yang berlaku adalah email ini dan perbedaan harus diperiksa.' });
    return '';
  } catch (e) { return 'Email notification failed: ' + e.message; }
}
function arNotifyDecision_(n) {
  if (!n || !n.r) return '';
  var r = n.r;
  return arNotify_(r.status + ' — ' + (ENGINE.labelTampil(r.label) || ENGINE.jenisTampil(r.jenis) + ' ' + r.ref), [
    'Keputusan  : ' + r.status + (n.dl ? ' (DELEGASI a.n. ' + n.dl.atas + ')' : ''),
    'ID         : ' + r.id, 'Jenis      : ' + ENGINE.jenisTampil(r.jenis), 'Referensi  : ' + r.ref, 'Label      : ' + (ENGINE.labelTampil(r.label) || '-'),
    'Nilai      : Rp ' + ENGINE.fmtRp(Number(r.nilai) || 0),
    'Diajukan   : ' + r.oleh + ' · ' + r.waktu,
    'Diputuskan : ' + (n.nama || n.me) + ' <' + n.me + '> · ' + r.putus_waktu + ' WIB',
    'Sidik data : ' + r.sidik, 'Kode verif.: ' + r.kode, 'Catatan    : ' + (r.catatan || '-')]);
}

// ---------------- Tutup periode: transaksi bertanggal ≤ PERIODE_DITUTUP_SAMPAI ditolak,
// kecuali Section Head membuka koreksi sementara (aplikasi) DAN pembuat menulis alasan. Setiap koreksi dikirim ke email Section Head.
function arPeriodState_(P) {
  P = P || arParameters_();
  var t = ENGINE.periodeTutup(P, arToday_()), k = String(P.PERIODE_KOREKSI_SAMPAI || '');
  return { tutup: arValidDate_(t) ? t : '', koreksi: arValidDate_(k) && k >= arToday_() ? k : '', oleh: String(P.PERIODE_KOREKSI_OLEH || ''), alasan: String(P.PERIODE_KOREKSI_ALASAN || '') };
}
/** '' bila semua tanggal di periode terbuka; tanda koreksi bila diizinkan; selain itu error berkode PERIODE_TERTUTUP / PERIODE_TERTUTUP_ALASAN */
function arCheckPeriod_(dates, alasan, what) {
  var st = arPeriodState_(), hit = (dates || []).filter(function(d){return st.tutup && d && String(d) <= st.tutup;}).sort();
  if (!hit.length) return '';
  if (!st.koreksi) throw new Error('PERIODE_TERTUTUP: ' + what + ' bertanggal ' + hit[0] + ' masuk periode yang sudah ditutup (s.d. ' + st.tutup + '). Minta Section Head membuka izin koreksi sementara di aplikasi (Persetujuan).');
  if (String(alasan || '').trim().length < 10) throw new Error('PERIODE_TERTUTUP_ALASAN: ' + what + ' bertanggal ' + hit[0] + ' masuk periode yang sudah ditutup (s.d. ' + st.tutup + '). Isi alasan koreksi minimal 10 karakter.');
  return '[KOREKSI PERIODE TERTUTUP s.d. ' + st.tutup + ' · izin ' + st.oleh + ' s.d. ' + st.koreksi + ' · ' + String(alasan).trim().replace(/[\[\]]/g, '') + ']';
}
/** aplikasi: tutup (PEMBUAT/PENYETUJU, hanya maju) · buka koreksi / cabut (hanya PENYETUJU, bukan delegasi) */
function apiPeriode(action, tanggal, alasan) {
  var a = arRequireAccess_(), lock = arLock_(), st, msg;
  lock.waitLock(28000);
  try {
    st = arPeriodState_();
    if (action === 'tutup') {
      if (!a.maker && !a.approver) throw new Error('Tidak berwenang menutup periode.');
      if (!arValidDate_(tanggal) || tanggal >= arToday_()) throw new Error('Tanggal tutup harus tanggal yang sudah lewat.');
      if (st.tutup && tanggal <= st.tutup) throw new Error('Periode sudah ditutup s.d. ' + st.tutup + ' (closed automatically on day ' + ((paramKV_('TUTUP_BUKU_TANGGAL') || {}).val || 3) + ' of each month at 00:00). The period cannot be moved back; use a Section Head correction permit.');
      setParamKV_('PERIODE_DITUTUP_SAMPAI', tanggal, 'Transaksi bertanggal s.d. tanggal ini ditolak (tutup buku)');
      msg = ['Periode ditutup s.d. ' + tanggal + ' oleh ' + a.email + '.'];
    } else if (action === 'buka' || action === 'cabut') {
      if (!a.approver || a.coord) throw new Error('Hanya Section Head (PENYETUJU) yang bisa membuka koreksi periode tertutup.');
      if (action === 'buka') {
        var maxD = ENGINE.addDays(arToday_(), 7);
        if (!st.tutup) throw new Error('Belum ada periode yang ditutup.');
        if (!arValidDate_(tanggal) || tanggal < arToday_() || tanggal > maxD) throw new Error('Izin koreksi paling lama 7 hari (s.d. ' + maxD + ').');
        if (String(alasan || '').trim().length < 10) throw new Error('Isi alasan membuka koreksi (min. 10 karakter).');
        setParamKV_('PERIODE_KOREKSI_SAMPAI', tanggal, 'Izin koreksi transaksi di periode tertutup (diatur Section Head di aplikasi)');
        setParamKV_('PERIODE_KOREKSI_OLEH', a.email, 'Pemberi izin koreksi periode');
        setParamKV_('PERIODE_KOREKSI_ALASAN', String(alasan).trim(), 'Alasan izin koreksi periode');
        msg = ['Koreksi periode tertutup (s.d. ' + st.tutup + ') DIBUKA oleh ' + a.email + ' sampai ' + tanggal + '.', 'Alasan: ' + String(alasan).trim()];
      } else { setParamKV_('PERIODE_KOREKSI_SAMPAI', '', 'Izin koreksi transaksi di periode tertutup (diatur Section Head di aplikasi)'); msg = ['Izin koreksi periode tertutup DICABUT oleh ' + a.email + '.']; }
    } else throw new Error('Tindakan periode tidak dikenal.');
  } finally { lock.releaseLock(); }
  var w = arNotify_('Periode — ' + msg[0], msg);
  return plain_({ ok: true, periode: arPeriodState_(), warnings: w ? [w] : [] });
}
function arTutupPeriodeMenu() {
  arRequireAccess_();
  var ui = SpreadsheetApp.getUi(), st = arPeriodState_(), def = ENGINE.prevMonthEnd(arToday_());
  var q = ui.prompt('Tutup periode', 'Sekarang ditutup s.d.: ' + (st.tutup || '(belum ada)') + '\n\nTanggal tutup (yyyy-mm-dd), biasanya akhir bulan yang sudah dilaporkan ke pusat / LK ditutup. Contoh: ' + def + '\nSetelah ditutup, invoice & penerimaan bertanggal s.d. tanggal itu ditolak kecuali Section Head membuka koreksi di aplikasi.', ui.ButtonSet.OK_CANCEL);
  if (q.getSelectedButton() !== ui.Button.OK) return;
  var r = apiPeriode('tutup', String(q.getResponseText() || '').trim());
  ui.alert('Periode ditutup s.d. ' + r.periode.tutup + (r.warnings.length ? '\n\n' + r.warnings.join('\n') : ''));
}

// ---------------- Angka invoice dihitung ulang di server dari isian form + Master Proyek; aplikasi tidak dipercaya begitu saja.
function arCheckInvoiceNumbers_(p, nomor) {
  if (!p || !p.form) throw new Error('Data form invoice tidak ada. Simpan dari aplikasi.');
  var b = ENGINE.bootstrap(computeLight_(), email_()), pr = b.proyek.filter(function(x){return x.npp===p.npp;})[0];
  if (!pr) throw new Error('NPP ' + p.npp + ' tidak ditemukan di Master Proyek.');
  if (String(p.form.jenis || '') !== String(p.jenis || '') || (p.form.npp && String(p.form.npp) !== String(p.npp))) throw new Error('Isian form tidak sesuai data invoice. Muat ulang aplikasi.');
  var ex = b.invoices.filter(function(i){return ENGINE.normInv(i.nomor)===nomor;})[0];
  var c = ENGINE.calcInvoice(ENGINE.invoiceInput(pr, Object.assign({}, p.form, { tgl: p.tgl, jenis: p.jenis }), ex ? ex.umk : 0, nomor));
  var want = { bruto: c.bruto, umk: c.umk || 0, retensi: c.retensi || 0, dpp: c.dppFaktur || c.dpp, ppn: c.ppn, tagih: c.bayar }, beda = [];
  Object.keys(want).forEach(function(k) { if (Math.abs((Number(p[k]) || 0) - (Number(want[k]) || 0)) > 1) beda.push(k.toUpperCase() + ' in app Rp ' + ENGINE.fmtRp(Number(p[k]) || 0) + ' ≠ server Rp ' + ENGINE.fmtRp(Number(want[k]) || 0)); });
  if (beda.length) throw new Error('Nilai invoice berbeda dengan perhitungan server (' + beda.join('; ') + '). Project data or the remaining down payment may have changed — reload the app and check again.');
  if (p.jenis === 'RETENSI' && (pr.template === 'IKK' || pr.template === 'WIKA-HARBOUR' || pr.template === 'KIDOH') && Number(pr.ret_pct) > 0 && want.ppn > 0 && !String((p.form || {}).ppnRetensiAlasan || '').trim())
    throw new Error('Pencairan retensi proyek ' + p.npp + ' (posisi retensi AKHIR, template ' + pr.template + ') dikenai PPN, padahal PPN retensi sudah ditagih di invoice progres. Matikan pilihan PPN, atau isi dasar tertulis dari Pajak / Akuntansi di kolom bawahnya.');
  // atribut pajak & template selalu dari Master Proyek
  p.template = pr.template; p.tarif = pr.tarif; p.dasar = pr.dasar_pph; p.retpos = c.retPos || 'TIDAK ADA';
  ['bruto','umk','retensi','dpp','ppn'].forEach(function(k){ p[k] = Number(want[k]) || 0; }); p.tagih = Number(want.tagih) || 0;
  p.dpp_adj = c.dppAdj || ''; // v2.15.1 adjustment DPP ikut tersimpan dari form (tidak hilang saat revisi)
}

// ---------------- Script Properties dibatasi ±500 KB: hapus data turunan yang sudah tidak dipakai (aman dijalankan berulang).
function arPropsCleanup_() {
  var sp = PropertiesService.getScriptProperties(), all = sp.getProperties(), today = arToday_(), out = { hapus: 0, bytes: 0 };
  var pe = (paramKV_('FILE_PE_ID') || {}).val || '', voidLimit = ENGINE.addDays(today, -7), draftLimit = ENGINE.addDays(today, -186).slice(0, 7);
  Object.keys(all).forEach(function(k) {
    var v = String(all[k]), m, del = false;
    if ((m = k.match(/^AR28_VOID_/))) { var d = v.split('|')[1]; del = !d || d < voidLimit; } // token batal lama: RPC tertunda tidak mungkin masih berjalan
    else if (/^AR28_(?:W_)?PE28_/.test(k)) del = !!pe && k.indexOf('AR28_PE28_' + pe + '_') !== 0 && k.indexOf('AR28_W_PE28_' + pe + '_') !== 0; // digest / lebar kolom file P&E lama (ID Drive bisa memuat "_")
    else if ((m = k.match(/^AR28_VALDRAFT_(\d{4}-\d{2})/))) del = m[1] < draftLimit;           // draf usulan validasi > 6 bulan
    else if ((m = k.match(/^AR28_RAPLAN_(\d{4}-\d{2})/))) del = m[1] < draftLimit;            // v2.9: draf Rencana Termin > 6 bulan
    if (del) { sp.deleteProperty(k); out.hapus++; } else out.bytes += k.length + v.length;
  });
  // salinan lama di Document Properties yang sudah ada di Script Properties
  try { var dp = PropertiesService.getDocumentProperties(); if (dp) { var dAll = dp.getProperties(); Object.keys(dAll).forEach(function(k) { if (sp.getProperty('AR28_' + k) !== null || /^(VOID_|PE28_|W_PE28_)/.test(k)) { dp.deleteProperty(k); out.hapus++; } }); } } catch (e) {}
  arProps_().setProperty('PROPS_BYTES', String(out.bytes));
  return out;
}

/** pengajuan / keputusan yang mengubah data periode tertutup (pembatalan invoice, lembar validasi) hanya boleh saat izin koreksi aktif */
function arPeriodDateOf_(kind, d) {
  if (kind === 'BATAL') return d && d.inv ? String(d.inv.tgl || '') : '';
  if (kind === 'REVP') return d && d.tgl ? String(d.tgl) : '';
  if (kind === 'VAL' || kind === 'VALX') return /^\d{4}-\d{2}$/.test(String(d && d.ref || '')) ? arMonthEnd_(String(d.ref)) : '';
  return '';
}
function arGuardClosed_(kind, d, what) {
  var t = arPeriodDateOf_(kind, d), st = arPeriodState_();
  if (!t || !st.tutup || t > st.tutup) return '';
  if (!st.koreksi) throw new Error(what + ' menyangkut periode yang sudah ditutup (s.d. ' + st.tutup + '). Setelah tutup buku, data periode itu tidak bisa diubah / dibatalkan kecuali Section Head membuka izin koreksi.');
  return t;
}

// ---------------- Jejak edit langsung: invoice & penerimaan seharusnya dicatat lewat aplikasi.
// Tulisan aplikasi (setValues) tidak memicu onEdit, jadi setiap event di kolom terkontrol = ketikan / tempel manual di sheet.
var AR_AUDIT_SHEET_ = 'Jejak Edit Langsung';
var AR_AUDIT_FREE_ = { 'Log Penerimaan': ['ket', 'sap_doc', 'bupot'] }; // kolom yang memang boleh diisi di sheet
function arAuditControlled_(name, c) {
  if (name === 'Log Penerimaan') return (AR_AUDIT_FREE_[name].indexOf(c[0]) < 0 && colType_(c) !== 'auto') || ['idp'].indexOf(c[0]) >= 0;
  return colType_(c) === 'app'; // Monitoring Invoice: angka & identitas invoice dari aplikasi; kolom manual (submit, faktur, BA, …) bebas
}
function arAuditSheet_() {
  var ss = arSpreadsheet_(), sh = ss.getSheetByName(AR_AUDIT_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(AR_AUDIT_SHEET_);
    sh.getRange(1, 1, 1, 10).setValues([['WAKTU', 'PENGEDIT', 'SHEET', 'SEL', 'BARIS (ID / NOMOR)', 'KOLOM', 'NILAI LAMA', 'NILAI BARU', 'CATATAN', 'DITINJAU (ISI SECTION HEAD)']])
      .setFontWeight('bold').setBackground(C.navy).setFontColor('#FFFFFF');
    sh.setFrozenRows(1); sh.setTabColor('#C00000');
  }
  return sh;
}
function arAuditLog_(rows, subject) {
  if (!rows.length) return;
  var sh = arAuditSheet_();
  roomFor_(sh, sh.getLastRow() + rows.length);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 10).setNumberFormat('@').setValues(rows.map(function(r){ return r.map(function(v){ return arSafeCell_(String(v === null || v === undefined ? '' : v)); }); }));
  arNotify_(subject, ['Perubahan berikut dibuat langsung di spreadsheet, tidak melalui aplikasi (tanpa validasi, tanpa tutup periode):', ''].concat(rows.slice(0, 40).map(function(r) {
    return '• ' + r[2] + ' ' + r[3] + ' · ' + r[4] + ' · ' + r[5] + ': "' + r[6] + '" → "' + r[7] + '"' + (r[8] ? ' · ' + r[8] : '') + ' · oleh ' + r[1];
  })).concat(rows.length > 40 ? ['… dan ' + (rows.length - 40) + ' perubahan lain (lihat sheet ' + AR_AUDIT_SHEET_ + ')'] : []));
}
function arEditor_(e) { var m = ''; try { m = e && e.user && e.user.getEmail ? e.user.getEmail() : ''; } catch (x) {} if (!m) m = email_(); return m || '(tidak terbaca — akun Gmail pribadi)'; }
/** dipanggil onEditInstalled untuk Monitoring Invoice / Log Penerimaan */
function arAuditEdit_(e, sh, name) {
  var schema = name === 'Log Penerimaan' ? ENGINE.LOG : ENGINE.REG, map = colMap_(sh, schema, schema === ENGINE.REG ? ENGINE.REG_ALIAS : null), byCol = {};
  schema.cols.forEach(function(c) { if (map[c[0]] && arAuditControlled_(name, c)) byCol[map[c[0]]] = c; });
  var r0 = Math.max(e.range.getRow(), schema.firstRow), r1 = e.range.getLastRow(), c0 = e.range.getColumn(), c1 = e.range.getLastColumn();
  if (r1 < r0) return;
  var hit = []; for (var c = c0; c <= c1; c++) if (byCol[c]) hit.push(c);
  if (!hit.length) return;
  var single = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1, keyCol = map[name === 'Log Penerimaan' ? 'idp' : 'nomor'], tglCol = map.tgl;
  var n = Math.min(r1 - r0 + 1, 200), keys = keyCol ? sh.getRange(r0, keyCol, n, 1).getDisplayValues() : [], tgls = tglCol ? sh.getRange(r0, tglCol, n, 1).getValues() : [];
  var vals = sh.getRange(r0, c0, n, c1 - c0 + 1).getDisplayValues(), st = arPeriodState_(), who = arEditor_(e), now = arNow_(), out = [];
  for (var i = 0; i < n; i++) hit.forEach(function(c) {
    var t = tgls[i] ? (isDate_(tgls[i][0]) ? dstr_(tgls[i][0]) : String(tgls[i][0] || '')) : '';
    var note = st.tutup && t && t <= st.tutup ? 'PERIODE TERTUTUP s.d. ' + st.tutup : '';
    out.push([now, who, name, sh.getRange(r0 + i, c).getA1Notation(), keys[i] ? keys[i][0] : '', byCol[c][1], single ? (e.oldValue === undefined ? '' : e.oldValue) : '(beberapa sel)', vals[i][c - c0], note, '']);
  });
  arAuditLog_(out, 'Edit langsung di sheet ' + name + ' (' + out.length + ' sel)');
}
/** baris yang hilang (dihapus / ID diubah) dibandingkan pembaruan sebelumnya — dipanggil rebuildAll_.
 *  Daftar ID disimpan di sheet tersembunyi (Script Properties dibatasi 9 KB per nilai); ditulis hanya bila berubah. */
function arAuditCounts_(input, opt) {
  var ixI = ENGINE.colIndex(ENGINE.LOG, 'idp'), ixN = ENGINE.colIndex(ENGINE.REG, 'nomor'), pr = arProps_(), ss = arSpreadsheet_();
  var now = { LOG: [], REG: [] }, seen = {};
  var man = ENGINE.LOG.cols.map(function(c, i) { return c[2] === 'manual' ? i : -1; }).filter(function(i) { return i >= 0; });
  (input.log || []).forEach(function(r) {
    if (!man.some(function(i) { return r[i] !== '' && r[i] !== null && r[i] !== undefined; })) return; // baris kosong (hanya sisa ID otomatis) bukan data
    var k = String(r[ixI] || '').trim(); if (k && !seen['L' + k]) { seen['L' + k] = 1; now.LOG.push(k); } });
  (input.register || []).forEach(function(r) { var k = ENGINE.normInv(String(r[ixN] || '').trim()); if (k && !seen['R' + k]) { seen['R' + k] = 1; now.REG.push(k); } });
  var dig = arDigest_(JSON.stringify(now));
  if (pr.getProperty('AUDIT_IDS_DIGEST') === dig) return;
  var sh = ss.getSheetByName('_Jejak ID');
  if (!sh) { sh = ss.insertSheet('_Jejak ID'); sh.getRange(1, 1, 1, 2).setValues([['ID PENERIMAAN', 'NOMOR INVOICE']]); sh.hideSheet(); }
  var prev = { LOG: [], REG: [] }, last = sh.getLastRow(), had = !!pr.getProperty('AUDIT_IDS_DIGEST');
  if (last > 1) sh.getRange(2, 1, last - 1, 2).getValues().forEach(function(r) { if (r[0]) prev.LOG.push(String(r[0])); if (r[1]) prev.REG.push(String(r[1])); });
  var out = [], ts = arNow_();
  if (had && !(opt && opt.silent)) [['LOG', 'Log Penerimaan'], ['REG', 'Monitoring Invoice']].forEach(function(x) {
    var cur = {}; now[x[0]].forEach(function(k) { cur[k] = 1; });
    prev[x[0]].forEach(function(k) { if (!cur[k]) out.push([ts, '(terdeteksi saat pembaruan)', x[1], '', k, 'BARIS', k, '(hilang / dihapus / ID diubah)', 'BARIS HILANG', '']); });
  });
  var n = Math.max(now.LOG.length, now.REG.length, 1), grid = [];
  for (var i = 0; i < n; i++) grid.push([now.LOG[i] || '', now.REG[i] || '']);
  if (last > 1) sh.getRange(2, 1, last - 1, 2).clearContent();
  sh.getRange(2, 1, n, 2).setNumberFormat('@').setValues(grid);
  pr.setProperty('AUDIT_IDS_DIGEST', dig);
  if (out.length) arAuditLog_(out, 'Baris hilang dari ' + out.map(function(r){return r[2];}).filter(function(v,i,a){return a.indexOf(v)===i;}).join(' & ') + ' (' + out.length + ')');
}


// =====================================================================  ARSIP PROYEK LAMA (AKTIF = ARSIP)
/* Baris invoice, penerimaan & tagbrut proyek ARSIP (selesai & lunas sebelum sistem dipakai) dipindah ke sheet "Arsip Data Lama"
 * (bukan disembunyikan: baris tersembunyi rawan tertimpa saat tempel / tarik isi). Kolom: ASAL SHEET · NPP · KUNCI · DIPINDAH · isi baris asal. */
var AR_ARSIP_SHEET_ = 'Arsip Data Lama', AR_ARSIP_META_ = 4, AR_ARSIP_FIRST_ = 5;
function arArsipSheet_(ss) {
  var sh = ss.getSheetByName(AR_ARSIP_SHEET_);
  if (sh) return sh;
  sh = ss.insertSheet(AR_ARSIP_SHEET_);
  sh.getRange('A1').setValue('ARSIP DATA LAMA — proyek AKTIF = ARSIP (selesai & lunas sebelum sistem dipakai)').setFontSize(13).setFontWeight('bold').setFontColor(C.navy);
  sh.getRange('A2').setValue('Hanya baca. Diabaikan seluruh perhitungan. Kembalikan lewat menu AR CSU ▸ Kembalikan proyek dari arsip…');
  sh.getRange(4, 1, 1, 5).setValues([['ASAL SHEET', 'NPP', 'KUNCI', 'DIPINDAH (WAKTU · OLEH)', 'ISI BARIS ASAL (kolom A dst.) →']]).setFontWeight('bold').setBackground(C.navy).setFontColor('#FFFFFF');
  sh.setFrozenRows(4); sh.setTabColor('#7F7F7F');
  try { sh.protect().setDescription('Arsip data lama — hanya baca').setWarningOnly(true); } catch (e) {}
  return sh;
}
/** kunci baris arsip (dipakai ENGINE agar memorial lama tidak dibatalkan) */
function readArsipKeys_() {
  var sh = arSpreadsheet_().getSheetByName(AR_ARSIP_SHEET_);
  if (!sh || sh.getLastRow() < AR_ARSIP_FIRST_) return [];
  return sh.getRange(AR_ARSIP_FIRST_, 3, sh.getLastRow() - AR_ARSIP_FIRST_ + 1, 1).getValues().map(function(r) { return String(r[0] || ''); }).filter(function(k) { return /^(INV|TRM)\|/.test(k); });
}
/** sisa tagihan proyek ARSIP bila proyek dihitung seperti biasa (pengaman sebelum dipindah) */
function arArsipSisa_(input, npps) {
  var x = JSON.parse(JSON.stringify(input)), ia = ENGINE.colIndex(ENGINE.MPRO, 'aktif'), ip = ENGINE.colIndex(ENGINE.MPRO, 'npp'), out = {};
  x.proyek.forEach(function(r) { if (npps.indexOf(String(r[ip]).trim()) >= 0) r[ia] = 'YA'; });
  x.light = true;
  ENGINE.compute(x).ctx.invs.forEach(function(i) {
    if (npps.indexOf(i.npp) < 0) return;
    var o = out[i.npp] || (out[i.npp] = { inv: 0, sisa: 0, terbuka: [] });
    o.inv++;
    if (!i._batal && !i._res.closed && i._res.sisa > 1) { o.sisa += i._res.sisa; o.terbuka.push(i.nomor.replace(/^KU\.02\.02\/WB-4C\./, '')); }
  });
  return out;
}
function arArsipPindahMenu() {
  var ui = SpreadsheetApp.getUi(), acc = arRequireAccess_();
  if (acc.delegate) throw new Error('Menu ini hanya untuk Pembuat / Section Head.');
  var ss = arSpreadsheet_(), input = readAll_(), res = ENGINE.compute(JSON.parse(JSON.stringify(Object.assign({}, input, { light: true })))), R = res.arsipRows, npps = R.npp;
  if (!npps.length) { ui.alert('Arsip data lama', 'Belum ada proyek dengan AKTIF = ARSIP di Master Proyek.', ui.ButtonSet.OK); return; }
  if (!R.reg.length && !R.log.length && !R.tag.length) { ui.alert('Arsip data lama', 'Semua baris proyek ARSIP (' + npps.join(', ') + ') sudah dipindah.', ui.ButtonSet.OK); return; }
  var sisa = arArsipSisa_(input, npps), warn = [];
  var lines = npps.map(function(n) { var p = res.ctx.M.arsip[n], o = sisa[n] || { inv: 0, sisa: 0, terbuka: [] };
    if (o.sisa > 1) warn.push('• ' + n + ': sisa Rp ' + ENGINE.fmtRp(o.sisa) + ' (' + o.terbuka.slice(0, 8).join(', ') + (o.terbuka.length > 8 ? ', …' : '') + ')');
    return '• ' + n + ' ' + p.pelanggan + ' — ' + o.inv + ' invoice'; });
  var msg = 'Baris berikut dipindah ke sheet "' + AR_ARSIP_SHEET_ + '" lalu dihapus dari sheet kerja:\n\n' + lines.join('\n') +
    '\n\nMonitoring Invoice: ' + R.reg.length + ' baris · Log Penerimaan: ' + R.log.length + ' baris · Input Tagbrut: ' + R.tag.length + ' baris.' +
    '\nData tidak hilang (bisa dikembalikan), tercatat di ' + AR_AUDIT_SHEET_ + ' dan dikirim ke email Section Head. Lanjutkan?';
  if (ui.alert('Pindahkan proyek ARSIP', msg, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  if (warn.length) {
    var r2 = ui.prompt('⚠ Masih ada sisa menurut data', 'Bila proyek dihitung biasa, data menunjukkan sisa tagihan:\n\n' + warn.join('\n') +
      '\n\nBisa karena data lama tidak lengkap. Bila Anda yakin proyek sudah lunas, ketik PINDAHKAN untuk tetap memindahkan.', ui.ButtonSet.OK_CANCEL);
    if (r2.getSelectedButton() !== ui.Button.OK || String(r2.getResponseText()).trim().toUpperCase() !== 'PINDAHKAN') { ui.alert('Dibatalkan. Tidak ada data yang dipindah.'); return; }
  }
  var lock = arLock_(), moved = []; lock.waitLock(28000);
  try {
    var ar = arArsipSheet_(ss), stamp = arNow_() + ' · ' + acc.email, out = [], aud = [];
    var regSh = ss.getSheetByName('Monitoring Invoice'), regMap = colMap_(regSh, ENGINE.REG, ENGINE.REG_ALIAS);
    var nppOf = {}; input.register.forEach(function(r) { var no = ENGINE.normInv(String(r[ENGINE.colIndex(ENGINE.REG, 'nomor')] || '')); if (no) nppOf[no] = String(r[ENGINE.colIndex(ENGINE.REG, 'npp')] || '').trim(); });
    // Monitoring Invoice & Log Penerimaan: seluruh baris dipindah lalu dihapus
    [['Monitoring Invoice', ENGINE.REG, R.reg], ['Log Penerimaan', ENGINE.LOG, R.log]].forEach(function(x) {
      var sh = ss.getSheetByName(x[0]); if (!sh || !x[2].length) return;
      var lc = sh.getLastColumn(), map = colMap_(sh, x[1], x[1] === ENGINE.REG ? ENGINE.REG_ALIAS : null), data = sh.getRange(1, 1, sh.getLastRow(), lc).getValues();
      out.push(['#JUDUL ' + x[0], '', '', stamp].concat(data[x[1].headerRow - 1]));
      x[2].forEach(function(r) {
        var v = data[r - 1], key, npp;
        if (x[1] === ENGINE.REG) { var no = String(v[map.nomor - 1] || '').trim(); key = 'INV|' + ENGINE.normInv(no); npp = String(v[map.npp - 1] || '').trim(); aud.push([arNow_(), acc.email, x[0], 'baris ' + r, no, 'BARIS', '', 'dipindah ke ' + AR_ARSIP_SHEET_, 'DIPINDAH KE ARSIP (proyek ARSIP)', '']); }
        else { var idp = String(v[map.idp - 1] || '').trim(), inv = String(v[map.inv - 1] || '').trim(); key = 'TRM|' + idp; npp = nppOf[ENGINE.normInv(inv)] || ''; aud.push([arNow_(), acc.email, x[0], 'baris ' + r, idp + ' (' + inv + ')', 'BARIS', '', 'dipindah ke ' + AR_ARSIP_SHEET_, 'DIPINDAH KE ARSIP (proyek ARSIP)', '']); }
        out.push([x[0], npp, key, stamp].concat(v));
      });
      moved.push([sh, x[2]]);
    });
    // Input Tagbrut: hanya kolom tagbrut yang dipindah & dikosongkan (sheet yang sama juga memuat catatan)
    var tsh = ss.getSheetByName(ENGINE.TAG.sheet);
    if (tsh && R.tag.length) {
      var tm = colMap_(tsh, ENGINE.TAG), tcols = ENGINE.TAG.cols.map(function(c) { return tm[c[0]]; }).filter(Boolean);
      out.push(['#JUDUL ' + ENGINE.TAG.sheet, '', '', stamp].concat(tcols.map(function(j) { return tsh.getRange(ENGINE.TAG.headerRow, j).getValue(); })));
      R.tag.forEach(function(r) {
        var v = tcols.map(function(j) { return tsh.getRange(r, j).getValue(); });
        out.push([ENGINE.TAG.sheet, String(tsh.getRange(r, tm.npp).getValue()).trim(), 'TAG|' + tcols.join(','), stamp].concat(v));
        tcols.forEach(function(j) { tsh.getRange(r, j).clearContent(); });
      });
    }
    var w = out.reduce(function(m, r) { return Math.max(m, r.length); }, 0), row0 = Math.max(ar.getLastRow() + 1, AR_ARSIP_FIRST_);
    if (ar.getMaxColumns() < w) ar.insertColumnsAfter(ar.getMaxColumns(), w - ar.getMaxColumns());
    roomFor_(ar, row0 + out.length - 1);
    ar.getRange(row0, 1, out.length, w).setValues(out.map(function(r) { while (r.length < w) r.push(''); return r; }));
    out.forEach(function(r, i) { if (/^#JUDUL/.test(r[0])) ar.getRange(row0 + i, 1, 1, w).setFontWeight('bold').setBackground(C.tot); });
    // hapus dari bawah ke atas, per rentang berurutan
    moved.forEach(function(m) {
      var rows = m[1].slice().sort(function(a, b) { return b - a; });
      for (var i = 0; i < rows.length;) { var j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++; m[0].deleteRows(rows[j], rows[i] - rows[j] + 1); i = j + 1; }
    });
    SpreadsheetApp.flush();
    arAuditCounts_(readAll_(), { silent: true });
    arAuditLog_(aud, 'Proyek ARSIP dipindah ke ' + AR_ARSIP_SHEET_ + ' (' + npps.join(', ') + ')');
  } finally { lock.releaseLock(); }
  rebuildAll_();
  ui.alert('Selesai', 'Baris proyek ARSIP sudah dipindah ke sheet "' + AR_ARSIP_SHEET_ + '" dan laporan sudah diperbarui.', ui.ButtonSet.OK);
}
function arArsipKembalikanMenu() {
  var ui = SpreadsheetApp.getUi(), acc = arRequireAccess_();
  if (acc.delegate) throw new Error('Menu ini hanya untuk Pembuat / Section Head.');
  var ss = arSpreadsheet_(), ar = ss.getSheetByName(AR_ARSIP_SHEET_);
  if (!ar || ar.getLastRow() < AR_ARSIP_FIRST_) { ui.alert('Sheet "' + AR_ARSIP_SHEET_ + '" masih kosong.'); return; }
  var r = ui.prompt('Kembalikan proyek dari arsip', 'Ketik NPP proyek yang dikembalikan (mis. 244C 0660 JT):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var npp = String(r.getResponseText()).trim().toUpperCase().replace(/\s+/g, ' ');
  var data = ar.getRange(AR_ARSIP_FIRST_, 1, ar.getLastRow() - AR_ARSIP_FIRST_ + 1, ar.getLastColumn()).getValues(), pick = [];
  data.forEach(function(v, i) { if (!/^#JUDUL/.test(String(v[0])) && String(v[1]).trim().toUpperCase() === npp) pick.push({ i: i, v: v }); });
  if (!pick.length) { ui.alert('Tidak ada baris arsip untuk NPP ' + npp + '.'); return; }
  if (ui.alert('Kembalikan ' + pick.length + ' baris', pick.length + ' baris NPP ' + npp + ' dikembalikan ke sheet asalnya (ditambahkan di bawah). Setelah itu ubah AKTIF proyek di Master Proyek menjadi YA atau SELESAI. Lanjutkan?', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  var lock = arLock_(); lock.waitLock(28000);
  try {
    var bySheet = {}; pick.forEach(function(p) { (bySheet[p.v[0]] = bySheet[p.v[0]] || []).push(p); });
    Object.keys(bySheet).forEach(function(name) {
      var sh = ss.getSheetByName(name); if (!sh) return;
      var L = bySheet[name];
      if (name === ENGINE.TAG.sheet) {
        L.forEach(function(p) {
          var cols = String(p.v[2]).replace(/^TAG\|/, '').split(',').map(Number), tm = colMap_(sh, ENGINE.TAG), npc = tm.npp, row = ENGINE.TAG.firstRow;
          var vals = sh.getRange(ENGINE.TAG.firstRow, npc, Math.max(sh.getLastRow() - ENGINE.TAG.firstRow + 1, 1), 1).getValues();
          while (row - ENGINE.TAG.firstRow < vals.length && String(vals[row - ENGINE.TAG.firstRow][0]).trim()) row++;
          roomFor_(sh, row); cols.forEach(function(j, k) { sh.getRange(row, j).setValue(p.v[AR_ARSIP_META_ + k]); });
        });
      } else {
        var lc = sh.getLastColumn(), rows = L.map(function(p) { return p.v.slice(AR_ARSIP_META_, AR_ARSIP_META_ + lc); });
        roomFor_(sh, sh.getLastRow() + rows.length); sh.getRange(sh.getLastRow() + 1, 1, rows.length, lc).setValues(rows);
      }
    });
    pick.slice().reverse().forEach(function(p) { ar.deleteRow(AR_ARSIP_FIRST_ + p.i); });
    arAuditLog_([[arNow_(), acc.email, AR_ARSIP_SHEET_, '', npp, 'BARIS', '', pick.length + ' baris dikembalikan', 'DIKEMBALIKAN DARI ARSIP', '']], 'Proyek ' + npp + ' dikembalikan dari ' + AR_ARSIP_SHEET_);
  } finally { lock.releaseLock(); }
  ui.alert('Selesai', 'Baris dikembalikan. Ubah AKTIF proyek ' + npp + ' di Master Proyek menjadi YA / SELESAI, lalu jalankan Perbarui semua laporan.', ui.ButtonSet.OK);
}


/** Analisis Bulanan AR untuk menu Tutup Buku Bulanan di aplikasi: baca snapshot terakhir bulan itu; buat = hanya Pembuat & bulan sudah tutup buku */
function apiAnalisis(month, buat) {
  var acc = arRequireAccess_(!buat);
  month = String(month || '');
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Bulan harus berformat yyyy-mm.');
  var st = arPeriodState_(), tutup = !!st.tutup && st.tutup >= arMonthEnd_(month), rows;
  try { rows = arMonthlyRows_(); } catch (e) { return { ada: false, tutup: tutup, err: 'Analysis archive not installed' }; }
  var L = rows.filter(function(r) { return String(r[1]) === month; });
  if (!L.length && buat) {
    if (!acc.maker) throw new Error('Analisis bulanan dibuat oleh Pembuat (AR).');
    if (!tutup) throw new Error('Bulan ' + month + ' belum ditutup. Analisis dibuat setelah tutup buku (tanggal 3 bulan berikutnya).');
    arCreateMonthly_(month, false, '');
    L = arMonthlyRows_().filter(function(r) { return String(r[1]) === month; });
  }
  if (!L.length) return { ada: false, tutup: tutup };
  var r = L[L.length - 1], m = {}; try { m = JSON.parse(r[8]); } catch (e) {}
  return { ada: true, tutup: tutup, id: String(r[0]), rev: Number(r[2]) || 0, waktu: String(r[4]), alasan: String(r[7] || ''), m: m, narasi: String(r[9] || ''), ai: String(r[10] || ''), aiStatus: String(r[11] || '') };
}

/** v2.8.8: checklist Month-End AR Closing (bulan yyyy-mm; kosong = bulan lalu bila sudah lewat tanggal tutup, selain itu bulan berjalan) */
function apiClosing(month) {
  arRequireAccess_(true);
  month = String(month || ''); if (month && !/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Bulan harus berformat yyyy-mm.');
  return arCached_('closing|' + month, function () { var res = computeLight_('memo', true), m = month || res.ctx.today.substring(0, 7); return plain_(ENGINE.closingData(res.ctx, m)); });
}
/** v2.8.5: data layar Overview (bulan yyyy-mm; kosong = bulan berjalan). Hitungan ringan + cache 5 menit (gugur setiap ada penyimpanan). */
function apiOverview(month) {
  arRequireAccess_(true);
  month = String(month || '');
  if (month && !/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Bulan harus berformat yyyy-mm.');
  var key = arBootKey_('OVERVIEW|' + ENGINE.VERSION + '|' + month + '|' + arToday_()), hit = arCacheGet_(key), t0 = Date.now();
  if (hit) { arPerfLog_('overview', Date.now() - t0, 'cache'); return JSON.parse(hit); }
  var res = computeLight_(true, true), o = ENGINE.overview(res.ctx, month);
  o.reportTime = ''; try { o.reportTime = arProps_().getProperty('REPORT_TIME') || ''; } catch (e) {}
  var out = plain_(o); arCachePut_(key, JSON.stringify(out), 300); arPerfLog_('overview', Date.now() - t0, 'hitung');
  return out;
}


/** v2.8.5: Monitoring Invoice dipendekkan — kolom rincian hitungan, dokumen, alokasi penerimaan & kolom sistem dikelompokkan (tombol +/− di atas kolom),
 *  tidak dihapus karena dipakai aplikasi untuk mencetak ulang & merevisi invoice. Kelompok hanya dibuat (dan ditutup) sekali; bila dibuka pengguna, dibiarkan. */
var AR_REG_GROUP_ = ['template','bruto','umk','retensi','retpos','netto','tarif','dasar','tagih','ttd','rev','uraian','jt_akt','link_inv','link_fp','ba_no','ba_tgl',
  'ke_ppn','ke_net','pot_pph','adm','sel_pph','link_paket','sumber','dibuat','json','memorial'];
function arGroupRegister_(ss) {
  var sh=ss.getSheetByName(ENGINE.REG.sheet);if(!sh)return 0;
  var map=colMap_(sh,ENGINE.REG,ENGINE.REG_ALIAS),cols=AR_REG_GROUP_.map(function(k){return map[k];}).filter(Boolean).sort(function(a,b){return a-b;}),runs=[],made=0;
  cols.forEach(function(c){var r=runs[runs.length-1];if(r&&c===r[1]+1)r[1]=c;else runs.push([c,c]);});
  runs.forEach(function(r){
    try{
      if(sh.getColumnGroupDepth(r[0])>0)return; // sudah dikelompokkan
      sh.getRange(1,r[0],1,r[1]-r[0]+1).shiftColumnGroupDepth(1);made++;
      try{sh.getColumnGroup(r[0],1).collapse();}catch(e){}
    }catch(e){}
  });
  return made;
}

/** v2.8.5: file turunan untuk bagian Pajak — REKAP INVOICE KELUAR (per tahun), BUK PEN per bulan (berdasarkan tanggal faktur) & KELENGKAPAN DOKUMEN.
 *  Isi ditimpa sistem; tab bulan lama tidak dihapus. Pengguna peran PAJAK (LIHAT) di Parameter ▸ Pengguna & Peran diberi akses lihat. */
var AR_PAJAK_TITLE_='REKAP INVOICE KELUAR & BUKU PENJUALAN — CSU (PAJAK)';
function arPushPajak_(res,opt) {
  opt=opt||{};
  var x=paramKV_('FILE_PAJAK_ID');if(!(x&&x.val)&&!opt.create)return 0;
  var ss=derivedFile_('FILE_PAJAK_ID',AR_PAJAK_TITLE_),ctx=res.ctx,today=ctx.today,stamp=arNow_(),y=+today.substring(0,4),m=+today.substring(5,7),count=0,names=[];
  if(ss.getSpreadsheetTimeZone()!==TZ)ss.setSpreadsheetTimeZone(TZ);
  var put=function(name,rep,t1,t2,idx){
    var sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name,Math.min(idx,ss.getSheets().length));names.push(name);
    var key='PJ285_'+ss.getId()+'_'+name,dg=ENGINE.hash(JSON.stringify(rep.blocks.map(function(b){return b.rows;}))+'|'+ENGINE.VERSION+'|RT2');
    sh.getRange('A3').setValue('Diperbarui '+stamp+' WIB · Sistem AR CSU v'+ENGINE.VERSION+' · isi file ini ditimpa sistem, jangan diubah manual.');
    if(arProps_().getProperty(key)===dg&&sh.getLastRow()>6)return;
    sh.getRange('A1').setValue(t1).setFontSize(14).setFontWeight('bold').setFontColor(C.navy);
    sh.getRange('A2').setValue(t2);
    writeReport_(sh,rep,'PAJAK_'+name,{key:key});sh.setHiddenGridlines(true);sh.setFrozenRows(7);
    arProps_().setProperty(key,dg);count++;
  };
  put('KELENGKAPAN DOKUMEN',ENGINE.pajakReport(ctx,'DOK'),'KELENGKAPAN DOKUMEN TAGIHAN & FAKTUR PAJAK','PT Wijaya Karya Beton Tbk · Concrete Services Unit · berkas tagihan ber-TTD & PDF faktur diunggah AR lewat aplikasi (Document filing)',0);
  put('REKAP '+y,ENGINE.pajakReport(ctx,'REKAP',y),'REKAP INVOICE KELUAR TAHUN '+y,'PT Wijaya Karya Beton Tbk · Concrete Services Unit · invoice batal tidak dihitung',1);
  // BUK PEN: bulan berjalan & bulan-bulan sebelumnya pada tahun ini (Januari: termasuk Desember tahun lalu)
  var months=[];for(var k=m;k>=1;k--)months.push([y,k]);if(m===1)months.push([y-1,12]);
  months.forEach(function(ym,ix){var rep=ENGINE.pajakReport(ctx,'BUKPEN',ym[0],ym[1]);
    put('BUK PEN '+ENGINE.MONTHS[ym[1]-1].substring(0,3).toUpperCase()+' '+String(ym[0]).substring(2),rep,'BUKU PENJUALAN — '+ENGINE.monthLabel(ym[0],ym[1]).toUpperCase(),'PT Wijaya Karya Beton Tbk · Concrete Services Unit · format BUK PEN · '+rep.n+' faktur',2+ix);});
  arOrderNamed_(ss,names);dropDefaultSheet_(ss);
  var emails=(res.params.users||[]).filter(function(u){return /^PAJAK/.test(u.peran)&&u.email;}).map(function(u){return u.email;});
  if(emails.length)shareTo_(ss,emails,false);
  return count;
}
/** menu Pengaturan ▸ Aktifkan file Pajak: membuat file (sekali) di akun pemilik lalu mengisi & membagikannya */
function arEnablePajak() {
  arRequireMaker_();var ui=SpreadsheetApp.getUi(),lock=arLock_(),n;lock.waitLock(28000);
  try{n=arPushPajak_(compute_(),{create:true});}finally{lock.releaseLock();}
  var x=paramKV_('FILE_PAJAK_ID'),url=x&&x.val?'https://docs.google.com/spreadsheets/d/'+x.val:'-';
  ui.showModalDialog(HtmlService.createHtmlOutput('<div style="font:13px/1.5 Arial,sans-serif"><p>File Pajak siap ('+n+' tab diperbarui):</p><p><a target="_blank" href="'+url+'">'+AR_PAJAK_TITLE_+'</a></p><p>Isi email bagian Pajak di <b>Parameter ▸ Pengguna &amp; Peran</b> dengan peran <b>PAJAK (LIHAT)</b> — akses lihat diberikan otomatis setiap sinkron. File diperbarui otomatis tiap jam bersama file Akuntansi &amp; P&amp;E.</p></div>').setWidth(520).setHeight(230),'File Pajak');
}

/** v2.8.6: filter yang dipasang pengguna di sheet isian/log tidak ikut melebar saat sistem menambah baris di bawah (perilaku Google Sheets),
 *  sehingga baris baru tampil walau tidak cocok dengan filter. Setiap pembaruan laporan, rentang filter dilebarkan sampai baris terakhir sheet;
 *  pilihan filter per kolom dipertahankan. Tampilan filter (filter view) ikut dilebarkan bila layanan lanjutan "Google Sheets API" diaktifkan. */
var AR_FILTER_SHEETS_ = ['Monitoring Invoice','Log Penerimaan','Log Persetujuan','Log Surat Penagihan','Master Pelanggan','Master Proyek','Riwayat Adendum','Input Tagbrut','Referensi P&E','Riwayat Revisi','Jejak Edit Langsung','Arsip Data Lama'];
function arExtendFilters_(ss) {
  var n = 0;
  AR_FILTER_SHEETS_.forEach(function(name){
    try {
      var sh = ss.getSheetByName(name), f = sh && sh.getFilter(); if (!f) return;
      var r = f.getRange(), maxR = sh.getMaxRows(); if (r.getLastRow() >= maxR) return;
      var c0 = r.getColumn(), crit = [];
      for (var c = c0; c <= r.getLastColumn(); c++) { var k = f.getColumnFilterCriteria(c); if (k) crit.push([c, k]); }
      f.remove();
      var nf;
      try { nf = sh.getRange(r.getRow(), c0, maxR - r.getRow() + 1, r.getNumColumns()).createFilter(); n++; }
      catch (e) { nf = r.createFilter(); } // tidak berhak mengubah: pasang lagi filter semula, jangan sampai filter hilang
      crit.forEach(function(x){ try { nf.setColumnFilterCriteria(x[0], x[1]); } catch (e) {} });
    } catch (e) {}
  });
  // tampilan filter (Data ▸ Tampilan filter): hanya bila layanan lanjutan Sheets API aktif di proyek Apps Script
  try {
    if (typeof Sheets === 'undefined') return n;
    var meta = Sheets.Spreadsheets.get(ss.getId(), { fields: 'sheets(properties(sheetId,title,gridProperties.rowCount),filterViews(filterViewId,range))' }), req = [];
    (meta.sheets || []).forEach(function(s){
      if (AR_FILTER_SHEETS_.indexOf(s.properties.title) < 0) return;
      var rows = s.properties.gridProperties.rowCount;
      (s.filterViews || []).forEach(function(v){ var rg = v.range || {};
        if (rg.endRowIndex !== undefined && rg.endRowIndex < rows) { rg.endRowIndex = rows; req.push({ updateFilterView: { filter: { filterViewId: v.filterViewId, range: rg }, fields: 'range' } }); } });
    });
    if (req.length) { Sheets.Spreadsheets.batchUpdate({ requests: req }, ss.getId()); n += req.length; }
  } catch (e) {}
  return n;
}

// =====================================================================  v2.8.8: MASTER DATA (pelanggan, proyek, adendum) LEWAT APLIKASI
var AR_MD_HIST_ = 'Riwayat Master Data';
var AR_MD_TEXT_ = ['npwp', 'nitku', 'kode_bp', 'npp', 'kontrak', 'kode_jasa', 'npp_produk', 'npp_adendum', 'pola_uraian', 'pola_kw', 'pic_telp', 'pic_email', 'syarat_dok', 'dok_dasar', 'denda'];
function arMdRead_(ss) {
  var obj = function (sheetName, schema, alias) { var sh = ss.getSheetByName(sheetName); if (!sh) return [];
    return readSchema_(sh, schema, alias).map(function (r, i) { var o = { _row: schema.firstRow + i }; schema.cols.forEach(function (c, j) { o[c[0]] = r[j]; }); return o; })
      .filter(function (o) { return String(o[schema.cols[0][0]] || '').trim(); }); };
  return { pel: obj('Master Pelanggan', ENGINE.MPEL), pro: obj('Master Proyek', ENGINE.MPRO, ENGINE.MPRO_ALIAS), add: obj(ENGINE.ADD.sheet, ENGINE.ADD) };
}
function arMdHistSheet_(ss) {
  var sh = ss.getSheetByName(AR_MD_HIST_); if (sh) return sh;
  sh = ss.insertSheet(AR_MD_HIST_); var h = ['WAKTU', 'OLEH', 'JENIS', 'KUNCI', 'KOLOM', 'NILAI LAMA', 'NILAI BARU', 'SENSITIF', 'DASAR PERUBAHAN'];
  sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#14284B').setFontColor('#FFFFFF'); sh.setFrozenRows(1);
  sh.getRange(2, 1, 999, h.length).setNumberFormat('@'); [20, 26, 10, 26, 30, 30, 30, 9, 50].forEach(function (w, i) { sh.setColumnWidth(i + 1, w * 7); });
  return sh;
}
function arMdLog_(ss, rows) { if (!rows.length) return; var sh = arMdHistSheet_(ss), r = Math.max(sh.getLastRow() + 1, 2); roomFor_(sh, r + rows.length); sh.getRange(r, 1, rows.length, 9).setNumberFormat('@').setValues(rows.map(function (x) { return x.map(function (v) { return String(v === null || v === undefined ? '' : v).slice(0, 500); }); })); }
function apiMasterData() {
  arRequireMaker_();
  return arCached_('masterdata', function () {
  var ss = arSpreadsheet_(), d = arMdRead_(ss), hs = ss.getSheetByName(AR_MD_HIST_), hist = [];
  if (hs && hs.getLastRow() > 1) { var n = Math.min(hs.getLastRow() - 1, 400); hist = hs.getRange(hs.getLastRow() - n + 1, 1, n, 9).getDisplayValues().reverse(); }
  return plain_({ pel: d.pel, pro: d.pro, add: d.add, docs: arPdocRows_(ss), hist: hist, sens: ENGINE.MD_SENS }); });
}
/** tulis satu baris master (baru = baris setelah data terakhir) */
function arMdWrite_(sh, schema, alias, row, data) {
  var map = colMap_(sh, schema, alias), auto = ['add_tambah', 'add_kurang', 'nilai_ok'];
  if (schema.cols.some(function (c) { return !map[c[0]] && (c[0] in data) && auto.indexOf(c[0]) < 0; })) { ensureSchema_(sh, schema, alias, null); map = colMap_(sh, schema, alias); } // v2.9: kolom baru (mis. BATAS KREDIT) dibuat saat pertama dipakai
  if (!row) { row = lastDataRow_(sh, schema.firstRow, [map[schema.cols[0][0]]]) + 1; roomFor_(sh, row); }
  schema.cols.forEach(function (c) { var k = c[0], j = map[k]; if (!j || !(k in data) || auto.indexOf(k) >= 0) return; var v = data[k], rg = sh.getRange(row, j);
    if (AR_MD_TEXT_.indexOf(k) >= 0) { rg.setNumberFormat('@').setValue(arSafeCell_(String(v || ''))); }
    else if (k === 'tgl_kontrak' || k === 'tgl' || k === 'selesai') { rg.setNumberFormat(NUMF.date).setValue(v ? toCell_(String(v), 'date') : ''); }
    else rg.setValue(typeof v === 'string' ? arSafeCell_(v) : v); });
  return row;
}
function arMdSaveCore_(ss, all, kind, orig, data, reason, who, now, log) {
  var schema = kind === 'PEL' ? ENGINE.MPEL : ENGINE.MPRO, alias = kind === 'PEL' ? null : ENGINE.MPRO_ALIAS, list = kind === 'PEL' ? all.pel : all.pro, key = kind === 'PEL' ? 'nama' : 'npp';
  data = JSON.parse(JSON.stringify(data || {})); if (data[key] !== undefined) data[key] = kind === 'PEL' ? String(data[key]).toUpperCase().trim() : String(data[key]).toUpperCase().replace(/\s+/g, ' ').trim();
  var ex = orig ? list.filter(function (r) { return String(r[key]).toUpperCase().trim() === String(orig).toUpperCase().trim(); })[0] : null;
  if (orig && !ex) throw new Error((kind === 'PEL' ? 'Customer ' : 'Project ') + orig + ' tidak ditemukan — muat ulang daftar.');
  if (ex) data[key] = ex[key]; // kunci tidak diganti lewat form (NPP: menu Ganti NPP proyek)
  var errs = ENGINE.masterChecks(kind, Object.assign({}, ex || {}, data), all, orig).filter(function (x) { return x.lvl === 'E'; });
  if (errs.length) throw new Error(errs.map(function (x) { return x.t + (x.m ? ' (' + x.m + ')' : ''); }).join('; '));
  var diff = ENGINE.masterDiff(kind, ex, data), sens = diff.filter(function (x) { return x.sens; });
  if (!diff.length) return { key: data[key], diff: [], sens: [] };
  if (sens.length && String(reason || '').trim().length < 5) throw new Error('Kolom penting berubah (' + sens.map(function (x) { return x.label; }).join(', ') + ') — enter the basis for the change (document / reason).');
  if (kind === 'PRO' && (data.pola_uraian !== undefined || data.pola_kw !== undefined)) { var mpx = ss.getSheetByName('Master Proyek'); if (!colMap_(mpx, ENGINE.MPRO, ENGINE.MPRO_ALIAS).pola_uraian) ensureSchema_(mpx, ENGINE.MPRO, ENGINE.MPRO_ALIAS, null); }
  arMdWrite_(ss.getSheetByName(kind === 'PEL' ? 'Master Pelanggan' : 'Master Proyek'), schema, alias, ex ? ex._row : 0, data);
  diff.forEach(function (x) { log.push([now, who, kind === 'PEL' ? 'PELANGGAN' : 'PROYEK', data[key], x.label, ex ? x.from : '(baru)', x.to, x.sens ? 'YA' : '', reason || '']); });
  return { key: data[key], diff: diff, sens: sens, baru: !ex };
}
function arMdFinish_(ss, log, sensRows, subject) {
  arMdLog_(ss, log); arBootBust_();
  if (sensRows.length) try { arNotify_(subject, ['Perubahan Master Data (kolom sensitif) melalui aplikasi:', ''].concat(sensRows.map(function (r) { return '• ' + r[2] + ' ' + r[3] + ' · ' + r[4] + ': "' + r[5] + '" → "' + r[6] + '" · dasar: ' + r[8] + ' · oleh ' + r[1]; }))); } catch (e) { }
  return arQueueAfterSave_().background;
}
/** simpan pelanggan / proyek. kind PEL | PRO · orig = kunci asal (kosong = baru) */
function apiMasterSave(kind, orig, data, reason) {
  var acc = arRequireMaker_(); if (['PEL', 'PRO'].indexOf(kind) < 0) throw new Error('Jenis master tidak valid.');
  var lock = arLock_(), out, log = []; lock.waitLock(28000);
  try { var ss = arSpreadsheet_(); out = arMdSaveCore_(ss, arMdRead_(ss), kind, orig, data, reason, acc.email, arNow_(), log); }
  finally { lock.releaseLock(); }
  out.background = arMdFinish_(arSpreadsheet_(), log, log.filter(function (r) { return r[7] === 'YA'; }), 'Perubahan Master Data — ' + (kind === 'PEL' ? 'pelanggan ' : 'proyek ') + out.key);
  return plain_(out);
}
/** wizard: pelanggan baru + proyek pertama sekaligus */
function apiMasterWizard(pel, pro) {
  var acc = arRequireMaker_(), lock = arLock_(), a, b, log = []; lock.waitLock(28000);
  try {
    var ss = arSpreadsheet_(), all = arMdRead_(ss), now = arNow_();
    // keduanya diperiksa dulu agar tidak tersimpan setengah
    var e1 = ENGINE.masterChecks('PEL', pel, all, '').filter(function (x) { return x.lvl === 'E'; });
    var all2 = { pel: all.pel.concat([{ nama: String(pel.nama || '').toUpperCase().trim(), npwp: pel.npwp }]), pro: all.pro };
    var e2 = ENGINE.masterChecks('PRO', Object.assign({}, pro, { pelanggan: String(pel.nama || '').toUpperCase().trim() }), all2, '').filter(function (x) { return x.lvl === 'E'; });
    if (e1.length || e2.length) throw new Error(e1.concat(e2).map(function (x) { return x.t + (x.m ? ' (' + x.m + ')' : ''); }).join('; '));
    a = arMdSaveCore_(ss, all, 'PEL', '', pel, '', acc.email, now, log);
    b = arMdSaveCore_(ss, all2, 'PRO', '', Object.assign({}, pro, { pelanggan: a.key }), '', acc.email, now, log);
  } finally { lock.releaseLock(); }
  var bg = arMdFinish_(arSpreadsheet_(), log, [], '');
  return plain_({ ok: true, pelanggan: a.key, npp: b.key, background: bg });
}
/** adendum kontrak baru (selalu sensitif: wajib dasar, dicatat & diemailkan) */
/** v2.10 adendum kontrak: op 'new' (default) · 'edit' (ke) · 'batal' (ke, salah input). Jenis TAMBAH / KURANG (nilai) · WAKTU / LAINNYA (tanpa nilai).
 *  d = {jenis, nodok, tgl, nilai, selesai, catatan, file:{b64,name,mime}} — file disimpan di <arsip>/Kontrak Proyek/<NPP> */
function apiMasterAddendum(npp, d, reason, op, ke0) {
  var acc = arRequireMaker_(); d = d || {}; op = op || 'new';
  if (String(reason || '').trim().length < 5) throw new Error('Isi dasar / alasan adendum (min. 5 karakter).');
  var J = String(d.jenis || '').toUpperCase();
  if (op !== 'batal') {
    if (['TAMBAH', 'KURANG', 'WAKTU', 'LAINNYA'].indexOf(J) < 0) throw new Error('Jenis adendum harus Tambah nilai, Kurang nilai, Waktu saja, atau Lainnya.');
    if (!arValidDate_(String(d.tgl || ''))) throw new Error('Tanggal berlaku adendum tidak valid.');
    if ((J === 'TAMBAH' || J === 'KURANG') && !(Number(d.nilai) > 0)) throw new Error('Nilai adendum harus lebih dari 0.');
    if (J === 'WAKTU' && !arValidDate_(String(d.selesai || ''))) throw new Error('Isi tanggal selesai pekerjaan yang baru.');
    if (d.selesai && !arValidDate_(String(d.selesai))) throw new Error('Tanggal selesai pekerjaan tidak valid.');
  }
  var np = String(npp || '').toUpperCase().trim(), link = '';
  if (d.file && d.file.b64) link = arPdocSave_(np, 'ADD-' + ('0' + (ke0 || 'x')).slice(-2) + '_' + String(d.nodok || '').replace(/[\\\/:*?"<>|]/g, '-').slice(0, 60), d.file);
  var lock = arLock_(), log = [], ke; lock.waitLock(28000);
  try {
    var ss = arSpreadsheet_(), all = arMdRead_(ss);
    if (!all.pro.some(function (r) { return String(r.npp).toUpperCase().trim() === np; })) throw new Error('Proyek ' + npp + ' tidak ditemukan.');
    var sh = ss.getSheetByName(ENGINE.ADD.sheet); if (!sh) throw new Error('Sheet ' + ENGINE.ADD.sheet + ' tidak ditemukan.');
    ensureSchema_(sh, ENGINE.ADD, null, null);
    try { var mj = colMap_(sh, ENGINE.ADD).jenis; if (mj) sh.getRange(ENGINE.ADD.firstRow, mj, 400, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ENGINE.OPT.jenis_add, true).setAllowInvalid(false).build()); } catch (e) { }
    var mine = all.add.filter(function (r) { return String(r.npp).toUpperCase().trim() === np; }), now = arNow_();
    if (op === 'new') {
      ke = mine.reduce(function (m, r) { return Math.max(m, Number(r.ke) || 0); }, 0) + 1;
      if (link) { /* nama file memakai nomor adendum yang baru */ try { var f0 = DriveApp.getFileById((/[-\w]{25,}/.exec(link) || [])[0]); f0.setName(f0.getName().replace('ADD-0x', 'ADD-' + ('0' + ke).slice(-2))); } catch (e) { } }
      arMdWrite_(sh, ENGINE.ADD, null, 0, { npp: np, ke: ke, nodok: String(d.nodok || ''), tgl: d.tgl, jenis: J, nilai: J === 'TAMBAH' || J === 'KURANG' ? Math.round(Number(d.nilai)) : 0, catatan: String(d.catatan || ''), selesai: d.selesai || '', file: link, status: 'AKTIF', ubah: '' });
      log.push([now, acc.email, 'ADENDUM', np, 'ADENDUM KE-' + ke + ' (' + J + ')', '', (J === 'KURANG' ? '−' + ENGINE.fmtRp(d.nilai) : J === 'TAMBAH' ? '+' + ENGINE.fmtRp(d.nilai) : J === 'WAKTU' ? 'selesai ' + d.selesai : 'lainnya') + ' · ' + (d.nodok || '') + ' · berlaku ' + d.tgl, 'YA', reason]);
    } else {
      var x = mine.filter(function (r) { return Number(r.ke) === Number(ke0); })[0]; if (!x) throw new Error('Adendum ke-' + ke0 + ' tidak ditemukan.');
      ke = ke0;
      if (op === 'batal') {
        arMdWrite_(sh, ENGINE.ADD, null, x._row, { status: 'BATAL', ubah: (String(x.ubah || '') + (x.ubah ? ' · ' : '') + 'DIBATALKAN ' + now + ' ' + acc.email + ': ' + String(reason).trim()).slice(0, 480) });
        log.push([now, acc.email, 'ADENDUM', np, 'ADENDUM KE-' + ke + ' DIBATALKAN', '', String(x.jenis) + ' ' + ENGINE.fmtRp(x.nilai), 'YA', reason]);
      } else {
        var o = { nodok: String(d.nodok || ''), tgl: d.tgl, jenis: J, nilai: J === 'TAMBAH' || J === 'KURANG' ? Math.round(Number(d.nilai)) : 0, catatan: String(d.catatan || ''), selesai: d.selesai || '' };
        if (link) o.file = link;
        var ch = Object.keys(o).filter(function (k) { return String(o[k] || '') !== String(x[k] || ''); }).map(function (k) { return k + ': ' + (x[k] || '-') + ' → ' + (o[k] || '-'); });
        o.ubah = (String(x.ubah || '') + (x.ubah ? ' · ' : '') + 'DIUBAH ' + now + ' ' + acc.email + ': ' + ch.join(', ')).slice(0, 480);
        arMdWrite_(sh, ENGINE.ADD, null, x._row, o);
        log.push([now, acc.email, 'ADENDUM', np, 'ADENDUM KE-' + ke + ' DIUBAH', '', ch.join(' · ').slice(0, 300), 'YA', reason]);
      }
    }
  } finally { lock.releaseLock(); }
  var bg = arMdFinish_(arSpreadsheet_(), log, log, 'Adendum kontrak ' + npp + ' ke-' + ke);
  return plain_({ ok: true, ke: ke, background: bg });
}
/* ---------- v2.10 dokumen proyek (kontrak / SPK, SPMK, BAST, lainnya) */
var AR_PDOC_ = { sheet: 'Dokumen Proyek', headerRow: 5, firstRow: 6, cols: [['npp', 'NPP', 'app', 14], ['jenis', 'JENIS DOKUMEN', 'app', 18], ['nama', 'NAMA / NO. DOKUMEN', 'app', 34], ['tgl', 'TANGGAL DOKUMEN', 'app', 12, 'date'], ['link', 'LINK FILE', 'app', 30], ['oleh', 'DIUPLOAD OLEH', 'app', 24], ['waktu', 'WAKTU', 'app', 16], ['status', 'STATUS', 'app', 10]] };
function arPdocRows_(ss) {
  var sh = ss.getSheetByName(AR_PDOC_.sheet); if (!sh) return [];
  return readSchema_(sh, AR_PDOC_, null).map(function (r, i) { var o = { _row: AR_PDOC_.firstRow + i }; AR_PDOC_.cols.forEach(function (c, j) { o[c[0]] = r[j]; }); return o; }).filter(function (o) { return String(o.npp || '').trim() && String(o.status || '') !== 'BATAL'; });
}
function arPdocFolder_(npp) {
  var P = arParameters_(), mf = archiveFolder_(P, 'KONTRAK', Utilities.formatDate(new Date(), TZ, 'yyyy-MM')), kf = mf.getParents().next().getParents().next();
  var nm = String(npp).replace(/[\\\/:*?"<>|]/g, '-'), it = kf.getFoldersByName(nm); return it.hasNext() ? it.next() : kf.createFolder(nm);
}
function arPdocSave_(npp, base, file) {
  var mime = String(file.mime || ''), ext = (/\.(\w{2,5})$/.exec(file.name || '') || [0, mime === 'application/pdf' ? 'pdf' : 'jpg'])[1].toLowerCase();
  if (!/^(application\/pdf|image\/)/.test(mime)) throw new Error('Dokumen harus PDF atau gambar.');
  var bytes = Utilities.base64Decode(file.b64); if (bytes.length > 15 * 1024 * 1024) throw new Error('File lebih dari 15 MB.');
  var f = arPdocFolder_(npp), nm = (String(npp) + '_' + base).replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 150), it = f.getFiles(), old = null;
  while (it.hasNext()) { var f0 = it.next(); if (String(f0.getName()).replace(/\.\w{2,5}$/, '') === nm) { if (!old) { var i2 = f.getFoldersByName('Revisi lama'); old = i2.hasNext() ? i2.next() : f.createFolder('Revisi lama'); } f0.moveTo(old); } }
  return f.createFile(Utilities.newBlob(bytes, mime, nm + '.' + ext)).getUrl();
}
/** upload dokumen proyek: jenis KONTRAK / SPMK / BAST / LAINNYA (adendum lewat apiMasterAddendum). op 'hapus' = tandai BATAL (row). */
function apiProjectDoc(npp, d, op) {
  var acc = arRequireMaker_(); d = d || {}; var np = String(npp || '').toUpperCase().trim(), ss = arSpreadsheet_();
  var sh = ss.getSheetByName(AR_PDOC_.sheet); if (!sh) sh = setupDataSheet_(ss, AR_PDOC_, 'DOKUMEN PROYEK', 'Dibuat aplikasi (Pelanggan ▸ Master ▸ proyek ▸ tab Dokumen). Satu baris per dokumen kontrak / SPK, SPMK, BAST, dan lainnya. File di Drive › Arsip › Kontrak Proyek › NPP.', 'Master Proyek', '#0F6E78').sh;
  if (op === 'hapus') { var lk = arLock_(); lk.waitLock(28000); try { var m0 = colMap_(sh, AR_PDOC_); sh.getRange(+d.row, m0.status).setValue('BATAL'); } finally { lk.releaseLock(); } try { arBootBust_(); } catch (e) { } return { ok: true }; }
  var J = String(d.jenis || '').toUpperCase(); if (['KONTRAK', 'SPMK', 'BAST', 'LAINNYA'].indexOf(J) < 0) throw new Error('Pilih jenis dokumen.');
  if (!d.file || !d.file.b64) throw new Error('Pilih file dokumen.');
  var link = arPdocSave_(np, J + (d.nama ? '_' + String(d.nama).slice(0, 60) : ''), d.file);
  var lock = arLock_(); lock.waitLock(28000);
  try { var map = colMap_(sh, AR_PDOC_), row = lastDataRow_(sh, AR_PDOC_.firstRow, [map.npp]) + 1; roomFor_(sh, row);
    var o = { npp: np, jenis: J, nama: String(d.nama || '').slice(0, 120), tgl: d.tgl || '', link: link, oleh: acc.email, waktu: arNow_().slice(0, 16), status: 'AKTIF' };
    AR_PDOC_.cols.forEach(function (c) { var j = map[c[0]]; if (!j) return; var rg = sh.getRange(row, j); if (c[0] === 'tgl') rg.setNumberFormat(NUMF.date).setValue(o.tgl ? toCell_(o.tgl, 'date') : ''); else rg.setNumberFormat('@').setValue(arSafeCell_(String(o[c[0]] || ''))); });
  } finally { lock.releaseLock(); }
  try { arBootBust_(); } catch (e) { }
  return { ok: true, link: link };
}

/* =====================================================================  v2.15.5 PINDAH KE AKUN KERJA
 * Memindahkan kepemilikan spreadsheet utama (beserta skrip terikatnya), file turunan (Akuntansi, P&E, Pajak) dan seluruh folder arsip
 * ke akun lain. ID file tidak berubah → semua link di sheet tetap berlaku. Antar akun Gmail pribadi, Google mewajibkan penerima
 * menerima sendiri: Drive akun tujuan → cari  pendingowner:me  → pilih semua → Bagikan → Terima kepemilikan.
 * Butuh layanan lanjutan "Drive API" (v3) di editor Apps Script. Daftar & status tercatat di sheet "Pindah Akun". */
var AR_PINDAH_ = { sheet: 'Pindah Akun', head: ['ID', 'NAMA', 'JENIS', 'LOKASI', 'UKURAN (MB)', 'STATUS', 'CATATAN', 'WAKTU'] };
function arPindahEmail_() { return String(PropertiesService.getScriptProperties().getProperty('AR_PINDAH_EMAIL') || '').toLowerCase(); }
function arPindahSheet_(reset) {
  var ss = arSpreadsheet_(), sh = ss.getSheetByName(AR_PINDAH_.sheet);
  if (!sh) sh = ss.insertSheet(AR_PINDAH_.sheet);
  if (reset) { sh.clear(); sh.getRange(1, 1, 1, AR_PINDAH_.head.length).setValues([AR_PINDAH_.head]).setFontWeight('bold').setBackground('#E8EEF9'); sh.setFrozenRows(1); [300, 320, 110, 320, 90, 110, 320, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); }); }
  return sh;
}
function arPindahDriveOk_(ui) {
  if (typeof Drive === 'undefined' || !Drive.Permissions) { ui.alert('Layanan Drive API belum aktif', 'Di editor Apps Script: menu kiri "Layanan" (Services) → tombol + → pilih "Drive API" → versi v3 → Tambahkan. Lalu jalankan menu ini lagi.', ui.ButtonSet.OK); return false; }
  if (!Drive.Permissions.create) { ui.alert('Versi Drive API salah', 'Layanan Drive API yang aktif adalah v2. Di editor Apps Script → Layanan → Drive API → ubah versi menjadi v3, lalu jalankan menu ini lagi.', ui.ButtonSet.OK); return false; }
  return true;
}
/** Langkah 1: tentukan akun tujuan, susun daftar semua file & folder milik akun ini, hitung ukurannya */
function arPindahSiapkan() {
  var ui = SpreadsheetApp.getUi(); arRequireOwner_();
  var r = ui.prompt('Pindah ke akun kerja · Langkah 1', 'Email akun tujuan (akun kerja yang akan menjadi pemilik baru):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var to = String(r.getResponseText() || '').trim().toLowerCase(), me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) return ui.alert('Email tidak valid.');
  if (to === me) return ui.alert('Akun tujuan sama dengan akun yang sedang dipakai.');
  PropertiesService.getScriptProperties().setProperty('AR_PINDAH_EMAIL', to);
  var t0 = Date.now(), rows = [], seen = {}, lain = 0, mine = function (o) { try { var w = o.getOwner(); return w && String(w.getEmail()).toLowerCase() === me; } catch (e) { return false; } };
  var add = function (o, jenis, lok, mb) { var id = o.getId(); if (seen[id]) return; seen[id] = 1; if (!mine(o)) { lain++; return; } rows.push([id, o.getName(), jenis, lok, mb, '', '', '']); };
  var walk = function (fd, path) {
    if (Date.now() - t0 > 300000) throw new Error('Daftar terlalu besar untuk sekali jalan (lebih dari 5 menit). Hubungi pengembang.');
    add(fd, 'FOLDER', path, 0);
    var fs = fd.getFiles(); while (fs.hasNext()) { var f = fs.next(); add(f, 'FILE', path, Math.round(f.getSize() / 1048576 * 100) / 100); }
    var ds = fd.getFolders(); while (ds.hasNext()) { var d = ds.next(); walk(d, path + ' › ' + d.getName()); }
  };
  ['FILE_AKUNTANSI_ID', 'FILE_PE_ID', 'FILE_PAJAK_ID'].forEach(function (k) { var x = paramKV_(k); if (x && String(x.val || '').trim()) try { add(DriveApp.getFileById(String(x.val).trim()), 'SPREADSHEET', 'file turunan (' + k + ')', 0); } catch (e) { } });
  var ax = paramKV_('ARSIP_FOLDER_ID'); if (ax && String(ax.val || '').trim()) { var root = DriveApp.getFolderById(String(ax.val).trim()); walk(root, root.getName()); }
  // spreadsheet utama paling akhir: skrip aplikasi ikut pindah bersamanya
  add(DriveApp.getFileById(arSpreadsheet_().getId()), 'SPREADSHEET', 'spreadsheet utama + skrip aplikasi', 0);
  var sh = arPindahSheet_(true); if (rows.length) sh.getRange(2, 1, rows.length, AR_PINDAH_.head.length).setValues(rows);
  var mb = rows.reduce(function (t, x) { return t + (+x[4] || 0); }, 0);
  ui.alert('Daftar siap', 'Akun tujuan: ' + to + '\n\n' + rows.filter(function (x) { return x[2] === 'FILE'; }).length + ' file arsip · ' + rows.filter(function (x) { return x[2] === 'FOLDER'; }).length + ' folder · ' + rows.filter(function (x) { return x[2] === 'SPREADSHEET'; }).length + ' spreadsheet\nUkuran total ± ' + (Math.round(mb * 10) / 10) + ' MB (pastikan ruang di akun tujuan cukup; akun gratis 15 GB).' + (lain ? '\n\n' + lain + ' item milik akun lain dilewati (hanya pemiliknya yang bisa memindahkan).' : '') + '\n\nDaftar lengkap ada di sheet "' + AR_PINDAH_.sheet + '". Lanjutkan dengan Langkah 2.', ui.ButtonSet.OK);
}
/** status nyata di Google Drive: PINDAH (sudah milik tujuan) · TERKIRIM (permintaan tercatat, menunggu diterima) · BELUM */
function arPindahPerm_(id, to) { var L = (Drive.Permissions.list(id, { fields: 'permissions(id,emailAddress,role,pendingOwner)' }).permissions) || []; return L.filter(function (x) { return String(x.emailAddress || '').toLowerCase() === to; })[0] || null; }
function arPindahState_(id, to) { var p = arPindahPerm_(id, to); return !p ? 'BELUM' : p.role === 'owner' ? 'PINDAH' : p.pendingOwner ? 'TERKIRIM' : 'BELUM'; }
/** kirim permintaan lalu periksa ulang — status TERKIRIM hanya bila Google benar-benar mencatat pendingOwner */
function arPindahOne_(id, to) {
  var st = arPindahState_(id, to); if (st !== 'BELUM') return { st: st, ket: '' };
  var err = [], p = arPindahPerm_(id, to);
  if (p) { try { Drive.Permissions.update({ role: 'writer', pendingOwner: true }, id, p.id); } catch (e) { err.push('update: ' + (e.message || e)); } st = arPindahState_(id, to); if (st !== 'BELUM') return { st: st, ket: '' }; }
  try { Drive.Permissions.create({ role: 'writer', type: 'user', emailAddress: to, pendingOwner: true }, id, { sendNotificationEmail: false }); }
  catch (e2) { err.push('create: ' + (e2.message || e2)); try { Drive.Permissions.create({ role: 'writer', type: 'user', emailAddress: to, pendingOwner: true }, id, { sendNotificationEmail: true }); } catch (e3) { err.push('create+email: ' + (e3.message || e3)); } }
  st = arPindahState_(id, to);
  return { st: st === 'BELUM' ? 'GAGAL' : st, ket: st === 'BELUM' ? ('Permintaan tidak tercatat di Google. ' + err.join(' | ')).slice(0, 300) : '' };
}
/** Langkah 2: kirim permintaan pindah kepemilikan (bisa dijalankan berulang sampai semua terkirim) */
function arPindahKirim() {
  var ui = SpreadsheetApp.getUi(); arRequireOwner_(); if (!arPindahDriveOk_(ui)) return;
  var to = arPindahEmail_(), sh = arSpreadsheet_().getSheetByName(AR_PINDAH_.sheet);
  if (!to || !sh || sh.getLastRow() < 2) return ui.alert('Jalankan Langkah 1 dulu.');
  var n = sh.getLastRow() - 1, v = sh.getRange(2, 1, n, 8).getValues(), t0 = Date.now(), ok = 0, gagal = 0, sisa = 0;
  for (var i = 0; i < n; i++) {
    if (v[i][5] === 'PINDAH') continue;
    if (Date.now() - t0 > 270000) { sisa++; continue; }
    try { var rs = arPindahOne_(String(v[i][0]), to); v[i][5] = rs.st; v[i][6] = rs.ket; if (rs.st === 'GAGAL') gagal++; else ok++; } catch (e) { v[i][5] = 'GAGAL'; v[i][6] = String(e.message || e).slice(0, 300); gagal++; }
    v[i][7] = arNow_().slice(0, 16);
  }
  sh.getRange(2, 1, n, 8).setValues(v);
  var tot = v.filter(function (x) { return x[5] === 'TERKIRIM' || x[5] === 'PINDAH'; }).length;
  ui.alert('Langkah 2', tot + ' dari ' + n + ' item sudah dikirim permintaannya ke ' + to + '.' + (sisa ? '\n\n' + sisa + ' item belum diproses (batas waktu Google) — jalankan Langkah 2 sekali lagi.' : '') + (gagal ? '\n\n' + gagal + ' item GAGAL — lihat kolom CATATAN di sheet "' + AR_PINDAH_.sheet + '", lalu jalankan Langkah 2 lagi.' : '') +
    (!sisa ? '\n\nLangkah 3: buka spreadsheet ini dari akun ' + to + ' → AR CSU ▸ Pengaturan ▸ Pindah ke akun kerja ▸ Langkah 3 · Terima kepemilikan (dari akun tujuan). Semua permintaan diterima sekaligus tanpa mencari di Drive.' : ''), ui.ButtonSet.OK);
}
/** Langkah 3 (dijalankan dari akun tujuan): terima semua permintaan kepemilikan yang tercatat di sheet "Pindah Akun" sekaligus */
function arPindahTerima() {
  var ui = SpreadsheetApp.getUi(); if (!arPindahDriveOk_(ui)) return;
  var to = arPindahEmail_(), me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(), sh = arSpreadsheet_().getSheetByName(AR_PINDAH_.sheet);
  if (!to || !sh || sh.getLastRow() < 2) return ui.alert('Jalankan Langkah 1 & 2 dulu dari akun lama.');
  if (me !== to) return ui.alert('Langkah 3 dijalankan dari akun tujuan', 'Anda sedang memakai ' + me + '. Buka spreadsheet ini dengan akun ' + to + ', lalu jalankan menu ini lagi.', ui.ButtonSet.OK);
  var n = sh.getLastRow() - 1, v = sh.getRange(2, 1, n, 8).getValues(), t0 = Date.now(), ok = 0, blm = 0, gagal = 0, sisa = 0;
  // folder dulu, spreadsheet utama paling akhir (urutan daftar)
  for (var i = 0; i < n; i++) {
    if (v[i][5] === 'PINDAH') continue; if (Date.now() - t0 > 270000) { sisa++; continue; }
    var id = String(v[i][0]);
    try { var p = arPindahPerm_(id, me);
      if (p && p.role === 'owner') { v[i][5] = 'PINDAH'; v[i][6] = ''; ok++; }
      else if (p && p.pendingOwner) { Drive.Permissions.update({ role: 'owner' }, id, p.id, { transferOwnership: true }); v[i][5] = 'PINDAH'; v[i][6] = ''; ok++; }
      else { v[i][5] = 'BELUM'; v[i][6] = 'Belum ada permintaan dari akun lama — jalankan Langkah 2 dari akun lama.'; blm++; }
    } catch (e) { v[i][5] = 'GAGAL TERIMA'; v[i][6] = String(e.message || e).slice(0, 300); gagal++; }
    v[i][7] = arNow_().slice(0, 16);
  }
  sh.getRange(2, 1, n, 8).setValues(v);
  var pd = v.filter(function (x) { return x[5] === 'PINDAH'; }).length;
  ui.alert('Langkah 3', pd + ' dari ' + n + ' item sekarang milik ' + me + '.' + (sisa ? '\n' + sisa + ' item belum diproses (batas waktu) — jalankan Langkah 3 lagi.' : '') + (blm ? '\n' + blm + ' item belum ada permintaannya — jalankan Langkah 2 dari akun lama, lalu Langkah 3 lagi.' : '') + (gagal ? '\n' + gagal + ' item gagal diterima — lihat kolom CATATAN.' : '') + (pd === n ? '\n\nSemua sudah pindah. Lanjutkan: Langkah 4 · Cek status untuk petunjuk deploy aplikasi dari akun ini.' : ''), ui.ButtonSet.OK);
}
/** Langkah 4: periksa apakah kepemilikan sudah diterima */
function arPindahCek() {
  var ui = SpreadsheetApp.getUi(), to = arPindahEmail_(), sh = arSpreadsheet_().getSheetByName(AR_PINDAH_.sheet);
  if (!to || !sh || sh.getLastRow() < 2) return ui.alert('Jalankan Langkah 1 dulu.');
  var n = sh.getLastRow() - 1, v = sh.getRange(2, 1, n, 8).getValues(), t0 = Date.now(), sisa = 0;
  for (var i = 0; i < n; i++) {
    if (v[i][5] === 'PINDAH') continue; if (Date.now() - t0 > 270000) { sisa++; continue; }
    try { var o = v[i][2] === 'FOLDER' ? DriveApp.getFolderById(String(v[i][0])) : DriveApp.getFileById(String(v[i][0])), w = o.getOwner(); if (w && String(w.getEmail()).toLowerCase() === to) { v[i][5] = 'PINDAH'; v[i][6] = ''; v[i][7] = arNow_().slice(0, 16); }
      else if (typeof Drive !== 'undefined' && Drive.Permissions) { var st4 = arPindahState_(String(v[i][0]), to); v[i][5] = st4 === 'BELUM' ? 'BELUM' : st4; if (st4 === 'BELUM') v[i][6] = 'Permintaan belum tercatat — jalankan Langkah 2 dari akun lama.'; } } catch (e) { v[i][6] = String(e.message || e).slice(0, 300); }
  }
  sh.getRange(2, 1, n, 8).setValues(v);
  var pd = v.filter(function (x) { return x[5] === 'PINDAH'; }).length, nb = v.filter(function (x) { return x[5] === 'BELUM' || x[5] === 'GAGAL'; }).length, utama = v.filter(function (x) { return x[3] === 'spreadsheet utama + skrip aplikasi'; })[0];
  ui.alert('Langkah 4', pd + ' dari ' + n + ' item sudah milik ' + to + '.' + (sisa ? '\n' + sisa + ' item belum diperiksa — jalankan lagi.' : '') + (nb ? '\n\n' + nb + ' item permintaannya belum tercatat — jalankan Langkah 2 lagi dari akun lama.' : '') + (pd < n - nb && !sisa ? '\n\n' + (n - nb - pd) + ' item menunggu diterima — jalankan Langkah 3 dari akun ' + to + '.' : '') +
    (utama && utama[5] === 'PINDAH' ? '\n\nSpreadsheet utama sudah pindah. Lanjutkan dari akun ' + to + ':\n1. Ekstensi → Apps Script → Terapkan → Deployment baru (Aplikasi web, Jalankan sebagai: Saya, akses sama seperti sebelumnya).\n2. AR CSU ▸ Link aplikasi → simpan link baru, bagikan ke Section Head & Koordinator.\n3. AR CSU ▸ Pengaturan ▸ Aktifkan otomatisasi, lalu Kunci struktur & periksa hak akses.\n4. Dari akun lama: Pindah ke akun kerja ▸ Hentikan jadwal otomatis akun ini.' : ''), ui.ButtonSet.OK);
}
/** Langkah 5 (dijalankan dari akun lama): hentikan jadwal otomatis milik akun ini agar tidak berjalan ganda */
function arPindahHentikanJadwal() {
  var ui = SpreadsheetApp.getUi(), me = Session.getEffectiveUser().getEmail(), T = ScriptApp.getProjectTriggers();
  if (!T.length) return ui.alert('Tidak ada jadwal otomatis atas nama ' + me + '.');
  if (ui.alert('Hentikan jadwal otomatis', T.length + ' jadwal otomatis berjalan atas nama ' + me + '.\nHapus semuanya? Pastikan akun baru sudah menjalankan "Aktifkan otomatisasi".', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  T.forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ui.alert(T.length + ' jadwal otomatis atas nama ' + me + ' dihapus.');
}

/* =====================================================================  v2.15.6 FAKTUR PAJAK BERMASALAH (menu Pajak)
 * Kasus penggantian / pembatalan faktur pajak: surat ke Pajak pusat (Section Head) dan surat ke pelanggan (Manager) dicetak
 * dari aplikasi, status dipantau sampai FP pengganti tercatat ke invoice. Sheet "Faktur Pajak Bermasalah", satu baris per kasus. */
var AR_FPX_ = { sheet: 'Faktur Pajak Bermasalah', headerRow: 5, firstRow: 6,
  cols: [['id', 'ID KASUS', 'auto', 12], ['tgl', 'TGL DICATAT', 'auto', 12, 'date'], ['jenis', 'JENIS (PENGGANTI / PEMBATALAN)', 'auto', 14], ['pelanggan', 'PELANGGAN', 'auto', 30],
    ['faktur', 'NOMOR FAKTUR PAJAK', 'auto', 40], ['invoice', 'INVOICE', 'auto', 40], ['dpp', 'DPP (Rp)', 'auto', 16, 'money'], ['ppn', 'PPN (Rp)', 'auto', 14, 'money'],
    ['alasan', 'ALASAN', 'auto', 50], ['batas', 'BATAS PENGAJUAN PENGGANTIAN', 'auto', 12, 'date'], ['status', 'STATUS', 'auto', 22],
    ['no_pel', 'NO. SURAT KE PELANGGAN', 'auto', 26], ['tgl_pel', 'TGL SURAT KE PELANGGAN', 'auto', 12, 'date'], ['batas_pel', 'BATAS BALASAN PELANGGAN', 'auto', 12, 'date'], ['tgl_pernyataan', 'TGL SURAT PERNYATAAN DITERIMA', 'auto', 12, 'date'],
    ['no_int', 'NO. SURAT KE PAJAK PUSAT', 'auto', 26], ['tgl_int', 'TGL SURAT KE PAJAK PUSAT', 'auto', 12, 'date'], ['tgl_kirim', 'TGL DIKIRIM KE PAJAK PUSAT', 'auto', 12, 'date'],
    ['fp_baru', 'FP PENGGANTI / KETERANGAN SELESAI', 'auto', 40], ['tgl_selesai', 'TGL SELESAI', 'auto', 12, 'date'],
    ['oleh', 'DIBUAT OLEH', 'auto', 22], ['ubah', 'DIUBAH', 'auto', 15], ['data', 'DATA SURAT (JANGAN DIUBAH)', 'auto', 12]] };
var AR_FPX_DEF_ = [['FP_PUSAT_KEPADA', 'Manager Accounting & Tax', 'Surat FP ke Pajak pusat: jabatan penerima'], ['FP_PUSAT_PT', 'PT Wijaya Karya Beton Tbk', 'Surat FP ke Pajak pusat: perusahaan'],
  ['FP_PUSAT_UP', 'Bapak M. Dhandy Riyandra Putra', 'Surat FP ke Pajak pusat: u.p. (nama)'], ['FP_EMAIL_BALASAN', 'fikri.za@wika-beton.co.id', 'Surat FP ke pelanggan: email balasan surat pernyataan'],
  ['NPWP_PENJUAL', '0010611549093000', 'NPWP PT Wijaya Karya Beton Tbk (surat faktur pajak)'], ['FP_KODE_PUSAT', 'KU.03.01', 'Kode nomor surat FP ke Pajak pusat'], ['FP_KODE_PELANGGAN', 'KU.02.09', 'Kode nomor surat FP ke pelanggan']];
var AR_FPX_ST_ = ['DRAF', 'MENUNGGU PELANGGAN', 'PERNYATAAN DITERIMA', 'DIKIRIM KE PAJAK PUSAT', 'SELESAI', 'BATAL'];
function arFpxSheet_(create) {
  var ss = arSpreadsheet_(), sh = ss.getSheetByName(AR_FPX_.sheet);
  if (!sh && create) sh = setupDataSheet_(ss, AR_FPX_, 'FAKTUR PAJAK BERMASALAH (PENGGANTIAN / PEMBATALAN)', 'Dibuat aplikasi (menu Pajak ▸ Faktur Pajak bermasalah). Satu baris per kasus: surat ke pelanggan (pembatalan) → surat pernyataan → surat ke Pajak pusat → FP pengganti / dibatalkan. Ubah lewat aplikasi agar DATA SURAT tetap sesuai.', 'Monitoring Invoice', '#B45309').sh;
  if (sh) ensureSchema_(sh, AR_FPX_, null, null);
  return sh;
}
function arFpxRows_() {
  var sh = arFpxSheet_(false); if (!sh) return [];
  var m = colMap_(sh, AR_FPX_), last = lastDataRow_(sh, AR_FPX_.firstRow, [m.id || 1]); if (last < AR_FPX_.firstRow) return [];
  var v = sh.getRange(AR_FPX_.firstRow, 1, last - AR_FPX_.firstRow + 1, sh.getLastColumn()).getValues(), tz = ssTz_(), out = [];
  v.forEach(function (r, i) { var o = { _row: AR_FPX_.firstRow + i }; AR_FPX_.cols.forEach(function (c) { var j = m[c[0]], x = j ? r[j - 1] : ''; o[c[0]] = isDate_(x) ? dstr_(x, tz) : x; });
    if (!String(o.id).trim()) return; try { o.d = JSON.parse(String(o.data || '{}')); } catch (e) { o.d = {}; } delete o.data; out.push(o); });
  return out;
}
function arFpxWrite_(sh, row, o) {
  var m = colMap_(sh, AR_FPX_); o.ubah = arNow_().slice(0, 16);
  AR_FPX_.cols.forEach(function (c) { var j = m[c[0]]; if (!j || !(c[0] in o)) return; var v = o[c[0]], f = colFmt_(c), cell = sh.getRange(row, j);
    if (f === 'date') { if (/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) cell.setNumberFormat(NUMF.date).setValue(toCell_(v, 'date')); else cell.setValue(''); }
    else if (f === 'money') cell.setNumberFormat(NUMF.money).setValue(v === '' || v === null || v === undefined ? '' : Number(v) || 0);
    else cell.setNumberFormat('@').setValue(c[0] === 'data' ? JSON.stringify(v || {}) : arSafeCell_(String(v === undefined || v === null ? '' : v))); });
}
function arFpxDef_() { var o = {}; AR_FPX_DEF_.forEach(function (d) { var x = null; try { x = paramKV_(d[0]); } catch (e) { } o[d[0]] = x && x.val ? x.val : d[1]; }); return o; }
function apiFpList() { arRequireAccess_(true); var sh = arFpxSheet_(false);
  return plain_({ rows: arFpxRows_(), def: arFpxDef_(), sheetUrl: sh ? arSpreadsheet_().getUrl() + '#gid=' + sh.getSheetId() : '' }); }
function arFpxHist_(d, act, n) { d.h = (d.h || []).concat([{ t: arNow_().slice(0, 16), a: act, by: email_(), n: String(n || '').slice(0, 300) }]).slice(-60); return d; }
function arFpxIsD_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')); }
/** simpan kasus (baru / ubah). d = { id?, jenis, pelanggan, fp:[{inv,no,tgl,dpp,dppl,ppn,...}], alasan, ... seluruh isian surat } */
function apiFpSave(d) {
  var acc = arRequireMaker_(); d = d || {};
  var J = String(d.jenis || '').toUpperCase(); if (J !== 'PENGGANTI' && J !== 'PEMBATALAN') throw new Error('Pilih jenis permohonan: penggantian atau pembatalan.');
  if (!String(d.pelanggan || '').trim()) throw new Error('Pilih pelanggan.');
  var F = (d.fp || []).filter(function (x) { return String(x.no || '').replace(/\D/g, ''); }); if (!F.length) throw new Error('Pilih minimal satu faktur pajak.');
  if (String(d.alasan || '').trim().length < 5) throw new Error('Isi alasan permohonan.');
  var lock = bgLock_(), out;
  try {
    var sh = arFpxSheet_(true), rows = arFpxRows_(), x = d.id ? rows.filter(function (r) { return r.id === d.id; })[0] : null, now = arNow_();
    if (d.id && !x) throw new Error('Kasus ' + d.id + ' tidak ditemukan — muat ulang.');
    if (x && (x.status === 'SELESAI' || x.status === 'BATAL')) throw new Error('Kasus ' + x.id + ' sudah ' + x.status.toLowerCase() + ' dan tidak bisa diubah.');
    var dup = []; rows.forEach(function (r) { if (r.id === d.id || r.status === 'SELESAI' || r.status === 'BATAL') return; (r.d.fp || []).forEach(function (f) { F.forEach(function (g) { if (String(f.no).replace(/\D/g, '') === String(g.no).replace(/\D/g, '')) dup.push(g.no + ' (' + r.id + ')'); }); }); });
    if (dup.length) throw new Error('Faktur pajak sudah ada di kasus lain yang masih berjalan: ' + dup.join(', '));
    var id = x ? x.id : (function () { var y = String(now).slice(0, 4), mx = 0; rows.forEach(function (r) { var k = String(r.id).match(/^FPX-(\d{4})-(\d+)$/); if (k && k[1] === y) mx = Math.max(mx, +k[2]); }); return 'FPX-' + y + '-' + ('00' + (mx + 1)).slice(-3); })();
    var dd = JSON.parse(JSON.stringify(d)); dd.id = id; dd.fp = F; dd.h = x && x.d ? x.d.h || [] : []; arFpxHist_(dd, x ? 'UBAH' : 'BUAT', x ? 'Isian surat diubah' : 'Kasus dicatat');
    var o = { id: id, jenis: J, pelanggan: String(d.pelanggan).trim(), faktur: F.map(function (f) { return f.no; }).join('; '), invoice: F.map(function (f) { return f.inv; }).join('; '),
      dpp: F.reduce(function (t, f) { return t + (Number(f.dpp) || 0); }, 0), ppn: F.reduce(function (t, f) { return t + (Number(f.ppn) || 0); }, 0), alasan: String(d.alasan || '').slice(0, 480),
      batas: J === 'PENGGANTI' && arFpxIsD_(d.batas) ? d.batas : '', no_pel: J === 'PEMBATALAN' ? String((d.sp || {}).no || '') : '', tgl_pel: J === 'PEMBATALAN' && arFpxIsD_((d.sp || {}).tgl) ? d.sp.tgl : '',
      batas_pel: J === 'PEMBATALAN' && arFpxIsD_((d.sp || {}).batas) ? d.sp.batas : '', no_int: String((d.si || {}).no || ''), tgl_int: arFpxIsD_((d.si || {}).tgl) ? d.si.tgl : '', data: dd };
    if (!x) { o.tgl = now.slice(0, 10); o.status = 'DRAF'; o.oleh = acc.email; }
    // v2.15.7 surat yang sudah dicetak manual sebelum aplikasi: kasus langsung pada status sebenarnya
    var lg = !x && d.legacy ? d.legacy : null;
    if (lg) { var st = String(lg.status || '').toUpperCase(); if (AR_FPX_ST_.indexOf(st) < 1 || st === 'BATAL') throw new Error('Pilih status kasus saat ini.');
      if ((st === 'MENUNGGU PELANGGAN' || st === 'PERNYATAAN DITERIMA') && J !== 'PEMBATALAN') throw new Error('Status surat pelanggan hanya untuk pembatalan.');
      o.status = st; if (arFpxIsD_(lg.tgl_pernyataan)) o.tgl_pernyataan = lg.tgl_pernyataan; if (arFpxIsD_(lg.tgl_kirim)) o.tgl_kirim = lg.tgl_kirim;
      if (st === 'SELESAI') { o.tgl_selesai = arFpxIsD_(lg.tgl_selesai) ? lg.tgl_selesai : now.slice(0, 10); o.fp_baru = String(lg.fp_baru || (J === 'PENGGANTI' ? 'FP pengganti terbit (dicatat manual)' : 'FP dibatalkan')).slice(0, 300); }
      dd.legacy = lg; arFpxHist_(dd, 'IMPOR', 'Dicatat dari surat yang sudah dicetak manual · status ' + st.toLowerCase()); }
    var row = x ? x._row : (function () { var m = colMap_(sh, AR_FPX_), r = lastDataRow_(sh, AR_FPX_.firstRow, [m.id]) + 1; roomFor_(sh, r); return r; })();
    arFpxWrite_(sh, row, o); out = { ok: true, id: id };
  } finally { lock.releaseLock(); }
  return out;
}
/** tindakan status: PELANGGAN (surat ke pelanggan dikirim) · PERNYATAAN (surat pernyataan diterima) · KIRIM (dikirim ke Pajak pusat) · SELESAI · BATAL */
function apiFpStatus(id, act, p) {
  var acc = arRequireMaker_(); p = p || {}; act = String(act || '').toUpperCase();
  var lock = bgLock_(), out = { ok: true };
  try {
    var sh = arFpxSheet_(true), x = arFpxRows_().filter(function (r) { return r.id === id; })[0]; if (!x) throw new Error('Kasus ' + id + ' tidak ditemukan.');
    if (x.status === 'SELESAI' || x.status === 'BATAL') throw new Error('Kasus ' + id + ' sudah ' + x.status.toLowerCase() + '.');
    var o = {}, d = x.d || {}, tgl = arFpxIsD_(p.tgl) ? p.tgl : arNow_().slice(0, 10), n = '';
    if (act === 'PELANGGAN') { if (x.jenis !== 'PEMBATALAN') throw new Error('Surat ke pelanggan hanya untuk pembatalan.'); o.status = 'MENUNGGU PELANGGAN'; o.tgl_pel = tgl; n = 'Surat ke pelanggan dikirim ' + tgl; }
    else if (act === 'PERNYATAAN') { o.status = 'PERNYATAAN DITERIMA'; o.tgl_pernyataan = tgl; n = 'Surat pernyataan pelanggan diterima ' + tgl + (p.ket ? ' · ' + p.ket : ''); }
    else if (act === 'KIRIM') { o.status = 'DIKIRIM KE PAJAK PUSAT'; o.tgl_kirim = tgl; n = 'Surat dikirim ke Pajak pusat ' + tgl; }
    else if (act === 'SELESAI') {
      o.status = 'SELESAI'; o.tgl_selesai = tgl;
      if (x.jenis === 'PENGGANTI') {
        var L = (p.baru || []).filter(function (b) { return String(b.baru || '').replace(/\D/g, ''); }); if (!L.length) throw new Error('Isi nomor faktur pajak pengganti.');
        var reg = sheet_('Monitoring Invoice'), map = colMap_(reg, ENGINE.REG, ENGINE.REG_ALIAS), upd = [];
        L.forEach(function (b) { var no = String(b.baru).replace(/\D/g, ''), r = findRegisterRow_(reg, b.inv, map); if (!r) return;
          if (map.no_fp) reg.getRange(r, map.no_fp).setNumberFormat('@').setValue(no);
          if (map.tgl_fp && arFpxIsD_(b.tgl)) reg.getRange(r, map.tgl_fp).setNumberFormat(NUMF.date).setValue(toCell_(b.tgl, 'date'));
          upd.push(b.inv); });
        o.fp_baru = L.map(function (b) { return String(b.lama || '') + ' → ' + String(b.baru).replace(/\D/g, '') + (b.tgl ? ' (' + b.tgl + ')' : ''); }).join('; ');
        d.baru = L; n = 'FP pengganti tercatat: ' + o.fp_baru + (upd.length ? ' · Monitoring Invoice diperbarui (' + upd.length + ' invoice)' : '');
        try { arMarkDirty_(); } catch (e) { }
      } else { o.fp_baru = String(p.ket || 'FP dibatalkan').slice(0, 300); n = 'Faktur pajak dibatalkan' + (p.ket ? ': ' + p.ket : ''); }
    }
    else if (act === 'BATAL') { var a = String(p.alasan || '').trim(); if (a.length < 5) throw new Error('Isi alasan (min. 5 karakter).'); o.status = 'BATAL'; n = 'Kasus dibatalkan: ' + a; }
    else throw new Error('Tindakan tidak dikenal.');
    o.data = arFpxHist_(d, act, n); arFpxWrite_(sh, x._row, o); out.status = o.status;
  } finally { lock.releaseLock(); }
  try { arBootBust_(); } catch (e) { }
  return out;
}

/** v2.15.7 upload dokumen kasus FP: scan surat ke pelanggan / surat pernyataan pelanggan / surat ke Pajak pusat (bertanda tangan) / lainnya.
 *  File di <arsip>/Surat Faktur Pajak/<tahun>/<bulan>, tautan dicatat di DATA SURAT kasus. */
var AR_FPX_DOK_ = { PEL: 'Surat ke pelanggan', PERNYATAAN: 'Surat pernyataan pelanggan', PUSAT: 'Surat ke Pajak pusat', BUKTI: 'Bukti dari Pajak pusat / Coretax', LAIN: 'Lainnya' };
function apiFpUpload(id, jenis, file, nama) {
  var acc = arRequireMaker_(); jenis = String(jenis || '').toUpperCase(); if (!AR_FPX_DOK_[jenis]) throw new Error('Pilih jenis dokumen.');
  if (!file || !file.b64) throw new Error('Pilih file.'); var mime = String(file.mime || ''); if (!/^(application\/pdf|image\/)/.test(mime)) throw new Error('Dokumen harus PDF atau gambar.');
  var bytes = Utilities.base64Decode(file.b64); if (bytes.length > 15 * 1024 * 1024) throw new Error('File lebih dari 15 MB.');
  var x = arFpxRows_().filter(function (r) { return r.id === id; })[0]; if (!x) throw new Error('Kasus ' + id + ' tidak ditemukan.');
  var ext = (/\.(\w{2,5})$/.exec(file.name || '') || [0, mime === 'application/pdf' ? 'pdf' : 'jpg'])[1].toLowerCase(), no = jenis === 'PEL' ? x.no_pel : jenis === 'PUSAT' ? x.no_int : '';
  var base = (id + '_' + AR_FPX_DOK_[jenis] + (no ? '_' + no : '') + (nama ? '_' + nama : '') + '_' + String(x.pelanggan || '')).replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 150);
  var folder = archiveFolder_(arParameters_(), 'FPX', String(x.tgl || arNow_()).slice(0, 7)), f = folder.createFile(Utilities.newBlob(bytes, mime, base + '.' + ext)), link = f.getUrl();
  var lock = bgLock_(); try {
    var sh = arFpxSheet_(true), y = arFpxRows_().filter(function (r) { return r.id === id; })[0], d = y.d || {};
    d.docs = (d.docs || []).concat([{ k: jenis, nama: String(nama || '').slice(0, 80), link: link, file: f.getName(), tgl: arNow_().slice(0, 16), by: acc.email }]);
    arFpxWrite_(sh, y._row, { data: arFpxHist_(d, 'UPLOAD', 'Upload ' + AR_FPX_DOK_[jenis].toLowerCase() + ': ' + f.getName()) });
  } finally { lock.releaseLock(); }
  return { ok: true, link: link };
}

/** v2.21 dropdown TEMPLATE INVOICE di sheet Master Proyek disamakan dengan daftar template aplikasi (ENGINE.OPT.template).
 *  Dipasang sekali tiap daftar berubah (ditandai di Script Properties), dipanggil dari pembaruan laporan & menu. */
function arTemplateDropdown_(ss, force) {
  var key = 'TPL_DD', want = ENGINE.OPT.template.join('|'), dp = arProps_();
  if (!force && dp.getProperty(key) === want) return false;
  var mp = (ss || arSpreadsheet_()).getSheetByName('Master Proyek'); if (!mp) return false;
  var pm = colMap_(mp, ENGINE.MPRO, ENGINE.MPRO_ALIAS); if (!pm.template) return false;
  var n = Math.max(mp.getMaxRows() - ENGINE.MPRO.firstRow + 1, 1);
  mp.getRange(ENGINE.MPRO.firstRow, pm.template, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ENGINE.OPT.template, true).setAllowInvalid(true)
    .setHelpText('UMUM = retensi di awal. IKK / KIDOH = retensi di akhir. WIKA-HARBOUR = format Payment Certificate WIKA Harbour (retensi tercetak di atas, dasar PPh progres penuh). FAJARPUTERA / WIKA-WITON = format khusus pelanggan.').build());
  dp.setProperty(key, want); return true;
}
/** menu: perbarui pilihan template di Master Proyek sekarang */
function arTemplateDropdownMenu() { arRequireAccess_(); arTemplateDropdown_(arSpreadsheet_(), true); SpreadsheetApp.getUi().alert('Pilihan TEMPLATE INVOICE di Master Proyek sudah diperbarui: ' + ENGINE.OPT.template.join(', ') + '.'); }

/* =====================================================================  v2.21 FAKTUR PAJAK MASUKAN (menu Pajak ▸ Faktur Pajak Masukan)
 * Pembatalan FP dari vendor (WIKA Beton sebagai pembeli) — tugas cadangan, BUKAN data AR:
 * disimpan di FILE SPREADSHEET TERPISAH (Parameter FILE_FP_MASUKAN_ID), tidak menyentuh spreadsheet AR / piutang / laporan.
 * Alur: draf → permohonan ke HO (Pajak pusat) → HO konfirmasi belum dikreditkan → surat pernyataan WIKA Beton ke vendor → vendor membatalkan → selesai. */
var AR_FPM_ = { sheet: 'FP Masukan', headerRow: 5, firstRow: 6,
  cols: [['id', 'ID KASUS', 'auto', 12], ['tgl', 'TGL DICATAT', 'auto', 12, 'date'], ['vendor', 'VENDOR (PENJUAL)', 'auto', 30], ['npwp', 'NPWP VENDOR', 'auto', 20],
    ['faktur', 'NOMOR FAKTUR PAJAK', 'auto', 40], ['invoice', 'INVOICE / PO VENDOR', 'auto', 30], ['dpp', 'DPP (Rp)', 'auto', 16, 'money'], ['ppn', 'PPN (Rp)', 'auto', 14, 'money'],
    ['alasan', 'ALASAN PEMBATALAN', 'auto', 50], ['status', 'STATUS', 'auto', 24],
    ['no_ho', 'NO. SURAT KE HO', 'auto', 26], ['tgl_ho', 'TGL SURAT KE HO', 'auto', 12, 'date'], ['tgl_kirim_ho', 'TGL DIKIRIM KE HO', 'auto', 12, 'date'],
    ['tgl_konf', 'TGL KONFIRMASI HO', 'auto', 12, 'date'], ['konf', 'KONFIRMASI / ARAHAN HO', 'auto', 40],
    ['no_pv', 'NO. SURAT PERNYATAAN', 'auto', 26], ['tgl_pv', 'TGL SURAT PERNYATAAN', 'auto', 12, 'date'], ['tgl_vendor', 'TGL DIKIRIM KE VENDOR', 'auto', 12, 'date'],
    ['tgl_selesai', 'TGL SELESAI', 'auto', 12, 'date'], ['ket_selesai', 'KETERANGAN SELESAI', 'auto', 40],
    ['oleh', 'DIBUAT OLEH', 'auto', 22], ['ubah', 'DIUBAH', 'auto', 15], ['data', 'DATA SURAT (JANGAN DIUBAH)', 'auto', 12]] };
var AR_FPM_ST_ = ['DRAF', 'DIKIRIM KE HO', 'HO KONFIRMASI', 'DIKIRIM KE VENDOR', 'SELESAI', 'BATAL'];
var AR_FPM_DOK_ = { HO: 'Surat ke HO', KONF: 'Konfirmasi / balasan HO', PV: 'Surat pernyataan ke vendor', BUKTI: 'Bukti pembatalan (vendor / Coretax)', LAIN: 'Lainnya' };
/** file terpisah: dibuka bila sudah ada, dibuat hanya bila create = true */
function arFpmSS_(create) {
  var x = paramKV_('FILE_FP_MASUKAN_ID');
  if (!(x && x.val) && !create) return null;
  var ss = derivedFile_('FILE_FP_MASUKAN_ID', 'Faktur Pajak Masukan — CSU');
  if (!ss.getSheetByName(AR_FPM_.sheet)) {
    setupDataSheet_(ss, AR_FPM_, 'FAKTUR PAJAK MASUKAN — PEMBATALAN FP DARI VENDOR', 'Dibuat aplikasi AR CSU (menu Pajak ▸ Faktur Pajak Masukan), terpisah dari data AR. Satu baris per kasus: permohonan ke HO → konfirmasi HO → surat pernyataan ke vendor → FP dibatalkan vendor. Ubah lewat aplikasi agar DATA SURAT tetap sesuai.', '', '#7C3AED');
    dropDefaultSheet_(ss);
  }
  return ss;
}
function arFpmSheet_(create) { var ss = arFpmSS_(create); if (!ss) return null; var sh = ss.getSheetByName(AR_FPM_.sheet); if (sh) ensureSchema_(sh, AR_FPM_, null, null); return sh; }
function arFpmRows_(sh) {
  sh = sh || arFpmSheet_(false); if (!sh) return [];
  var m = colMap_(sh, AR_FPM_), last = lastDataRow_(sh, AR_FPM_.firstRow, [m.id || 1]); if (last < AR_FPM_.firstRow) return [];
  var v = sh.getRange(AR_FPM_.firstRow, 1, last - AR_FPM_.firstRow + 1, sh.getLastColumn()).getValues(), tz = ssTz_(), out = [];
  v.forEach(function (r, i) { var o = { _row: AR_FPM_.firstRow + i }; AR_FPM_.cols.forEach(function (c) { var j = m[c[0]], x = j ? r[j - 1] : ''; o[c[0]] = isDate_(x) ? dstr_(x, tz) : x; });
    if (!String(o.id).trim()) return; try { o.d = JSON.parse(String(o.data || '{}')); } catch (e) { o.d = {}; } delete o.data; out.push(o); });
  return out;
}
function arFpmWrite_(sh, row, o) {
  var m = colMap_(sh, AR_FPM_); o.ubah = arNow_().slice(0, 16);
  AR_FPM_.cols.forEach(function (c) { var j = m[c[0]]; if (!j || !(c[0] in o)) return; var v = o[c[0]], f = colFmt_(c), cell = sh.getRange(row, j);
    if (f === 'date') { if (/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) cell.setNumberFormat(NUMF.date).setValue(toCell_(v, 'date')); else cell.setValue(''); }
    else if (f === 'money') cell.setNumberFormat(NUMF.money).setValue(v === '' || v === null || v === undefined ? '' : Number(v) || 0);
    else cell.setNumberFormat('@').setValue(c[0] === 'data' ? JSON.stringify(v || {}) : arSafeCell_(String(v === undefined || v === null ? '' : v))); });
}
function apiFpmList() { arRequireAccess_(true); var ss = arFpmSS_(false), sh = ss ? ss.getSheetByName(AR_FPM_.sheet) : null;
  return plain_({ rows: sh ? arFpmRows_(sh) : [], def: arFpxDef_(), sheetUrl: ss ? ss.getUrl() : '' }); }
/** simpan kasus (baru / ubah). d = { id?, vendor:{nama,npwp,alamat}, fp:[{no,tgl,inv,dpp,ppn}], alasan, ket, si:{no,tgl}, sv:{no,tgl} } */
function apiFpmSave(d) {
  var acc = arRequireMaker_(); d = d || {};
  var V = d.vendor || {}; if (String(V.nama || '').trim().length < 3) throw new Error('Isi nama vendor (penjual).');
  if (String(V.npwp || '').replace(/\D/g, '').length < 15) throw new Error('Isi NPWP vendor (15/16 digit).');
  var F = (d.fp || []).filter(function (x) { return String(x.no || '').replace(/\D/g, ''); }).map(function (x) { return { no: String(x.no).replace(/\D/g, ''), tgl: arFpxIsD_(x.tgl) ? x.tgl : '', inv: String(x.inv || '').trim().slice(0, 60), dpp: Math.round(Number(x.dpp) || 0), ppn: Math.round(Number(x.ppn) || 0) }; });
  if (!F.length) throw new Error('Isi minimal satu faktur pajak.');
  if (F.some(function (f) { return f.no.length < 13; })) throw new Error('Nomor faktur pajak minimal 13 digit.');
  if (String(d.alasan || '').trim().length < 5) throw new Error('Isi alasan pembatalan.');
  var lock = bgLock_(), out;
  try {
    var sh = arFpmSheet_(true), rows = arFpmRows_(sh), x = d.id ? rows.filter(function (r) { return r.id === d.id; })[0] : null, now = arNow_();
    if (d.id && !x) throw new Error('Kasus ' + d.id + ' tidak ditemukan — muat ulang.');
    if (x && (x.status === 'SELESAI' || x.status === 'BATAL')) throw new Error('Kasus ' + x.id + ' sudah ' + x.status.toLowerCase() + ' dan tidak bisa diubah.');
    var dup = []; rows.forEach(function (r) { if (r.id === d.id || r.status === 'SELESAI' || r.status === 'BATAL') return; (r.d.fp || []).forEach(function (f) { F.forEach(function (g) { if (String(f.no) === g.no) dup.push(g.no + ' (' + r.id + ')'); }); }); });
    if (dup.length) throw new Error('Faktur pajak sudah ada di kasus lain yang masih berjalan: ' + dup.join(', '));
    var id = x ? x.id : (function () { var y = String(now).slice(0, 4), mx = 0; rows.forEach(function (r) { var k = String(r.id).match(/^FPM-(\d{4})-(\d+)$/); if (k && k[1] === y) mx = Math.max(mx, +k[2]); }); return 'FPM-' + y + '-' + ('00' + (mx + 1)).slice(-3); })();
    var dd = JSON.parse(JSON.stringify(d)); dd.id = id; dd.fp = F; dd.h = x && x.d ? x.d.h || [] : []; arFpxHist_(dd, x ? 'UBAH' : 'BUAT', x ? 'Isian surat diubah' : 'Kasus dicatat');
    var o = { id: id, vendor: String(V.nama).trim(), npwp: String(V.npwp).replace(/\D/g, ''), faktur: F.map(function (f) { return f.no; }).join('; '), invoice: F.map(function (f) { return f.inv; }).filter(String).join('; '),
      dpp: F.reduce(function (t, f) { return t + f.dpp; }, 0), ppn: F.reduce(function (t, f) { return t + f.ppn; }, 0), alasan: String(d.alasan || '').slice(0, 480),
      no_ho: String((d.si || {}).no || ''), tgl_ho: arFpxIsD_((d.si || {}).tgl) ? d.si.tgl : '', no_pv: String((d.sv || {}).no || ''), tgl_pv: arFpxIsD_((d.sv || {}).tgl) ? d.sv.tgl : '', data: dd };
    if (!x) { o.tgl = now.slice(0, 10); o.status = 'DRAF'; o.oleh = acc.email; }
    var row = x ? x._row : (function () { var m = colMap_(sh, AR_FPM_), r = lastDataRow_(sh, AR_FPM_.firstRow, [m.id]) + 1; roomFor_(sh, r); return r; })();
    arFpmWrite_(sh, row, o); out = { ok: true, id: id };
  } finally { lock.releaseLock(); }
  return out;
}
/** tindakan status: HO (permohonan dikirim ke HO) · KONF (HO konfirmasi belum dikreditkan / arahan) · VENDOR (pernyataan dikirim ke vendor) · SELESAI · BATAL */
function apiFpmStatus(id, act, p) {
  arRequireMaker_(); p = p || {}; act = String(act || '').toUpperCase();
  var lock = bgLock_(), out = { ok: true };
  try {
    var sh = arFpmSheet_(true), x = arFpmRows_(sh).filter(function (r) { return r.id === id; })[0]; if (!x) throw new Error('Kasus ' + id + ' tidak ditemukan.');
    if (x.status === 'SELESAI' || x.status === 'BATAL') throw new Error('Kasus ' + id + ' sudah ' + x.status.toLowerCase() + '.');
    var o = {}, d = x.d || {}, tgl = arFpxIsD_(p.tgl) ? p.tgl : arNow_().slice(0, 10), n = '', ket = String(p.ket || '').trim().slice(0, 300);
    if (act === 'HO') { o.status = 'DIKIRIM KE HO'; o.tgl_kirim_ho = tgl; n = 'Permohonan dikirim ke HO ' + tgl; }
    else if (act === 'KONF') { if (x.status !== 'DIKIRIM KE HO') throw new Error('Kirim permohonan ke HO dulu.'); o.status = 'HO KONFIRMASI'; o.tgl_konf = tgl; o.konf = ket || 'FP belum dikreditkan — pembatalan dapat dilanjutkan'; n = 'Konfirmasi HO ' + tgl + ': ' + o.konf; }
    else if (act === 'VENDOR') { if (x.status !== 'HO KONFIRMASI') throw new Error('Tunggu konfirmasi HO bahwa FP belum dikreditkan.'); o.status = 'DIKIRIM KE VENDOR'; o.tgl_vendor = tgl; n = 'Surat pernyataan dikirim ke vendor ' + tgl; }
    else if (act === 'SELESAI') { if (x.status !== 'DIKIRIM KE VENDOR') throw new Error('Kirim surat pernyataan ke vendor dulu.'); o.status = 'SELESAI'; o.tgl_selesai = tgl; o.ket_selesai = ket || 'FP dibatalkan vendor'; n = 'FP dibatalkan vendor ' + tgl + (ket ? ': ' + ket : ''); }
    else if (act === 'BATAL') { if (ket.length < 5) throw new Error('Isi alasan (min. 5 karakter).'); o.status = 'BATAL'; o.ket_selesai = ket; n = 'Kasus dibatalkan: ' + ket; }
    else throw new Error('Tindakan tidak dikenal.');
    o.data = arFpxHist_(d, act, n); arFpmWrite_(sh, x._row, o); out.status = o.status;
  } finally { lock.releaseLock(); }
  return out;
}
/** upload dokumen kasus FP masukan → <arsip>/Surat Faktur Pajak/<tahun>/<bulan>, tautan di DATA SURAT */
function apiFpmUpload(id, jenis, file, nama) {
  var acc = arRequireMaker_(); jenis = String(jenis || '').toUpperCase(); if (!AR_FPM_DOK_[jenis]) throw new Error('Pilih jenis dokumen.');
  if (!file || !file.b64) throw new Error('Pilih file.'); var mime = String(file.mime || ''); if (!/^(application\/pdf|image\/)/.test(mime)) throw new Error('Dokumen harus PDF atau gambar.');
  var bytes = Utilities.base64Decode(file.b64); if (bytes.length > 15 * 1024 * 1024) throw new Error('File lebih dari 15 MB.');
  var x = arFpmRows_().filter(function (r) { return r.id === id; })[0]; if (!x) throw new Error('Kasus ' + id + ' tidak ditemukan.');
  var ext = (/\.(\w{2,5})$/.exec(file.name || '') || [0, mime === 'application/pdf' ? 'pdf' : 'jpg'])[1].toLowerCase();
  var base = (id + '_FP Masukan_' + AR_FPM_DOK_[jenis] + (nama ? '_' + nama : '') + '_' + String(x.vendor || '')).replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 150);
  var folder = archiveFolder_(arParameters_(), 'FPX', String(x.tgl || arNow_()).slice(0, 7)), f = folder.createFile(Utilities.newBlob(bytes, mime, base + '.' + ext)), link = f.getUrl();
  var lock = bgLock_(); try {
    var sh = arFpmSheet_(true), y = arFpmRows_(sh).filter(function (r) { return r.id === id; })[0], d = y.d || {};
    d.docs = (d.docs || []).concat([{ k: jenis, nama: String(nama || '').slice(0, 80), link: link, file: f.getName(), tgl: arNow_().slice(0, 16), by: acc.email }]);
    arFpmWrite_(sh, y._row, { data: arFpxHist_(d, 'UPLOAD', 'Upload ' + AR_FPM_DOK_[jenis].toLowerCase() + ': ' + f.getName()) });
  } finally { lock.releaseLock(); }
  return { ok: true, link: link };
}

/* =====================================================================  v2.22 TANDA TERIMA DOKUMEN KE PELANGGAN (menu Penagihan ▸ Tanda Terima Dokumen)
 * Invoice/kwitansi asli + faktur pajak diserahkan ke pelanggan (owner) dengan tanda terima — tab baru "Tanda Terima" di spreadsheet AR.
 * Sheet lain tidak diubah: Monitoring Invoice hanya diisi TGL TANDA TERIMA (dan TGL SUBMIT DOKUMEN bila masih kosong) saat scan bertanda tangan pelanggan diunggah.
 * Alur: DRAF (otomatis begitu invoice bertanda tangan & faktur pajak diunggah) → DICETAK (nomor & tanggal diberikan saat cetak) → DITERIMA (scan TTD pelanggan) · BATAL.
 * Nomor: TT/4C.<urut 4 digit per tahun>/<NPP>/<tahun>. */
var AR_TTD_ = { sheet: 'Tanda Terima', headerRow: 5, firstRow: 6,
  cols: [['id', 'ID', 'auto', 13], ['nomor', 'NOMOR TANDA TERIMA', 'auto', 30], ['tgl', 'TGL CETAK', 'auto', 12, 'date'], ['npp', 'NO. NPP', 'auto', 13], ['pelanggan', 'PELANGGAN (PENERIMA)', 'auto', 30],
    ['invoice', 'NO. INVOICE', 'auto', 40], ['jumlah', 'JUMLAH (Rp)', 'auto', 16, 'money'], ['lampiran', 'LAMPIRAN', 'auto', 40], ['status', 'STATUS', 'auto', 12], ['cetak', 'CETAKAN KE', 'auto', 8, 'int'],
    ['tgl_terima', 'TGL DITERIMA PELANGGAN', 'auto', 12, 'date'], ['penerima', 'NAMA PENERIMA', 'auto', 24], ['scan', 'LINK SCAN BERTANDA TANGAN', 'auto', 24], ['ket', 'KETERANGAN', 'auto', 34],
    ['oleh', 'DIBUAT OLEH', 'auto', 22], ['ubah', 'DIUBAH', 'auto', 15], ['data', 'DATA (JANGAN DIUBAH)', 'auto', 12]] };
/* v2.27 Tanda terima Bank Garansi — baris di tab Tanda Terima yang sama (DATA.jenis 'BG' = penyerahan ke bouwheer, 'BGK' = pengembalian dari bouwheer), nomor satu urutan dengan tanda terima invoice.
 * Scan ber-TTD → Lokasi BG asli di Monitoring BG tercatat DI BOUWHEER / DI KANTOR. Monitoring Invoice tidak disentuh. */
var AR_TTD_LAMP_BG_ = { asli: 'Asli Bank Garansi / Surety Bond', copy: 'Copy' };
function arTtIsBg_(d) { return !!d && (d.jenis === 'BG' || d.jenis === 'BGK'); }
function arTtDmy_(s) { s = String(s || ''); return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(8, 10) + '.' + s.slice(5, 7) + '.' + s.slice(0, 4) : ''; }
/** baris BG: keterangan 'JAMINAN PELAKSANAAN ATAS SPK NO. … TGL …' + 'BANK … · BERLAKU … S/D …' */
function arTtBgRow_(b, M) {
  var p = (M && M.pro && b.npp && M.pro[b.npp]) || {}, k = String(b.kontrak || p.kontrak || '').trim(), d = String(p.dok_dasar || '').toUpperCase(), tg = arTtDmy_(arTtIsoOf_(p.tgl_kontrak));
  var jd = /SPK/.test(d) || (!d && /\/SPK\//i.test(k)) ? 'SPK' : /^PO\b|PURCHASE/.test(d) ? 'PO' : /LOA|LETTER OF/.test(d) ? 'LOA' : 'KONTRAK';
  var jn = String(b.jenis || '').replace(/^\s*jaminan\s+/i, '').trim(), ur = ('JAMINAN ' + (jn || 'BANK GARANSI') + (k ? ' ATAS ' + jd + ' NO. ' + k + (tg && k === String(p.kontrak || '').trim() ? ' TGL ' + tg : '') : b.npp ? ' ATAS NPP ' + b.npp : '')).toUpperCase();
  var sub = (String(b.bank || '').trim() + (b.mulai || b.sampai ? ' · BERLAKU ' + (arTtDmy_(b.mulai) || '-') + ' S/D ' + (arTtDmy_(b.sampai) || '-') : '')).replace(/^ · /, '').toUpperCase();
  return { nomor: String(b.no_bg || '').trim(), bg: String(b.id), uraian: ur, sub: sub, total: Math.round(Number(b.nilai) || 0) };
}
function arTtBgKepada_(b, M) {
  var p = (M && M.pro && b.npp && M.pro[b.npp]) || null, pl = p && M.pel ? M.pel[p.pelanggan] : null;
  if (!pl && M && M.pel) { var u = String(b.kepada || '').toUpperCase().replace(/[.,]/g, '').replace(/\s+/g, ' ').trim(); Object.keys(M.pel).forEach(function (n) { var q = M.pel[n]; if (!pl && [q.nama, q.inv].some(function (x) { return String(x || '').toUpperCase().replace(/[.,]/g, '').replace(/\s+/g, ' ').trim() === u; })) pl = q; }); }
  return { nama: String(b.kepada || (pl && (pl.inv || pl.nama)) || ''), kode: pl ? String(pl.kode_bp || '').trim() : '', alamat: [], pel: pl ? String(pl.nama || '') : '' };
}
/** BG yang bisa masuk tanda terima: penyerahan = BG aktif bernomor yang belum di bouwheer; pengembalian = BG asli tercatat di bouwheer / diminta kembali */
function arTtBgOk_(b, jenis) {
  if (!String(b.no_bg || '').trim()) return 'belum ada nomor BG';
  var L = (b.d && b.d.lok) || [], l = L.length ? L[L.length - 1].k : '';
  if (jenis === 'BG') return b.status !== 'AKTIF' ? 'berstatus ' + String(b.status).toLowerCase() : l === 'BOUWHEER' ? 'BG asli sudah tercatat di bouwheer' : '';
  return ['DRAF', 'DIKIRIM KE PUSAT', 'BATAL'].indexOf(String(b.status)) >= 0 ? 'berstatus ' + String(b.status).toLowerCase() : (l === 'BOUWHEER' || l === 'DIMINTA') ? '' : 'BG asli tidak tercatat di bouwheer';
}
function apiTtSaveBg_(d, acc) {
  var jenis = d.jenis === 'BGK' ? 'BGK' : 'BG', ids = (d.ids || []).map(function (x) { return String(x || '').trim(); }).filter(String).slice(0, 20);
  if (!ids.length) throw new Error('Pilih minimal satu bank garansi.');
  var all = bgRows_(), M = computeLight_().ctx.M, bgs = [];
  ids.forEach(function (id) { if (bgs.some(function (b) { return b.id === id; })) return; var b = all.filter(function (r) { return r.id === id; })[0]; if (!b) throw new Error('BG ' + id + ' tidak ditemukan — muat ulang.');
    var why = arTtBgOk_(b, jenis); if (why) throw new Error((b.no_bg || b.id) + ': ' + why + '.'); bgs.push(b); });
  var kp = function (b) { return String(b.kepada || '').toUpperCase().replace(/[.,]/g, '').replace(/\s+/g, ' ').trim(); };
  if (bgs.some(function (b) { return kp(b) !== kp(bgs[0]); })) throw new Error('Satu tanda terima hanya untuk BG dengan bouwheer (ditujukan kepada) yang sama.');
  var nps = {}; bgs.forEach(function (b) { if (String(b.npp || '').trim()) nps[String(b.npp).trim()] = 1; }); nps = Object.keys(nps);
  if (nps.length > 1) throw new Error('Satu tanda terima hanya untuk satu NPP (' + nps.join(', ') + ').');
  var npp = nps[0] || '', L = d.lamp || {}, lamp = { asli: L.asli ? 1 : 0, copy: L.copy ? 1 : 0, lain: String(L.lain || '').trim().slice(0, 60) };
  var lock = arLock_(), out; lock.waitLock(28000);
  try {
    var sh = arTtSheet_(true), rows = arTtRows_(sh), x = d.id ? arTtGet_(rows, d.id) : null;
    if (x && (x.status === 'DITERIMA' || x.status === 'BATAL')) throw new Error('Tanda terima ' + (x.nomor || x.id) + ' sudah ' + x.status.toLowerCase() + ' dan tidak bisa diubah.');
    if (x && x.d.jenis !== jenis) throw new Error('Jenis tanda terima tidak bisa diubah.');
    bgs.forEach(function (b) { rows.forEach(function (r) { if (x && r.id === x.id) return; if (r.status === 'BATAL' || r.status === 'DITERIMA' || r.d.jenis !== jenis) return;
      if ((r.d.rows || []).some(function (q) { return q.bg === b.id; })) throw new Error((b.no_bg || b.id) + ' sudah ada di tanda terima ' + (r.nomor || r.id) + ' (' + r.status.toLowerCase() + ').'); }); });
    var R = bgs.map(function (b) { return arTtBgRow_(b, M); }), kep = arTtBgKepada_(bgs[0], M);
    if (x) { var dd = x.d; dd.rows = R; dd.lamp = lamp; dd.kepada = kep; arFpxHist_(dd, 'UBAH', 'Isi diubah: ' + R.length + ' BG'); var o = arTtPack_(dd); o.npp = npp; o.pelanggan = kep.pel || kep.nama; arTtWrite_(sh, x._row, o); out = { ok: true, id: x.id }; }
    else {
      var id = arTtNewId_(rows), d2 = { jenis: jenis, rows: R, lamp: lamp, kepada: kep, h: [] }; arFpxHist_(d2, 'BUAT', 'Dibuat manual: ' + (jenis === 'BGK' ? 'pengembalian ' : 'penyerahan ') + R.length + ' BG');
      var o2 = arTtPack_(d2); o2.id = id; o2.npp = npp; o2.pelanggan = kep.pel || kep.nama; o2.status = 'DRAF'; o2.cetak = 0; o2.oleh = acc.email;
      var m = colMap_(sh, AR_TTD_), row = lastDataRow_(sh, AR_TTD_.firstRow, [m.id]) + 1; roomFor_(sh, row); arTtWrite_(sh, row, o2); out = { ok: true, id: id };
    }
  } finally { lock.releaseLock(); }
  out.pindah = 0; return out;
}
var AR_TTD_LAMP_ = { inv: 'Faktur/Invoice/Kuitansi (asli)', fp: 'Faktur Pajak (asli)', po: 'PO (copy)', ttb: 'Tanda Terima Barang (asli)' };
function arTtSheet_(create) {
  var ss = arSpreadsheet_(), sh = ss.getSheetByName(AR_TTD_.sheet);
  if (!sh && create) {
    sh = setupDataSheet_(ss, AR_TTD_, 'TANDA TERIMA DOKUMEN KE PELANGGAN', 'Dibuat aplikasi (menu Penagihan ▸ Tanda Terima Dokumen). Satu baris per tanda terima: DRAF (otomatis setelah invoice bertanda tangan & faktur pajak diunggah) → DICETAK (nomor & tanggal saat cetak) → DITERIMA (scan bertanda tangan pelanggan; TGL TANDA TERIMA di Monitoring Invoice ikut terisi). Ubah lewat aplikasi agar DATA tetap sesuai.', 'Monitoring Invoice', '#0B7B77').sh;
    try { sh.getRange(AR_TTD_.firstRow, 1, Math.max(sh.getMaxRows() - AR_TTD_.firstRow, 1), AR_TTD_.cols.length).setFontFamily('Arial').setFontSize(9).setVerticalAlignment('top'); } catch (e) { }
  }
  if (sh) ensureSchema_(sh, AR_TTD_, null, null);
  return sh;
}
function arTtRows_(sh) {
  if (!sh) return [];
  var m = colMap_(sh, AR_TTD_), last = lastDataRow_(sh, AR_TTD_.firstRow, [m.id || 1]); if (last < AR_TTD_.firstRow) return [];
  var v = sh.getRange(AR_TTD_.firstRow, 1, last - AR_TTD_.firstRow + 1, sh.getLastColumn()).getValues(), tz = ssTz_(), out = [];
  v.forEach(function (r, i) { var o = { _row: AR_TTD_.firstRow + i }; AR_TTD_.cols.forEach(function (c) { var j = m[c[0]], x = j ? r[j - 1] : ''; o[c[0]] = isDate_(x) ? dstr_(x, tz) : x; });
    if (!String(o.id).trim()) return; try { o.d = JSON.parse(String(o.data || '{}')); } catch (e) { o.d = {}; } if (!o.d.rows) o.d.rows = []; delete o.data; out.push(o); });
  if (m.scan && out.length) { try { var rt = sh.getRange(AR_TTD_.firstRow, m.scan, v.length, 1).getRichTextValues(); out.forEach(function (o) { var x = rt[o._row - AR_TTD_.firstRow][0], u = x && x.getLinkUrl(); if (u) o.scan = u; }); } catch (e) { } }
  return out;
}
/** v2.27 kolom LINK SCAN: tampil "Lihat scan" (tautan), URL tetap terbaca aplikasi */
function arTtScanCell_(cell, url) {
  url = String(url || '').trim();
  if (!/^https?:\/\//.test(url)) { cell.setNumberFormat('@').setValue(arSafeCell_(url)); return; }
  cell.setNumberFormat('@').setRichTextValue(SpreadsheetApp.newRichTextValue().setText('Lihat scan').setLinkUrl(url).build());
}
/** v2.27 nomor & ID tanda terima tidak dipakai ulang walau barisnya dihapus */
function arTtMax_(y) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TT_MAX_' + y) || '{}') || {}; } catch (e) { return {}; } }
function arTtMaxSet_(y, k, n) { try { var o = arTtMax_(y); if ((+o[k] || 0) < n) { o[k] = n; PropertiesService.getScriptProperties().setProperty('TT_MAX_' + y, JSON.stringify(o)); } } catch (e) { } }
/** hapus baris tanda terima (urut dari bawah agar nomor baris tidak bergeser); catat dulu nomor tertinggi */
function arTtDel_(sh, rows) {
  rows.forEach(function (r) { var k = String(r.id).match(/^TT-(\d{4})-(\d+)$/); if (k) arTtMaxSet_(k[1], 'id', +k[2]); var q = String(r.nomor || '').match(/(\d+)\/[^\/]+\/(\d{4})$/); if (q) arTtMaxSet_(q[2], 'no', +q[1]); });
  if (rows.length && sh.getMaxRows() - rows.length <= AR_TTD_.firstRow) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1); // sheet tidak boleh kehabisan baris
  rows.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (n) { sh.deleteRow(n); });
}
function arTtWrite_(sh, row, o) {
  var m = colMap_(sh, AR_TTD_); o.ubah = arNow_().slice(0, 16);
  AR_TTD_.cols.forEach(function (c) { var j = m[c[0]]; if (!j || !(c[0] in o)) return; var v = o[c[0]], f = colFmt_(c), cell = sh.getRange(row, j);
    if (f === 'date') { if (/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) cell.setNumberFormat(NUMF.date).setValue(toCell_(v, 'date')); else cell.setValue(''); }
    else if (f === 'money' || f === 'int') cell.setNumberFormat(NUMF[f]).setValue(v === '' || v === null || v === undefined ? '' : Math.round(Number(v) || 0));
    else if (c[0] === 'scan') arTtScanCell_(cell, v);
    else cell.setNumberFormat('@').setValue(c[0] === 'data' ? JSON.stringify(v || {}) : arSafeCell_(String(v === undefined || v === null ? '' : v))); });
}
function arTtIsoOf_(v) { if (isDate_(v)) return dstr_(v, ssTz_()); var s = String(v || '').trim(); return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : ''; }
/** isi baris tanda terima dari data invoice terkini (uraian, nilai incl. PPN, no. dokumen SAP) */
/** v2.26 keterangan tanda terima singkat: "TAGIHAN TERMIN KE-1 ATAS SPK NO. … TGL dd.mm.yyyy" (tanpa nomor kontrak → NPP) */
function arTtKet_(invke, jenis, npp, kontrak, dok, tgl) {
  var R = { I: 1, V: 5, X: 10, L: 50, C: 100 }, rom = function (s) { var n = 0; s = s.toUpperCase(); for (var j = 0; j < s.length; j++) { var a = R[s[j]], b = R[s[j + 1]] || 0; n += a < b ? -a : a; } return n; };
  var t = String(invke || jenis || 'Tagihan').trim(), m = t.match(/^(termin|progres|tahap|angsuran)\s*(?:ke[-\s]*)?([ivxlc]+|\d+)\b(.*)$/i);
  if (m) t = m[1] + ' KE-' + (/^\d+$/.test(m[2]) ? +m[2] : rom(m[2])) + m[3];
  if (!/^tagihan\b/i.test(t)) t = 'Tagihan ' + t;
  var k = String(kontrak || '').trim(), d = String(dok || '').toUpperCase(), tg = /^\d{4}-\d{2}-\d{2}/.test(String(tgl || '')) ? String(tgl).slice(8, 10) + '.' + String(tgl).slice(5, 7) + '.' + String(tgl).slice(0, 4) : '';
  var jd = /SPK/.test(d) || (!d && /\/SPK\//i.test(k)) ? 'SPK' : /^PO\b|PURCHASE/.test(d) ? 'PO' : /LOA|LETTER OF/.test(d) ? 'LOA' : 'KONTRAK';
  return (t + (k ? ' ATAS ' + jd + ' NO. ' + k + (tg ? ' TGL ' + tg : '') : npp ? ' ATAS NPP ' + npp : '')).toUpperCase();
}
function arTtInvRow_(i) { var p = i._pro || {};
  var ur = arTtKet_(i.invke, i.jenis, i.npp, p.kontrak, p.dok_dasar, arTtIsoOf_(p.tgl_kontrak));
  return { nomor: String(i.nomor), uraian: ur, total: Math.round(Number(i._a && i._a.total) || 0), sap: String(i.sap_doc || '').trim(), tgl: arTtIsoOf_(i.tgl) }; }
function arTtKepada_(i) { var p = i._pel || {}; return { nama: String(p.inv || p.nama || i.pelanggan || ''), kode: String(p.kode_bp || '').trim(), alamat: [p.a1, p.a2, p.a3].map(function (x) { return String(x || '').trim(); }).filter(String) }; }
function arTtNewId_(rows) { var y = arNow_().slice(0, 4), mx = +arTtMax_(y).id || 0; rows.forEach(function (r) { var k = String(r.id).match(/^TT-(\d{4})-(\d+)$/); if (k && k[1] === y) mx = Math.max(mx, +k[2]); }); return 'TT-' + y + '-' + ('00' + (mx + 1)).slice(-3); }
function arTtNomor_(rows, npp, tgl) { var y = String(tgl).slice(0, 4), mx = +arTtMax_(y).no || 0, pre = String(arParameters_().PREFIX_TANDA_TERIMA || 'TT/4C.');
  rows.forEach(function (r) { var k = String(r.nomor || '').match(/(\d+)\/[^\/]+\/(\d{4})$/); if (k && k[2] === y) mx = Math.max(mx, +k[1]); });
  return pre + ('000' + (mx + 1)).slice(-4) + '/' + npp + '/' + y; }
/** kolom ringkas di sheet dari DATA */
function arTtPack_(d) {
  if (arTtIsBg_(d)) { var Lb = d.lamp || {}, lb = Object.keys(AR_TTD_LAMP_BG_).filter(function (k) { return Lb[k]; }).map(function (k) { return AR_TTD_LAMP_BG_[k]; });
    if (String(Lb.lain || '').trim()) lb.push('Lain-lain: ' + String(Lb.lain).trim());
    return { invoice: (d.jenis === 'BGK' ? 'PENGEMBALIAN BG: ' : 'BG: ') + d.rows.map(function (r) { return r.nomor; }).join('; '), jumlah: d.rows.reduce(function (t, r) { return t + (Number(r.total) || 0); }, 0), lampiran: lb.join('; '), data: d }; }
  var L = d.lamp || {}, lp = Object.keys(AR_TTD_LAMP_).filter(function (k) { return L[k]; }).map(function (k) { return AR_TTD_LAMP_[k]; });
  if (String(L.lain || '').trim()) lp.push('Lain-lain: ' + String(L.lain).trim());
  return { invoice: d.rows.map(function (r) { return r.nomor; }).join('; '), jumlah: d.rows.reduce(function (t, r) { return t + (Number(r.total) || 0); }, 0), lampiran: lp.join('; '), data: d };
}
function arTtCtxInv_(ctx, nomor) { var k = ENGINE.normInv(nomor); return ctx.invs.filter(function (i) { return ENGINE.normInv(i.nomor) === k && !i._batal; })[0] || null; }
function arTtHas_(r, nomor) { if (arTtIsBg_(r.d)) return false; var k = ENGINE.normInv(nomor); return (r.d.rows || []).some(function (x) { return ENGINE.normInv(x.nomor) === k; }); }
function arTtNew_(sh, rows, inv, invRows, lamp, note, by) {
  var id = arTtNewId_(rows), d = { rows: invRows, lamp: lamp, kepada: arTtKepada_(inv), h: [] }; arFpxHist_(d, 'BUAT', note);
  var o = arTtPack_(d); o.id = id; o.npp = String(inv.npp || ''); o.pelanggan = String(inv.pelanggan || ''); o.status = 'DRAF'; o.cetak = 0; o.oleh = by || email_();
  var m = colMap_(sh, AR_TTD_), row = lastDataRow_(sh, AR_TTD_.firstRow, [m.id]) + 1; roomFor_(sh, row); arTtWrite_(sh, row, o);
  return { id: id, row: row };
}
/** dipanggil apiFileDoc (di dalam kunci AR) setelah berkas tersimpan: invoice bertanda tangan + faktur pajak lengkap, belum ada tanda terima → buat DRAF */
/** v2.25 tanggal invoice pertama yang memakai Tanda Terima Dokumen (Parameter TANDA_TERIMA_MULAI, default 2026-12-01) */
function arTtMulai_() { var v = ''; try { v = arTtIsoOf_(arParameters_().TANDA_TERIMA_MULAI); } catch (e) { } return v || '2026-12-01'; }
function arTtAuto_(inv, linkInv, linkFp) {
  var perluFp = Number(inv._a && inv._a.ppn) > 0; // invoice tanpa PPN tidak punya faktur pajak
  if (!String(linkInv || '').trim() || (perluFp && !String(linkFp || '').trim())) return null;
  if (arTtIsoOf_(inv.tt)) return null; // sudah tercatat diterima pelanggan sebelumnya
  if ((arTtIsoOf_(inv.tgl) || '9999') < arTtMulai_()) return null; // v2.25 tanda terima berlaku untuk invoice bertanggal >= TANDA_TERIMA_MULAI (default 1 Des 2026)
  var sh = arTtSheet_(true), rows = arTtRows_(sh);
  var ada = rows.filter(function (r) { return r.status !== 'BATAL' && arTtHas_(r, inv.nomor); })[0];
  if (ada) return { id: ada.id, nomor: ada.nomor, status: ada.status, baru: false };
  var n = arTtNew_(sh, rows, inv, [arTtInvRow_(inv)], { inv: 1, fp: perluFp ? 1 : 0 }, 'Dibuat otomatis: invoice bertanda tangan' + (perluFp ? ' & faktur pajak' : '') + ' sudah diunggah');
  return { id: n.id, nomor: '', status: 'DRAF', baru: true };
}
function arTtGet_(rows, id) { var x = rows.filter(function (r) { return r.id === id; })[0]; if (!x) throw new Error('Tanda terima ' + id + ' tidak ditemukan — muat ulang.'); return x; }
function apiTtList() {
  arRequireAccess_(true); arTtRapikanSekali_(); var ss = arSpreadsheet_(), sh = ss.getSheetByName(AR_TTD_.sheet);
  return plain_({ rows: arTtRows_(sh), sheetUrl: sh ? ss.getUrl() + '#gid=' + sh.getSheetId() : '' });
}
/** buat / ubah: d = { id?, nomors:[...], lamp:{inv,fp,po,ttb,lain}, ket }. Semua invoice harus satu NPP; invoice yang masih ada di DRAF lain dipindahkan (draf yang kosong → BATAL). */
function apiTtSave(d) {
  var acc = arRequireMaker_(); d = d || {};
  if (d.bg) return apiTtSaveBg_(d, acc);
  var nomors = (d.nomors || []).map(function (x) { return String(x || '').trim(); }).filter(String).slice(0, 30);
  if (!nomors.length) throw new Error('Pilih minimal satu invoice.');
  var ctx = computeLight_().ctx, invs = nomors.map(function (n) { var i = arTtCtxInv_(ctx, n); if (!i) throw new Error('Invoice ' + n + ' tidak ditemukan (atau sudah dibatalkan).'); return i; });
  var seen = {}; invs = invs.filter(function (i) { var k = ENGINE.normInv(i.nomor); if (seen[k]) return false; seen[k] = 1; return true; });
  var npp = String(invs[0].npp || ''); if (invs.some(function (i) { return String(i.npp || '') !== npp; })) throw new Error('Satu tanda terima hanya untuk invoice dengan NPP yang sama (' + npp + ').');
  var L = d.lamp || {}, lamp = { inv: L.inv ? 1 : 0, fp: L.fp ? 1 : 0, po: L.po ? 1 : 0, ttb: L.ttb ? 1 : 0, lain: String(L.lain || '').trim().slice(0, 60) };
  var lock = arLock_(), out; lock.waitLock(28000);
  try {
    var sh = arTtSheet_(true), rows = arTtRows_(sh), x = d.id ? arTtGet_(rows, d.id) : null;
    if (x && (x.status === 'DITERIMA' || x.status === 'BATAL')) throw new Error('Tanda terima ' + (x.nomor || x.id) + ' sudah ' + x.status.toLowerCase() + ' dan tidak bisa diubah.');
    if (x && arTtIsBg_(x.d)) throw new Error('Tanda terima ' + (x.nomor || x.id) + ' adalah tanda terima bank garansi.');
    if (x && x.npp !== npp) throw new Error('Tanda terima ini untuk NPP ' + x.npp + '.');
    var pindah = [];
    invs.forEach(function (i) { rows.forEach(function (r) { if (x && r.id === x.id) return; if (r.status === 'BATAL' || !arTtHas_(r, i.nomor)) return;
      if (r.status !== 'DRAF') throw new Error(i.nomor + ' sudah ada di tanda terima ' + (r.nomor || r.id) + ' (' + r.status.toLowerCase() + '). Batalkan tanda terima itu dulu bila ingin digabung.');
      pindah.push({ r: r, nomor: i.nomor }); }); });
    var hasil = x ? x.id : '';
    if (x) { var dd = x.d; dd.rows = invs.map(arTtInvRow_); dd.lamp = lamp; arFpxHist_(dd, 'UBAH', 'Isi diubah: ' + dd.rows.length + ' invoice'); var o = arTtPack_(dd); o.ket = String(d.ket || x.ket || '').slice(0, 200); arTtWrite_(sh, x._row, o); }
    else hasil = arTtNew_(sh, rows, invs[0], invs.map(arTtInvRow_), lamp, 'Dibuat manual: ' + invs.length + ' invoice', acc.email).id;
    var kosong = [];
    pindah.forEach(function (p) { var r = p.r, dd = r.d; dd.rows = dd.rows.filter(function (q) { return ENGINE.normInv(q.nomor) !== ENGINE.normInv(p.nomor); });
      arFpxHist_(dd, 'GABUNG', p.nomor + ' dipindah ke ' + hasil);
      if (!dd.rows.length) { if (kosong.indexOf(r) < 0) kosong.push(r); return; } arTtWrite_(sh, r._row, arTtPack_(dd)); });
    arTtDel_(sh, kosong); /* v2.27 draf yang seluruh isinya digabung → barisnya dihapus */
    out = { ok: true, id: hasil, pindah: pindah.length };
  } finally { lock.releaseLock(); }
  return out;
}
/** cetak: nomor diberikan saat cetak pertama, tanggal = hari cetak, isi invoice diperbarui dari data terkini */
function apiTtPrint(id) {
  arRequireMaker_();
  var ctx = computeLight_().ctx, lock = arLock_(), out; lock.waitLock(28000);
  try {
    var sh = arTtSheet_(true), rows = arTtRows_(sh), x = arTtGet_(rows, id);
    if (x.status === 'BATAL') throw new Error('Tanda terima ini sudah dibatalkan.');
    var dd = x.d, o = {};
    if (x.status !== 'DITERIMA' && arTtIsBg_(dd)) { // v2.27 BG: isi diperbarui dari Monitoring BG
      var BR = bgRows_(); dd.rows = dd.rows.map(function (r) { var b = BR.filter(function (q) { return q.id === r.bg; })[0]; return b ? arTtBgRow_(b, ctx.M) : r; });
      var b0 = dd.rows[0] ? BR.filter(function (q) { return q.id === dd.rows[0].bg; })[0] : null; if (b0) dd.kepada = arTtBgKepada_(b0, ctx.M);
      o.tgl = arToday_(); o.status = 'DICETAK';
      if (!String(x.nomor || '').trim()) o.nomor = arTtNomor_(rows, String(x.npp || '').trim() || 'BG', o.tgl);
    } else if (x.status !== 'DITERIMA') {
      dd.rows = dd.rows.map(function (r) { var i = arTtCtxInv_(ctx, r.nomor); return i ? arTtInvRow_(i) : r; });
      var i0 = dd.rows[0] ? arTtCtxInv_(ctx, dd.rows[0].nomor) : null; if (i0) dd.kepada = arTtKepada_(i0);
      o.tgl = arToday_(); o.status = 'DICETAK';
      if (!String(x.nomor || '').trim()) o.nomor = arTtNomor_(rows, x.npp, o.tgl);
    }
    o.cetak = (Number(x.cetak) || 0) + 1;
    arFpxHist_(dd, 'CETAK', 'Cetakan ke-' + o.cetak); var p = arTtPack_(dd); for (var k in p) o[k] = p[k];
    arTtWrite_(sh, x._row, o);
    out = arTtGet_(arTtRows_(sh), id);
  } finally { lock.releaseLock(); }
  return plain_({ ok: true, tt: out });
}
/** scan bertanda tangan pelanggan: p = { tgl, penerima, file:{b64,mime,name} } → DITERIMA; Monitoring Invoice: TGL TANDA TERIMA = tgl (TGL SUBMIT DOKUMEN = tgl bila kosong).
 *  v2.23: invoice pelanggan berdasar jatuh tempo TGL TANDA TERIMA → hanya TGL SUBMIT (tanda terima pelanggan diisi kemudian lewat Daftar Invoice). */
/** tanggal cetak pertama (riwayat CETAK) — cetak ulang memperbarui TGL tanda terima, tetapi penyerahan bisa terjadi sebelum cetak ulang */
function arTtTgl1_(x) { var h = ((x.d || {}).h || []).filter(function (e) { return e && e.a === 'CETAK' && /^\d{4}-\d{2}-\d{2}/.test(String(e.t || '')); }).map(function (e) { return String(e.t).slice(0, 10); }).sort(); var t = String(x.tgl || ''); return h.length && (!t || h[0] < t) ? h[0] : t; }
function apiTtTerima(id, p) {
  var acc = arRequireMaker_(); p = p || {};
  var tgl = String(p.tgl || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Isi tanggal diterima pelanggan.');
  if (tgl > arToday_()) throw new Error('Tanggal diterima tidak boleh di masa depan.');
  var file = p.file || {}; if (!file.b64) throw new Error('Pilih file scan tanda terima yang sudah ditandatangani pelanggan.');
  var mime = String(file.mime || ''); if (!/^(application\/pdf|image\/(jpeg|png))$/.test(mime)) throw new Error('Scan harus PDF, JPG atau PNG.');
  var bytes = Utilities.base64Decode(String(file.b64)); if (!bytes.length) throw new Error('File kosong.'); if (bytes.length > 10 * 1024 * 1024) throw new Error('File lebih dari 10 MB. Scan dengan 150–200 dpi atau kompres PDF, lalu coba lagi.');
  // v2.23: pelanggan dengan dasar jatuh tempo TGL TANDA TERIMA (mis. Fajarputera) menerbitkan tanda terima sendiri → scan kita hanya mengisi TGL SUBMIT
  var bTT = {}; try { computeLight_().ctx.invs.forEach(function (i) { if (!i._batal && i._pel && i._pel.dasar_jt === 'TGL TANDA TERIMA') bTT[ENGINE.normInv(i.nomor)] = 1; }); } catch (e) { }
  var lock = arLock_(), out; lock.waitLock(28000);
  try {
    var sh = arTtSheet_(true), rows = arTtRows_(sh), x = arTtGet_(rows, id);
    if (x.status === 'BATAL') throw new Error('Tanda terima ini sudah dibatalkan.');
    if (x.status === 'DRAF' || !String(x.nomor || '').trim()) throw new Error('Cetak tanda terima dulu (nomor diberikan saat cetak).');
    var t1 = arTtTgl1_(x); if (t1 && tgl < t1) throw new Error('Tanggal diterima (' + tgl + ') tidak boleh sebelum tanggal cetak pertama tanda terima (' + t1 + ').');
    if (arTtIsBg_(x.d)) { // v2.27 BG: scan disimpan, lokasi BG asli dicatat setelah kunci dilepas
      var extB = mime === 'application/pdf' ? 'pdf' : mime === 'image/png' ? 'png' : 'jpg';
      var baseB = ('Tanda Terima BG_' + String(x.nomor).replace(/\//g, '.') + '_' + String(x.pelanggan || '')).replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 150);
      var fB = archiveFolder_(arParameters_(), 'DOK', String(x.tgl || tgl).slice(0, 7)).createFile(Utilities.newBlob(bytes, mime, baseB + '.' + extB));
      var nmB = String(p.penerima || '').trim().slice(0, 60);
      arTtWrite_(sh, x._row, { status: 'DITERIMA', tgl_terima: tgl, penerima: nmB, scan: fB.getUrl(), data: arFpxHist_(x.d, 'TERIMA', (x.d.jenis === 'BGK' ? 'BG asli diterima kembali ' : 'Diterima bouwheer ') + tgl + (nmB ? ' oleh ' + nmB : '') + ' · scan ' + fB.getName()) });
      out = { ok: true, url: fB.getUrl(), n: x.d.rows.length, bg: x.d.rows.map(function (r) { return r.bg; }).filter(String), lok: x.d.jenis === 'BGK' ? 'KANTOR' : 'BOUWHEER', nomor: x.nomor };
    } else {
    var reg = sheet_('Monitoring Invoice'), map = colMap_(reg, ENGINE.REG, ENGINE.REG_ALIAS), tz = ssTz_(), plan = [];
    if (!map.tt && !map.submit) throw new Error('Kolom TGL TANDA TERIMA / TGL SUBMIT DOKUMEN belum ada di Monitoring Invoice.');
    x.d.rows.forEach(function (r) { var row = findRegisterRow_(reg, r.nomor, map); if (!row) throw new Error('Invoice ' + r.nomor + ' tidak ditemukan di Monitoring Invoice.');
      var sb = map.submit ? arTtIsoOf_(reg.getRange(row, map.submit).getValue()) : ''; plan.push({ row: row, sb: sb, ttp: !!bTT[ENGINE.normInv(r.nomor)] }); });
    if (!map.submit && plan.some(function (q) { return q.ttp; })) throw new Error('Kolom TGL SUBMIT DOKUMEN belum ada di Monitoring Invoice.');
    var ext = mime === 'application/pdf' ? 'pdf' : mime === 'image/png' ? 'png' : 'jpg';
    var base = ('Tanda Terima_' + String(x.nomor).replace(/\//g, '.') + '_' + String(x.pelanggan || '')).replace(/[\\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 150);
    var folder = archiveFolder_(arParameters_(), 'DOK', String(x.tgl || tgl).slice(0, 7)), f = folder.createFile(Utilities.newBlob(bytes, mime, base + '.' + ext));
    var tp = tgl.split('-'), dt = dateAt_(+tp[0], +tp[1], +tp[2]), isiSb = 0;
    var nTtp = 0;
    plan.forEach(function (q) { if (q.ttp) nTtp++; else if (map.tt) reg.getRange(q.row, map.tt).setNumberFormat('dd/mm/yyyy').setValue(dt); if (map.submit && !q.sb) { reg.getRange(q.row, map.submit).setNumberFormat('dd/mm/yyyy').setValue(dt); isiSb++; } });
    var nm = String(p.penerima || '').trim().slice(0, 60);
    arTtWrite_(sh, x._row, { status: 'DITERIMA', tgl_terima: tgl, penerima: nm, scan: f.getUrl(), data: arFpxHist_(x.d, 'TERIMA', 'Diterima pelanggan ' + tgl + (nm ? ' oleh ' + nm : '') + ' · scan ' + f.getName()) });
    arMarkDirty_();
    out = { ok: true, url: f.getUrl(), n: plan.length, submit: isiSb, ttp: nTtp };
    }
  } finally { lock.releaseLock(); }
  if (out.lok) { var gagal = []; out.bg.forEach(function (id) { try { apiBgStatus(id, 'LOKASI', { lokasi: out.lok, tgl: tgl, ket: 'Tanda terima ' + out.nomor }); } catch (e) { gagal.push(id + ': ' + (e.message || e)); } }); out.lokGagal = gagal; out.background = false; return out; }
  out.background = arQueueAfterSave_().background;
  return out;
}
/** v2.27 batal = baris dihapus dari tab Tanda Terima (nomornya tidak dipakai ulang) */
function apiTtBatal(id, alasan) {
  arRequireMaker_();
  var lock = arLock_(); lock.waitLock(28000);
  try {
    var sh = arTtSheet_(true), x = arTtGet_(arTtRows_(sh), id);
    if (x.status === 'DITERIMA') throw new Error('Tanda terima yang sudah diterima pelanggan tidak bisa dihapus.');
    arTtDel_(sh, [x]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
/** v2.27 otomatis sekali saat tab Tanda Terima pertama dibuka setelah update (tidak perlu dijalankan manual) */
function arTtRapikanSekali_() {
  var P = PropertiesService.getScriptProperties(); if (P.getProperty('TT_RAPI_V227M')) return;
  try { arTtRapikan(); P.setProperty('TT_RAPI_V227M', arNow_()); } catch (e) { }
}
/** v2.27 sekali jalan dari editor: hapus semua baris BATAL & rapikan link scan lama jadi "Lihat scan" */
function arTtRapikan() {
  var lock = arLock_(), nB = 0, nL = 0; lock.waitLock(28000);
  try {
    var sh = arTtSheet_(false); if (!sh) return 'Tab Tanda Terima belum ada.';
    var rows = arTtRows_(sh), m = colMap_(sh, AR_TTD_);
    if (m.scan) rows.forEach(function (r) { if (r.status === 'BATAL') return; var c = sh.getRange(r._row, m.scan), t = String(c.getValue() || '').trim(); if (/^https?:\/\//.test(t)) { arTtScanCell_(c, t); nL++; } });
    var B = rows.filter(function (r) { return r.status === 'BATAL'; }); nB = B.length; arTtDel_(sh, B);
  } finally { lock.releaseLock(); }
  var msg = 'Tanda Terima: ' + nB + ' baris BATAL dihapus · ' + nL + ' link scan dirapikan.'; Logger.log(msg); return msg;
}

/* ====================================================================  v2.27 TANDA TANGAN DIGITAL PEMBUAT (AR)
 * Hanya akun berperan PEMBUAT yang bisa menyimpan tanda tangannya. Gambar (PNG transparan, sudah dirapikan di aplikasi) disimpan di folder arsip Drive,
 * ID file di Script Properties (TTD_IMG_<email>). Dipasang di kotak "Dibuat oleh" hanya pada dokumen yang diajukan/dicetak dari akun tersebut (diatur di aplikasi). */
function arTtdPembuat_() { var u = ENGINE.userByRole(arParameters_(), 'PEMBUAT'); return u && u.email ? String(u.email).toLowerCase() : ''; }
function apiTtdGet() {
  arRequireAccess_(true);
  var em = arTtdPembuat_(); if (!em) return { email: '', img: '' };
  var id = PropertiesService.getScriptProperties().getProperty('TTD_IMG_' + em); if (!id) return { email: em, img: '' };
  var c = null, key = 'TTDIMG_' + id, v = null; try { c = CacheService.getScriptCache(); v = c.get(key); } catch (e) { }
  if (!v) { try { var b = DriveApp.getFileById(id).getBlob(); v = 'data:' + (b.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(b.getBytes()); if (c && v.length < 95000) c.put(key, v, 21600); } catch (e2) { return { email: em, img: '', err: 'File tanda tangan tidak bisa dibuka: ' + (e2.message || e2) }; } }
  return { email: em, img: v };
}
/** op 'set' (file {b64, mime:'image/png'}) / 'del' — hanya oleh akun PEMBUAT untuk tanda tangannya sendiri */
function apiTtdSaya(op, file) {
  var a = arRequireMaker_(), em = arTtdPembuat_(), me = String(a.email || '').toLowerCase();
  if (!em || me !== em) throw new Error('Tanda tangan digital hanya untuk akun berperan PEMBUAT (AR Officer).');
  var pr = PropertiesService.getScriptProperties(), key = 'TTD_IMG_' + em, old = pr.getProperty(key);
  var buang = function () { if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) { } try { CacheService.getScriptCache().remove('TTDIMG_' + old); } catch (e) { } } };
  if (op === 'del') { buang(); pr.deleteProperty(key); return { ok: true, img: '' }; }
  if (op !== 'set' || !file || !file.b64) throw new Error('Pilih gambar tanda tangan.');
  if (String(file.mime || '') !== 'image/png') throw new Error('Gambar tanda tangan harus PNG.');
  var bytes = Utilities.base64Decode(String(file.b64)); if (!bytes.length || bytes.length > 300 * 1024) throw new Error('Gambar tanda tangan kosong atau terlalu besar (maks. 300 KB).');
  var u = ENGINE.userByRole(arParameters_(), 'PEMBUAT') || {};
  var f = archiveFolder_(arParameters_(), 'DOK', arToday_().slice(0, 7)).createFile(Utilities.newBlob(bytes, 'image/png', ('Tanda Tangan Digital - ' + (u.nama || em)).replace(/[\\\/:*?"<>|]/g, '-') + '.png'));
  try { f.setDescription('Tanda tangan digital Pembuat AR — dipakai aplikasi AR CSU di kotak "Dibuat oleh". Diunggah ' + arNow_() + ' oleh ' + me + '. Jangan dibagikan.'); } catch (e) { }
  buang(); pr.setProperty(key, f.getId());
  return { ok: true, img: 'data:image/png;base64,' + String(file.b64) };
}
