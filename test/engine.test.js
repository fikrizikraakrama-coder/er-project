// Uji ENGINE di luar Google Sheets: node --test test/
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const ENGINE = new Function('module', fs.readFileSync(path.join(__dirname, '..', 'src', 'Engine.gs'), 'utf8') + ';return ENGINE;')({});

function row(schema, o) { return schema.cols.map(c => (o[c[0]] === undefined ? '' : o[c[0]])); }
const NOMOR = 'KU.02.02/WB-4C.0101/2026', NPP = '264C 1236 JT';
function fixture(inv) {
  return {
    today: '2026-10-13', ssTz: 'Asia/Jakarta',
    paramKV: [], paramSigners: [], paramTargets: [], paramAkun: [], paramCkpn: [], paramRek: [],
    paramUsers: [['maker@kantor.co.id', 'Pembuat', 'AR Officer', '', 'PEMBUAT'], ['sh@kantor.co.id', 'Section Head', 'Section Head', '', 'PENYETUJU'], ['pengganti@kantor.co.id', 'Pengganti', 'Manager', '', 'MENGETAHUI']],
    pelanggan: [row(ENGINE.MPEL, { nama: 'PT CONTOH', inv: 'PT CONTOH', aktif: 'YA', dasar_jt: 'SUBMIT' })],
    proyek: [row(ENGINE.MPRO, { npp: NPP, pelanggan: 'PT CONTOH', singkat: 'CONTOH', nilai: 1e9, nilai_ok: 1e9, tarif: 0.0265, top: 30, aktif: 'YA' }).concat([''])],
    adendum: [], tagbrut: [], notes: [], approvals: [], lk: null, selectors: {}, peref: [], log: [],
    register: [row(ENGINE.REG, Object.assign({ tgl: '2026-09-20', nomor: NOMOR, jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 100e6, ppn: 11e6, tarif: 0.0265, top: 30, status_inv: 'AKTIF' }, inv))]
  };
}
const invOf = (res) => res.ctx.invs.filter(i => ENGINE.normInv(i.nomor) === ENGINE.normInv(NOMOR))[0];

test('EngineClient.html identik dengan Engine.gs', () => {
  const dir = path.join(__dirname, '..', 'src');
  assert.strictEqual(fs.readFileSync(path.join(dir, 'EngineClient.html'), 'utf8'), '<script>\n' + fs.readFileSync(path.join(dir, 'Engine.gs'), 'utf8') + '\n</script>\n');
});

test('delegasi tidak berlaku untuk akun PEMBUAT', () => {
  const P = ENGINE.readParams([['DELEGASI_SAMPAI', '2026-10-31'], ['DELEGASI_JENIS', 'PAY,VAL']], [], [], [], fixture().paramUsers, [], []);
  const at = (email, kind) => !!ENGINE.delegasiFor(Object.assign({}, P, { DELEGASI_EMAIL: email }), email, kind, '2026-10-13');
  assert.strictEqual(at('maker@kantor.co.id', 'PAY'), false);
  assert.strictEqual(at('pengganti@kantor.co.id', 'PAY'), true);
  assert.strictEqual(at('pengganti@kantor.co.id', 'INV'), false);
  assert.strictEqual(!!ENGINE.delegasiFor(Object.assign({}, P, { DELEGASI_EMAIL: 'pengganti@kantor.co.id' }), 'pengganti@kantor.co.id', 'PAY', '2026-11-01'), false, 'kedaluwarsa');
});

test('posisi historis: submit setelah cutoff → WAITING SUBMIT pada cutoff', () => {
  const input = fixture({ submit: '2026-10-05' });
  const now = invOf(ENGINE.compute(JSON.parse(JSON.stringify(input))));
  assert.notStrictEqual(now._res.status, 'WAITING SUBMIT', 'per hari ini sudah disubmit');
  const past = invOf(ENGINE.computeAt(input, '2026-09-30'));
  assert.strictEqual(past._res.status, 'WAITING SUBMIT');
  assert.ok(!past._res.jt, 'belum ada jatuh tempo per 30-09');
});

test('posisi historis: faktur & BA setelah cutoff dikosongkan, sebelum cutoff tetap', () => {
  const input = fixture({ submit: '2026-09-22', no_fp: '04002600000001', tgl_fp: '2026-10-02', ba_no: 'BA-1', ba_tgl: '2026-10-03' });
  const past = invOf(ENGINE.computeAt(input, '2026-09-30'));
  assert.strictEqual(past.submit, '2026-09-22');
  assert.ok(!past.tgl_fp && !past.no_fp && !past.ba_no);
});

test('contextAt di-cache per tanggal', () => {
  const res = ENGINE.compute(fixture({ submit: '2026-09-22' }));
  const a = ENGINE.kartuPlain(res.ctx, NPP, '2026-09-30'), b = ENGINE.kartuPlain(res.ctx, NPP, '2026-09-30');
  assert.deepStrictEqual(a, b);
  assert.strictEqual(Object.keys(res.ctx._atCache || {}).length, 1);
});

test('numForm sama dengan num() di aplikasi', () => {
  const idx = fs.readFileSync(path.join(__dirname, '..', 'src', 'Index.html'), 'utf8');
  const num = new Function(idx.match(/function num\(v\) \{.*\}/)[0] + ';return num;')();
  ['1.234.567', '1.234,5', '1234.5', '1,234,567', '', '0', 'Rp 25.000', '-1.000', 12.5, '12'].forEach(v => assert.strictEqual(ENGINE.numForm(v), num(v), String(v)));
});

test('invoiceInput = susunan input lama di aplikasi (server & aplikasi menghitung sama)', () => {
  const p = { template: 'IKK', nilai: 1e9, adendum: [{ ke: 1, tgl: '2026-08-01', jenis: 'TAMBAH', nilai: 1e8 }], nilai_ok: 1e9, um: 1e8, ret_pct: 0.05, ret_pos: 'AKHIR', tarif: 0.0265, dasar_pph: '', tampil_pph: 'YA', umLengkap: true, umSisa: 4e7 };
  const S = { tgl: '2026-10-01', jenis: 'PROGRES', progres: '250.000.000', items: [{ uraian: 'a', nilai: '1.000', bulan: '2' }], dpp: '', ppnOn: true };
  const num = ENGINE.numForm, k = ENGINE.kontrakAt({ nilai_awal: p.nilai, adds: p.adendum, nilai_ok: p.nilai_ok }, S.tgl);
  const old = { progLalu: 0, umLalu: 0, umSisa: (+p.umSisa || 0) + 5e6, template: p.template, jenis: S.jenis, nilaiKontrak: k.net, progres: num(S.progres), umDiterima: p.um, retPct: p.ret_pct, retPos: p.ret_pos, tarif: p.tarif,
    dasar: p.dasar_pph, tampilPPh: p.tampil_pph, items: S.items.map(x => ({ uraian: x.uraian, nilai: num(x.nilai), bulan: num(x.bulan) })), dpp: num(S.dpp), ppnOn: S.ppnOn, dppAdj: 0 };
  assert.deepStrictEqual(ENGINE.invoiceInput(p, S, 5e6), old);
  const c = ENGINE.calcInvoice(old);
  assert.ok(c.retPos === 'AKHIR' && c.ppn > 0 && c.retensi > 0, 'IKK: PPN dihitung dari DPP sebelum retensi');
});

test('adjustment DPP (WRK 0063): DPP faktur & PPN naik, tagihan / piutang / PPh tetap', () => {
  const f = { template: 'IKK', jenis: 'PROGRES', nilaiKontrak: 42637832648, progres: 4347574900, umDiterima: 4263783264.8, retPct: 0.05, tarif: 0.0265, dasar: 'SETELAH RETENSI' };
  const a = ENGINE.calcInvoice(f), b = ENGINE.calcInvoice(Object.assign({}, f, { dppAdj: 133600618 }));
  assert.strictEqual(a.dppAdj, undefined);
  assert.strictEqual(b.dpp, a.dpp); assert.strictEqual(b.dppFaktur, 4046418028); assert.strictEqual(b.ppn, 445105983); assert.strictEqual(b.pph, a.pph);
  assert.strictEqual(b.bayar - a.bayar, b.ppn - a.ppn);
  const m = ENGINE.invoiceAmounts({ dpp: b.dppFaktur, dpp_adj: b.dppAdj, ppn: b.ppn, retensi: b.retensi, retpos: 'AKHIR', tarif: 0.0265, dasar: 'SETELAH RETENSI', template: 'IKK' }, null, {});
  assert.strictEqual(m.netto, 3695438665); assert.strictEqual(m.pph, 97929125);
  // template tanpa adjustment tidak terpengaruh
  assert.strictEqual(ENGINE.calcInvoice({ template: 'FAJARPUTERA', dpp: 1000000, dppAdj: 5000 }).dppAdj, undefined);
});

test('masa berlaku kontrak: lewat / segera / ok / kosong / ditunda & tambah bulan', () => {
  const pro = (o) => Object.assign({ aktif: 'YA', nilai_ok: 1000, akhir: '', tunda_kontrak: '' }, o);
  const ctx = { today: '2026-11-13', params: {}, invs: [{ npp: 'A', _a: { jenis: 'PROGRES', bruto: 400 } }, { npp: 'A', _batal: true, _a: { jenis: 'PROGRES', bruto: 600 } }],
    M: { pro: { A: pro({ akhir: '2026-10-28' }), B: pro({ akhir: '2026-11-25' }), C: pro({ akhir: '2027-03-01' }), D: pro({}), E: pro({ akhir: '2026-10-01', tunda_kontrak: '2026-11-20' }), F: pro({ akhir: '2026-01-01', aktif: 'SELESAI', selesai: true }) } } };
  const st = (n) => ENGINE.kontrakStatus(ctx, n);
  assert.strictEqual(st('A').st, 'lewat'); assert.strictEqual(st('A').hari, -16); assert.strictEqual(st('A').sisa, 600);
  assert.strictEqual(st('B').st, 'segera'); assert.strictEqual(st('C').st, 'ok'); assert.strictEqual(st('D').st, 'kosong'); assert.strictEqual(st('E').tunda, '2026-11-20'); assert.strictEqual(st('F').st, 'selesai');
  assert.strictEqual(ENGINE.addMonths('2026-08-31', 6), '2027-02-28'); assert.strictEqual(ENGINE.addMonths('2026-11-30', 2), '2027-01-30');
});

test('bupotPendingRows: daftar hanya memuat PPh diakui tanpa nomor bukti potong', () => {
  const ctx = { today: '2026-10-13', pays: [
    { _inv: { pelanggan: 'A', npp: '264C 1236 JT', nomor: 'X1', _a: { tarif: 0.0265 } }, _pph: 2650000, tgl: '2026-09-13', ref: 'R1', bupot: '', idp: 'PNR-00001' },
    { _inv: { pelanggan: 'B', npp: '264C 1236 JL', nomor: 'X2', _a: { tarif: 0.02 } }, _pph: 100, tgl: '2026-10-01', bupot: 'BP-9', idp: 'PNR-00002' },
    { _inv: { pelanggan: 'C', npp: '264C 1236 JT', nomor: 'X3', _a: { tarif: 0.0265 } }, _pph: 0, tgl: '2026-10-01', idp: 'PNR-00003' }] };
  const r = ENGINE.bupotPendingRows(ctx);
  assert.strictEqual(r.length, 1);
  assert.strictEqual(r[0][2], 'X1'); assert.strictEqual(r[0][7], 30);
});

test('tutup buku otomatis tanggal 3 pukul 00.00 untuk bulan sebelumnya', () => {
  const t = (today, p) => ENGINE.periodeTutup(Object.assign({}, p || {}), today);
  assert.strictEqual(t('2026-10-02'), '2026-08-31', '2 Okt: September masih terbuka');
  assert.strictEqual(t('2026-10-03'), '2026-09-30', '3 Okt 00.00: September tertutup');
  assert.strictEqual(t('2026-10-13'), '2026-09-30');
  assert.strictEqual(t('2027-01-03'), '2026-12-31', 'lintas tahun');
  assert.strictEqual(t('2026-10-13', { PERIODE_DITUTUP_SAMPAI: '2026-10-10' }), '2026-10-10', 'manual hanya memajukan');
  assert.strictEqual(t('2026-10-13', { PERIODE_DITUTUP_SAMPAI: '2026-07-31' }), '2026-09-30', 'manual tidak memundurkan');
  assert.strictEqual(t('2026-10-04', { TUTUP_BUKU_TANGGAL: 5 }), '2026-08-31');
});

test('surat penagihan: hanya invoice lewat jatuh tempo, dikelompokkan per proyek; alert per pelanggan', () => {
  const input = fixture({ submit: '2026-09-01' }); // JT 01-10 → lewat 12 hari per 13-10
  input.register.push(row(ENGINE.REG, { tgl: '2026-10-01', nomor: 'KU.02.02/WB-4C.0102/2026', jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 50e6, ppn: 5.5e6, tarif: 0.0265, top: 30, status_inv: 'AKTIF' })); // belum submit → tidak ikut
  const res = ENGINE.compute(input), d = ENGINE.suratData(res.ctx, 'PT CONTOH');
  assert.strictEqual(d.projects.length, 1);
  assert.deepStrictEqual(d.projects[0].invoices.map(i => i.nomor), [NOMOR]);
  const i = d.projects[0].invoices[0];
  assert.strictEqual(i.lewat, 12); assert.strictEqual(i.sisa, 111e6, 'sisa sebelum PPh = DPP + PPN'); assert.strictEqual(i.kas, 111e6 - 2650000, 'kas = sisa − PPh');
  let a = ENGINE.suratAlerts(res.ctx);
  assert.strictEqual(a.length, 1); assert.strictEqual(a[0].perlu, true);
  assert.strictEqual(a[0].ke, 1);
  const L = (o) => row(ENGINE.SURAT, Object.assign({ pelanggan: 'PT CONTOH', invoices: NOMOR }, o));
  const at = (surat) => { input.surat = surat; const r = ENGINE.compute(JSON.parse(JSON.stringify(input))); return { a: ENGINE.suratAlerts(r.ctx)[0], ews: ENGINE.kinerjaData(r.ctx).ews, d: ENGINE.suratData(r.ctx, 'PT CONTOH') }; };
  // surat ke-1 dengan tenggat belum lewat → menunggu
  let x = at([L({ nomor: 'S-1', tgl: '2026-10-12', tenggat: '2026-10-15', ke: 1 })]);
  assert.strictEqual(x.a.perlu, false); assert.strictEqual(x.a.tunggu, '2026-10-15');
  assert.strictEqual(x.d.letters[0].status, 'MENUNGGU TANGGAPAN');
  // tenggat lewat tanpa tanggapan → surat ke-2 disarankan + peringatan dini
  x = at([L({ nomor: 'S-1', tgl: '2026-10-05', tenggat: '2026-10-08', ke: 1 })]);
  assert.strictEqual(x.a.perlu, true); assert.strictEqual(x.a.ke, 2);
  assert.ok(x.ews.some(e => e.kat === 'TENGGAT SURAT TERLEWAT'));
  // tanpa tenggat → jeda 7 hari dari tanggal surat
  x = at([L({ nomor: 'S-1', tgl: '2026-10-08', ke: 1 })]); assert.strictEqual(x.a.perlu, false);
  // ditanggapi dengan janji bayar → ditahan sampai janji; janji lewat → surat berikutnya + JANJI BAYAR TERLEWAT
  x = at([L({ nomor: 'S-1', tgl: '2026-10-01', tenggat: '2026-10-04', ke: 1, tanggap_tgl: '2026-10-05', tanggap_jenis: 'EMAIL', janji: '2026-10-20' })]);
  assert.strictEqual(x.a.perlu, false); assert.strictEqual(x.d.letters[0].status, 'DITANGGAPI');
  x = at([L({ nomor: 'S-1', tgl: '2026-10-01', ke: 1, tanggap_tgl: '2026-10-02', janji: '2026-10-10' })]);
  assert.strictEqual(x.a.perlu, true); assert.strictEqual(x.a.janjiLewat, 1); assert.ok(x.ews.some(e => e.kat === 'JANJI BAYAR TERLEWAT'));
  // ditutup manual → invoice tidak lagi ditagih lewat surat
  x = at([L({ nomor: 'S-1', tgl: '2026-10-01', ke: 1, tutup: 'Sengketa volume, rekonsiliasi dengan PIC' })]);
  assert.strictEqual(x.a, undefined); assert.strictEqual(x.d.letters[0].status, 'DITUTUP');
  // surat ke-3 lewat tenggat → eskalasi, bukan surat ke-4
  x = at([L({ nomor: 'S-1', tgl: '2026-09-01', ke: 1 }), L({ nomor: 'S-2', tgl: '2026-09-15', ke: 2 }), L({ nomor: 'S-3', tgl: '2026-10-01', tenggat: '2026-10-04', ke: 3 })]);
  assert.strictEqual(x.a.perlu, false); assert.strictEqual(x.a.eskalasi, 1); assert.ok(x.ews.some(e => e.kat === 'ESKALASI PENAGIHAN'));
});

test('surat dibatalkan (tidak jadi dikirim): tetap tercatat DIBATALKAN, invoice kembali ke tahap sebelumnya; tahap per NPP', () => {
  const input = fixture({ submit: '2026-09-01' });
  const L = (o) => row(ENGINE.SURAT, Object.assign({ pelanggan: 'PT CONTOH', invoices: NOMOR }, o));
  const at = (surat) => { input.surat = surat; const r = ENGINE.compute(JSON.parse(JSON.stringify(input))); return { a: ENGINE.suratAlerts(r.ctx)[0], ews: ENGINE.kinerjaData(r.ctx).ews, d: ENGINE.suratData(r.ctx, 'PT CONTOH'), n: ENGINE.suratNpp(r.ctx) }; };
  const batal = ENGINE.SURAT_BATAL_TAG + ' (tidak jadi dikirim): salah invoice';
  // satu-satunya surat dibatalkan → invoice kembali "kirim surat 1", surat terakhir kosong, tidak ada peringatan tenggat
  let x = at([L({ nomor: 'S-1', tgl: '2026-10-01', tenggat: '2026-10-04', ke: 1, tutup: batal })]);
  assert.strictEqual(x.a.perlu, true); assert.strictEqual(x.a.ke, 1); assert.strictEqual(x.a.terakhir, null);
  assert.strictEqual(x.d.letters[0].status, 'DIBATALKAN'); assert.strictEqual(x.d.letters[0].aktif, false);
  assert.ok(!x.ews.some(e => e.kat === 'TENGGAT SURAT TERLEWAT'));
  assert.deepStrictEqual([x.n[NPP].due, x.n[NPP].ke, x.n[NPP].last], [1, 1, null]);
  // surat ke-2 dibatalkan → kembali ke surat ke-1 (tenggat lewat) → kirim surat 2
  x = at([L({ nomor: 'S-1', tgl: '2026-09-20', tenggat: '2026-09-25', ke: 1 }), L({ nomor: 'S-2', tgl: '2026-10-10', ke: 2, tutup: batal })]);
  assert.strictEqual(x.a.perlu, true); assert.strictEqual(x.a.ke, 2); assert.strictEqual(x.a.terakhir.nomor, 'S-1');
  assert.deepStrictEqual([x.n[NPP].ke, x.n[NPP].last.nomor], [2, 'S-1']);
  // ditutup biasa tetap menghentikan penagihan; tercatat di peta NPP sebagai tutup
  x = at([L({ nomor: 'S-1', tgl: '2026-10-01', ke: 1, tutup: 'Sengketa volume, rekonsiliasi dengan PIC' })]);
  assert.strictEqual(x.a, undefined); assert.deepStrictEqual([x.n[NPP].n, x.n[NPP].tutup, x.n[NPP].due], [1, 1, 0]);
});

test('surat: tagihan akan jatuh tempo (informasi) tidak mengubah tahap; dicatat setelah pemisah', () => {
  const input = fixture({ submit: '2026-09-01' });
  const N2 = 'KU.02.02/WB-4C.0103/2026', N3 = 'KU.02.02/WB-4C.0104/2026';
  input.register.push(row(ENGINE.REG, { tgl: '2026-09-15', nomor: N2, jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 10e6, ppn: 1.1e6, tarif: 0.0265, top: 30, submit: '2026-09-20', status_inv: 'AKTIF' })); // JT 20-10 → 7 hari lagi
  input.register.push(row(ENGINE.REG, { tgl: '2026-09-15', nomor: N3, jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 10e6, ppn: 1.1e6, tarif: 0.0265, top: 30, submit: '2026-10-10', status_inv: 'AKTIF' })); // JT 09-11 → di luar 14 hari
  let r = ENGINE.compute(JSON.parse(JSON.stringify(input))), d = ENGINE.suratData(r.ctx, 'PT CONTOH');
  assert.deepStrictEqual(d.soon.map(i => [i.nomor, i.dalam]), [[N2, 7]]); assert.strictEqual(d.infoHari, 14);
  assert.deepStrictEqual(ENGINE.suratInvParts(NOMOR + ENGINE.SURAT_INFO_SEP + N2), { inv: [NOMOR], info: [N2] });
  input.surat = [row(ENGINE.SURAT, { nomor: 'S-1', tgl: '2026-10-12', pelanggan: 'PT CONTOH', invoices: NOMOR + ENGINE.SURAT_INFO_SEP + N2, ke: 1, tenggat: '2026-10-15' })];
  r = ENGINE.compute(JSON.parse(JSON.stringify(input))); d = ENGINE.suratData(r.ctx, 'PT CONTOH');
  assert.strictEqual(d.letters[0].invoices, NOMOR); assert.strictEqual(d.letters[0].info, N2);
  // N2 hanya disebut sebagai informasi → belum punya tahap surat; NOMOR menunggu tenggat surat ke-1
  r.ctx.today = '2026-10-25'; const st2 = ENGINE.suratData(r.ctx, 'PT CONTOH').projects[0].invoices.filter(i => i.nomor === N2)[0];
  assert.strictEqual(st2.stage.last, null); assert.strictEqual(st2.stage.ke, 1);
});

test('surat penagihan: lunas lewat penerimaan → SELESAI – LUNAS otomatis', () => {
  const input = fixture({ submit: '2026-09-01' });
  input.surat = [row(ENGINE.SURAT, { nomor: 'S-1', tgl: '2026-10-05', pelanggan: 'PT CONTOH', invoices: NOMOR, sisa: 111e6, ke: 1, tenggat: '2026-10-08' })];
  input.paramRek = [['BNI', '149394879', 'BANK_BNI']];
  input.log = [row(ENGINE.LOG, { tgl: '2026-10-10', inv: NOMOR, nominal: 111e6 - 2650000, rekening: 'BNI 149394879' })];
  const r = ENGINE.compute(input), d = ENGINE.suratData(r.ctx, 'PT CONTOH');
  assert.strictEqual(d.letters[0].status, 'SELESAI – LUNAS');
  assert.strictEqual(ENGINE.suratAlerts(r.ctx).length, 0);
  assert.ok(!ENGINE.kinerjaData(r.ctx).ews.some(e => /SURAT|JANJI/.test(e.kat)));
});

test('revisi & penggantian surat: nomor 212 → 212A → 212B; surat DIGANTI tidak aktif, invoice tetap ditagih', () => {
  assert.strictEqual(ENGINE.suratNoGanti('KU.03.03/WB-4C.212/2026', '', []), 'KU.03.03/WB-4C.212A/2026');
  assert.strictEqual(ENGINE.suratNoGanti('KU.03.03/WB-4C.212A/2026', '', []), 'KU.03.03/WB-4C.212B/2026');
  assert.strictEqual(ENGINE.suratNoGanti('KU.03.03/WB-4C.212/2026', '', ['KU.03.03/WB-4C.212A/2026']), 'KU.03.03/WB-4C.212B/2026');
  assert.strictEqual(ENGINE.suratNoGanti('KU.03.03/WB-4C.2026/2026', '', []), 'KU.03.03/WB-4C.2026A/2026', 'nomor sama dengan tahun');
  const input = fixture({ submit: '2026-09-01' });
  input.surat = [row(ENGINE.SURAT, { nomor: 'S-212', tgl: '2026-10-05', pelanggan: 'PT CONTOH', invoices: NOMOR, ke: 1, tenggat: '2026-10-20', ganti: 'S-212A' }),
                 row(ENGINE.SURAT, { nomor: 'S-212A', tgl: '2026-10-07', pelanggan: 'PT CONTOH', invoices: NOMOR, ke: 1, tenggat: '2026-10-20', menggantikan: 'S-212' })];
  const r = ENGINE.compute(input), d = ENGINE.suratData(r.ctx, 'PT CONTOH'), a = ENGINE.suratAlerts(r.ctx)[0];
  assert.strictEqual(d.letters[0].status, 'DIGANTI'); assert.strictEqual(d.letters[0].aktif, false);
  assert.strictEqual(d.letters[1].status, 'MENUNGGU TANGGAPAN');
  const st = d.projects[0].invoices[0].stage;
  assert.deepStrictEqual(st.chain.map(c => c.nomor), ['S-212A'], 'surat yang diganti tidak dihitung sebagai riwayat');
  assert.strictEqual(st.ke, 2); assert.strictEqual(a.perlu, false); assert.strictEqual(a.terakhir.nomor, 'S-212A');
});

test('tanggal tertukar di sheet (05/10 terbaca 10 Mei) ditandai di Cek Data', () => {
  const swap = ENGINE.compute(fixture({ submit: '2026-05-10' })).ctx.issues.filter(x => x[0] === 'TANGGAL');
  assert.strictEqual(swap.length, 1); assert.match(swap[0][3], /TGL SUBMIT DOKUMEN .* sebelum tanggal invoice/);
  const fut = ENGINE.compute(fixture({ submit: '2026-09-22', tt: '2026-12-09' })).ctx.issues.filter(x => x[0] === 'TANGGAL');
  assert.strictEqual(fut.length, 1); assert.match(fut[0][3], /TGL TANDA TERIMA di masa depan/);
  assert.strictEqual(ENGINE.compute(fixture({ submit: '2026-09-22' })).ctx.issues.filter(x => x[0] === 'TANGGAL').length, 0);
});

test('baris Log Penerimaan tanpa isian (sisa NO / ID otomatis) diabaikan', () => {
  const input = fixture({ submit: '2026-09-01' });
  input.log = [row(ENGINE.LOG, { no: 295, idp: 'PNR-00295' })];
  const r = ENGINE.compute(input);
  assert.strictEqual(r.logOut[0], null, 'kolom otomatis dikosongkan');
  assert.ok(!r.ctx.issues.some(x => x[0] === 'PEMBAYARAN'), 'tidak muncul di Cek Data');
});

test('IKK dasar PPh SEBELUM RETENSI: pelepasan retensi tanpa PPh (dan tanpa PPN bawaan)', () => {
  const c = ENGINE.calcInvoice({ template: 'IKK', jenis: 'RETENSI', dpp: 277209737, tarif: 0.0265, dasar: 'SEBELUM RETENSI', ppnOn: false });
  assert.strictEqual(c.pph, 0); assert.strictEqual(c.ppn, 0); assert.strictEqual(c.bayar, 277209737);
  const c2 = ENGINE.calcInvoice({ template: 'IKK', jenis: 'RETENSI', dpp: 277209737, tarif: 0.0265, dasar: 'SETELAH RETENSI', ppnOn: false });
  assert.ok(c2.pph > 0, 'dasar SETELAH RETENSI: PPh retensi dipotong saat pelepasan');
  const input = fixture();
  input.proyek[0] = row(ENGINE.MPRO, { npp: NPP, pelanggan: 'PT CONTOH', singkat: 'CONTOH', nilai: 1e10, nilai_ok: 1e10, tarif: 0.0265, top: 30, aktif: 'YA', template: 'IKK', dasar_pph: 'SEBELUM RETENSI', ret_pct: 0.05, ret_pos: 'AKHIR' }).concat(['']);
  input.register = [row(ENGINE.REG, { tgl: '2026-09-20', nomor: NOMOR, jenis: 'RETENSI', pelanggan: 'PT CONTOH', npp: NPP, dpp: 277209737, ppn: 0, tarif: 0.0265, dasar: 'SEBELUM RETENSI', template: 'IKK', status_inv: 'AKTIF' })];
  const i = ENGINE.compute(input).ctx.invs[0];
  assert.strictEqual(i._a.pph, 0); assert.strictEqual(i._a.kas, 277209737);
});

test('proyek ARSIP: invoice, penerimaan & tagbrut diabaikan, tanpa temuan Cek Data, baris dilaporkan untuk disembunyikan', () => {
  const ARS = '254C 0001 JT', NO2 = 'KU.02.02/WB-4C.0007/2024';
  const input = fixture();
  input.pelanggan.push(row(ENGINE.MPEL, { nama: 'PT LAMA', inv: 'PT LAMA', aktif: 'YA' }));
  input.proyek.push(row(ENGINE.MPRO, { npp: ARS, pelanggan: 'PT LAMA', singkat: 'LAMA', nilai: 5e8, ret_pct: 0.05, aktif: 'ARSIP' }).concat(['']));
  input.register.push(row(ENGINE.REG, { tgl: '2024-03-01', nomor: NO2, jenis: 'PROGRES', pelanggan: 'PT LAMA', npp: ARS, dpp: 1e8, ppn: 11e6 }));
  input.log = [row(ENGINE.LOG, { tgl: '2024-04-01', ref: 'MIGRASI', inv: NO2, nominal: 1e8 })];
  input.tagbrut = [row(ENGINE.TAG, { npp: ARS, nilai: 1e6 })];
  const r = ENGINE.compute(input);
  assert.ok(!r.ctx.invs.some(i => i.npp === ARS), 'invoice arsip tidak ikut dihitung');
  assert.strictEqual(r.ctx.pays.length, 0);
  assert.ok(!r.ctx.M.pro[ARS] && r.ctx.M.arsip[ARS]);
  assert.ok(!r.issues.some(x => JSON.stringify(x).indexOf(ARS) >= 0 || JSON.stringify(x).indexOf('0007/2024') >= 0 || JSON.stringify(x).indexOf('PT LAMA') >= 0), 'tidak ada temuan Cek Data');
  assert.deepStrictEqual(r.arsipRows.reg, [ENGINE.REG.firstRow + 1]);
  assert.deepStrictEqual(r.arsipRows.log, [ENGINE.LOG.firstRow]);
  assert.deepStrictEqual(r.arsipRows.tag, [ENGINE.TAG.firstRow]);
  assert.strictEqual(r.regOut[1].status_inv, 'ARSIP');
  assert.strictEqual(r.logOut[0].cek, 'ARSIP');
  assert.ok(invOf(r), 'invoice aktif tetap dihitung');
});

test('Overview: bulan berjalan & bulan lalu, ganti tahun, tidak melewati bulan berjalan', () => {
  const input = fixture({ submit: '2026-09-21' });
  input.register.push(row(ENGINE.REG, { tgl: '2026-10-02', nomor: 'KU.02.02/WB-4C.0102/2026', jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 50e6, ppn: 5.5e6, tarif: 0.0265, top: 30, status_inv: 'AKTIF' }));
  input.log = [row(ENGINE.LOG, { idp: 'PNR-00001', tgl: '2026-10-05', inv: NOMOR, nominal: 108350000, rekening: 'BNI' })];
  input.light = true;
  const r = ENGINE.compute(input), o = ENGINE.overview(r.ctx, '');
  assert.strictEqual(o.ref, '2026-10'); assert.ok(o.cur); assert.strictEqual(o.asOf, '2026-10-13');
  assert.strictEqual(o.issued.n, 1); assert.strictEqual(o.issued.prevN, 1); assert.strictEqual(o.issued.total, 55.5e6);
  assert.strictEqual(o.receipts, 108350000);
  assert.strictEqual(o.trend.length, 12); assert.strictEqual(o.trend[0].ref, '2025-11'); assert.strictEqual(o.trend[11].ref, '2026-10');
  assert.strictEqual(o.aging.reduce((a, b) => a + b, 0), o.open);
  const sep = ENGINE.overview(r.ctx, '2026-09');
  assert.ok(!sep.cur); assert.strictEqual(sep.asOf, '2026-09-30'); assert.strictEqual(sep.issued.n, 1); assert.ok(sep.open > 0, 'saldo akhir September sebelum pembayaran Oktober');
  assert.strictEqual(ENGINE.overview(r.ctx, '2026-12').ref, '2026-10', 'bulan depan dibatasi ke bulan berjalan');
  const jan = ENGINE.overview(r.ctx, '2026-01'); assert.strictEqual(jan.trend[0].ref, '2025-02'); assert.strictEqual(jan.trend[11].ref, '2026-01');
});

test('File Pajak: rekap tahunan, buku penjualan per bulan (tanggal faktur), kelengkapan dokumen', () => {
  const input = fixture({ no_fp: '04002600398053546', tgl_fp: '2026-10-02', link_inv: 'https://drive.google.com/file/d/a' });
  input.register.push(row(ENGINE.REG, { tgl: '2026-10-05', nomor: 'KU.02.02/WB-4C.0102/2026', jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 50e6, ppn: 5.5e6, tarif: 0.0265, top: 30, status_inv: 'AKTIF' }));
  input.light = true;
  const ctx = ENGINE.compute(input).ctx;
  const rk = ENGINE.pajakReport(ctx, 'REKAP', 2026), sum = rk.blocks[0].rows;
  assert.strictEqual(sum[10][1], 1); assert.strictEqual(sum[11][1], 1); assert.strictEqual(sum[14][1], 2, 'total tahun');
  const okt = ENGINE.pajakReport(ctx, 'BUKPEN', 2026, 10).blocks[0].rows, sep = ENGINE.pajakReport(ctx, 'BUKPEN', 2026, 9).blocks[0].rows;
  assert.strictEqual(okt.length, 2 + 2 + 1, 'faktur Oktober: invoice September (FP 2 Okt) + invoice Oktober tanpa FP');
  assert.strictEqual(sep.length, 2 + 1, 'September kosong karena faktur bertanggal Oktober');
  assert.ok(/HYPERLINK/.test(okt[2][15]), 'link berkas TTD');
  const dok = ENGINE.pajakReport(ctx, 'DOK').blocks[0].rows;
  assert.strictEqual(dok.length, 3); assert.strictEqual(dok[2][2], 'KU.02.02/WB-4C.0102/2026'); assert.ok(/berkas TTD/.test(dok[2][11]));
});

test('KOMPENSASI + PPh sesuai bupot: piutang berkurang tanpa masuk kas/inkaso; PPh diakui sebesar bupot; sisa = kurang bayar', () => {
  // tagihan 111 jt (Netto 100 + PPN 11), PPh sistem 2,65 jt; pelanggan: kas 85,35 jt + kompensasi klaim 20 jt, PPh bupot 2,5 jt, sisa 3,15 jt
  const input = fixture({ submit: '2026-09-21' });
  input.log = [
    row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 85350000, ref: 'BVF-1', rekening: 'MANDIRI 0060097045854' }),
    row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 20000000, ref: 'MEMO-15/X', jenis_trx: 'KOMPENSASI', ket: 'Klaim solar', lunas: '✓', pph_bupot: 2500000, bupot: 'BP-1' })];
  const res = ENGINE.compute(input), i = invOf(res), kom = res.ctx.pays[1];
  assert.deepStrictEqual(kom._cek, []);
  assert.strictEqual(kom._pph, 0, 'PPh tidak di baris kompensasi');
  assert.strictEqual(res.ctx.pays[0]._pph, 2500000, 'PPh di penerimaan kas'); assert.strictEqual(res.ctx.pays[0]._bupotNo, 'BP-1');
  assert.strictEqual(i._res.pot_pph, 2500000);
  assert.strictEqual(i._res.sisa, 3150000);
  assert.strictEqual(i._res.status, 'KURANG BAYAR 3.150.000');
  const k = ENGINE.kartuPlain(res.ctx, NPP, res.ctx.today);
  assert.strictEqual(k.T.kas, 85350000, 'kompensasi bukan penerimaan kas');
  assert.strictEqual(k.T.pot, 2500000);
  const rows = k.groups[0].rows.map(r => r.uraian).join(' | ');
  assert.match(rows, /Dikompensasi dengan utang ke pelanggan — Klaim solar/);
  assert.match(rows, /sesuai bukti potong/);
  // jurnal: utang (D) / piutang (K), tanpa bank
  const pk = ENGINE.payPackage(res.ctx, 'REF MEMO-15/X'), kode = pk.jurnal[0].lines.map(l => l.nama + ':' + l.debit + ':' + l.kredit);
  assert.deepStrictEqual(kode, ['UTANG_KOMPENSASI:20000000:0', 'PIUTANG_USAHA:0:20000000'], 'jurnal kompensasi tanpa PPh');
  assert.strictEqual(pk.rows[0].rekening, 'KOMPENSASI');
  assert.ok(kode.includes('UTANG_KOMPENSASI:20000000:0'), kode.join(' '));
  assert.ok(!kode.some(x => /^BANK/.test(x))); assert.strictEqual(pk.jurnal[0].tcode, 'FB01');
  // akun lawan belum diisi → temuan Parameter
  assert.ok(res.issues.some(x => /UTANG_KOMPENSASI/.test(x[2])));
  // kompensasi wajib REF
  const in2 = fixture(); in2.log = [row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 1000, jenis_trx: 'KOMPENSASI' })];
  assert.match(ENGINE.compute(in2).ctx.pays[0]._cek.join(), /KOMPENSASI WAJIB PUNYA REF/);
});

test('PPh sesuai bupot: kas + PPh bupot = tagihan → LUNAS walau PPh beda dari hitungan sistem; tanpa isian tetap otomatis', () => {
  const input = fixture({ submit: '2026-09-21' });
  input.log = [row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 108500000, ref: 'BVF-2', rekening: 'MANDIRI 0060097045854', pph_bupot: 2500000 })];
  let i = invOf(ENGINE.compute(input));
  assert.strictEqual(i._res.status, 'LUNAS'); assert.strictEqual(i._res.pot_pph, 2500000); assert.strictEqual(i._res.adm, 0);
  input.log = [row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 108350000, ref: 'BVF-3', rekening: 'MANDIRI 0060097045854' })];
  i = invOf(ENGINE.compute(input));
  assert.strictEqual(i._res.status, 'LUNAS'); assert.strictEqual(i._res.pot_pph, 2650000);
});

test('ADJUSTMENT DPP (dasar PPN saja): DPP faktur tetap, piutang & PPh dari DPP − adjustment; kas + kompensasi + PPh = LUNAS (kasus WRK 0141)', () => {
  const input = fixture({ dpp: 8069185245, dpp_adj: 365569857, ppn: 887610377, retensi: 444661870, retpos: 'AKHIR', bruto: 8893237398, umk: 1189622010, submit: '2026-08-06' });
  input.log = [
    row(ENGINE.LOG, { tgl: '2026-10-10', inv: NOMOR, nominal: 5766264127, ref: '086730', rekening: 'MANDIRI 0060097045854' }),
    row(ENGINE.LOG, { tgl: '2026-10-10', inv: NOMOR, nominal: 2187937500, ref: 'MEMO DIR 15-10-2026', jenis_trx: 'KOMPENSASI', ket: 'Klaim solar' })];
  const res = ENGINE.compute(input), i = invOf(res), a = i._a;
  assert.strictEqual(a.dpp, 8069185245, 'DPP faktur tidak berubah');
  assert.strictEqual(a.netto, 7258953518, 'piutang Netto = LK Akuntansi');
  assert.strictEqual(a.pph, 192362268, 'PPh = BAPP');
  assert.strictEqual(i._res.status, 'LUNAS'); assert.strictEqual(i._res.pot_pph, 192362268);
  assert.ok(!res.issues.some(x => x[2] === NOMOR && /tidak sama dengan DPP/.test(x[3])), 'bruto − UM cocok dengan DPP − adjustment');
  const k = ENGINE.kartuPlain(res.ctx, NPP, res.ctx.today);
  assert.match(k.groups[0].rows[0].uraian, /adjustment DPP 365\.569\.857 hanya dasar PPN/);
  assert.strictEqual(k.T.kas, 5766264127);
  const [cash, kom] = res.ctx.pays;
  assert.strictEqual(cash._pph, 192362268); assert.strictEqual(kom._pph, 0); assert.strictEqual(kom._adm, 0);
  // posisi sebelum kompensasi: PPh belum diakui
  assert.strictEqual(ENGINE.invAt(i, '2026-10-10', res.ctx.params).paid.length, 2);
});

test('TTD basah: jenis bawaan INV/PAY/KP/REK, TIDAK mematikan; status DISETUJUI tanpa nama Section Head', () => {
  assert.deepStrictEqual(ENGINE.basahKinds({}), ['INV', 'PAY', 'KP', 'REK', 'REVP']);
  assert.deepStrictEqual(ENGINE.basahKinds({ PERSETUJUAN_TTD_BASAH: 'TIDAK' }), []);
  assert.deepStrictEqual(ENGINE.basahKinds({ PERSETUJUAN_TTD_BASAH: 'inv, pay; tutup' }), ['INV', 'PAY', 'TUTUP', 'REVP']);
  const input = fixture({ submit: '2026-09-21' }), d0 = ENGINE.packageFor(ENGINE.compute(input).ctx, 'INV', NOMOR);
  input.approvals = [row(ENGINE.APPR, { id: 'APV-00001', waktu: '2026-10-13 09:00', jenis: 'PAKET INVOICE', ref: ENGINE.normInv(NOMOR), sidik: d0.fp, oleh: 'maker@kantor.co.id', status: 'DISETUJUI', putus_waktu: '2026-10-13 09:00', catatan: ENGINE.TTD_BASAH_TAG + ' Persetujuan Section Head melalui tanda tangan basah' })];
  const d = ENGINE.packageFor(ENGINE.compute(input).ctx, 'INV', NOMOR);
  assert.strictEqual(d.autoBasah, true); assert.strictEqual(d.appr.basah, true);
  assert.strictEqual(d.appr.teks, '✓ DISETUJUI 2026-10-13 · TTD basah Section Head');
});

test('Serah terima Akuntansi: dokumen disahkan muncul di daftar belum diserahkan, hilang setelah dicatat; disahkan ulang → serahkan lagi', () => {
  const input = fixture({ submit: '2026-09-21' }), k = ENGINE.normInv(NOMOR);
  let ctx = ENGINE.compute(input).ctx; assert.strictEqual(ENGINE.handoverData(ctx).pending.length, 0, 'belum disahkan → tidak didaftar');
  const fp = ENGINE.packageFor(ctx, 'INV', NOMOR).fp;
  input.approvals = [row(ENGINE.APPR, { id: 'APV-00001', waktu: '2026-10-08 09:00', jenis: 'PAKET INVOICE', ref: k, sidik: fp, oleh: 'maker@kantor.co.id', status: 'DISETUJUI', putus_waktu: '2026-10-08 09:00', kode: 'AAAAA-BBBBB', catatan: ENGINE.TTD_BASAH_TAG })];
  let res = ENGINE.compute(input), h = ENGINE.handoverData(res.ctx);
  assert.strictEqual(h.pending.length, 1); assert.strictEqual(h.pending[0].apv, 'APV-00001'); assert.strictEqual(h.pending[0].umur, 5);
  const inv0 = res.ctx.invs[0]; assert.strictEqual(h.pending[0].nilai, inv0._a.dpp, 'Akuntansi: nilai invoice = DPP tanpa PPN'); assert.ok(inv0._a.ppn > 0);
  assert.strictEqual(res.regOut[0].serah, 'BELUM DISERAHKAN');
  assert.ok(res.issues.some(x => x[0] === 'SERAH TERIMA'));
  assert.strictEqual(ENGINE.hoNextNo(res.ctx, 'INV'), 'STD-INV-2026-10-001'); assert.strictEqual(ENGINE.hoNextNo(res.ctx, 'PAY'), 'STD-PNR-2026-10-001'); assert.strictEqual(h.pending[0].info.dpp, res.ctx.invs[0]._a.dpp);
  input.handover = [row(ENGINE.HO, { no: 'STD-2026-10-001', tgl: '2026-10-09', jenis: 'INV', ref: k, apv: 'APV-00001', status: 'DISERAHKAN' })];
  res = ENGINE.compute(input); h = ENGINE.handoverData(res.ctx);
  assert.strictEqual(h.pending.length, 0); assert.strictEqual(res.regOut[0].serah, '✓ DISERAHKAN 09-10-2026 · STD-2026-10-001');
  assert.strictEqual(h.history[0].n, 1); assert.strictEqual(h.history[0].jenis, 'INV'); assert.strictEqual(ENGINE.hoNextNo(res.ctx, 'INV'), 'STD-INV-2026-10-001', 'lembar lama STD-yyyy-mm tidak memengaruhi nomor per jenis');
  assert.strictEqual(h.history[0].rows[0].nilai, inv0._a.dpp, 'lembar lama (nilai kosong / DPP+PPN) dicetak ulang dengan DPP');
  input.approvals.push(row(ENGINE.APPR, { id: 'APV-00002', waktu: '2026-10-10 09:00', jenis: 'PAKET INVOICE', ref: k, sidik: fp, oleh: 'maker@kantor.co.id', status: 'DISETUJUI', putus_waktu: '2026-10-10 09:00', catatan: ENGINE.TTD_BASAH_TAG }));
  res = ENGINE.compute(input); h = ENGINE.handoverData(res.ctx);
  assert.strictEqual(h.pending.length, 1); assert.strictEqual(h.pending[0].ulang, 'STD-2026-10-001'); assert.match(res.regOut[0].serah, /DISAHKAN ULANG APV-00002/);
});

test('Kartu Piutang per tanggal lampau: peringatan merah berisi penerimaan setelah tanggal itu; hari ini tanpa peringatan', () => {
  const input = fixture({ submit: '2026-09-21' });
  input.log = [row(ENGINE.LOG, { tgl: '2026-10-05', inv: NOMOR, nominal: 50000000, ref: 'T1', rekening: 'BNI 149394879' })];
  const ctx = ENGINE.compute(input).ctx;
  assert.strictEqual(ENGINE.posisiWarning(ctx, NPP, ctx.today, ''), '');
  const w = ENGINE.posisiWarning(ctx, NPP, '2026-10-01', 'kosongkan E5');
  assert.match(w, /^⚠ POSISI PER 1 OKTOBER 2026 — BUKAN HARI INI \(13 Oktober 2026\)\. Setelah tanggal ini ada 1 penerimaan Rp 50\.000\.000/);
  input.selectors = { 'Kartu Piutang': NPP, 'Kartu Piutang|asof': '2026-10-01' };
  const rep = ENGINE.compute(input).reports['Kartu Piutang'];
  assert.strictEqual(rep.blocks[0].styles[0].s, 'alert'); assert.strictEqual(rep.from, 7);
  // setiap blok laporan harus lengkap untuk writeReport_ (rows, fmt, styles) — blok tanpa fmt membuat "Perbarui semua laporan" gagal
  rep.blocks.forEach(b => { assert.ok(Array.isArray(b.rows) && b.fmt && typeof b.fmt === 'object' && Array.isArray(b.styles) && Array.isArray(b.merge), 'blok r=' + b.r + ' tidak lengkap'); });
});

test('Rekap Tagihan Proyek: kontrak, sudah ditagih, %, belum ditagih + blok lengkap & diagram', () => {
  const input = fixture({ submit: '2026-09-21', bruto: 100e6 });
  const res = ENGINE.compute(input), L = ENGINE.tagihanProyekRows(res.ctx);
  assert.strictEqual(L.length, 1); assert.strictEqual(L[0].kontrak, 1e9); assert.strictEqual(L[0].ditagih, 100e6);
  assert.strictEqual(L[0].belum, 900e6); assert.ok(Math.abs(L[0].pct - 0.1) < 1e-9); assert.strictEqual(L[0].status, 'Berjalan');
  const rep = res.reports['Rekap Tagihan Proyek'];
  rep.blocks.forEach(b => assert.ok(Array.isArray(b.rows) && b.fmt && Array.isArray(b.styles) && Array.isArray(b.merge)));
  assert.strictEqual(rep.charts[0].type, 'BAR'); assert.strictEqual(rep.charts[0].range[2], 2);
});

test('RA Manual: daftar bulan itu menjadi RA resmi (nilai DPP − PPh), no. invoice singkat, baris tanpa invoice tetap dihitung; RI dari Log Penerimaan', () => {
  const input = fixture({ submit: '2026-09-21' });
  input.selectors = { 'RA-RI Termin': '2026-10' };
  input.log = [row(ENGINE.LOG, { idp: 'PNR-00001', tgl: '2026-10-10', ref: 'TRF1', inv: NOMOR, nominal: 50e6 })];
  input.ramanual = [row(ENGINE.RAM, { bulan: '2026-10', nomor: '0101/2026', pelanggan: 'PT CONTOH', nilai: 60e6 }), row(ENGINE.RAM, { bulan: 'Oktober 2026', nomor: '', pelanggan: 'PT LAIN', proyek: 'Angkutan', nilai: 40e6 })];
  const res = ENGINE.compute(input), rep = res.reports['RA-RI Termin'], sm = rep.blocks[1].rows;
  assert.ok(res.ctx.valDec['2026-10'].manual);
  assert.strictEqual(sm[4][1], 100e6, 'RA final (DPP − PPh) = 60 jt + 40 jt sesuai sheet');
  assert.strictEqual(sm[8][1], 50e6, 'total RI = seluruh uang masuk'); assert.strictEqual(sm[9][1], 0.5, 'pencapaian = total RI ÷ RA final (format pusat)');
  assert.strictEqual(sm[5][1], 50e6, 'RI atas RA = penerimaan 10-10');
  assert.match(rep.blocks[0].rows[1][0], /sheet RA Manual/);
  assert.deepStrictEqual(res.ctx.raManual['2026-10'], { label: 'RA Manual Oktober 2026', n: 2, total: 100e6, luar: 1 });
  assert.ok(res.issues.some(x => x[0] === 'RA MANUAL' && /No invoice kosong/.test(x[3])));
  assert.match(res.regOut[0].validasi_ok, /RA Manual Oktober 2026/);
});

test('Pemeriksaan input invoice: progres > 100% = error dengan saran; nomor progres melompat = peringatan', () => {
  const pro = { tarif: 0.0265, prog: [['KU.02.02/WB-4C.0100/2026', 33744595250, 11, '2026-06-25']] };
  const c = ENGINE.calcInvoice({ template: 'UMUM', jenis: 'PROGRES', nilaiKontrak: 42637832648, progres: 8993237398, tarif: 0.0265 });
  let L = ENGINE.invoiceChecks({ c, jenis: 'PROGRES', tgl: '2026-08-05', today: '2026-10-30', progKe: 13, judul: 'Tagihan Progres Ke-13', nomor: 'KU.02.02/WB-4C.0141/2026', pro, kontrak: 42637832648 });
  const e = L.find(x => x.lvl === 'E'); assert.ok(e && /exceeds the contract/.test(e.t)); assert.strictEqual(e.fix.v, 8893237398);
  assert.ok(L.some(x => x.lvl === 'W' && /skips/.test(x.t)));
  const c2 = ENGINE.calcInvoice({ template: 'UMUM', jenis: 'PROGRES', nilaiKontrak: 42637832648, progres: 8893237398, tarif: 0.0265 });
  L = ENGINE.invoiceChecks({ c: c2, jenis: 'PROGRES', tgl: '2026-08-05', today: '2026-10-30', progKe: 12, judul: 'Tagihan Progres Ke-12', nomor: 'X', pro, kontrak: 42637832648 });
  assert.ok(!L.some(x => x.lvl === 'E')); assert.ok(L.some(x => /Final progress/.test(x.t)));
});

test('Konsistensi data invoice di sheet: DPP sudah dikurangi retensi & adjustment terdeteksi (kasus WRK 0063)', () => {
  const inv = { _a: { dpp: 3695438665, ppn: 445105983, ret: 217378745, retpos: 'AKHIR', adj: 133600618 } };
  const q = ENGINE.invConsistency(inv);
  assert.ok(q); assert.strictEqual(q.dppOk, 4046418027); assert.match(q.why, /retensi & adjustment/);
  assert.strictEqual(ENGINE.invConsistency({ _a: { dpp: 4046418028, ppn: 445105983, ret: 217378745, retpos: 'AKHIR', adj: 133600618 } }), null);
});

test('Month-End AR Closing: 10 langkah, invoice lebih bayar menghambat (merah), siap dihitung', () => {
  const input = fixture({ submit: '2026-09-21' });
  input.log = [row(ENGINE.LOG, { idp: 'PNR-00001', tgl: '2026-10-05', ref: 'T1', inv: NOMOR, nominal: 200e6 })];
  const ctx = ENGINE.compute(input).ctx, d = ENGINE.closingData(ctx, '2026-10');
  assert.strictEqual(d.steps.length, 10);
  const rc = d.steps.find(x => x.k === 'recon'); assert.strictEqual(rc.st, 'r'); assert.ok(d.blocking.includes('Rekonsiliasi per pelanggan'));
  assert.ok(d.ready < d.n); assert.ok(d.report.lebih > 0);
});

test('Master Data: pemeriksaan pelanggan & proyek, perubahan sensitif terdeteksi', () => {
  const all = { pel: [{ nama: 'PT INDAH KIAT PULP & PAPER', npwp: '0010001420521000' }], pro: [{ npp: '254C 0824 JT' }] };
  let L = ENGINE.masterChecks('PEL', { nama: 'PT INDAH KIAT', npwp: '12345', a1: 'x' }, all, '');
  assert.ok(L.some(x => x.lvl === 'E' && /16 digits/.test(x.t))); assert.ok(L.some(x => x.lvl === 'W' && /Similar/.test(x.t)));
  L = ENGINE.masterChecks('PRO', { npp: '254C 0824 JT', pelanggan: 'PT INDAH KIAT PULP & PAPER', singkat: 'X', nilai: 1e9, ret_pct: 0.3 }, all, '');
  assert.ok(L.some(x => /already exists/.test(x.t))); assert.ok(L.some(x => /Retention must/.test(x.t)));
  const d = ENGINE.masterDiff('PRO', { npp: 'A', nilai: 39993668000, lokasi: 'X' }, { npp: 'A', nilai: 39933668000, lokasi: 'X' });
  assert.strictEqual(d.length, 1); assert.ok(d[0].sens);
});

test('v2.9 Reverse Payment: diajukan → tetap dihitung; disetujui → baris DIBALIK, invoice terbuka lagi, persetujuan lama tidak "berubah"', () => {
  const input = fixture({ submit: '2026-09-01' });
  input.paramRek = [['BNI', '149394879', 'BANK_BNI']];
  input.log = [row(ENGINE.LOG, { idp: 'PNR-00001', tgl: '2026-10-10', inv: NOMOR, nominal: 111e6 - 2650000, rekening: 'BNI 149394879' })];
  let r = ENGINE.compute(input);
  const inv0 = r.ctx.invs[0]._res; assert.ok(inv0.closed, 'lunas sebelum dibalik');
  const d = ENGINE.packageFor(r.ctx, 'REVP', 'PNR-00001');
  assert.strictEqual(d.ref, 'PNR-00001'); assert.strictEqual(d.canSubmit, true); assert.ok(d.rows[0].sisaAfter > 1e8);
  const payFp = ENGINE.packageFor(r.ctx, 'PAY', 'PNR-00001').fp;
  const apPay = row(ENGINE.APPR, { id: 'APV-00001', waktu: '2026-10-11 09:00', jenis: 'PAKET PENERIMAAN', ref: 'PNR-00001', sidik: payFp, oleh: 'm@x', status: 'DISETUJUI', putus_waktu: '2026-10-11 09:00' });
  input.approvals = [apPay, row(ENGINE.APPR, { id: 'APV-00002', waktu: '2026-10-12 09:00', jenis: 'PEMBALIKAN PENERIMAAN', ref: 'PNR-00001', sidik: d.fp, oleh: 'm@x', status: 'MENUNGGU', data: JSON.stringify({ ids: ['PNR-00001'], alasan: 'salah invoice' }) })];
  r = ENGINE.compute(input); assert.ok(r.ctx.invs[0]._res.closed, 'menunggu: masih dihitung');
  input.approvals[1] = row(ENGINE.APPR, { id: 'APV-00002', waktu: '2026-10-12 09:00', jenis: 'PEMBALIKAN PENERIMAAN', ref: 'PNR-00001', sidik: d.fp, oleh: 'm@x', status: 'DISETUJUI', putus_waktu: '2026-10-12 10:00', data: JSON.stringify({ ids: ['PNR-00001'], alasan: 'salah invoice' }) });
  r = ENGINE.compute(input);
  assert.ok(!r.ctx.invs[0]._res.closed, 'invoice terbuka lagi'); assert.strictEqual(r.ctx.pays.length, 0); assert.strictEqual(r.ctx.paysRev.length, 1);
  assert.match(r.logOut[0].cek, /DIBALIK/);
  const ap = ENGINE.approvalsPlain(r.ctx).filter(a => a.id === 'APV-00001')[0]; assert.strictEqual(ap.berubah, false);
  const d2 = ENGINE.packageFor(r.ctx, 'REVP', 'PNR-00001'); assert.strictEqual(d2.done, true); assert.strictEqual(d2.canSubmit, false);
  assert.strictEqual(ENGINE.bootstrap(r, 'm@x').reversed.length, 1);
});

test('v2.9 Credit limit: peringatan bila exposure + invoice baru melewati batas kredit', () => {
  const W = ENGINE.invoiceChecks({ c: { bayar: 5e8, total: 5e8 }, jenis: 'LAINNYA', tgl: '2026-10-01', today: '2026-10-13', pro: { tarif: 0.0265 }, limit: 1e9, expo: 7e8 });
  assert.ok(W.some(w => w.lvl === 'W' && /credit limit/.test(w.t)));
  const OK = ENGINE.invoiceChecks({ c: { bayar: 1e8, total: 1e8 }, jenis: 'LAINNYA', tgl: '2026-10-01', today: '2026-10-13', pro: { tarif: 0.0265 }, limit: 1e9, expo: 7e8 });
  assert.ok(!OK.some(w => /credit limit/.test(w.t)));
});

test('v2.9 Rencana Termin alur Section Head: cicilan 50% = (DPP − PPh) × 50%, penjelasan otomatis, keputusan SH dipakai apa adanya, RA final ikut cicilan', () => {
  const input = fixture({ submit: '2026-09-21', validasi: '✓ CAIR', rencana: '2026-10-20', invke: 'Progres 5' });
  let ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  const k = ENGINE.normInv(NOMOR), d = ENGINE.packageFor(ctx, 'VAL', '2026-10', { fresh: true, sh: true }), x = d.items[0];
  assert.strictEqual(x.usul, 'C'); assert.ok(x.full > 0 && x.net0 > 0);
  const plan = { cic: { [k]: { pct: 50, ke: 1, kn: 2 } }, al: {}, pj: {}, note: 'cukup 50%' };
  assert.strictEqual(ENGINE.valCheckUsulan(d, { flow: 'SH', plan }), '');
  const snap = ENGINE.valSnapshot(d, { flow: 'SH', plan, items: [] }), it = snap.items[0];
  assert.strictEqual(snap.flow, 'SH'); assert.strictEqual(it.pct, 50);
  assert.strictEqual(it.nilai, Math.round(x.full * 0.5)); assert.strictEqual(it.nilaiM, it.nilai);
  assert.match(it.pj, /^Cicilan 1 Prog 5 \(50%\)$/);
  assert.strictEqual(snap.nilai, it.nilai);
  ENGINE.valApplyDecisions(snap, snap.items.map(i => ({ nomor: i.nomor, d: i.u || 'N', a: i.alasan || '' })));
  input.approvals = [row(ENGINE.APPR, { id: 'APV-00001', waktu: '2026-10-02 09:00', jenis: 'VALIDASI RENCANA CAIR', ref: '2026-10', sidik: ENGINE.valSidik(d.fp, snap.items), oleh: 'maker@kantor.co.id', status: 'DISETUJUI', putus_oleh: 'sh@kantor.co.id', putus_waktu: '2026-10-02 10:00', data: JSON.stringify(snap) })];
  const res = ENGINE.compute(JSON.parse(JSON.stringify(input))), sm = res.reports['RA-RI Termin'].blocks[1].rows;
  assert.strictEqual(sm[4][1], it.nilai, 'RA final = nilai cicilan (DPP − PPh)');
  assert.strictEqual(ENGINE.packageFor(res.ctx, 'VAL', '2026-10').flowSH, true);
  // "Dalam Proses Penyelesaian" wajib beralasan
  const d2 = ENGINE.packageFor(ctx, 'VAL', '2026-10', { fresh: true, sh: true }); d2.items[0].usul = 'H';
  assert.match(ENGINE.valCheckUsulan(d2, { flow: 'SH', plan: { al: {} } }), /alasan/);
  assert.strictEqual(ENGINE.raPlanPj({ invke: 'Progres 12', net0: 40, full: 100 }, 0, 0), 'Sisa Cicilan Prog 12');
});

test('v2.9.3 penjelasan "Sisa PPN" bila netto sudah lunas dan tinggal PPN', () => {
  assert.strictEqual(ENGINE.raPlanPj({ invke: 'Progres 3', net0: 0, full: 100, sisa0: 11 }, 0, 0), 'Sisa PPN Prog 3');
  assert.strictEqual(ENGINE.raPlanPj({ invke: 'Progres 3', net0: 100, full: 100, sisa0: 111 }, 0, 0), 'Prog 3');
});

test('v2.9.3 invoice WIKA-WITON (jasa manajemen) tanpa nilai kontrak tidak dianggap error', () => {
  const base = { c: { bayar: 1e8, total: 1.11e8 }, jenis: 'PROGRES', tgl: '2026-11-02', today: '2026-11-03', kontrak: 0 };
  assert.ok(!ENGINE.invoiceChecks(Object.assign({ pro: { template: 'WIKA-WITON', tarif: 0.02 } }, base)).some(w => /Contract value/.test(w.t)));
  assert.ok(ENGINE.invoiceChecks(Object.assign({ pro: { template: 'UMUM', tarif: 0.02 } }, base)).some(w => /Contract value/.test(w.t)));
});

test('pengembalian UM kumulatif setelah adendum kurang (kasus NPP 254C 1092 JT, cocok BAT)', () => {
  // kontrak awal lebih besar; adendum kurang → nilai kontrak 2.067.813.621. Prog 1 sudah memotong UM 124.025.053 (90,29% kontrak lama).
  const p = { template: 'UMUM', nilai: 2067813621, adendum: [], nilai_ok: 2067813621, um: 137363000, um_awal: 0, ret_pct: 0.05, ret_pos: 'AWAL', tarif: 0.0265, dasar_pph: '', tampil_pph: 'YA',
    umLengkap: true, umSisa: 137363000 - 124025053, prog: [['KU.02.02/WB-4C.0060/2026', 1991279135, 1, '2026-06-01', 124025053]] };
  const S = { tgl: '2026-11-05', jenis: 'PROGRES', progres: '76534486', items: [], dpp: '', ppnOn: true };
  const c = ENGINE.calcInvoice(ENGINE.invoiceInput(p, S, 0, 'KU.02.02/WB-4C.0250/2026'));
  assert.strictEqual(c.umk, 13337947, 'potongan UM = sisa UM (progres kumulatif 100%)');
  assert.strictEqual(c.retensi, 3826724);
  assert.strictEqual(c.dpp, 59369815);
  assert.ok(Math.abs(c.total - 65900495) <= 2, 'total sesuai BAT (selisih pembulatan ≤ Rp2): ' + c.total);
  assert.ok(c.umKum && c.umKum.fin && c.umLbl === 'Pengembalian Sisa Uang Muka');
  // revisi Prog 1 sendiri tidak ikut dihitung sebagai "lalu"; riwayat tidak lengkap (UM sebelum sistem) → rumus lama per termin
  const c2 = ENGINE.calcInvoice(ENGINE.invoiceInput(Object.assign({}, p, { um_awal: 1e6 }), S, 0, 'X'));
  assert.strictEqual(c2.umk, Math.round(76534486 / 2067813621 * 137363000));
  // tanpa adendum hasil kumulatif = per termin (invoice lama tidak berubah)
  const u1 = Math.round(500000000 / 2067813621 * 137363000), p3 = Object.assign({}, p, { umSisa: 137363000 - u1, prog: [['A', 500000000, 1, '2026-06-01', u1]] });
  const c3 = ENGINE.calcInvoice(ENGINE.invoiceInput(p3, Object.assign({}, S, { progres: '300000000' }), 0, 'B'));
  assert.ok(Math.abs(c3.umk - 300000000 / 2067813621 * 137363000) <= 1 && !c3.umKum);
});

test('v2.11: peran KOORDINATOR tersedia & keputusan koordinator tercatat a.n. Section Head', () => {
  assert.strictEqual(ENGINE.isKoord({ catatan: '[KOORDINATOR a.n. Anas Afifudin] ok' }), true);
  assert.strictEqual(ENGINE.isKoord({ catatan: '[DELEGASI a.n. Anas]' }), false);
  assert.strictEqual(ENGINE.isDelegasi({ catatan: '[KOORDINATOR a.n. Anas Afifudin]' }), false);
});

test('v2.20 RA: label baru tanpa simbol (label lama tetap terbaca), tanggal cair tidak wajib saat diajukan, sheet P&E RA-RI hanya RA disetujui', () => {
  assert.strictEqual(ENGINE.usulCode('✓ CAIR'), 'C'); assert.strictEqual(ENGINE.usulCode('TARGET CAIR'), 'C');
  assert.strictEqual(ENGINE.usulCode('◇ CADANGAN'), 'S'); assert.strictEqual(ENGINE.usulCode('POTENSI TAMBAHAN'), 'S');
  assert.strictEqual(ENGINE.usulCode('⏸ HOLD'), 'H'); assert.strictEqual(ENGINE.usulCode('ADA KENDALA'), 'H');
  assert.strictEqual(ENGINE.usulCode('→ BULAN DEPAN'), 'N'); assert.strictEqual(ENGINE.usulCode('GESER'), 'N');
  const input = fixture({ submit: '2026-09-21', validasi: 'TARGET CAIR', rencana: '', invke: 'Progres 5' });
  let ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  assert.strictEqual(ENGINE.peRARI(ctx, '2026-10').ok, false, 'belum disetujui → kosong');
  const d = ENGINE.packageFor(ctx, 'VAL', '2026-10', { fresh: true, sh: true });
  assert.strictEqual(d.items[0].usul, 'C');
  assert.strictEqual(ENGINE.valCheckUsulan(d, { flow: 'SH', plan: { al: {} } }), '', 'tanpa tanggal tetap boleh diajukan');
  const snap = ENGINE.valSnapshot(d, { flow: 'SH', plan: {}, items: [] });
  ENGINE.valApplyDecisions(snap, snap.items.map(i => ({ nomor: i.nomor, d: i.u || 'N', a: '' })));
  input.approvals = [row(ENGINE.APPR, { id: 'APV-00001', waktu: '2026-10-02 09:00', jenis: 'VALIDASI RENCANA CAIR', ref: '2026-10', sidik: ENGINE.valSidik(d.fp, snap.items), oleh: 'maker@kantor.co.id', status: 'DISETUJUI', putus_oleh: 'sh@kantor.co.id', putus_waktu: '2026-10-02 10:00', data: JSON.stringify(snap) })];
  ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  let pe = ENGINE.peRARI(ctx, '2026-10');
  assert.ok(pe.ok); assert.match(pe.status, /DISETUJUI/);
  let r = pe.block.rows; assert.deepStrictEqual(r[0].slice(6, 7), ['NILAI RA']);
  assert.strictEqual(r[2][8], 'Progres 5'); assert.strictEqual(r[2][9], '—', 'tanggal belum diisi = —'); assert.strictEqual(r[2][6], snap.items[0].nilai);
  // tanggal cair diisi SETELAH disetujui (kolom RENCANA TGL CAIR) → tampil, lembar tidak dianggap berubah
  input.register[0][ENGINE.REG.cols.findIndex(c => c[0] === 'rencana')] = '2026-10-20';
  const res2 = ENGINE.compute(JSON.parse(JSON.stringify(input)));
  pe = ENGINE.peRARI(res2.ctx, '2026-10'); assert.strictEqual(pe.block.rows[2][9], '2026-10-20');
  const pk = ENGINE.packageFor(res2.ctx, 'VAL', '2026-10'); assert.strictEqual(pk.berubah, false); assert.strictEqual(pk.items[0].rtgl, '2026-10-20');
});

test('v2.20 Section Head mengubah cicilan saat approve: nilai RA dihitung ulang', () => {
  const input = fixture({ submit: '2026-09-21', validasi: 'TARGET CAIR', rencana: '', invke: 'Progres 5' });
  const ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  const d = ENGINE.packageFor(ctx, 'VAL', '2026-10', { fresh: true, sh: true }), x = d.items[0];
  const snap = ENGINE.valSnapshot(d, { flow: 'SH', plan: {}, items: [] });
  assert.strictEqual(snap.items[0].pct, 0);
  const err = ENGINE.valApplyDecisions(snap, [{ nomor: x.nomor, d: 'C', a: '', pct: 40, ke: 1, kn: 3 }]);
  assert.strictEqual(err, '');
  const it = snap.items[0];
  assert.strictEqual(it.pct, 40); assert.strictEqual(it.kn, 3); assert.strictEqual(it.nilai, Math.round(x.full * 0.4)); assert.strictEqual(snap.nilai, it.nilai);
  assert.match(it.pj, /Cicilan 1 Prog 5 \(40%\)/);
  // kembali penuh
  ENGINE.valApplyDecisions(snap, [{ nomor: x.nomor, d: 'C', a: '', pct: 0 }]);
  assert.strictEqual(snap.items[0].pct, 0); assert.strictEqual(snap.items[0].nilai, Math.round(x.net0));
  // tanpa pct (keputusan lama) tidak mengubah cicilan
  ENGINE.valApplyDecisions(snap, [{ nomor: x.nomor, d: 'S', a: '' }]);
  assert.strictEqual(snap.items[0].dec, 'S');
});

test('v2.21 template WIKA-HARBOUR: angka sama dengan Progres 9 (Payment Certificate) dan sama dengan IKK', () => {
  const f = { template: 'WIKA-HARBOUR', jenis: 'PROGRES', nilaiKontrak: 36558569500, progres: 640000000, umDiterima: 0, retPct: 0.05, tarif: 0.0265, dasar: 'SETELAH RETENSI', tampilPPh: 'YA' };
  const c = ENGINE.calcInvoice(f);
  assert.deepStrictEqual([c.dpp, c.ppn, c.total, c.retensi, c.bayar, c.showPPh, c.retPos], [640000000, 70400000, 710400000, 32000000, 678400000, false, 'AKHIR']);
  const c10 = ENGINE.calcInvoice(Object.assign({}, f, { progres: 1920000000 }));
  assert.strictEqual(c10.bayar, 2035200000);
  const ikk = ENGINE.calcInvoice(Object.assign({}, f, { template: 'IKK' }));
  ['dpp', 'ppn', 'total', 'retensi', 'bayar', 'pph', 'netto'].forEach(k => assert.strictEqual(c[k], ikk[k], k));
  assert.ok(ENGINE.OPT.template.indexOf('WIKA-HARBOUR') >= 0);
  const a = ENGINE.invoiceAmounts({ dpp: 277209737, ppn: 0, jenis: 'RETENSI', template: 'WIKA-HARBOUR', dasar: 'SEBELUM RETENSI', tarif: 0.0265 }, null, {});
  assert.strictEqual(a.pph, 0, 'pelepasan retensi AKHIR dasar SEBELUM RETENSI tanpa PPh, sama dengan IKK');
});

test('v2.21 WIKA-HARBOUR: dasar PPh selalu progres penuh (1.920.000.000 x 2,65%)', () => {
  const input = fixture();
  input.proyek[0] = row(ENGINE.MPRO, { npp: NPP, pelanggan: 'PT CONTOH', singkat: 'CONTOH', nilai: 36558569500, nilai_ok: 36558569500, tarif: 0.0265, top: 30, aktif: 'YA', template: 'WIKA-HARBOUR', dasar_pph: 'SETELAH RETENSI', ret_pct: 0.05, ret_pos: 'AKHIR' }).concat(['']);
  const res = ENGINE.compute(JSON.parse(JSON.stringify(input)));
  const p = ENGINE.bootstrap(res, 'maker@kantor.co.id').proyek.filter(x => x.npp === NPP)[0];
  assert.strictEqual(p.dasar_pph, 'SEBELUM RETENSI');
  const c = ENGINE.calcInvoice({ template: 'WIKA-HARBOUR', jenis: 'PROGRES', nilaiKontrak: 36558569500, progres: 1920000000, umDiterima: 0, retPct: 0.05, tarif: 0.0265, dasar: p.dasar_pph });
  assert.strictEqual(c.pph, 50880000);
  const a = ENGINE.invoiceAmounts({ dpp: c.dpp, ppn: c.ppn, retensi: c.retensi, retpos: 'AKHIR', tarif: 0.0265, dasar: p.dasar_pph, template: 'WIKA-HARBOUR' }, null, {});
  assert.strictEqual(a.pph, 50880000);
  assert.strictEqual(a.kas, 1920000000 - 96000000 + 211200000 - 50880000);
});

test('v2.21 RA TTD basah: sidik ulang (fresh, alur SH) sama dengan fp0 walau ada cicilan; berubah bila nilai invoice berubah', () => {
  const K = n => 'KU.02.02/WB-4C.' + n + '/2026';
  const input = fixture(); input.today = '2026-12-02';
  input.proyek[0] = row(ENGINE.MPRO, { npp: NPP, pelanggan: 'PT CONTOH', singkat: 'CONTOH', nilai: 1e10, nilai_ok: 1e10, tarif: 0.0265, top: 30, aktif: 'YA' }).concat(['']);
  input.register = [1, 2, 3].map(i => row(ENGINE.REG, { no: i, tgl: '2026-09-0' + i, nomor: K('010' + i), jenis: 'PROGRES', pelanggan: 'PT CONTOH', npp: NPP, dpp: 100e6 * i, ppn: 11e6 * i, tarif: 0.0265, top: 30, status_inv: 'AKTIF', submit: '2026-09-0' + i, validasi: i === 1 ? 'TARGET CAIR' : i === 2 ? 'ADA KENDALA' : 'GESER' }));
  let ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx; const ref = '2026-12';
  const d = ENGINE.packageFor(ctx, 'VAL', ref, { fresh: true, sh: true });
  const snap = ENGINE.valSnapshot(d, { flow: 'SH', plan: { cic: { [ENGINE.normInv(K('0102'))]: { pct: 40, ke: 1, kn: 2 } }, al: {}, pj: {} }, items: [] }); snap.ap = 1;
  input.approvals.push(row(ENGINE.APPR, { id: 'APV-1', waktu: '2026-12-02 09:50', jenis: ENGINE.DOC.VAL, ref, sidik: d.fp, oleh: 'maker@kantor.co.id', status: 'MENUNGGU', data: JSON.stringify(snap) }));
  ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  assert.strictEqual(ENGINE.packageFor(ctx, 'VAL', ref, { fresh: true, sh: true }).fp, snap.fp0, 'tanpa perubahan data → boleh disahkan');
  input.register[0][ENGINE.REG.cols.findIndex(c => c[0] === 'dpp')] = 150e6;
  ctx = ENGINE.compute(JSON.parse(JSON.stringify(input))).ctx;
  assert.notStrictEqual(ENGINE.packageFor(ctx, 'VAL', ref, { fresh: true, sh: true }).fp, snap.fp0, 'nilai invoice berubah → ditolak');
});
