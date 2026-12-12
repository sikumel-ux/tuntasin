/** TUNTAS — Kas & Iuran Sampah RT. Backend Google Apps Script + Google Sheet.
 *  Jalankan setup() sekali, lalu Deploy > Web app. */
const H = {
  Warga: ['ID','Nama','Tipe','WA','Iuran','Mulai','Password','Status'],
  Iuran: ['NoKuitansi','Tanggal','WargaID','Nama','Tipe','Periode','Nominal','Metode'],
  Kas: ['ID','Tanggal','Jenis','Keterangan','Nominal'],
  Pengaturan: ['Kunci','Nilai']
};
const TZ = Session.getScriptTimeZone();
const ss = () => SpreadsheetApp.getActiveSpreadsheet();
const sh = n => ss().getSheetByName(n);
const today = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

function setup() {
  Object.keys(H).forEach(n => {
    const s = sh(n) || ss().insertSheet(n);
    if (!s.getLastRow()) s.getRange(1, 1, 1, H[n].length).setValues([H[n]]).setFontWeight('bold');
    s.getRange(1, 1, s.getMaxRows(), H[n].length).setNumberFormat('@');
  });
  const p = sh('Pengaturan');
  if (p.getLastRow() < 2) p.getRange(2, 1, 4, 2).setValues([
    ['nama_rt', 'RT 04'], ['admin_user', 'admin'], ['admin_pass', 'admin123'], ['tarif_pon', '10000']]);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('TUNTAS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function rd(n) {
  const v = sh(n).getDataRange().getValues(), h = v.shift();
  return v.filter(r => r[0] !== '').map(r => {
    const o = {};
    h.forEach((k, i) => { let x = r[i]; if (x instanceof Date) x = Utilities.formatDate(x, TZ, 'yyyy-MM-dd'); o[k] = x; });
    ['Iuran', 'Nominal'].forEach(k => { if (k in o) o[k] = Number(o[k]) || 0; });
    return o;
  });
}
function add(n, rows) { const s = sh(n); s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); }
function cfg() { const o = {}; rd('Pengaturan').forEach(r => o[r.Kunci] = String(r.Nilai)); return o; }
function setCfg(k, v) {
  const s = sh('Pengaturan'), d = s.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === k) { s.getRange(i + 1, 2).setValue(v); return; }
  add('Pengaturan', [[k, v]]);
}

function boot(role, me, st) {
  const I = rd('Iuran'), K = rd('Kas');
  const iur = I.reduce((a, x) => a + x.Nominal, 0);
  const km = K.filter(x => x.Jenis === 'masuk').reduce((a, x) => a + x.Nominal, 0);
  const kk = K.filter(x => x.Jenis !== 'masuk').reduce((a, x) => a + x.Nominal, 0);
  const o = { role, set: { nama_rt: st.nama_rt, tarif_pon: Number(st.tarif_pon) || 0 }, kas: K,
    masuk: iur + km, keluar: kk, saldo: iur + km - kk };
  if (role === 'admin') { o.warga = rd('Warga'); o.iuran = I; }
  else { o.me = Object.assign({}, me, { Password: '' }); o.iuran = I.filter(x => String(x.WargaID) === String(me.ID)); }
  return o;
}

/** Satu pintu untuk semua panggilan dari halaman (google.script.run.api) */
function api(r) {
  const st = cfg(); let role, me;
  if (r.u === st.admin_user && r.p === st.admin_pass) role = 'admin';
  else {
    me = rd('Warga').filter(w => (String(w.WA) === String(r.u) || String(w.ID) === String(r.u)) &&
      String(w.Password) === String(r.p) && w.Status !== 'nonaktif')[0];
    if (me) role = 'warga';
  }
  if (!role) throw new Error('Login gagal: WA/ID atau password salah');
  if (r.a === 'boot') return boot(role, me, st);

  const L = LockService.getScriptLock(); L.waitLock(20000);
  try {
    if (r.a === 'pass') {
      if (String(r.baru).length < 4) throw new Error('Password minimal 4 karakter');
      if (role === 'admin') setCfg('admin_pass', r.baru);
      else {
        const s = sh('Warga'), d = s.getDataRange().getValues();
        for (let i = 1; i < d.length; i++) if (String(d[i][0]) === String(me.ID)) s.getRange(i + 1, 7).setValue(String(r.baru));
      }
      return { ok: true };
    }
    if (role !== 'admin') throw new Error('Hanya admin');

    if (r.a === 'iuran') {
      const w = rd('Warga').filter(x => x.ID === r.id)[0];
      if (!w) throw new Error('Warga tidak ditemukan');
      if (!r.per || !r.per.length) throw new Error('Pilih periode / tanggal dulu');
      if (!(Number(r.nominal) > 0)) throw new Error('Nominal tidak valid');
      const I = rd('Iuran');
      const paid = {}; I.filter(x => String(x.WargaID) === w.ID).forEach(x => paid[String(x.Periode)] = 1);
      r.per.forEach(k => { if (paid[k]) throw new Error(k + ' sudah tercatat, tidak boleh dobel'); });
      const nos = {}; I.forEach(x => nos[x.NoKuitansi] = 1);
      const yr = today().slice(0, 4);
      const no = 'KW-' + yr + '-' + ('0000' + (Object.keys(nos).length + 1)).slice(-4);
      add('Iuran', r.per.map(k => [no, today(), w.ID, w.Nama, w.Tipe, k, Number(r.nominal), r.metode || 'Tunai']));
      return { no };
    }
    if (r.a === 'kas') {
      if (!(Number(r.nominal) > 0)) throw new Error('Nominal tidak valid');
      add('Kas', [['K' + Date.now(), r.tgl || today(), r.jenis === 'keluar' ? 'keluar' : 'masuk', r.ket || '', Number(r.nominal)]]);
      return { ok: true };
    }
    if (r.a === 'warga') {
      if (!r.nama) throw new Error('Nama wajib diisi');
      const W = rd('Warga'); let mx = 0;
      W.forEach(x => mx = Math.max(mx, parseInt(String(x.ID).replace(/\D/g, ''), 10) || 0));
      if (r.wa && W.some(x => String(x.WA) === String(r.wa))) throw new Error('Nomor WA sudah terdaftar');
      const id = 'W' + ('000' + (mx + 1)).slice(-3), pw = String(r.pw || Math.floor(1000 + Math.random() * 9000));
      add('Warga', [[id, r.nama, r.tipe === 'Pon' ? 'Pon' : 'Anggota Tetap', r.wa || id, Number(r.iuran) || 0, r.mulai || today(), pw, 'aktif']]);
      return { id, pw };
    }
    if (r.a === 'tarif') { setCfg('tarif_pon', String(Number(r.tarif) || 0)); return { ok: true }; }
  } finally { L.releaseLock(); }
  throw new Error('Aksi tidak dikenal');
}
