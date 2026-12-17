/** APLIKASI NILAI SISWA - SMK NEGERI 2 PATI | Database: Google Spreadsheet (script terikat) */
const kkm = () => Number(PropertiesService.getScriptProperties().getProperty('KKM')) || 75; // KKM dapat diatur admin
const JUR = {B:['DPIB','Desain Pemodelan dan Informasi Bangunan'],E:['TAV','Teknik Audio Video'],L:['TOI','Teknik Otomasi Industri'],M:['TP','Teknik Pemesinan'],O:['TKRO','Teknik Kendaraan Ringan Otomotif'],D:['DKV','Desain Komunikasi Visual']};
const MAPEL = {
  X:['A. Pendidikan Agama dan Budi Pekerti','A. Pendidikan Pancasila','A. Bahasa Indonesia','A. Pendidikan Jasmani, Olahraga, dan Kesehatan','A. Sejarah','A. Seni','B. Matematika','B. Bahasa Inggris','B. Informatika','B. Proyek Ilmu Pengetahuan Alam dan Sosial','B. Dasar-Dasar Program Keahlian','Koding dan Kecerdasan Artifisial','Mata Pelajaran Pilihan','Mulok Bahasa Jawa'],
  XI:['A. Pendidikan Agama dan Budi Pekerti','A. Pendidikan Pancasila','A. Bahasa Indonesia','A. Pendidikan Jasmani, Olahraga, dan Kesehatan','A. Sejarah','B. Matematika','B. Bahasa Inggris','Mata Pelajaran Konsentrasi Keahlian','Projek Kreatif dan Kewirausahaan','Mata Pelajaran Pilihan','Mulok Bahasa Jawa'],
  XII:['A. Pendidikan Agama dan Budi Pekerti','A. Pendidikan Pancasila','A. Bahasa Indonesia','B. Matematika','B. Bahasa Inggris','Mata Pelajaran Konsentrasi Keahlian','Projek Kreatif dan Kewirausahaan','Mata Pelajaran Pilihan','Mulok Bahasa Jawa']
};
const SS = () => SpreadsheetApp.getActiveSpreadsheet();
let _M = null; // daftar mata pelajaran dibaca dari sheet 'Mapel' (bisa diubah admin)
function mapelList() { if (!_M) { const s = SS().getSheetByName('Mapel'); _M = s && s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 4).getValues() : []; } return _M; }
const sn = t => mapelList().filter(r => r[0] == t).map(r => r[2]);
const ALL = () => mapelList().map(r => r[2]);
const KELOMPOK = ['Umum', 'Kejuruan', 'Pilihan', 'Muatan Lokal'];
function kelDefault(n) {
  if (/^Mulok/.test(n)) return 'Muatan Lokal';
  if (/^(Mata Pelajaran Pilihan|Koding)/.test(n)) return 'Pilihan';
  if (/^(B\. Dasar-Dasar Program Keahlian|Mata Pelajaran Konsentrasi Keahlian|Projek Kreatif)/.test(n)) return 'Kejuruan';
  return 'Umum';
}
const kelMap = () => { const o = {}; mapelList().forEach(x => o[x[2]] = x[3] || kelDefault(x[1])); return o; };
const kepsek = () => { const p = PropertiesService.getScriptProperties(); return { nama: p.getProperty('KEPSEK_NAMA') || 'Wijanarko, S.Pd, M.Si', nip: p.getProperty('KEPSEK_NIP') || '196709101990031004' }; };
const mapelAll = () => ({ X: sn('X'), XI: sn('XI'), XII: sn('XII') });
const chk = s => { if (s && ALL().indexOf(s) < 0) throw new Error('Mata pelajaran tidak valid'); };
// ===== AKUN & HAK AKSES (sheet "Pengaturan") =====
const MENUS = ['beranda', 'susulan', 'nilaisusulan', 'peringkat', 'carisiswa', 'legger', 'transkrip', 'admin'];
/** Cek sesi + hak akses. need: kosong = menu 'admin'; '!' = khusus admin; 'a,b' = salah satu menu tsb. Admin selalu boleh. */
const A = (t, need) => {
  const j = CacheService.getScriptCache().get('t_' + t); let u = null; try { u = JSON.parse(j); } catch (e) {}
  if (!u || !u.role) throw new Error('Sesi habis, silakan login ulang');
  if (u.role === 'admin') return u;
  if (need !== '!' && u.role === 'guru' && (u.menus || []).some(m => (need || 'admin').split(',').indexOf(m) >= 0)) return u;
  throw new Error('Anda tidak memiliki hak akses untuk aksi ini');
};
const PW_SALT = 'smkn2pati#';
const hashPw = p => 'sha256:' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, PW_SALT + p).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
const cekPw = (s, p) => { s = String(s); return s.indexOf('sha256:') === 0 ? s === hashPw(String(p)) : s !== '' && s === String(p); }; // password di sheet boleh teks biasa
function akunSheet() {
  let s = SS().getSheetByName('Pengaturan');
  if (!s) {
    s = SS().insertSheet('Pengaturan'); s.getRange('A:B').setNumberFormat('@');
    s.getRange(1, 1, 1, 6).setValues([['Username', 'Password', 'Nama', 'Peran', 'Menu', 'Aktif']]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff'); s.setFrozenRows(1);
    s.getRange(2, 1, 3, 6).setValues([
      ['admin', PropertiesService.getScriptProperties().getProperty('ADMIN_PASS') || 'admin123', 'Administrator', 'admin', MENUS.join(','), 'Y'],
      ['guru', 'guru123', 'Guru Mata Pelajaran', 'guru', 'beranda,susulan,nilaisusulan,carisiswa,legger', 'Y'],
      ['pengunjung', '', 'Pengunjung', 'pengunjung', 'beranda,carisiswa', 'Y']]);
  }
  return s;
}
function akunRows() {
  const s = akunSheet(); if (s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 6).getValues().map(r => ({ u: String(r[0]).trim(), p: String(r[1]), nama: String(r[2]), role: String(r[3]).trim().toLowerCase(), menus: String(r[4]).split(/[,;\s]+/).filter(Boolean), aktif: String(r[5]).trim().toUpperCase() !== 'N' })).filter(a => a.u);
}
const sesi = a => ({ u: a.u, nama: a.nama || a.u, role: a.role, menus: a.role === 'admin' ? MENUS : a.menus.filter(m => MENUS.indexOf(m) >= 0 && (a.role === 'guru' || m !== 'admin')) });
function login(u, p) {
  const a = akunRows().find(x => x.u.toLowerCase() === String(u).trim().toLowerCase());
  if (!a || !a.aktif || !cekPw(a.p, p)) throw new Error('Username atau kata sandi salah');
  const user = sesi(a), t = Utilities.getUuid(); CacheService.getScriptCache().put('t_' + t, JSON.stringify(user), 21600); return { tok: t, user };
}
function tamu() { const a = akunRows().find(x => x.role === 'pengunjung' && x.aktif) || { u: 'pengunjung', nama: 'Pengunjung', role: 'pengunjung', menus: ['beranda', 'carisiswa'] }; return sesi(a); }
function me(tok) { const j = CacheService.getScriptCache().get('t_' + tok); if (!j) throw new Error('Sesi habis'); return JSON.parse(j); }
function listAkun(tok) { A(tok, '!'); return akunRows().map(a => ({ u: a.u, nama: a.nama, role: a.role, menus: a.menus, aktif: a.aktif })); }
function saveAkun(tok, list) {
  A(tok, '!'); const s = akunSheet(), old = {};
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(r => old[String(r[0]).trim()] = String(r[1]));
  const seen = {}, out = [];
  list.forEach(a => {
    const u = String(a.u).trim(); if (!u) return; if (seen[u.toLowerCase()]) throw new Error('Username ganda: ' + u); seen[u.toLowerCase()] = 1;
    if (['admin', 'guru', 'pengunjung'].indexOf(a.role) < 0) throw new Error('Peran tidak valid');
    const pw = a.p ? hashPw(String(a.p)) : (old[a.u0] !== undefined ? old[a.u0] : (old[u] || ''));
    if (a.role !== 'pengunjung' && !pw) throw new Error('Kata sandi wajib diisi untuk ' + u);
    out.push([u, pw, a.nama, a.role, (a.menus || []).filter(m => MENUS.indexOf(m) >= 0).join(','), a.aktif ? 'Y' : 'N']);
  });
  if (!out.some(r => r[3] === 'admin' && r[5] === 'Y')) throw new Error('Minimal harus ada 1 akun admin aktif');
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 6).clearContent();
  s.getRange(2, 1, out.length, 6).setValues(out); return 'Akun tersimpan (' + out.length + ')';
}
function data(n) { const s = SS().getSheetByName(n); return s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).getValues() : []; }

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return ContentService.createTextOutput('OK'); // uji koneksi API
  akunSheet();
  if (!SS().getSheetByName('Siswa')) setup();
  else {
    if (sn('X')[0] && SS().getSheetByName(sn('X')[0]).getRange(1, 3).getValue() === 'Kelas') sinkron(); // migrasi otomatis
    if (SS().getSheetByName('Mapel').getRange(1, 4).getValue() !== 'Kelompok') upgrade(); // kelompok mapel, PSAJ, biodata
  }
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Nilai Siswa SMKN 2 Pati')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Jalankan sekali: membuat seluruh sheet (Jurusan, Kelas, WaliKelas, Siswa, Mapel + 32 sheet mapel) */
function setup() {
  const ss = SS();
  const mk = (n, h) => {
    let s = ss.getSheetByName(n);
    if (!s) { s = ss.insertSheet(n); s.appendRow(h); s.setFrozenRows(1);
      s.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff');
      if (h[0] === 'NIS') s.getRange('A:A').setNumberFormat('@'); }
    return s;
  };
  const j = mk('Jurusan', ['Kode', 'Singkatan', 'Kepanjangan']);
  if (j.getLastRow() < 2) Object.keys(JUR).forEach(k => j.appendRow([k, JUR[k][0], JUR[k][1]]));
  const k = mk('Kelas', ['Kelas', 'Tingkat', 'KodeJurusan', 'Jurusan', 'Rombel']);
  const w = mk('WaliKelas', ['Kelas', 'Nama', 'NIP']);
  if (k.getLastRow() < 2) {
    const r = [], wr = [];
    ['X', 'XI', 'XII'].forEach(t => Object.keys(JUR).forEach(c => [1, 2, 3].forEach(n => { const nm = t + ' ' + c + n; r.push([nm, t, c, JUR[c][0], n]); wr.push([nm, '', '']); })));
    k.getRange(2, 1, r.length, 5).setValues(r);
    w.getRange(2, 1, wr.length, 3).setValues(wr);
    // contoh data dari legger X-D3
    const nama = ['AGIL DWI SAPUTRA','AKBAR YAHYA MAULANA PRAYITNO PUTRA','ANANDITA LINTANG SARY','ANGGUN ISNA FARANTI','ARGONTARA HARUN AL MISKI KAMANURU','AVDINDA WURIZKA','DAVIN PRAKAS ELVIANO','DELLA OKTAVIA','DELVIN RADITYA PUTRA','DENITA DYAN PRAMUSTI','DHIAR RAHMAN','DIANDRA SEKARTAJI','ERLANGGA TRESNA VANO','FAKHRIDHO AZRIL MAULANA','GIO CANDRA WIBOWO','HILMATUL FADHILAH','ISA LEFIANA DEWI','KEVIN ILHAM SUSANTO','LUTHFIA SARI RAHMA NINGRUM','MARLINA YULIA ALIANSA','MILADI JOLAN KADAFI','MOHAMMAD ILHAM SAPUTRO','MOZA VALENTINA VEBIOLA','MUHAMMAD FARHAN NUR HUDA','MUHAMMAD IQBAL MUZAKKI','MUHAMMAD RADITYA FADHIL ANANDA','MUHAMMAD REYHAN PRASETYO','MUTIA HUSNUL HOTIMAH','NATHAN AFRILIAN','RADHITYA TEGAR ANDARWAN','RAIHAN FA\'IQ FEBRIYANTO','SYAHRUDIN AMIN SULAIMAN','VIKO ARJUNA ADITIYA','YULIA EKA WIJAYANTI','ZULFA PRISCA MAULIDA'];
    const s = mk('Siswa', ['NIS', 'Nama', 'Kelas', 'TempatTglLahir', 'NamaOrtu', 'NISN', 'NoIjazah']);
    s.getRange(2, 1, nama.length, 3).setValues(nama.map((n, i) => [String(18268 + i), n, 'X D3']));
    const wi = w.getRange(2, 1, 54, 1).getValues().findIndex(x => x[0] === 'X D3');
    w.getRange(wi + 2, 2, 1, 2).setValues([['Irwan Sumarjianto, S.Kom.', '198701272022211007']]);
  }
  mk('Siswa', ['NIS', 'Nama', 'Kelas', 'TempatTglLahir', 'NamaOrtu', 'NISN', 'NoIjazah']);
  const m = mk('Mapel', ['Tingkat', 'Mapel', 'NamaSheet', 'Kelompok']);
  if (m.getLastRow() < 2) ['X', 'XI', 'XII'].forEach(t => MAPEL[t].forEach(x => m.appendRow([t, x, t + ' ' + x, kelDefault(x)])));
  _M = null;
  ALL().forEach(n => mk(n, ['NIS', 'Nama', 'Gasal', 'Genap']));
  SS().getSheetByName('Siswa').getRange('D:G').setNumberFormat('@');
  sinkron();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_PASS')) p.setProperty('ADMIN_PASS', 'admin123'); // GANTI di Project Settings > Script Properties
}

function init() {
  const wali = {}; data('WaliKelas').forEach(r => wali[r[0]] = [r[1], r[2]]);
  return { kelas: data('Kelas').map(r => ({ k: r[0], t: r[1], c: r[2], j: r[3] })), jur: JUR, mapel: mapelAll(), kel: kelMap(), kepsek: kepsek(), wali, kkm: kkm() };
}

function getKelas(kelas, sheet) {
  const nm = {}; if (sheet) { chk(sheet); data(sheet).forEach(r => nm[String(r[0])] = r); }
  return data('Siswa').filter(r => r[2] == kelas).map(r => { const x = nm[String(r[0])] || []; return { nis: String(r[0]), nama: r[1], kelas: r[2], g: x[2] ?? '', e: x[3] ?? '' }; })
    .sort((a, b) => a.nama < b.nama ? -1 : 1);
}

function statistik(sheet, jur, kelas, sem) {
  chk(sheet); const K = kkm(), t = sheet.split(' ')[0], col = sem == 'Genap' ? 3 : 2, sis = {}, nm = {}, ada = {};
  data('Siswa').forEach(r => { const k = r[2]; if (k.split(' ')[0] != t) return; if (kelas && k != kelas) return; if (jur && k.split(' ')[1][0] != jur) return; sis[String(r[0])] = k; nm[String(r[0])] = r[1]; });
  const bins = [0, 0, 0, 0, 0], ks = {}, all = [];
  data(sheet).forEach(r => { const k = sis[String(r[0])], v = r[col]; if (!k || v === '' || v === null) return; ada[String(r[0])] = 1; const n = Number(v); all.push(n); bins[n < 60 ? 0 : n < 70 ? 1 : n < 80 ? 2 : n < 90 ? 3 : 4]++; (ks[k] = ks[k] || []).push(n); });
  const avg = a => a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length * 10) / 10 : 0;
  return { siswa: Object.keys(sis).length, n: all.length, avg: avg(all), max: all.length ? Math.max.apply(null, all) : 0, min: all.length ? Math.min.apply(null, all) : 0,
    tuntas: all.length ? Math.round(all.filter(x => x >= K).length * 100 / all.length) : 0, bins, belum: Object.keys(sis).filter(x => !ada[x]).map(x => ({ nis: x, nama: nm[x], kelas: sis[x] })).sort((a, b) => (a.kelas + a.nama) < (b.kelas + b.nama) ? -1 : 1), kelas: Object.keys(ks).sort().map(k => ({ k, avg: avg(ks[k]), n: ks[k].length })) };
}

function cari(q) {
  q = String(q).trim().toLowerCase(); if (q.length < 2) return [];
  const m = data('Siswa').filter(r => String(r[0]).toLowerCase() == q || String(r[1]).toLowerCase().indexOf(q) >= 0).slice(0, 8), c = {};
  return m.map(r => {
    const t = r[2].split(' ')[0];
    const nl = sn(t).map(s => { if (!c[s]) { c[s] = {}; data(s).forEach(x => c[s][String(x[0])] = x); } const x = c[s][String(r[0])] || []; return { mapel: s.substring(t.length + 1), g: x[2] ?? '', e: x[3] ?? '' }; });
    return { nis: String(r[0]), nama: r[1], kelas: r[2], nilai: nl };
  });
}

// ===== ADMIN =====
function saveNilai(tok, sheet, rows) {
  A(tok); chk(sheet); const t = sheet.split(' ')[0], idx = {};
  const rd = () => { data(sheet).forEach((r, i) => idx[String(r[0])] = i + 2); };
  rd(); if (rows.some(r => !idx[r.nis])) { sinkron([t]); rd(); }
  const s = SS().getSheetByName(sheet), cl = x => x === '' || x == null ? '' : Number(x);
  rows.forEach(r => { if (idx[r.nis]) s.getRange(idx[r.nis], 3, 1, 2).setValues([[cl(r.g), cl(r.e)]]); });
  return 'Nilai tersimpan';
}
/** Menghubungkan semua sheet mata pelajaran ke sheet Siswa: kolom Nama & Kelas berupa rumus VLOOKUP dari NIS. Nilai tetap aman. */
function sinkron0(tl) {
  const sis = data('Siswa'), allN = {}; sis.forEach(r => allN[String(r[0])] = 1);
  (tl || ['X', 'XI', 'XII']).forEach(t => {
    const st = sis.filter(r => String(r[2]).split(' ')[0] == t).sort((a, b) => (a[2] + a[1]) < (b[2] + b[1]) ? -1 : 1);
    sn(t).forEach(n => {
      const s = SS().getSheetByName(n), old = {};
      const lama = s.getRange(1, 3).getValue() === 'Kelas'; // migrasi dari format lama (5 kolom)
      data(n).forEach(r => old[String(r[0])] = lama ? [r[3], r[4]] : [r[2], r[3]]);
      if (lama) s.deleteColumn(3);
      if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 4).clearContent();
      s.getRange(1, 1, 1, 4).setValues([['NIS', 'Nama', 'Gasal', 'Genap']]);
      const cur = {}; st.forEach(r => cur[String(r[0])] = 1); // riwayat nilai siswa yang sudah naik kelas tetap disimpan (untuk Transkrip)
      const keys = st.map(r => String(r[0])).concat(Object.keys(old).filter(k => !cur[k] && allN[k] && (old[k][0] !== '' || old[k][1] !== '')));
      if (!keys.length) return;
      const out = keys.map((k, i) => { const o = old[k] || ['', '']; return [k, '=IFERROR(VLOOKUP($A' + (i + 2) + ',Siswa!$A:$C,2,FALSE),"")', o[0], o[1]]; });
      s.getRange(2, 1, out.length, 4).setValues(out);
    });
  });
}
function sinkron(tl) { sinkron0(tl); if (!tl || tl.indexOf('XII') >= 0) sinkronPSAJ(); }
function onOpen() { SpreadsheetApp.getUi().createMenu('Nilai Siswa').addItem('Sinkronkan NIS/Nama ke semua mapel', 'sinkron').addItem('Salin data Susulan (Gasal)', 'salinGasal').addItem('Salin data Susulan (Genap)', 'salinGenap').addToUi(); }
function salinGasal() { buatSusulan('Gasal'); }
function salinGenap() { buatSusulan('Genap'); }

function listSiswa(tok, kelas) { A(tok); return getKelas(kelas, ''); }
function saveSiswa(tok, old, nis, nama, kelas) {
  A(tok); nis = String(nis).trim(); nama = String(nama).trim().toUpperCase(); if (!nis || !nama) throw new Error('NIS dan nama wajib diisi');
  const s = SS().getSheetByName('Siswa'), v = data('Siswa').map(r => String(r[0]));
  if (nis != old && v.indexOf(nis) >= 0) throw new Error('NIS sudah terdaftar');
  if (!old) { s.appendRow([nis, nama, kelas]); sinkron([kelas.split(' ')[0]]); return 'Siswa ditambahkan'; }
  const i = v.indexOf(String(old)); if (i < 0) throw new Error('Data tidak ditemukan');
  const t = s.getRange(i + 2, 3).getValue().split(' ')[0];
  s.getRange(i + 2, 1, 1, 3).setValues([[nis, nama, kelas]]);
  ALL().forEach(n => { const sh = SS().getSheetByName(n), d = data(n).findIndex(r => String(r[0]) == String(old)); if (d >= 0) sh.getRange(d + 2, 1).setValue(nis); });
  sinkron(Array.from(new Set([t, kelas.split(' ')[0]])));
  return 'Siswa diperbarui';
}
function delSiswa(tok, nis) {
  A(tok); const s = SS().getSheetByName('Siswa'), i = data('Siswa').findIndex(r => String(r[0]) == String(nis)); if (i < 0) return 'Tidak ditemukan';
  const t = s.getRange(i + 2, 3).getValue().split(' ')[0]; s.deleteRow(i + 2);
  ALL().forEach(n => { const d = data(n).findIndex(r => String(r[0]) == String(nis)); if (d >= 0) SS().getSheetByName(n).deleteRow(d + 2); });
  sinkronPSAJ();
  return 'Siswa & nilainya dihapus';
}
function importSiswa(tok, kelas, text) {
  A(tok); const s = SS().getSheetByName('Siswa'), ex = data('Siswa').map(r => String(r[0])), add = [];
  String(text).split('\n').forEach(l => { const p = l.split(/\t|;|,/).map(x => x.trim()).filter(Boolean); if (p.length < 2 || ex.indexOf(p[0]) >= 0) return; ex.push(p[0]); add.push([p[0], p.slice(1).join(' ').toUpperCase(), kelas]); });
  if (add.length) { s.getRange(s.getLastRow() + 1, 1, add.length, 3).setValues(add); sinkron([kelas.split(' ')[0]]); }
  return add.length + ' siswa diimpor';
}
function saveWali(tok, rows) { A(tok); SS().getSheetByName('WaliKelas').getRange(2, 1, rows.length, 3).setValues(rows); return 'Data wali kelas tersimpan'; }

// ===== ADMIN: MATA PELAJARAN (tambah / edit / hapus) =====
function cekNama(t, nama, skip) {
  nama = String(nama).trim(); if (!nama) throw new Error('Nama mata pelajaran wajib diisi');
  if (/[\[\]*?:\/\\]/.test(nama)) throw new Error('Nama tidak boleh mengandung [ ] * ? : / \\');
  const sh = t + ' ' + nama; if (sh.length > 100) throw new Error('Nama terlalu panjang');
  if (ALL().indexOf(sh) >= 0 && sh !== skip) throw new Error('Mata pelajaran sudah ada'); return nama;
}
function addMapel(tok, t, nama, kel) {
  A(tok); if (['X', 'XI', 'XII'].indexOf(t) < 0) throw new Error('Kelas tidak valid');
  nama = cekNama(t, nama); const sh = t + ' ' + nama;
  SS().getSheetByName('Mapel').appendRow([t, nama, sh, KELOMPOK.indexOf(kel) >= 0 ? kel : kelDefault(nama)]); _M = null;
  if (!SS().getSheetByName(sh)) { const s = SS().insertSheet(sh); s.getRange('A:A').setNumberFormat('@'); s.appendRow(['NIS', 'Nama', 'Gasal', 'Genap']); s.setFrozenRows(1); s.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff'); }
  sinkron([t]); return { msg: 'Mata pelajaran ditambahkan', mapel: mapelAll(), kel: kelMap() };
}
function editMapel(tok, old, nama, kel) {
  A(tok); chk(old); const t = old.split(' ')[0]; nama = cekNama(t, nama, old); const sh = t + ' ' + nama;
  const i = mapelList().findIndex(r => r[2] === old); if (i < 0) throw new Error('Data tidak ditemukan');
  if (sh !== old) SS().getSheetByName(old).setName(sh);
  SS().getSheetByName('Mapel').getRange(i + 2, 2, 1, 3).setValues([[nama, sh, KELOMPOK.indexOf(kel) >= 0 ? kel : kelDefault(nama)]]); _M = null;
  return { msg: 'Mata pelajaran diperbarui', mapel: mapelAll(), kel: kelMap() };
}
function delMapel(tok, sh) {
  A(tok); chk(sh); const i = mapelList().findIndex(r => r[2] === sh); if (i < 0) throw new Error('Data tidak ditemukan');
  SS().getSheetByName('Mapel').deleteRow(i + 2); const s = SS().getSheetByName(sh); if (s) SS().deleteSheet(s); _M = null;
  return { msg: 'Mata pelajaran & nilainya dihapus', mapel: mapelAll(), kel: kelMap() };
}

// ===== SUSULAN: rekap siswa belum mengerjakan (baris: Kelas > Nama, kolom: tiap mata pelajaran) =====
function susulan(t, jur, rom, sem) {
  const col = sem == 'Genap' ? 3 : 2, sh = sn(t);
  const sis = data('Siswa').filter(r => { const k = String(r[2]).split(' '); return k[0] == t && (!jur || k[1][0] == jur) && (!rom || k[1].slice(1) == rom); })
    .sort((a, b) => (a[2] + a[1]) < (b[2] + b[1]) ? -1 : 1);
  const m = sh.map(n => { const o = {}; data(n).forEach(r => o[String(r[0])] = r[col]); return o; });
  return { sheets: sh, mapel: sh.map(n => n.substring(t.length + 1)), rows: sis.map(r => ({ nis: String(r[0]), nama: r[1], kelas: r[2], v: m.map(o => o[String(r[0])] ?? '') })) };
}
function saveSusulan(tok, sem, ch) {
  A(tok, 'susulan,nilaisusulan'); const col = sem == 'Genap' ? 4 : 3, by = {};
  ch.forEach(c => { if (!c.sheet) throw new Error('Mata pelajaran tidak valid'); chk(c.sheet); (by[c.sheet] = by[c.sheet] || []).push(c); });
  Object.keys(by).forEach(n => { const s = SS().getSheetByName(n), idx = {}; data(n).forEach((r, i) => idx[String(r[0])] = i + 2);
    by[n].forEach(c => { if (idx[c.nis]) s.getRange(idx[c.nis], col).setValue(c.v === '' ? '' : Number(c.v)); }); });
  catatSusulan(sem, ch);
  return ch.length + ' nilai tersimpan';
}
// ===== SHEET "Susulan": format matriks. Baris = siswa x semester, kolom = tiap mata pelajaran (isi = Nilai Susulan) =====
const SUS_FIX = ['Kelas', 'NIS', 'Nama', 'Semester', 'Tanggal Input'];
const fmtT = d => Utilities.formatDate(d, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
const mapelNames = () => { const o = []; mapelList().forEach(r => { if (o.indexOf(r[1]) < 0) o.push(r[1]); }); return o; };
const susSort = (a, b) => (a.kelas + a.nama + a.sem) < (b.kelas + b.nama + b.sem) ? -1 : 1;
function susRead() {
  const s = SS().getSheetByName('Susulan'); if (!s || s.getLastRow() < 2) return [];
  const v = s.getDataRange().getValues(), h = v[0];
  if (h[4] === 'Mata Pelajaran') { // format lama (siswa x mapel) -> dipindah ke format matriks
    const m = {};
    v.slice(1).forEach(r => { const k = r[1] + '|' + r[3], t = String(r[0]).split(' ')[0];
      if (!m[k]) m[k] = { kelas: r[0], nis: String(r[1]), nama: r[2], sem: r[3], tgl: '', v: {} };
      if (r[5] !== '' && r[5] !== null) { m[k].v[String(r[4]).substring(t.length + 1)] = r[5]; m[k].tgl = r[6] instanceof Date ? fmtT(r[6]) : String(r[6]); } });
    return Object.keys(m).map(k => m[k]);
  }
  return v.slice(1).filter(r => r[1] !== '').map(r => { const o = { kelas: r[0], nis: String(r[1]), nama: r[2], sem: r[3], tgl: r[4] instanceof Date ? fmtT(r[4]) : String(r[4]), v: {} };
    for (let j = 5; j < h.length; j++) if (h[j] !== '' && r[j] !== '' && r[j] !== null) o.v[h[j]] = r[j]; return o; });
}
function susWrite(rows) {
  const s = SS().getSheetByName('Susulan') || SS().insertSheet('Susulan'), names = mapelNames(), n = SUS_FIX.length + names.length;
  s.clear(); s.getRange('B:B').setNumberFormat('@'); s.getRange('E:E').setNumberFormat('@');
  s.getRange(1, 1, 1, n).setValues([SUS_FIX.concat(names)]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff').setWrap(true); s.setFrozenRows(1); s.setFrozenColumns(3);
  if (rows.length) s.getRange(2, 1, rows.length, n).setValues(rows.map(r => [r.kelas, r.nis, r.nama, r.sem, r.tgl].concat(names.map(x => r.v[x] ?? ''))));
}
function catatSusulan(sem, ch) {
  const rows = susRead(), idx = {}; rows.forEach(r => idx[r.nis + '|' + r.sem] = r);
  const sis = {}; data('Siswa').forEach(r => sis[String(r[0])] = r); const now = fmtT(new Date());
  ch.forEach(c => { const t = c.sheet.split(' ')[0], nm = c.sheet.substring(t.length + 1), k = String(c.nis) + '|' + sem, has = c.v !== '' && c.v != null; let r = idx[k];
    if (!r) { if (!has) return; const st = sis[String(c.nis)] || []; r = { kelas: st[2] || '', nis: String(c.nis), nama: st[1] || '', sem, tgl: '', v: {} }; rows.push(r); idx[k] = r; }
    if (has) { r.v[nm] = Number(c.v); r.tgl = now; } else delete r.v[nm]; });
  rows.sort(susSort); susWrite(rows);
}
/** Menyusun ulang daftar siswa yang masih punya mapel kosong (semester terpilih). Baris yang sudah berisi nilai susulan dipertahankan. */
function buatSusulan(sem) {
  const col = sem == 'Genap' ? 3 : 2, keep = susRead().filter(r => r.sem !== sem || Object.keys(r.v).length), have = {};
  keep.forEach(r => have[r.nis + '|' + r.sem] = 1);
  ['X', 'XI', 'XII'].forEach(t => {
    const sh = sn(t), sis = data('Siswa').filter(r => String(r[2]).split(' ')[0] == t), m = sh.map(n => { const o = {}; data(n).forEach(r => o[String(r[0])] = r[col]); return o; });
    sis.forEach(r => { const k = String(r[0]); if (have[k + '|' + sem]) return;
      if (sh.some((n, j) => { const v = m[j][k]; return v === '' || v == null; })) keep.push({ kelas: r[2], nis: k, nama: r[1], sem, tgl: '', v: {} }); });
  });
  keep.sort(susSort); susWrite(keep); return keep.filter(r => r.sem === sem).length;
}
function salinSusulan(tok, sem) { A(tok, 'susulan,nilaisusulan'); return 'Sheet Susulan diperbarui: ' + buatSusulan(sem) + ' siswa (' + sem + ')'; }
/** Data menu Nilai Susulan: nama diambil dari sheet Susulan, nilai mapel dari sheet mata pelajaran */
function nilaiSusulan(t, jur, rom, sem) {
  const sh = sn(t), col = sem == 'Genap' ? 3 : 2, names = sh.map(n => n.substring(t.length + 1));
  const rows = susRead().filter(r => { const k = String(r.kelas).split(' '); return r.sem == sem && k[0] == t && (!jur || k[1][0] == jur) && (!rom || k[1].slice(1) == rom); }).sort(susSort);
  const m = sh.map(n => { const o = {}; data(n).forEach(r => o[String(r[0])] = r[col]); return o; });
  return { sheets: sh, mapel: names, rows: rows.map(r => ({ nis: r.nis, nama: r.nama, kelas: r.kelas, tgl: r.tgl, v: m.map(o => o[r.nis] ?? ''), s: names.map(x => r.v[x] ?? '') })) };
}
// ===== PERINGKAT: lingkup kelas / jurusan / angkatan; mapel tertentu atau seluruh mapel (rata-rata) =====
function peringkat(t, ling, jur, kelas, mapel, sem) {
  chk(mapel); const col = sem == 'Genap' ? 3 : 2;
  const sis = data('Siswa').filter(r => { const k = String(r[2]); if (k.split(' ')[0] != t) return false; return ling == 'kelas' ? k == kelas : ling == 'jurusan' ? k.split(' ')[1][0] == jur : true; });
  const sh = mapel ? [mapel] : sn(t), sum = {}, cnt = {};
  sh.forEach(n => data(n).forEach(r => { const v = r[col]; if (v === '' || v === null) return; const k = String(r[0]); sum[k] = (sum[k] || 0) + Number(v); cnt[k] = (cnt[k] || 0) + 1; }));
  const rows = sis.filter(r => cnt[String(r[0])]).map(r => { const k = String(r[0]); return { nis: k, nama: r[1], kelas: r[2], n: cnt[k], jml: sum[k], avg: Math.round(sum[k] / cnt[k] * 100) / 100 }; });
  rows.sort((a, b) => b.avg - a.avg || (a.nama < b.nama ? -1 : 1));
  let rk = 0, pv = null; rows.forEach((r, i) => { if (r.avg !== pv) { rk = i + 1; pv = r.avg; } r.rank = rk; });
  const g = {}; rows.forEach(r => (g[r.kelas] = g[r.kelas] || []).push(r));
  Object.keys(g).forEach(k => { let x = 0, p = null; g[k].forEach((r, i) => { if (r.avg !== p) { x = i + 1; p = r.avg; } r.rk = x; }); });
  return { rows, tot: sh.length };
}

// ===== PENGATURAN ADMIN =====
function setKKM(tok, n) {
  A(tok, '!'); n = Number(n); if (!isFinite(n) || n < 0 || n > 100) throw new Error('KKM harus 0 - 100');
  PropertiesService.getScriptProperties().setProperty('KKM', String(Math.round(n))); return { msg: 'KKM disimpan: ' + Math.round(n), kkm: Math.round(n) };
}
function gantiPassword(tok, lama, baru) {
  const u = me(tok), s = akunSheet(), v = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 6).getValues() : [], i = v.findIndex(r => String(r[0]).trim() === u.u);
  if (i < 0) throw new Error('Akun tidak ditemukan'); if (!cekPw(v[i][1], lama)) throw new Error('Kata sandi lama salah');
  if (String(baru).length < 6) throw new Error('Kata sandi baru minimal 6 karakter');
  s.getRange(i + 2, 2).setValue(hashPw(String(baru))); return 'Kata sandi berhasil diganti';
}

// ===== UPGRADE: Kelompok Mapel, mapel pilihan baru kelas X, biodata siswa, sheet PSAJ =====
function upgrade() {
  const ss = SS(), m = ss.getSheetByName('Mapel');
  m.getRange(1, 4).setValue('Kelompok').setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff'); _M = null;
  const L = mapelList(); if (L.length) m.getRange(2, 4, L.length, 1).setValues(L.map(x => [kelDefault(x[1])]));
  ['Koding dan Kecerdasan Artifisial', 'Mata Pelajaran Pilihan'].forEach(nm => {
    _M = null; const sh = 'X ' + nm; if (ALL().indexOf(sh) >= 0) return;
    m.appendRow(['X', nm, sh, 'Pilihan']);
    if (!ss.getSheetByName(sh)) { const s = ss.insertSheet(sh); s.getRange('A:A').setNumberFormat('@'); s.appendRow(['NIS', 'Nama', 'Gasal', 'Genap']); s.setFrozenRows(1); s.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff'); }
  });
  _M = null; const sw = ss.getSheetByName('Siswa');
  if (sw.getRange(1, 4).getValue() === '') sw.getRange(1, 4, 1, 4).setValues([['TempatTglLahir', 'NamaOrtu', 'NISN', 'NoIjazah']]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff');
  sw.getRange('D:G').setNumberFormat('@'); sinkron();
}
// ===== SHEET PSAJ per jurusan: NIS, Nama, lalu kolom mata pelajaran semester 5 (= daftar mapel kelas XII) =====
function sinkronPSAJ() {
  const names = sn('XII').map(n => n.substring(4)), sis = data('Siswa').filter(r => String(r[2]).split(' ')[0] == 'XII');
  Object.keys(JUR).forEach(c => {
    const nm = 'PSAJ ' + JUR[c][0], s = SS().getSheetByName(nm) || SS().insertSheet(nm), old = {};
    if (s.getLastRow() > 1) { const v = s.getDataRange().getValues(), h = v[0]; v.slice(1).forEach(r => { const o = {}; for (let j = 2; j < h.length; j++) if (r[j] !== '') o[h[j]] = r[j]; old[String(r[0])] = o; }); }
    s.clear(); s.getRange('A:A').setNumberFormat('@');
    s.getRange(1, 1, 1, 2 + names.length).setValues([['NIS', 'Nama'].concat(names)]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#fff').setWrap(true); s.setFrozenRows(1);
    const st = sis.filter(r => String(r[2]).split(' ')[1][0] == c).sort((a, b) => (a[2] + a[1]) < (b[2] + b[1]) ? -1 : 1);
    if (st.length) s.getRange(2, 1, st.length, 2 + names.length).setValues(st.map((r, i) => [String(r[0]), '=IFERROR(VLOOKUP($A' + (i + 2) + ',Siswa!$A:$C,2,FALSE),"")'].concat(names.map(x => (old[String(r[0])] || {})[x] ?? ''))));
  });
}
function getPSAJ(tok, code) {
  A(tok); if (!JUR[code]) throw new Error('Jurusan tidak valid'); const nm = 'PSAJ ' + JUR[code][0];
  if (!SS().getSheetByName(nm)) sinkronPSAJ();
  const v = SS().getSheetByName(nm).getDataRange().getValues(), names = v[0].slice(2), K = {}; data('Siswa').forEach(r => K[String(r[0])] = r[2]);
  return { mapel: names, rows: v.slice(1).map(r => ({ nis: String(r[0]), nama: r[1], kelas: K[String(r[0])] || '', v: names.map((_, j) => r[2 + j] ?? '') })) };
}
function savePSAJ(tok, code, ch) {
  A(tok); if (!JUR[code]) throw new Error('Jurusan tidak valid'); const s = SS().getSheetByName('PSAJ ' + JUR[code][0]), v = s.getDataRange().getValues(), h = v[0], idx = {};
  v.forEach((r, i) => idx[String(r[0])] = i + 1);
  ch.forEach(x => { const j = h.indexOf(x.mapel); if (idx[x.nis] && j >= 2) s.getRange(idx[x.nis], j + 1).setValue(x.v === '' ? '' : Number(x.v)); });
  return ch.length + ' nilai PSAJ tersimpan';
}
function setKepsek(tok, nama, nip) {
  A(tok); const p = PropertiesService.getScriptProperties(); p.setProperty('KEPSEK_NAMA', String(nama).trim()); p.setProperty('KEPSEK_NIP', String(nip).trim());
  return { msg: 'Data Kepala Sekolah disimpan', kepsek: kepsek() };
}
// ===== TRANSKRIP =====
function cariSiswa(q) {
  q = String(q).trim().toLowerCase(); if (q.length < 2) return [];
  return data('Siswa').filter(r => String(r[0]).toLowerCase() == q || String(r[1]).toLowerCase().indexOf(q) >= 0).slice(0, 15).map(r => ({ nis: String(r[0]), nama: r[1], kelas: r[2] }));
}
function saveBio(tok, nis, ttl, ortu, nisn, ijazah) {
  A(tok, 'transkrip'); const i = data('Siswa').findIndex(r => String(r[0]) == String(nis)); if (i < 0) throw new Error('Siswa tidak ditemukan');
  SS().getSheetByName('Siswa').getRange(i + 2, 4, 1, 4).setValues([[ttl, ortu, nisn, ijazah]]); return 'Biodata tersimpan';
}
/** Transkrip: semester 1-2 = kelas X, 3-4 = XI, 5-6 = XII (Gasal/Genap). Rata-rata = rerata semester yang terisi. PSAJ = nilai sheet PSAJ bila mapel ada di semester 5, selain itu = rata-rata. */
function transkrip(nis) {
  nis = String(nis); const sw = data('Siswa').find(r => String(r[0]) == nis); if (!sw) throw new Error('Siswa tidak ditemukan');
  const code = String(sw[2]).split(' ')[1][0], T = ['X', 'XI', 'XII'], u = {}, order = [];
  mapelList().forEach(m => { const ti = T.indexOf(m[0]); if (ti < 0) return;
    if (!u[m[1]]) { u[m[1]] = { nama: m[1], kel: m[3] || kelDefault(m[1]), ex: [false, false, false], v: ['', '', '', '', '', ''] }; order.push(m[1]); }
    const o = u[m[1]]; o.ex[ti] = true; const r = data(m[2]).find(x => String(x[0]) == nis); if (r) { o.v[ti * 2] = r[2]; o.v[ti * 2 + 1] = r[3]; } });
  let ps = {}; const psS = SS().getSheetByName('PSAJ ' + JUR[code][0]);
  if (psS && psS.getLastRow() > 1) { const v = psS.getDataRange().getValues(), row = v.slice(1).find(x => String(x[0]) == nis); if (row) v[0].forEach((h, j) => { if (j >= 2 && row[j] !== '') ps[h] = Number(row[j]); }); }
  const rd = x => Math.round(x * 100) / 100;
  const groups = KELOMPOK.map(k => ({ kel: k, items: order.filter(n => u[n].kel === k).map(n => { const o = u[n];
    const s = o.v.map((v, i) => !o.ex[i >> 1] ? '-' : (v === '' || v == null ? '' : Number(v))), nums = s.filter(x => typeof x === 'number');
    const avg = nums.length ? rd(nums.reduce((a, b) => a + b, 0) / nums.length) : '';
    return { nama: n, s, avg, psaj: o.ex[2] ? (ps[n] ?? '') : avg }; }) }));
  return { s: { nis, nama: sw[1], kelas: sw[2], jur: JUR[code][1], ttl: sw[3] ?? '', ortu: sw[4] ?? '', nisn: sw[5] ?? '', ijazah: sw[6] ?? '' }, groups, kepsek: kepsek() };
}

// ===== API JSON untuk frontend di Netlify (fetch POST) =====
const API = { init, login, getKelas, statistik, cari, saveNilai, listSiswa, saveSiswa, delSiswa, importSiswa, saveWali, addMapel, editMapel, delMapel, susulan, saveSusulan, peringkat, cariSiswa, transkrip, saveBio, getPSAJ, savePSAJ, setKepsek, setKKM, gantiPassword, salinSusulan, nilaiSusulan, tamu, me, listAkun, saveAkun };
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (!API[q.fn]) throw new Error('Fungsi tidak dikenal');
    out = { ok: true, data: API[q.fn].apply(null, q.args || []) };
  } catch (err) { out = { ok: false, error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
