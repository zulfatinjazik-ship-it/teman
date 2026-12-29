/**
 * TEMAN BELAJAR
 * Platform belajar untuk murid madrasah inklusif (MI/SD).
 *
 * code.gs     sistem data (berkas ini), dipasang di Apps Script yang menempel
 *             pada Google Spreadsheet.
 * index.html  halaman murid dan dashboard guru, dipasang di GitHub Pages.
 *             Tautan /exec ditempel di baris 6 berkas itu.
 *
 * Cadangan: bila index.html juga dibuat di Apps Script, tautan /exec langsung
 * membuka halaman yang sama.
 */

// ---------- Susunan lembar ----------

const KOLOM = {
  Pengaturan: ['Nama', 'Nilai'],
  Murid: ['ID', 'Kode', 'Panggilan', 'Tingkat', 'Bacakan otomatis', 'Mode fokus', 'Menit fokus', 'Aplikasi aktif'],
  Soal: ['ID', 'Paket', 'Tingkat', 'Gambar', 'Pertanyaan', 'Pilihan', 'Jawaban', 'Contoh', 'Petunjuk 1', 'Petunjuk 2', 'Status'],
  Kartu: ['ID', 'Paket', 'Gambar', 'Depan', 'Jawaban', 'Status'],
  Bacaan: ['ID', 'Judul', 'Teks asli', 'Teks sederhana', 'Kata sulit', 'Soal', 'Status'],
  Papan: ['ID', 'Kategori', 'Gambar', 'Kata', 'Ucapan', 'Status'],
  Cerita: ['ID', 'Judul', 'Urutan', 'Gambar', 'Kalimat', 'Status'],
  Jadwal: ['ID', 'Nama', 'Urutan', 'Gambar', 'Langkah', 'Menit', 'Status'],
  Kemajuan: ['Kode', 'Kartu', 'Kotak', 'Ulang'],
  Hasil: ['ID', 'Waktu', 'Kode', 'Aplikasi', 'Paket', 'Tingkat', 'Benar', 'Jumlah', 'Bantuan', 'Detik', 'Saran', 'Rincian', 'Catatan guru']
};
const MATERI = ['Soal', 'Kartu', 'Bacaan', 'Papan', 'Cerita', 'Jadwal'];
const APLIKASI = ['elkpd', 'kartu', 'bacaan', 'papan', 'tirukan', 'cerita', 'jadwal', 'misi'];
const TANPA_KODE = 'Tanpa kode';

// Jarak ulang kartu dalam hari untuk kotak 1 sampai 5.
const JARAK_ULANG = [0, 1, 3, 7, 14];

const PENGATURAN_AWAL = {
  'Nama kelas': 'Kelas contoh',
  'Aplikasi aktif': APLIKASI.join(','),
  'Boleh tanpa kode': 'Ya',
  'Soal per misi': '3',
  'Tautan murid': '',
  'Izin API': 'Tidak'
};

/** Akun awal dashboard guru. Ganti lewat dashboard atau lembar Pengaturan, bukan di sini. */
const AKUN_AWAL = { admin_username: 'admin', admin_password: 'admin123' };

// Nomor versi materi contoh. Pemasangan lama diperbarui sekali oleh perbaruiContoh_.
const VERSI_MATERI = '2';

// ---------- Pemasangan ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Teman Belajar')
    .addItem('Buka dashboard guru', 'bukaDashboard')
    .addSeparator()
    .addItem('Siapkan lembar', 'siapkan')
    .addToUi();
}

/** Membuat lembar yang belum ada. Lembar yang sudah ada tidak diubah. */
function siapkan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const contoh = materiContoh_();
  let baru = 0;
  Object.keys(KOLOM).forEach(function (nama) {
    if (ss.getSheetByName(nama)) return;
    const sheet = ss.insertSheet(nama);
    const lebar = KOLOM[nama].length;
    sheet.getRange(1, 1, 1, lebar).setValues([KOLOM[nama]]).setFontWeight('bold').setBackground('#ffd23f');
    sheet.setFrozenRows(1);
    tambah_(nama, contoh[nama] || []);
    baru++;
  });
  lengkapiAkun_();
  if (baru) { try { ss.toast(baru + ' lembar dibuat.', 'Teman Belajar'); } catch (e) { /* tidak ada jendela Spreadsheet */ } }
}

/** Pada pemasangan baru, lembar dibuat saat halaman pertama kali dibuka. */
function pastikanLembar_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lengkap = function () { return Object.keys(KOLOM).every(function (n) { return ss.getSheetByName(n); }); };
  if (!lengkap()) terkunci_(function () { if (!lengkap()) siapkan(); });
  perbaruiContoh_();
}

function versiMateri_() {
  return (baca_('Pengaturan').filter(function (o) { return o.Nama === 'Versi materi'; })[0] || { Nilai: '1' }).Nilai;
}

/**
 * Mengganti materi contoh versi lama dengan yang baru, satu kali saja.
 * Hanya baris yang isinya masih persis seperti contoh awal yang diganti.
 * Baris yang sudah diubah guru, materi buatan guru, murid, dan hasil tidak disentuh.
 */
function perbaruiContoh_() {
  if (versiMateri_() === VERSI_MATERI) return;
  try {
    terkunci_(function () {
      if (versiMateri_() === VERSI_MATERI) return;
      const tulis = function (nama, kena) {
        const judul = judul_(nama), s = lembar_(nama);
        kena.forEach(function (o) {
          s.getRange(o._baris, 1, 1, judul.length).setNumberFormat('@').setValues([judul.map(function (j) { return amanSel_(o[j]); })]);
        });
      };
      Object.keys(PEMBARUAN).forEach(function (nama) {
        const kolom = KOLOM[nama].filter(function (k) { return k !== 'ID' && k !== 'Status'; });
        const ganti = {};
        PEMBARUAN[nama].forEach(function (p) { ganti[JSON.stringify(p[0])] = p[1]; });
        const kena = [];
        baca_(nama).forEach(function (o) {
          const baru = ganti[JSON.stringify(kolom.map(function (k) { return o[k]; }))];
          if (!baru) return;
          kolom.forEach(function (k, i) { o[k] = baru[i]; });
          kena.push(o);
        });
        tulis(nama, kena);
      });
      // Kategori Perasaan berganti nama. Kata tambahan guru di kategori itu ikut, supaya tidak terpisah.
      const papan = baca_('Papan');
      const perasaan = papan.filter(function (o) { return o.Kategori === 'Perasaan'; });
      perasaan.forEach(function (o) { o.Kategori = 'Perasaan dan keadaan'; });
      tulis('Papan', perasaan);
      if (papan.some(function (o) { return o.Kategori === 'Kebutuhan'; }) && !papan.some(function (o) { return o.Kata.toLowerCase() === 'tisu'; })) {
        tambah_('Papan', [{ ID: idBaru_(), Kategori: 'Kebutuhan', Gambar: '🧻', Kata: 'Tisu', Ucapan: 'Minta tisu', Status: 'Terbit' }]);
      }
      const lama = baca_('Pengaturan').filter(function (o) { return o.Nama === 'Versi materi'; })[0];
      const nilai = { Nama: 'Versi materi', Nilai: VERSI_MATERI };
      if (lama) tulis_('Pengaturan', lama._baris, nilai); else tambah_('Pengaturan', [nilai]);
      CacheService.getScriptCache().remove('materi');
    });
  } catch (e) { /* sistem sedang sibuk: materi lama tetap dipakai, dan pembaruan dicoba lagi nanti */ }
}

/** Tautan /exec. Halaman sebenarnya ada di GitHub Pages, kecuali index.html juga dibuat di sini. */
function doGet() {
  for (const n of ['index', 'Index']) {
    try { return halaman_(HtmlService.createHtmlOutputFromFile(n)); } catch (e) { /* berkas itu tidak ada */ }
  }
  return halaman_(HtmlService.createHtmlOutput(kabar_('Penyimpan data Teman Belajar aktif.')));
}

function halaman_(html) {
  return html.setTitle('Teman Belajar').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function kabar_(awal) {
  pastikanLembar_();
  const t = pengaturan_()['Tautan murid'];
  const alamat = /^https:\/\/[^\s"'<>]+$/.test(t) && !/\/exec$/.test(t) ? t : '';
  const isi = alamat
    ? 'Buka <a href="' + alamat + '" target="_blank">halaman murid</a> atau <a href="' + alamat + '#guru" target="_blank">dashboard guru</a>.'
    : 'Tempel tautan /exec di baris 6 berkas index.html di GitHub, buka alamat GitHub Pages-nya, lalu tekan tombol Untuk guru.';
  return '<p style="font:18px/1.6 sans-serif;max-width:34em;margin:24px auto;padding:0 20px">' + awal + ' ' + isi + '</p>';
}

/** Menu Spreadsheet: menunjukkan jalan ke dashboard guru. */
function bukaDashboard() {
  const ui = SpreadsheetApp.getUi();
  siapkan();
  ui.showModalDialog(HtmlService.createHtmlOutput(kabar_('Dashboard guru menyatu dengan halaman murid.') +
    '<p style="font:16px/1.6 sans-serif;margin:0 20px">Username dan password ada di lembar Pengaturan, pada baris admin_username dan admin_password.</p>')
    .setWidth(520).setHeight(260), 'Teman Belajar');
}

/**
 * Permintaan dari halaman di GitHub Pages. Hanya fungsi dalam daftar ini yang
 * dapat dipanggil. Fungsi guru memeriksa token masuk lebih dulu.
 */
function doPost(e) {
  let jawab;
  try {
    const layanan = {
      ambilData: ambilData, masuk: masuk, simpanHasil: simpanHasil, simpanKemajuan: simpanKemajuan,
      masukGuru: masukGuru, perintahGuru: perintahGuru, gantiAkun: gantiAkun, keluarGuru: keluarGuru
    };
    let m;
    try { m = JSON.parse(e.postData.contents); } catch (x) { throw new Error('Permintaan tidak terbaca.'); }
    if (!m || !Object.prototype.hasOwnProperty.call(layanan, m.nama)) throw new Error('Permintaan tidak dikenal.');
    const hasil = layanan[m.nama].apply(null, Array.isArray(m.isi) ? m.isi : []);
    jawab = { ok: true, hasil: hasil === undefined ? null : hasil };
  } catch (x) {
    jawab = { ok: false, pesan: x.message };
  }
  return ContentService.createTextOutput(JSON.stringify(jawab)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Akun guru ----------

const UMUR_TOKEN = 21600; // 6 jam
const BATAS_SALAH = 10;

function barisAkun_() {
  const a = {};
  baca_('Pengaturan').forEach(function (o) { if (o.Nama in AKUN_AWAL) a[o.Nama] = o.Nilai; });
  return a;
}

/** Pemasangan lama belum punya akun: barisnya ditambahkan, data lain tidak disentuh. */
function lengkapiAkun_() {
  const ada = barisAkun_();
  tambah_('Pengaturan', Object.keys(AKUN_AWAL).filter(function (k) { return !(k in ada); })
    .map(function (k) { return { Nama: k, Nilai: AKUN_AWAL[k] }; }));
}

function akun_() {
  let a = barisAkun_();
  if (Object.keys(a).length < 2) {
    terkunci_(lengkapiAkun_);
    a = barisAkun_();
  }
  return a;
}

const cap_ = function (a) { return a.admin_username + '\n' + a.admin_password; };
const sandiAwal_ = function (a) { return a.admin_password === AKUN_AWAL.admin_password; };

function tokenBaru_(a) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('token ' + token, cap_(a), UMUR_TOKEN);
  return token;
}

/** Token gugur setelah 6 jam, atau begitu username atau password diganti. */
function periksaToken_(token) {
  const isi = /^[\w-]{20,60}$/.test(String(token || '')) && CacheService.getScriptCache().get('token ' + token);
  const a = isi ? akun_() : null;
  if (!a || !a.admin_password || isi !== cap_(a)) throw new Error('Silakan masuk lagi ke dashboard guru.');
  return a;
}

/** Sepuluh kali salah menutup pintu masuk selama 10 menit. Guru yang sudah masuk tidak terganggu. */
function masukGuru(username, sandi, alamat) {
  pastikanLembar_();
  const a = akun_();
  if (!a.admin_username || !a.admin_password) throw new Error('Isi dulu admin_username dan admin_password di lembar Pengaturan.');
  const salah = terkunci_(function () {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get('masukSalah') || 0);
    if (n >= BATAS_SALAH) return 'Terlalu banyak percobaan salah. Coba lagi 10 menit lagi.';
    if (String(username || '').trim().toLowerCase() === a.admin_username.toLowerCase() && String(sandi || '') === a.admin_password) {
      cache.remove('masukSalah');
      return '';
    }
    cache.put('masukSalah', String(n + 1), 600);
    return 'Username atau password tidak cocok.';
  });
  if (salah) throw new Error(salah);
  catatAlamat_(alamat);
  return { token: tokenBaru_(a) };
}

/** Alamat GitHub Pages dicatat agar menu Spreadsheet dapat menunjukkannya. */
function catatAlamat_(alamat) {
  const t = String(alamat || '');
  if (!/^https:\/\/[\w.-]+(\/[\w.~%\/-]*)?$/.test(t) || t.length > 300 || t === pengaturan_()['Tautan murid']) return;
  simpanNilai_({ 'Tautan murid': t });
}

function keluarGuru(token) {
  if (/^[\w-]{20,60}$/.test(String(token || ''))) CacheService.getScriptCache().remove('token ' + token);
  return true;
}

function gantiAkun(token, isi) {
  const a = periksaToken_(token);
  isi = isi || {};
  const username = String(isi.username || '').trim();
  const sandi = String(isi.baru || '');
  if (String(isi.lama || '') !== a.admin_password) throw new Error('Password sekarang tidak cocok.');
  if (!username || username.length > 40) throw new Error('Username berisi 1 sampai 40 karakter.');
  if (sandi.length < 8 || sandi.length > 60) throw new Error('Password baru berisi 8 sampai 60 karakter.');
  if (sandi !== sandi.trim() || /^'/.test(sandi)) throw new Error('Password baru tidak boleh diawali spasi atau tanda petik, atau diakhiri spasi.');
  if (sandi === AKUN_AWAL.admin_password) throw new Error('Pilih password lain, bukan password awal.');
  simpanNilai_({ admin_username: username, admin_password: sandi });
  return { token: tokenBaru_(akun_()) };
}

// ---------- Baca dan tulis lembar ----------

function lembar_(nama) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nama);
  if (!sheet) throw new Error('Lembar "' + nama + '" belum ada. Pilih menu Teman Belajar, lalu Siapkan lembar.');
  return sheet;
}

/** Isi lembar sebagai daftar objek, dengan nomor baris pada _baris. */
function baca_(nama) {
  const semua = lembar_(nama).getDataRange().getDisplayValues();
  const judul = semua[0].map(function (j) { return j.trim(); });
  KOLOM[nama].forEach(function (k) {
    if (judul.indexOf(k) < 0) throw new Error('Kolom "' + k + '" hilang dari lembar ' + nama + '.');
  });
  const hasil = [];
  semua.slice(1).forEach(function (r, i) {
    if (!r.some(function (x) { return x.trim() !== ''; })) return;
    const o = { _baris: i + 2 };
    KOLOM[nama].forEach(function (k) { o[k] = r[judul.indexOf(k)].trim().replace(/^'(?=[=+\-@'])/, ''); });
    hasil.push(o);
  });
  return hasil;
}

/** Baris yang diketik langsung di Spreadsheet belum punya ID, jadi dilengkapi di sini. */
function bacaBerId_(nama) {
  const daftar = baca_(nama);
  const terpakai = {};
  daftar.forEach(function (o) {
    if (!o.ID || terpakai[o.ID]) {
      o.ID = idBaru_();
      tulis_(nama, o._baris, o);
    }
    terpakai[o.ID] = true;
  });
  return daftar;
}

function idBaru_() { return 'x' + Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function judul_(nama) {
  const s = lembar_(nama);
  return s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0].map(function (j) { return j.trim(); });
}

function tulis_(nama, baris, o) {
  const s = lembar_(nama);
  const nilai = judul_(nama).map(function (j) { return amanSel_(o[j]); });
  s.getRange(baris, 1, 1, nilai.length).setNumberFormat('@').setValues([nilai]);
}

function tambah_(nama, daftar) {
  if (!daftar.length) return;
  const s = lembar_(nama);
  const judul = judul_(nama);
  const awal = s.getLastRow() + 1;
  const kurang = awal + daftar.length - 1 - s.getMaxRows();
  if (kurang > 0) s.insertRowsAfter(s.getMaxRows(), kurang);
  s.getRange(awal, 1, daftar.length, judul.length).setNumberFormat('@')
    .setValues(daftar.map(function (o) { return judul.map(function (j) { return amanSel_(o[j]); }); }));
}

/** Teks tidak boleh dibaca Spreadsheet sebagai rumus. */
function amanSel_(x) {
  const t = String(x === undefined || x === null ? '' : x).slice(0, 20000);
  return /^[=+\-@']/.test(t) ? "'" + t : t;
}

function hapusBaris_(nama, cocok) {
  const s = lembar_(nama);
  const kena = baca_(nama).filter(cocok);
  kena.reverse().forEach(function (o) { s.deleteRow(o._baris); });
  return kena.length;
}

function terkunci_(kerja) {
  const kunci = LockService.getScriptLock();
  if (!kunci.tryLock(20000)) throw new Error('Sistem sedang sibuk. Coba lagi sebentar.');
  try {
    const hasil = kerja();
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    kunci.releaseLock();
  }
}

function pengaturan_() {
  const p = {};
  Object.keys(PENGATURAN_AWAL).forEach(function (k) { p[k] = PENGATURAN_AWAL[k]; });
  baca_('Pengaturan').forEach(function (o) { if (o.Nama in p) p[o.Nama] = o.Nilai; });
  return p;
}

function waktu_(pola, tambahHari) {
  const t = new Date(Date.now() + (tambahHari || 0) * 86400000);
  return Utilities.formatDate(t, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), pola);
}

const ya_ = function (s) { return String(s).trim().toLowerCase() === 'ya'; };
const angka_ = function (n, min, maks) { return Math.max(min, Math.min(maks, Math.round(Number(n) || 0))); };
const daftarAplikasi_ = function (s) {
  return String(s || '').split(',').map(function (x) { return x.trim(); })
    .filter(function (x) { return APLIKASI.indexOf(x) >= 0; });
};
function bersih_(o) { const h = {}; Object.keys(o).forEach(function (k) { if (k !== '_baris') h[k] = o[k]; }); return h; }

function simpanNilai_(isi) {
  terkunci_(function () {
    const ada = {};
    baca_('Pengaturan').forEach(function (o) { ada[o.Nama] = o._baris; });
    Object.keys(isi).forEach(function (k) {
      const o = { Nama: k, Nilai: isi[k] };
      if (ada[k]) tulis_('Pengaturan', ada[k], o); else tambah_('Pengaturan', [o]);
    });
  });
}

// ---------- Permintaan dari halaman murid ----------

/** Materi yang sudah terbit. Daftar murid dan hasil tidak ikut dikirim. */
function ambilData() {
  const cache = CacheService.getScriptCache();
  const simpanan = cache.get('materi');
  if (simpanan) return JSON.parse(simpanan);
  pastikanLembar_();
  const p = pengaturan_();
  const data = {
    kelas: p['Nama kelas'],
    aplikasi: daftarAplikasi_(p['Aplikasi aktif']),
    tanpaKode: ya_(p['Boleh tanpa kode']),
    soalPerMisi: angka_(p['Soal per misi'], 3, 5),
    materi: {}
  };
  MATERI.forEach(function (n) {
    data.materi[n] = baca_(n).filter(function (o) { return o.Status.toLowerCase() === 'terbit'; }).map(function (o) {
      const b = bersih_(o);
      delete b.Status;
      delete b['Teks asli'];
      return b;
    });
  });
  const teks = JSON.stringify(data);
  if (teks.length < 90000) { try { cache.put('materi', teks, 60); } catch (e) { /* terlalu besar: tanpa cache */ } }
  return data;
}

function cariMurid_(kode) {
  const cari = String(kode || '').trim().toUpperCase();
  if (!cari) return null;
  return baca_('Murid').filter(function (m) { return m.Kode.toUpperCase() === cari; })[0] || null;
}

/** Bantuan untuk satu murid, atau null bila kodenya tidak ada. */
function masuk(kode) {
  const m = cariMurid_(kode);
  if (!m) return null;
  return {
    kode: m.Kode,
    panggilan: m.Panggilan,
    tingkat: angka_(m.Tingkat, 1, 3),
    suara: ya_(m['Bacakan otomatis']),
    fokus: ya_(m['Mode fokus']),
    menit: angka_(m['Menit fokus'] || 5, 1, 60),
    aplikasi: daftarAplikasi_(m['Aplikasi aktif']),
    kemajuan: kemajuan_(m.Kode),
    hariIni: waktu_('yyyy-MM-dd')
  };
}

function kemajuan_(kode) {
  const k = {};
  baca_('Kemajuan').forEach(function (o) {
    if (o.Kode === kode) k[o.Kartu] = { kotak: angka_(o.Kotak, 1, 5), ulang: o.Ulang };
  });
  return k;
}

function simpanHasil(h) {
  h = h || {};
  if (APLIKASI.indexOf(h.aplikasi) < 0) throw new Error('Aplikasi tidak dikenal.');
  const m = cariMurid_(h.kode);
  if (h.kode && !m) throw new Error('Kode murid tidak ditemukan.');
  if (!m && !ya_(pengaturan_()['Boleh tanpa kode'])) throw new Error('Masukkan kode murid dulu.');
  const pendek = function (s, n) { return String(s || '').replace(/\s+/g, ' ').slice(0, n); };
  const angka = function (n, maks) { return n === undefined || n === null || n === '' ? '' : angka_(n, 0, maks); };
  return terkunci_(function () {
    tambah_('Hasil', [{
      ID: idBaru_(), Waktu: waktu_('yyyy-MM-dd HH:mm'), Kode: m ? m.Kode : TANPA_KODE, Aplikasi: h.aplikasi,
      Paket: pendek(h.paket, 100), Tingkat: angka(h.tingkat, 3), Benar: angka(h.benar, 999), Jumlah: angka(h.jumlah, 999),
      Bantuan: angka(h.bantuan, 999), Detik: angka(h.detik, 86400), Saran: angka(h.saran, 3), Rincian: pendek(h.rincian, 500)
    }]);
    return true;
  });
}

/** Kartu benar naik satu kotak. Kartu salah kembali ke kotak pertama. */
function simpanKemajuan(kode, jawaban) {
  const m = cariMurid_(kode);
  if (!m) throw new Error('Kode murid tidak ditemukan.');
  const ada = {};
  baca_('Kartu').forEach(function (k) { ada[k.ID] = true; });
  return terkunci_(function () {
    const lama = {};
    baca_('Kemajuan').forEach(function (o) { if (o.Kode === m.Kode) lama[o.Kartu] = o; });
    const baru = [];
    (jawaban || []).slice(0, 50).forEach(function (j) {
      if (!ada[j.id]) return;
      const o = lama[j.id];
      const kotak = j.benar ? Math.min(5, (o ? angka_(o.Kotak, 1, 5) : 1) + 1) : 1;
      const isi = { Kode: m.Kode, Kartu: j.id, Kotak: kotak, Ulang: waktu_('yyyy-MM-dd', JARAK_ULANG[kotak - 1]) };
      if (o) tulis_('Kemajuan', o._baris, isi); else baru.push(isi);
    });
    tambah_('Kemajuan', baru);
    return kemajuan_(m.Kode);
  });
}

// ---------- Permintaan dari dashboard guru ----------

/** Satu pintu untuk semua perintah guru. Tanpa token yang sah, perintah ditolak. */
function perintahGuru(token, aksi, isi) {
  const a = periksaToken_(token);
  if (!Object.prototype.hasOwnProperty.call(AKSI_, aksi)) throw new Error('Perintah tidak dikenal.');
  isi = isi || {};
  // Password awal mudah ditebak, jadi kunci API baru boleh dipakai setelah password diganti.
  if (sandiAwal_(a) && (aksi === 'ujiAI' || aksi === 'buatDraf' || (aksi === 'simpanAI' && isi.cara === 'api'))) {
    throw new Error('Ganti dulu password awal di menu Beranda, baru pakai kunci API.');
  }
  const hasil = AKSI_[aksi](isi);
  if (hasil && hasil.lembar) hasil.akun = { username: a.admin_username, sandiAwal: sandiAwal_(a) };
  CacheService.getScriptCache().remove('materi');
  return hasil;
}

const AKSI_ = {
  muat: function () {
    const d = { pengaturan: pengaturan_(), ai: aiSaya_(), lembar: {} };
    d.pengaturan['Aplikasi aktif'] = daftarAplikasi_(d.pengaturan['Aplikasi aktif']);
    ['Murid'].concat(MATERI).forEach(function (n) { d.lembar[n] = bacaBerId_(n).map(bersih_); });
    d.lembar.Hasil = bacaBerId_('Hasil').slice(-1000).map(bersih_);
    const kotak = {};
    baca_('Kemajuan').forEach(function (k) {
      kotak[k.Kode] = kotak[k.Kode] || [0, 0, 0, 0, 0];
      kotak[k.Kode][angka_(k.Kotak, 1, 5) - 1]++;
    });
    d.kotak = kotak;
    return d;
  },

  simpanPengaturan: function (isi) {
    const nilai = {};
    ['Nama kelas', 'Aplikasi aktif', 'Boleh tanpa kode', 'Soal per misi', 'Izin API'].forEach(function (k) {
      if (k in isi) nilai[k] = String(isi[k]).trim().slice(0, 500);
    });
    if ('Aplikasi aktif' in nilai) nilai['Aplikasi aktif'] = daftarAplikasi_(nilai['Aplikasi aktif']).join(',');
    if ('Soal per misi' in nilai) nilai['Soal per misi'] = String(angka_(nilai['Soal per misi'], 3, 5));
    simpanNilai_(nilai);
    return AKSI_.muat();
  },

  simpanBaris: function (isi) {
    const nama = isi.lembar;
    if (nama !== 'Murid' && MATERI.indexOf(nama) < 0) throw new Error('Lembar tidak dikenal.');
    terkunci_(function () {
      const daftar = baca_(nama);
      (isi.baris || []).slice(0, 100).forEach(function (kiriman) {
        const lama = kiriman.ID ? daftar.filter(function (o) { return o.ID === kiriman.ID; })[0] : null;
        if (kiriman.ID && !lama) throw new Error('Baris itu sudah dihapus. Muat ulang dashboard.');
        const o = lama ? bersih_(lama) : { ID: idBaru_() };
        KOLOM[nama].forEach(function (k) { if (!(k in o)) o[k] = ''; });
        KOLOM[nama].forEach(function (k) { if (k !== 'ID' && k in kiriman) o[k] = String(kiriman[k]).trim(); });
        if (nama === 'Murid') {
          o.Kode = lama ? lama.Kode : String(o.Kode).toUpperCase();
          if (daftar.some(function (x) { return x.ID !== o.ID && x.Kode.toUpperCase() === o.Kode; })) throw new Error('Kode ' + o.Kode + ' sudah dipakai.');
        } else if (o.Status !== 'Terbit') o.Status = 'Draf';
        const salah = periksa_(nama, o);
        if (salah) throw new Error(salah);
        if (lama) tulis_(nama, lama._baris, o); else { tambah_(nama, [o]); daftar.push(o); }
      });
    });
    return AKSI_.muat();
  },

  ubahStatus: function (isi) {
    if (MATERI.indexOf(isi.lembar) < 0) throw new Error('Lembar tidak dikenal.');
    const status = isi.status === 'Terbit' ? 'Terbit' : 'Draf';
    terkunci_(function () {
      const kena = baca_(isi.lembar).filter(function (o) { return isi.id.indexOf(o.ID) >= 0; });
      if (status === 'Terbit') kena.forEach(function (o) {
        const salah = periksa_(isi.lembar, o);
        if (salah) throw new Error('Baris ' + o._baris + ': ' + salah);
      });
      kena.forEach(function (o) { o.Status = status; tulis_(isi.lembar, o._baris, o); });
    });
    return AKSI_.muat();
  },

  hapus: function (isi) {
    if (MATERI.indexOf(isi.lembar) < 0) throw new Error('Lembar tidak dikenal.');
    terkunci_(function () { hapusBaris_(isi.lembar, function (o) { return isi.id.indexOf(o.ID) >= 0; }); });
    return AKSI_.muat();
  },

  /** Menghapus murid beserta seluruh hasil dan kemajuannya. */
  hapusMurid: function (isi) {
    terkunci_(function () {
      const m = baca_('Murid').filter(function (o) { return o.ID === isi.id; })[0];
      if (!m) return;
      ['Hasil', 'Kemajuan', 'Murid'].forEach(function (n) { hapusBaris_(n, function (o) { return o.Kode === m.Kode; }); });
    });
    return AKSI_.muat();
  },

  catatan: function (isi) {
    terkunci_(function () {
      const o = baca_('Hasil').filter(function (x) { return x.ID === isi.id; })[0];
      if (!o) throw new Error('Hasil itu sudah dihapus.');
      o['Catatan guru'] = String(isi.teks || '').slice(0, 500);
      tulis_('Hasil', o._baris, o);
    });
    return AKSI_.muat();
  },

  simpanAI: function (isi) {
    const s = PropertiesService.getUserProperties();
    const cara = ['mati', 'salin', 'api'].indexOf(isi.cara) < 0 ? 'mati' : isi.cara;
    if (cara === 'api') {
      if (!ya_(pengaturan_()['Izin API'])) throw new Error('Izinkan dulu pemakaian kunci API di menu Atur AI.');
      const penyedia = isi.penyedia === 'lain' ? 'lain' : 'gemini';
      const alamat = String(isi.alamat || '').trim().replace(/\/+$/, '');
      if (penyedia === 'lain' && !/^https:\/\/[^\s\/]+/.test(alamat)) throw new Error('Alamat API harus diawali https://');
      const pindah = s.getProperty('ai_penyedia') !== penyedia || (penyedia === 'lain' && s.getProperty('ai_alamat') !== alamat);
      const kunci = String(isi.kunci || '').trim();
      // Kunci lama tidak boleh terkirim ke penyedia yang berbeda.
      if (pindah && !kunci) s.deleteProperty('ai_kunci');
      s.setProperty('ai_penyedia', penyedia);
      s.setProperty('ai_alamat', alamat);
      s.setProperty('ai_model', String(isi.model || '').trim().slice(0, 100));
      if (kunci) s.setProperty('ai_kunci', kunci);
    }
    s.setProperty('ai_cara', cara);
    return aiSaya_();
  },

  hapusKunci: function () {
    PropertiesService.getUserProperties().deleteProperty('ai_kunci');
    return aiSaya_();
  },

  ujiAI: function () {
    const jawab = tanyaAI_('Balas hanya dengan JSON berikut: {"siap": true}');
    uraiJson_(jawab);
    return true;
  },

  perintahAI: function (isi) { return perintah_(isi); },

  buatDraf: function (isi) { return susunDraf_(isi.jenis, uraiJson_(tanyaAI_(perintah_(isi))), isi); },

  tempelDraf: function (isi) { return susunDraf_(isi.jenis, uraiJson_(isi.jawaban), isi); }
};

/** Mengembalikan pesan kesalahan, atau string kosong bila baris sudah benar. */
function periksa_(nama, o) {
  const wajib = {
    Murid: ['Kode', 'Panggilan'], Soal: ['Paket', 'Pertanyaan', 'Jawaban'], Kartu: ['Paket', 'Depan', 'Jawaban'],
    Bacaan: ['Judul', 'Teks sederhana'], Papan: ['Kategori', 'Gambar', 'Kata'],
    Cerita: ['Judul', 'Gambar', 'Kalimat'], Jadwal: ['Nama', 'Langkah']
  }[nama];
  const kosong = wajib.filter(function (k) { return !o[k]; });
  if (kosong.length) return 'Isi dulu kolom ' + kosong.join(', ') + '.';
  const sama = function (a, b) { return a.trim().toLowerCase() === b.trim().toLowerCase(); };
  if (nama === 'Murid' && !/^[A-Z0-9-]{3,20}$/.test(o.Kode)) return 'Kode memakai 3 sampai 20 huruf, angka, atau tanda hubung.';
  if (nama === 'Soal') {
    if (['1', '2', '3'].indexOf(o.Tingkat) < 0) return 'Tingkat harus 1, 2, atau 3.';
    const pilihan = o.Pilihan.split('|').filter(function (x) { return x.trim(); });
    if (pilihan.length === 1) return 'Tulis minimal dua pilihan, atau kosongkan untuk soal isian.';
    if (pilihan.length && !pilihan.some(function (x) { return sama(x, o.Jawaban); })) return 'Jawaban "' + o.Jawaban + '" tidak ada dalam pilihan.';
  }
  if (nama === 'Bacaan') {
    const baris = o.Soal.split('\n').filter(function (x) { return x.trim(); });
    for (let i = 0; i < baris.length; i++) {
      const b = baris[i].split('|').map(function (x) { return x.trim(); });
      const pilihan = (b[1] || '').split(';');
      if (b.length !== 3 || !b[0] || pilihan.length < 2) return 'Soal ' + (i + 1) + ' ditulis: pertanyaan | pilihan; pilihan | jawaban.';
      if (!pilihan.some(function (x) { return sama(x, b[2]); })) return 'Jawaban soal ' + (i + 1) + ' tidak ada dalam pilihan.';
    }
  }
  if ((nama === 'Cerita' || nama === 'Jadwal') && !(Number(o.Urutan) >= 1)) return 'Urutan harus angka mulai dari 1.';
  if (nama === 'Jadwal' && !(Number(String(o.Menit).replace(',', '.')) > 0)) return 'Menit harus lebih dari 0.';
  return '';
}

// ---------- AI untuk guru ----------

const MODEL_GEMINI = 'gemini-3.8-flash';

/** Keadaan AI. Kunci tersimpan di akun Google pemasang. Kunci tidak pernah dikirim, hanya empat karakter terakhir. */
function aiSaya_() {
  const s = PropertiesService.getUserProperties();
  const kunci = s.getProperty('ai_kunci') || '';
  return {
    cara: s.getProperty('ai_cara') || 'salin',
    penyedia: s.getProperty('ai_penyedia') || 'gemini',
    alamat: s.getProperty('ai_alamat') || '',
    model: s.getProperty('ai_model') || '',
    modelBawaan: MODEL_GEMINI,
    akhirKunci: kunci ? kunci.slice(-4) : ''
  };
}

function perintah_(isi) {
  const teks = String(isi.teks || '').trim();
  const kelas = String(isi.kelas || '3').replace(/[^0-9]/g, '') || '3';
  if (teks.length < 5) throw new Error(isi.jenis === 'cerita' ? 'Tulis tema cerita dulu.' : 'Tempelkan teks materi dulu.');
  if (teks.length > 8000) throw new Error('Teks terlalu panjang. Bagi menjadi beberapa bacaan, maksimal 8.000 karakter.');
  const kata = teks.toLowerCase().split(/[^0-9a-zà-ÿ'-]+/);
  const kena = baca_('Murid').filter(function (m) {
    return [m.Kode, m.Panggilan].some(function (n) { return n.length > 2 && kata.indexOf(n.toLowerCase()) >= 0; });
  })[0];
  if (kena) throw new Error('Teks memuat panggilan atau kode murid (' + kena.Panggilan + '). Ganti dulu sebelum dikirim ke AI.');

  const awal = 'Kamu membantu guru madrasah ibtidaiyah menyiapkan bahan untuk murid kelas ' + kelas + ' yang membutuhkan bahasa sederhana. ' +
    'Gunakan bahasa Indonesia yang baku, ramah, dan konkret. ';
  const akhir = '\nBalas hanya dengan JSON, tanpa penjelasan lain, dengan bentuk:\n';
  if (isi.jenis === 'cerita') {
    return awal + 'Buat cerita urutan kegiatan sehari-hari sebanyak 4 langkah tentang tema di bawah. ' +
      'Setiap langkah satu kalimat, paling banyak 7 kata, mudah diucapkan, dan urutannya jelas. Untuk gambar, pakai satu emoji umum yang berbeda di tiap langkah.' +
      akhir + '{"judul": "...", "langkah": [{"gambar": "emoji", "kalimat": "..."}]}\n\nTEMA:\n' + teks;
  }
  return awal + 'Sederhanakan teks di bawah. Pertahankan fakta dan istilah penting, jangan menambah informasi baru. ' +
    'Tulis 4 sampai 6 kalimat, paling banyak 7 kata per kalimat, satu gagasan per kalimat, dengan kata sehari-hari. ' +
    'Pilih 2 sampai 4 kata sulit dengan arti singkat. Buat 3 soal pendek yang jawabannya tertulis di bacaan, masing-masing 3 pilihan pendek dan satu jawaban benar yang sama persis dengan salah satu pilihan.' +
    akhir + '{"judul": "...", "kalimat": ["..."], "kata_sulit": [{"kata": "...", "arti": "..."}], "soal": [{"tanya": "...", "pilihan": ["...", "...", "..."], "jawaban": "..."}]}\n\nTEKS:\n' + teks;
}

function tanyaAI_(perintah) {
  if (!ya_(pengaturan_()['Izin API'])) throw new Error('Izinkan dulu pemakaian kunci API di menu Atur AI.');
  const s = PropertiesService.getUserProperties();
  const kunci = s.getProperty('ai_kunci');
  if (s.getProperty('ai_cara') !== 'api' || !kunci) throw new Error('Kunci API belum dipasang. Buka Pengaturan AI, atau pakai salin-tempel.');
  const lain = s.getProperty('ai_penyedia') === 'lain';
  const model = s.getProperty('ai_model') || (lain ? '' : MODEL_GEMINI);
  if (!model) throw new Error('Tulis nama model di Pengaturan AI.');
  let alamat, kepala, badan;
  if (lain) {
    alamat = s.getProperty('ai_alamat') + '/chat/completions';
    kepala = { Authorization: 'Bearer ' + kunci };
    badan = { model: model, messages: [{ role: 'user', content: perintah }] };
  } else {
    alamat = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
    kepala = { 'x-goog-api-key': kunci };
    badan = { contents: [{ parts: [{ text: perintah }] }] };
  }
  let r;
  try {
    r = UrlFetchApp.fetch(alamat, {
      method: 'post', contentType: 'application/json', headers: kepala,
      payload: JSON.stringify(badan), muteHttpExceptions: true, followRedirects: false
    });
  } catch (e) {
    throw new Error('Layanan AI tidak dapat dihubungi. Periksa alamat API, lalu coba lagi.');
  }
  const kode = r.getResponseCode();
  if (kode === 429) throw new Error('Kuota AI habis untuk saat ini. Coba lagi nanti, atau pakai salin-tempel.');
  if (kode === 404) throw new Error('Model "' + model + '" tidak ditemukan. Periksa nama model di Pengaturan AI.');
  if (kode === 400 || kode === 401 || kode === 403) throw new Error('Permintaan ditolak penyedia AI (kode ' + kode + '). Periksa kunci API dan nama model.');
  if (kode !== 200) throw new Error('Layanan AI sedang bermasalah (kode ' + kode + '). Coba lagi nanti.');
  let teks = '';
  try {
    const j = JSON.parse(r.getContentText());
    teks = lain ? j.choices[0].message.content
      : j.candidates[0].content.parts.map(function (p) { return p.thought ? '' : p.text || ''; }).join('');
  } catch (e) { /* ditangani di bawah */ }
  if (!teks) throw new Error('AI tidak memberi jawaban. Coba ubah teksnya.');
  return teks;
}

function uraiJson_(teks) {
  const t = String(teks || '');
  try {
    return JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1));
  } catch (e) {
    throw new Error('Jawaban AI belum lengkap. Salin seluruh jawaban, dari tanda { sampai }.');
  }
}

/** Mengubah jawaban AI menjadi baris draf untuk diperiksa guru. Belum disimpan. */
function susunDraf_(jenis, j, isi) {
  const t = function (x) { return String(x === undefined || x === null ? '' : x).replace(/\s+/g, ' ').trim(); };
  const polos = function (x) { return t(x).replace(/[|;]/g, ','); };
  if (jenis === 'cerita') {
    const langkah = Array.isArray(j.langkah) ? j.langkah.slice(0, 6) : [];
    if (langkah.length < 3) throw new Error('Cerita dari AI kurang dari 3 langkah. Coba lagi.');
    return langkah.map(function (l, i) {
      return { Judul: t(j.judul) || 'Cerita baru', Urutan: String(i + 1), Gambar: t(l.gambar), Kalimat: t(l.kalimat), Status: 'Draf' };
    });
  }
  const kalimat = Array.isArray(j.kalimat) ? j.kalimat.map(t).filter(String) : [];
  if (!kalimat.length) throw new Error('Jawaban AI tidak memuat bacaan. Coba lagi.');
  return [{
    Judul: t(j.judul) || 'Bacaan baru',
    'Teks asli': String(isi.teks || ''),
    'Teks sederhana': kalimat.join('\n'),
    'Kata sulit': (Array.isArray(j.kata_sulit) ? j.kata_sulit : []).map(function (k) { return t(k.kata) + ' = ' + t(k.arti); }).join('\n'),
    Soal: (Array.isArray(j.soal) ? j.soal : []).map(function (s) {
      return polos(s.tanya) + ' | ' + (Array.isArray(s.pilihan) ? s.pilihan : []).map(polos).join('; ') + ' | ' + polos(s.jawaban);
    }).join('\n'),
    Status: 'Draf'
  }];
}

// ---------- Materi contoh ----------

function materiContoh_() {
  const d = { Pengaturan: Object.keys(PENGATURAN_AWAL).map(function (k) { return { Nama: k, Nilai: PENGATURAN_AWAL[k] }; }) };
  d.Pengaturan.push({ Nama: 'Versi materi', Nilai: VERSI_MATERI });
  Object.keys(CONTOH).forEach(function (nama) {
    d[nama] = CONTOH[nama].map(function (r) {
      const o = { ID: idBaru_(), Status: 'Terbit' };
      KOLOM[nama].slice(1).forEach(function (k, i) { if (k !== 'Status') o[k] = r[i]; });
      return o;
    });
  });
  return d;
}

const CONTOH = {
  Murid: [
    ["BUNGA", "Contoh 1", "1", "Tidak", "Tidak", "5", ""],
    ["BULAN", "Contoh 2", "1", "Ya", "Tidak", "5", "papan,tirukan,cerita,bacaan"],
    ["BINTANG", "Contoh 3", "2", "Tidak", "Ya", "5", "elkpd,jadwal,misi,kartu"]
  ],
  Soal: [
    ["Penjumlahan sampai 20", "1", "🍎🍎🍎 + 🍎🍎", "3 + 2 = ?", "5|3", "5", "2 + 1. Hitung semua: 1, 2, 3. Jawabannya 3.", "Simpan angka 3 di kepala. Lalu maju 2 langkah.", "3, lalu 4, 5."],
    ["Penjumlahan sampai 20", "2", "", "3 + 2 = ?", "5|4|7", "5", "", "Simpan angka 3 di kepala. Lalu maju 2 langkah.", "🍎🍎🍎 + 🍎🍎"],
    ["Penjumlahan sampai 20", "3", "", "3 + 2 = ?", "", "5", "", "Simpan angka 3 di kepala. Lalu maju 2 langkah.", "3, lalu 4, 5."],
    ["Penjumlahan sampai 20", "1", "🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎", "4 + 5 = ?", "9|7", "9", "2 + 1. Hitung semua: 1, 2, 3. Jawabannya 3.", "Simpan angka 4 di kepala. Lalu maju 5 langkah.", "4, lalu 5, 6, 7, 8, 9."],
    ["Penjumlahan sampai 20", "2", "", "4 + 5 = ?", "9|8|11", "9", "", "Simpan angka 4 di kepala. Lalu maju 5 langkah.", "🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎"],
    ["Penjumlahan sampai 20", "3", "", "4 + 5 = ?", "", "9", "", "Simpan angka 4 di kepala. Lalu maju 5 langkah.", "4, lalu 5, 6, 7, 8, 9."],
    ["Penjumlahan sampai 20", "1", "🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎", "6 + 3 = ?", "9|7", "9", "2 + 1. Hitung semua: 1, 2, 3. Jawabannya 3.", "Simpan angka 6 di kepala. Lalu maju 3 langkah.", "6, lalu 7, 8, 9."],
    ["Penjumlahan sampai 20", "2", "", "6 + 3 = ?", "9|8|11", "9", "", "Simpan angka 6 di kepala. Lalu maju 3 langkah.", "🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎"],
    ["Penjumlahan sampai 20", "3", "", "6 + 3 = ?", "", "9", "", "Simpan angka 6 di kepala. Lalu maju 3 langkah.", "6, lalu 7, 8, 9."],
    ["Penjumlahan sampai 20", "1", "🍎🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎", "7 + 5 = ?", "12|10", "12", "2 + 1. Hitung semua: 1, 2, 3. Jawabannya 3.", "Simpan angka 7 di kepala. Lalu maju 5 langkah.", "7, lalu 8, 9, 10, 11, 12."],
    ["Penjumlahan sampai 20", "2", "", "7 + 5 = ?", "12|11|14", "12", "", "Simpan angka 7 di kepala. Lalu maju 5 langkah.", "🍎🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎"],
    ["Penjumlahan sampai 20", "3", "", "7 + 5 = ?", "", "12", "", "Simpan angka 7 di kepala. Lalu maju 5 langkah.", "7, lalu 8, 9, 10, 11, 12."],
    ["Penjumlahan sampai 20", "1", "🍎🍎🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎🍎", "8 + 6 = ?", "14|12", "14", "2 + 1. Hitung semua: 1, 2, 3. Jawabannya 3.", "Simpan angka 8 di kepala. Lalu maju 6 langkah.", "8, lalu 9, 10, 11, 12, 13, 14."],
    ["Penjumlahan sampai 20", "2", "", "8 + 6 = ?", "14|13|16", "14", "", "Simpan angka 8 di kepala. Lalu maju 6 langkah.", "🍎🍎🍎🍎🍎🍎🍎🍎 + 🍎🍎🍎🍎🍎🍎"],
    ["Penjumlahan sampai 20", "3", "", "8 + 6 = ?", "", "14", "", "Simpan angka 8 di kepala. Lalu maju 6 langkah.", "8, lalu 9, 10, 11, 12, 13, 14."],
    ["Urutan rukun wudu", "1", "gambar:wudu-niat", "Apa rukun wudu yang pertama?", "Niat|Kaki sampai mata kaki", "Niat", "Niat, muka, tangan, kepala, kaki.", "Dilakukan di dalam hati sebelum membasuh muka.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "2", "", "Apa rukun wudu yang pertama?", "Niat|Kaki sampai mata kaki|Sebagian kepala", "Niat", "", "Dilakukan di dalam hati sebelum membasuh muka.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "3", "", "Pada urutan niat sampai kaki, rukun wudu nomor 1 adalah …", "Niat|Muka|Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Niat", "", "Dilakukan di dalam hati sebelum membasuh muka.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "1", "gambar:wudu-muka", "Setelah niat, apa yang dibasuh?", "Muka|Kaki sampai mata kaki", "Muka", "Niat, muka, tangan, kepala, kaki.", "Bagian ini ada mata, hidung, dan mulut.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "2", "", "Setelah niat, apa yang dibasuh?", "Muka|Kaki sampai mata kaki|Tangan sampai siku", "Muka", "", "Bagian ini ada mata, hidung, dan mulut.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "3", "", "Pada urutan niat sampai kaki, rukun wudu nomor 2 adalah …", "Niat|Muka|Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Muka", "", "Bagian ini ada mata, hidung, dan mulut.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "1", "gambar:wudu-tangan", "Setelah muka, apa yang dibasuh?", "Tangan sampai siku|Sebagian kepala", "Tangan sampai siku", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk memegang pensil.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "2", "", "Setelah muka, apa yang dibasuh?", "Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Tangan sampai siku", "", "Bagian ini dipakai untuk memegang pensil.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "3", "", "Pada urutan niat sampai kaki, rukun wudu nomor 3 adalah …", "Niat|Muka|Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Tangan sampai siku", "", "Bagian ini dipakai untuk memegang pensil.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "1", "gambar:wudu-kepala", "Setelah tangan, apa yang diusap?", "Sebagian kepala|Muka", "Sebagian kepala", "Niat, muka, tangan, kepala, kaki.", "Bagian ini diusap, bukan dibasuh.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "2", "", "Setelah tangan, apa yang diusap?", "Sebagian kepala|Muka|Tangan sampai siku", "Sebagian kepala", "", "Bagian ini diusap, bukan dibasuh.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "3", "", "Pada urutan niat sampai kaki, rukun wudu nomor 4 adalah …", "Niat|Muka|Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Sebagian kepala", "", "Bagian ini diusap, bukan dibasuh.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "1", "gambar:wudu-kaki", "Apa yang dibasuh paling akhir?", "Kaki sampai mata kaki|Muka", "Kaki sampai mata kaki", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk berjalan.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "2", "", "Apa yang dibasuh paling akhir?", "Kaki sampai mata kaki|Muka|Niat", "Kaki sampai mata kaki", "", "Bagian ini dipakai untuk berjalan.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."],
    ["Urutan rukun wudu", "3", "", "Pada urutan niat sampai kaki, rukun wudu nomor 5 adalah …", "Niat|Muka|Tangan sampai siku|Sebagian kepala|Kaki sampai mata kaki", "Kaki sampai mata kaki", "", "Bagian ini dipakai untuk berjalan.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]
  ],
  Kartu: [
    ["Perkalian 2 dan 5", "", "2 × 2", "4"],
    ["Perkalian 2 dan 5", "", "2 × 3", "6"],
    ["Perkalian 2 dan 5", "", "2 × 4", "8"],
    ["Perkalian 2 dan 5", "", "2 × 6", "12"],
    ["Perkalian 2 dan 5", "", "5 × 2", "10"],
    ["Perkalian 2 dan 5", "", "5 × 3", "15"],
    ["Perkalian 2 dan 5", "", "5 × 4", "20"],
    ["Perkalian 2 dan 5", "", "5 × 6", "30"],
    ["Huruf hijaiah", "", "ا", "Alif"],
    ["Huruf hijaiah", "", "ب", "Ba"],
    ["Huruf hijaiah", "", "ت", "Ta"],
    ["Huruf hijaiah", "", "ث", "Tsa"],
    ["Huruf hijaiah", "", "ج", "Jim"],
    ["Huruf hijaiah", "", "د", "Dal"],
    ["Huruf hijaiah", "", "ر", "Ra"],
    ["Huruf hijaiah", "", "س", "Sin"],
    ["Kosakata bahasa Inggris", "🍎", "Apel", "Apple"],
    ["Kosakata bahasa Inggris", "📖", "Buku", "Book"],
    ["Kosakata bahasa Inggris", "🐱", "Kucing", "Cat"],
    ["Kosakata bahasa Inggris", "🐟", "Ikan", "Fish"],
    ["Kosakata bahasa Inggris", "🏠", "Rumah", "House"],
    ["Kosakata bahasa Inggris", "🌞", "Matahari", "Sun"],
    ["Kosakata bahasa Inggris", "🌳", "Pohon", "Tree"],
    ["Kosakata bahasa Inggris", "💧", "Air", "Water"]
  ],
  Bacaan: [
    ["Air yang berputar", "Air di laut, sungai, dan danau menguap karena panas matahari. Uap air naik, mendingin, lalu berkumpul membentuk awan. Ketika awan sudah penuh dengan titik air, turunlah hujan. Air hujan mengalir ke sungai dan kembali ke laut.", "Matahari memanaskan air laut.\nAir laut naik menjadi uap.\nUap berkumpul menjadi awan.\nDari awan turun hujan.\nAir hujan kembali ke laut.", "uap = air yang naik seperti asap tipis\nawan = gumpalan putih di langit", "Apa yang memanaskan air laut? | Matahari; Bulan; Angin | Matahari\nApa yang turun dari awan? | Batu; Hujan; Daun | Hujan\nAir hujan kembali ke mana? | Ke bulan; Ke laut; Ke matahari | Ke laut"],
    ["Bagian tumbuhan", "Tumbuhan memiliki akar, batang, dan daun. Akar menyerap air dari tanah. Batang mengantarkan air ke daun. Daun membuat makanan dengan bantuan cahaya matahari.", "Tumbuhan memiliki akar, batang, dan daun.\nAkar ada di dalam tanah.\nAkar mengambil air.\nBatang membawa air ke daun.\nDaun membuat makanan.", "akar = bagian tumbuhan di dalam tanah\nbatang = bagian tumbuhan yang tegak", "Di mana letak akar? | Di dalam tanah; Di langit; Di atas daun | Di dalam tanah\nApa yang diambil akar? | Batu; Air; Pasir | Air\nBagian mana yang membuat makanan? | Daun; Akar; Batang | Daun"]
  ],
  Papan: [
    ["Kata inti", "🙋", "Saya", "Saya"],
    ["Kata inti", "👉", "Mau", "Mau"],
    ["Kata inti", "🚫", "Tidak", "Tidak"],
    ["Kata inti", "🆘", "Bantu", "Tolong bantu saya"],
    ["Kata inti", "🔁", "Ulangi", "Tolong ulangi"],
    ["Kata inti", "✅", "Sudah", "Sudah"],
    ["Kebutuhan", "🚰", "Minum", "Minum"],
    ["Kebutuhan", "🍚", "Makan", "Makan"],
    ["Kebutuhan", "🚻", "Toilet", "Ke toilet"],
    ["Kebutuhan", "🛏", "Istirahat", "Istirahat"],
    ["Kebutuhan", "🏠", "Pulang", "Pulang"],
    ["Kebutuhan", "🧻", "Tisu", "Minta tisu"],
    ["Perasaan dan keadaan", "😀", "Senang", "Senang"],
    ["Perasaan dan keadaan", "😢", "Sedih", "Sedih"],
    ["Perasaan dan keadaan", "😠", "Marah", "Marah"],
    ["Perasaan dan keadaan", "😨", "Takut", "Takut"],
    ["Perasaan dan keadaan", "😴", "Lelah", "Lelah"],
    ["Perasaan dan keadaan", "😕", "Bingung", "Bingung"],
    ["Perasaan dan keadaan", "🤒", "Sakit", "Sakit"],
    ["Madrasah", "👋", "Salam", "Assalamualaikum"],
    ["Madrasah", "🤲", "Berdoa", "Berdoa"],
    ["Madrasah", "💧", "Wudu", "Wudu"],
    ["Madrasah", "🕌", "Salat", "Salat"],
    ["Madrasah", "📖", "Mengaji", "Mengaji"],
    ["Madrasah", "🙏", "Terima kasih", "Terima kasih"],
    ["Benda di kelas", "📕", "Buku", "Buku"],
    ["Benda di kelas", "✏️", "Pensil", "Pensil"],
    ["Benda di kelas", "🎒", "Tas", "Tas"],
    ["Benda di kelas", "🪑", "Kursi", "Kursi"],
    ["Benda di kelas", "🚪", "Pintu", "Pintu"],
    ["Benda di kelas", "📏", "Penggaris", "Penggaris"]
  ],
  Cerita: [
    ["Berangkat ke madrasah", "1", "gambar:bangun-pagi", "Aku bangun pagi."],
    ["Berangkat ke madrasah", "2", "gambar:mandi", "Aku mandi sampai bersih."],
    ["Berangkat ke madrasah", "3", "gambar:makan-pagi", "Aku makan pagi."],
    ["Berangkat ke madrasah", "4", "gambar:berangkat-madrasah", "Aku berangkat ke madrasah."],
    ["Menanam biji", "1", "gambar:membuat-lubang", "Aku membuat lubang di tanah."],
    ["Menanam biji", "2", "gambar:memasukkan-biji", "Aku memasukkan biji."],
    ["Menanam biji", "3", "gambar:menyiram", "Aku menyiram dengan air."],
    ["Menanam biji", "4", "gambar:biji-tumbuh", "Biji tumbuh menjadi tanaman."]
  ],
  Jadwal: [
    ["Belajar 35 menit", "1", "📚", "Siapkan buku dan pensil", "2"],
    ["Belajar 35 menit", "2", "👂", "Dengarkan guru", "8"],
    ["Belajar 35 menit", "3", "📝", "Kerjakan 3 soal", "7"],
    ["Belajar 35 menit", "4", "🤸", "Jeda gerak", "3"],
    ["Belajar 35 menit", "5", "📝", "Kerjakan 2 soal lagi", "7"],
    ["Belajar 35 menit", "6", "💬", "Ceritakan hasilmu", "5"],
    ["Belajar 35 menit", "7", "🎒", "Rapikan meja", "3"],
    ["Latihan 10 menit", "1", "📝", "Kerjakan soal pertama", "4"],
    ["Latihan 10 menit", "2", "🤸", "Jeda gerak", "2"],
    ["Latihan 10 menit", "3", "📝", "Selesaikan soal", "4"]
  ]
};

// Isi contoh lama dan penggantinya: [[isi lama], [isi baru]].
const PEMBARUAN = {
  Soal: [
    [["Urutan rukun wudu", "1", "🤲", "Apa rukun wudu yang pertama?", "Niat|Kaki sampai mata kaki", "Niat", "Niat, muka, tangan, kepala, kaki.", "Dilakukan di dalam hati sebelum membasuh muka.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."], ["Urutan rukun wudu", "1", "gambar:wudu-niat", "Apa rukun wudu yang pertama?", "Niat|Kaki sampai mata kaki", "Niat", "Niat, muka, tangan, kepala, kaki.", "Dilakukan di dalam hati sebelum membasuh muka.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]],
    [["Urutan rukun wudu", "1", "🙂", "Setelah niat, apa yang dibasuh?", "Muka|Kaki sampai mata kaki", "Muka", "Niat, muka, tangan, kepala, kaki.", "Bagian ini ada mata, hidung, dan mulut.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."], ["Urutan rukun wudu", "1", "gambar:wudu-muka", "Setelah niat, apa yang dibasuh?", "Muka|Kaki sampai mata kaki", "Muka", "Niat, muka, tangan, kepala, kaki.", "Bagian ini ada mata, hidung, dan mulut.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]],
    [["Urutan rukun wudu", "1", "💪", "Setelah muka, apa yang dibasuh?", "Tangan sampai siku|Sebagian kepala", "Tangan sampai siku", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk memegang pensil.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."], ["Urutan rukun wudu", "1", "gambar:wudu-tangan", "Setelah muka, apa yang dibasuh?", "Tangan sampai siku|Sebagian kepala", "Tangan sampai siku", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk memegang pensil.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]],
    [["Urutan rukun wudu", "1", "💧", "Setelah tangan, apa yang diusap?", "Sebagian kepala|Muka", "Sebagian kepala", "Niat, muka, tangan, kepala, kaki.", "Bagian ini diusap, bukan dibasuh.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."], ["Urutan rukun wudu", "1", "gambar:wudu-kepala", "Setelah tangan, apa yang diusap?", "Sebagian kepala|Muka", "Sebagian kepala", "Niat, muka, tangan, kepala, kaki.", "Bagian ini diusap, bukan dibasuh.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]],
    [["Urutan rukun wudu", "1", "👣", "Apa yang dibasuh paling akhir?", "Kaki sampai mata kaki|Muka", "Kaki sampai mata kaki", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk berjalan.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."], ["Urutan rukun wudu", "1", "gambar:wudu-kaki", "Apa yang dibasuh paling akhir?", "Kaki sampai mata kaki|Muka", "Kaki sampai mata kaki", "Niat, muka, tangan, kepala, kaki.", "Bagian ini dipakai untuk berjalan.", "Ingat urutannya: Niat, muka, tangan, kepala, kaki."]]
  ],
  Bacaan: [
    [["Air yang berputar", "Air di laut, sungai, dan danau menguap karena panas matahari. Uap air naik, mendingin, lalu berkumpul membentuk awan. Ketika awan sudah penuh dengan titik air, turunlah hujan. Air hujan mengalir ke sungai dan kembali ke laut.", "Matahari memanaskan air laut.\nAir laut berubah menjadi uap.\nUap air naik ke langit.\nDi langit, uap menjadi dingin.\nUap yang dingin menjadi awan.\nDari awan turun hujan.\nAir hujan mengalir ke sungai.\nAir sungai kembali ke laut.", "menguap = berubah menjadi uap\nawan = kumpulan titik air di langit", "Apa yang memanaskan air laut? | Matahari; Bulan; Angin | Matahari\nUap yang dingin menjadi apa? | Batu; Awan; Pasir | Awan\nSetelah hujan, air mengalir ke mana? | Ke bulan; Ke sungai; Ke matahari | Ke sungai"], ["Air yang berputar", "Air di laut, sungai, dan danau menguap karena panas matahari. Uap air naik, mendingin, lalu berkumpul membentuk awan. Ketika awan sudah penuh dengan titik air, turunlah hujan. Air hujan mengalir ke sungai dan kembali ke laut.", "Matahari memanaskan air laut.\nAir laut naik menjadi uap.\nUap berkumpul menjadi awan.\nDari awan turun hujan.\nAir hujan kembali ke laut.", "uap = air yang naik seperti asap tipis\nawan = gumpalan putih di langit", "Apa yang memanaskan air laut? | Matahari; Bulan; Angin | Matahari\nApa yang turun dari awan? | Batu; Hujan; Daun | Hujan\nAir hujan kembali ke mana? | Ke bulan; Ke laut; Ke matahari | Ke laut"]],
    [["Bagian tumbuhan", "Tumbuhan memiliki akar, batang, dan daun. Akar menyerap air dari tanah. Batang mengantarkan air ke daun. Daun membuat makanan dengan bantuan cahaya matahari.", "Tumbuhan punya akar, batang, dan daun.\nAkar ada di dalam tanah.\nAkar menyerap air.\nBatang membawa air ke daun.\nDaun membuat makanan.\nDaun perlu cahaya matahari.", "menyerap = mengambil air ke dalam\ncahaya = sinar yang terang", "Di mana letak akar? | Di dalam tanah; Di langit; Di atas daun | Di dalam tanah\nBagian apa yang membawa air ke daun? | Bunga; Batang; Buah | Batang\nDaun perlu apa untuk membuat makanan? | Cahaya matahari; Batu; Pasir | Cahaya matahari"], ["Bagian tumbuhan", "Tumbuhan memiliki akar, batang, dan daun. Akar menyerap air dari tanah. Batang mengantarkan air ke daun. Daun membuat makanan dengan bantuan cahaya matahari.", "Tumbuhan memiliki akar, batang, dan daun.\nAkar ada di dalam tanah.\nAkar mengambil air.\nBatang membawa air ke daun.\nDaun membuat makanan.", "akar = bagian tumbuhan di dalam tanah\nbatang = bagian tumbuhan yang tegak", "Di mana letak akar? | Di dalam tanah; Di langit; Di atas daun | Di dalam tanah\nApa yang diambil akar? | Batu; Air; Pasir | Air\nBagian mana yang membuat makanan? | Daun; Akar; Batang | Daun"]]
  ],
  Papan: [
    [["Kebutuhan", "🤒", "Sakit", "Sakit"], ["Perasaan dan keadaan", "🤒", "Sakit", "Sakit"]],
    [["Perasaan", "😴", "Capek", "Capek"], ["Perasaan dan keadaan", "😴", "Lelah", "Lelah"]]
  ],
  Cerita: [
    [["Berangkat ke madrasah", "1", "🛏", "Aku bangun pagi."], ["Berangkat ke madrasah", "1", "gambar:bangun-pagi", "Aku bangun pagi."]],
    [["Berangkat ke madrasah", "2", "🚿", "Aku mandi sampai bersih."], ["Berangkat ke madrasah", "2", "gambar:mandi", "Aku mandi sampai bersih."]],
    [["Berangkat ke madrasah", "3", "🍚", "Aku makan pagi."], ["Berangkat ke madrasah", "3", "gambar:makan-pagi", "Aku makan pagi."]],
    [["Berangkat ke madrasah", "4", "🎒", "Aku berangkat ke madrasah."], ["Berangkat ke madrasah", "4", "gambar:berangkat-madrasah", "Aku berangkat ke madrasah."]],
    [["Menanam biji", "1", "🕳", "Aku membuat lubang di tanah."], ["Menanam biji", "1", "gambar:membuat-lubang", "Aku membuat lubang di tanah."]],
    [["Menanam biji", "2", "🌰", "Aku memasukkan biji."], ["Menanam biji", "2", "gambar:memasukkan-biji", "Aku memasukkan biji."]],
    [["Menanam biji", "3", "💧", "Aku menyiram dengan air."], ["Menanam biji", "3", "gambar:menyiram", "Aku menyiram dengan air."]],
    [["Menanam biji", "4", "🌱", "Biji tumbuh menjadi tanaman."], ["Menanam biji", "4", "gambar:biji-tumbuh", "Biji tumbuh menjadi tanaman."]]
  ]
};
