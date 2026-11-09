/**
 * Survei Kepuasan Masyarakat (SKM) — kiosk survei 9 unsur, perhitungan IKM otomatis, laporan siap cetak.
 * Mengikuti pola 9 unsur dan skala 1-4 PermenPANRB No. 14 Tahun 2017.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             halaman survei (kiosk / HP responden)
 *   <url web app>?page=admin  dashboard & laporan IKM (password)
 */

var SH = { cfg: 'Pengaturan', resp: 'Responden' };
var TZ = 'Asia/Jakarta';
var UNSUR = [
  { kode: 'U1', nama: 'Persyaratan', tanya: 'Bagaimana kesesuaian persyaratan pelayanan dengan jenis pelayanannya?', opsi: ['Tidak sesuai', 'Kurang sesuai', 'Sesuai', 'Sangat sesuai'] },
  { kode: 'U2', nama: 'Prosedur', tanya: 'Bagaimana kemudahan prosedur pelayanan di unit ini?', opsi: ['Tidak mudah', 'Kurang mudah', 'Mudah', 'Sangat mudah'] },
  { kode: 'U3', nama: 'Waktu pelayanan', tanya: 'Bagaimana kecepatan waktu dalam memberikan pelayanan?', opsi: ['Tidak cepat', 'Kurang cepat', 'Cepat', 'Sangat cepat'] },
  { kode: 'U4', nama: 'Biaya / tarif', tanya: 'Bagaimana kewajaran biaya / tarif dalam pelayanan?', opsi: ['Sangat mahal', 'Cukup mahal', 'Murah', 'Gratis'] },
  { kode: 'U5', nama: 'Produk layanan', tanya: 'Bagaimana kesesuaian hasil pelayanan dengan yang tercantum dalam standar pelayanan?', opsi: ['Tidak sesuai', 'Kurang sesuai', 'Sesuai', 'Sangat sesuai'] },
  { kode: 'U6', nama: 'Kompetensi petugas', tanya: 'Bagaimana kemampuan petugas dalam memberikan pelayanan?', opsi: ['Tidak kompeten', 'Kurang kompeten', 'Kompeten', 'Sangat kompeten'] },
  { kode: 'U7', nama: 'Perilaku petugas', tanya: 'Bagaimana kesopanan dan keramahan petugas dalam memberikan pelayanan?', opsi: ['Tidak sopan dan ramah', 'Kurang sopan dan ramah', 'Sopan dan ramah', 'Sangat sopan dan ramah'] },
  { kode: 'U8', nama: 'Penanganan pengaduan', tanya: 'Bagaimana penanganan pengaduan, saran, dan masukan di unit ini?', opsi: ['Tidak ada', 'Ada tetapi tidak berfungsi', 'Berfungsi kurang maksimal', 'Dikelola dengan baik'] },
  { kode: 'U9', nama: 'Sarana prasarana', tanya: 'Bagaimana kualitas sarana dan prasarana pelayanan?', opsi: ['Buruk', 'Cukup', 'Baik', 'Sangat baik'] },
];
var JK = ['Laki-laki', 'Perempuan'];
var PENDIDIKAN = ['SD', 'SMP', 'SMA/SMK', 'D1-D3', 'D4/S1', 'S2', 'S3'];
var PEKERJAAN = ['PNS', 'TNI/Polri', 'Pegawai swasta', 'Wiraswasta', 'Pelajar/Mahasiswa', 'Lainnya'];
var KOL = ['ID', 'Waktu', 'Layanan', 'Usia', 'Jenis Kelamin', 'Pendidikan', 'Pekerjaan', 'U1', 'U2', 'U3', 'U4', 'U5', 'U6', 'U7', 'U8', 'U9', 'Saran'];

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Laporan IKM · ' : 'Survei Kepuasan · ') + (cfg.nama_instansi || 'Unit Layanan'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_instansi', 'Kantor Kelurahan Sukamaju', 'Tampil di halaman survei dan laporan'],
      ['alamat', 'Jl. Melati No. 12, Kota Harapan', 'Untuk kop laporan'],
      ['daftar_layanan', 'Administrasi Kependudukan, Surat Keterangan Usaha, Surat Pengantar Nikah, Legalisasi Dokumen, Pengaduan Warga', 'Pisahkan dengan koma'],
      ['penanggung_jawab', 'Siti Rahmawati, S.Sos', 'Nama penandatangan laporan'],
      ['jabatan', 'Lurah Sukamaju', 'Jabatan penandatangan'],
      ['tampilkan_ikm_publik', 'YA', 'YA = nilai IKM bulan ini tampil di halaman survei'],
      ['minimal_detik', '20', 'Survei yang diisi lebih cepat dari ini ditolak (anti asal klik)'],
      ['reset_kiosk_detik', '12', 'Halaman kembali ke awal setelah sekian detik (mode kiosk)'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#e7efe9').setFontColor('#3d3a4b');
    cfg.setFrozenRows(1);
  }
  var sh = ss.getSheetByName(SH.resp) || ss.insertSheet(SH.resp);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, KOL.length).setValues([KOL]).setFontWeight('bold').setBackground('#e7efe9').setFontColor('#3d3a4b');
    sh.setFrozenRows(1);
  }
  sh.getRange('A:G').setNumberFormat('@');
  sh.getRange('Q:Q').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = String(r[1]).trim(); });
  return cfg;
}
function ya_(v) { return String(v || '').toUpperCase() === 'YA'; }
function daftarLayanan_(cfg) { return String(cfg.daftar_layanan || '').split(',').map(function (s) { return s.trim(); }).filter(String).slice(0, 30); }
function waktu_(d) { return Utilities.formatDate(d || new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function hari_(n) { return Utilities.formatDate(new Date(Date.now() + (n || 0) * 86400000), TZ, 'yyyy-MM-dd'); }

function bacaRespon_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.resp);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL.length).getValues().map(function (r) {
    var w = r[1] instanceof Date ? waktu_(r[1]) : String(r[1]);
    return { id: String(r[0]), waktu: w, tanggal: w.slice(0, 10), layanan: String(r[2]), usia: Number(r[3]) || 0, jk: String(r[4]), pendidikan: String(r[5]), pekerjaan: String(r[6]), nilai: r.slice(7, 16).map(Number), saran: String(r[16] || '') };
  }).filter(function (x) { return x.id && x.nilai.every(function (v) { return v >= 1 && v <= 4; }); });
}

// ========================= Perhitungan IKM =========================

/** Mutu pelayanan dari nilai konversi (25-100) sesuai interval PermenPANRB 14/2017. */
function mutu_(k) {
  if (k >= 88.31) return { huruf: 'A', label: 'Sangat Baik' };
  if (k >= 76.61) return { huruf: 'B', label: 'Baik' };
  if (k >= 65) return { huruf: 'C', label: 'Kurang Baik' };
  return { huruf: 'D', label: 'Tidak Baik' };
}

/**
 * NRR per unsur = total nilai / jumlah responden.
 * IKM = sum(NRR x 1/9) x 25  ->  skala 25 sampai 100.
 */
function hitung_(rows) {
  var n = rows.length;
  var unsur = UNSUR.map(function (u, i) {
    var total = rows.reduce(function (a, r) { return a + r.nilai[i]; }, 0);
    var nrr = n ? total / n : 0, dist = [0, 0, 0, 0];
    rows.forEach(function (r) { dist[r.nilai[i] - 1]++; });
    var k = nrr * 25;
    return { kode: u.kode, nama: u.nama, nrr: bulat_(nrr, 3), konversi: bulat_(k, 2), mutu: n ? mutu_(k).huruf : '-', dist: dist };
  });
  var ikm = n ? unsur.reduce(function (a, u) { return a + u.nrr / UNSUR.length; }, 0) * 25 : 0;
  var m = mutu_(ikm);
  return { n: n, ikm: bulat_(ikm, 2), mutu: n ? m.huruf : '-', label: n ? m.label : 'Belum ada data', unsur: unsur };
}
function bulat_(v, d) { var p = Math.pow(10, d); return Math.round(v * p) / p; }

// ========================= Publik =========================

function getForm() {
  var cfg = bacaPengaturan_(), out = {
    instansi: cfg.nama_instansi || 'Unit Layanan', layanan: daftarLayanan_(cfg),
    unsur: UNSUR.map(function (u) { return { kode: u.kode, nama: u.nama, tanya: u.tanya, opsi: u.opsi }; }),
    jk: JK, pendidikan: PENDIDIKAN, pekerjaan: PEKERJAAN, resetDetik: Number(cfg.reset_kiosk_detik) || 12, ringkas: null,
  };
  if (ya_(cfg.tampilkan_ikm_publik)) {
    var bulan = hari_().slice(0, 7), h = hitung_(bacaRespon_().filter(function (r) { return r.tanggal.slice(0, 7) === bulan; }));
    out.ringkas = { ikm: h.ikm, mutu: h.mutu, label: h.label, n: h.n };
  }
  return out;
}

/** Token sekali pakai berisi waktu mulai, ditandatangani server (mencegah kirim otomatis / asal klik). */
function mulai() {
  var isi = Date.now() + '.' + Utilities.getUuid().slice(0, 8);
  return isi + '.' + tanda_(isi);
}

function kirim(token, data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.');
  var cfg = bacaPengaturan_(), b = String(token || '').split('.');
  if (b.length !== 3 || tanda_(b[0] + '.' + b[1]) !== b[2]) throw new Error('Sesi survei tidak valid. Muat ulang halaman.');
  var umur = Date.now() - Number(b[0]);
  if (umur < (Number(cfg.minimal_detik) || 20) * 1000) throw new Error('Mohon baca setiap pertanyaan dengan saksama sebelum mengirim.');
  if (umur > 2 * 3600000) throw new Error('Sesi survei kedaluwarsa. Silakan mulai lagi.');
  var cache = CacheService.getScriptCache();
  if (cache.get('pakai_' + b[1])) throw new Error('Survei ini sudah terkirim.');

  var layanan = daftarLayanan_(cfg);
  if (layanan.indexOf(data.layanan) < 0) throw new Error('Pilih jenis layanan.');
  var usia = Math.floor(Number(data.usia));
  if (!(usia >= 10 && usia <= 100)) throw new Error('Usia tidak valid.');
  if (JK.indexOf(data.jk) < 0) throw new Error('Pilih jenis kelamin.');
  if (PENDIDIKAN.indexOf(data.pendidikan) < 0) throw new Error('Pilih pendidikan terakhir.');
  if (PEKERJAAN.indexOf(data.pekerjaan) < 0) throw new Error('Pilih pekerjaan.');
  var nilai = (data.nilai || []).map(Number);
  if (nilai.length !== UNSUR.length || !nilai.every(function (v) { return v === 1 || v === 2 || v === 3 || v === 4; })) throw new Error('Mohon jawab semua pertanyaan.');
  var saran = String(data.saran || '').replace(/[\u0000-\u001f<>]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 500);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (cache.get('pakai_' + b[1])) throw new Error('Survei ini sudah terkirim.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.resp), baris = sh.getLastRow() + 1;
    var id = 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + b[1].slice(0, 3).toUpperCase();
    sh.getRange(baris, 1, 1, 7).setNumberFormat('@');
    sh.getRange(baris, 17).setNumberFormat('@');
    sh.getRange(baris, 1, 1, KOL.length).setValues([[id, waktu_(), data.layanan, usia, data.jk, data.pendidikan, data.pekerjaan].concat(nilai).concat([saran])]);
    SpreadsheetApp.flush();
    cache.put('pakai_' + b[1], '1', 21600);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + (extra || ''), rahasia_())); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= Laporan =========================

function getLaporan(token, dari, sampai) {
  cek_(token);
  var cfg = bacaPengaturan_(), re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(String(dari))) dari = hari_().slice(0, 8) + '01';
  if (!re.test(String(sampai))) sampai = hari_();
  var semua = bacaRespon_(), rows = semua.filter(function (r) { return r.tanggal >= dari && r.tanggal <= sampai; });
  var h = hitung_(rows);

  // Tren 12 bulan sampai bulan "sampai"
  var tren = [], y = +sampai.slice(0, 4), m = +sampai.slice(5, 7);
  for (var i = 11; i >= 0; i--) {
    var yy = y, mm = m - i; while (mm < 1) { mm += 12; yy--; }
    var key = yy + '-' + ('0' + mm).slice(-2), x = hitung_(semua.filter(function (r) { return r.tanggal.slice(0, 7) === key; }));
    tren.push({ bulan: key, ikm: x.ikm, n: x.n });
  }
  var hitungGrup = function (fn, urutan) {
    var g = {}; rows.forEach(function (r) { var k = fn(r); g[k] = (g[k] || 0) + 1; });
    var keys = urutan || Object.keys(g);
    return keys.map(function (k) { return { label: k, n: g[k] || 0 }; });
  };
  var usiaGrup = function (r) { return r.usia < 20 ? '< 20' : r.usia < 30 ? '20-29' : r.usia < 40 ? '30-39' : r.usia < 50 ? '40-49' : '50+'; };
  var perLayanan = daftarLayanan_(cfg).map(function (l) { var x = hitung_(rows.filter(function (r) { return r.layanan === l; })); return { layanan: l, n: x.n, ikm: x.ikm, mutu: x.mutu }; })
    .filter(function (x) { return x.n; }).sort(function (a, b) { return b.n - a.n; });
  return {
    instansi: cfg.nama_instansi || 'Unit Layanan', alamat: cfg.alamat || '', pj: cfg.penanggung_jawab || '', jabatan: cfg.jabatan || '',
    dari: dari, sampai: sampai, hasil: h, tren: tren, perLayanan: perLayanan,
    demografi: {
      jk: hitungGrup(function (r) { return r.jk; }, JK),
      usia: hitungGrup(usiaGrup, ['< 20', '20-29', '30-39', '40-49', '50+']),
      pendidikan: hitungGrup(function (r) { return r.pendidikan; }, PENDIDIKAN),
      pekerjaan: hitungGrup(function (r) { return r.pekerjaan; }, PEKERJAAN),
    },
    saran: rows.filter(function (r) { return r.saran; }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).slice(0, 40)
      .map(function (r) { return { waktu: r.waktu, layanan: r.layanan, saran: r.saran, rata: bulat_(r.nilai.reduce(function (a, v) { return a + v; }, 0) / 9, 1) }; }),
  };
}

function eksporRespon(token, dari, sampai) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['ID', 'Waktu', 'Layanan', 'Usia', 'Jenis Kelamin', 'Pendidikan', 'Pekerjaan'].concat(UNSUR.map(function (u) { return u.kode + ' ' + u.nama; })).concat(['Saran']).map(sel).join(';')];
  bacaRespon_().filter(function (r) { return (!dari || r.tanggal >= dari) && (!sampai || r.tanggal <= sampai); }).forEach(function (r) {
    out.push([r.id, r.waktu, r.layanan, r.usia, r.jk, r.pendidikan, r.pekerjaan].concat(r.nilai).concat([r.saran]).map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var cfg = bacaPengaturan_(), layanan = daftarLayanan_(cfg), s = 11, rows = [];
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  // Kecenderungan per unsur: waktu pelayanan & pengaduan lebih rendah, perilaku petugas & biaya tinggi
  var bias = [3.2, 3.1, 2.8, 3.7, 3.2, 3.3, 3.6, 2.9, 3.1];
  var saran = ['Antrean pagi terlalu panjang, mohon tambah loket.', 'Petugas ramah dan cepat, terima kasih.', 'Ruang tunggu panas, mohon tambah kipas.', 'Informasi persyaratan sebaiknya ditempel di depan.',
    'Pelayanan sudah bagus.', 'Kotak saran tidak terlihat.', 'Mohon disediakan tempat parkir motor yang lebih luas.', 'Prosesnya lebih cepat dari perkiraan saya.', 'Toilet perlu dibersihkan lebih sering.', 'Semoga ada layanan online untuk surat pengantar.'];
  for (var d = 180; d >= 0; d--) {
    var tgl = new Date(Date.now() - d * 86400000), dow = new Date(Utilities.formatDate(tgl, TZ, 'yyyy-MM-dd') + 'T12:00:00+07:00').getDay();
    if (dow === 0 || dow === 6) continue;
    var jumlah = rnd(4) + (d < 60 ? 1 : 0);
    for (var k = 0; k < jumlah; k++) {
      var naik = d < 60 ? 0.25 : 0; // tren membaik 2 bulan terakhir
      var nilai = bias.map(function (b) { var v = Math.round(b + naik + (rnd(100) - 50) / 55); return Math.max(1, Math.min(4, v)); });
      var jam = 8 + rnd(7), wkt = Utilities.formatDate(tgl, TZ, 'yyyy-MM-dd') + ' ' + ('0' + jam).slice(-2) + ':' + ('0' + rnd(60)).slice(-2);
      rows.push(['R' + wkt.replace(/\D/g, '').slice(2) + k, wkt, layanan[rnd(layanan.length)], String(18 + rnd(50)), JK[rnd(2)],
        PENDIDIKAN[[0, 1, 2, 2, 2, 3, 4, 4, 5][rnd(9)]], PEKERJAAN[rnd(PEKERJAAN.length)]].concat(nilai).concat([rnd(4) === 0 ? saran[rnd(saran.length)] : '']));
    }
  }
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.resp);
  if (rows.length) {
    var r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, rows.length, 7).setNumberFormat('@');
    sh.getRange(r0, 17, rows.length, 1).setNumberFormat('@');
    sh.getRange(r0, 1, rows.length, KOL.length).setValues(rows);
  }
  SpreadsheetApp.flush();
  return rows.length + ' responden contoh ditambahkan.';
}
