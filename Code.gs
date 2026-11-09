/**
 * Laundry Kiloan — kasir nota, papan status cucian, lacak cucian online, pesan antar-jemput, laporan omzet.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>               halaman pelanggan: harga, lacak cucian, pesan jemput
 *   <url web app>?nota=LD-...   langsung membuka lacak nota tertentu
 *   <url web app>?page=admin    panel kasir (password)
 */

var SH = { cfg: 'Pengaturan', lay: 'Layanan', order: 'Order', bayar: 'Pembayaran', jemput: 'Jemput' };
var KOL_LAY = ['Kode', 'Nama Layanan', 'Satuan', 'Harga', 'Durasi Jam', 'Keterangan', 'Aktif'];
var KOL_ORDER = ['Nota', 'Masuk', 'Nama', 'No HP', 'Item', 'Rincian', 'Subtotal', 'Diskon', 'Total', 'Dibayar', 'Status', 'Estimasi', 'Parfum', 'Catatan', 'Riwayat', 'Diambil'];
var KOL_BAYAR = ['ID', 'Waktu', 'Nota', 'Jumlah', 'Metode'];
var KOL_JEMPUT = ['ID', 'Dibuat', 'Nama', 'No HP', 'Alamat', 'Tanggal', 'Jam', 'Catatan', 'Status'];
var STATUS = ['Diterima', 'Dicuci', 'Dikeringkan', 'Disetrika', 'Siap Diambil', 'Diambil'];
var METODE = ['Tunai', 'Transfer', 'QRIS'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  t.notaAwal = String(p.nota || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 20);
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Kasir · ' : '') + (cfg.nama_laundry || 'Laundry'))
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
      ['nama_laundry', 'Wangi Bersih Laundry', 'Tampil di halaman dan nota'],
      ['alamat', 'Jl. Kaliurang Km 5 No. 12, Sleman, Yogyakarta', 'Alamat outlet di nota'],
      ['wa_admin', '6281234567890', 'Nomor WA outlet (format 62...)'],
      ['jam_buka', '07:00 - 21:00 setiap hari', 'Teks jam operasional'],
      ['minimal_kg', '2', 'Berat minimal yang ditagih untuk layanan kiloan'],
      ['parfum', 'Lavender, Sakura, Ocean Fresh, Baby Powder, Tanpa Parfum', 'Pilihan parfum, pisahkan koma'],
      ['jemput_aktif', 'YA', 'YA = form pesan antar-jemput tampil'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#ff5fa2').setFontColor('#161616');
    cfg.setFrozenRows(1);
  }
  [[SH.lay, KOL_LAY], [SH.order, KOL_ORDER], [SH.bayar, KOL_BAYAR], [SH.jemput, KOL_JEMPUT]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#ff5fa2').setFontColor('#161616');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.lay).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('K:P').setNumberFormat('@');
  ss.getSheetByName(SH.bayar).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(SH.bayar).getRange('E:E').setNumberFormat('@');
  ss.getSheetByName(SH.jemput).getRange('A:I').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan dan Layanan, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}
function ya_(v) { return String(v || '').toUpperCase() === 'YA'; }

function bacaLayanan_(semua) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.lay);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_LAY.length).getValues().map(function (r) {
    return { kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), satuan: teks_(r[2]).toLowerCase() === 'kg' ? 'kg' : 'pcs', harga: Number(r[3]) || 0, jam: Math.max(1, Number(r[4]) || 24), ket: teks_(r[5]), aktif: String(r[6]).toUpperCase() !== 'TIDAK' };
  }).filter(function (l) { return l.kode && l.nama && l.harga > 0 && (semua || l.aktif); });
}

function bacaOrder_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_ORDER.length).getValues().map(function (r, i) {
    var item = []; try { item = JSON.parse(r[4] || '[]'); } catch (e) {}
    return {
      baris: i + 2, nota: teks_(r[0]), masuk: teks_(r[1]), nama: teks_(r[2]), hp: teks_(r[3]), item: item, rincian: teks_(r[5]),
      subtotal: Number(r[6]) || 0, diskon: Number(r[7]) || 0, total: Number(r[8]) || 0, dibayar: Number(r[9]) || 0, status: teks_(r[10]) || 'Diterima',
      estimasi: teks_(r[11]), parfum: teks_(r[12]), catatan: teks_(r[13]), riwayat: teks_(r[14]), diambil: teks_(r[15]),
    };
  }).filter(function (o) { return o.nota; });
}

function bacaBayar_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.bayar);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_BAYAR.length).getValues().map(function (r) {
    return { id: teks_(r[0]), waktu: teks_(r[1]), nota: teks_(r[2]), jumlah: Number(r[3]) || 0, metode: teks_(r[4]) };
  }).filter(function (b) { return b.id; });
}

function bacaJemput_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.jemput);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_JEMPUT.length).getValues().map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), dibuat: teks_(r[1]), nama: teks_(r[2]), hp: teks_(r[3]), alamat: teks_(r[4]), tanggal: teks_(r[5]), jam: teks_(r[6]), catatan: teks_(r[7]), status: teks_(r[8]) || 'Baru' };
  }).filter(function (j) { return j.id; });
}

function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function waktuMs_(s) { return new Date(String(s).replace(' ', 'T') + ':00+07:00').getTime(); }
function fmtMs_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd HH:mm'); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function hpValid_(v) { var w = String(v || '').replace(/\D/g, '').replace(/^0/, '62'); return /^62\d{8,13}$/.test(w) ? w : ''; }
function sensorNama_(n) { return String(n || '').split(' ').map(function (k, i) { return i === 0 ? k : k.charAt(0) + '.'; }).join(' '); }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function parfumList_(cfg) { return String(cfg.parfum || '').split(',').map(function (s) { return s.trim(); }).filter(String); }

// ========================= Publik =========================

function getPublik() {
  var cfg = bacaPengaturan_(), o = bacaOrder_(), hari = hariIni_();
  return {
    nama: cfg.nama_laundry || 'Laundry', alamat: cfg.alamat || '', jam: cfg.jam_buka || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''),
    minimalKg: Number(cfg.minimal_kg) || 0, jemput: ya_(cfg.jemput_aktif), hariIni: hari,
    layanan: bacaLayanan_().map(function (l) { return { kode: l.kode, nama: l.nama, satuan: l.satuan, harga: l.harga, jam: l.jam, ket: l.ket }; }),
    antre: STATUS.slice(0, 5).map(function (s) { return { status: s, n: o.filter(function (x) { return x.status === s; }).length }; }),
    hariIniKg: Math.round(o.filter(function (x) { return x.masuk.slice(0, 10) === hari; }).reduce(function (a, x) { return a + x.item.reduce(function (b, i) { return b + (i.satuan === 'kg' ? i.qty : 0); }, 0); }, 0) * 10) / 10,
  };
}

/** Lacak cucian: wajib nota + 4 digit terakhir nomor HP. Nama disensor, nomor HP tidak dikirim. */
function lacak(nota, empat) {
  nota = String(nota || '').trim().toUpperCase(); empat = String(empat || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), kc = 'lacak_' + nota.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var o = bacaOrder_().filter(function (x) { return x.nota === nota; })[0];
  if (!o || empat.length !== 4 || o.hp.slice(-4) !== empat) { cache.put(kc, String(n + 1), 900); throw new Error('Nota atau 4 digit terakhir nomor HP tidak cocok.'); }
  var log = o.riwayat.split('|').filter(String).map(function (s) { var p = s.split('@'); return { status: p[0], waktu: p[1] || '' }; });
  return {
    nota: o.nota, nama: sensorNama_(o.nama), masuk: o.masuk, estimasi: o.estimasi, status: o.status, langkah: STATUS.indexOf(o.status),
    item: o.item.map(function (i) { return { nama: i.nama, qty: i.qty, satuan: i.satuan, subtotal: i.subtotal }; }),
    subtotal: o.subtotal, diskon: o.diskon, total: o.total, dibayar: o.dibayar, sisa: Math.max(0, o.total - o.dibayar), parfum: o.parfum, riwayat: log,
  };
}

function pesanJemput(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_();
  if (!ya_(cfg.jemput_aktif)) throw new Error('Layanan antar-jemput sedang tidak tersedia.');
  var nama = bersih_(data.nama, 60), hp = hpValid_(data.hp), alamat = bersih_(data.alamat, 200), cat = bersih_(data.catatan, 160);
  var tgl = String(data.tanggal || ''), jam = String(data.jam || ''), hari = hariIni_();
  if (nama.length < 3) throw new Error('Isi nama lengkap.');
  if (!hp) throw new Error('Nomor WhatsApp tidak valid.');
  if (alamat.length < 10) throw new Error('Alamat jemput terlalu singkat.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl) || tambahHari_(tgl, 0) !== tgl || tgl < hari || tgl > tambahHari_(hari, 7)) throw new Error('Pilih tanggal jemput hari ini sampai 7 hari ke depan.');
  if (['08:00 - 10:00', '10:00 - 12:00', '13:00 - 15:00', '15:00 - 17:00', '18:00 - 20:00'].indexOf(jam) < 0) throw new Error('Pilih jam jemput.');
  var cache = CacheService.getScriptCache(), kc = 'jemput_' + hp, n = Number(cache.get(kc) || 0);
  if (n >= 3) throw new Error('Permintaan dari nomor ini sudah banyak. Hubungi kami lewat WhatsApp.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (bacaJemput_().some(function (j) { return j.hp === hp && j.tanggal === tgl && j.status !== 'Batal'; })) throw new Error('Kamu sudah memesan jemput di tanggal itu.');
    var id = 'JP-' + acakKode_(5), sh = SpreadsheetApp.getActive().getSheetByName(SH.jemput);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_JEMPUT.length).setNumberFormat('@').setValues([[id, sekarang_(), nama, hp, alamat, tgl, jam, cat, 'Baru']]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    return { id: id, tanggal: tgl, jam: jam, wa: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}

function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= Kasir =========================

function getKasir(token) {
  cek_(token);
  var cfg = bacaPengaturan_(), o = bacaOrder_(), hari = hariIni_(), byr = bacaBayar_();
  var pel = {};
  o.forEach(function (x) { var p = pel[x.hp] || (pel[x.hp] = { nama: x.nama, hp: x.hp, n: 0, total: 0 }); p.nama = x.nama; p.n++; p.total += x.total; });
  return {
    nama: cfg.nama_laundry || 'Laundry', alamat: cfg.alamat || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''), hariIni: hari, sekarang: sekarang_(),
    minimalKg: Number(cfg.minimal_kg) || 0, parfum: parfumList_(cfg), metode: METODE, status: STATUS,
    layanan: bacaLayanan_().map(function (l) { return { kode: l.kode, nama: l.nama, satuan: l.satuan, harga: l.harga, jam: l.jam }; }),
    pelanggan: Object.keys(pel).map(function (k) { return pel[k]; }).sort(function (a, b) { return b.n - a.n; }),
    aktif: o.filter(function (x) { return x.status !== 'Diambil'; }).sort(function (a, b) { return a.estimasi < b.estimasi ? -1 : 1; }).map(ringkas_),
    angka: {
      masukHariIni: o.filter(function (x) { return x.masuk.slice(0, 10) === hari; }).length,
      kgHariIni: Math.round(o.filter(function (x) { return x.masuk.slice(0, 10) === hari; }).reduce(function (a, x) { return a + kg_(x); }, 0) * 10) / 10,
      kasHariIni: byr.filter(function (b) { return b.waktu.slice(0, 10) === hari; }).reduce(function (a, b) { return a + b.jumlah; }, 0),
      siap: o.filter(function (x) { return x.status === 'Siap Diambil'; }).length,
      telat: o.filter(function (x) { return STATUS.indexOf(x.status) < 4 && x.estimasi < sekarang_(); }).length,
    },
    jemput: bacaJemput_().filter(function (j) { return j.status === 'Baru' || j.status === 'Dijadwalkan'; }).sort(function (a, b) { return (a.tanggal + a.jam) < (b.tanggal + b.jam) ? -1 : 1; }),
  };
}

function kg_(o) { return o.item.reduce(function (a, i) { return a + (i.satuan === 'kg' ? i.qty : 0); }, 0); }
function ringkas_(x) {
  return { nota: x.nota, masuk: x.masuk, nama: x.nama, hp: x.hp, rincian: x.rincian, total: x.total, dibayar: x.dibayar, sisa: Math.max(0, x.total - x.dibayar), status: x.status, estimasi: x.estimasi, parfum: x.parfum, catatan: x.catatan, kg: Math.round(kg_(x) * 10) / 10 };
}

/** Harga selalu dihitung ulang dari sheet Layanan, angka dari browser diabaikan. */
function hitung_(items, cfg) {
  var lay = {}; bacaLayanan_().forEach(function (l) { lay[l.kode] = l; });
  var minKg = Number(cfg.minimal_kg) || 0, out = [], jam = 0;
  (items || []).forEach(function (it) {
    var l = lay[String(it.kode || '').toUpperCase()];
    if (!l) throw new Error('Layanan "' + bersih_(it.kode, 10) + '" tidak tersedia.');
    var q = Number(it.qty);
    if (l.satuan === 'kg') { q = Math.round(q * 10) / 10; if (!(q > 0 && q <= 100)) throw new Error('Berat ' + l.nama + ' harus 0,1 - 100 kg.'); }
    else { if (!(q >= 1 && q <= 100 && q % 1 === 0)) throw new Error('Jumlah ' + l.nama + ' harus bilangan bulat 1 - 100.'); }
    var tagih = l.satuan === 'kg' ? Math.max(q, minKg) : q;
    out.push({ kode: l.kode, nama: l.nama, satuan: l.satuan, qty: q, tagih: tagih, harga: l.harga, subtotal: Math.round(tagih * l.harga) });
    jam = Math.max(jam, l.jam);
  });
  if (!out.length) throw new Error('Tambahkan minimal satu layanan.');
  return { item: out, subtotal: out.reduce(function (a, i) { return a + i.subtotal; }, 0), jam: jam };
}

function hitungNota(token, items) { cek_(token); var h = hitung_(items, bacaPengaturan_()); return { item: h.item, subtotal: h.subtotal, estimasi: fmtMs_(Date.now() + h.jam * 3600000) }; }

function buatNota(token, data) {
  cek_(token);
  data = data || {};
  var cfg = bacaPengaturan_(), h = hitung_(data.items, cfg);
  var nama = bersih_(data.nama, 60), hp = hpValid_(data.hp);
  if (nama.length < 2) throw new Error('Isi nama pelanggan.');
  if (!hp) throw new Error('Nomor HP pelanggan tidak valid.');
  var diskon = Math.round(Number(data.diskon) || 0), bayar = Math.round(Number(data.bayar) || 0);
  if (diskon < 0 || diskon > h.subtotal) throw new Error('Diskon tidak boleh melebihi subtotal.');
  var total = h.subtotal - diskon;
  if (bayar < 0 || bayar > total) throw new Error('Pembayaran tidak boleh melebihi total ' + rp_(total) + '.');
  var metode = METODE.indexOf(data.metode) >= 0 ? data.metode : 'Tunai';
  var parfum = parfumList_(cfg).indexOf(data.parfum) >= 0 ? data.parfum : '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var kini = sekarang_(), awalan = 'LD-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-';
    var urut = bacaOrder_().filter(function (o) { return o.nota.indexOf(awalan) === 0; }).reduce(function (a, o) { return Math.max(a, Number(o.nota.slice(-3)) || 0); }, 0) + 1;
    var nota = awalan + ('00' + urut).slice(-3), est = fmtMs_(Date.now() + h.jam * 3600000);
    var rincian = h.item.map(function (i) { return i.nama + ' ' + String(i.qty).replace('.', ',') + ' ' + i.satuan; }).join(', ');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_ORDER.length).setNumberFormat('@').setValues([[
      nota, kini, nama, hp, JSON.stringify(h.item), rincian, String(h.subtotal), String(diskon), String(total), String(bayar), 'Diterima', est, parfum, bersih_(data.catatan, 160), 'Diterima@' + kini, '',
    ]]);
    if (bayar > 0) catatBayar_(nota, bayar, metode, kini);
    SpreadsheetApp.flush();
    return { nota: nota, masuk: kini, estimasi: est, nama: nama, hp: hp, item: h.item, subtotal: h.subtotal, diskon: diskon, total: total, dibayar: bayar, sisa: total - bayar, parfum: parfum, catatan: bersih_(data.catatan, 160), metode: metode };
  } finally {
    lock.releaseLock();
  }
}

function catatBayar_(nota, jumlah, metode, waktu) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.bayar);
  sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_BAYAR.length).setNumberFormat('@').setValues([['BY-' + acakKode_(6), waktu, nota, String(jumlah), metode]]);
}

function getNota(token, nota) {
  cek_(token);
  var o = bacaOrder_().filter(function (x) { return x.nota === nota; })[0];
  if (!o) throw new Error('Nota tidak ditemukan.');
  var r = ringkas_(o); r.item = o.item; r.subtotal = o.subtotal; r.diskon = o.diskon; r.riwayat = o.riwayat; r.diambil = o.diambil;
  r.bayar = bacaBayar_().filter(function (b) { return b.nota === nota; });
  return r;
}

/** Status hanya boleh maju. Diambil hanya jika sudah lunas. */
function setStatus(token, nota, status) {
  cek_(token);
  var ke = STATUS.indexOf(status);
  if (ke < 0) throw new Error('Status tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var o = bacaOrder_().filter(function (x) { return x.nota === nota; })[0];
    if (!o) throw new Error('Nota tidak ditemukan.');
    if (ke <= STATUS.indexOf(o.status)) throw new Error('Nota ini sudah berstatus ' + o.status + '.');
    if (status === 'Diambil' && o.dibayar < o.total) throw new Error('Belum lunas. Sisa tagihan ' + rp_(o.total - o.dibayar) + '.');
    var kini = sekarang_(), sh = SpreadsheetApp.getActive().getSheetByName(SH.order);
    sh.getRange(o.baris, 11).setValue(status);
    sh.getRange(o.baris, 15).setValue(o.riwayat + '|' + status + '@' + kini);
    if (status === 'Diambil') sh.getRange(o.baris, 16).setValue(kini);
    SpreadsheetApp.flush();
    return { nota: nota, status: status, waktu: kini };
  } finally {
    lock.releaseLock();
  }
}

function bayar(token, nota, jumlah, metode) {
  cek_(token);
  var j = Math.round(Number(jumlah) || 0);
  if (j <= 0) throw new Error('Isi jumlah pembayaran.');
  if (METODE.indexOf(metode) < 0) throw new Error('Metode pembayaran tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var o = bacaOrder_().filter(function (x) { return x.nota === nota; })[0];
    if (!o) throw new Error('Nota tidak ditemukan.');
    var sisa = o.total - o.dibayar;
    if (sisa <= 0) throw new Error('Nota ini sudah lunas.');
    if (j > sisa) throw new Error('Pembayaran melebihi sisa tagihan ' + rp_(sisa) + '.');
    SpreadsheetApp.getActive().getSheetByName(SH.order).getRange(o.baris, 10).setValue(String(o.dibayar + j));
    catatBayar_(nota, j, metode, sekarang_());
    SpreadsheetApp.flush();
    return { nota: nota, dibayar: o.dibayar + j, sisa: sisa - j };
  } finally {
    lock.releaseLock();
  }
}

function setJemput(token, id, status) {
  cek_(token);
  if (['Dijadwalkan', 'Selesai', 'Batal'].indexOf(status) < 0) throw new Error('Status tidak valid.');
  var j = bacaJemput_().filter(function (x) { return x.id === id; })[0];
  if (!j) throw new Error('Permintaan jemput tidak ditemukan.');
  SpreadsheetApp.getActive().getSheetByName(SH.jemput).getRange(j.baris, 9).setValue(status);
  return { id: id, status: status };
}

function cariNota(token, q) {
  cek_(token);
  q = String(q || '').toLowerCase().trim();
  if (q.length < 2) return [];
  return bacaOrder_().filter(function (o) { return (o.nota + ' ' + o.nama + ' ' + o.hp).toLowerCase().indexOf(q) >= 0; })
    .sort(function (a, b) { return a.masuk < b.masuk ? 1 : -1; }).slice(0, 30).map(ringkas_);
}

// ========================= Laporan =========================

function getLaporan(token, dari, sampai) {
  cek_(token);
  var hari = hariIni_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dari))) dari = hari.slice(0, 8) + '01';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(sampai)) || sampai < dari) sampai = hari;
  var o = bacaOrder_().filter(function (x) { var t = x.masuk.slice(0, 10); return t >= dari && t <= sampai; });
  var b = bacaBayar_().filter(function (x) { var t = x.waktu.slice(0, 10); return t >= dari && t <= sampai; });
  var perHari = [], d = dari, guard = 0;
  while (d <= sampai && guard++ < 400) {
    var od = o.filter(function (x) { return x.masuk.slice(0, 10) === d; });
    perHari.push({ tanggal: d, nota: od.length, omzet: od.reduce(function (a, x) { return a + x.total; }, 0), kg: Math.round(od.reduce(function (a, x) { return a + kg_(x); }, 0) * 10) / 10 });
    d = tambahHari_(d, 1);
  }
  var lay = {};
  o.forEach(function (x) { x.item.forEach(function (i) { var l = lay[i.kode] || (lay[i.kode] = { nama: i.nama, satuan: i.satuan, qty: 0, rupiah: 0 }); l.qty += i.qty; l.rupiah += i.subtotal; }); });
  var pel = {};
  o.forEach(function (x) { var p = pel[x.hp] || (pel[x.hp] = { nama: x.nama, n: 0, total: 0 }); p.n++; p.total += x.total; });
  var metode = METODE.map(function (m) { return { metode: m, jumlah: b.filter(function (x) { return x.metode === m; }).reduce(function (a, x) { return a + x.jumlah; }, 0) }; });
  var semua = bacaOrder_();
  return {
    dari: dari, sampai: sampai,
    angka: {
      nota: o.length, omzet: o.reduce(function (a, x) { return a + x.total; }, 0), diskon: o.reduce(function (a, x) { return a + x.diskon; }, 0),
      kasMasuk: b.reduce(function (a, x) { return a + x.jumlah; }, 0), kg: Math.round(o.reduce(function (a, x) { return a + kg_(x); }, 0) * 10) / 10,
      piutang: semua.reduce(function (a, x) { return a + Math.max(0, x.total - x.dibayar); }, 0),
      rataNota: o.length ? Math.round(o.reduce(function (a, x) { return a + x.total; }, 0) / o.length) : 0,
    },
    perHari: perHari, metode: metode,
    layanan: Object.keys(lay).map(function (k) { var l = lay[k]; return { nama: l.nama, satuan: l.satuan, qty: Math.round(l.qty * 10) / 10, rupiah: l.rupiah }; }).sort(function (a, b) { return b.rupiah - a.rupiah; }),
    pelanggan: Object.keys(pel).map(function (k) { return pel[k]; }).sort(function (a, b) { return b.total - a.total; }).slice(0, 8),
  };
}

function eksporOrder(token, dari, sampai) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['Nota', 'Masuk', 'Nama', 'No HP', 'Rincian', 'Subtotal', 'Diskon', 'Total', 'Dibayar', 'Sisa', 'Status', 'Estimasi', 'Diambil', 'Parfum', 'Catatan'].map(sel).join(';')];
  bacaOrder_().filter(function (o) { var t = o.masuk.slice(0, 10); return (!dari || t >= dari) && (!sampai || t <= sampai); }).forEach(function (o) {
    out.push([o.nota, o.masuk, o.nama, o.hp, o.rincian, o.subtotal, o.diskon, o.total, o.dibayar, Math.max(0, o.total - o.dibayar), o.status, o.estimasi, o.diambil, o.parfum, o.catatan].map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), shL = ss.getSheetByName(SH.lay), shO = ss.getSheetByName(SH.order), shB = ss.getSheetByName(SH.bayar), shJ = ss.getSheetByName(SH.jemput);
  if (shL.getLastRow() < 2) {
    shL.getRange(2, 1, 8, KOL_LAY.length).setValues([
      ['CKS', 'Cuci Kering Setrika', 'kg', 7000, 48, 'Paling laris, rapi dan wangi', 'YA'],
      ['CKL', 'Cuci Kering Lipat', 'kg', 5000, 24, 'Tanpa setrika, dilipat rapi', 'YA'],
      ['EXP', 'Express 6 Jam', 'kg', 12000, 6, 'Cuci kering setrika, jadi hari itu juga', 'YA'],
      ['STR', 'Setrika Saja', 'kg', 5000, 24, 'Baju sudah bersih, tinggal disetrika', 'YA'],
      ['BCV', 'Bed Cover / Selimut', 'pcs', 25000, 72, 'Ukuran single sampai king', 'YA'],
      ['SPT', 'Cuci Sepatu', 'pcs', 35000, 72, 'Deep clean semua bahan', 'YA'],
      ['JAS', 'Jas / Blazer', 'pcs', 20000, 48, 'Dry clean, digantung', 'YA'],
      ['BNK', 'Boneka Besar', 'pcs', 30000, 72, 'Di atas 50 cm', 'YA'],
    ]);
  }
  var cfg = bacaPengaturan_(), lay = bacaLayanan_(), hari = hariIni_(), s = 5, parfum = parfumList_(cfg);
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var orang = ['Rina Wulandari', 'Dimas Pratama', 'Siti Nurhaliza', 'Bagus Setiawan', 'Ayu Kartika', 'Fajar Ramadhan', 'Dewi Lestari', 'Andi Saputra', 'Nadia Putri', 'Hendra Gunawan',
    'Wulan Sari', 'Rizky Maulana', 'Putri Ayuningtyas', 'Yoga Aditya', 'Mega Puspita', 'Arif Hidayat', 'Lina Marlina', 'Teguh Wibowo', 'Citra Anggraini', 'Eko Susanto', 'Kos Putri Melati', 'Kos Wisma Bahagia'];
  var hp = orang.map(function (_, i) { return '62812' + (4100000 + i * 37771); });
  var rows = [], pays = [], kgL = lay.filter(function (l) { return l.satuan === 'kg'; }), pcsL = lay.filter(function (l) { return l.satuan === 'pcs'; });
  for (var d = -34; d <= 0; d++) {
    var tgl = tambahHari_(hari, d), n = 7 + rnd(6) + (new Date(tgl + 'T12:00:00+07:00').getDay() === 0 ? 4 : 0);
    if (d === 0) n = 6;
    for (var k = 0; k < n; k++) {
      var jam = 7 + Math.floor(k * (d === 0 ? 3 : 13) / n), menit = rnd(60), masuk = tgl + ' ' + ('0' + jam).slice(-2) + ':' + ('0' + menit).slice(-2);
      var p = rnd(orang.length), l = kgL[[0, 0, 0, 0, 1, 1, 2, 3][rnd(8)]], q = Math.round((2 + rnd(60) / 10) * 10) / 10;
      var items = [{ kode: l.kode, nama: l.nama, satuan: 'kg', qty: q, tagih: Math.max(q, 2), harga: l.harga, subtotal: Math.round(Math.max(q, 2) * l.harga) }];
      if (rnd(5) === 0) { var x = pcsL[rnd(pcsL.length)], qq = 1 + rnd(2); items.push({ kode: x.kode, nama: x.nama, satuan: 'pcs', qty: qq, tagih: qq, harga: x.harga, subtotal: qq * x.harga }); }
      if (orang[p].indexOf('Kos') === 0) { items[0].qty = items[0].tagih = Math.round((8 + rnd(80) / 10) * 10) / 10; items[0].subtotal = Math.round(items[0].qty * items[0].harga); }
      var sub = items.reduce(function (a, i) { return a + i.subtotal; }, 0), disk = rnd(9) === 0 ? 5000 : 0, total = sub - disk;
      var jamMax = items.reduce(function (a, i) { return Math.max(a, lay.filter(function (z) { return z.kode === i.kode; })[0].jam); }, 0);
      var mMs = waktuMs_(masuk), est = fmtMs_(mMs + jamMax * 3600000), umur = (waktuMs_(sekarang_()) - mMs) / 3600000;
      var lv = umur > jamMax + 30 ? 5 : umur >= jamMax ? (rnd(3) ? 5 : 4) : Math.min(3, Math.floor(umur / jamMax * 4));
      if (umur > jamMax + 2 && umur < jamMax + 30 && lv < 5) lv = 4;
      var riw = ['Diterima@' + masuk];
      for (var st = 1; st <= lv; st++) riw.push(STATUS[st] + '@' + fmtMs_(Math.min(mMs + (st / 4) * jamMax * 3600000 * 0.9, waktuMs_(sekarang_()) - 60000)));
      var nota = 'LD-' + tgl.slice(2).replace(/-/g, '') + '-' + ('00' + (k + 1)).slice(-3);
      var dp = lv === 5 ? total : (rnd(3) === 0 ? 0 : rnd(2) ? total : Math.round(total / 2 / 1000) * 1000);
      rows.push([nota, masuk, orang[p], hp[p], JSON.stringify(items), items.map(function (i) { return i.nama + ' ' + String(i.qty).replace('.', ',') + ' ' + i.satuan; }).join(', '),
        String(sub), String(disk), String(total), String(dp), STATUS[lv], est, parfum[rnd(parfum.length)], rnd(7) === 0 ? 'Pisahkan baju putih' : '', riw.join('|'), lv === 5 ? riw[riw.length - 1].split('@')[1] : '']);
      if (dp > 0) pays.push(['BY-' + acakKode_(6), lv === 5 && dp === total && rnd(2) ? riw[riw.length - 1].split('@')[1] : masuk, nota, String(dp), METODE[rnd(5) < 3 ? 0 : rnd(2) + 1]]);
    }
  }
  shO.getRange(shO.getLastRow() + 1, 1, rows.length, KOL_ORDER.length).setNumberFormat('@').setValues(rows);
  shB.getRange(shB.getLastRow() + 1, 1, pays.length, KOL_BAYAR.length).setNumberFormat('@').setValues(pays);
  shJ.getRange(shJ.getLastRow() + 1, 1, 3, KOL_JEMPUT.length).setNumberFormat('@').setValues([
    ['JP-' + acakKode_(5), hari + ' 07:12', 'Larasati Pramesti', '6281390011223', 'Perum Griya Asri Blok C-7, Ngaglik, Sleman', hari, '13:00 - 15:00', 'Satpam depan, titip saja', 'Baru'],
    ['JP-' + acakKode_(5), hari + ' 08:40', 'Kos Wisma Bahagia', hp[21], 'Jl. Pandega Marta No. 3, Caturtunggal', hari, '18:00 - 20:00', 'Kurang lebih 5 kantong', 'Dijadwalkan'],
    ['JP-' + acakKode_(5), hari + ' 09:05', 'Bayu Anggoro', '6285700991188', 'Jl. Damai Gg. Kenanga 14, Sariharjo', tambahHari_(hari, 1), '08:00 - 10:00', '', 'Baru'],
  ]);
  SpreadsheetApp.flush();
  return lay.length + ' layanan, ' + rows.length + ' nota, dan 3 permintaan jemput contoh dibuat.';
}
