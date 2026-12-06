/**
 * Financial Planning Keluarga (Alam & Icha)
 * Backend Google Apps Script — database = Google Sheets.
 *
 * Konsep:
 *  - BERANGKAS : pool pendapatan (Alam, Icha, Keluarga).
 *  - KANTONG   : "amplop" pengeluaran / tabungan, milik satu berangkas, target opsional.
 *  - MUTASI    : ledger pergerakan uang (setor, tarik, belanja).
 *
 * Saldo berangkas = alokasi pendapatan - setor ke kantong + tarik dari kantong - belanja langsung
 * Saldo kantong   = setor - tarik - belanja dari kantong
 */

var HEADERS = {
  Berangkas: ['id', 'nama', 'pemilik', 'warna'],
  Pendapatan: ['id', 'tanggal', 'jenis', 'keterangan', 'total',
    'pct_alam', 'pct_icha', 'pct_keluarga',
    'amt_alam', 'amt_icha', 'amt_keluarga', 'dicatat_oleh', 'dibuat'],
  Kantong: ['id', 'nama', 'berangkas', 'target', 'warna', 'status', 'dibuat'],
  Mutasi: ['id', 'tanggal', 'tipe', 'berangkas', 'kantong_id', 'jumlah',
    'kategori', 'catatan', 'dicatat_oleh', 'dibuat'],
  Pengaturan: ['tipe', 'nilai']
};

var BERANGKAS_IDS = ['alam', 'icha', 'keluarga'];
var TIPE_MUTASI = ['SETOR', 'TARIK', 'BELANJA', 'BELANJA_LANGSUNG'];

/* ============================ SETUP & ENTRY ============================ */

/** Jalankan SEKALI dari editor Apps Script (menu Run > setup). */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Script harus dibuat dari Spreadsheet (Extensions > Apps Script).');
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
        .setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    if (name === 'Pendapatan' || name === 'Mutasi') {
      sh.getRange(2, 2, sh.getMaxRows() - 1, 1).setNumberFormat('@'); // tanggal sbg teks
    }
  });
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  var b = ss.getSheetByName('Berangkas');
  if (b.getLastRow() < 2) {
    b.getRange(2, 1, 3, 4).setValues([
      ['alam', 'Berangkas Alam', 'Alam', '#2563eb'],
      ['icha', 'Berangkas Icha', 'Annisa (Icha)', '#db2777'],
      ['keluarga', 'Berangkas Keluarga', 'Keluarga', '#0f766e']
    ]);
  }
  var p = ss.getSheetByName('Pengaturan');
  if (p.getLastRow() < 2) {
    var rows = [];
    ['Gaji', 'Freelance', 'Dividen'].forEach(function (v) { rows.push(['jenis_pendapatan', v]); });
    ['Makan & Minum', 'Transportasi', 'Tagihan & Utilitas', 'Belanja Rumah Tangga', 'Kesehatan',
      'Pendidikan', 'Hiburan & Liburan', 'Cicilan', 'Sedekah & Zakat', 'Lainnya']
      .forEach(function (v) { rows.push(['kategori_pengeluaran', v]); });
    p.getRange(2, 1, rows.length, 2).setValues(rows);
  }
  SpreadsheetApp.flush();
  Logger.log('Setup selesai. Spreadsheet: ' + ss.getUrl());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Financial Planning Alam & Icha')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSS_() {
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw new Error('Belum setup. Jalankan fungsi setup() dari editor Apps Script.');
  return SpreadsheetApp.openById(id);
}

/* ============================ HELPERS ============================ */

function readAll_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var head = HEADERS[name];
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues();
  var tz = Session.getScriptTimeZone();
  return vals.filter(function (r) { return r[0] !== '' || name === 'Pengaturan'; }).map(function (r) {
    var o = {};
    head.forEach(function (h, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, h === 'dibuat' ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
      o[h] = v;
    });
    return o;
  });
}

function appendRow_(name, obj) {
  var sh = getSS_().getSheetByName(name);
  var row = HEADERS[name].map(function (h) { return obj[h] === undefined ? '' : obj[h]; });
  sh.appendRow(row);
}

function findRowIndex_(sh, id) {
  if (sh.getLastRow() < 2) return -1;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function uid_(prefix) {
  return prefix + '_' + Utilities.getUuid().replace(/-/g, '').substring(0, 10);
}

function nowIso_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
}

function user_() {
  var e = '';
  try { e = Session.getActiveUser().getEmail(); } catch (x) {}
  return e || '';
}

function num_(v) {
  var n = Number(v);
  return isFinite(n) ? n : 0;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) throw new Error('Format tanggal tidak valid.');
  return String(s);
}

/** Hitung saldo semua berangkas & kantong dari ledger (all-time). */
function computeBalances_(pendapatan, mutasi, kantong) {
  var bSaldo = { alam: 0, icha: 0, keluarga: 0 };
  var kSaldo = {};
  var kMap = {};
  kantong.forEach(function (k) { kMap[k.id] = k; kSaldo[k.id] = 0; });

  pendapatan.forEach(function (p) {
    bSaldo.alam += num_(p.amt_alam);
    bSaldo.icha += num_(p.amt_icha);
    bSaldo.keluarga += num_(p.amt_keluarga);
  });
  mutasi.forEach(function (m) {
    var j = num_(m.jumlah);
    var b = m.berangkas;
    switch (m.tipe) {
      case 'SETOR': bSaldo[b] -= j; kSaldo[m.kantong_id] = (kSaldo[m.kantong_id] || 0) + j; break;
      case 'TARIK': bSaldo[b] += j; kSaldo[m.kantong_id] = (kSaldo[m.kantong_id] || 0) - j; break;
      case 'BELANJA': kSaldo[m.kantong_id] = (kSaldo[m.kantong_id] || 0) - j; break;
      case 'BELANJA_LANGSUNG': bSaldo[b] -= j; break;
    }
  });
  return { berangkas: bSaldo, kantong: kSaldo, kantongMap: kMap };
}

/* ============================ READ API ============================ */

function getBootstrap() {
  var pengaturan = readAll_('Pengaturan');
  return {
    user: user_(),
    berangkas: readAll_('Berangkas'),
    jenisPendapatan: pengaturan.filter(function (x) { return x.tipe === 'jenis_pendapatan'; }).map(function (x) { return x.nilai; }),
    kategoriPengeluaran: pengaturan.filter(function (x) { return x.tipe === 'kategori_pengeluaran'; }).map(function (x) { return x.nilai; }),
    spreadsheetUrl: getSS_().getUrl()
  };
}

/**
 * f = { from:'yyyy-MM-dd'|'', to:'yyyy-MM-dd'|'', berangkas:'all'|id, jenis:'all'|string }
 */
function getDashboard(f) {
  f = f || {};
  var pend = readAll_('Pendapatan');
  var mut = readAll_('Mutasi');
  var kant = readAll_('Kantong');
  var bal = computeBalances_(pend, mut, kant);
  var bf = f.berangkas && f.berangkas !== 'all' ? f.berangkas : null;

  function inRange(d) { return (!f.from || d >= f.from) && (!f.to || d <= f.to); }
  function amtFor(p) {
    return bf ? num_(p['amt_' + bf]) : num_(p.amt_alam) + num_(p.amt_icha) + num_(p.amt_keluarga);
  }

  // --- pendapatan terfilter
  var pendF = pend.filter(function (p) {
    return inRange(p.tanggal) && (!f.jenis || f.jenis === 'all' || p.jenis === f.jenis) && amtFor(p) > 0;
  });
  var totalIncome = 0, incomeByJenis = {}, perMonth = {};
  pendF.forEach(function (p) {
    var a = amtFor(p);
    totalIncome += a;
    incomeByJenis[p.jenis] = (incomeByJenis[p.jenis] || 0) + a;
    var m = p.tanggal.substring(0, 7);
    perMonth[m] = perMonth[m] || { income: 0, expense: 0, saving: 0 };
    perMonth[m].income += a;
  });

  // --- mutasi terfilter
  var mutF = mut.filter(function (m) { return inRange(m.tanggal) && (!bf || m.berangkas === bf); });
  var totalExpense = 0, totalSaving = 0, expenseByKat = {}, expenseByBerangkas = { alam: 0, icha: 0, keluarga: 0 };
  mutF.forEach(function (m) {
    var j = num_(m.jumlah);
    var mo = m.tanggal.substring(0, 7);
    perMonth[mo] = perMonth[mo] || { income: 0, expense: 0, saving: 0 };
    if (m.tipe === 'BELANJA' || m.tipe === 'BELANJA_LANGSUNG') {
      totalExpense += j;
      perMonth[mo].expense += j;
      var kat = m.kategori || 'Lainnya';
      expenseByKat[kat] = (expenseByKat[kat] || 0) + j;
      expenseByBerangkas[m.berangkas] = (expenseByBerangkas[m.berangkas] || 0) + j;
    } else if (m.tipe === 'SETOR') { totalSaving += j; perMonth[mo].saving += j; }
    else if (m.tipe === 'TARIK') { totalSaving -= j; perMonth[mo].saving -= j; }
  });

  // --- kartu berangkas (saldo all-time, aliran sesuai periode)
  var berangkasCards = BERANGKAS_IDS.map(function (id) {
    var kantongTotal = 0;
    kant.forEach(function (k) { if (k.berangkas === id && k.status !== 'arsip') kantongTotal += bal.kantong[k.id] || 0; });
    var inc = 0;
    pend.forEach(function (p) { if (inRange(p.tanggal) && (!f.jenis || f.jenis === 'all' || p.jenis === f.jenis)) inc += num_(p['amt_' + id]); });
    return {
      id: id, saldoBebas: bal.berangkas[id], saldoKantong: kantongTotal,
      totalSaldo: bal.berangkas[id] + kantongTotal,
      pendapatanPeriode: inc, pengeluaranPeriode: expenseByBerangkas[id] || 0
    };
  });

  // --- kantong
  var kantongList = kant.filter(function (k) { return k.status !== 'arsip' && (!bf || k.berangkas === bf); })
    .map(function (k) {
      var saldo = bal.kantong[k.id] || 0, t = num_(k.target);
      return {
        id: k.id, nama: k.nama, berangkas: k.berangkas, target: t, warna: k.warna, saldo: saldo,
        progress: t > 0 ? Math.min(100, Math.round(saldo / t * 1000) / 10) : null
      };
    });

  // --- aktivitas terbaru (gabungan)
  var feed = [];
  pend.forEach(function (p) {
    if (inRange(p.tanggal) && (!f.jenis || f.jenis === 'all' || p.jenis === f.jenis) && amtFor(p) > 0) {
      feed.push({ kind: 'PENDAPATAN', id: p.id, tanggal: p.tanggal, judul: p.jenis + (p.keterangan ? ' — ' + p.keterangan : ''),
        jumlah: amtFor(p), total: num_(p.total), alokasi: { alam: num_(p.amt_alam), icha: num_(p.amt_icha), keluarga: num_(p.amt_keluarga) },
        oleh: p.dicatat_oleh, dibuat: p.dibuat });
    }
  });
  if (!f.jenis || f.jenis === 'all') {
    mutF.forEach(function (m) {
      var k = bal.kantongMap[m.kantong_id];
      feed.push({ kind: m.tipe, id: m.id, tanggal: m.tanggal, berangkas: m.berangkas, kantong: k ? k.nama : '',
        kategori: m.kategori, catatan: m.catatan, jumlah: num_(m.jumlah), oleh: m.dicatat_oleh, dibuat: m.dibuat });
    });
  }
  feed.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : a.tanggal > b.tanggal ? -1 : (a.dibuat < b.dibuat ? 1 : -1); });

  var months = Object.keys(perMonth).sort();
  return {
    summary: {
      pendapatan: totalIncome, pengeluaran: totalExpense, ditabung: totalSaving,
      selisih: totalIncome - totalExpense,
      savingRate: totalIncome > 0 ? Math.round((totalIncome - totalExpense) / totalIncome * 1000) / 10 : null,
      saldoBebas: bf ? bal.berangkas[bf] : bal.berangkas.alam + bal.berangkas.icha + bal.berangkas.keluarga,
      saldoKantong: kantongList.reduce(function (s, k) { return s + k.saldo; }, 0)
    },
    berangkas: berangkasCards,
    kantong: kantongList,
    bulanan: months.map(function (m) { return { bulan: m, pendapatan: perMonth[m].income, pengeluaran: perMonth[m].expense, ditabung: perMonth[m].saving }; }),
    pendapatanPerJenis: incomeByJenis,
    pengeluaranPerKategori: expenseByKat,
    aktivitas: feed.slice(0, f.limit || 200)
  };
}

function getKantongAll() {
  var kant = readAll_('Kantong');
  var bal = computeBalances_(readAll_('Pendapatan'), readAll_('Mutasi'), kant);
  return kant.map(function (k) {
    return { id: k.id, nama: k.nama, berangkas: k.berangkas, target: num_(k.target), warna: k.warna, status: k.status, saldo: bal.kantong[k.id] || 0 };
  });
}

/* ============================ WRITE API ============================ */

/**
 * p = { tanggal, jenis, keterangan, total, pct:{alam,icha,keluarga} }  (pct dalam %, total harus 100)
 */
function addPendapatan(p) {
  return withLock_(function () {
    var total = Math.round(num_(p.total));
    if (total <= 0) throw new Error('Total pendapatan harus lebih dari 0.');
    if (!p.jenis) throw new Error('Jenis pendapatan wajib diisi.');
    var pct = p.pct || {};
    var pa = num_(pct.alam), pi = num_(pct.icha), pk = num_(pct.keluarga);
    if (pa < 0 || pi < 0 || pk < 0) throw new Error('Persentase tidak boleh negatif.');
    if (Math.abs(pa + pi + pk - 100) > 0.001) throw new Error('Total persentase harus tepat 100%.');
    var aa = Math.round(total * pa / 100), ai = Math.round(total * pi / 100);
    var ak = total - aa - ai; // sisa pembulatan ke berangkas terakhir
    var row = {
      id: uid_('inc'), tanggal: validDate_(p.tanggal), jenis: p.jenis, keterangan: String(p.keterangan || '').substring(0, 200),
      total: total, pct_alam: pa, pct_icha: pi, pct_keluarga: pk,
      amt_alam: aa, amt_icha: ai, amt_keluarga: ak, dicatat_oleh: user_(), dibuat: nowIso_()
    };
    appendRow_('Pendapatan', row);
    return row;
  });
}

function deletePendapatan(id) {
  return withLock_(function () {
    var sh = getSS_().getSheetByName('Pendapatan');
    var idx = findRowIndex_(sh, id);
    if (idx < 0) throw new Error('Data tidak ditemukan.');
    var pend = readAll_('Pendapatan').filter(function (x) { return x.id !== id; });
    var bal = computeBalances_(pend, readAll_('Mutasi'), readAll_('Kantong'));
    BERANGKAS_IDS.forEach(function (b) {
      if (bal.berangkas[b] < 0) throw new Error('Tidak bisa dihapus: saldo berangkas ' + b + ' akan menjadi negatif (dana sudah dipakai).');
    });
    sh.deleteRow(idx);
    return true;
  });
}

/** k = { nama, berangkas, target?, warna? } */
function addKantong(k) {
  return withLock_(function () {
    if (!k.nama || !String(k.nama).trim()) throw new Error('Nama kantong wajib diisi.');
    if (BERANGKAS_IDS.indexOf(k.berangkas) < 0) throw new Error('Berangkas tidak valid.');
    var t = k.target === '' || k.target == null ? '' : Math.round(num_(k.target));
    if (t !== '' && t < 0) throw new Error('Target tidak boleh negatif.');
    var row = { id: uid_('kt'), nama: String(k.nama).trim().substring(0, 60), berangkas: k.berangkas,
      target: t === 0 ? '' : t, warna: k.warna || '#0f766e', status: 'aktif', dibuat: nowIso_() };
    appendRow_('Kantong', row);
    return row;
  });
}

function updateKantong(k) {
  return withLock_(function () {
    var sh = getSS_().getSheetByName('Kantong');
    var idx = findRowIndex_(sh, k.id);
    if (idx < 0) throw new Error('Kantong tidak ditemukan.');
    var t = k.target === '' || k.target == null ? '' : Math.round(num_(k.target));
    sh.getRange(idx, 2).setValue(String(k.nama).trim().substring(0, 60));
    sh.getRange(idx, 4).setValue(t === 0 ? '' : t);
    sh.getRange(idx, 5).setValue(k.warna || '#0f766e');
    return true;
  });
}

/** Arsipkan kantong: hanya jika saldo 0 (tarik dulu ke berangkas). */
function archiveKantong(id) {
  return withLock_(function () {
    var kant = readAll_('Kantong');
    var bal = computeBalances_(readAll_('Pendapatan'), readAll_('Mutasi'), kant);
    if (Math.abs(bal.kantong[id] || 0) > 0) throw new Error('Saldo kantong masih ada. Tarik dulu ke berangkas sebelum diarsipkan.');
    var sh = getSS_().getSheetByName('Kantong');
    var idx = findRowIndex_(sh, id);
    if (idx < 0) throw new Error('Kantong tidak ditemukan.');
    sh.getRange(idx, 6).setValue('arsip');
    return true;
  });
}

/**
 * m = { tanggal, tipe: SETOR|TARIK|BELANJA|BELANJA_LANGSUNG, berangkas, kantong_id?, jumlah, kategori?, catatan? }
 */
function addMutasi(m) {
  return withLock_(function () {
    if (TIPE_MUTASI.indexOf(m.tipe) < 0) throw new Error('Tipe transaksi tidak valid.');
    var jumlah = Math.round(num_(m.jumlah));
    if (jumlah <= 0) throw new Error('Jumlah harus lebih dari 0.');
    var kant = readAll_('Kantong');
    var bal = computeBalances_(readAll_('Pendapatan'), readAll_('Mutasi'), kant);
    var berangkas = m.berangkas;
    var kId = m.kantong_id || '';

    if (m.tipe !== 'BELANJA_LANGSUNG') {
      var k = bal.kantongMap[kId];
      if (!k || k.status === 'arsip') throw new Error('Kantong tidak ditemukan.');
      berangkas = k.berangkas; // berangkas ikut pemilik kantong
    } else {
      kId = '';
    }
    if (BERANGKAS_IDS.indexOf(berangkas) < 0) throw new Error('Berangkas tidak valid.');

    if ((m.tipe === 'SETOR' || m.tipe === 'BELANJA_LANGSUNG') && jumlah > bal.berangkas[berangkas])
      throw new Error('Saldo berangkas tidak cukup (tersedia ' + bal.berangkas[berangkas] + ').');
    if ((m.tipe === 'TARIK' || m.tipe === 'BELANJA') && jumlah > (bal.kantong[kId] || 0))
      throw new Error('Saldo kantong tidak cukup (tersedia ' + (bal.kantong[kId] || 0) + ').');

    var row = {
      id: uid_('mt'), tanggal: validDate_(m.tanggal), tipe: m.tipe, berangkas: berangkas, kantong_id: kId, jumlah: jumlah,
      kategori: (m.tipe === 'BELANJA' || m.tipe === 'BELANJA_LANGSUNG') ? (m.kategori || 'Lainnya') : '',
      catatan: String(m.catatan || '').substring(0, 200), dicatat_oleh: user_(), dibuat: nowIso_()
    };
    appendRow_('Mutasi', row);
    return row;
  });
}

function deleteMutasi(id) {
  return withLock_(function () {
    var sh = getSS_().getSheetByName('Mutasi');
    var idx = findRowIndex_(sh, id);
    if (idx < 0) throw new Error('Data tidak ditemukan.');
    var mut = readAll_('Mutasi').filter(function (x) { return x.id !== id; });
    var kant = readAll_('Kantong');
    var bal = computeBalances_(readAll_('Pendapatan'), mut, kant);
    BERANGKAS_IDS.forEach(function (b) {
      if (bal.berangkas[b] < 0) throw new Error('Tidak bisa dihapus: saldo berangkas akan menjadi negatif.');
    });
    Object.keys(bal.kantong).forEach(function (k) {
      if (bal.kantong[k] < 0) throw new Error('Tidak bisa dihapus: saldo kantong akan menjadi negatif.');
    });
    sh.deleteRow(idx);
    return true;
  });
}
