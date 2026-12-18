/**
 * MSNS ANGKRINGAN — Kasir (POS) + Stok + Laporan
 * Google Apps Script + Spreadsheet
 *
 * Halaman: Kasir · Stok (input manual) · Pendapatan (harian/mingguan/bulanan) · Laporan Stok
 *
 * PERTAMA KALI:
 *   - Spreadsheet baru  : jalankan setup()
 *   - Sudah pakai versi lama (Modul 1): jalankan pasangMenuAngkringan()
 *     (mengganti isi sheet Menu & Kategori dengan menu angkringan, stok awal 0)
 * Lalu Deploy > Manage deployments > Edit > New version.
 */

const CONFIG = {
  SPREADSHEET_ID: '',        // kosongkan jika script dibuat dari Extensions > Apps Script di spreadsheet
  TZ: 'Asia/Jakarta',
  SESSION_SECONDS: 21600,    // 6 jam
  MAX_LOGIN_FAIL: 5,
  LOCK_SECONDS: 300,
  DEFAULT_STOK_MIN: 5
};

const SH = {
  MENU: 'Menu', KATEGORI: 'Kategori', TRX: 'Transaksi', DETAIL: 'Transaksi_Detail',
  STOK_LOG: 'Stok_Log', USER: 'User', SETTING: 'Setting'
};

const HEADERS = {
  Menu: ['ID', 'Nama', 'Kategori', 'Harga', 'HPP', 'Stok', 'Stok_Min', 'Tersedia', 'Foto'],
  Kategori: ['Kategori', 'Urutan', 'Ikon'],
  Transaksi: ['No_Invoice', 'Tanggal', 'Jam', 'Timestamp', 'Kasir', 'Subtotal', 'Diskon', 'Pajak', 'Service',
              'Total', 'Metode_Bayar', 'Dibayar', 'Kembalian', 'Catatan', 'Status'],
  Transaksi_Detail: ['No_Invoice', 'Tanggal', 'Menu_ID', 'Nama_Menu', 'Kategori', 'Harga', 'Qty', 'Subtotal', 'HPP', 'Catatan'],
  Stok_Log: ['Timestamp', 'Tanggal', 'Jam', 'Menu_ID', 'Nama_Menu', 'Tipe', 'Qty', 'Stok_Awal', 'Stok_Akhir',
             'Keterangan', 'User', 'Ref'],
  User: ['Username', 'Nama', 'PIN', 'Role', 'Aktif'],
  Setting: ['Key', 'Value']
};

const MENU_ANGKRINGAN = [
  // ID, Nama, Kategori, Harga
  ['S01', 'Sosis Jumbo', 'Sosis', 10000],
  ['S02', 'Sosis Mini', 'Sosis', 5000],
  ['S03', 'Sosis Sapi', 'Sosis', 3000],
  ['S04', 'Sosis Bintang', 'Sosis', 3000],
  ['O01', 'Dumpling Keju', 'Olahan', 5000],
  ['O02', 'Dumpling Ayam', 'Olahan', 5000],
  ['O03', 'Odeng', 'Olahan', 3000],
  ['O04', 'Cikua', 'Olahan', 3000],
  ['O05', 'Scalop', 'Olahan', 3000],
  ['O06', 'Twister', 'Olahan', 3000],
  ['O07', 'Pentol', 'Olahan', 3000],
  ['O08', 'Otak-Otak', 'Olahan', 3000],
  ['O09', 'Udang', 'Olahan', 3000],
  ['T01', 'Usus', 'Sate', 4000],
  ['T02', 'Kulit', 'Sate', 4000],
  ['T03', 'Ceker', 'Sate', 4000],
  ['T04', 'Telur Puyuh', 'Sate', 4000],
  ['M01', 'Nasi Bakar', 'Makanan', 15000],
  ['M02', 'Gultik', 'Makanan', 15000]
];
const KATEGORI_ANGKRINGAN = [['Sosis', 1, '🌭'], ['Olahan', 2, '🍢'], ['Sate', 3, '🍗'], ['Makanan', 4, '🍚']];

/* ============================ WEB APP ============================ */

function doGet() {
  let title = 'MSNS ANGKRINGAN';
  try { title = getSettingMap_().NAMA_TOKO || title; } catch (e) {}
  const out = HtmlService.createHtmlOutputFromFile('index')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
  // Ikon tab browser (favicon): isi Setting LOGO_URL dengan link gambar .png yang bisa diakses publik
  try {
    const logo = String(getSettingMap_().LOGO_URL || '').trim();
    if (/^https:\/\/.+\.(png|ico|jpg|jpeg|gif)(\?.*)?$/i.test(logo)) out.setFaviconUrl(logo);
  } catch (e) {}
  return out;
}

/* ============================ SETUP ============================ */

/** Spreadsheet baru: buat semua sheet + menu angkringan + akun contoh. */
function setup() {
  ensureStructure_();
  seed_(SH.KATEGORI, KATEGORI_ANGKRINGAN);
  seed_(SH.MENU, menuRows_());
  seed_(SH.USER, [['admin', 'Administrator', '1234', 'Admin', true], ['kasir1', 'Kasir 1', '1111', 'Kasir', true]]);
  seed_(SH.SETTING, [
    ['NAMA_TOKO', 'MSNS ANGKRINGAN'], ['ALAMAT', 'Jl. Contoh No. 1'], ['TELEPON', '0812-0000-0000'],
    ['PAJAK_PERSEN', 0], ['SERVICE_PERSEN', 0], ['METODE_BAYAR', 'Tunai,QRIS'],
    ['FOOTER_STRUK', 'Terima kasih, ditunggu kembali!'], ['LEBAR_STRUK_MM', 58], ['LOGO_URL', '']
  ]);
  formatSheets_();
  Logger.log('Setup selesai.');
}

/** Sudah pakai versi lama: ganti Menu & Kategori dengan menu angkringan (stok awal 0). */
function pasangMenuAngkringan() {
  ensureStructure_();
  const ss = ss_();
  [SH.MENU, SH.KATEGORI].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  });
  writeByHeader_(SH.KATEGORI, KATEGORI_ANGKRINGAN.map(function (k) { return { Kategori: k[0], Urutan: k[1], Ikon: k[2] }; }));
  writeByHeader_(SH.MENU, MENU_ANGKRINGAN.map(function (m) {
    return { ID: m[0], Nama: m[1], Kategori: m[2], Harga: m[3], HPP: 0, Stok: 0, Stok_Min: CONFIG.DEFAULT_STOK_MIN, Tersedia: true, Foto: '' };
  }));
  setSetting_('NAMA_TOKO', 'MSNS ANGKRINGAN');
  setSetting_('PAJAK_PERSEN', 0);
  setSetting_('SERVICE_PERSEN', 0);
  setSetting_('METODE_BAYAR', 'Tunai,QRIS');
  setSetting_('FOOTER_STRUK', 'Terima kasih, ditunggu kembali!');
  if (!('LOGO_URL' in getSettingMap_())) setSetting_('LOGO_URL', '');
  formatSheets_();
  Logger.log('Menu angkringan terpasang. Isi stok lewat halaman Stok di aplikasi.');
}

function menuRows_() {
  // urutan sesuai HEADERS.Menu
  return MENU_ANGKRINGAN.map(function (m) { return [m[0], m[1], m[2], m[3], 0, 0, CONFIG.DEFAULT_STOK_MIN, true, '']; });
}

function ensureStructure_() {
  const ss = ss_();
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    } else {
      // tambahkan kolom yang belum ada (migrasi dari versi lama)
      const cur = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
      HEADERS[name].forEach(function (h) {
        if (cur.indexOf(h) < 0) { sh.getRange(1, cur.length + 1).setValue(h); cur.push(h); }
      });
    }
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#1c120c').setFontColor('#fbbf24');
    sh.setFrozenRows(1);
  });
}

function formatSheets_() {
  const ss = ss_();
  ss.getSheetByName(SH.TRX).getRange('B:C').setNumberFormat('@');
  ss.getSheetByName(SH.DETAIL).getRange('B:B').setNumberFormat('@');
  ss.getSheetByName(SH.STOK_LOG).getRange('B:C').setNumberFormat('@');
  ss.getSheetByName(SH.USER).getRange('C:C').setNumberFormat('@');
  const cb = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  const m = ss.getSheetByName(SH.MENU);
  const tCol = headerIndex_(m)['Tersedia'];
  if (tCol !== undefined) m.getRange(2, tCol + 1, 500, 1).setDataValidation(cb);
  ss.getSheetByName(SH.USER).getRange('E2:E200').setDataValidation(cb);
}

function seed_(name, rows) {
  const sh = ss_().getSheetByName(name);
  if (sh.getLastRow() > 1 || !rows.length) return;
  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function writeByHeader_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name);
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const rows = objs.map(function (o) { return h.map(function (k) { return o[k] === undefined ? '' : o[k]; }); });
  sh.getRange(2, 1, rows.length, h.length).setValues(rows);
}

function setSetting_(key, val) {
  const sh = sheet_(SH.SETTING);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(val); return; }
  }
  sh.appendRow([key, val]);
}

/* ============================ AUTH ============================ */

function getPublicInfo() {
  try { return { namaToko: getSettingMap_().NAMA_TOKO || 'MSNS ANGKRINGAN' }; }
  catch (e) { return { namaToko: 'MSNS ANGKRINGAN' }; }
}

function login(username, pin) {
  username = String(username || '').trim().toLowerCase();
  pin = String(pin || '').trim();
  if (!username || !pin) throw new Error('Username dan PIN wajib diisi.');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + username;
  const fails = Number(cache.get(failKey)) || 0;
  if (fails >= CONFIG.MAX_LOGIN_FAIL) throw new Error('Terlalu banyak percobaan. Coba lagi dalam 5 menit.');

  const u = readObjects_(SH.USER).find(function (x) { return String(x.Username).trim().toLowerCase() === username; });
  if (!u || String(u.PIN).trim() !== pin || !toBool_(u.Aktif)) {
    cache.put(failKey, String(fails + 1), CONFIG.LOCK_SECONDS);
    throw new Error('Username atau PIN salah.');
  }
  cache.remove(failKey);

  const token = Utilities.getUuid();
  const role = String(u.Role || 'Kasir').trim().toLowerCase() === 'admin' ? 'Admin' : 'Kasir';
  const user = { username: String(u.Username), nama: String(u.Nama || u.Username), role: role };
  cache.put('sess_' + token, JSON.stringify(user), CONFIG.SESSION_SECONDS);
  return { token: token, user: user };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

function session_(token) {
  const raw = token ? CacheService.getScriptCache().get('sess_' + token) : null;
  if (!raw) throw new Error('SESSION_EXPIRED');
  return JSON.parse(raw);
}

function admin_(token) {
  const u = session_(token);
  if (u.role !== 'Admin') throw new Error('Hanya Admin yang dapat mengakses fitur ini.');
  return u;
}

/* ============================ KASIR ============================ */

function getInitData(token) {
  const user = session_(token);
  const s = getSettingMap_();
  const kategori = readObjects_(SH.KATEGORI)
    .sort(function (a, b) { return (Number(a.Urutan) || 99) - (Number(b.Urutan) || 99); })
    .map(function (k) { return { nama: String(k.Kategori), ikon: String(k.Ikon || '') }; })
    .filter(function (k) { return k.nama; });

  return {
    user: user,
    setting: {
      namaToko: s.NAMA_TOKO || 'MSNS ANGKRINGAN', alamat: s.ALAMAT || '', telepon: s.TELEPON || '',
      pajak: Number(s.PAJAK_PERSEN) || 0, service: Number(s.SERVICE_PERSEN) || 0,
      metode: parseMetode_(s), footer: s.FOOTER_STRUK || '', lebarStruk: Number(s.LEBAR_STRUK_MM) || 58
    },
    kategori: kategori,
    menu: menuForClient_(),
    ringkasan: todaySummary_(),
    today: today_()
  };
}

/** Menu + stok terkini (HPP tidak dikirim ke browser). */
function getMenu(token) {
  session_(token);
  return menuForClient_();
}

function menuForClient_() {
  return readObjects_(SH.MENU).map(function (m) {
    return {
      id: String(m.ID), nama: String(m.Nama), kategori: String(m.Kategori), harga: Number(m.Harga) || 0,
      stok: Number(m.Stok) || 0, stokMin: m.Stok_Min === '' ? CONFIG.DEFAULT_STOK_MIN : Number(m.Stok_Min) || 0,
      aktif: toBool_(m.Tersedia, true), foto: String(m.Foto || '')
    };
  }).filter(function (m) { return m.id && m.nama; });
}

/**
 * Simpan transaksi + potong stok. Harga, total, dan stok dicek ulang di server.
 * payload: { items:[{id, qty, catatan}], diskonTipe, diskonNilai, metode, dibayar, catatan }
 */
function saveTransaction(token, p) {
  const user = session_(token);
  if (!p || !Array.isArray(p.items) || !p.items.length) throw new Error('Keranjang masih kosong.');
  const s = getSettingMap_();
  const metode = String(p.metode || '');
  if (parseMetode_(s).indexOf(metode) < 0) throw new Error('Metode bayar tidak valid.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const M = loadMenuTable_();

    // gabungkan item dengan ID sama
    const want = {};
    p.items.forEach(function (it) {
      const id = String(it.id);
      const q = Math.floor(Number(it.qty));
      if (!(q > 0 && q <= 999)) throw new Error('Jumlah item tidak valid.');
      if (!want[id]) want[id] = { qty: 0, catatan: [] };
      want[id].qty += q;
      if (it.catatan) want[id].catatan.push(String(it.catatan).slice(0, 100));
    });

    const lines = Object.keys(want).map(function (id) {
      const r = M.byId[id];
      if (!r) throw new Error('Menu ' + id + ' tidak ditemukan.');
      const m = r.obj;
      if (!toBool_(m.Tersedia, true)) throw new Error(m.Nama + ' sedang tidak dijual.');
      const stok = Number(m.Stok) || 0;
      if (want[id].qty > stok) throw new Error('Stok ' + m.Nama + ' tidak cukup (sisa ' + stok + ').');
      const harga = Number(m.Harga) || 0;
      return {
        id: id, nama: String(m.Nama), kategori: String(m.Kategori), harga: harga, qty: want[id].qty,
        subtotal: harga * want[id].qty, hpp: (Number(m.HPP) || 0) * want[id].qty,
        catatan: want[id].catatan.join('; '), stokAwal: stok, stokAkhir: stok - want[id].qty
      };
    });

    const subtotal = lines.reduce(function (a, l) { return a + l.subtotal; }, 0);
    const c = calc_(subtotal, p.diskonTipe, Number(p.diskonNilai) || 0, Number(s.PAJAK_PERSEN) || 0, Number(s.SERVICE_PERSEN) || 0);
    let dibayar = Math.round(Number(p.dibayar) || 0);
    if (metode === 'Tunai') { if (dibayar < c.total) throw new Error('Uang yang diterima kurang dari total.'); }
    else dibayar = c.total;
    const kembalian = dibayar - c.total;
    const catatan = String(p.catatan || '').slice(0, 200);

    const now = new Date();
    const tgl = Utilities.formatDate(now, CONFIG.TZ, 'yyyy-MM-dd');
    const jam = Utilities.formatDate(now, CONFIG.TZ, 'HH:mm:ss');
    const ymd = tgl.replace(/-/g, '');
    const props = PropertiesService.getScriptProperties();
    const seq = (Number(props.getProperty('INV_' + ymd)) || 0) + 1;
    props.setProperty('INV_' + ymd, String(seq));
    const inv = 'INV-' + ymd + '-' + ('000' + seq).slice(-4);

    appendRows_(SH.TRX, [[inv, tgl, jam, now, user.nama, c.subtotal, c.diskon, c.pajak, c.service, c.total,
                          metode, dibayar, kembalian, catatan, 'SELESAI']]);
    appendRows_(SH.DETAIL, lines.map(function (l) {
      return [inv, tgl, l.id, l.nama, l.kategori, l.harga, l.qty, l.subtotal, l.hpp, l.catatan];
    }));

    // potong stok + catat mutasi
    lines.forEach(function (l) { M.stokCol[M.byId[l.id].row] = [l.stokAkhir]; });
    M.writeStok();
    appendRows_(SH.STOK_LOG, lines.map(function (l) {
      return [now, tgl, jam, l.id, l.nama, 'PENJUALAN', -l.qty, l.stokAwal, l.stokAkhir, '', user.nama, inv];
    }));
    SpreadsheetApp.flush();

    const stokBaru = {};
    lines.forEach(function (l) { stokBaru[l.id] = l.stokAkhir; });
    return {
      invoice: inv, tanggal: tgl, jam: jam, kasir: user.nama,
      items: lines.map(function (l) { return { id: l.id, nama: l.nama, harga: l.harga, qty: l.qty, subtotal: l.subtotal, catatan: l.catatan }; }),
      subtotal: c.subtotal, diskon: c.diskon, service: c.service, pajak: c.pajak, total: c.total,
      metode: metode, dibayar: dibayar, kembalian: kembalian, catatan: catatan,
      stokBaru: stokBaru, ringkasan: todaySummary_()
    };
  } finally {
    lock.releaseLock();
  }
}

function getTodayTransactions(token) {
  session_(token);
  const today = today_();
  const trx = tailRows_(SH.TRX, 3000).filter(function (r) { return fmt_(r[1], 'yyyy-MM-dd') === today; });
  const det = tailRows_(SH.DETAIL, 15000).filter(function (r) { return fmt_(r[1], 'yyyy-MM-dd') === today; });
  const byInv = {};
  det.forEach(function (r) {
    const k = String(r[0]);
    (byInv[k] = byInv[k] || []).push({ id: String(r[2]), nama: String(r[3]), harga: Number(r[5]) || 0,
      qty: Number(r[6]) || 0, subtotal: Number(r[7]) || 0, catatan: String(r[9] || '') });
  });
  const list = trx.reverse().slice(0, 200).map(function (r) {
    const t = trxObj_(r);
    t.items = byInv[t.invoice] || [];
    return t;
  });
  return { transaksi: list, ringkasan: todaySummary_() };
}

/* ============================ STOK ============================ */

/**
 * Input stok manual.
 * p: { tipe:'MASUK'|'KELUAR'|'OPNAME', items:[{id, qty}], ket }
 *   MASUK  : stok bertambah qty (semua user)
 *   KELUAR : stok berkurang qty, mis. rusak/basi (Admin)
 *   OPNAME : stok diset sama dengan qty hasil hitung fisik (Admin)
 */
function saveStock(token, p) {
  const user = session_(token);
  const tipe = String(p && p.tipe || '');
  if (['MASUK', 'KELUAR', 'OPNAME'].indexOf(tipe) < 0) throw new Error('Jenis input stok tidak valid.');
  if (tipe !== 'MASUK' && user.role !== 'Admin') throw new Error('Barang keluar & stok opname hanya untuk Admin.');
  const items = (p.items || []).filter(function (it) { return it && it.qty !== '' && it.qty !== null && it.qty !== undefined; });
  if (!items.length) throw new Error('Belum ada jumlah stok yang diisi.');
  const ket = String(p.ket || '').slice(0, 150);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const M = loadMenuTable_();
    const now = new Date();
    const tgl = Utilities.formatDate(now, CONFIG.TZ, 'yyyy-MM-dd');
    const jam = Utilities.formatDate(now, CONFIG.TZ, 'HH:mm:ss');
    const logs = [];

    items.forEach(function (it) {
      const r = M.byId[String(it.id)];
      if (!r) throw new Error('Menu ' + it.id + ' tidak ditemukan.');
      const q = Math.floor(Number(it.qty));
      if (!(q >= 0 && q <= 100000)) throw new Error('Jumlah untuk ' + r.obj.Nama + ' tidak valid.');
      const awal = Number(M.stokCol[r.row][0]) || 0;
      let akhir;
      if (tipe === 'MASUK') { if (q === 0) return; akhir = awal + q; }
      else if (tipe === 'KELUAR') {
        if (q === 0) return;
        if (q > awal) throw new Error('Stok ' + r.obj.Nama + ' hanya ' + awal + ', tidak bisa dikurangi ' + q + '.');
        akhir = awal - q;
      } else { if (q === awal) return; akhir = q; }
      M.stokCol[r.row] = [akhir];
      logs.push([now, tgl, jam, String(r.obj.ID), String(r.obj.Nama), tipe, akhir - awal, awal, akhir, ket, user.nama, '']);
    });

    if (!logs.length) throw new Error('Tidak ada perubahan stok.');
    M.writeStok();
    appendRows_(SH.STOK_LOG, logs);
    SpreadsheetApp.flush();
    return { jumlah: logs.length, menu: menuForClient_() };
  } finally {
    lock.releaseLock();
  }
}

/** Laporan stok untuk rentang tanggal (yyyy-MM-dd). */
function getStockReport(token, from, to) {
  admin_(token);
  const today = today_();
  from = validYmd_(from) || today;
  to = validYmd_(to) || today;
  if (from > to) { const t = from; from = to; to = t; }

  const menu = readObjects_(SH.MENU).filter(function (m) { return m.ID && m.Nama; });
  const logRows = dataRows_(SH.STOK_LOG); // urut kronologis
  const agg = {};
  menu.forEach(function (m) {
    agg[String(m.ID)] = { masuk: 0, terjual: 0, keluar: 0, opname: 0, firstIn: null, lastIn: null, lastBefore: null, firstAfter: null };
  });
  const logList = [];

  logRows.forEach(function (r) {
    const id = String(r[3]);
    const a = agg[id];
    const d = fmt_(r[1], 'yyyy-MM-dd');
    if (!a) return;
    const tipe = String(r[5]), qty = Number(r[6]) || 0, awal = Number(r[7]) || 0, akhir = Number(r[8]) || 0;
    if (d < from) { a.lastBefore = akhir; return; }
    if (d > to) { if (a.firstAfter === null) a.firstAfter = awal; return; }
    if (a.firstIn === null) a.firstIn = awal;
    a.lastIn = akhir;
    if (tipe === 'MASUK') a.masuk += qty;
    else if (tipe === 'PENJUALAN') a.terjual += -qty;
    else if (tipe === 'KELUAR') a.keluar += -qty;
    else if (tipe === 'OPNAME') a.opname += qty;
    logList.push({ tanggal: d, jam: fmt_(r[2], 'HH:mm:ss'), id: id, nama: String(r[4]), tipe: tipe, qty: qty,
                   awal: awal, akhir: akhir, ket: String(r[9] || ''), user: String(r[10] || ''), ref: String(r[11] || '') });
  });

  let habis = 0, menipis = 0, totalTerjual = 0, totalMasuk = 0, nilaiTerjual = 0, nilaiStok = 0;
  const items = menu.map(function (m) {
    const id = String(m.ID), a = agg[id];
    const stok = Number(m.Stok) || 0;
    const min = m.Stok_Min === '' ? CONFIG.DEFAULT_STOK_MIN : Number(m.Stok_Min) || 0;
    const harga = Number(m.Harga) || 0;
    const awal = a.firstIn !== null ? a.firstIn : (a.lastBefore !== null ? a.lastBefore : (a.firstAfter !== null ? a.firstAfter : stok));
    const akhir = a.lastIn !== null ? a.lastIn : awal;
    const status = stok <= 0 ? 'Habis' : (stok <= min ? 'Menipis' : 'Aman');
    if (status === 'Habis') habis++; else if (status === 'Menipis') menipis++;
    totalTerjual += a.terjual; totalMasuk += a.masuk;
    nilaiTerjual += a.terjual * harga; nilaiStok += stok * harga;
    return { id: id, nama: String(m.Nama), kategori: String(m.Kategori), harga: harga, stok: stok, stokMin: min,
             status: status, awal: awal, masuk: a.masuk, terjual: a.terjual, keluar: a.keluar, opname: a.opname, akhir: akhir };
  });

  return {
    from: from, to: to, items: items,
    log: logList.reverse().slice(0, 300),
    kpi: { jumlahMenu: items.length, habis: habis, menipis: menipis, totalTerjual: totalTerjual,
           totalMasuk: totalMasuk, nilaiTerjual: nilaiTerjual, nilaiStok: nilaiStok }
  };
}

/* ============================ PENDAPATAN ============================ */

/** periode: 'harian' | 'mingguan' | 'bulanan', ref: yyyy-MM-dd */
function getIncomeReport(token, periode, ref) {
  admin_(token);
  ref = validYmd_(ref) || today_();
  periode = ['harian', 'mingguan', 'bulanan'].indexOf(periode) >= 0 ? periode : 'harian';

  const R = rangeFor_(periode, ref);
  const HARI = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

  // bucket grafik
  const buckets = [];
  if (periode === 'harian') {
    for (let h = 0; h < 24; h++) buckets.push({ key: ('0' + h).slice(-2), label: ('0' + h).slice(-2), nilai: 0, trx: 0 });
  } else {
    for (let d = R.start; d <= R.end; d = addDays_(d, 1)) {
      const dow = new Date(ymdMs_(d)).getUTCDay();
      buckets.push({ key: d, label: periode === 'mingguan' ? HARI[dow] + ' ' + Number(d.slice(8)) : String(Number(d.slice(8))), nilai: 0, trx: 0 });
    }
  }
  const bIdx = {};
  buckets.forEach(function (b, i) { bIdx[b.key] = i; });

  let omzet = 0, trxCount = 0, diskon = 0, prevOmzet = 0, prevTrx = 0;
  const metode = {}, list = [];
  dataRows_(SH.TRX).forEach(function (r) {
    if (String(r[14]) !== 'SELESAI') return;
    const d = fmt_(r[1], 'yyyy-MM-dd');
    const total = Number(r[9]) || 0;
    if (d >= R.prevStart && d <= R.prevEnd) { prevOmzet += total; prevTrx++; return; }
    if (d < R.start || d > R.end) return;
    omzet += total; trxCount++; diskon += Number(r[6]) || 0;
    const jam = fmt_(r[2], 'HH:mm:ss');
    const key = periode === 'harian' ? jam.slice(0, 2) : d;
    const bi = bIdx[key];
    if (bi !== undefined) { buckets[bi].nilai += total; buckets[bi].trx++; }
    const mt = String(r[10]);
    metode[mt] = metode[mt] || { metode: mt, total: 0, trx: 0 };
    metode[mt].total += total; metode[mt].trx++;
    list.push(trxObj_(r));
  });

  const menuAgg = {};
  let item = 0, hpp = 0;
  dataRows_(SH.DETAIL).forEach(function (r) {
    const d = fmt_(r[1], 'yyyy-MM-dd');
    if (d < R.start || d > R.end) return;
    const nama = String(r[3]);
    const q = Number(r[6]) || 0;
    menuAgg[nama] = menuAgg[nama] || { nama: nama, kategori: String(r[4]), qty: 0, omzet: 0 };
    menuAgg[nama].qty += q; menuAgg[nama].omzet += Number(r[7]) || 0;
    item += q; hpp += Number(r[8]) || 0;
  });

  // jika periode harian dan jam sepi di awal/akhir, potong agar grafik rapi
  let chart = buckets;
  if (periode === 'harian') {
    let a = 0, b = 23;
    while (a < 23 && !buckets[a].trx) a++;
    while (b > a && !buckets[b].trx) b--;
    chart = trxCount ? buckets.slice(Math.max(0, a - 1), Math.min(24, b + 2)) : buckets.slice(16, 24);
  }

  return {
    periode: periode, ref: ref, start: R.start, end: R.end,
    kpi: {
      omzet: omzet, trx: trxCount, rata: trxCount ? Math.round(omzet / trxCount) : 0, item: item,
      diskon: diskon, hpp: hpp, laba: hpp > 0 ? omzet - hpp : null,
      prevOmzet: prevOmzet, prevTrx: prevTrx,
      growth: prevOmzet > 0 ? (omzet - prevOmzet) / prevOmzet * 100 : null
    },
    chart: chart.map(function (b) { return { label: b.label, key: b.key, nilai: b.nilai, trx: b.trx }; }),
    topMenu: Object.keys(menuAgg).map(function (k) { return menuAgg[k]; })
      .sort(function (x, y) { return y.qty - x.qty || y.omzet - x.omzet; }),
    metode: Object.keys(metode).map(function (k) { return metode[k]; }).sort(function (x, y) { return y.total - x.total; }),
    transaksi: list.reverse().slice(0, 300)
  };
}

function rangeFor_(periode, ref) {
  if (periode === 'harian') {
    const p = addDays_(ref, -1);
    return { start: ref, end: ref, prevStart: p, prevEnd: p };
  }
  if (periode === 'mingguan') {
    const dow = new Date(ymdMs_(ref)).getUTCDay();          // 0=Min
    const start = addDays_(ref, -((dow + 6) % 7));           // Senin
    return { start: start, end: addDays_(start, 6), prevStart: addDays_(start, -7), prevEnd: addDays_(start, -1) };
  }
  const y = Number(ref.slice(0, 4)), m = Number(ref.slice(5, 7));
  const start = ref.slice(0, 8) + '01';
  const end = msYmd_(Date.UTC(y, m, 0));
  const prevStart = msYmd_(Date.UTC(y, m - 2, 1));
  const prevEnd = msYmd_(Date.UTC(y, m - 1, 0));
  return { start: start, end: end, prevStart: prevStart, prevEnd: prevEnd };
}

/* ============================ HELPERS ============================ */

function ss_() {
  return CONFIG.SPREADSHEET_ID ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" tidak ditemukan. Jalankan setup() atau pasangMenuAngkringan() dulu.');
  return sh;
}

function headerIndex_(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const idx = {};
  h.forEach(function (k, i) { idx[String(k).trim()] = i; });
  return idx;
}

function readObjects_(name) {
  const v = sheet_(name).getDataRange().getValues();
  const h = (v.shift() || []).map(function (k) { return String(k).trim(); });
  return v.filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {};
    h.forEach(function (k, i) { o[k] = r[i]; });
    return o;
  });
}

/** Tabel Menu + kolom Stok yang bisa ditulis balik sekaligus. */
function loadMenuTable_() {
  const sh = sheet_(SH.MENU);
  const v = sh.getDataRange().getValues();
  const h = v[0].map(function (k) { return String(k).trim(); });
  const sCol = h.indexOf('Stok');
  if (sCol < 0) throw new Error('Kolom Stok belum ada di sheet Menu. Jalankan pasangMenuAngkringan().');
  const byId = {};
  const stokCol = [];
  for (let i = 1; i < v.length; i++) {
    const o = {};
    h.forEach(function (k, j) { o[k] = v[i][j]; });
    stokCol.push([v[i][sCol] === '' ? 0 : Number(v[i][sCol]) || 0]);
    if (o.ID !== '') byId[String(o.ID)] = { row: i - 1, obj: o };
  }
  return {
    byId: byId, stokCol: stokCol,
    writeStok: function () { if (stokCol.length) sh.getRange(2, sCol + 1, stokCol.length, 1).setValues(stokCol); }
  };
}

function appendRows_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function dataRows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function tailRows_(name, n) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - n + 1);
  return sh.getRange(start, 1, last - start + 1, sh.getLastColumn()).getValues();
}

function trxObj_(r) {
  return {
    invoice: String(r[0]), tanggal: fmt_(r[1], 'yyyy-MM-dd'), jam: fmt_(r[2], 'HH:mm:ss'), kasir: String(r[4]),
    subtotal: Number(r[5]) || 0, diskon: Number(r[6]) || 0, pajak: Number(r[7]) || 0, service: Number(r[8]) || 0,
    total: Number(r[9]) || 0, metode: String(r[10]), dibayar: Number(r[11]) || 0, kembalian: Number(r[12]) || 0,
    catatan: String(r[13] || ''), status: String(r[14] || '')
  };
}

function getSettingMap_() {
  const map = {};
  readObjects_(SH.SETTING).forEach(function (r) { map[String(r.Key).trim()] = r.Value; });
  return map;
}

function parseMetode_(s) {
  const list = String(s.METODE_BAYAR || 'Tunai').split(',').map(function (x) { return x.trim(); }).filter(String);
  return list.length ? list : ['Tunai'];
}

function calc_(subtotal, tipe, nilai, pajakPct, svcPct) {
  let diskon = tipe === 'persen'
    ? Math.round(subtotal * Math.min(Math.max(nilai, 0), 100) / 100)
    : Math.round(Math.max(nilai, 0));
  diskon = Math.min(diskon, subtotal);
  const dpp = subtotal - diskon;
  const service = Math.round(dpp * svcPct / 100);
  const pajak = Math.round((dpp + service) * pajakPct / 100);
  return { subtotal: subtotal, diskon: diskon, service: service, pajak: pajak, total: dpp + service + pajak };
}

function todaySummary_() {
  const today = today_();
  let omzet = 0, jumlah = 0;
  tailRows_(SH.TRX, 3000).forEach(function (r) {
    if (fmt_(r[1], 'yyyy-MM-dd') === today && String(r[14]) === 'SELESAI') { omzet += Number(r[9]) || 0; jumlah++; }
  });
  return { omzet: omzet, jumlah: jumlah };
}

function today_() { return Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd'); }
function fmt_(v, pattern) { return v instanceof Date ? Utilities.formatDate(v, CONFIG.TZ, pattern) : String(v); }
function validYmd_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) ? String(s) : ''; }
function ymdMs_(s) { return Date.UTC(Number(s.slice(0, 4)), Number(s.slice(5, 7)) - 1, Number(s.slice(8, 10))); }
function msYmd_(ms) { return new Date(ms).toISOString().slice(0, 10); }
function addDays_(s, n) { return msYmd_(ymdMs_(s) + n * 86400000); }

function toBool_(v, blankDefault) {
  if (v === '' || v === null || v === undefined) return !!blankDefault;
  if (v === true) return true;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || s === '1' || s === 'YA' || s === 'Y';
}
