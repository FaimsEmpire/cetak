/**
 * FAIMS EMPIRE Printing - Backend (Google Apps Script)
 * Direka & dibangunkan oleh FAIMS EMPIRE
 *
 * PASANG:
 * 1. Buka Google Sheet kosong > Extensions > Apps Script > padam kod sedia ada > tampal fail ini > Save.
 * 2. Run fungsi `setup` sekali (pilih "setup" di atas, tekan Run, benarkan kebenaran). Tab akan dicipta automatik.
 * 3. Deploy > New deployment > Type: Web app > Execute as: Me > Who has access: Anyone > Deploy.
 * 4. Salin "Web app URL" dan tampal dalam config.js laman web (API_URL).
 * Admin lalai: username "admin", kata laluan "FaimsEmpire2026" (tukar dalam panel admin > Tetapan).
 */

var SHEETS = {
  Produk: ['id','slug','nama_bm','nama_en','kategori','pill','unit_bm','unit_en','harga_json','spec_bm','spec_en','lead','desc_bm','desc_en','img','status','susunan'],
  Pesanan: ['id','tarikh','pelanggan_id','nama','telefon','emel','alamat','items_json','jumlah','status','kaedah','bill_code','ref_bayaran','nota','artwork_url','kemaskini'],
  Pelanggan: ['id','nama','telefon','emel','pass_hash','salt','alamat','dicipta','token','token_tamat'],
  Admin: ['username','pass_hash','salt','token','token_tamat'],
  Tetapan: ['key','value']
};
var TOKEN_DAYS = 30;

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEETS[name]);
      sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold').setBackground('#21223f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });
  var first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
  var admin = ss.getSheetByName('Admin');
  if (admin.getLastRow() < 2) {
    var salt = Utilities.getUuid();
    admin.appendRow(['admin', hashPass('FaimsEmpire2026', salt), salt, '', '']);
  }
  var defaults = { whatsapp: '601113000434', toyyibpay_mode: 'off', toyyibpay_category: '', site_url: '', nama_kedai: 'FAIMS EMPIRE Printing', emel_kedai: 'faimsempire@gmail.com' };
  var t = ss.getSheetByName('Tetapan');
  var existing = rows(t).map(function (r) { return r.key; });
  Object.keys(defaults).forEach(function (k) { if (existing.indexOf(k) < 0) t.appendRow([k, defaults[k]]); });
  return 'OK';
}

// ---------- helpers ----------
function sheet(name) { var ss = SpreadsheetApp.getActiveSpreadsheet(); return ss.getSheetByName(name) || (setup(), ss.getSheetByName(name)); }
function rows(sh) {
  var v = sh.getDataRange().getValues(); if (v.length < 2) return [];
  var h = v[0]; return v.slice(1).map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function writeRow(sh, obj, rowNum) {
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var arr = h.map(function (k) { return obj[k] === undefined || obj[k] === null ? '' : obj[k]; });
  if (rowNum) sh.getRange(rowNum, 1, 1, arr.length).setValues([arr]); else sh.appendRow(arr);
}
function hashPass(p, salt) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + p, Utilities.Charset.UTF_8);
  return d.map(function (b) { var s = (b < 0 ? b + 256 : b).toString(16); return s.length < 2 ? '0' + s : s; }).join('');
}
function now() { return new Date(); }
function iso(d) { return Utilities.formatDate(d, 'Asia/Kuala_Lumpur', "yyyy-MM-dd'T'HH:mm:ss"); }
function newId(prefix) { return prefix + Utilities.formatDate(now(), 'Asia/Kuala_Lumpur', 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100); }
function setting(key) { var r = rows(sheet('Tetapan')).filter(function (x) { return x.key === key; })[0]; return r ? String(r.value) : ''; }
function saveSetting(key, value) {
  var sh = sheet('Tetapan'); var r = rows(sh).filter(function (x) { return x.key === key; })[0];
  if (r) sh.getRange(r._row, 2).setValue(value); else sh.appendRow([key, value]);
}
function out(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function fail(msg, code) { return { ok: false, error: msg, code: code || 400 }; }
function clean(s, n) { return String(s || '').replace(/[<>]/g, '').trim().slice(0, n || 500); }

// ---------- entry points ----------
function doGet(e) { return handle(e, {}); }
function doPost(e) {
  var body = {};
  try { body = e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {}; } catch (err) { body = {}; }
  if (e.parameter && (e.parameter.billcode || e.parameter.refno) && !body.action) return paymentCallback(e.parameter);
  return handle(e, body);
}
function handle(e, body) {
  var p = Object.assign({}, e.parameter || {}, body || {});
  var action = p.action || 'ping';
  try {
    if (action === 'ping') return out({ ok: true, now: iso(now()), kedai: setting('nama_kedai') });
    if (action === 'products.list') return out({ ok: true, products: publicProducts() });
    if (action === 'auth.register') return out(register(p));
    if (action === 'auth.login') return out(login(p));
    if (action === 'auth.me') { var c = customerByToken(p.token); return out(c ? { ok: true, user: safeUser(c) } : fail('Sila log masuk', 401)); }
    if (action === 'auth.update') return out(updateProfile(p));
    if (action === 'order.create') return out(createOrder(p));
    if (action === 'order.list') return out(myOrders(p));
    if (action === 'payment.create') return out(createPayment(p));
    if (action === 'payment.status') return out(paymentStatus(p));
    if (action.indexOf('admin.') === 0) return out(adminApi(action, p));
    return out(fail('Tindakan tidak dikenali'));
  } catch (err) { return out(fail('Ralat pelayan: ' + err.message, 500)); }
}

// ---------- products ----------
function publicProducts() {
  return rows(sheet('Produk')).filter(function (r) { return String(r.status || 'aktif') !== 'tutup'; })
    .sort(function (a, b) { return (Number(a.susunan) || 0) - (Number(b.susunan) || 0); })
    .map(productOut);
}
function productOut(r) {
  var tiers = []; try { tiers = JSON.parse(r.harga_json || '[]'); } catch (e) { tiers = []; }
  return { id: r.id, slug: r.slug, bm: r.nama_bm, en: r.nama_en, cat: r.kategori, pill: r.pill, ubm: r.unit_bm, uen: r.unit_en, tiers: tiers,
    spec_bm: String(r.spec_bm || '').split('\n').filter(Boolean), spec_en: String(r.spec_en || '').split('\n').filter(Boolean),
    lead: Number(r.lead) || 0, dbm: r.desc_bm, den: r.desc_en, img: r.img, status: r.status || 'aktif', susunan: Number(r.susunan) || 0 };
}

// ---------- customers ----------
function safeUser(c) { return { id: c.id, nama: c.nama, telefon: c.telefon, emel: c.emel, alamat: c.alamat }; }
function findCustomer(emel) { emel = String(emel || '').toLowerCase().trim(); return rows(sheet('Pelanggan')).filter(function (r) { return String(r.emel).toLowerCase() === emel; })[0]; }
function register(p) {
  var emel = clean(p.emel, 120).toLowerCase(), nama = clean(p.nama, 80), tel = clean(p.telefon, 30), pass = String(p.password || '');
  if (!emel || emel.indexOf('@') < 0) return fail('Emel tidak sah');
  if (pass.length < 6) return fail('Kata laluan sekurang-kurangnya 6 aksara');
  if (!nama) return fail('Nama diperlukan');
  if (findCustomer(emel)) return fail('Emel ini sudah berdaftar. Sila log masuk.');
  var salt = Utilities.getUuid(), token = Utilities.getUuid();
  var c = { id: newId('C'), nama: nama, telefon: tel, emel: emel, pass_hash: hashPass(pass, salt), salt: salt, alamat: clean(p.alamat, 300), dicipta: iso(now()), token: token, token_tamat: iso(new Date(Date.now() + TOKEN_DAYS * 864e5)) };
  writeRow(sheet('Pelanggan'), c);
  return { ok: true, token: token, user: safeUser(c) };
}
function login(p) {
  var c = findCustomer(p.emel); if (!c) return fail('Emel atau kata laluan salah');
  if (hashPass(String(p.password || ''), c.salt) !== c.pass_hash) return fail('Emel atau kata laluan salah');
  var token = Utilities.getUuid(); var sh = sheet('Pelanggan');
  sh.getRange(c._row, 9, 1, 2).setValues([[token, iso(new Date(Date.now() + TOKEN_DAYS * 864e5))]]);
  return { ok: true, token: token, user: safeUser(c) };
}
function customerByToken(token) {
  if (!token) return null;
  var c = rows(sheet('Pelanggan')).filter(function (r) { return r.token === token; })[0];
  if (!c) return null; if (new Date(c.token_tamat) < now()) return null; return c;
}
function updateProfile(p) {
  var c = customerByToken(p.token); if (!c) return fail('Sila log masuk', 401);
  var sh = sheet('Pelanggan');
  if (p.nama) sh.getRange(c._row, 2).setValue(clean(p.nama, 80));
  if (p.telefon) sh.getRange(c._row, 3).setValue(clean(p.telefon, 30));
  if (p.alamat !== undefined) sh.getRange(c._row, 7).setValue(clean(p.alamat, 300));
  if (p.password) { if (String(p.password).length < 6) return fail('Kata laluan sekurang-kurangnya 6 aksara'); sh.getRange(c._row, 5).setValue(hashPass(String(p.password), c.salt)); }
  return { ok: true, user: safeUser(customerByToken(p.token)) };
}

// ---------- orders ----------
function priceFor(prod, qty) { var t = prod.tiers || []; var best = null; for (var i = 0; i < t.length; i++) { if (Number(t[i][0]) === Number(qty)) return Number(t[i][1]); } return null; }
function createOrder(p) {
  var c = customerByToken(p.token); if (!c) return fail('Sila log masuk dahulu', 401);
  var items = p.items || []; if (!items.length) return fail('Troli kosong');
  var prods = {}; publicProducts().forEach(function (x) { prods[x.slug] = x; });
  var lines = [], total = 0;
  for (var i = 0; i < items.length; i++) {
    var it = items[i], pr = prods[it.slug]; if (!pr) return fail('Produk tidak dijumpai: ' + it.slug);
    var qty = Number(it.qty) || 0; var sub = priceFor(pr, qty);
    if (sub === null) return fail('Kuantiti tidak sah untuk ' + pr.bm);
    lines.push({ slug: pr.slug, nama: pr.bm, qty: qty, unit: pr.ubm, subtotal: sub, nota: clean(it.nota, 200) }); total += sub;
  }
  var alamat = clean(p.alamat || c.alamat, 300); if (!alamat) return fail('Alamat penghantaran diperlukan');
  var o = { id: newId('P'), tarikh: iso(now()), pelanggan_id: c.id, nama: clean(p.nama || c.nama, 80), telefon: clean(p.telefon || c.telefon, 30), emel: c.emel, alamat: alamat,
    items_json: JSON.stringify(lines), jumlah: Math.round(total * 100) / 100, status: 'Menunggu Bayaran', kaedah: clean(p.kaedah || 'toyyibpay', 30), bill_code: '', ref_bayaran: '', nota: clean(p.nota, 300), artwork_url: '', kemaskini: iso(now()) };
  writeRow(sheet('Pesanan'), o);
  if (alamat !== c.alamat) sheet('Pelanggan').getRange(c._row, 7).setValue(alamat);
  return { ok: true, order: orderOut(o) };
}
function orderOut(o) { var items = []; try { items = JSON.parse(o.items_json || '[]'); } catch (e) {} return { id: o.id, tarikh: o.tarikh, nama: o.nama, telefon: o.telefon, emel: o.emel, alamat: o.alamat, items: items, jumlah: Number(o.jumlah), status: o.status, kaedah: o.kaedah, bill_code: o.bill_code, ref_bayaran: o.ref_bayaran, nota: o.nota, artwork_url: o.artwork_url, kemaskini: o.kemaskini, pelanggan_id: o.pelanggan_id }; }
function myOrders(p) {
  var c = customerByToken(p.token); if (!c) return fail('Sila log masuk', 401);
  var list = rows(sheet('Pesanan')).filter(function (r) { return r.pelanggan_id === c.id; }).map(orderOut).reverse();
  return { ok: true, orders: list };
}
function findOrder(id) { return rows(sheet('Pesanan')).filter(function (r) { return r.id === id; })[0]; }
function setOrder(o, fields) { var sh = sheet('Pesanan'); var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]; Object.keys(fields).forEach(function (k) { var j = h.indexOf(k); if (j >= 0) sh.getRange(o._row, j + 1).setValue(fields[k]); }); sh.getRange(o._row, h.indexOf('kemaskini') + 1).setValue(iso(now())); }

// ---------- toyyibPay ----------
function tpBase() { return setting('toyyibpay_mode') === 'sandbox' ? 'https://dev.toyyibpay.com' : 'https://toyyibpay.com'; }
function createPayment(p) {
  var c = customerByToken(p.token); if (!c) return fail('Sila log masuk', 401);
  var o = findOrder(p.order_id); if (!o || o.pelanggan_id !== c.id) return fail('Pesanan tidak dijumpai');
  if (o.status === 'Dibayar') return { ok: true, paid: true };
  var mode = setting('toyyibpay_mode'); var secret = PropertiesService.getScriptProperties().getProperty('toyyibpay_secret') || '';
  var cat = setting('toyyibpay_category');
  if (mode === 'off' || !secret || !cat) return { ok: true, manual: true, whatsapp: setting('whatsapp'), message: 'Bayaran online belum diaktifkan. Hantar bukti bayaran melalui WhatsApp.' };
  var siteUrl = setting('site_url') || ''; var apiUrl = ScriptApp.getService().getUrl();
  var payload = { userSecretKey: secret, categoryCode: cat, billName: ('Pesanan ' + o.id).slice(0, 30), billDescription: ('Cetakan FAIMS EMPIRE ' + o.id).slice(0, 100), billPriceSetting: 1, billPayorInfo: 1,
    billAmount: Math.round(Number(o.jumlah) * 100), billReturnUrl: siteUrl + '?paid=' + o.id, billCallbackUrl: apiUrl, billExternalReferenceNo: o.id, billTo: o.nama.slice(0, 30), billEmail: o.emel, billPhone: o.telefon || '0000000000', billSplitPayment: 0, billSplitPaymentArgs: '', billPaymentChannel: '2', billContentEmail: 'Terima kasih kerana memilih FAIMS EMPIRE Printing.', billChargeToCustomer: 1, billExpiryDays: 3 };
  var res = UrlFetchApp.fetch(tpBase() + '/index.php/api/createBill', { method: 'post', payload: payload, muteHttpExceptions: true });
  var txt = res.getContentText(); var data; try { data = JSON.parse(txt); } catch (e) { return fail('toyyibPay tidak membalas dengan betul: ' + txt.slice(0, 120)); }
  var code = data && data[0] && data[0].BillCode; if (!code) return fail('Gagal cipta bil toyyibPay: ' + txt.slice(0, 120));
  setOrder(o, { bill_code: code, kaedah: 'toyyibpay' });
  return { ok: true, url: tpBase() + '/' + code, bill_code: code };
}
function paymentCallback(q) {
  var id = q.order_id || q.billExternalReferenceNo; var o = id ? findOrder(id) : null;
  if (o) {
    var st = String(q.status || q.status_id || '');
    if (st === '1') setOrder(o, { status: 'Dibayar', ref_bayaran: q.refno || q.transaction_id || '', bill_code: q.billcode || o.bill_code });
    else if (st === '3') setOrder(o, { status: 'Bayaran Gagal' });
  }
  return ContentService.createTextOutput('OK');
}
function paymentStatus(p) {
  var c = customerByToken(p.token); if (!c) return fail('Sila log masuk', 401);
  var o = findOrder(p.order_id); if (!o || o.pelanggan_id !== c.id) return fail('Pesanan tidak dijumpai');
  if (o.status !== 'Dibayar' && o.bill_code && setting('toyyibpay_mode') !== 'off') {
    try {
      var res = UrlFetchApp.fetch(tpBase() + '/index.php/api/getBillTransactions', { method: 'post', payload: { billCode: o.bill_code, billpaymentStatus: '1' }, muteHttpExceptions: true });
      var arr = JSON.parse(res.getContentText()); if (arr && arr.length && String(arr[0].billpaymentStatus) === '1') { setOrder(o, { status: 'Dibayar', ref_bayaran: arr[0].billpaymentInvoiceNo || '' }); o = findOrder(o.id); }
    } catch (e) {}
  }
  return { ok: true, order: orderOut(o) };
}

// ---------- admin ----------
function adminByToken(token) { if (!token) return null; var a = rows(sheet('Admin')).filter(function (r) { return r.token === token; })[0]; if (!a || new Date(a.token_tamat) < now()) return null; return a; }
function adminApi(action, p) {
  if (action === 'admin.login') {
    var a = rows(sheet('Admin')).filter(function (r) { return String(r.username) === String(p.username || '').trim(); })[0];
    if (!a || hashPass(String(p.password || ''), a.salt) !== a.pass_hash) return fail('Username atau kata laluan salah');
    var token = Utilities.getUuid(); sheet('Admin').getRange(a._row, 4, 1, 2).setValues([[token, iso(new Date(Date.now() + 7 * 864e5))]]);
    return { ok: true, token: token, username: a.username };
  }
  var adm = adminByToken(p.token); if (!adm) return fail('Sila log masuk sebagai admin', 401);
  if (action === 'admin.me') return { ok: true, username: adm.username };
  if (action === 'admin.password') { if (String(p.password || '').length < 8) return fail('Kata laluan sekurang-kurangnya 8 aksara'); sheet('Admin').getRange(adm._row, 2).setValue(hashPass(String(p.password), adm.salt)); return { ok: true }; }
  if (action === 'admin.products.list') return { ok: true, products: rows(sheet('Produk')).sort(function (a, b) { return (Number(a.susunan) || 0) - (Number(b.susunan) || 0); }).map(productOut) };
  if (action === 'admin.product.save') return saveProduct(p.product || {});
  if (action === 'admin.product.delete') { var r = rows(sheet('Produk')).filter(function (x) { return x.id === p.id; })[0]; if (r) sheet('Produk').deleteRow(r._row); return { ok: true }; }
  if (action === 'admin.import') { var list = p.products || []; var n = 0; list.forEach(function (x) { if (saveProduct(x, true).ok) n++; }); return { ok: true, count: n }; }
  if (action === 'admin.upload') return uploadImage(p);
  if (action === 'admin.orders.list') return { ok: true, orders: rows(sheet('Pesanan')).map(orderOut).reverse() };
  if (action === 'admin.order.update') { var o = findOrder(p.id); if (!o) return fail('Pesanan tidak dijumpai'); var f = {}; if (p.status) f.status = clean(p.status, 40); if (p.nota !== undefined) f.nota = clean(p.nota, 300); if (p.artwork_url !== undefined) f.artwork_url = clean(p.artwork_url, 300); setOrder(o, f); return { ok: true, order: orderOut(findOrder(p.id)) }; }
  if (action === 'admin.customers.list') return { ok: true, customers: rows(sheet('Pelanggan')).map(function (c) { return { id: c.id, nama: c.nama, telefon: c.telefon, emel: c.emel, alamat: c.alamat, dicipta: c.dicipta }; }).reverse() };
  if (action === 'admin.settings.get') return { ok: true, settings: rows(sheet('Tetapan')).reduce(function (m, r) { m[r.key] = String(r.value); return m; }, {}), has_secret: !!PropertiesService.getScriptProperties().getProperty('toyyibpay_secret') };
  if (action === 'admin.settings.save') { var s = p.settings || {}; Object.keys(s).forEach(function (k) { if (k === 'toyyibpay_secret') { if (s[k]) PropertiesService.getScriptProperties().setProperty('toyyibpay_secret', String(s[k]).trim()); } else saveSetting(clean(k, 40), clean(s[k], 300)); }); return { ok: true }; }
  return fail('Tindakan admin tidak dikenali');
}
function saveProduct(x, keepIfExists) {
  var sh = sheet('Produk'); var all = rows(sh);
  var slug = clean(x.slug, 80).toLowerCase().replace(/[^a-z0-9-]/g, '-'); if (!slug) return fail('Slug diperlukan');
  var ex = all.filter(function (r) { return r.slug === slug || (x.id && r.id === x.id); })[0];
  if (ex && keepIfExists) return { ok: true, id: ex.id, skipped: true };
  var tiers = x.tiers || []; if (typeof tiers === 'string') { try { tiers = JSON.parse(tiers); } catch (e) { tiers = []; } }
  tiers = tiers.map(function (t) { return [Number(t[0]), Number(t[1])]; }).filter(function (t) { return t[0] > 0 && t[1] >= 0; }).sort(function (a, b) { return a[0] - b[0]; });
  var obj = { id: ex ? ex.id : (x.id || newId('K')), slug: slug, nama_bm: clean(x.bm, 120), nama_en: clean(x.en, 120), kategori: clean(x.cat, 30), pill: clean(x.pill, 10), unit_bm: clean(x.ubm, 30), unit_en: clean(x.uen, 30),
    harga_json: JSON.stringify(tiers), spec_bm: (x.spec_bm || []).map(function (s) { return clean(s, 160); }).join('\n'), spec_en: (x.spec_en || []).map(function (s) { return clean(s, 160); }).join('\n'),
    lead: Number(x.lead) || 0, desc_bm: clean(x.dbm, 400), desc_en: clean(x.den, 400), img: clean(x.img, 400), status: x.status === 'tutup' ? 'tutup' : 'aktif', susunan: Number(x.susunan) || (ex ? ex.susunan : all.length + 1) };
  writeRow(sh, obj, ex ? ex._row : null);
  return { ok: true, id: obj.id, product: productOut(obj) };
}
function uploadImage(p) {
  var data = String(p.data || ''); var m = data.match(/^data:(image\/[a-z]+);base64,(.+)$/i); if (!m) return fail('Fail gambar tidak sah');
  var bytes = Utilities.base64Decode(m[2]); if (bytes.length > 4 * 1024 * 1024) return fail('Gambar terlalu besar (maks 4MB)');
  var folders = DriveApp.getFoldersByName('FAIMS Printing Images'); var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('FAIMS Printing Images');
  var ext = m[1].split('/')[1].replace('jpeg', 'jpg'); var name = (clean(p.name, 60) || 'produk') + '-' + Date.now() + '.' + ext;
  var file = folder.createFile(Utilities.newBlob(bytes, m[1], name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000', id: file.getId() };
}
