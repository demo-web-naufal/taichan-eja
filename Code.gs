const SHEETS = {
  MENU: 'menu_id,category_id,name,description,price,image_url,is_available,is_recommended,sort_order',
  CATEGORIES: 'category_id,name,description,sort_order,is_active',
  'setting-dashboard': 'bagian,id,judul,teks,link_gambar,aktif',
  ORDERS: 'order_id,created_at,customer_name,customer_phone,delivery_method,delivery_address,delivery_note,order_note,subtotal,delivery_fee,total,payment_status,order_status,request_id,token,notif_error',
  ORDER_ITEMS: 'item_id,order_id,menu_id,menu_name,price,quantity,note,subtotal',
  SETTINGS: 'setting_key,setting_value',
  RATINGS: 'rating_id,order_id,menu_id,stars,created_at'
};
const TZ = 'Asia/Jakarta';

// Jalankan sekali dari editor.
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(SHEETS[n].split(','));
  });
  const set = ss.getSheetByName('SETTINGS');
  if (set.getLastRow() === 1) [['outlet_name', 'Sate Taichan Eja'], ['outlet_address', ''], ['owner_whatsapp', ''], ['owner_delivery_fee', 0], ['expiry_minutes', 60], ['store_open', true]].forEach(r => set.appendRow(r));
  const cat = ss.getSheetByName('CATEGORIES');
  if (cat.getLastRow() === 1) [['C1', 'Sate', '', 1, true], ['C2', 'Minuman', '', 2, true]].forEach(r => cat.appendRow(r));
  const dash = ss.getSheetByName('setting-dashboard');
  if (dash.getLastRow() === 1) [
    ['logo', '', '', '', '', true],
    ['hero', '', 'Pedasnya bikin nagih!', 'Sate taichan favoritmu, fresh dibuat saat dipesan.', '', true],
    ['chatbot', '', '', '', '', true],
    ['promo', 'P1', 'Judul promo 1', 'Teks promo 1', '', false],
    ['promo', 'P2', 'Judul promo 2', 'Teks promo 2', '', false],
    ['promo', 'P3', 'Judul promo 3', 'Teks promo 3', '', false],
    ['menu', 'M1', '', '', '', true]
  ].forEach(r => dash.appendRow(r));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('retryNotif').timeBased().everyMinutes(10).create();
}

function rows(name) {
  const [h, ...d] = SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getValues();
  return d.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _row: i + 2 }));
}
const yes = v => String(v).toUpperCase() === 'TRUE';
const clean = (v, max) => String(v || '').trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
function settings() { return rows('SETTINGS').reduce((o, r) => (o[r.setting_key] = r.setting_value, o), {}); }
function add(name, obj) {
  SpreadsheetApp.getActive().getSheetByName(name).appendRow(SHEETS[name].split(',').map(k => obj[k] === undefined ? '' : obj[k]));
}
function setCell(row, col, v) {
  SpreadsheetApp.getActive().getSheetByName('ORDERS').getRange(row, SHEETS.ORDERS.split(',').indexOf(col) + 1).setValue(v);
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const f = { getData, createOrder, getOrder, rate }[p.action];
    if (!f) throw Error('Aksi tidak dikenal');
    return out({ ok: true, data: f(p) });
  } catch (err) { return out({ ok: false, error: err.message }); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function getData() {
  const s = settings();
  const dash = rows('setting-dashboard').filter(d => yes(d.aktif))
    .map(d => ({ type: String(d.bagian).trim().toLowerCase(), id: String(d.id).trim(), title: d.judul, text: d.teks, image: String(d.link_gambar).trim() }));
  const one = t => dash.find(d => d.type === t) || {};
  const photo = id => (dash.find(d => d.type === 'menu' && d.id === String(id)) || {}).image;
  const sorted = a => a.sort((x, y) => x.sort_order - y.sort_order);
  const rt = rows('RATINGS');
  return {
    settings: { outlet_name: s.outlet_name, outlet_address: s.outlet_address, owner_whatsapp: s.owner_whatsapp, owner_delivery_fee: s.owner_delivery_fee, store_open: yes(s.store_open) },
    categories: sorted(rows('CATEGORIES').filter(c => yes(c.is_active))),
    menu: sorted(rows('MENU').filter(m => m.menu_id)).map(m => Object.assign(m, { is_available: yes(m.is_available), is_recommended: yes(m.is_recommended) }, score(rt, m.menu_id), photo(m.menu_id) ? { image_url: photo(m.menu_id) } : {})),
    logo: one('logo'), hero: one('hero'), chatbot: one('chatbot'),
    promos: dash.filter(d => d.type === 'promo').map(d => ({ title: d.title, description: d.text, image: d.image }))
  };
}

function createOrder(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, token;
  try {
    const all = rows('ORDERS');
    if (!p.request_id) throw Error('request_id kosong');
    const dup = all.find(o => o.request_id === p.request_id);
    if (dup) return { order_id: dup.order_id, token: dup.token };
    const s = settings();
    if (!yes(s.store_open)) throw Error('Toko sedang tutup');
    const name = clean(p.name, 60), phone = String(p.phone || ''), address = clean(p.address, 300);
    if (!name || !/^(\+?62|0)8\d{7,12}$/.test(phone)) throw Error('Nama atau nomor WhatsApp tidak valid');
    if (['OWNER', 'GOJEK', 'PICKUP'].indexOf(p.method) < 0) throw Error('Metode tidak valid');
    if (p.method !== 'PICKUP' && !address) throw Error('Alamat wajib diisi');
    if (!Array.isArray(p.items) || !p.items.length || p.items.length > 30) throw Error('Keranjang tidak valid');
    const menu = rows('MENU');
    const items = p.items.map(i => {
      const m = menu.find(x => String(x.menu_id) === String(i.menu_id));
      const q = Number(i.qty), price = m && Number(m.price);
      if (!m || !yes(m.is_available)) throw Error('Ada menu yang habis, muat ulang halaman');
      if (!Number.isInteger(q) || q < 1 || q > 50 || !(price > 0)) throw Error('Jumlah atau harga tidak valid');
      return { menu_id: m.menu_id, menu_name: m.name, price, quantity: q, note: clean(i.note, 150), subtotal: price * q };
    });
    const subtotal = items.reduce((a, i) => a + i.subtotal, 0);
    const fee = p.method === 'OWNER' ? Number(s.owner_delivery_fee) || 0 : 0;
    const day = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
    const n = all.filter(o => String(o.order_id).indexOf('EJA-' + day) === 0).length + 1;
    id = 'EJA-' + day + '-' + ('000' + n).slice(-4);
    token = Utilities.getUuid();
    // Item ditulis dulu: pesanan baru dianggap ada setelah baris ORDERS tersimpan.
    items.forEach(i => add('ORDER_ITEMS', Object.assign({ item_id: Utilities.getUuid(), order_id: id }, i)));
    add('ORDERS', { order_id: id, created_at: new Date(), customer_name: name, customer_phone: "'" + phone, delivery_method: p.method, delivery_address: p.method === 'PICKUP' ? '' : address, delivery_note: clean(p.delivery_note, 150), order_note: clean(p.order_note, 200), subtotal, delivery_fee: fee, total: subtotal + fee, payment_status: 'PENDING', order_status: 'ORDER_RECEIVED', request_id: p.request_id, token });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  notify(id, 'PESANAN BARU');
  return { order_id: id, token };
}

function getOrder(p) {
  const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
  if (!o) throw Error('Pesanan tidak ditemukan');
  if (o.payment_status === 'PENDING' && o.order_status === 'ORDER_RECEIVED' && Date.now() - o.created_at > (Number(settings().expiry_minutes) || 60) * 6e4) {
    setCell(o._row, 'payment_status', 'EXPIRED'); o.payment_status = 'EXPIRED';
  }
  const ratings = {};
  rows('RATINGS').filter(r => r.order_id === o.order_id).forEach(r => ratings[r.menu_id] = r.stars);
  return { ratings, order_id: o.order_id, created_at: Utilities.formatDate(o.created_at, TZ, 'dd/MM/yyyy HH:mm') + ' WIB', customer_name: o.customer_name, delivery_method: o.delivery_method, total: o.total, payment_status: o.payment_status, order_status: o.order_status, items: rows('ORDER_ITEMS').filter(i => i.order_id === o.order_id) };
}

// Owner mengubah status langsung di sheet ORDERS; tidak ada endpoint publik untuk ini.
function onStatusEdit(e) {
  const s = e.range.getSheet();
  if (s.getName() !== 'ORDERS' || e.range.getRow() < 2) return;
  const col = s.getRange(1, e.range.getColumn()).getValue(), v = e.value;
  const ok = (col === 'payment_status' && ['PAID', 'CANCELLED'].indexOf(v) >= 0) || (col === 'order_status' && ['CONFIRMED', 'PREPARING', 'READY', 'COMPLETED', 'CANCELLED'].indexOf(v) >= 0);
  if (ok) notify(s.getRange(e.range.getRow(), 1).getValue(), col + ': ' + v);
}

function notify(id, event) {
  const prop = PropertiesService.getScriptProperties(), key = 'sent|' + id + '|' + event;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop.getProperty(key) === 'ok') return;
    const o = rows('ORDERS').find(x => x.order_id === id);
    const items = rows('ORDER_ITEMS').filter(i => i.order_id === id).map(i => '- ' + i.menu_name + ' x' + i.quantity + ' = Rp' + i.subtotal + (i.note ? ' (' + i.note + ')' : '')).join('\n');
    const text = ['🍢 ' + event + ' #' + id, o.customer_name + ' / ' + o.customer_phone, o.delivery_method + ' ' + o.delivery_address, o.delivery_note, items, o.order_note, 'Subtotal Rp' + o.subtotal, 'Ongkir Rp' + o.delivery_fee, 'TOTAL Rp' + o.total, 'Bayar: ' + o.payment_status, 'Status: ' + o.order_status].filter(String).join('\n');
    try {
      UrlFetchApp.fetch('https://api.telegram.org/bot' + prop.getProperty('TELEGRAM_TOKEN') + '/sendMessage', { method: 'post', payload: { chat_id: prop.getProperty('TELEGRAM_CHAT_ID'), text } });
      prop.setProperty(key, 'ok'); setCell(o._row, 'notif_error', '');
    } catch (err) {
      prop.setProperty(key, 'fail'); setCell(o._row, 'notif_error', 'Gagal kirim: ' + event);
    }
  } finally { lock.releaseLock(); }
}

function retryNotif() {
  const all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).filter(k => k.indexOf('sent|') === 0 && all[k] === 'fail').forEach(k => { const [, id, ev] = k.split('|'); notify(id, ev); });
}

function score(all, id) {
  const r = all.filter(x => String(x.menu_id) === String(id));
  return { rating: r.length ? r.reduce((a, x) => a + Number(x.stars), 0) / r.length : 0, rating_count: r.length };
}

// Rating hanya untuk pesanan yang sudah PAID, satu per menu per pesanan.
function rate(p) {
  const n = Number(p.stars);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
    if (!o || o.payment_status !== 'PAID') throw Error('Rating bisa diisi setelah pembayaran dikonfirmasi');
    if (!Number.isInteger(n) || n < 1 || n > 5) throw Error('Bintang tidak valid');
    const item = rows('ORDER_ITEMS').find(i => i.order_id === o.order_id && String(i.menu_id) === String(p.menu_id));
    if (!item) throw Error('Menu tidak ada di pesanan ini');
    const old = rows('RATINGS').find(r => r.order_id === o.order_id && String(r.menu_id) === String(p.menu_id));
    if (old) SpreadsheetApp.getActive().getSheetByName('RATINGS').getRange(old._row, 4).setValue(n);
    else add('RATINGS', { rating_id: Utilities.getUuid(), order_id: o.order_id, menu_id: item.menu_id, stars: n, created_at: new Date() });
    return true;
  } finally { lock.releaseLock(); }
}


/// fixing

const SPREADSHEET_ID = 'TEMPEL_ID_SPREADSHEET_DI_SINI';
const book = () => SpreadsheetApp.openById(SPREADSHEET_ID);

const SHEETS = {
  MENU: 'menu_id,category_id,name,description,price,image_url,is_available,is_recommended,sort_order',
  CATEGORIES: 'category_id,name,description,sort_order,is_active',
  'setting-dashboard': 'bagian,id,judul,teks,link_gambar,aktif',
  ORDERS: 'order_id,created_at,customer_name,customer_phone,delivery_method,delivery_address,delivery_note,order_note,subtotal,delivery_fee,total,payment_status,order_status,request_id,token,notif_error',
  ORDER_ITEMS: 'item_id,order_id,menu_id,menu_name,price,quantity,note,subtotal',
  SETTINGS: 'setting_key,setting_value',
  RATINGS: 'rating_id,order_id,menu_id,stars,created_at'
};
const TZ = 'Asia/Jakarta';

// Jalankan sekali dari editor.
function setup() {
  const ss = book();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(SHEETS[n].split(','));
  });
  const set = ss.getSheetByName('SETTINGS');
  if (set.getLastRow() === 1) [['outlet_name', 'Sate Taichan Eja'], ['outlet_address', ''], ['owner_whatsapp', ''], ['owner_delivery_fee', 0], ['expiry_minutes', 60], ['store_open', true]].forEach(r => set.appendRow(r));
  const cat = ss.getSheetByName('CATEGORIES');
  if (cat.getLastRow() === 1) [['C1', 'Sate', '', 1, true], ['C2', 'Minuman', '', 2, true]].forEach(r => cat.appendRow(r));
  const dash = ss.getSheetByName('setting-dashboard');
  if (dash.getLastRow() === 1) [
    ['logo', '', '', '', '', true],
    ['hero', '', 'Pedasnya bikin nagih!', 'Sate taichan favoritmu, fresh dibuat saat dipesan.', '', true],
    ['chatbot', '', '', '', '', true],
    ['promo', 'P1', 'Judul promo 1', 'Teks promo 1', '', false],
    ['promo', 'P2', 'Judul promo 2', 'Teks promo 2', '', false],
    ['promo', 'P3', 'Judul promo 3', 'Teks promo 3', '', false],
    ['menu', 'M1', '', '', '', true]
  ].forEach(r => dash.appendRow(r));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('retryNotif').timeBased().everyMinutes(10).create();
}

function rows(name) {
  const [h, ...d] = book().getSheetByName(name).getDataRange().getValues();
  return d.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _row: i + 2 }));
}
const yes = v => String(v).toUpperCase() === 'TRUE';
const clean = (v, max) => String(v || '').trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
function settings() { return rows('SETTINGS').reduce((o, r) => (o[r.setting_key] = r.setting_value, o), {}); }
function add(name, obj) {
  book().getSheetByName(name).appendRow(SHEETS[name].split(',').map(k => obj[k] === undefined ? '' : obj[k]));
}
function setCell(row, col, v) {
  book().getSheetByName('ORDERS').getRange(row, SHEETS.ORDERS.split(',').indexOf(col) + 1).setValue(v);
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const f = { getData, createOrder, getOrder, rate }[p.action];
    if (!f) throw Error('Aksi tidak dikenal');
    return out({ ok: true, data: f(p) });
  } catch (err) { return out({ ok: false, error: err.message }); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function getData() {
  const s = settings();
  const dash = rows('setting-dashboard').filter(d => yes(d.aktif))
    .map(d => ({ type: String(d.bagian).trim().toLowerCase(), id: String(d.id).trim(), title: d.judul, text: d.teks, image: String(d.link_gambar).trim() }));
  const one = t => dash.find(d => d.type === t) || {};
  const photo = id => (dash.find(d => d.type === 'menu' && d.id === String(id)) || {}).image;
  const sorted = a => a.sort((x, y) => x.sort_order - y.sort_order);
  const rt = rows('RATINGS');
  return {
    settings: { outlet_name: s.outlet_name, outlet_address: s.outlet_address, owner_whatsapp: s.owner_whatsapp, owner_delivery_fee: s.owner_delivery_fee, store_open: yes(s.store_open) },
    categories: sorted(rows('CATEGORIES').filter(c => yes(c.is_active))),
    menu: sorted(rows('MENU').filter(m => m.menu_id)).map(m => Object.assign(m, { is_available: yes(m.is_available), is_recommended: yes(m.is_recommended) }, score(rt, m.menu_id), photo(m.menu_id) ? { image_url: photo(m.menu_id) } : {})),
    logo: one('logo'), hero: one('hero'), chatbot: one('chatbot'),
    promos: dash.filter(d => d.type === 'promo').map(d => ({ title: d.title, description: d.text, image: d.image }))
  };
}

function createOrder(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, token;
  try {
    const all = rows('ORDERS');
    if (!p.request_id) throw Error('request_id kosong');
    const dup = all.find(o => o.request_id === p.request_id);
    if (dup) return { order_id: dup.order_id, token: dup.token };
    const s = settings();
    if (!yes(s.store_open)) throw Error('Toko sedang tutup');
    const name = clean(p.name, 60), phone = String(p.phone || ''), address = clean(p.address, 300);
    if (!name || !/^(\+?62|0)8\d{7,12}$/.test(phone)) throw Error('Nama atau nomor WhatsApp tidak valid');
    if (['OWNER', 'GOJEK', 'PICKUP'].indexOf(p.method) < 0) throw Error('Metode tidak valid');
    if (p.method !== 'PICKUP' && !address) throw Error('Alamat wajib diisi');
    if (!Array.isArray(p.items) || !p.items.length || p.items.length > 30) throw Error('Keranjang tidak valid');
    const menu = rows('MENU');
    const items = p.items.map(i => {
      const m = menu.find(x => String(x.menu_id) === String(i.menu_id));
      const q = Number(i.qty), price = m && Number(m.price);
      if (!m || !yes(m.is_available)) throw Error('Ada menu yang habis, muat ulang halaman');
      if (!Number.isInteger(q) || q < 1 || q > 50 || !(price > 0)) throw Error('Jumlah atau harga tidak valid');
      return { menu_id: m.menu_id, menu_name: m.name, price, quantity: q, note: clean(i.note, 150), subtotal: price * q };
    });
    const subtotal = items.reduce((a, i) => a + i.subtotal, 0);
    const fee = p.method === 'OWNER' ? Number(s.owner_delivery_fee) || 0 : 0;
    const day = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
    const n = all.filter(o => String(o.order_id).indexOf('EJA-' + day) === 0).length + 1;
    id = 'EJA-' + day + '-' + ('000' + n).slice(-4);
    token = Utilities.getUuid();
    // Item ditulis dulu: pesanan baru dianggap ada setelah baris ORDERS tersimpan.
    items.forEach(i => add('ORDER_ITEMS', Object.assign({ item_id: Utilities.getUuid(), order_id: id }, i)));
    add('ORDERS', { order_id: id, created_at: new Date(), customer_name: name, customer_phone: "'" + phone, delivery_method: p.method, delivery_address: p.method === 'PICKUP' ? '' : address, delivery_note: clean(p.delivery_note, 150), order_note: clean(p.order_note, 200), subtotal, delivery_fee: fee, total: subtotal + fee, payment_status: 'PENDING', order_status: 'ORDER_RECEIVED', request_id: p.request_id, token });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  notify(id, 'PESANAN BARU');
  return { order_id: id, token };
}

function getOrder(p) {
  const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
  if (!o) throw Error('Pesanan tidak ditemukan');
  if (o.payment_status === 'PENDING' && o.order_status === 'ORDER_RECEIVED' && Date.now() - o.created_at > (Number(settings().expiry_minutes) || 60) * 6e4) {
    setCell(o._row, 'payment_status', 'EXPIRED'); o.payment_status = 'EXPIRED';
  }
  const ratings = {};
  rows('RATINGS').filter(r => r.order_id === o.order_id).forEach(r => ratings[r.menu_id] = r.stars);
  return { ratings, order_id: o.order_id, created_at: Utilities.formatDate(o.created_at, TZ, 'dd/MM/yyyy HH:mm') + ' WIB', customer_name: o.customer_name, delivery_method: o.delivery_method, total: o.total, payment_status: o.payment_status, order_status: o.order_status, items: rows('ORDER_ITEMS').filter(i => i.order_id === o.order_id) };
}

// Owner mengubah status langsung di sheet ORDERS; tidak ada endpoint publik untuk ini.
function onStatusEdit(e) {
  const s = e.range.getSheet();
  if (s.getName() !== 'ORDERS' || e.range.getRow() < 2) return;
  const col = s.getRange(1, e.range.getColumn()).getValue(), v = e.value;
  const ok = (col === 'payment_status' && ['PAID', 'CANCELLED'].indexOf(v) >= 0) || (col === 'order_status' && ['CONFIRMED', 'PREPARING', 'READY', 'COMPLETED', 'CANCELLED'].indexOf(v) >= 0);
  if (ok) notify(s.getRange(e.range.getRow(), 1).getValue(), col + ': ' + v);
}

function notify(id, event) {
  const prop = PropertiesService.getScriptProperties(), key = 'sent|' + id + '|' + event;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop.getProperty(key) === 'ok') return;
    const o = rows('ORDERS').find(x => x.order_id === id);
    const items = rows('ORDER_ITEMS').filter(i => i.order_id === id).map(i => '- ' + i.menu_name + ' x' + i.quantity + ' = Rp' + i.subtotal + (i.note ? ' (' + i.note + ')' : '')).join('\n');
    const text = ['🍢 ' + event + ' #' + id, o.customer_name + ' / ' + o.customer_phone, o.delivery_method + ' ' + o.delivery_address, o.delivery_note, items, o.order_note, 'Subtotal Rp' + o.subtotal, 'Ongkir Rp' + o.delivery_fee, 'TOTAL Rp' + o.total, 'Bayar: ' + o.payment_status, 'Status: ' + o.order_status].filter(String).join('\n');
    try {
      UrlFetchApp.fetch('https://api.telegram.org/bot' + prop.getProperty('TELEGRAM_TOKEN') + '/sendMessage', { method: 'post', payload: { chat_id: prop.getProperty('TELEGRAM_CHAT_ID'), text } });
      prop.setProperty(key, 'ok'); setCell(o._row, 'notif_error', '');
    } catch (err) {
      prop.setProperty(key, 'fail'); setCell(o._row, 'notif_error', 'Gagal kirim: ' + event);
    }
  } finally { lock.releaseLock(); }
}

function retryNotif() {
  const all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).filter(k => k.indexOf('sent|') === 0 && all[k] === 'fail').forEach(k => { const [, id, ev] = k.split('|'); notify(id, ev); });
}

function score(all, id) {
  const r = all.filter(x => String(x.menu_id) === String(id));
  return { rating: r.length ? r.reduce((a, x) => a + Number(x.stars), 0) / r.length : 0, rating_count: r.length };
}

// Rating hanya untuk pesanan yang sudah PAID, satu per menu per pesanan.
function rate(p) {
  const n = Number(p.stars);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
    if (!o || o.payment_status !== 'PAID') throw Error('Rating bisa diisi setelah pembayaran dikonfirmasi');
    if (!Number.isInteger(n) || n < 1 || n > 5) throw Error('Bintang tidak valid');
    const item = rows('ORDER_ITEMS').find(i => i.order_id === o.order_id && String(i.menu_id) === String(p.menu_id));
    if (!item) throw Error('Menu tidak ada di pesanan ini');
    const old = rows('RATINGS').find(r => r.order_id === o.order_id && String(r.menu_id) === String(p.menu_id));
    if (old) book().getSheetByName('RATINGS').getRange(old._row, 4).setValue(n);
    else add('RATINGS', { rating_id: Utilities.getUuid(), order_id: o.order_id, menu_id: item.menu_id, stars: n, created_at: new Date() });
    return true;
  } finally { lock.releaseLock(); }
}


// fixing

const SPREADSHEET_ID = 'TEMPEL_ID_SPREADSHEET_DI_SINI';
const book = () => SpreadsheetApp.openById(SPREADSHEET_ID);

const SHEETS = {
  MENU: 'menu_id,category_id,name,description,price,image_url,is_available,is_recommended,sort_order',
  CATEGORIES: 'category_id,name,description,sort_order,is_active',
  'setting-dashboard': 'bagian,id,judul,teks,link_gambar,aktif',
  ORDERS: 'order_id,created_at,customer_name,customer_phone,delivery_method,delivery_address,delivery_note,order_note,subtotal,delivery_fee,total,payment_status,order_status,request_id,token,notif_error',
  ORDER_ITEMS: 'item_id,order_id,menu_id,menu_name,price,quantity,note,subtotal',
  SETTINGS: 'setting_key,setting_value',
  RATINGS: 'rating_id,order_id,menu_id,stars,created_at'
};
const TZ = 'Asia/Jakarta';

// Jalankan sekali dari editor.
function setup() {
  const ss = book();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(SHEETS[n].split(','));
  });
  const set = ss.getSheetByName('SETTINGS');
  if (set.getLastRow() === 1) [['outlet_name', 'Sate Taichan Eja'], ['outlet_address', ''], ['owner_whatsapp', ''], ['owner_delivery_fee', 0], ['expiry_minutes', 60], ['store_open', true]].forEach(r => set.appendRow(r));
  const cat = ss.getSheetByName('CATEGORIES');
  if (cat.getLastRow() === 1) [['C1', 'Sate', '', 1, true], ['C2', 'Minuman', '', 2, true]].forEach(r => cat.appendRow(r));
  const dash = ss.getSheetByName('setting-dashboard');
  if (dash.getLastRow() === 1) [
    ['logo', '', '', '', '', true],
    ['hero', '', 'Pedasnya bikin nagih!', 'Sate taichan favoritmu, fresh dibuat saat dipesan.', '', true],
    ['chatbot', '', '', '', '', true],
    ['promo', 'P1', 'Judul promo 1', 'Teks promo 1', '', false],
    ['promo', 'P2', 'Judul promo 2', 'Teks promo 2', '', false],
    ['promo', 'P3', 'Judul promo 3', 'Teks promo 3', '', false],
    ['menu', 'M1', '', '', '', true]
  ].forEach(r => dash.appendRow(r));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('retryNotif').timeBased().everyMinutes(10).create();
}

function rows(name) {
  const [h, ...d] = book().getSheetByName(name).getDataRange().getValues();
  return d.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _row: i + 2 }));
}
const yes = v => String(v).toUpperCase() === 'TRUE';
const clean = (v, max) => String(v || '').trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
function settings() { return rows('SETTINGS').reduce((o, r) => (o[r.setting_key] = r.setting_value, o), {}); }
function add(name, obj) {
  book().getSheetByName(name).appendRow(SHEETS[name].split(',').map(k => obj[k] === undefined ? '' : obj[k]));
}
function setCell(row, col, v) {
  book().getSheetByName('ORDERS').getRange(row, SHEETS.ORDERS.split(',').indexOf(col) + 1).setValue(v);
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const f = { getData, createOrder, getOrder, rate }[p.action];
    if (!f) throw Error('Aksi tidak dikenal');
    return out({ ok: true, data: f(p) });
  } catch (err) { return out({ ok: false, error: err.message }); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function getData() {
  const s = settings();
  const dash = rows('setting-dashboard').filter(d => yes(d.aktif))
    .map(d => ({ type: String(d.bagian).trim().toLowerCase(), id: String(d.id).trim(), title: d.judul, text: d.teks, image: String(d.link_gambar).trim() }));
  const one = t => dash.find(d => d.type === t) || {};
  const photo = id => (dash.find(d => d.type === 'menu' && d.id === String(id)) || {}).image;
  const sorted = a => a.sort((x, y) => x.sort_order - y.sort_order);
  const rt = rows('RATINGS');
  return {
    settings: { outlet_name: s.outlet_name, outlet_address: s.outlet_address, owner_whatsapp: s.owner_whatsapp, owner_delivery_fee: s.owner_delivery_fee, store_open: yes(s.store_open) },
    categories: sorted(rows('CATEGORIES').filter(c => yes(c.is_active))),
    menu: sorted(rows('MENU').filter(m => m.menu_id)).map(m => Object.assign(m, { is_available: yes(m.is_available), is_recommended: yes(m.is_recommended) }, score(rt, m.menu_id), photo(m.menu_id) ? { image_url: photo(m.menu_id) } : {})),
    logo: one('logo'), hero: one('hero'), chatbot: one('chatbot'),
    promos: dash.filter(d => d.type === 'promo').map(d => ({ title: d.title, description: d.text, image: d.image }))
  };
}

function createOrder(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, token;
  try {
    const all = rows('ORDERS');
    if (!p.request_id) throw Error('request_id kosong');
    const dup = all.find(o => o.request_id === p.request_id);
    if (dup) return { order_id: dup.order_id, token: dup.token };
    const s = settings();
    if (!yes(s.store_open)) throw Error('Toko sedang tutup');
    const name = clean(p.name, 60), phone = String(p.phone || ''), address = clean(p.address, 300);
    if (!name || !/^(\+?62|0)8\d{7,12}$/.test(phone)) throw Error('Nama atau nomor WhatsApp tidak valid');
    if (['OWNER', 'GOJEK', 'PICKUP'].indexOf(p.method) < 0) throw Error('Metode tidak valid');
    if (p.method !== 'PICKUP' && !address) throw Error('Alamat wajib diisi');
    if (!Array.isArray(p.items) || !p.items.length || p.items.length > 30) throw Error('Keranjang tidak valid');
    const menu = rows('MENU');
    const items = p.items.map(i => {
      const m = menu.find(x => String(x.menu_id) === String(i.menu_id));
      const q = Number(i.qty), price = m && Number(m.price);
      if (!m || !yes(m.is_available)) throw Error('Ada menu yang habis, muat ulang halaman');
      if (!Number.isInteger(q) || q < 1 || q > 50 || !(price > 0)) throw Error('Jumlah atau harga tidak valid');
      return { menu_id: m.menu_id, menu_name: m.name, price, quantity: q, note: clean(i.note, 150), subtotal: price * q };
    });
    const subtotal = items.reduce((a, i) => a + i.subtotal, 0);
    const fee = p.method === 'OWNER' ? Number(s.owner_delivery_fee) || 0 : 0;
    const day = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
    const n = all.filter(o => String(o.order_id).indexOf('EJA-' + day) === 0).length + 1;
    id = 'EJA-' + day + '-' + ('000' + n).slice(-4);
    token = Utilities.getUuid();
    // Item ditulis dulu: pesanan baru dianggap ada setelah baris ORDERS tersimpan.
    items.forEach(i => add('ORDER_ITEMS', Object.assign({ item_id: Utilities.getUuid(), order_id: id }, i)));
    add('ORDERS', { order_id: id, created_at: new Date(), customer_name: name, customer_phone: "'" + phone, delivery_method: p.method, delivery_address: p.method === 'PICKUP' ? '' : address, delivery_note: clean(p.delivery_note, 150), order_note: clean(p.order_note, 200), subtotal, delivery_fee: fee, total: subtotal + fee, payment_status: 'PENDING', order_status: 'ORDER_RECEIVED', request_id: p.request_id, token });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  notify(id, 'PESANAN BARU');
  return { order_id: id, token };
}

function getOrder(p) {
  const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
  if (!o) throw Error('Pesanan tidak ditemukan');
  if (o.payment_status === 'PENDING' && o.order_status === 'ORDER_RECEIVED' && Date.now() - o.created_at > (Number(settings().expiry_minutes) || 60) * 6e4) {
    setCell(o._row, 'payment_status', 'EXPIRED'); o.payment_status = 'EXPIRED';
  }
  const ratings = {};
  rows('RATINGS').filter(r => r.order_id === o.order_id).forEach(r => ratings[r.menu_id] = r.stars);
  return { ratings, order_id: o.order_id, created_at: Utilities.formatDate(o.created_at, TZ, 'dd/MM/yyyy HH:mm') + ' WIB', customer_name: o.customer_name, delivery_method: o.delivery_method, total: o.total, payment_status: o.payment_status, order_status: o.order_status, items: rows('ORDER_ITEMS').filter(i => i.order_id === o.order_id) };
}

// Owner mengubah status langsung di sheet ORDERS; tidak ada endpoint publik untuk ini.
function onStatusEdit(e) {
  const s = e.range.getSheet();
  if (s.getName() !== 'ORDERS' || e.range.getRow() < 2) return;
  const col = s.getRange(1, e.range.getColumn()).getValue(), v = e.value;
  const ok = (col === 'payment_status' && ['PAID', 'CANCELLED'].indexOf(v) >= 0) || (col === 'order_status' && ['CONFIRMED', 'PREPARING', 'READY', 'COMPLETED', 'CANCELLED'].indexOf(v) >= 0);
  if (ok) notify(s.getRange(e.range.getRow(), 1).getValue(), col + ': ' + v);
}

function notify(id, event) {
  const prop = PropertiesService.getScriptProperties(), key = 'sent|' + id + '|' + event;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop.getProperty(key) === 'ok') return;
    const o = rows('ORDERS').find(x => x.order_id === id);
    const items = rows('ORDER_ITEMS').filter(i => i.order_id === id).map(i => '- ' + i.menu_name + ' x' + i.quantity + ' = Rp' + i.subtotal + (i.note ? ' (' + i.note + ')' : '')).join('\n');
    const text = ['🍢 ' + event + ' #' + id, o.customer_name + ' / ' + o.customer_phone, o.delivery_method + ' ' + o.delivery_address, o.delivery_note, items, o.order_note, 'Subtotal Rp' + o.subtotal, 'Ongkir Rp' + o.delivery_fee, 'TOTAL Rp' + o.total, 'Bayar: ' + o.payment_status, 'Status: ' + o.order_status].filter(String).join('\n');
    try {
      UrlFetchApp.fetch('https://api.telegram.org/bot' + prop.getProperty('TELEGRAM_TOKEN') + '/sendMessage', { method: 'post', payload: { chat_id: prop.getProperty('TELEGRAM_CHAT_ID'), text } });
      prop.setProperty(key, 'ok'); setCell(o._row, 'notif_error', '');
    } catch (err) {
      prop.setProperty(key, 'fail'); setCell(o._row, 'notif_error', 'Gagal kirim: ' + event);
    }
  } finally { lock.releaseLock(); }
}

function retryNotif() {
  const all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).filter(k => k.indexOf('sent|') === 0 && all[k] === 'fail').forEach(k => { const [, id, ev] = k.split('|'); notify(id, ev); });
}

function score(all, id) {
  const r = all.filter(x => String(x.menu_id) === String(id));
  return { rating: r.length ? r.reduce((a, x) => a + Number(x.stars), 0) / r.length : 0, rating_count: r.length };
}

// Rating hanya untuk pesanan yang sudah PAID, satu per menu per pesanan.
function rate(p) {
  const n = Number(p.stars);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
    if (!o || o.payment_status !== 'PAID') throw Error('Rating bisa diisi setelah pembayaran dikonfirmasi');
    if (!Number.isInteger(n) || n < 1 || n > 5) throw Error('Bintang tidak valid');
    const item = rows('ORDER_ITEMS').find(i => i.order_id === o.order_id && String(i.menu_id) === String(p.menu_id));
    if (!item) throw Error('Menu tidak ada di pesanan ini');
    const old = rows('RATINGS').find(r => r.order_id === o.order_id && String(r.menu_id) === String(p.menu_id));
    if (old) book().getSheetByName('RATINGS').getRange(old._row, 4).setValue(n);
    else add('RATINGS', { rating_id: Utilities.getUuid(), order_id: o.order_id, menu_id: item.menu_id, stars: n, created_at: new Date() });
    return true;
  } finally { lock.releaseLock(); }
}

// Jalankan ini sekali: membuat semua tab, pengaturan, trigger, dan contoh menu.
function init() {
  setup();
  const menu = book().getSheetByName('MENU');
  if (menu.getLastRow() === 1) [
    ['M1', 'C1', 'Sate Taichan Original', '10 tusuk, sambal dan jeruk nipis', 25000, '', true, true, 1],
    ['M2', 'C1', 'Kulit Ayam', 'Kulit bakar gurih', 20000, '', true, false, 2],
    ['M3', 'C2', 'Es Teh', 'Teh manis dingin', 5000, '', true, false, 3]
  ].forEach(r => menu.appendRow(r));
}


/// fixing latest
const SPREADSHEET_ID = 'TEMPEL_ID_SPREADSHEET_DI_SINI';
let ssCache;
const book = () => ssCache || (ssCache = SpreadsheetApp.openById(SPREADSHEET_ID));
const clearCache = () => CacheService.getScriptCache().remove('data');

const SHEETS = {
  MENU: 'menu_id,category_id,name,description,price,image_url,is_available,is_recommended,sort_order',
  CATEGORIES: 'category_id,name,description,sort_order,is_active',
  'setting-dashboard': 'bagian,id,judul,teks,link_gambar,aktif',
  ORDERS: 'order_id,created_at,customer_name,customer_phone,delivery_method,delivery_address,delivery_note,order_note,subtotal,delivery_fee,total,payment_status,order_status,request_id,token,notif_error',
  ORDER_ITEMS: 'item_id,order_id,menu_id,menu_name,price,quantity,note,subtotal',
  SETTINGS: 'setting_key,setting_value',
  RATINGS: 'rating_id,order_id,menu_id,stars,created_at'
};
const TZ = 'Asia/Jakarta';

// Jalankan sekali dari editor.
function setup() {
  const ss = book();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(SHEETS[n].split(','));
  });
  const set = ss.getSheetByName('SETTINGS');
  if (set.getLastRow() === 1) [['outlet_name', 'Sate Taichan Eja'], ['outlet_address', ''], ['owner_whatsapp', ''], ['owner_delivery_fee', 0], ['expiry_minutes', 60], ['store_open', true]].forEach(r => set.appendRow(r));
  const cat = ss.getSheetByName('CATEGORIES');
  if (cat.getLastRow() === 1) [['C1', 'Sate', '', 1, true], ['C2', 'Minuman', '', 2, true]].forEach(r => cat.appendRow(r));
  const dash = ss.getSheetByName('setting-dashboard');
  if (dash.getLastRow() === 1) [
    ['logo', '', '', '', '', true],
    ['hero', '', 'Pedasnya bikin nagih!', 'Sate taichan favoritmu, fresh dibuat saat dipesan.', '', true],
    ['chatbot', '', '', '', '', true],
    ['promo', 'P1', 'Judul promo 1', 'Teks promo 1', '', false],
    ['promo', 'P2', 'Judul promo 2', 'Teks promo 2', '', false],
    ['promo', 'P3', 'Judul promo 3', 'Teks promo 3', '', false],
    ['menu', 'M1', '', '', '', true]
  ].forEach(r => dash.appendRow(r));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('retryNotif').timeBased().everyMinutes(10).create();
}

function rows(name) {
  const [h, ...d] = book().getSheetByName(name).getDataRange().getValues();
  return d.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _row: i + 2 }));
}
const yes = v => String(v).toUpperCase() === 'TRUE';
const clean = (v, max) => String(v || '').trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
function settings() { return rows('SETTINGS').reduce((o, r) => (o[r.setting_key] = r.setting_value, o), {}); }
function add(name, obj) {
  book().getSheetByName(name).appendRow(SHEETS[name].split(',').map(k => obj[k] === undefined ? '' : obj[k]));
}
function setCell(row, col, v) {
  book().getSheetByName('ORDERS').getRange(row, SHEETS.ORDERS.split(',').indexOf(col) + 1).setValue(v);
}

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const f = { getData, createOrder, getOrder, rate }[p.action];
    if (!f) throw Error('Aksi tidak dikenal');
    return out({ ok: true, data: f(p) });
  } catch (err) { return out({ ok: false, error: err.message }); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function getData() {
  const cache = CacheService.getScriptCache(), hit = cache.get('data');
  if (hit) return JSON.parse(hit);
  const data = readData();
  try { cache.put('data', JSON.stringify(data), 600); } catch (e) {} // batas cache 100 KB
  return data;
}

function readData() {
  const s = settings();
  const dash = rows('setting-dashboard').filter(d => yes(d.aktif))
    .map(d => ({ type: String(d.bagian).trim().toLowerCase(), id: String(d.id).trim(), title: d.judul, text: d.teks, image: String(d.link_gambar).trim() }));
  const one = t => dash.find(d => d.type === t) || {};
  const photo = id => (dash.find(d => d.type === 'menu' && d.id === String(id)) || {}).image;
  const sorted = a => a.sort((x, y) => x.sort_order - y.sort_order);
  const rt = rows('RATINGS');
  return {
    settings: { outlet_name: s.outlet_name, outlet_address: s.outlet_address, owner_whatsapp: s.owner_whatsapp, owner_delivery_fee: s.owner_delivery_fee, store_open: yes(s.store_open) },
    categories: sorted(rows('CATEGORIES').filter(c => yes(c.is_active))),
    menu: sorted(rows('MENU').filter(m => m.menu_id)).map(m => Object.assign(m, { is_available: yes(m.is_available), is_recommended: yes(m.is_recommended) }, score(rt, m.menu_id), photo(m.menu_id) ? { image_url: photo(m.menu_id) } : {})),
    logo: one('logo'), hero: one('hero'), chatbot: one('chatbot'),
    promos: dash.filter(d => d.type === 'promo').map(d => ({ title: d.title, description: d.text, image: d.image }))
  };
}

function createOrder(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id, token;
  try {
    const all = rows('ORDERS');
    if (!p.request_id) throw Error('request_id kosong');
    const dup = all.find(o => o.request_id === p.request_id);
    if (dup) return { order_id: dup.order_id, token: dup.token };
    const s = settings();
    if (!yes(s.store_open)) throw Error('Toko sedang tutup');
    const name = clean(p.name, 60), phone = String(p.phone || ''), address = clean(p.address, 300);
    if (!name || !/^(\+?62|0)8\d{7,12}$/.test(phone)) throw Error('Nama atau nomor WhatsApp tidak valid');
    if (['OWNER', 'GOJEK', 'PICKUP'].indexOf(p.method) < 0) throw Error('Metode tidak valid');
    if (p.method !== 'PICKUP' && !address) throw Error('Alamat wajib diisi');
    if (!Array.isArray(p.items) || !p.items.length || p.items.length > 30) throw Error('Keranjang tidak valid');
    const menu = rows('MENU');
    const items = p.items.map(i => {
      const m = menu.find(x => String(x.menu_id) === String(i.menu_id));
      const q = Number(i.qty), price = m && Number(m.price);
      if (!m || !yes(m.is_available)) throw Error('Ada menu yang habis, muat ulang halaman');
      if (!Number.isInteger(q) || q < 1 || q > 50 || !(price > 0)) throw Error('Jumlah atau harga tidak valid');
      return { menu_id: m.menu_id, menu_name: m.name, price, quantity: q, note: clean(i.note, 150), subtotal: price * q };
    });
    const subtotal = items.reduce((a, i) => a + i.subtotal, 0);
    const fee = p.method === 'OWNER' ? Number(s.owner_delivery_fee) || 0 : 0;
    const day = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
    const n = all.filter(o => String(o.order_id).indexOf('EJA-' + day) === 0).length + 1;
    id = 'EJA-' + day + '-' + ('000' + n).slice(-4);
    token = Utilities.getUuid();
    // Item ditulis dulu: pesanan baru dianggap ada setelah baris ORDERS tersimpan.
    items.forEach(i => add('ORDER_ITEMS', Object.assign({ item_id: Utilities.getUuid(), order_id: id }, i)));
    add('ORDERS', { order_id: id, created_at: new Date(), customer_name: name, customer_phone: "'" + phone, delivery_method: p.method, delivery_address: p.method === 'PICKUP' ? '' : address, delivery_note: clean(p.delivery_note, 150), order_note: clean(p.order_note, 200), subtotal, delivery_fee: fee, total: subtotal + fee, payment_status: 'PENDING', order_status: 'ORDER_RECEIVED', request_id: p.request_id, token });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  notify(id, 'PESANAN BARU');
  return { order_id: id, token };
}

function getOrder(p) {
  const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
  if (!o) throw Error('Pesanan tidak ditemukan');
  if (o.payment_status === 'PENDING' && o.order_status === 'ORDER_RECEIVED' && Date.now() - o.created_at > (Number(settings().expiry_minutes) || 60) * 6e4) {
    setCell(o._row, 'payment_status', 'EXPIRED'); o.payment_status = 'EXPIRED';
  }
  const ratings = {};
  rows('RATINGS').filter(r => r.order_id === o.order_id).forEach(r => ratings[r.menu_id] = r.stars);
  return { ratings, order_id: o.order_id, created_at: Utilities.formatDate(o.created_at, TZ, 'dd/MM/yyyy HH:mm') + ' WIB', customer_name: o.customer_name, delivery_method: o.delivery_method, total: o.total, payment_status: o.payment_status, order_status: o.order_status, items: rows('ORDER_ITEMS').filter(i => i.order_id === o.order_id) };
}

// Owner mengubah status langsung di sheet ORDERS; tidak ada endpoint publik untuk ini.
function onStatusEdit(e) {
  clearCache(); // setiap edit di spreadsheet langsung memperbarui data
  const s = e.range.getSheet();
  if (s.getName() !== 'ORDERS' || e.range.getRow() < 2) return;
  const col = s.getRange(1, e.range.getColumn()).getValue(), v = e.value;
  const ok = (col === 'payment_status' && ['PAID', 'CANCELLED'].indexOf(v) >= 0) || (col === 'order_status' && ['CONFIRMED', 'PREPARING', 'READY', 'COMPLETED', 'CANCELLED'].indexOf(v) >= 0);
  if (ok) notify(s.getRange(e.range.getRow(), 1).getValue(), col + ': ' + v);
}

function notify(id, event) {
  const prop = PropertiesService.getScriptProperties(), key = 'sent|' + id + '|' + event;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop.getProperty(key) === 'ok') return;
    const o = rows('ORDERS').find(x => x.order_id === id);
    const items = rows('ORDER_ITEMS').filter(i => i.order_id === id).map(i => '- ' + i.menu_name + ' x' + i.quantity + ' = Rp' + i.subtotal + (i.note ? ' (' + i.note + ')' : '')).join('\n');
    const text = ['🍢 ' + event + ' #' + id, o.customer_name + ' / ' + o.customer_phone, o.delivery_method + ' ' + o.delivery_address, o.delivery_note, items, o.order_note, 'Subtotal Rp' + o.subtotal, 'Ongkir Rp' + o.delivery_fee, 'TOTAL Rp' + o.total, 'Bayar: ' + o.payment_status, 'Status: ' + o.order_status].filter(String).join('\n');
    try {
      UrlFetchApp.fetch('https://api.telegram.org/bot' + prop.getProperty('TELEGRAM_TOKEN') + '/sendMessage', { method: 'post', payload: { chat_id: prop.getProperty('TELEGRAM_CHAT_ID'), text } });
      prop.setProperty(key, 'ok'); setCell(o._row, 'notif_error', '');
    } catch (err) {
      prop.setProperty(key, 'fail'); setCell(o._row, 'notif_error', 'Gagal kirim: ' + event);
    }
  } finally { lock.releaseLock(); }
}

function retryNotif() {
  const all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).filter(k => k.indexOf('sent|') === 0 && all[k] === 'fail').forEach(k => { const [, id, ev] = k.split('|'); notify(id, ev); });
}

function score(all, id) {
  const r = all.filter(x => String(x.menu_id) === String(id));
  return { rating: r.length ? r.reduce((a, x) => a + Number(x.stars), 0) / r.length : 0, rating_count: r.length };
}

// Rating hanya untuk pesanan yang sudah PAID, satu per menu per pesanan.
function rate(p) {
  const n = Number(p.stars);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = rows('ORDERS').find(x => x.order_id === p.id && x.token === p.token);
    if (!o || o.payment_status !== 'PAID') throw Error('Rating bisa diisi setelah pembayaran dikonfirmasi');
    if (!Number.isInteger(n) || n < 1 || n > 5) throw Error('Bintang tidak valid');
    const item = rows('ORDER_ITEMS').find(i => i.order_id === o.order_id && String(i.menu_id) === String(p.menu_id));
    if (!item) throw Error('Menu tidak ada di pesanan ini');
    const old = rows('RATINGS').find(r => r.order_id === o.order_id && String(r.menu_id) === String(p.menu_id));
    if (old) book().getSheetByName('RATINGS').getRange(old._row, 4).setValue(n);
    else add('RATINGS', { rating_id: Utilities.getUuid(), order_id: o.order_id, menu_id: item.menu_id, stars: n, created_at: new Date() });
    clearCache();
    return true;
  } finally { lock.releaseLock(); }
}

// Jalankan ini sekali: membuat semua tab, pengaturan, trigger, dan contoh menu.
function init() {
  setup();
  const menu = book().getSheetByName('MENU');
  if (menu.getLastRow() === 1) [
    ['M1', 'C1', 'Sate Taichan Original', '10 tusuk, sambal dan jeruk nipis', 25000, '', true, true, 1],
    ['M2', 'C1', 'Kulit Ayam', 'Kulit bakar gurih', 20000, '', true, false, 2],
    ['M3', 'C2', 'Es Teh', 'Teh manis dingin', 5000, '', true, false, 3]
  ].forEach(r => menu.appendRow(r));
}
