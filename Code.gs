/**
 * Luxury Shine Kit: complete backend (Google Apps Script, bound to your Google Sheet)
 * Sheets (auto-created by setup): Orders, Products, Categories, Banners, Settings, Content, Zones, Invoices
 * Script property required: ADMIN_KEY (admin password)
 * After ANY change to this file: Deploy > Manage deployments > Edit > New version > Deploy.
 */
const IMAGE_FOLDER = 'LuxuryShineKit Images';
const NOTIFY_EMAIL = ''; // optional: email alert for every new order

const TABLES = {
  orders: { n: 'Orders', h: ['Order ID', 'Date & Time', 'Name', 'Phone', 'Division', 'District', 'Upazila/Thana', 'Local Area', 'Address Details', 'Full Address', 'Delivery Zone', 'Payment', 'Items', 'Subtotal (৳)', 'Delivery (৳)', 'Total (৳)', 'Status', 'Notes', 'Discount (৳)', 'Invoice No', 'Stock Applied', 'Items JSON', 'Source', 'Courier', 'Tracking ID', 'History', 'Coupon'] },
  products: { n: 'Products', h: ['ID', 'Active', 'Category', 'Name', 'Price', 'Icon', 'Image', 'Warranty', 'Items', 'Description', 'Sort', 'Subcategory', 'Images', 'Stock', 'Delivery Type', 'Delivery Charge', 'Cost Price'] },
  cats: { n: 'Categories', h: ['ID', 'Name', 'Parent', 'Sort', 'Active'] },
  banners: { n: 'Banners', h: ['ID', 'Active', 'Image', 'Alt Text', 'Link', 'Sort'] },
  settings: { n: 'Settings', h: ['Key', 'Value'] },
  content: { n: 'Content', h: ['ID', 'Type', 'Title', 'Text', 'Extra', 'Image', 'Sort', 'Active'] },
  zones: { n: 'Zones', h: ['ID', 'Scope', 'Name', 'Charge', 'Active'] },
  invoices: { n: 'Invoices', h: ['Invoice No', 'Order ID', 'Date', 'Customer', 'Phone', 'Address', 'Items JSON', 'Subtotal', 'Delivery', 'Discount', 'Total', 'Status', 'Token'] },
  coupons: { n: 'Coupons', h: ['Code', 'Type', 'Value', 'Min Order', 'Max Discount', 'Used', 'Active'] }
};
const STATUSES = ['New', 'Confirmed', 'Shipped', 'Delivered', 'Cancelled'];
const ICONS = ['can', 'bottle', 'jug', 'brush', 'towel', 'light', 'horn', 'wire', 'box'];
const SETTINGS_DEF = {
  site_name: 'Luxury Shine Kit', tagline: 'গাড়ি ও বাইকের কেয়ার প্রোডাক্ট', logo: 'logo.png', brand_color: '#d71920',
  phone: '01806-743758', whatsapp: '8801806743758', email: '', address: 'মামুন মেনশন (৩য় তলা), দেওয়ানহাট, চট্টগ্রাম',
  map_link: 'https://maps.google.com/?q=Mamun+Mansion+Dewanhat+Chattogram', hours: '',
  topbar: 'চট্টগ্রামে দ্রুত ডেলিভারি · সারা বাংলাদেশে ক্যাশ অন ডেলিভারি',
  hero_eyebrow: 'গাড়ি ও বাইকের কেয়ার প্রোডাক্ট', hero_title: 'আপনার গাড়ি হোক {শোরুমের মতো} ঝকঝকে',
  hero_sub: 'বাইক, কার ও সিএনজির কম্বো প্যাকেজ, কেয়ার প্রোডাক্ট, ফগ লাইট ও হর্ন — সারা বাংলাদেশে ক্যাশ অন ডেলিভারি।', hero_cta: 'সব প্রোডাক্ট দেখুন',
  marquee: 'কম্বো প্যাকেজে ফ্রি ডেলিভারি ✦ ১০০% অরিজিনাল ✦ ৭ দিনের রিটার্ন ✦ ক্যাশ অন ডেলিভারি',
  footer_about: 'গাড়ির যত্নে প্রিমিয়াম প্রোডাক্ট, সারা বাংলাদেশে হোম ডেলিভারি।', copyright: '© 2026 Luxury Shine Kit. All rights reserved.',
  banner_autoplay: 'on', banner_interval: '4.5',
  delivery_default: '130', low_stock: '5', stock_deduct: 'placed',
  invoice_prefix: 'INV', invoice_footer: 'আমাদের সাথে কেনাকাটার জন্য ধন্যবাদ।',
  steadfast_key: '', steadfast_secret: ''
};
const COMBO_CATS = ['bk', 'cr', 'cn', 'ls'];
let MEMO = {}, HM = {}, HC = null; // per-execution memo of sheet objects + header rows; HC = headers cached across executions (10 min)
function reset_() { MEMO = {}; HM = {}; HC = null; }

/* ================= entry points ================= */
function doGet(e) {
  reset_();
  const p = (e && e.parameter) || {};
  if (p.action === 'site' || p.action === 'products') return json_(Object.assign({ ok: true }, siteData_()));
  if (p.action === 'invoice') return json_(invoicePublic_(p.no, p.phone, p.t));
  if (p.action === 'coupon') return json_(checkCoupon_(p.code, Number(p.subtotal) || 0));
  if (p.action === 'track') return json_(trackPublic_(p.q));
  return json_({ ok: true, service: 'Luxury Shine Kit' });
}

function doPost(e) {
  reset_();
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request' }); }
  return d.action ? admin_(d) : order_(d);
}

function setup() {
  reset_();
  CacheService.getScriptCache().remove('hm');
  Object.keys(TABLES).forEach(k => tbl_(k));
  migrateProducts_();
  folder_();
}

/* ================= tables ================= */
function tbl_(key) {
  if (MEMO[key]) return MEMO[key];
  const T = TABLES[key], ss = SpreadsheetApp.getActiveSpreadsheet(), cch = CacheService.getScriptCache();
  if (HC === null) { const c = cch.get('hm'); HC = c ? JSON.parse(c) : {}; }
  let sh = ss.getSheetByName(T.n);
  if (sh && HC[key]) { HM[key] = HC[key]; MEMO[key] = sh; return sh; } // fast path: structure already verified recently
  if (key === 'orders' && sh && sh.getLastRow() > 0 && String(sh.getRange(1, 5).getValue()) !== 'Division') {
    sh.setName('Orders (old) ' + Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyyMMdd-HHmm'));
    sh = null;
  }
  if (!sh) sh = ss.insertSheet(T.n);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, T.h.length).setValues([T.h]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#d71920');
    sh.setFrozenRows(1);
    if (key === 'orders') sh.getRange('D:D').setNumberFormat('@');
    HM[key] = T.h.slice();
    seed_(key, sh);
  } else {
    const cur = headers_(sh);
    let c = cur.length;
    T.h.forEach(h => { if (cur.indexOf(h) < 0) { c++; cur.push(h); sh.getRange(1, c).setValue(h).setFontWeight('bold').setFontColor('#ffffff').setBackground('#d71920'); } });
    HM[key] = cur;
  }
  MEMO[key] = sh;
  HC[key] = HM[key];
  try { cch.put('hm', JSON.stringify(HC), 600); } catch (e) { /* ignore */ }
  return sh;
}
function headers_(sh) {
  const n = sh.getLastColumn();
  if (n < 1) return [];
  const v = sh.getRange(1, 1, 1, n).getValues()[0].map(String);
  while (v.length && v[v.length - 1] === '') v.pop();
  return v;
}
function hdr_(key) { tbl_(key); return HM[key]; }
function rows_(key) {
  const sh = tbl_(key), h = HM[key], n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, h.length).getValues().map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function addRow_(key, obj) {
  const sh = tbl_(key), h = HM[key];
  sh.appendRow(h.map(k => obj[k] === undefined ? '' : obj[k]));
  return sh.getLastRow();
}
function patch_(key, row, obj) {
  const sh = tbl_(key), h = HM[key];
  Object.keys(obj).forEach(k => { const c = h.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(obj[k]); });
}
function colOf_(key, name) { return hdr_(key).indexOf(name) + 1; }
function bust_() { const c = CacheService.getScriptCache(); c.remove('site'); c.remove('cfg'); }
// settings + delivery zones, cached for 10 minutes (cleared whenever the admin saves anything)
function cfg_() {
  const c = CacheService.getScriptCache(), hit = c.get('cfg');
  if (hit) return JSON.parse(hit);
  const o = { settings: settings_(), zones: zones_().filter(z => z.active) };
  try { c.put('cfg', JSON.stringify(o), 600); } catch (e) { /* ignore */ }
  return o;
}

function seed_(key, sh) {
  let rows = [];
  if (key === 'cats') {
    rows = [['bk', 'বাইক কম্বো', '', 10, 'Y'], ['cr', 'কার কম্বো', '', 20, 'Y'], ['cn', 'সিএনজি কম্বো', '', 30, 'Y'], ['ls', 'LS স্পেশাল কিট', '', 40, 'Y'],
      ['chem', 'স্প্রে, শ্যাম্পু ও কেমিক্যাল', '', 50, 'Y'], ['oil', 'ইঞ্জিন অয়েল ও ফুয়েল', '', 60, 'Y'], ['tool', 'ব্রাশ ও ক্লিনিং টুলস', '', 70, 'Y'],
      ['light', 'ফগ লাইট', '', 80, 'Y'], ['horn', 'হর্ন', '', 90, 'Y'], ['cng', 'সিএনজি পার্টস', '', 100, 'Y']];
  } else if (key === 'banners') {
    rows = [['B1', 'Y', 'banners/b1-1600.jpg', 'বাইক কিংবা কার গাড়ির কেয়ারের পণ্য এক জায়গায়', '', 10], ['B2', 'Y', 'banners/b2-1600.jpg', 'গাড়ির যত্নে ১০০ তে ১০০', '', 20],
      ['B3', 'Y', 'banners/b3-1600.jpg', 'ফগ লাইটে ১ বছরের ওয়ারেন্টি', '', 30], ['B4', 'Y', 'banners/b4-1600.jpg', 'আপনার শখের গাড়ির যত্ন হোক নিজ হাতেই', '', 40]];
  } else if (key === 'settings') {
    rows = Object.keys(SETTINGS_DEF).map(k => [k, SETTINGS_DEF[k]]);
  } else if (key === 'content') {
    rows = [['F1', 'faq', 'ডেলিভারি চার্জ কত?', 'চট্টগ্রামে ৳৮০ এবং চট্টগ্রামের বাইরে ৳১৩০। ফ্রি ডেলিভারি চিহ্নিত প্রোডাক্ট ও কম্বো প্যাকেজে ডেলিভারি ফ্রি।', '', 10, 'Y'],
      ['F2', 'faq', 'কীভাবে টাকা দেব?', 'শুধু ক্যাশ অন ডেলিভারি। পণ্য হাতে পেয়ে ডেলিভারি ম্যানকে টাকা দিন, অগ্রিম কিছু দিতে হবে না।', '', 20, 'Y'],
      ['F3', 'faq', 'প্রোডাক্ট পছন্দ না হলে কী করব?', '৭ দিনের মধ্যে আমাদের জানান, রিটার্ন পলিসি অনুযায়ী ব্যবস্থা নেওয়া হবে।', '', 30, 'Y'],
      ['R1', 'review', 'রাফিউল, ঢাকা', 'গাড়ির কালার একদম নতুনের মতো লাগছে। ডেলিভারিও দ্রুত পেয়েছি।', '5', 10, 'Y'],
      ['R2', 'review', 'তানভীর, চট্টগ্রাম', 'কিটটা দারুণ ভ্যালু ফর মানি। টায়ার ড্রেসিং-এর শাইন অসাধারণ।', '5', 20, 'Y'],
      ['R3', 'review', 'নাজমুল, সিলেট', 'ক্যাশ অন ডেলিভারিতে ভরসা পেলাম। প্যাকেজিং খুব ভালো ছিল।', '4', 30, 'Y']];
  } else if (key === 'zones') {
    rows = [['Z1', 'district', 'চট্টগ্রাম', 80, 'Y']];
  }
  if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function migrateProducts_() {
  rows_('products').forEach(r => {
    const p = {};
    if (String(r['Delivery Type']).trim() === '') p['Delivery Type'] = COMBO_CATS.indexOf(String(r.Category)) >= 0 ? 'free' : 'paid';
    if (Object.keys(p).length) patch_('products', r._row, p);
  });
}

/* ================= settings / catalog ================= */
function settings_() {
  const o = Object.assign({}, SETTINGS_DEF);
  rows_('settings').forEach(r => { if (Object.prototype.hasOwnProperty.call(SETTINGS_DEF, r.Key)) o[r.Key] = String(r.Value); });
  return o;
}
function saveSettings_(vals) {
  const sh = tbl_('settings'), existing = {};
  rows_('settings').forEach(r => existing[r.Key] = r._row);
  Object.keys(vals || {}).forEach(k => {
    if (!Object.prototype.hasOwnProperty.call(SETTINGS_DEF, k)) return;
    const v = clean_(vals[k], 700);
    if (existing[k]) sh.getRange(existing[k], 2).setValue(v); else sh.appendRow([k, v]);
  });
}
function imagesOf_(o) {
  const l = String(o.Images || '').split('|').map(s => s.trim()).filter(Boolean);
  return l.length ? l : (String(o.Image || '').trim() ? [String(o.Image).trim()] : []);
}
function prod_(o) {
  const st = o.Stock === '' || o.Stock == null ? null : Math.max(0, Number(o.Stock) || 0);
  return {
    id: String(o.ID).trim(), active: String(o.Active).trim().toUpperCase() !== 'N', cat: String(o.Category).trim(), sub: String(o.Subcategory || '').trim(),
    name: String(o.Name).trim(), price: Number(o.Price) || 0, icon: String(o.Icon || '').trim(), imgs: imagesOf_(o),
    warranty: String(o.Warranty).trim().toUpperCase() === 'Y', items: o.Items ? String(o.Items).split('|').map(s => s.trim()).filter(Boolean) : [],
    desc: String(o.Description || '').trim(), sort: Number(o.Sort) || 0, stock: st,
    dt: dtype_(o), dc: Number(o['Delivery Charge']) || 0, cost: Number(o['Cost Price']) || 0, row: o._row
  };
}
// blank Delivery Type: combo categories default to free delivery, everything else to paid
function dtype_(o) {
  const v = String(o['Delivery Type']).trim().toLowerCase();
  if (v === 'free' || v === 'paid') return v;
  return COMBO_CATS.indexOf(String(o.Category).trim()) >= 0 ? 'free' : 'paid';
}
function products_() {
  return rows_('products').map(prod_).filter(p => p.id).sort((a, b) => (a.sort - b.sort) || (a.row - b.row));
}
function cats_() {
  return rows_('cats').filter(r => String(r.ID).trim()).map(r => ({ id: String(r.ID).trim(), name: String(r.Name), parent: String(r.Parent || '').trim(), sort: Number(r.Sort) || 0, active: String(r.Active).trim().toUpperCase() !== 'N', row: r._row }))
    .sort((a, b) => (a.sort - b.sort) || (a.row - b.row));
}
function banners_() {
  return rows_('banners').filter(r => String(r.ID).trim()).map(r => ({ id: String(r.ID).trim(), active: String(r.Active).trim().toUpperCase() !== 'N', img: String(r.Image).trim(), alt: String(r['Alt Text'] || ''), link: String(r.Link || ''), sort: Number(r.Sort) || 0, row: r._row }))
    .sort((a, b) => (a.sort - b.sort) || (a.row - b.row));
}
function content_() {
  return rows_('content').filter(r => String(r.ID).trim()).map(r => ({ id: String(r.ID).trim(), type: String(r.Type).trim(), title: String(r.Title || ''), text: String(r.Text || ''), extra: String(r.Extra || ''), img: String(r.Image || '').trim(), sort: Number(r.Sort) || 0, active: String(r.Active).trim().toUpperCase() !== 'N', row: r._row }))
    .sort((a, b) => (a.sort - b.sort) || (a.row - b.row));
}
function zones_() {
  return rows_('zones').filter(r => String(r.ID).trim()).map(r => ({ id: String(r.ID).trim(), scope: String(r.Scope).trim(), name: String(r.Name).trim(), charge: Number(r.Charge) || 0, active: String(r.Active).trim().toUpperCase() !== 'N', row: r._row }));
}
function coupons_() {
  return rows_('coupons').filter(r => String(r.Code || '').trim()).map(r => ({
    code: String(r.Code).trim().toUpperCase(),
    type: String(r.Type || 'fixed').trim() === 'percent' ? 'percent' : 'fixed',
    value: Math.max(0, Number(r.Value) || 0),
    minOrder: Math.max(0, Number(r['Min Order']) || 0),
    maxDiscount: Math.max(0, Number(r['Max Discount']) || 0),
    used: Math.max(0, Number(r.Used) || 0),
    active: String(r.Active).trim().toUpperCase() !== 'N',
    row: r._row
  }));
}
function checkCoupon_(code, subtotal) {
  const c = String(code || '').trim().toUpperCase();
  if (!c) return { ok: false, error: 'কুপন কোড দিন' };
  const hit = coupons_().filter(x => x.code === c && x.active)[0];
  if (!hit) return { ok: false, error: 'অকার্যকর বা বন্ধ কুপন কোড' };
  if (hit.minOrder > 0 && subtotal < hit.minOrder) return { ok: false, error: 'সর্বনিম্ন অর্ডার ৳' + hit.minOrder + ' হতে হবে' };
  let disc = hit.type === 'percent' ? Math.round(subtotal * hit.value / 100) : Math.round(hit.value);
  if (hit.maxDiscount > 0 && disc > hit.maxDiscount) disc = hit.maxDiscount;
  if (disc > subtotal) disc = subtotal;
  return { ok: true, code: hit.code, discount: disc, type: hit.type, value: hit.value };
}
function bumpCoupon_(code) {
  const c = String(code || '').trim().toUpperCase();
  if (!c) return;
  const hit = coupons_().filter(x => x.code === c)[0];
  if (hit) patch_('coupons', hit.row, { Used: hit.used + 1 });
}
function siteData_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('site');
  if (hit) return JSON.parse(hit);
  const pubSet = Object.assign({}, settings_());
  delete pubSet.steadfast_key; delete pubSet.steadfast_secret;
  const out = {
    settings: pubSet,
    cats: cats_().filter(c => c.active),
    banners: banners_().filter(b => b.active && b.img),
    content: content_().filter(c => c.active),
    zones: zones_().filter(z => z.active),
    products: products_().filter(p => p.active && p.price > 0)
  };
  try { cache.put('site', JSON.stringify(out), 90); } catch (e) { /* too large: skip cache */ }
  return out;
}

/* ================= delivery ================= */
function zoneCharge_(division, district, zones, set) {
  const d = zones.filter(z => z.active && z.scope === 'district' && z.name === district)[0];
  if (d) return d.charge;
  const v = zones.filter(z => z.active && z.scope === 'division' && z.name === division)[0];
  if (v) return v.charge;
  return Number(set.delivery_default) || 0;
}
// One delivery fee per order: the highest fee among paid-delivery items; 0 when every item has free delivery.
function deliveryFor_(lines, division, district, zones, set) {
  let fee = 0;
  lines.forEach(l => {
    if (l.p.dt === 'free') return;
    const c = l.p.dc > 0 ? l.p.dc : zoneCharge_(division, district, zones, set);
    if (c > fee) fee = c;
  });
  return fee;
}

/* ================= customer orders ================= */
function order_(d) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    if (d.hp) return json_({ ok: true, orderId: 'LSK-0000' });
    const rid = String(d.rid || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 40), cch = CacheService.getScriptCache();
    if (rid) { const hit = cch.get('rid_' + rid); if (hit) return json_(JSON.parse(hit)); } // safe retry: same request never creates a second order
    const name = clean_(d.name, 80), phone = phone_(d.phone);
    const division = clean_(d.division, 40), district = clean_(d.district, 40), upazila = clean_(d.upazila, 60);
    const area = clean_(d.area, 100), details = clean_(d.address, 250);
    if (!name || !division || !district || !upazila || !area || !details || !/^01[3-9]\d{8}$/.test(phone)) return json_({ ok: false, error: 'Invalid order details' });
    const want = {};
    (Array.isArray(d.items) ? d.items : []).forEach(i => {
      const id = String(i.id || '').trim(), q = Math.floor(Number(i.q));
      if (id && q >= 1 && q <= 99) want[id] = (want[id] || 0) + q;
    });
    const ids = Object.keys(want);
    if (!ids.length) return json_({ ok: false, error: 'Empty cart' });
    const pm = {};
    products_().forEach(p => pm[p.id] = p);
    const lines = [];
    for (let k = 0; k < ids.length; k++) {
      const p = pm[ids[k]], q = want[ids[k]];
      if (!p || !p.active || p.price <= 0) return json_({ ok: false, code: 'UNAVAILABLE', id: ids[k], error: 'একটি প্রোডাক্ট এখন পাওয়া যাচ্ছে না' });
      if (p.stock !== null && p.stock < q) return json_({ ok: false, code: 'STOCK', id: p.id, stock: p.stock, error: p.stock > 0 ? p.name + ': মাত্র ' + p.stock + 'টি স্টকে আছে' : p.name + ': স্টক শেষ' });
      lines.push({ p: p, q: q });
    }
    const cf = cfg_(), set = cf.settings, zones = cf.zones;
    const subtotal = lines.reduce((s, l) => s + l.p.price * l.q, 0);
    const delivery = deliveryFor_(lines, division, district, zones, set);
    let discount = 0, couponCode = '';
    if (d.coupon) {
      const ck = checkCoupon_(d.coupon, subtotal);
      if (ck.ok) { discount = ck.discount; couponCode = ck.code; }
    }
    const total = Math.max(0, subtotal + delivery - discount);
    const res = commit_({ name: name, phone: phone, division: division, district: district, upazila: upazila, area: area, details: details, zone: zoneLabel_(district, zones),
      lines: lines.map(l => ({ id: l.p.id, n: l.p.name, q: l.q, price: l.p.price, stock: l.p.stock, row: l.p.row })),
      subtotal: subtotal, delivery: delivery, discount: discount, total: total, status: 'New', payment: 'Cash on Delivery', invStatus: 'COD Due', source: 'Website',
      coupon: couponCode, deduct: set.stock_deduct !== 'confirmed' }, set);
    if (couponCode) bumpCoupon_(couponCode);
    const out = { ok: true, orderId: res.orderId, invoiceNo: res.invoiceNo, token: res.token, subtotal: subtotal, delivery: delivery, total: total };
    if (rid) { try { cch.put('rid_' + rid, JSON.stringify(out), 900); } catch (e) { /* ignore */ } }
    if (NOTIFY_EMAIL) {
      try { MailApp.sendEmail(NOTIFY_EMAIL, 'New order ' + res.orderId + ' (৳' + total + ')', [res.orderId, res.invoiceNo, name, phone, res.full, lines.map(l => l.p.name + ' x ' + l.q).join(', '), 'Total: ' + total].join('\n')); } catch (e) { /* ignore mail errors */ }
    }
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally { lock.releaseLock(); }
}

// Writes one order + its invoice, deducts stock when asked. Used by website orders and admin-created invoices.
function commit_(c, set) {
  const props = PropertiesService.getScriptProperties(), pv = props.getProperties();
  const n = Number(pv.orderCount || 0) + 1, m = Number(pv.invoiceCount || 0) + 1;
  props.setProperties({ orderCount: String(n), invoiceCount: String(m) });
  const orderId = 'LSK-' + ('0000' + n).slice(-4);
  const invoiceNo = (set.invoice_prefix || 'INV') + '-' + Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy') + '-' + ('0000' + m).slice(-4);
  const full = [c.details, c.area, c.upazila, c.district, c.division].filter(Boolean).join(', ');
  const itemsJson = JSON.stringify(c.lines.map(l => ({ id: l.id || '', n: l.n, q: l.q, p: l.price })));
  const itemsText = c.lines.map(l => l.n + ' × ' + l.q + ' = ৳' + (l.price * l.q)).join(' | ');
  if (c.deduct) { // one write per product, even if the same product appears on several lines
    const agg = {};
    c.lines.forEach(l => { if (l.id && l.stock !== null && l.stock !== undefined && l.row) { const a = agg[l.id] || (agg[l.id] = { row: l.row, stock: l.stock, q: 0 }); a.q += l.q; } });
    const ids = Object.keys(agg);
    if (ids.length) { const ci = colOf_('products', 'Stock'), psh = tbl_('products'); ids.forEach(id => psh.getRange(agg[id].row, ci).setValue(Math.max(0, agg[id].stock - agg[id].q))); }
  }
  const initHist = JSON.stringify([{ t: now_(), m: (c.source === 'Admin' ? 'অ্যাডমিন ইনভয়েস তৈরি' : 'ওয়েবসাইট অর্ডার তৈরি') + (c.coupon ? ' · কুপন ' + c.coupon : '') }]);
  const row = addRow_('orders', { 'Order ID': orderId, 'Date & Time': now_(), Name: c.name, Phone: c.phone, Division: c.division, District: c.district, 'Upazila/Thana': c.upazila, 'Local Area': c.area,
    'Address Details': c.details, 'Full Address': full, 'Delivery Zone': c.zone, Payment: c.payment, Items: itemsText, 'Subtotal (৳)': c.subtotal, 'Delivery (৳)': c.delivery,
    'Total (৳)': c.total, Status: c.status, Notes: '', 'Discount (৳)': c.discount, 'Invoice No': invoiceNo, 'Stock Applied': c.deduct ? 'Y' : 'N', 'Items JSON': itemsJson, Source: c.source,
    Courier: '', 'Tracking ID': '', History: initHist, Coupon: c.coupon || '' });
  tbl_('orders').getRange(row, colOf_('orders', 'Phone')).setNumberFormat('@').setValue(c.phone);
  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const irow = addRow_('invoices', { 'Invoice No': invoiceNo, 'Order ID': orderId, Date: now_(), Customer: c.name, Phone: c.phone, Address: full, 'Items JSON': itemsJson, Subtotal: c.subtotal,
    Delivery: c.delivery, Discount: c.discount, Total: c.total, Status: c.invStatus, Token: token });
  tbl_('invoices').getRange(irow, colOf_('invoices', 'Phone')).setNumberFormat('@').setValue(c.phone);
  bust_();
  return { orderId: orderId, invoiceNo: invoiceNo, token: token, full: full };
}

// Admin-created invoice (phone / walk-in orders): creates the order and its invoice together.
function createOrder_(o) {
  if (!o) throw new Error('No data');
  const name = clean_(o.name, 80), phone = phone_(o.phone);
  if (!name) throw new Error('গ্রাহকের নাম দিন');
  if (!/^01[3-9]\d{8}$/.test(phone)) throw new Error('সঠিক ১১ ডিজিটের মোবাইল নম্বর দিন');
  const division = clean_(o.division, 40), district = clean_(o.district, 40), upazila = clean_(o.upazila, 60), area = clean_(o.area, 100), details = clean_(o.details, 250);
  const raw = Array.isArray(o.lines) ? o.lines.slice(0, 40) : [];
  if (!raw.length) throw new Error('কমপক্ষে একটি আইটেম যোগ করুন');
  const pm = {};
  products_().forEach(p => pm[p.id] = p);
  const want = {};
  const lines = raw.map(l => {
    const q = Math.floor(Number(l.q)), price = Number(l.p), id = String(l.id || '').trim();
    if (!(q >= 1 && q <= 9999)) throw new Error('পরিমাণ সঠিক নয়');
    if (!(price >= 0)) throw new Error('দাম সঠিক নয়');
    let p = null;
    if (id) { p = pm[id]; if (!p) throw new Error('প্রোডাক্ট পাওয়া যায়নি: ' + id); want[id] = (want[id] || 0) + q; }
    const n = clean_(l.n || (p && p.name), 150);
    if (!n) throw new Error('আইটেমের নাম দিন');
    return { id: id, n: n, q: q, price: price, stock: p ? p.stock : null, row: p ? p.row : 0 };
  });
  const status = ['New', 'Confirmed', 'Shipped', 'Delivered'].indexOf(o.status) >= 0 ? o.status : 'New';
  const set = settings_();
  const deduct = set.stock_deduct !== 'confirmed' || status !== 'New';
  if (deduct) Object.keys(want).forEach(id => { const p = pm[id]; if (p.stock !== null && p.stock < want[id]) throw new Error(p.name + ': স্টকে মাত্র ' + p.stock + 'টি আছে'); });
  const subtotal = lines.reduce((s, l) => s + l.price * l.q, 0);
  const delivery = Math.max(0, Math.round(Number(o.delivery) || 0)), discount = Math.max(0, Math.round(Number(o.discount) || 0));
  if (discount > subtotal + delivery) throw new Error('ছাড় মোট টাকার বেশি হতে পারে না');
  const total = subtotal + delivery - discount, paid = !!o.paid;
  const res = commit_({ name: name, phone: phone, division: division, district: district, upazila: upazila, area: area, details: details,
    zone: district ? 'অ্যাডমিন ইনভয়েস (' + district + ')' : 'অ্যাডমিন ইনভয়েস', lines: lines, subtotal: subtotal, delivery: delivery, discount: discount, total: total,
    status: status, payment: paid ? 'Paid' : 'Cash on Delivery', invStatus: paid ? 'Paid' : 'COD Due', source: 'Admin', coupon: clean_(o.coupon, 30).toUpperCase(), deduct: deduct }, set);
  if (o.coupon) bumpCoupon_(o.coupon);
  return { orderId: res.orderId, invoiceNo: res.invoiceNo, token: res.token, subtotal: subtotal, delivery: delivery, discount: discount, total: total };
}

function zoneLabel_(district, zones) {
  return zones.some(z => z.active && z.scope === 'district' && z.name === district) ? district + ' (বিশেষ জোন)' : 'সাধারণ জোন';
}

/* ================= stock ================= */
function stockOp_(lines, sign) {
  const sh = tbl_('products'), ci = colOf_('products', 'Stock'), map = {}, agg = {};
  rows_('products').forEach(r => map[String(r.ID).trim()] = r);
  lines.forEach(l => { agg[l.id] = (agg[l.id] || 0) + l.q; }); // same product on several lines: add up first
  const tracked = r => r && r.Stock !== '' && r.Stock != null;
  if (sign < 0) Object.keys(agg).forEach(id => { const r = map[id]; if (tracked(r) && Number(r.Stock) < agg[id]) throw new Error(String(r.Name) + ': স্টক যথেষ্ট নয়'); });
  Object.keys(agg).forEach(id => { const r = map[id]; if (tracked(r)) sh.getRange(r._row, ci).setValue(Math.max(0, Number(r.Stock) + sign * agg[id])); });
}

/* ================= admin API ================= */
function auth_(d) {
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails') || 0);
  if (fails >= 8) return 'Too many wrong attempts. Try again in 10 minutes.';
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key) return 'ADMIN_KEY is not set in Script properties.';
  if (String(d.key || '') !== key) { cache.put('fails', String(fails + 1), 600); return 'Wrong password'; }
  cache.remove('fails');
  return null;
}

function admin_(d) {
  const bad = auth_(d);
  if (bad) return json_({ ok: false, error: bad });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    switch (d.action) {
      case 'login': return json_({ ok: true });
      case 'bootstrap': return json_({ ok: true, orders: readOrders_(), invoices: readInvoices_(), products: products_(), cats: cats_(), banners: banners_(), content: content_(), zones: zones_(), coupons: coupons_(), settings: settings_() });
      case 'orders': return json_({ ok: true, orders: readOrders_(), invoices: readInvoices_(), products: products_() });
      case 'status': return json_(Object.assign({ ok: true }, setStatus_(d.id, d.status, d.note)));
      case 'bulkStatus': return json_(Object.assign({ ok: true }, bulkStatus_(d.ids, d.status)));
      case 'bookCourier': return json_(Object.assign({ ok: true }, bookCourier_(d)));
      case 'discount': setDiscount_(d.id, d.amount); return json_({ ok: true });
      case 'saveCoupon': saveCoupon_(d.item, d.isNew); return json_({ ok: true });
      case 'deleteCoupon': del_('coupons', 'Code', String(d.code || '').toUpperCase()); return json_({ ok: true });
      case 'createOrder': return json_(Object.assign({ ok: true }, createOrder_(d.order)));
      case 'saveProduct': saveProduct_(d.product, d.isNew); return json_({ ok: true });
      case 'deleteProduct': del_('products', 'ID', d.id); return json_({ ok: true });
      case 'saveCat': saveSimple_('cats', 'ID', { Name: ['s', 80], Parent: ['s', 20], Sort: ['n'], Active: ['y'] }, d.item, d.isNew, true); return json_({ ok: true });
      case 'deleteCat': del_('cats', 'ID', d.id); return json_({ ok: true });
      case 'saveBanner': saveSimple_('banners', 'ID', { Active: ['y'], Image: ['u', 300], 'Alt Text': ['s', 200], Link: ['s', 300], Sort: ['n'] }, d.item, d.isNew, false); return json_({ ok: true });
      case 'deleteBanner': del_('banners', 'ID', d.id); return json_({ ok: true });
      case 'reorderBanners': reorder_('banners', d.ids); return json_({ ok: true });
      case 'saveContent': saveSimple_('content', 'ID', { Type: ['t'], Title: ['s', 200], Text: ['s', 700], Extra: ['s', 100], Image: ['u', 300], Sort: ['n'], Active: ['y'] }, d.item, d.isNew, false); return json_({ ok: true });
      case 'deleteContent': del_('content', 'ID', d.id); return json_({ ok: true });
      case 'saveZone': saveSimple_('zones', 'ID', { Scope: ['z'], Name: ['s', 60], Charge: ['n'], Active: ['y'] }, d.item, d.isNew, false); return json_({ ok: true });
      case 'deleteZone': del_('zones', 'ID', d.id); return json_({ ok: true });
      case 'saveSettings': saveSettings_(d.values); bust_(); return json_({ ok: true, settings: settings_() });
      case 'upload': return json_({ ok: true, url: upload_(d) });
      default: return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally { lock.releaseLock(); }
}

function readOrders_() {
  return rows_('orders').filter(r => String(r['Order ID']).trim()).map(r => {
    let items = [];
    try { items = JSON.parse(r['Items JSON'] || '[]'); } catch (e) { items = []; }
    return { id: String(r['Order ID']), time: str_(r['Date & Time']), name: String(r.Name), phone: phone_(r.Phone) || String(r.Phone), division: String(r.Division), district: String(r.District),
      upazila: String(r['Upazila/Thana']), area: String(r['Local Area']), details: String(r['Address Details']), full: String(r['Full Address']), zone: String(r['Delivery Zone']),
      payment: String(r.Payment), items: String(r.Items), lines: items, subtotal: Number(r['Subtotal (৳)']) || 0, delivery: Number(r['Delivery (৳)']) || 0, total: Number(r['Total (৳)']) || 0,
      status: String(r.Status || 'New'), note: String(r.Notes || ''), discount: Number(r['Discount (৳)']) || 0, invoice: String(r['Invoice No'] || ''), stockApplied: String(r['Stock Applied'] || ''), source: String(r.Source || 'Website'),
      courier: String(r.Courier || ''), tracking: String(r['Tracking ID'] || ''), coupon: String(r.Coupon || ''), history: parseHist_(r.History) };
  }).reverse().slice(0, 600);
}
function readInvoices_() {
  return rows_('invoices').filter(r => String(r['Invoice No']).trim()).map(r => ({ no: String(r['Invoice No']), order: String(r['Order ID']), date: str_(r.Date), customer: String(r.Customer), phone: phone_(r.Phone) || String(r.Phone),
    total: Number(r.Total) || 0, status: String(r.Status), token: String(r.Token) })).reverse().slice(0, 600);
}

function setStatus_(id, status, note) {
  if (STATUSES.indexOf(status) < 0) throw new Error('Invalid status');
  const r = rows_('orders').filter(o => String(o['Order ID']) === String(id))[0];
  if (!r) throw new Error('Order not found');
  let lines = [];
  try { lines = JSON.parse(r['Items JSON'] || '[]').map(i => ({ id: String(i.id), q: Number(i.q) })); } catch (e) { lines = []; }
  const mode = settings_().stock_deduct, applied = String(r['Stock Applied']) === 'Y', patch = { Status: status };
  let stockChanged = false;
  if (note !== undefined) patch.Notes = clean_(note, 300);
  if (status === 'Cancelled' && applied && lines.length) { stockOp_(lines, +1); patch['Stock Applied'] = 'N'; stockChanged = true; }
  else if (status !== 'Cancelled' && !applied && lines.length && (mode !== 'confirmed' || status !== 'New')) { stockOp_(lines, -1); patch['Stock Applied'] = 'Y'; stockChanged = true; }
  const prevSt = String(r.Status || '');
  const hMsg = prevSt !== status ? 'স্ট্যাটাস: ' + prevSt + ' → ' + status : (note !== undefined ? 'নোট আপডেট করা হয়েছে' : '');
  if (hMsg) patch.History = addHist_(r.History, hMsg);
  patch_('orders', r._row, patch);
  const inv = rows_('invoices').filter(x => String(x['Order ID']) === String(id))[0];
  if (inv) patch_('invoices', inv._row, { Status: status === 'Cancelled' ? 'Cancelled' : status === 'Delivered' ? 'Paid' : 'COD Due' });
  if (stockChanged) bust_();
  return { stockChanged: stockChanged };
}
function setDiscount_(id, amount) {
  const r = rows_('orders').filter(o => String(o['Order ID']) === String(id))[0];
  if (!r) throw new Error('Order not found');
  const a = Math.max(0, Math.round(Number(amount) || 0)), gross = (Number(r['Subtotal (৳)']) || 0) + (Number(r['Delivery (৳)']) || 0);
  if (a > gross) throw new Error('Discount cannot be more than ' + gross);
  patch_('orders', r._row, { 'Discount (৳)': a, 'Total (৳)': gross - a, History: addHist_(r.History, 'ডিসকাউন্ট আপডেট: ৳' + a) });
  const inv = rows_('invoices').filter(x => String(x['Order ID']) === String(id))[0];
  if (inv) patch_('invoices', inv._row, { Discount: a, Total: gross - a });
}
function parseHist_(raw) {
  if (!raw) return [];
  try { const a = JSON.parse(String(raw)); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function addHist_(raw, msg) {
  const h = parseHist_(raw);
  h.push({ t: now_(), m: clean_(msg, 180) });
  return JSON.stringify(h.slice(-30));
}
function bulkStatus_(ids, status) {
  if (STATUSES.indexOf(status) < 0) throw new Error('Invalid status');
  const list = Array.isArray(ids) ? ids.slice(0, 50) : [];
  let updated = 0;
  list.forEach(id => { try { setStatus_(id, status); updated++; } catch (e) { /* skip invalid */ } });
  return { updated: updated };
}
function bookCourier_(d) {
  const r = rows_('orders').filter(o => String(o['Order ID']) === String(d.id))[0];
  if (!r) throw new Error('Order not found');
  const provider = String(d.provider || 'steadfast').toLowerCase();
  let courierName = clean_(d.courier || 'Steadfast', 40), trackingId = clean_(d.tracking || '', 80);
  if (provider === 'steadfast') {
    const s = settings_();
    if (!s.steadfast_key || !s.steadfast_secret) throw new Error('সেটিংস → কুরিয়ার ট্যাবে Steadfast API Key ও Secret দিন');
    const payload = {
      invoice: String(r['Order ID']),
      recipient_name: String(r.Name || 'Customer').slice(0, 100),
      recipient_phone: phone_(r.Phone),
      recipient_address: String(r['Full Address'] || r['Address Details'] || '').slice(0, 250),
      cod_amount: Math.max(0, Number(r['Total (৳)']) || 0),
      note: String(r.Notes || '').slice(0, 200)
    };
    const resp = UrlFetchApp.fetch('https://portal.steadfast.com.bd/api/v1/create_order', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'Api-Key': s.steadfast_key, 'Secret-Key': s.steadfast_secret },
      payload: JSON.stringify(payload)
    });
    const code = resp.getResponseCode();
    let j = null;
    try { j = JSON.parse(resp.getContentText()); } catch (e) { /* ignore */ }
    if (code >= 400 || !j || (j.status && Number(j.status) !== 200 && j.status !== 'success')) {
      throw new Error((j && (j.message || j.error)) || 'Steadfast API ত্রুটি (' + code + ')');
    }
    const c = j.consignment || j;
    courierName = 'Steadfast';
    trackingId = String(c.tracking_code || c.consignment_id || '');
    if (!trackingId) throw new Error('Steadfast থেকে Tracking ID পাওয়া যায়নি');
  } else {
    if (!trackingId) throw new Error('ট্র্যাকিং আইডি দিন');
  }
  const hist = addHist_(r.History, courierName + ' বুকড · ' + trackingId);
  patch_('orders', r._row, { Courier: courierName, 'Tracking ID': trackingId, History: hist });
  if (d.markShipped && String(r.Status) !== 'Shipped' && String(r.Status) !== 'Delivered' && String(r.Status) !== 'Cancelled') {
    setStatus_(d.id, 'Shipped');
  }
  return { courier: courierName, tracking: trackingId };
}
function saveCoupon_(item, isNew) {
  if (!item) throw new Error('No data');
  const code = String(item.code || '').trim().toUpperCase();
  if (!/^[A-Z0-9_-]{2,24}$/.test(code)) throw new Error('কোড: ইংরেজি অক্ষর, সংখ্যা, - বা _ দিন (২–২৪ অক্ষর)');
  const type = item.type === 'percent' ? 'percent' : 'fixed';
  const val = Math.max(0, Number(item.value) || 0);
  if (!(val > 0)) throw new Error('ছাড়ের মান ০-এর বেশি হতে হবে');
  if (type === 'percent' && val > 100) throw new Error('শতাংশ ১০০-এর বেশি হতে পারবে না');
  const obj = {
    Code: code, Type: type, Value: val,
    'Min Order': Math.max(0, Number(item.minOrder) || 0),
    'Max Discount': Math.max(0, Number(item.maxDiscount) || 0),
    Active: item.active === false ? 'N' : 'Y'
  };
  const ex = rows_('coupons').filter(r => String(r.Code || '').trim().toUpperCase() === code)[0];
  if (ex && isNew) throw new Error('এই কুপন কোড আগে থেকেই আছে');
  if (ex) patch_('coupons', ex._row, obj);
  else { obj.Used = 0; addRow_('coupons', obj); }
  bust_();
}


function saveProduct_(p, isNew) {
  if (!p) throw new Error('No product');
  const id = String(p.id || '').trim();
  if (!/^[A-Za-z0-9_-]{1,20}$/.test(id)) throw new Error('ID: use letters, numbers, - or _ (max 20)');
  const name = clean_(p.name, 120);
  if (!name) throw new Error('Name is required');
  if (!(Number(p.price) >= 0)) throw new Error('Invalid price');
  if (!cats_().some(c => c.id === p.cat)) throw new Error('Invalid category');
  const imgs = (p.images || []).map(s => clean_(s, 400)).filter(Boolean).slice(0, 8);
  imgs.forEach(u => { if (!/^(https:\/\/[^\s]+|[A-Za-z0-9_.\/\-]+)$/.test(u)) throw new Error('Image must be an https URL or a file path'); });
  const stock = p.stock === '' || p.stock == null ? '' : Math.max(0, Math.floor(Number(p.stock)));
  if (stock !== '' && isNaN(stock)) throw new Error('Invalid stock');
  const obj = { ID: id, Active: p.active === false ? 'N' : 'Y', Category: p.cat, Subcategory: clean_(p.sub, 20), Name: name, Price: Number(p.price), Icon: ICONS.indexOf(p.icon) >= 0 ? p.icon : '',
    Image: imgs[0] || '', Images: imgs.join(' | '), Warranty: p.warranty ? 'Y' : '', Items: (p.items || []).map(s => clean_(s, 150)).filter(Boolean).join(' | '), Description: clean_(p.desc, 600),
    Sort: Number(p.sort) || 0, Stock: stock, 'Delivery Type': p.dt === 'free' ? 'free' : 'paid', 'Delivery Charge': p.dt === 'free' ? '' : Math.max(0, Number(p.dc) || 0), 'Cost Price': Math.max(0, Number(p.cost) || 0) };
  const ex = rows_('products').filter(r => String(r.ID).trim() === id)[0];
  if (ex && isNew) throw new Error('This ID already exists');
  if (ex) patch_('products', ex._row, obj); else addRow_('products', obj);
  bust_();
}

// Generic create/update for small tables. spec: {Column: [type, maxLen]} types: s text, n number, y yes/no, u url/path, t content type, z zone scope
function saveSimple_(key, idCol, spec, item, isNew, checkParent) {
  if (!item) throw new Error('No data');
  const id = String(item.id || '').trim();
  if (!/^[A-Za-z0-9_-]{1,20}$/.test(id)) throw new Error('ID: use letters, numbers, - or _ (max 20)');
  const obj = {};
  obj[idCol] = id;
  Object.keys(spec).forEach(col => {
    const t = spec[col][0], max = spec[col][1], f = col === 'Alt Text' ? 'alt' : col === 'Image' ? 'img' : col.charAt(0).toLowerCase() + col.slice(1);
    let v = item[f];
    if (t === 's') v = clean_(v, max); else if (t === 'n') v = Number(v) || 0; else if (t === 'y') v = v === false || String(v).toUpperCase() === 'N' ? 'N' : 'Y';
    else if (t === 'u') { v = clean_(v, max); if (v && !/^(https:\/\/[^\s]+|[A-Za-z0-9_.\/\-]+)$/.test(v)) throw new Error('Image must be an https URL or a file path'); }
    else if (t === 't') { v = String(v); if (['faq', 'review'].indexOf(v) < 0) throw new Error('Invalid type'); }
    else if (t === 'z') { v = String(v); if (['district', 'division'].indexOf(v) < 0) throw new Error('Invalid scope'); }
    obj[col] = v;
  });
  if (key === 'banners' && !obj.Image) throw new Error('Banner image is required');
  if (key === 'cats' && !obj.Name) throw new Error('Name is required');
  if (checkParent && obj.Parent) { if (obj.Parent === id) throw new Error('A category cannot be its own parent'); if (!cats_().some(c => c.id === obj.Parent && !c.parent)) throw new Error('Parent must be a top-level category'); }
  const ex = rows_(key).filter(r => String(r[idCol]).trim() === id)[0];
  if (ex && isNew) throw new Error('This ID already exists');
  if (ex) patch_(key, ex._row, obj); else addRow_(key, obj);
  bust_();
}
function del_(key, idCol, id) {
  const ex = rows_(key).filter(r => String(r[idCol]).trim() === String(id))[0];
  if (!ex) throw new Error('Not found');
  if (key === 'cats' && (products_().some(p => p.cat === String(id) || p.sub === String(id)) || cats_().some(c => c.parent === String(id)))) throw new Error('This category is in use (products or sub-categories). Move them first.');
  tbl_(key).deleteRow(ex._row);
  bust_();
}
function reorder_(key, ids) {
  (ids || []).forEach((id, i) => { const ex = rows_(key).filter(r => String(r.ID).trim() === String(id))[0]; if (ex) patch_(key, ex._row, { Sort: (i + 1) * 10 }); });
  bust_();
}


/* ================= public order tracking ================= */
function trackPublic_(q) {
  const raw = clean_(q, 60);
  if (!raw) return { ok: false, error: 'অর্ডার নম্বর বা মোবাইল নম্বর দিন' };
  const up = raw.toUpperCase(), ph = phone_(raw);
  const all = rows_('orders').filter(r => String(r['Order ID']).trim());
  let hits = all.filter(r => String(r['Order ID']).trim().toUpperCase() === up);
  if (!hits.length && /^01[3-9]\d{8}$/.test(ph)) {
    hits = all.filter(r => phone_(r.Phone) === ph);
  }
  if (!hits.length) return { ok: false, error: 'এই নম্বর বা অর্ডার আইডিতে কোনো অর্ডার পাওয়া যায়নি' };
  const s = settings_();
  const list = hits.reverse().slice(0, 6).map(r => {
    let lines = [];
    try { lines = JSON.parse(r['Items JSON'] || '[]'); } catch (e) { lines = []; }
    const nm = String(r.Name || '').trim();
    const maskedName = nm.length > 2 ? nm.split(/\s+/).map((w, i) => i === 0 ? w : (w.charAt(0) + '***')).join(' ') : nm;
    return {
      id: String(r['Order ID']).trim(),
      time: str_(r['Date & Time']),
      name: maskedName,
      district: String(r.District || ''),
      upazila: String(r['Upazila/Thana'] || ''),
      items: String(r.Items || ''),
      lines: Array.isArray(lines) ? lines.map(l => ({ n: String(l.n || ''), q: Number(l.q) || 1, p: Number(l.p) || 0 })) : [],
      subtotal: Number(r['Subtotal (৳)']) || 0,
      delivery: Number(r['Delivery (৳)']) || 0,
      discount: Number(r['Discount (৳)']) || 0,
      total: Number(r['Total (৳)']) || 0,
      status: String(r.Status || 'New'),
      payment: String(r.Payment || 'Cash on Delivery'),
      courier: String(r.Courier || ''),
      tracking: String(r['Tracking ID'] || ''),
      history: parseHist_(r.History)
    };
  });
  return {
    ok: true,
    orders: list,
    site: { name: s.site_name || 'Luxury Shine Kit', phone: s.phone || '', whatsapp: s.whatsapp || '', logo: s.logo || 'logo.png' }
  };
}

/* ================= invoices (public) ================= */
function invoicePublic_(no, phone, tok) {
  const r = rows_('invoices').filter(x => String(x['Invoice No']).trim() === String(no || '').trim())[0];
  if (!r) return { ok: false, error: 'ইনভয়েস পাওয়া যায়নি' };
  const okTok = tok && String(tok) === String(r.Token), okPh = phone && phone_(phone) === phone_(r.Phone);
  if (!okTok && !okPh) return { ok: false, error: 'মোবাইল নম্বর মিলছে না' };
  let items = [];
  try { items = JSON.parse(r['Items JSON'] || '[]'); } catch (e) { items = []; }
  const s = settings_(), o = rows_('orders').filter(x => String(x['Order ID']) === String(r['Order ID']))[0];
  return { ok: true, invoice: { no: String(r['Invoice No']), order: String(r['Order ID']), date: str_(r.Date), customer: String(r.Customer), phone: phone_(r.Phone), address: String(r.Address), items: items,
    subtotal: Number(r.Subtotal) || 0, delivery: Number(r.Delivery) || 0, discount: Number(r.Discount) || 0, total: Number(r.Total) || 0, status: String(r.Status), orderStatus: o ? String(o.Status) : '' },
    shop: { name: s.site_name, logo: s.logo, address: s.address, phone: s.phone, email: s.email, footer: s.invoice_footer, color: s.brand_color } };
}

/* ================= helpers ================= */
function upload_(d) {
  const bytes = Utilities.base64Decode(String(d.data || ''));
  if (bytes.length > 3 * 1024 * 1024) throw new Error('Image is too large (max 3 MB)');
  const blob = Utilities.newBlob(bytes, 'image/jpeg', clean_(d.name || 'image', 40).replace(/[^A-Za-z0-9_-]/g, '') + '.jpg');
  const f = folder_().createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + f.getId();
}
function folder_() {
  const it = DriveApp.getFoldersByName(IMAGE_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(IMAGE_FOLDER);
}
function phone_(v) {
  let s = String(v == null ? '' : v).replace(/\D/g, '');
  if (s.length === 13 && s.slice(0, 2) === '88') s = s.slice(2);
  if (s.length === 10 && s.charAt(0) === '1') s = '0' + s;
  return s;
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy-MM-dd HH:mm:ss'); }
function str_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Dhaka', 'yyyy-MM-dd HH:mm:ss') : String(v); }
function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = ' ' + s; // stop spreadsheet formula injection
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
