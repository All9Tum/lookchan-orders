/**
 * LOOK CHAN Dessert — order backend (Google Apps Script bound to a Google Sheet)
 * Deploy: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * The web app URL goes into config.js of the front end.
 */
const SH = { orders: 'Orders', settings: 'Settings', users: 'Users' };
const COLS = ['no','createdAt','by','channel','ctype','name','phone','ship','date','addr','extras','card','note',
  'itemsText','units','fee','disc','total','paid','slipUrl','status','updatedBy','updatedAt','items'];
const DEFAULT_SETTINGS = {
  products: [
    {id:'jar_smoke',name:'กระปุก อบควันเทียน',pack:'jar',mix:{smoke:1},price:159,corp:'',per:''},
    {id:'jar_choc',name:'กระปุก ช็อกโกแลต',pack:'jar',mix:{choc:1},price:169,corp:'',per:''},
    {id:'bag_smoke',name:'ถุง อบควันเทียน',pack:'bag',mix:{smoke:1},price:89,corp:'',per:''},
    {id:'bag_choc',name:'ถุง ช็อกโกแลต',pack:'bag',mix:{choc:1},price:99,corp:'',per:''},
    {id:'duo_jar',name:'แพคคู่กระปุก (2 รส)',pack:'jar',mix:{smoke:1,choc:1},price:299,corp:'',per:'',special:1},
    {id:'duo_bag',name:'แพคคู่ถุง (2 รส)',pack:'bag',mix:{smoke:1,choc:1},price:169,corp:'',per:'',special:1}
  ],
  corpMin: 20, parcel: 50
};
const DEFAULT_USERS = [['ฟลุ๊ค','1234'],['สนิม','1234'],['ตาตั้ม','1234']];
const EDITABLE = ['status','paid'];

function setup() { ensure_(); }

function ensure_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let o = ss.getSheetByName(SH.orders);
  if (!o) {
    o = ss.insertSheet(SH.orders, 0);
    o.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#8e1c24').setFontColor('#ffffff');
    o.setFrozenRows(1);
    o.getRange('A:Z').setNumberFormat('@');
  }
  let s = ss.getSheetByName(SH.settings);
  if (!s) {
    s = ss.insertSheet(SH.settings);
    s.getRange('A1:B1').setValues([['settings', JSON.stringify(DEFAULT_SETTINGS)]]);
    s.getRange('A3').setValue('แก้ราคาได้จากหน้า "ตั้งค่า" ในแอป ไม่ต้องแก้ที่นี่');
  }
  let u = ss.getSheetByName(SH.users);
  if (!u) {
    u = ss.insertSheet(SH.users);
    u.getRange(1, 1, 1, 2).setValues([['name','pin']]).setFontWeight('bold');
    u.getRange('B:B').setNumberFormat('@');
    u.getRange(2, 1, DEFAULT_USERS.length, 2).setValues(DEFAULT_USERS);
  }
  const d = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (d && ss.getSheets().length > 1 && d.getLastRow() === 0) ss.deleteSheet(d);
  return ss;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return out_({ ok: true, app: 'LOOK CHAN orders' });
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('LOOK CHAN · รับออเดอร์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  return out_(handle_(b));
}

/** Called from the page served by doGet (google.script.run). */
function api(body) { return JSON.stringify(handle_(JSON.parse(body || '{}'))); }

function handle_(b) {
  try {
    const ss = ensure_();
    if (b.action === 'users') return { ok: true, users: users_(ss).map(x => x.n) };
    const me = users_(ss).find(x => x.n === b.user && String(x.p) === String(b.pin));
    if (!me) return { ok: false, error: 'PIN ไม่ถูก' };
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const res = { ok: true };
      if (b.action === 'create') res.order = create_(ss, b.order || {}, b.slip, me.n);
      else if (b.action === 'update') update_(ss, b.no, b.patch || {}, me.n);
      else if (b.action === 'del') del_(ss, b.no);
      else if (b.action === 'settings') saveSettings_(ss, b.settings, b.users);
      else if (b.action !== 'list') return { ok: false, error: 'ไม่รู้จักคำสั่ง' };
      SpreadsheetApp.flush();
      res.settings = settings_(ss);
      res.orders = orders_(ss);
      res.users = users_(ss).map(x => x.n);
      return res;
    } finally { lock.releaseLock(); }
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}

function users_(ss) {
  const sh = ss.getSheetByName(SH.users), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 2).getDisplayValues().filter(r => r[0]).map(r => ({ n: r[0], p: r[1] }));
}

function settings_(ss) {
  const s = ss.getSheetByName(SH.settings).getRange('B1').getValue();
  let obj = {};
  try { obj = JSON.parse(s); } catch (e) { obj = DEFAULT_SETTINGS; }
  obj.sheetUrl = ss.getUrl();
  return obj;
}

function saveSettings_(ss, s, users) {
  if (!s || !Array.isArray(s.products)) throw new Error('ข้อมูลตั้งค่าไม่ครบ');
  delete s.sheetUrl;
  ss.getSheetByName(SH.settings).getRange('B1').setValue(JSON.stringify(s));
  if (Array.isArray(users) && users.length) {
    const clean = users.filter(u => u && u.n && /^\d{4}$/.test(String(u.p))).map(u => [String(u.n), String(u.p)]);
    if (clean.length) {
      const sh = ss.getSheetByName(SH.users);
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
      sh.getRange(2, 1, clean.length, 2).setValues(clean);
    }
  }
}

function orders_(ss) {
  const sh = ss.getSheetByName(SH.orders), n = sh.getLastRow();
  if (n < 2) return [];
  const rows = sh.getRange(2, 1, n - 1, COLS.length).getValues();
  return rows.filter(r => r[0]).map(r => {
    const o = {};
    COLS.forEach((c, i) => o[c] = r[i] instanceof Date ? Utilities.formatDate(r[i], 'Asia/Bangkok', 'yyyy-MM-dd') : r[i]);
    try { o.items = JSON.parse(o.items || '[]'); } catch (e) { o.items = []; }
    o.paid = o.paid === true || o.paid === 'TRUE' || o.paid === 'Y';
    o.at = o.createdAt;
    return o;
  }).reverse();
}

function nextNo_(sh) {
  const n = sh.getLastRow();
  let max = 0;
  if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(r => { const v = parseInt(String(r[0]).replace(/\D/g, ''), 10); if (v > max) max = v; });
  return 'LC' + String(max + 1).padStart(3, '0');
}

function saveSlip_(dataUrl, no) {
  if (!dataUrl || !/^data:image\//.test(dataUrl)) return '';
  const folders = DriveApp.getFoldersByName('LOOK CHAN slips');
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('LOOK CHAN slips');
  const m = dataUrl.match(/^data:(image\/\w+);base64,(.*)$/);
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], no + '.jpg');
  return folder.createFile(blob).getUrl();
}

function create_(ss, o, slip, by) {
  const sh = ss.getSheetByName(SH.orders);
  const no = nextNo_(sh);
  const items = Array.isArray(o.items) ? o.items : [];
  if (!o.name || !items.length) throw new Error('ข้อมูลออเดอร์ไม่ครบ');
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm');
  const rec = Object.assign({}, o, {
    no: no, createdAt: now, by: by,
    extras: (o.extras || []).join(', '),
    itemsText: items.map(i => i.name + ' x' + i.q).join(' / '),
    items: JSON.stringify(items),
    paid: o.paid ? 'Y' : 'N',
    slipUrl: saveSlip_(slip, no),
    status: 'รอทำ', updatedBy: by, updatedAt: now
  });
  sh.appendRow(COLS.map(c => rec[c] === undefined ? '' : rec[c]));
  return { no: no };
}

function rowOf_(sh, no) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(no)) return i + 2;
  return 0;
}

function update_(ss, no, patch, by) {
  const sh = ss.getSheetByName(SH.orders), r = rowOf_(sh, no);
  if (!r) throw new Error('ไม่พบออเดอร์ ' + no);
  EDITABLE.forEach(k => {
    if (!(k in patch)) return;
    const v = k === 'paid' ? (patch.paid ? 'Y' : 'N') : String(patch[k]);
    sh.getRange(r, COLS.indexOf(k) + 1).setValue(v);
  });
  sh.getRange(r, COLS.indexOf('updatedBy') + 1).setValue(by);
  sh.getRange(r, COLS.indexOf('updatedAt') + 1).setValue(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'));
}

function del_(ss, no) {
  const sh = ss.getSheetByName(SH.orders), r = rowOf_(sh, no);
  if (r) sh.deleteRow(r);
}
