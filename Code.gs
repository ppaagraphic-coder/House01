// ผ้าซักโรงแรม: วางในส่วนขยาย > Apps Script ของ Google Sheet
const HEAD = {
  led: ['id','updated','date','doc','item','from','to','qty','by','void','json'],
  docs: ['id','updated','no','type','date','by','qty','void','json'],
  cfg: ['id','updated','json']
};
const ITEMS = ['ปลอกหมอน ขนาดใหญ่','ปลอกผ้านวมใหญ่','ผ้าปูที่นอน 5-6 ฟุต','ปลอกผ้านวมเล็ก','ผ้าปูที่นอน 3.5 ฟุต','ผ้าเช็ดตัว ใหญ่','ผ้าเช็ดผม','ผ้าเช็ดเท้า','เสื้อคลุมอาบน้ำ','ผ้ารองกันเปื้อนใหญ่','ผ้ารองกันเปื้อนเล็ก','ไส้ผ้านวมใหญ่','ไส้ผ้านวมเล็ก','หมอน','อื่นๆ'];

// รันครั้งแรกจากตัวแก้ไข: แก้ PIN 3 ตัวนี้ก่อน (แนะนำ 6 หลักขึ้นไป ห้ามซ้ำกัน)
function setup() {
  PropertiesService.getScriptProperties().setProperties({PIN_HK:'ใส่PINแม่บ้าน', PIN_FIN:'ใส่PINการเงิน', PIN_ADMIN:'ใส่PINแอดมิน'});
  Object.keys(HEAD).forEach(sheet_);
}
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(HEAD[name]); s.setFrozenRows(1); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function role_(pin) {
  const p = PropertiesService.getScriptProperties().getProperties();
  if (!pin) return '';
  return pin === p.PIN_HK ? 'hk' : pin === p.PIN_FIN ? 'fin' : pin === p.PIN_ADMIN ? 'admin' : '';
}
// แต่ละแถว: คอลัมน์ json แบ่งเป็นช่องละ 45,000 ตัวอักษร (ลายเซ็นยาว) นำหน้าด้วย | กันถูกอ่านเป็นสูตร
function read_(name) {
  const v = sheet_(name).getDataRange().getValues(), j = HEAD[name].length - 1;
  return v.slice(1).filter(r => r[0]).map(r => JSON.parse(r.slice(j).map(c => String(c).slice(1)).join('')));
}
const safe_ = v => typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : (v === undefined ? '' : v);
function row_(name, o) {
  const now = new Date(), json = JSON.stringify(o), parts = [];
  for (let i = 0; i < json.length; i += 45000) parts.push('|' + json.substr(i, 45000));
  const head = name === 'led' ? [o.id, now, o.date, o.doc, (ITEMS[+String(o.i).slice(1)] || o.i), o.f, o.t, o.q, o.by, o.void ? 'ลบ' : '']
    : name === 'docs' ? [o.id, now, o.no, o.type, o.date, o.by, o.n, o.void ? 'ลบ' : ''] : [o.id, now];
  return head.map(safe_).concat(parts);
}
function upsert_(name, list) {
  if (!list.length) return;
  const s = sheet_(name), j = HEAD[name].length - 1, v = s.getDataRange().getValues(), at = {};
  v.forEach((r, i) => { if (i) at[r[0]] = i; });
  list.forEach(o => {
    let i = at[o.id];
    if (i !== undefined && name === 'docs') { // เครื่องที่ไม่มีลายเซ็นในแคช ต้องไม่เขียนทับลายเซ็นเดิม
      const old = JSON.parse(v[i].slice(j).map(c => String(c).slice(1)).join(''));
      ['a','b'].forEach(k => { if (old[k] && old[k].sig && o[k] && !o[k].sig) o[k].sig = old[k].sig; });
    }
    if (i === undefined) { i = v.length; at[o.id] = i; v.push([]); }
    const r = row_(name, o), w = Math.max(r.length, v[i].length);
    while (r.length < w) r.push('');
    v[i] = r;
    s.getRange(i + 1, 1, 1, w).setValues([r]);
  });
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse(e.postData.contents), role = role_(req.pin);
    if (!role) return out_({ok:false, error:'pin'});
    lock.waitLock(30000);
    const by = {led:[], docs:[], cfg:[]};
    (req.ops || []).forEach(op => {
      if (op.c === 'cfg' && !(role === 'admin' || (role === 'fin' && op.r.id === 'prices'))) return;
      if (by[op.c]) by[op.c].push(op.r);
    });
    Object.keys(by).forEach(n => upsert_(n, by[n]));
    SpreadsheetApp.flush();
    const cfg = {};
    read_('cfg').forEach(c => cfg[c.id] = c);
    return out_({ok:true, role:role, data:{led:read_('led'), docs:read_('docs'), cfg:cfg}});
  } catch (err) {
    return out_({ok:false, error:String(err)});
  } finally {
    lock.releaseLock();
  }
}
