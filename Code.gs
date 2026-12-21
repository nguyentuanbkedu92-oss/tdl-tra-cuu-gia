/**
 * TDL TRA CỨU GIÁ HTML — API Apps Script
 * Sheet dữ liệu: bản nhân bản TDL_BANG_GIA_TRA_CUU_HTML_20261221
 * Giao diện HTML gọi API này bằng POST JSON. Mọi dữ liệu giá đều cần PIN.
 * Lần đầu mở giao diện: tạo PIN quản trị (và PIN nhân viên nếu muốn).
 */
const SHEET_ID = '16NU5MTfjNzz6vtGtzpwYdF0eqGWAWIlLpKBgIAy_8s8';
const CONFIG_SHEET = 'Cấu hình';
const SETTINGS_SHEET = '_CAU_HINH_HTML';
const FIRST_DATA_ROW = 5;
const DEFAULT_TABS = ['ĐÈN PHA LED','ĐÈN ĐƯỜNG','ĐÈN XƯỞNG','ĐÈN CHỐNG NỔ','Đèn sân vườn','NGUỒN','CHIP'];
const COL = { LINK_ANH:2, ANH:3, MA:4, TEN:5, WATT:6, CAU_HINH:7, GIA_NHAP:8, SAN:9, WEB:10, LE:11, SL59:12, SL1019:13, SL2049:14, SL50:15, LINK_PHOTO:16, NHOM:17, TRANG_THAI:18 };

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ok:true, service:'TDL Tra cứu giá API', version:1}))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    let result;
    if (action === 'status') result = apiStatus_();
    else if (action === 'setupPin') result = setupPin_(body);
    else if (action === 'login') result = login_(body.pin);
    else {
      const auth = verifyToken_(body.token);
      if (action === 'bootstrap') result = bootstrap_(auth);
      else if (action === 'saveConfig') result = saveConfig_(auth, body.config || {});
      else if (action === 'saveProduct') result = saveProduct_(auth, body.product || {});
      else if (action === 'importProducts') result = importProducts_(auth, body.rows || []);
      else if (action === 'addCategory') result = addCategory_(auth, body.name);
      else if (action === 'changePin') result = changePin_(auth, body);
      else if (action === 'image') result = imageBase64_(body.url);
      else throw new Error('Hành động không hợp lệ: ' + action);
    }
    return json_({ok:true, result:result});
  } catch (err) {
    return json_({ok:false, error:String(err && err.message || err)});
  }
}
function json_(obj){ return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function props_(){ return PropertiesService.getScriptProperties(); }
function ss_(){ return SpreadsheetApp.openById(SHEET_ID); }

/* ---------------- PIN / token ---------------- */
function hashPin_(pin, salt){
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(pin), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function apiStatus_(){
  const p = props_();
  return { needsSetup: !p.getProperty('ADMIN_PIN_HASH'), hasStaffPin: !!p.getProperty('STAFF_PIN_HASH') };
}
function setupPin_(body){
  const p = props_();
  if (p.getProperty('ADMIN_PIN_HASH')) throw new Error('PIN quản trị đã được tạo. Hãy đăng nhập bằng PIN đó.');
  const adminPin = String(body.adminPin || '').trim();
  const staffPin = String(body.staffPin || '').trim();
  if (adminPin.length < 4) throw new Error('PIN quản trị cần ít nhất 4 ký tự.');
  if (staffPin && staffPin.length < 4) throw new Error('PIN nhân viên cần ít nhất 4 ký tự.');
  if (staffPin && staffPin === adminPin) throw new Error('PIN nhân viên phải khác PIN quản trị.');
  const salt = Utilities.getUuid();
  p.setProperties({
    PIN_SALT: salt,
    ADMIN_PIN_HASH: hashPin_(adminPin, salt),
    STAFF_PIN_HASH: staffPin ? hashPin_(staffPin, salt) : '',
    TOKEN_SECRET: Utilities.getUuid() + Utilities.getUuid()
  });
  return login_(adminPin);
}
function changePin_(auth, body){
  requireAdmin_(auth);
  const p = props_(); const salt = p.getProperty('PIN_SALT') || Utilities.getUuid();
  const adminPin = String(body.adminPin || '').trim();
  const staffPin = String(body.staffPin || '').trim();
  if (adminPin && adminPin.length < 4) throw new Error('PIN quản trị cần ít nhất 4 ký tự.');
  if (staffPin && staffPin.length < 4) throw new Error('PIN nhân viên cần ít nhất 4 ký tự.');
  const update = {PIN_SALT:salt};
  if (adminPin) update.ADMIN_PIN_HASH = hashPin_(adminPin, salt);
  if (body.hasOwnProperty('staffPin')) update.STAFF_PIN_HASH = staffPin ? hashPin_(staffPin, salt) : '';
  p.setProperties(update);
  return {changed:true};
}
function login_(pin){
  const p = props_();
  if (!p.getProperty('ADMIN_PIN_HASH')) throw new Error('Chưa tạo PIN quản trị lần đầu.');
  const salt = p.getProperty('PIN_SALT') || '';
  const h = hashPin_(String(pin || '').trim(), salt);
  let role = '';
  if (h === p.getProperty('ADMIN_PIN_HASH')) role = 'admin';
  else if (p.getProperty('STAFF_PIN_HASH') && h === p.getProperty('STAFF_PIN_HASH')) role = 'staff';
  else throw new Error('PIN không đúng.');
  const exp = Date.now() + 30*24*60*60*1000;
  const payload = role + '.' + exp;
  const sig = sign_(payload);
  return {token: payload + '.' + sig, role:role, expiresAt:exp};
}
function sign_(payload){
  const secret = props_().getProperty('TOKEN_SECRET') || '';
  const bytes = Utilities.computeHmacSha256Signature(payload, secret, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/,'');
}
function verifyToken_(token){
  const parts = String(token || '').split('.');
  if (parts.length !== 3) throw new Error('Phiên đăng nhập hết hạn. Nhập lại PIN.');
  const payload = parts[0] + '.' + parts[1];
  if (sign_(payload) !== parts[2]) throw new Error('Phiên đăng nhập không hợp lệ. Nhập lại PIN.');
  if (Number(parts[1]) < Date.now()) throw new Error('Phiên đăng nhập hết hạn. Nhập lại PIN.');
  return {role:parts[0]};
}
function requireAdmin_(auth){ if (!auth || auth.role !== 'admin') throw new Error('Chỉ PIN quản trị mới làm được việc này.'); }

/* ---------------- Cấu hình ---------------- */
function settingsSheet_(){
  const ss = ss_();
  let sh = ss.getSheetByName(SETTINGS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SETTINGS_SHEET);
    sh.getRange(1,1,1,2).setValues([['Khóa','Giá trị']]).setFontWeight('bold');
    sh.hideSheet();
  }
  return sh;
}
function getSettings_(){
  const sh = settingsSheet_();
  const vals = sh.getDataRange().getValues();
  const map = {};
  vals.slice(1).forEach(r => { if (r[0]) map[String(r[0])] = r[1]; });
  let tabs = DEFAULT_TABS.slice();
  try { if (map.productTabs) tabs = JSON.parse(map.productTabs); } catch(e) {}
  return {
    productTabs: tabs,
    rounding: Number(map.rounding || 10000),
    hotline: String(map.hotline || '0986474671'),
    quoteDays: Number(map.quoteDays || 15),
    defaultPrice: String(map.defaultPrice || 'le')
  };
}
function setSettings_(settings){
  const sh = settingsSheet_();
  const rows = [['Khóa','Giá trị']];
  Object.keys(settings).forEach(k => rows.push([k, typeof settings[k] === 'object' ? JSON.stringify(settings[k]) : settings[k]]));
  sh.clearContents();
  sh.getRange(1,1,rows.length,2).setValues(rows);
}
function findCell_(sheet, text){
  const vals = sheet.getDataRange().getValues();
  for (let r=0;r<vals.length;r++) for (let c=0;c<vals[r].length;c++)
    if (String(vals[r][c]).trim() === text) return {row:r+1, col:c+1};
  return null;
}
function getGroupsAndOpex_(){
  const cfg = ss_().getSheetByName(CONFIG_SHEET);
  if (!cfg) throw new Error('Không thấy tab Cấu hình.');
  const anchor = findCell_(cfg, 'Tên nhóm');
  if (!anchor) throw new Error('Không thấy bảng Tên nhóm trong tab Cấu hình.');
  const last = cfg.getLastRow();
  const vals = cfg.getRange(anchor.row+1, anchor.col, Math.max(last-anchor.row,0), 8).getValues();
  const groups = [];
  vals.forEach((r,i) => {
    const name = String(r[0] || '').trim();
    if (!name) return;
    groups.push({name:name, row:anchor.row+1+i, san:num_(r[1]), web:num_(r[2]), le:num_(r[3]),
      sl59:num_(r[4]), sl1019:num_(r[5]), sl2049:num_(r[6]), sl50:num_(r[7])});
  });
  const opexAnchor = findCell_(cfg, 'Chi phí vận hành (%)');
  const opex = opexAnchor ? num_(cfg.getRange(opexAnchor.row, opexAnchor.col+1).getValue()) : 0;
  return {groups:groups, opex:opex, anchor:anchor, opexAnchor:opexAnchor};
}
function num_(v){ const n = Number(v); return isFinite(n) ? n : 0; }
function money_(v){
  if (typeof v === 'number') return v;
  const s = String(v || '').replace(/[^\d]/g,'');
  return s ? Number(s) : 0;
}
function roundMoney_(v, step){
  step = Number(step || 10000);
  if (!v) return 0;
  if (step <= 1) return Math.round(v);
  // Giá nhỏ làm tròn mịn hơn để chip/driver không lệch tỷ lệ quá lớn.
  const s = v < 100000 ? Math.min(step, 1000) : (v < 500000 ? Math.min(step, 5000) : step);
  return Math.round(v / s) * s;
}
function calcPrices_(cost, group, opex, rounding){
  const von = money_(cost) * (1 + num_(opex));
  const san = von * (1 + num_(group.san));
  return {
    san: roundMoney_(san, rounding),
    web: roundMoney_(von * (1 + num_(group.web)), rounding),
    le: roundMoney_(von * (1 + num_(group.le)), rounding),
    sl59: roundMoney_(Math.max(von * (1 + num_(group.sl59)), san), rounding),
    sl1019: roundMoney_(Math.max(von * (1 + num_(group.sl1019)), san), rounding),
    sl2049: roundMoney_(Math.max(von * (1 + num_(group.sl2049)), san), rounding),
    sl50: roundMoney_(Math.max(von * (1 + num_(group.sl50)), san), rounding)
  };
}

/* ---------------- Đọc dữ liệu ---------------- */
function bootstrap_(auth){
  const settings = getSettings_();
  const gc = getGroupsAndOpex_();
  const groupMap = {};
  gc.groups.forEach(g => groupMap[g.name] = g);
  const defaultGroup = gc.groups[0];
  const ss = ss_();
  const products = [];
  settings.productTabs.forEach(tab => {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const last = sh.getLastRow();
    if (last < FIRST_DATA_ROW) return;
    const n = last - FIRST_DATA_ROW + 1;
    const vals = sh.getRange(FIRST_DATA_ROW, 2, n, 17).getValues(); // B:R
    const linkByCode = {};
    vals.forEach(r => {
      const code = String(r[COL.MA-2] || '').trim();
      const link = String(r[COL.LINK_ANH-2] || '').trim();
      if (code && /^https?:\/\//.test(link) && !linkByCode[code]) linkByCode[code] = link;
    });
    vals.forEach((r,i) => {
      const code = String(r[COL.MA-2] || '').trim();
      if (!code) return;
      const hidden = String(r[COL.TRANG_THAI-2] || '').trim().toUpperCase() === 'AN';
      if (hidden && auth.role !== 'admin') return;
      const groupName = String(r[COL.NHOM-2] || '').trim();
      const group = groupMap[groupName] || defaultGroup;
      const cost = money_(r[COL.GIA_NHAP-2]);
      const prices = group ? calcPrices_(cost, group, gc.opex, settings.rounding) : {};
      const p = {
        id: tab + '!' + (FIRST_DATA_ROW+i), tab:tab, row:FIRST_DATA_ROW+i,
        code:code, name:String(r[COL.TEN-2] || ''), watt:num_(r[COL.WATT-2]),
        config:String(r[COL.CAU_HINH-2] || ''), group:groupName,
        image:String(r[COL.LINK_ANH-2] || '').trim() || linkByCode[code] || '',
        photo:String(r[COL.LINK_PHOTO-2] || '').trim(), hidden:hidden,
        prices:prices
      };
      if (auth.role === 'admin') p.cost = cost;
      else delete p.prices.san;
      products.push(p);
    });
  });
  return {
    role:auth.role, updatedAt:new Date().toISOString(), products:products,
    categories:settings.productTabs,
    groups: auth.role === 'admin' ? gc.groups.map(g => ({name:g.name,san:g.san,web:g.web,le:g.le,sl59:g.sl59,sl1019:g.sl1019,sl2049:g.sl2049,sl50:g.sl50}))
                                  : gc.groups.map(g => ({name:g.name})),
    opex: auth.role === 'admin' ? gc.opex : null,
    settings:{rounding:settings.rounding, hotline:settings.hotline, quoteDays:settings.quoteDays, defaultPrice:settings.defaultPrice}
  };
}

/* ---------------- Lưu cấu hình ---------------- */
function saveConfig_(auth, config){
  requireAdmin_(auth);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = ss_(); const cfg = ss.getSheetByName(CONFIG_SHEET);
    const gc = getGroupsAndOpex_();
    const settings = getSettings_();
    if (config.settings) {
      settings.rounding = Math.max(1, Number(config.settings.rounding || settings.rounding));
      settings.hotline = String(config.settings.hotline || settings.hotline).trim();
      settings.quoteDays = Math.max(1, Number(config.settings.quoteDays || settings.quoteDays));
      settings.defaultPrice = String(config.settings.defaultPrice || settings.defaultPrice);
    }
    if (typeof config.opex !== 'undefined') {
      const opex = Number(config.opex);
      if (!(opex >= 0 && opex <= 2)) throw new Error('Chi phí vận hành phải từ 0% đến 200%.');
      if (!gc.opexAnchor) throw new Error('Chưa có ô Chi phí vận hành (%) trong tab Cấu hình.');
      cfg.getRange(gc.opexAnchor.row, gc.opexAnchor.col+1).setValue(opex);
    }
    if (Array.isArray(config.groups)) {
      const renames = {};
      const rows = config.groups.map(g => {
        const name = String(g.name || '').trim();
        if (!name) throw new Error('Tên nhóm giá không được trống.');
        ['san','web','le','sl59','sl1019','sl2049','sl50'].forEach(k => {
          const v = Number(g[k]);
          if (!(v >= -0.5 && v <= 5)) throw new Error('Tỷ lệ nhóm "' + name + '" không hợp lệ (nhập dạng % trên giao diện).');
        });
        if (g.originalName && g.originalName !== name) renames[g.originalName] = name;
        return [name, Number(g.san), Number(g.web), Number(g.le), Number(g.sl59), Number(g.sl1019), Number(g.sl2049), Number(g.sl50)];
      });
      const names = rows.map(r => r[0]);
      if (new Set(names).size !== names.length) throw new Error('Tên nhóm giá bị trùng.');
      // Không cho xoá nhóm đang có sản phẩm dùng.
      const used = usedGroups_(settings.productTabs);
      gc.groups.forEach(g => {
        const stillThere = names.indexOf(g.name) >= 0 || Object.keys(renames).indexOf(g.name) >= 0;
        if (!stillThere && used[g.name]) throw new Error('Nhóm "' + g.name + '" đang có ' + used[g.name] + ' sản phẩm, không xoá được. Đổi nhóm cho sản phẩm trước.');
      });
      const startRow = gc.anchor.row + 1, startCol = gc.anchor.col;
      const oldCount = Math.max(cfg.getLastRow() - startRow + 1, rows.length);
      cfg.getRange(startRow, startCol, oldCount, 8).clearContent();
      cfg.getRange(startRow, startCol, rows.length, 8).setValues(rows);
      cfg.getRange(startRow, startCol+1, rows.length, 7).setNumberFormat('0.0%');
      if (Object.keys(renames).length) renameProductGroups_(settings.productTabs, renames);
    }
    setSettings_(settings);
    recalcAllPrices_();
    return bootstrap_(auth);
  } finally { lock.releaseLock(); }
}
function usedGroups_(tabs){
  const ss = ss_(); const used = {};
  tabs.forEach(tab => {
    const sh = ss.getSheetByName(tab); if (!sh || sh.getLastRow() < FIRST_DATA_ROW) return;
    sh.getRange(FIRST_DATA_ROW, COL.NHOM, sh.getLastRow()-FIRST_DATA_ROW+1, 1).getValues()
      .forEach(r => { const g=String(r[0]||'').trim(); if (g) used[g]=(used[g]||0)+1; });
  });
  return used;
}
function renameProductGroups_(tabs, renames){
  const ss = ss_();
  tabs.forEach(tab => {
    const sh = ss.getSheetByName(tab); if (!sh || sh.getLastRow() < FIRST_DATA_ROW) return;
    const range = sh.getRange(FIRST_DATA_ROW, COL.NHOM, sh.getLastRow()-FIRST_DATA_ROW+1, 1);
    const vals = range.getValues().map(r => [renames[String(r[0]||'').trim()] || r[0]]);
    range.setValues(vals);
  });
}
function recalcAllPrices_(){
  const settings = getSettings_(); const gc = getGroupsAndOpex_();
  const groupMap = {}; gc.groups.forEach(g => groupMap[g.name]=g);
  const ss = ss_();
  settings.productTabs.forEach(tab => {
    const sh = ss.getSheetByName(tab); if (!sh || sh.getLastRow() < FIRST_DATA_ROW) return;
    const n = sh.getLastRow() - FIRST_DATA_ROW + 1;
    const vals = sh.getRange(FIRST_DATA_ROW, COL.MA, n, COL.NHOM-COL.MA+1).getValues();
    const out = vals.map(r => {
      const code = String(r[0] || '').trim();
      if (!code) return ['','','','','','',''];
      const group = groupMap[String(r[COL.NHOM-COL.MA] || '').trim()] || gc.groups[0];
      const p = calcPrices_(r[COL.GIA_NHAP-COL.MA], group, gc.opex, settings.rounding);
      return [p.san,p.web,p.le,p.sl59,p.sl1019,p.sl2049,p.sl50];
    });
    const range = sh.getRange(FIRST_DATA_ROW, COL.SAN, n, 7);
    range.setValues(out); range.setNumberFormat('#,##0" đ"');
  });
}

/* ---------------- Sản phẩm ---------------- */
function validateProduct_(p, settings, gc){
  const out = {
    tab:String(p.tab || '').trim(), row:Number(p.row || 0),
    code:String(p.code || '').trim(), name:String(p.name || '').trim(),
    watt:Number(p.watt || 0), config:String(p.config || '').trim(),
    cost:money_(p.cost), group:String(p.group || '').trim(),
    image:String(p.image || '').trim(), photo:String(p.photo || '').trim(),
    hidden:!!p.hidden
  };
  if (settings.productTabs.indexOf(out.tab) < 0) throw new Error('Danh mục "' + out.tab + '" chưa có. Thêm danh mục trước.');
  if (!out.code) throw new Error('Thiếu Mã SP.');
  if (!out.name) throw new Error('Thiếu Tên sản phẩm.');
  if (!out.cost) throw new Error('Thiếu Giá nhập cho mã ' + out.code + '.');
  if (!gc.groups.some(g => g.name === out.group)) throw new Error('Nhóm giá "' + out.group + '" chưa có trong Cấu hình.');
  [out.image, out.photo].forEach(u => { if (u && !/^https?:\/\//.test(u)) throw new Error('Link ảnh phải bắt đầu bằng http:// hoặc https://'); });
  return out;
}
function writeProductRow_(sh, row, p, gc, settings){
  const group = gc.groups.filter(g => g.name === p.group)[0];
  const prices = calcPrices_(p.cost, group, gc.opex, settings.rounding);
  const image = p.image || p.photo;
  sh.getRange(row, COL.LINK_ANH).setValue(p.image);
  sh.getRange(row, COL.ANH).setValue(image ? '=IMAGE("' + image.replace(/"/g,'') + '";4;100;100)' : '');
  sh.getRange(row, COL.MA, 1, 5).setValues([[p.code, p.name, p.watt || '', p.config, p.cost]]);
  sh.getRange(row, COL.SAN, 1, 7).setValues([[prices.san,prices.web,prices.le,prices.sl59,prices.sl1019,prices.sl2049,prices.sl50]]);
  sh.getRange(row, COL.LINK_PHOTO, 1, 3).setValues([[p.photo, p.group, p.hidden ? 'AN' : '']]);
  sh.getRange(row, COL.GIA_NHAP, 1, 8).setNumberFormat('#,##0" đ"');
  sh.setRowHeight(row, 108);
}
function saveProduct_(auth, product){
  requireAdmin_(auth);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const settings = getSettings_(); const gc = getGroupsAndOpex_();
    const p = validateProduct_(product, settings, gc);
    const sh = ss_().getSheetByName(p.tab);
    let row = p.row;
    if (!row || row < FIRST_DATA_ROW) row = Math.max(sh.getLastRow()+1, FIRST_DATA_ROW);
    writeProductRow_(sh, row, p, gc, settings);
    return {saved:true, tab:p.tab, row:row, code:p.code};
  } finally { lock.releaseLock(); }
}
function importProducts_(auth, rows){
  requireAdmin_(auth);
  if (!Array.isArray(rows) || !rows.length) throw new Error('Chưa có dòng sản phẩm nào để nhập.');
  if (rows.length > 2000) throw new Error('Mỗi lần nhập tối đa 2.000 dòng. Chia nhỏ rồi nhập tiếp.');
  const lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    const settings = getSettings_(); const gc = getGroupsAndOpex_();
    const validated = rows.map((r,i) => {
      try { return validateProduct_(r, settings, gc); }
      catch(e){ throw new Error('Dòng nhập ' + (i+1) + ': ' + e.message); }
    });
    const byTab = {};
    validated.forEach(p => { (byTab[p.tab] = byTab[p.tab] || []).push(p); });
    let count = 0;
    Object.keys(byTab).forEach(tab => {
      const sh = ss_().getSheetByName(tab);
      let row = Math.max(sh.getLastRow()+1, FIRST_DATA_ROW);
      byTab[tab].forEach(p => { writeProductRow_(sh, row++, p, gc, settings); count++; });
    });
    return {imported:count};
  } finally { lock.releaseLock(); }
}
function addCategory_(auth, name){
  requireAdmin_(auth);
  name = String(name || '').trim();
  if (!name) throw new Error('Nhập tên danh mục.');
  const ss = ss_(); const settings = getSettings_();
  if (ss.getSheetByName(name)) throw new Error('Danh mục/tab "' + name + '" đã tồn tại.');
  const template = ss.getSheetByName(settings.productTabs[0]) || ss.getSheets()[0];
  const sh = template.copyTo(ss);
  sh.setName(name);
  if (sh.getLastRow() >= FIRST_DATA_ROW) sh.deleteRows(FIRST_DATA_ROW, sh.getLastRow()-FIRST_DATA_ROW+1);
  settings.productTabs.push(name);
  setSettings_(settings);
  return {categories:settings.productTabs};
}

/* ---------------- Ảnh cho Copy Zalo (dự phòng khi trình duyệt bị CORS) ---------------- */
function imageBase64_(url){
  url = String(url || '').trim();
  const host = (url.match(/^https?:\/\/([^\/]+)/) || [])[1] || '';
  const allowed = /(googleusercontent\.com|drive\.google\.com|alicdn\.com|r2\.dev|thanhdatled\.com)$/;
  if (!allowed.test(host)) throw new Error('Nguồn ảnh này chưa được phép tải qua máy chủ. Dùng nút Copy link ảnh.');
  let u = url;
  const m = u.match(/drive\.google\.com\/.*?\/d\/([\w-]+)/) || u.match(/drive\.google\.com\/.*?[?&]id=([\w-]+)/);
  if (m) u = 'https://drive.google.com/uc?export=download&id=' + m[1];
  const resp = UrlFetchApp.fetch(u, {muteHttpExceptions:true, followRedirects:true, headers:{'User-Agent':'Mozilla/5.0'}});
  if (resp.getResponseCode() !== 200) throw new Error('Không tải được ảnh (mã ' + resp.getResponseCode() + ').');
  const blob = resp.getBlob();
  if (blob.getBytes().length > 8*1024*1024) throw new Error('Ảnh quá lớn (trên 8MB).');
  return {mime:blob.getContentType() || 'image/jpeg', data:Utilities.base64Encode(blob.getBytes())};
}
