// First Plast orders backend (Google Apps Script), bound to the orders Google Sheet.
// It writes ONLY the input cells of the next free pre-numbered row. Formula columns are never touched.
const ORDERS_TAB = 'Sheet1';     // orders tab (header row has O.N, DATE, customer, SALES, CODE, ITEM, QTY, ... PRICE, CASH)
const PRODUCTS_TAB = 'Sheet2';   // products tab (header row has كود / البيان), read only
const TOKEN_HOURS = 12;
// SALES column letters: any single A-Z. Known names: Y = آية, R = ريم, S = سليمان, N = ناجي.
// Optional extra order columns (read/written by header name; ignored if a header is missing).
const EXTRA_COLS = {len: 'طول الشاليمو', noz: 'لون النوزل', cap: 'لون الاوفر كاب'};
const REQUESTS_TAB = 'App_Requests';   // edit requests from users (created automatically)
const REQ_HEADS = ['O.N', 'requested_by', 'date', 'changes', 'summary', 'status', 'admin_note', 'resolved_by', 'resolved_at'];
const BALANCES_ID = '1hNasv4UwSP0WsLJMnVwWXPu_VTBXYW3kK8uvOICuc9U';  // "Customer Balances 2027"
const BALANCES_TAB = 'ارصده عملاء';   // its tab (falls back to the first tab if the name changes)
const isSalesLetter_ = v => /^[A-Z]$/.test(String(v === null || v === undefined ? '' : v).trim().toUpperCase());
// Target sheet: the shared company 'Orders 2027' (firstplasteg).
const ORDERS_SHEET_ID = '1Lt9kkYgF6sczU2RxXaVMsBIHc6QvddIN3sneUj2s43g';
const SS = SpreadsheetApp.openById(ORDERS_SHEET_ID);
const P = PropertiesService.getScriptProperties();
// ---------- سياق المخزن: رئيسي/فرعي × منتجات/خامات ----------
// كل طلب يحدّد المخزن اللي بيشتغل عليه؛ الافتراضي رئيسي/منتجات للتوافق مع الإصدارات الأقدم
let WH_CTX = {branch: 'main', store: 'products'};
const WH_BRANCHES = {main: 1, branch: 1};
const WH_STORES = {products: 1, materials: 1};
const WH_PROP_ = (branch, store) => 'STORE_' + branch.toUpperCase() + '_' + store.toUpperCase();
function whCtxKey_() { return WH_CTX.branch + '_' + WH_CTX.store; }
function whSetCtx_(b, me) {
  const br = String((b && b.branch) || 'main').trim().toLowerCase();
  const st = String((b && b.store) || 'products').trim().toLowerCase();
  let branch = WH_BRANCHES[br] ? br : 'main';
  let store = WH_STORES[st] ? st : 'products';
  const scope = me && me.scope ? String(me.scope).trim().toLowerCase() : '';
  // أمين المخزن مقفول على مخزنه بس، حتى لو بعت الطلب بصلاحية تانية
  if (scope && me.role !== 'admin') {
    const p = scope.split('_');
    if (WH_BRANCHES[p[0]] && !WH_STORES[p[1]]) branch = p[0];
    else if (WH_BRANCHES[p[0]] && WH_STORES[p[1]]) { branch = p[0]; store = p[1]; }
    else if (WH_STORES[p[0]]) store = p[0];
  }
  WH_CTX = {branch: branch, store: store};
}

function setup() { // run once from the editor, then read View > Logs
  const heads = {App_Users: ['username', 'role', 'salt', 'hash', 'created', 'sales', 'disabled', 'warehouse', 'stock', 'access', 'branch'],
                 App_Log: ['time', 'user', 'action', 'O.N', 'row', 'customer', 'code', 'qty', 'price', 'cash']};
  for (const n in heads) {
    const s = SS.getSheetByName(n) || SS.insertSheet(n);
    if (s.getLastRow() === 0) s.getRange(1, 1, 1, heads[n].length).setValues([heads[n]]).setFontWeight('bold');
  }
  SS.getSheetByName('App_Users').getRange('A:A').setNumberFormat('@');
  requestsTab_();
  if (!P.getProperty('SECRET')) P.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  const L = layout_(); const prods = products_();
  Logger.log('Orders tab OK: header row ' + L.h + ', columns ' + JSON.stringify(L.c));
  Logger.log('Products: ' + prods.length + ' codes. Next free order row: ' + nextRow_(L).row + ' (O.N ' + nextRow_(L).on + ')');
  if (SS.getSheetByName('App_Users').getLastRow() < 2) {
    const pw = Utilities.getUuid().slice(0, 8);
    addUserRow_('admin', 'admin', pw, '');
    Logger.log('First user: admin / ' + pw + '   (change it after login)');
  }
}

// Web app page: serves the HTML file named "index" from this same project.
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('فرست بلاست')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
// Called from the page with google.script.run.api(jsonString). Same handler as doPost.
// القراءة مش محتاجة قفل. القفل بيسلسل كل الطلبات ورا بعض، فشاشة الأرصدة كانت بتستنى أي حركة بتتكتب
const READ_ONLY_ACTIONS = {me: 1, products: 1, orders: 1, ordersIndex: 1, orderFind: 1, orderLines: 1, customerStatement: 1, csCustomers: 1,
  customers: 1, customerProducts: 1, stockBalances: 1, stockCard: 1, countSessions: 1,
  warehouseRecent: 1, warehouseProducts: 1, users: 1, editRequests: 1, report: 1, balances: 1, codesAdmin: 1, reportFull: 1, driveScan: 1};
function api(bodyStr) {
  let b; try { b = JSON.parse(bodyStr); } catch (x) { return JSON.stringify({error: 'bad request'}); }
  if (READ_ONLY_ACTIONS[b.action]) {
    try { return JSON.stringify(handle_(b)); }
    catch (err) { return JSON.stringify({error: err.message || 'error'}); }
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(25000); return JSON.stringify(handle_(b)); }
  catch (err) { return JSON.stringify({error: err.message || 'error'}); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}
function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({error: 'bad request'}); }
  if (READ_ONLY_ACTIONS[b.action]) {
    try { return out_(handle_(b)); }
    catch (err) { return out_({error: err.message || 'error'}); }
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(25000); return out_(handle_(b)); }
  catch (err) { return out_({error: err.message || 'error'}); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

function handle_(b) {
  whSetCtx_(b, null);
  if (b.action === 'login') return login_(b);
  const me = auth_(b.token), admin = me.role === 'admin';
  whSetCtx_(b, me);
  switch (b.action) {
    case 'me': return {username: me.username, role: me.role, access: me.access, warehouse: me.warehouse, stock: me.stock, scope: me.scope, branch: me.branch};
    case 'warehouseProducts': whNeed_(me); return {products: warehouseProducts_().products.map(p => [p.code, p.desc])};
    case 'warehouseMove': whNeed_(me); return warehouseMove_(b, me);
    case 'warehouseRecent': whNeed_(me); return warehouseRecent_(b);
    case 'warehouseVoucher': whNeed_(me); return warehouseVoucher_(b);
    case 'warehouseEdit': whNeedAdmin_(me); return warehouseEdit_(b, me);
    case 'orderLines': whNeed_(me); return orderLines_(b);
    case 'orderFind': return orderFind_(b, me);
    case 'customerStatement': return custStatement_(b, me);
    case 'csCustomers': return csCustomerList_();
    case 'stockBalances': whNeedStock_(me); return stockBalances_(b);
    case 'stockCard': whNeedStock_(me); return stockCard_(b);
    case 'countSave': return countSave_(b, me);
    case 'countSessions': whNeedAdmin_(me); return countSessions_();
    case 'products': salesNeed_(me); return {products: products_().map(p => [p.code, p.name])};
    case 'orders': salesNeed_(me); return {orders: orders_()};
    case 'ordersIndex': return ordersIndex_(b, me);
    case 'customers': salesNeed_(me); return {customers: customers_()};
    case 'customerProducts': salesNeed_(me); return customerProducts_(b);
    case 'addOrder': salesNeed_(me); return addOrder_(b, me);
    case 'editOrder': salesNeed_(me); return editOrder_(b, me);
    case 'requestEdit': salesNeed_(me); return requestEdit_(b, me);
    case 'editRequests': need_(admin); return editRequests_(b.status);
    case 'resolveRequest': need_(admin); return resolveRequest_(b, me);
    case 'report': salesNeed_(me); need_(admin); return report_(b);
    case 'balances': salesNeed_(me); need_(admin); return balances_();
    case 'changePassword': return changePassword_(b, me);
    case 'users': need_(admin); ensureUserCols_(); return {users: values_('App_Users').map(r => ({username: r[0], role: r[1], created: r[4], sales: r[5], disabled: whTruthy_(r[6]), warehouse: whTruthy_(r[7]), stock: whTruthy_(r[8]), access: accessOf_(r), scope: scopeOf_(r), branch: scopeOf_(r).split('_')[0]}))};
    case 'addUser': need_(admin); return addUser_(b, me);
    case 'updateUser': need_(admin); return updateUser_(b, me);
    case 'resetPassword': need_(admin); return setPassword_(String(b.username), b.password, me);
    case 'deleteUser': need_(admin); return deleteUser_(String(b.username), me);
    case 'reportFull': salesNeed_(me); need_(admin); return reportFull_(b, me);
    case 'codesAdmin': return codesAdmin_(b, me);
    case 'addCode': return addCode_(b, me);
    case 'storeConfig': return storeConfig_(b, me);
    case 'driveScan': return driveScan_(b, me);
  }
  throw new Error('unknown action');
}

// ---------- helpers
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function need_(ok) { if (!ok) throw new Error('admin only'); }
function values_(name) { const s = SS.getSheetByName(name), n = s.getLastRow() - 1; return n < 1 ? [] : s.getRange(2, 1, n, s.getLastColumn()).getValues(); }
function log_(user, action, d) { d = d || {}; SS.getSheetByName('App_Log').appendRow([new Date().toISOString(), user, action, d.on || '', d.row || '', d.customer || '', d.code || '', d.qty || '', d.price || '', d.cash === undefined ? '' : d.cash]); }
// ---------- edit log: every admin edit of a warehouse movement, old and new values
const EDITS_TAB = 'App_Edits';
const EDITS_HEADS = ['date', 'user', 'tab', 'row', 'permit', 'on', 'code', 'field', 'old', 'new'];
function editsTab_() {
  let s = SS.getSheetByName(EDITS_TAB);
  if (!s) s = SS.insertSheet(EDITS_TAB);
  if (s.getLastRow() === 0) s.getRange(1, 1, 1, EDITS_HEADS.length).setValues([EDITS_HEADS]).setFontWeight('bold');
  return s;
}
function whFieldName_(L, c) { for (const k in L.cols) if (L.cols[k] === c) return WH_FIELD_AR[k] || k; return whCol_(c); }
function whShow_(v, tz) { if (v === null || v === undefined) return ''; if (v instanceof Date) return whDay_(v, tz); return String(v); }
function editLog_(me, tab, row, permit, on, code, L, plan, snap, tz) {
  if (!plan.length) return true;
  try {
    const s = editsTab_(), stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    const rows = plan.map((p, i) => [stamp, me.username, tab, row, permit, on === null ? '' : on, code,
      whFieldName_(L, p.c), whShow_(snap[i].v, tz), whShow_(p.v, tz)]);
    s.getRange(s.getLastRow() + 1, 1, rows.length, EDITS_HEADS.length).setValues(rows);
    return true;
  } catch (e) { return false; }
}
function hex_(bytes) { return bytes.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join(''); }
function hmac_(msg, key) { return hex_(Utilities.computeHmacSha256Signature(msg, key)); }
function hashPw_(pw, salt) { return hmac_(String(pw), P.getProperty('SECRET') + salt); } // SECRET lives in script properties, not in the sheet
function findUser_(name) { name = String(name).trim().toLowerCase(); return values_('App_Users').find(r => r[0] === name); }

// ---------- users
function addUserRow_(username, role, pw, sales, wh, wh2) {
  const salt = Utilities.getUuid();
  ensureUserCols_();
  SS.getSheetByName('App_Users').appendRow([username, role, salt, hashPw_(pw, salt), new Date().toISOString(), sales || '', false, wh === true, wh2 === true]);
}
// older sheets have 7 columns; add the warehouse flag column once, without touching existing rows
function ensureUserCols_() {
  const s = SS.getSheetByName('App_Users'); if (!s) return;
  const head = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(x => String(x).trim());
  if (head[7] === 'warehouse' && head[8] === 'stock' && head[9] === 'access' && head[10] === 'branch') return;
  while (head.length < 11) head.push('');
  head[7] = 'warehouse'; head[8] = 'stock'; head[9] = 'access'; head[10] = 'branch';
  s.getRange(1, 1, 1, 11).setValues([head.slice(0, 11)]).setFontWeight('bold');
}
// one clear role per user: admin | sales | store (older accounts keep working through their old flags)
function accessOf_(u) {
  if (!u) return 'sales';
  if (String(u[1] || '').trim().toLowerCase() === 'admin') return 'admin';
  const a = String(u[9] === null || u[9] === undefined ? '' : u[9]).trim().toLowerCase();
  if (a === 'store' || a === 'sales') return a;
  if (whTruthy_(u[7])) return 'store';
  return 'sales';
}
// المخزن المسموح للمستخدم: main | branch | main_products | main_materials | branch_products | branch_materials | '' (الكل)
function scopeOf_(u) {
  const v = String(u && u[10] !== null && u[10] !== undefined ? u[10] : '').trim().toLowerCase();
  if (WH_BRANCHES[v] || WH_STORES[v]) return v;
  const p = v.split('_');
  if (WH_BRANCHES[p[0]] && WH_STORES[p[1]]) return p[0] + '_' + p[1];
  return '';
}
function salesNeed_(me) { if (me && me.access === 'store') throw new Error('الشاشة دي للأوردرات والمبيعات بس'); }
function addUser_(b, me) {
  const n = String(b.username || '').trim().toLowerCase(), sales = String(b.sales || '').toUpperCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(n) || String(b.password || '').length < 6 || findUser_(n)) throw new Error('اسم غير صالح/مستخدم، أو كلمة السر أقل من 6 حروف');
  if (sales && !isSalesLetter_(sales)) throw new Error('حرف المبيعات لازم يكون حرف واحد A-Z');
  const acc = String(b.access || '').trim().toLowerCase();
  const role = acc === 'admin' || b.role === 'admin' ? 'admin' : 'user';
  addUserRow_(n, role, String(b.password), sales, acc === 'store' || b.warehouse === true, acc === 'sales' || acc === 'store' || b.stock === true);
  const row = userRowIndex_(n);
  if (acc === 'sales' || acc === 'store' || acc === 'admin') SS.getSheetByName('App_Users').getRange(row, 10).setValue(acc);
  if (role !== 'admin') {
    const sc = String(b.branch || b.scope || '').trim().toLowerCase();
    const p = sc.split('_');
    if (sc && !(WH_BRANCHES[sc] || WH_STORES[sc] || (WH_BRANCHES[p[0]] && WH_STORES[p[1]])))
      throw new Error('المخزن المسموح غير صالح');
    if (sc) SS.getSheetByName('App_Users').getRange(row, 11).setValue(sc);
  }
  log_(me.username, 'user_added ' + n); return {ok: 1};
}
function userRowIndex_(username) { const i = values_('App_Users').findIndex(r => r[0] === username); if (i < 0) throw new Error('not found'); return i + 2; }
function updateUser_(b, me) {
  const row = userRowIndex_(String(b.username)), s = SS.getSheetByName('App_Users');
  if (b.username === me.username && (b.disabled === true || (b.role && b.role !== 'admin'))) throw new Error('مينفعش تعطّل نفسك أو تشيل الأدمن من نفسك');
  if (b.role) s.getRange(row, 2).setValue(b.role === 'admin' ? 'admin' : 'user');
  if (b.sales !== undefined) { const v = String(b.sales).trim().toUpperCase(); if (v && !isSalesLetter_(v)) throw new Error('حرف المبيعات لازم يكون حرف واحد A-Z'); s.getRange(row, 6).setValue(v); }
  if (b.disabled !== undefined) s.getRange(row, 7).setValue(b.disabled === true);
  if (b.warehouse !== undefined) { ensureUserCols_(); s.getRange(row, 8).setValue(b.warehouse === true); }
  if (b.stock !== undefined) { ensureUserCols_(); s.getRange(row, 9).setValue(b.stock === true); }
  if (b.access !== undefined) {
    const acc = String(b.access || '').trim().toLowerCase();
    if (['admin', 'sales', 'store'].indexOf(acc) < 0) throw new Error('الدور لازم يكون أدمن أو مبيعات أو مخازن');
    if (b.username === me.username && acc !== 'admin') throw new Error('مينفعش تشيل الأدمن من نفسك');
    ensureUserCols_();
    s.getRange(row, 10).setValue(acc);
    s.getRange(row, 2).setValue(acc === 'admin' ? 'admin' : 'user');
    s.getRange(row, 8).setValue(acc === 'store');            // old flag kept in step
    s.getRange(row, 9).setValue(acc === 'store' || acc === 'sales');
    if (acc === 'admin') s.getRange(row, 11).setValue('');
  }
  if (b.branch !== undefined || b.scope !== undefined) {
    const sc = String(b.scope !== undefined ? b.scope : b.branch || '').trim().toLowerCase();
    const p = sc.split('_');
    if (sc && !(WH_BRANCHES[sc] || WH_STORES[sc] || (WH_BRANCHES[p[0]] && WH_STORES[p[1]])))
      throw new Error('المخزن المسموح غير صالح');
    ensureUserCols_();
    s.getRange(row, 11).setValue(sc);
  }
  log_(me.username, 'user_updated ' + b.username); return {ok: 1};
}
function deleteUser_(username, me) {
  if (username === me.username) throw new Error('مينفعش تمسح نفسك');
  SS.getSheetByName('App_Users').deleteRow(userRowIndex_(username)); log_(me.username, 'user_deleted ' + username); return {ok: 1};
}
function setPassword_(username, pw, me) {
  if (String(pw || '').length < 6) throw new Error('كلمة السر أقل من 6 حروف');
  const row = userRowIndex_(username), salt = Utilities.getUuid();
  SS.getSheetByName('App_Users').getRange(row, 3, 1, 2).setValues([[salt, hashPw_(pw, salt)]]);
  log_(me.username, 'password_set ' + username); return {ok: 1};
}
function changePassword_(b, me) {
  const u = findUser_(me.username);
  if (!u || hashPw_(b.old, u[2]) !== u[3]) throw new Error('كلمة السر القديمة غلط');
  return setPassword_(me.username, b.new, me);
}

// ---------- login + signed token (stops working if the user is deleted or disabled)
function login_(b) {
  const n = String(b.username || '').trim().toLowerCase(), key = 'fail:' + n;
  const f = (P.getProperty(key) || '0,0').split(','), cnt = +f[0], until = +f[1];
  if (until > Date.now()) throw new Error('محاولات كتير، حاول بعد شوية');
  const u = findUser_(n);
  if (!u || hashPw_(b.password, u[2]) !== u[3]) {
    P.setProperty(key, (cnt + 1) + ',' + (cnt + 1 >= 5 ? Date.now() + 300000 : 0));
    log_(n, 'login_failed'); throw new Error('اسم المستخدم أو كلمة السر غلط');
  }
  if (u[6] === true || u[6] === 'TRUE') throw new Error('الحساب ده متعطّل');
  P.deleteProperty(key);
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({u: u[0], exp: Date.now() + TOKEN_HOURS * 3600000}));
  log_(u[0], 'login');
  return {token: payload + '.' + hmac_(payload, P.getProperty('SECRET')), username: u[0], role: u[1], access: accessOf_(u), warehouse: whTruthy_(u[7]), stock: whTruthy_(u[8]), scope: scopeOf_(u), branch: scopeOf_(u).split('_')[0]};
}
function auth_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || hmac_(parts[0], P.getProperty('SECRET')) !== parts[1]) throw new Error('login required');
  const d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  const u = findUser_(d.u);
  if (!u || d.exp < Date.now() || u[6] === true || u[6] === 'TRUE') throw new Error('login required');
  return {username: u[0], role: u[1], sales: u[5], access: accessOf_(u), warehouse: whTruthy_(u[7]), stock: whTruthy_(u[8]), scope: scopeOf_(u), branch: scopeOf_(u).split('_')[0]};
}

// ---------- products (read only, from the products tab)
function products_() {
  const s = SS.getSheetByName(PRODUCTS_TAB); if (!s) throw new Error('products tab not found: ' + PRODUCTS_TAB);
  const n = s.getLastRow(); if (n < 1) return [];
  const v = s.getRange(1, 1, n, 2).getValues(), seen = {}, out = [];
  let start = 0; for (let i = 0; i < Math.min(6, v.length); i++) if (String(v[i][0]).trim() === 'كود') { start = i + 1; break; }
  for (let i = start; i < v.length; i++) {
    const c = String(v[i][0]).trim(), nm = String(v[i][1]).trim().replace(/\s+/g, ' '), k = c.toUpperCase();
    if (c && nm && !seen[k]) { seen[k] = 1; out.push({code: c, name: nm}); }
  }
  return mergeStore_(out);
}

// ---------- orders sheet layout (columns found by header name, so inserted columns do not break it)
function layout_() {
  const s = SS.getSheetByName(ORDERS_TAB); if (!s) throw new Error('orders tab not found: ' + ORDERS_TAB);
  const top = s.getRange(1, 1, 6, s.getLastColumn()).getValues(), want = {on: 'O.N', date: 'DATE', cust: 'CUSTOMER', sales: 'SALES', code: 'CODE', item: 'ITEM', qty: 'QTY', price: 'PRICE', cash: 'CASH'};
  for (let h = 0; h < top.length; h++) {
    const c = {}, names = top[h].map(x => String(x).trim().toUpperCase());
    for (const k in want) { const i = names.indexOf(want[k]); if (i >= 0) c[k] = i + 1; }
    if (Object.keys(c).length === Object.keys(want).length) {
      const norm = x => String(x).trim().replace(/\s+/g, ' ');
      for (const k in EXTRA_COLS) { const i = top[h].map(norm).indexOf(EXTRA_COLS[k]); if (i >= 0) c[k] = i + 1; } // optional columns
      return {s: s, h: h + 1, c: c, maxCol: Math.max.apply(null, Object.keys(c).map(k => c[k]))};
    }
  }
  throw new Error('orders header row not found (need ' + Object.keys(want).map(k => want[k]).join(', ') + ')');
}
const blank_ = v => v === '' || v === null || v === undefined || v === false;
// next free row = first row AFTER the last row that has a CODE, whose input cells are all empty and that already has an O.N number.
function nextRow_(L) {
  const n = L.s.getLastRow() - L.h; if (n < 1) throw new Error('no order rows');
  const v = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues(), c = L.c;
  let lastCode = -1; for (let i = 0; i < n; i++) if (!blank_(v[i][c.code - 1])) lastCode = i;
  for (let i = lastCode + 1; i < n; i++) {
    const r = v[i];
    if (blank_(r[c.on - 1])) break; // ran out of pre-numbered rows
    if ([c.date, c.cust, c.code, c.qty, c.price].every(k => blank_(r[k - 1]))) return {row: L.h + 1 + i, on: r[c.on - 1]};
  }
  throw new Error('مفيش صفوف مرقّمة فاضية في شيت الأوردرات. زوّد أرقام الأوردرات في الشيت.');
}

function orders_() {
  const L = layout_(), c = L.c, n = L.s.getLastRow() - L.h; if (n < 1) return [];
  const v = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues(), tz = SS.getSpreadsheetTimeZone();
  const by = {}; values_('App_Log').forEach(r => { if (r[2] === 'order_added' && r[3] !== '') by[String(r[3])] = {user: r[1], time: r[0]}; });
  const out = [];
  for (let i = n - 1; i >= 0 && out.length < 300; i--) {
    const r = v[i]; if (blank_(r[c.code - 1])) continue;
    const d = r[c.date - 1], on = r[c.on - 1], q = Number(r[c.qty - 1]) || 0;
    const praw = c.price ? r[c.price - 1] : '';
    const p = blank_(praw) ? null : (Number(praw) || 0);   // empty price stays empty: never shown as zero
    out.push({on: on, date: d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || ''), customer: r[c.cust - 1], sales: r[c.sales - 1], code: r[c.code - 1], desc: r[c.item - 1],
      qty: q, price: p, total: p === null ? null : Math.round(q * p * 100) / 100, cash: r[c.cash - 1] === true,
      len: c.len ? r[c.len - 1] : '', noz: c.noz ? r[c.noz - 1] : '', cap: c.cap ? r[c.cap - 1] : '', enteredBy: (by[String(on)] || {}).user || ''});
  }
  return out;
}

function addOrder_(b, me) {
  const pr = products_().find(p => p.code.toUpperCase() === String(b.code || '').trim().toUpperCase());
  const qty = Number(b.qty), price = Number(b.price), cust = String(b.customer || '').trim().slice(0, 200), cash = b.cash === true;
  if (!pr) throw new Error('الكود مش موجود في قائمة المنتجات');
  const ex = extras_(b, false);
  if (!cust || /^[=+\-@]/.test(cust) || !(qty > 0) || !(price >= 0)) throw new Error('بيانات ناقصة أو غلط (اسم العميل لازم يبدأ بحرف)');
  const L = layout_(), t = nextRow_(L), c = L.c, s = L.s;
  // re-check this row right before writing (someone may be typing in the sheet)
  const chk = s.getRange(t.row, 1, 1, L.maxCol).getValues()[0];
  if (![c.date, c.cust, c.code, c.qty, c.price].every(k => blank_(chk[k - 1]))) throw new Error('الصف اتشغل دلوقتي، جرّب تاني');
  const tz = SS.getSpreadsheetTimeZone(), today = Utilities.parseDate(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), tz, 'yyyy-MM-dd');
  s.getRange(t.row, c.date).setValue(today);
  s.getRange(t.row, c.cust).setValue(cust);
  const sales = String(b.sales || me.sales || '').toUpperCase();
  if (isSalesLetter_(sales)) s.getRange(t.row, c.sales).setValue(sales);
  s.getRange(t.row, c.code).setValue(pr.code);
  s.getRange(t.row, c.qty).setValue(qty);
  s.getRange(t.row, c.price).setValue(price);
  s.getRange(t.row, c.cash).setValue(cash);
  for (const k in ex) if (L.c[k] && ex[k] !== '') s.getRange(t.row, L.c[k]).setValue(ex[k]);
  SpreadsheetApp.flush();
  log_(me.username, 'order_added', {on: t.on, row: t.row, customer: cust, code: pr.code, qty: qty, price: price, cash: cash});
  return {ok: 1, on: t.on, row: t.row, desc: s.getRange(t.row, c.item).getValue() || pr.name};
}

// optional text fields (length / nozzle colour / over-cap colour). Returns only the keys present in b.
function extras_(b, onlyPresent) {
  const out = {};
  for (const k in EXTRA_COLS) {
    if (onlyPresent && b[k] === undefined) continue;
    const v = String(b[k] === undefined || b[k] === null ? '' : b[k]).trim().slice(0, 100);
    if (/^[=+\-@]/.test(v)) throw new Error('القيمة لازم تبدأ بحرف أو رقم: ' + v.slice(0, 20));
    out[k] = v;
  }
  return out;
}

// admin only: edit an existing order in its own row. Writes input columns only, never formula columns.
function editOrder_(b, me) { return applyEdit_(b, me, 'order_edited'); }

// The one guarded write path for changing an existing order: found by O.N, input cells only,
// never a formula column. Used by the admin edit button and by approving a request.
function applyEdit_(b, me, tag) {
  if (me.role !== 'admin') throw new Error('admin only');
  const L = layout_(), c = L.c, s = L.s, on = Number(b.on);
  if (!on) throw new Error('رقم الأوردر غلط');
  const n = s.getLastRow() - L.h; if (n < 1) throw new Error('الأوردر مش موجود');
  const v = s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
  let i = -1; for (let k = 0; k < n; k++) if (Number(v[k][c.on - 1]) === on) { i = k; break; }
  if (i < 0 || blank_(v[i][c.code - 1])) throw new Error('الأوردر مش موجود أو لسه متسجلش');
  const row = L.h + 1 + i;
  const curCode = String(v[i][c.code - 1] || '').trim();
  const pr = products_().find(p => p.code.toUpperCase() === String(b.code || '').trim().toUpperCase());
  // an unchanged code is allowed to be missing from the products tab (old orders); a new code must exist
  if (!pr && String(b.code || '').trim().toUpperCase() !== curCode.toUpperCase()) throw new Error('الكود مش موجود في قائمة المنتجات');
  const code = pr ? pr.code : curCode;
  const qty = Number(b.qty), price = Number(b.price), cust = String(b.customer || '').trim().slice(0, 200), cash = b.cash === true;
  if (!cust || /^[=+\-@]/.test(cust) || !(qty > 0) || !(price >= 0)) throw new Error('بيانات ناقصة أو غلط (اسم العميل لازم يبدأ بحرف)');
  const ex = extras_(b, true);
  s.getRange(row, c.cust).setValue(cust);
  s.getRange(row, c.code).setValue(code);
  s.getRange(row, c.qty).setValue(qty);
  s.getRange(row, c.price).setValue(price);
  s.getRange(row, c.cash).setValue(cash);
  for (const k in ex) if (c[k]) s.getRange(row, c[k]).setValue(ex[k]);
  SpreadsheetApp.flush();
  log_(me.username, tag || 'order_edited', {on: on, row: row, customer: cust, code: code, qty: qty, price: price, cash: cash});
  return {ok: 1, on: on, row: row};
}

// ---------- edit requests: a user proposes new values, the admin approves or rejects them
const REQ_FIELDS = {customer: 'العميل', code: 'الكود', qty: 'الكمية', price: 'السعر', cash: 'كاش/آجل', len: 'طول الشاليمو', noz: 'لون النوزل', cap: 'لون الأوفر كاب'};
const SALES_NAMES = {Y: 'آية', R: 'ريم', S: 'سليمان', N: 'ناجي'};

function requestsTab_() {
  let s = SS.getSheetByName(REQUESTS_TAB);
  if (!s) s = SS.insertSheet(REQUESTS_TAB);
  const last = s.getLastRow();
  if (last === 0) {
    s.getRange(1, 1, 1, REQ_HEADS.length).setValues([REQ_HEADS]).setFontWeight('bold');
    return s;
  }
  const head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(x => String(x).trim());
  if (REQ_HEADS.every((h, i) => head[i] === h)) return s;
  // older layout: keep the rows, remap them by header name
  const rows = last > 1 ? s.getRange(2, 1, last - 1, head.length).getValues() : [];
  const idx = {}; head.forEach((h, i) => { if (h) idx[h] = i; });
  const pick = (r, h) => (idx[h] === undefined ? '' : r[idx[h]]);
  const out = [REQ_HEADS.slice()];
  rows.forEach(r => {
    const st = String(pick(r, 'status') || '').trim().toLowerCase();
    out.push([pick(r, 'O.N'), pick(r, 'requested_by'), pick(r, 'date'), pick(r, 'changes'),
      pick(r, 'summary') || pick(r, 'request'), st === 'done' ? 'approved' : (st || 'pending'), pick(r, 'admin_note'),
      pick(r, 'resolved_by'), pick(r, 'resolved_at')]);
  });
  s.clear();
  s.getRange(1, 1, out.length, REQ_HEADS.length).setValues(out);
  s.getRange(1, 1, 1, REQ_HEADS.length).setFontWeight('bold');
  return s;
}
function dayStr_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v === null || v === undefined ? '' : v).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : s;
}
function fmtVal_(k, v) {
  if (k === 'cash') return v === true || v === 'true' ? 'كاش' : 'آجل';
  return String(v === null || v === undefined ? '' : v);
}
// current values of one order row, by O.N
function orderValues_(on) {
  const L = layout_(), c = L.c, s = L.s, n = s.getLastRow() - L.h;
  if (n < 1) throw new Error('الأوردر مش موجود');
  const v = s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
  for (let i = 0; i < n; i++) {
    if (Number(v[i][c.on - 1]) !== on) continue;
    if (blank_(v[i][c.code - 1])) throw new Error('الأوردر مش موجود أو لسه متسجلش');
    const r = v[i];
    return {
      row: L.h + 1 + i,
      customer: String(r[c.cust - 1] === null || r[c.cust - 1] === undefined ? '' : r[c.cust - 1]).trim(),
      code: String(r[c.code - 1] === null || r[c.code - 1] === undefined ? '' : r[c.code - 1]).trim(),
      qty: Number(r[c.qty - 1]) || 0,
      price: Number(r[c.price - 1]) || 0,
      cash: r[c.cash - 1] === true,
      len: c.len ? String(r[c.len - 1] === null || r[c.len - 1] === undefined ? '' : r[c.len - 1]).trim() : '',
      noz: c.noz ? String(r[c.noz - 1] === null || r[c.noz - 1] === undefined ? '' : r[c.noz - 1]).trim() : '',
      cap: c.cap ? String(r[c.cap - 1] === null || r[c.cap - 1] === undefined ? '' : r[c.cap - 1]).trim() : ''
    };
  }
  throw new Error('رقم الأوردر مش موجود');
}
// validate the values coming from the form; an unchanged code may be missing from the products tab
function normalizeEdit_(b, cur) {
  const cust = String(b.customer === undefined || b.customer === null ? '' : b.customer).trim().slice(0, 200);
  if (!cust || /^[=+\-@]/.test(cust)) throw new Error('اسم العميل لازم يبدأ بحرف');
  const qty = Number(b.qty), price = Number(b.price);
  if (!(qty > 0)) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (!(price >= 0)) throw new Error('السعر مش صح');
  let code = String(b.code === undefined || b.code === null ? '' : b.code).trim();
  const pr = products_().find(p => p.code.toUpperCase() === code.toUpperCase());
  if (pr) code = pr.code;
  else if (code.toUpperCase() !== String(cur.code || '').toUpperCase()) throw new Error('الكود مش موجود في قائمة المنتجات');
  else code = cur.code;
  const ex = extras_(b, true);
  const out = {customer: cust, code: code, qty: qty, price: price, cash: b.cash === true, len: cur.len, noz: cur.noz, cap: cur.cap};
  for (const k of ['len', 'noz', 'cap']) if (ex[k] !== undefined) out[k] = ex[k];
  return out;
}
function requestEdit_(b, me) {
  const on = Number(b.on);
  if (!on) throw new Error('رقم الأوردر غلط');
  const cur = orderValues_(on);
  const nv = normalizeEdit_(b, cur);
  const changes = {};
  for (const k in REQ_FIELDS) {
    const o = cur[k], n = nv[k];
    const same = (k === 'qty' || k === 'price') ? Number(o) === Number(n) : (k === 'cash' ? o === n : String(o) === String(n));
    if (!same) changes[k] = {old: o, new: n};
  }
  if (!Object.keys(changes).length) throw new Error('مفيش أي تعديل في الطلب');
  const dup = editRequests_('pending').requests.filter(r => Number(r.on) === on)[0];
  if (dup) throw new Error('في طلب تعديل مفتوح على الأوردر ده بالفعل (' + dup.by + ')');
  const summary = Object.keys(changes).map(k => REQ_FIELDS[k] + ': ' + fmtVal_(k, changes[k].old) + ' → ' + fmtVal_(k, changes[k].new)).join(' | ');
  requestsTab_().appendRow([on, me.username, new Date().toISOString(), JSON.stringify(changes), summary, 'pending', '']);
  log_(me.username, 'edit_requested', {on: on});
  return {ok: 1, on: on, changes: changes};
}
function stamp_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm');
  return String(v === null || v === undefined ? '' : v).trim();
}
function reqRows_() {
  const s = requestsTab_(), n = s.getLastRow() - 1;
  if (n < 1) return [];
  const v = s.getRange(2, 1, n, REQ_HEADS.length).getValues(), tz = SS.getSpreadsheetTimeZone(), out = [];
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    let st = String(r[5] === null || r[5] === undefined ? '' : r[5]).trim().toLowerCase();
    if (st === 'open') st = 'pending';
    if (st !== 'pending' && st !== 'approved' && st !== 'rejected') continue;
    let ch = {};
    try { ch = JSON.parse(String(r[3] || '{}')) || {}; } catch (e) { ch = {}; }
    out.push({row: i + 2, on: r[0], by: r[1], date: dayStr_(r[2], tz), changes: ch, summary: String(r[4] || ''),
      status: st, note: String(r[6] || ''), resolvedBy: String(r[7] || ''), resolvedAt: stamp_(r[8], tz)});
  }
  return out;
}
// status: pending (default) | approved | rejected | all. Pending cards also carry any field whose
// current order value no longer matches what it was when the request was made.
function editRequests_(status) {
  const all = reqRows_();
  const counts = {pending: 0, approved: 0, rejected: 0};
  all.forEach(r => { if (counts[r.status] !== undefined) counts[r.status]++; });
  let f = String(status || 'pending').trim().toLowerCase();
  if (['pending', 'approved', 'rejected', 'all'].indexOf(f) < 0) f = 'pending';
  const list = all.filter(r => f === 'all' || r.status === f);
  list.sort((a, b) => String(b.resolvedAt || b.date).localeCompare(String(a.resolvedAt || a.date)) || b.row - a.row);
  const out = list.slice(0, 200);
  if (f === 'pending') out.forEach(r => {
    try {
      const cur = orderValues_(Number(r.on)), drift = {};
      for (const k in r.changes) {
        const o = r.changes[k].old, c = cur[k];
        const same = (k === 'qty' || k === 'price') ? Number(o) === Number(c) : (k === 'cash' ? o === c : String(o) === String(c));
        if (!same) drift[k] = c;
      }
      if (Object.keys(drift).length) r.drift = drift;
    } catch (e) { }
  });
  return {requests: out, counts: counts};
}
function resolveRequest_(b, me) {
  const s = requestsTab_(), row = Number(b.row);
  if (!(row >= 2 && row <= s.getLastRow())) throw new Error('الطلب مش موجود');
  const st = String(s.getRange(row, 6).getValue() || '').trim().toLowerCase();
  if (st !== 'pending' && st !== 'open') throw new Error('الطلب ده اتعالج بالفعل');
  const decision = String(b.decision || '').trim().toLowerCase();
  const on = Number(s.getRange(row, 1).getValue());
  if (decision === 'approve') {
    let changes = {};
    try { changes = JSON.parse(String(s.getRange(row, 4).getValue() || '{}')) || {}; } catch (e) { changes = {}; }
    const cur = orderValues_(on);
    const body = {on: on, customer: cur.customer, code: cur.code, qty: cur.qty, price: cur.price, cash: cur.cash, len: cur.len, noz: cur.noz, cap: cur.cap};
    for (const k in changes) body[k] = changes[k].new;
    applyEdit_(body, me, 'order_edited_approved');
    s.getRange(row, 6).setValue('approved');
    s.getRange(row, 8).setValue(me.username);
    s.getRange(row, 9).setValue(Utilities.formatDate(new Date(), SS.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm'));
    if (b.note !== undefined) s.getRange(row, 7).setValue(String(b.note || '').trim().slice(0, 200));
    log_(me.username, 'edit_request_approved', {on: on, row: row});
    return {ok: 1, applied: true, on: on};
  }
  if (decision === 'reject') {
    s.getRange(row, 6).setValue('rejected');
    s.getRange(row, 8).setValue(me.username);
    s.getRange(row, 9).setValue(Utilities.formatDate(new Date(), SS.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm'));
    if (b.note !== undefined) s.getRange(row, 7).setValue(String(b.note || '').trim().slice(0, 200));
    log_(me.username, 'edit_request_rejected', {on: on, row: row});
    return {ok: 1, applied: false, on: on};
  }
  throw new Error('حدد موافقة أو رفض');
}

// ---------- reports (admin): aggregated over the whole orders sheet, never only the 300 shown in the list
function report_(b) {
  const L = layout_(), c = L.c, s = L.s, tz = SS.getSpreadsheetTimeZone();
  const n = s.getLastRow() - L.h;
  const from = dayStr_(b.from, tz), to = dayStr_(b.to, tz);
  const out = {from: from, to: to, orders: 0, qty: 0, value: 0,
    cash: {orders: 0, qty: 0, value: 0}, credit: {orders: 0, qty: 0, value: 0},
    users: [], sales: [], topCustomers: [], topCodes: []};
  if (n < 1) return out;
  const v = s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
  const by = {};
  values_('App_Log').forEach(r => { if (r[2] === 'order_added' && r[3] !== '') by[String(r[3])] = r[1]; });
  const users = {}, custs = {}, codes = {}, sales = {};
  const bump = (o, q, val) => { o.orders++; o.qty += q; o.value += val; };
  for (let i = 0; i < n; i++) {
    const r = v[i];
    if (blank_(r[c.code - 1])) continue;
    const d = dayStr_(r[c.date - 1], tz);
    if (from && d && d < from) continue;
    if (to && d && d > to) continue;
    const q = Number(r[c.qty - 1]) || 0, p = Number(r[c.price - 1]) || 0;
    const tot = Math.round(q * p * 100) / 100, isCash = r[c.cash - 1] === true;
    out.orders++; out.qty += q; out.value += tot;
    const bucket = isCash ? out.cash : out.credit;
    bucket.orders++; bucket.qty += q; bucket.value += tot;
    const on = String(r[c.on - 1]);
    const u = by[on] || '(غير معروف)';
    if (!users[u]) users[u] = {user: u, orders: 0, qty: 0, value: 0};
    bump(users[u], q, tot);
    const cn = String(r[c.cust - 1] === null || r[c.cust - 1] === undefined ? '' : r[c.cust - 1]).trim() || '(بدون اسم)';
    if (!custs[cn]) custs[cn] = {name: cn, orders: 0, qty: 0, value: 0};
    bump(custs[cn], q, tot);
    const cd = String(r[c.code - 1] === null || r[c.code - 1] === undefined ? '' : r[c.code - 1]).trim();
    if (!codes[cd]) codes[cd] = {code: cd, desc: String(r[c.item - 1] || ''), orders: 0, qty: 0, value: 0};
    bump(codes[cd], q, tot);
    const sl = String(r[c.sales - 1] === null || r[c.sales - 1] === undefined ? '' : r[c.sales - 1]).trim().toUpperCase() || '(بدون)';
    if (!sales[sl]) sales[sl] = {letter: sl, name: SALES_NAMES[sl] || '', orders: 0, qty: 0, value: 0};
    bump(sales[sl], q, tot);
  }
  const r2 = x => Math.round(x * 100) / 100;
  out.value = r2(out.value); out.cash.value = r2(out.cash.value); out.credit.value = r2(out.credit.value);
  const top = (o, k) => Object.keys(o).map(x => o[x]).map(x => { x.value = r2(x.value); return x; })
    .sort((a, b) => b.value - a.value || b.orders - a.orders).slice(0, k);
  out.users = top(users, 50);
  out.sales = top(sales, 20);
  out.topCustomers = top(custs, 10);
  out.topCodes = top(codes, 10);
  return out;
}

// ---------- customer products (any signed-in user): every product a customer has taken before
const CUST_MAX_PRODUCTS = 300;
// matching key: trimmed, single-spaced, Arabic letters unified (أإآ -> ا, ة -> ه, ى -> ي), tashkeel dropped, lower-cased
function custKey_(v) {
  return String(v === null || v === undefined ? '' : v).trim().replace(/\s+/g, ' ')
    .replace(/[\u064B-\u0652\u0670\u0640]/g, '')
    .replace(/[\u0623\u0625\u0622\u0671]/g, '\u0627').replace(/\u0629/g, '\u0647').replace(/\u0649/g, '\u064A')
    .toLowerCase();
}
function custName_(v) { return String(v === null || v === undefined ? '' : v).trim().replace(/\s+/g, ' '); }
function ordersRows_() {
  const L = layout_(), n = L.s.getLastRow() - L.h;
  return {L: L, n: n, v: n < 1 ? [] : L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues()};
}

// distinct customer names from the whole orders sheet (for the name box on the page)
function customers_() {
  const o = ordersRows_(), c = o.L.c, seen = {}, out = [];
  for (let i = 0; i < o.n; i++) {
    const r = o.v[i]; if (blank_(r[c.code - 1])) continue;
    const name = custName_(r[c.cust - 1]); if (!name) continue;
    const k = custKey_(name);
    if (!seen[k]) { seen[k] = {name: name, orders: 0}; out.push(seen[k]); }
    seen[k].orders++;
  }
  return out.sort((a, b) => a.name.localeCompare(b.name));
}

// one customer -> every product they took before, newest product first
function customerProducts_(b) {
  const q = custName_(b.customer);
  if (!q) throw new Error('اكتب اسم العميل الأول');
  const r2 = x => Math.round(x * 100) / 100;
  const out = {query: q, matched: [], products: [], orders: 0, qty: 0, value: 0, lastDate: '', firstDate: '', more: 0};
  const o = ordersRows_(), c = o.L.c, tz = SS.getSpreadsheetTimeZone();
  if (o.n < 1) return out;
  const qk = custKey_(q), exact = [], loose = [];
  for (let i = 0; i < o.n; i++) {
    const r = o.v[i]; if (blank_(r[c.code - 1])) continue;
    const name = custName_(r[c.cust - 1]), k = custKey_(name);
    if (!k) continue;
    if (k === qk) exact.push({r: r, name: name});
    else if (k.indexOf(qk) === 0 || k.split(' ').some(w => w.indexOf(qk) === 0)) loose.push({r: r, name: name});
  }
  const hits = exact.length ? exact : loose;   // exact name wins; otherwise names that start with what was typed
  if (!hits.length) return out;
  const byName = {}, byCode = {};
  for (let i = 0; i < hits.length; i++) {
    const r = hits[i].r, name = hits[i].name, nk = custKey_(name);
    const code = custName_(r[c.code - 1]); if (!code) continue;
    const desc = custName_(r[c.item - 1]);
    const qty = Number(r[c.qty - 1]) || 0, price = Number(r[c.price - 1]) || 0;
    const date = dayStr_(r[c.date - 1], tz), on = r[c.on - 1], val = r2(qty * price);
    out.orders++; out.qty += qty; out.value += val;
    if (date && (!out.lastDate || date > out.lastDate)) out.lastDate = date;
    if (date && (!out.firstDate || date < out.firstDate)) out.firstDate = date;
    if (!byName[nk]) byName[nk] = {name: name, orders: 0, qty: 0, value: 0, lastDate: ''};
    const nm = byName[nk]; nm.orders++; nm.qty += qty; nm.value = r2(nm.value + val);
    if (date && date > nm.lastDate) nm.lastDate = date;
    const ck = code.toUpperCase();
    if (!byCode[ck]) byCode[ck] = {code: code, desc: desc, qty: 0, orders: 0, value: 0, lastDate: '', lastPrice: null, lastOn: '', firstDate: ''};
    const p = byCode[ck];
    p.qty += qty; p.orders++; p.value = r2(p.value + val);
    if (date && (!p.lastDate || date >= p.lastDate)) { p.lastDate = date; p.lastPrice = price; p.lastOn = on; if (desc) p.desc = desc; }
    else if (!p.desc && desc) p.desc = desc;
    if (date && (!p.firstDate || date < p.firstDate)) p.firstDate = date;
  }
  out.value = r2(out.value);
  out.matched = Object.keys(byName).map(k => byName[k]).sort((a, b) => b.orders - a.orders || a.name.localeCompare(b.name));
  let list = Object.keys(byCode).map(k => byCode[k]);
  list.sort((a, b) => String(b.lastDate || '').localeCompare(String(a.lastDate || '')) || a.code.localeCompare(b.code));
  if (list.length > CUST_MAX_PRODUCTS) { out.more = list.length - CUST_MAX_PRODUCTS; list = list.slice(0, CUST_MAX_PRODUCTS); }
  out.products = list;
  return out;
}

// ---------- customer balances (read only, from the separate "Customer Balances 2026" spreadsheet)
// Row 2 = headers, data from row 3. الأعمدة بتتحدد من صف العناوين (balCols_) مش بأحرف ثابتة،
// لأن محمد بيحرّك أعمدة الشيت (رصيد أول المدة كان R وبقى B).
function balCols_(s) {
  const d = {opening: 1, code: 2, cls: 3, debt: 4, name: 5, due: 6, letter: 7, volume: 8, orders: 10}; // B C D E F G H I K
  try {
    const h = s.getRange(2, 1, 1, 16).getValues()[0], seen = {};
    for (let i = 0; i < h.length; i++) {
      const t = csNorm_(h[i]); if (!t) continue;
      if (seen.opening === undefined && t.indexOf('رصيد') >= 0 && (t.indexOf('اول') >= 0 || t.indexOf('مده') >= 0)) seen.opening = i;
      else if (seen.code === undefined && t.indexOf('كود') >= 0) seen.code = i;
      else if (seen.cls === undefined && t.indexOf('تصنيف') >= 0) seen.cls = i;
      else if (seen.debt === undefined && t.indexOf('مديوني') >= 0) seen.debt = i;
      else if (seen.name === undefined && (t === 'العميل' || t.indexOf('اسم العميل') >= 0)) seen.name = i;
      else if (seen.due === undefined && t.indexOf('مستحق') >= 0) seen.due = i;
      else if (seen.volume === undefined && t.indexOf('حجم') >= 0) seen.volume = i;
      else if (seen.orders === undefined && t.indexOf('اوردر') >= 0) seen.orders = i;
    }
    for (const k in seen) d[k] = seen[k];
    if (seen.code !== undefined && seen.cls === undefined) d.cls = seen.code + 1;
    if (seen.due !== undefined) d.letter = seen.due + 1;   // عمود الحرف (S/A) اللي جنب المستحق
  } catch (e) {}
  return d;
}
function balances_() {
  const ss = SpreadsheetApp.openById(BALANCES_ID);
  const s = ss.getSheetByName(BALANCES_TAB) || ss.getSheets()[0];
  const n = s.getLastRow() - 2; if (n < 1) return {customers: []};
  const num = v => typeof v === 'number' ? v : (Number(String(v === null || v === undefined ? '' : v).replace(/[,\s]/g, '')) || 0);
  const txt = v => String(v === null || v === undefined ? '' : v).trim();
  const c = balCols_(s);
  const v = s.getRange(3, 1, n, 16).getValues(), out = [];
  v.forEach(r => {
    const name = custName_(r[c.name]); if (!name) return;   // skip empty rows, keep scanning (the sheet has gaps)
    out.push({code: txt(r[c.code]), cls: txt(r[c.cls]), debt: Math.round(num(r[c.debt]) * 100) / 100, name: name, due: num(r[c.due]),
      sales: txt(r[c.letter]).toUpperCase(), volume: num(r[c.volume]), orders: num(r[c.orders])});
  });
  return {customers: out};
}
// ---------- warehouse (Products Store 2026): صرف / إضافة / مرتجع
// Writes ONE movement row into the right tab, matching every column by HEADER TEXT and never
// touching a cell that holds a formula (descriptions, balances, counts and IMPORTRANGE columns).
const STORE_ID_DEFAULT = '1xmBgmvoCFTsrE_Xjd3-HgbdFS2rSGNV_bWABHma5IQk'; // "Products Store 2027"
const STORE_CODES_TAB = 'الاكواد';
const WH_TYPES = {
  issue:   {tab: 'المنصرف',        qty: ['المنصرف', 'الكمية'], party: ['العميل']},
  receipt: {tab: 'الوارد',         qty: ['الكمية'],            party: ['الجهة']},
  ret:     {tab: 'ارتجع المبيعات', qty: ['الكمية'],            party: ['اسم العميل', 'العميل']},
  pret:    {tab: 'ارتجع المشتريات', qty: ['الكمية'],           party: ['اسم العميل', 'العميل'], permit: ['رقم الفاتورة', 'رقم الاذن']}
};
const WH_ALIAS = {
  date:   ['التاريخ'],
  permit: ['رقم الاذن', 'رقم الإذن'],
  code:   ['كود الصنف', 'رقم الصنف'],
  desc:   ['الصنف', 'أسم الصنف', 'اسم الصنف'],
  on:     ['O.N']
};
const WH_TYPE_AR = {issue: 'صرف', receipt: 'إضافة', ret: 'مرتجع'};
const whTruthy_ = v => v === true || String(v === null || v === undefined ? '' : v).trim().toUpperCase() === 'TRUE';
// header comparison key: trim, drop tatweel/tashkeel, unify alef/ta/ya, drop dots and spaces, upper-case
function whNorm_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/[\u0640\u064B-\u0652]/g, '').trim()
    .replace(/[\u0623\u0625\u0622\u0671]/g, '\u0627').replace(/\u0629/g, '\u0647').replace(/\u0649/g, '\u064A')
    .replace(/[.\s\u00A0]+/g, '').toUpperCase();
}
function whNeed_(me) { if (!(me.access === 'admin' || me.access === 'store')) throw new Error('الصفحة دي للمخازن والأدمن بس'); }
// معرّفات الشيتات الأربعة (تُملأ بعد فحص Drive؛ Script Properties تقدر تظبطها)
const STORE_IDS = {
  main_products:   '1xmBgmvoCFTsrE_Xjd3-HgbdFS2rSGNV_bWABHma5IQk', // Products Store 2027
  main_materials:  '1EGnQR1FeiI-j-_8-yAaIB4S5zOtzF6iTXgdbFw3KBug', // Materials Store 2027
  branch_products: '1oFvm5mgSxpTh0w4tKeFhNOyUiHotCX5WDMaAJkF1awg', // Sub Products Store 2027
  branch_materials:'1W_TTQLRwWhOGSSdGzKDXc5erPDGDqxXLy0vzeODYVCQ'  // Sub Materials Store 2027
};
function whStoreId_() {
  const ctx = WH_CTX, prop = WH_PROP_(ctx.branch, ctx.store);
  const configured = String(P.getProperty(prop) || '').trim() || String(STORE_IDS[whCtxKey_()] || '').trim();
  if (configured) return configured;
  if (ctx.branch === 'main' && ctx.store === 'products') return String(P.getProperty('STORE_ID') || '').trim() || STORE_ID_DEFAULT;
  throw new Error('معرّف شيت ' + (ctx.branch === 'main' ? 'الرئيسي' : 'الفرعي') + ' / ' +
    (ctx.store === 'products' ? 'المنتجات' : 'الخامات') + ' لسه متسجلش في Script Properties (' + prop + ')');
}
function whBook_() {
  const id = whStoreId_();
  let book = null;
  try { book = SpreadsheetApp.openById(id); } catch (e) { book = null; }
  if (!book) throw new Error('مش قادر أفتح شيت المخزن (' + id + ') — تأكد من الرابط والصلاحية');
  // a stored id from an older setup must still be the real store: it has to carry the balance and issue tabs
  const names = book.getSheets().map(sh => whNorm_(sh.getName()));
  const ok = names.indexOf(whNorm_(STOCK_TAB)) >= 0 && names.indexOf(whNorm_(WH_TYPES.issue.tab)) >= 0;
  if (ok) return book;
  throw new Error('الشيت المربوط بالمخزن ده مفيهوش تاب ' + STOCK_TAB + ' أو ' + WH_TYPES.issue.tab + ' (' + book.getName() + ')');
}
// إعداد معرّفات الشيتات الأربعة من التطبيق (أدمن بس) أو من محرر Apps Script
const STORE_KEYS_ = ['STORE_MAIN_PRODUCTS', 'STORE_MAIN_MATERIALS', 'STORE_BRANCH_PRODUCTS', 'STORE_BRANCH_MATERIALS'];
function storeConfig_(b, me) {
  whNeedAdmin_(me);
  const ids = b && b.ids && typeof b.ids === 'object' ? b.ids : null;
  if (ids) {
    STORE_KEYS_.forEach(k => {
      if (ids[k] !== undefined) {
        const v = String(ids[k] || '').trim();
        if (v) P.setProperty(k, v); else P.deleteProperty(k);
      }
    });
    if (ids.STORE_ID !== undefined) {
      const v = String(ids.STORE_ID || '').trim();
      if (v) P.setProperty('STORE_ID', v); else P.deleteProperty('STORE_ID');
    }
  }
  const out = {configured: {}, names: {}};
  STORE_KEYS_.forEach(k => {
    const ctxKey = k === 'STORE_MAIN_PRODUCTS' ? 'main_products' : k === 'STORE_MAIN_MATERIALS' ? 'main_materials' : k === 'STORE_BRANCH_PRODUCTS' ? 'branch_products' : 'branch_materials';
    const id = String(P.getProperty(k) || '').trim() || String(STORE_IDS[ctxKey] || '').trim() || (k === 'STORE_MAIN_PRODUCTS' ? String(P.getProperty('STORE_ID') || '').trim() || STORE_ID_DEFAULT : '');
    out.configured[k] = id;
    if (id) { try { out.names[k] = SpreadsheetApp.openById(id).getName(); } catch (e) { out.names[k] = 'N/A: ' + e.message; } }
  });
  return out;
}
// مسح Drive: بيرجع كل شيتات Google، ولو بعت id بيفحص تاباته وأول صفوفه (أدمن بس)
function driveScan_(b, me) {
  whNeedAdmin_(me);
  const lim = Math.min(200, Math.max(1, Number(b.limit) || 100));
  const files = [], seen = {};
  const it = DriveApp.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext() && files.length < lim) {
    const f = it.next(), id = f.getId();
    if (seen[id]) continue;
    seen[id] = 1;
    files.push({id: id, name: f.getName(), updated: f.getLastUpdated() ? Utilities.formatDate(f.getLastUpdated(), SS.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm') : ''});
  }
  let sheet = null;
  const id = String((b && b.id) || '').trim();
  if (id) {
    const ss = SpreadsheetApp.openById(id), tabs = [];
    const all = ss.getSheets();
    for (let i = 0; i < Math.min(25, all.length); i++) {
      const sh = all[i], lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
      const n = Math.min(5, lastRow), c = Math.min(12, lastCol);
      const values = n > 0 && c > 0 ? sh.getRange(1, 1, n, c).getValues() : [];
      tabs.push({name: sh.getName(), rows: lastRow, cols: lastCol, head: values.map(r => r.map(v => String(v === null || v === undefined ? '' : v).trim().slice(0, 60)))});
    }
    sheet = {id: id, name: ss.getName(), url: ss.getUrl(), totalTabs: all.length, tabs: tabs};
  }
  return {files: files, sheet: sheet};
}
// شغّل الدالة دي مرة واحدة من محرر Apps Script (Run) عشان تسرد كل الشيتات وتاباتها في View > Logs
function scanDrive() {
  const out = [];
  const it = DriveApp.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) {
    const f = it.next();
    let tabs = '';
    try { tabs = SpreadsheetApp.openById(f.getId()).getSheets().map(sh => sh.getName()).join(' | '); } catch (e) { tabs = 'ERR ' + e.message; }
    out.push(f.getId() + ' :: ' + f.getName() + ' :: ' + tabs);
    Logger.log(out[out.length - 1]);
  }
  Logger.log('scanDrive: ' + out.length + ' spreadsheets');
  return out.length;
}
// فحص سريع للربط: شغّلها من محرر Apps Script (Run) عشان تتأكد إن الأربع شيتات والأعمدة مظبوطة
function verify2027() {
  ['main_products', 'main_materials', 'branch_products', 'branch_materials'].forEach(k => {
    const id = STORE_IDS[k] || String(P.getProperty('STORE_' + k.toUpperCase()) || '').trim();
    try {
      const ss = SpreadsheetApp.openById(id);
      const tabs = ss.getSheets().map(sh => sh.getName() + '(' + sh.getLastRow() + ')').join(' | ');
      Logger.log(k + ' -> ' + ss.getName() + ' [' + id + '] :: ' + tabs);
      ['issue', 'receipt', 'ret', 'pret'].forEach(t => {
        try { const L = whLayout_(ss, t); Logger.log('   ' + t + ' => ' + L.s.getName() + ' hdrRow=' + L.h + ' cols=' + JSON.stringify(L.cols)); }
        catch (e) { Logger.log('   ' + t + ' => ERR ' + e.message); }
      });
    } catch (e) { Logger.log(k + ' => ERR ' + e.message); }
  });
  try { Logger.log('Orders 2027 header: ' + SS.getSheetByName('Sheet1').getRange(1, 1, 1, 20).getValues()[0].join(' | ')); } catch (e) { Logger.log('Orders ERR ' + e.message); }
  try { const bs = SpreadsheetApp.openById(BALANCES_ID); Logger.log('Balances: ' + bs.getName() + ' :: ' + bs.getSheets().map(s => s.getName() + '(' + s.getLastRow() + ')').join(' | ')); } catch (e) { Logger.log('Balances ERR ' + e.message); }
  return 1;
}
// شيتات الخامات بتسمّي تاب مرتجع المبيعات «إرتجع للمخزن» بدل «ارتجع المبيعات»
const WH_TAB_ALIAS = {'ارتجع المبيعات': ['إرتجع للمخزن', 'ارتجع للمخزن']};
function whTab_(ss, name) {
  const cands = [name].concat(WH_TAB_ALIAS[name] || []).map(whNorm_), all = ss.getSheets();
  for (let i = 0; i < cands.length; i++)
    for (let j = 0; j < all.length; j++) if (whNorm_(all[j].getName()) === cands[i]) return all[j];
  throw new Error('التاب مش موجود في شيت المخازن: ' + name);
}
// find the header row and the column of every field, by header text only (never by position)
function whLayout_(ss, type) {
  const t = WH_TYPES[type]; if (!t) throw new Error('نوع الحركة مش معروف');
  const s = whTab_(ss, t.tab), lastRow = s.getLastRow(), lastCol = Math.max(1, s.getLastColumn());
  if (lastRow < 1) throw new Error('التاب فاضي: ' + t.tab);
  const probe = s.getRange(1, 1, Math.min(8, lastRow), lastCol).getValues();
  const want = {date: WH_ALIAS.date, permit: t.permit || WH_ALIAS.permit, party: t.party, code: WH_ALIAS.code, desc: WH_ALIAS.desc, qty: t.qty, on: WH_ALIAS.on};
  let best = null;
  for (let h = 0; h < probe.length; h++) {
    const names = probe[h].map(whNorm_), cols = {};
    for (const k in want) {
      for (let i = 0; i < want[k].length && cols[k] === undefined; i++) {
        const j = names.indexOf(whNorm_(want[k][i]));
        if (j >= 0) cols[k] = j + 1;
      }
    }
    const hit = ['date', 'permit', 'code', 'qty'].filter(k => cols[k]).length;
    if (cols.date && cols.code && cols.qty && (!best || hit > best.hit)) best = {h: h + 1, cols: cols, hit: hit};
  }
  if (!best) throw new Error('مش لاقي صف العناوين في ' + t.tab + ' (لازم التاريخ وكود الصنف والكمية)');
  if (!best.cols.permit) throw new Error('عمود رقم الإذن مش موجود في ' + t.tab);
  return {s: s, tab: t.tab, h: best.h, cols: best.cols, maxCol: lastCol, t: t};
}
// last row that has data in any of the movement columns (formula columns that resolve to "" count as empty)
function whLastDataRow_(L) {
  const n = L.s.getLastRow() - L.h; if (n < 1) return L.h;
  const cols = [];
  for (const k in L.cols) if (L.cols[k] && cols.indexOf(L.cols[k]) < 0) cols.push(L.cols[k]);
  let last = L.h;
  cols.forEach(c => {
    const v = L.s.getRange(L.h + 1, c, n, 1).getValues();
    for (let i = v.length - 1; i >= 0; i--) {
      const x = v[i][0];
      if (x !== '' && x !== null && x !== undefined) { if (L.h + 1 + i > last) last = L.h + 1 + i; break; }
    }
  });
  return last;
}
function whDay_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v === null || v === undefined ? '' : v).trim(), m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  const d = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return d ? (d[3] + '-' + ('0' + d[2]).slice(-2) + '-' + ('0' + d[1]).slice(-2)) : s;
}
function whDate_(v, tz) {
  const s = whDay_(v, tz), m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  return isNaN(d.getTime()) ? null : d;
}
function whCol_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function whText_(v, max) {
  const s = String(v === null || v === undefined ? '' : v).trim().replace(/\s+/g, ' ');
  if (/^[=+\-@]/.test(s)) throw new Error('القيمة لازم تبدأ بحرف أو رقم');
  return s.slice(0, max || 120);
}
function whNum_(v) { const s = String(v === null || v === undefined ? '' : v).replace(/[,\s]/g, ''); return s === '' ? null : Number(s); }
// item master: code + description from الاكواد
function whProducts_() {
  const s = whTab_(whBook_(), STORE_CODES_TAB), n = s.getLastRow();
  if (n < 1) return [];
  const v = s.getRange(1, 1, n, 2).getValues(), seen = {}, out = [];
  let start = 2; for (let i = 0; i < Math.min(6, v.length); i++) if (whNorm_(v[i][0]) === whNorm_('كود')) { start = i + 1; break; }
  for (let i = start; i < v.length; i++) {
    const c = String(v[i][0] === null || v[i][0] === undefined ? '' : v[i][0]).trim();
    const d = String(v[i][1] === null || v[i][1] === undefined ? '' : v[i][1]).trim().replace(/\s+/g, ' ');
    const k = c.toUpperCase();
    if (c && !seen[k]) { seen[k] = 1; out.push({code: c, desc: d}); }
  }
  return out;
}
function warehouseProducts_() { return {products: whProducts_()}; }

function warehouseMove_(b, me) {
  const type = String(b.type || '').trim().toLowerCase();
  if (WH_WRITE.indexOf(type) < 0) throw new Error('نوع الحركة لازم يكون صرف أو إضافة أو مرتجع');
  const permit = whText_(b.permit, 40), party = whText_(b.party, 120), code = whText_(b.code, 60);
  const qty = whNum_(b.qty), on = whNum_(b.on);
  if (!permit) throw new Error('رقم الإذن مطلوب');
  if (!code) throw new Error('كود الصنف مطلوب');
  if (!(qty > 0)) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (on !== null && !(on > 0)) throw new Error('رقم الأوردر مش صح');
  if (b.force === true && on === null && type !== 'ret' && !party) throw new Error('في الصرف/الإضافة من غير رقم أوردر لازم تكتب ' + (type === 'issue' ? 'العميل' : 'الجهة'));
  const ss = whBook_(), L = whLayout_(ss, type), tz = ss.getSpreadsheetTimeZone();
  const when = b.date ? whDate_(b.date, tz) : null;
  if (b.date && !when) throw new Error('التاريخ مش صح');
  const last = whLastDataRow_(L), row = last + 1;
  if (row > L.s.getMaxRows()) L.s.insertRowsAfter(L.s.getMaxRows(), Math.max(50, row - L.s.getMaxRows() + 10));
  const forms = L.s.getRange(row, 1, 1, L.maxCol).getFormulas()[0];
  const isF = c => c && String(forms[c - 1] || '').trim().charAt(0) === '=';
  // a formula column that is driven by the order number: without an O.N it can only resolve to ""
  // exception movement (no order number): the user filled the customer and item himself, so the app
  // replaces the order lookup formula in THIS new row only, and only for the customer / item code cells.
  const force = b.force === true, overwrite = {};
  if (force && on === null) {
    if (party) overwrite[L.cols.party] = 1;
    overwrite[L.cols.code] = 1;
  }
  const blocked = [];
  if (isF(L.cols.code) && on === null && !overwrite[L.cols.code]) blocked.push('كود الصنف');
  if (isF(L.cols.party) && party && on === null && !overwrite[L.cols.party]) blocked.push('العميل');
  if (blocked.length) throw new Error('في ' + L.tab + ' الخانات دي معمولة بمعادلة بتربطها برقم الأوردر (' + blocked.join(' و ') + ')، فمحتاجة رقم أوردر. اكتب رقم الأوردر، أو سجّل الحركة يدوي في الشيت.');
  // never overwrite an existing value or a formula in the row we are about to use
  const cur = L.s.getRange(row, 1, 1, L.maxCol).getValues()[0];
  const vals = {date: when || new Date(), permit: /^\d+$/.test(permit) ? Number(permit) : permit, party: party,
    code: code, qty: qty, on: on === null ? '' : on};
  const wrote = [], skipped = [], overwritten = [];
  for (const k in vals) {
    const c = L.cols[k]; if (!c) continue;
    if (isF(c)) {
      if (!overwrite[c]) { skipped.push(k); continue; }
      overwritten.push(whCol_(c) + row);   // formula cell this movement deliberately replaces
    }
    if (String(cur[c - 1] === null || cur[c - 1] === undefined ? '' : cur[c - 1]).trim() !== '') { skipped.push(k); continue; }
    L.s.getRange(row, c).setValue(vals[k]); wrote.push(k);
  }
  SpreadsheetApp.flush();
  const back = L.s.getRange(row, 1, 1, L.maxCol).getValues()[0];
  const got = k => L.cols[k] ? back[L.cols[k] - 1] : '';
  const out = {ok: 1, type: type, tab: L.tab, row: row, wrote: wrote, skipped: skipped, overwritten: overwritten,
    row_values: {date: whDay_(got('date'), tz), permit: got('permit'), party: got('party'), code: got('code'),
      desc: got('desc'), qty: got('qty'), on: got('on')}};
  if (!String(got('code') === null || got('code') === undefined ? '' : got('code')).trim()) {
    wrote.forEach(k => { const c = L.cols[k]; if (c) L.s.getRange(row, c).clearContent(); });   // leave no half row
    SpreadsheetApp.flush();
    throw new Error('الكود مش اتسجل: خانة كود الصنف في ' + L.tab + ' بتتملى من رقم الأوردر، ورقم الأوردر ده مش موجود. راجع رقم الأوردر أو اكتب الحركة يدوي.');
  }
  stockCacheClear_();
  log_(me.username, 'wh_' + type, {on: on === null ? '' : on, row: row, customer: party, code: code, qty: qty});
  return out;
}
function warehouseRecent_(b) {
  const type = String(b.type || '').trim().toLowerCase();
  if (!WH_TYPES[type]) throw new Error('نوع الحركة مش معروف');
  const lim = Math.min(100, Math.max(1, Number(b.limit) || 20));
  const ss = whBook_(), L = whLayout_(ss, type), tz = ss.getSpreadsheetTimeZone();
  const last = whLastDataRow_(L), from = Math.max(L.h + 1, last - lim * 2 + 1);
  const items = [];
  if (last > L.h) {
    const n = last - from + 1, grid = L.s.getRange(from, 1, n, L.maxCol).getValues();
    for (let i = grid.length - 1; i >= 0 && items.length < lim; i--) {
      const r = grid[i], g = k => L.cols[k] ? r[L.cols[k] - 1] : '';
      const any = ['date', 'permit', 'code', 'qty', 'on'].some(k => String(g(k) === null || g(k) === undefined ? '' : g(k)).trim() !== '');
      if (!any) continue;
      items.push({row: from + i, date: whDay_(g('date'), tz), permit: g('permit'), party: g('party'), code: g('code'),
        desc: g('desc'), qty: g('qty'), on: g('on')});
    }
  }
  return {type: type, tab: L.tab, items: items};
}
// Run this ONCE from the editor (select authStore > Run) to approve access to all configured store books, then deploy a new version.
function authStore() {
  STORE_KEYS_.forEach(k => {
    const ctxKey = k === 'STORE_MAIN_PRODUCTS' ? 'main_products' : k === 'STORE_MAIN_MATERIALS' ? 'main_materials' : k === 'STORE_BRANCH_PRODUCTS' ? 'branch_products' : 'branch_materials';
    const id = String(P.getProperty(k) || '').trim() || String(STORE_IDS[ctxKey] || '').trim() || (k === 'STORE_MAIN_PRODUCTS' ? String(P.getProperty('STORE_ID') || '').trim() || STORE_ID_DEFAULT : '');
    if (!id) { Logger.log(k + ': not configured'); return; }
    try {
      const ss = SpreadsheetApp.openById(id);
      const n = ss.getSheetByName(STORE_CODES_TAB) ? ss.getSheetByName(STORE_CODES_TAB).getLastRow() : -1;
      Logger.log(k + ' -> ' + ss.getName() + ' (' + id + '), ' + STORE_CODES_TAB + ' rows=' + n);
    } catch (e) { Logger.log(k + ' -> ERROR ' + e.message); }
  });
}

// admin: fix a recorded movement in place. Same rule as the write path - every cell is checked for a
// formula first, and only the customer / item code cells of a movement with no order number may be replaced.
const WH_FIELD_AR = {date: 'التاريخ', permit: 'رقم الإذن', party: 'العميل', code: 'كود الصنف', qty: 'الكمية', on: 'رقم الأوردر'};
function warehouseEdit_(b, me) {
  const type = String(b.type || '').trim().toLowerCase();
  if (WH_WRITE.indexOf(type) < 0) throw new Error('نوع الحركة مش معروف');
  const row = Number(b.row), ss = whBook_(), L = whLayout_(ss, type), tz = ss.getSpreadsheetTimeZone();
  const last = whLastDataRow_(L);
  if (!(row >= L.h + 1 && row <= last)) throw new Error('الحركة مش موجودة في ' + L.tab);
  const permit = whText_(b.permit, 40), party = whText_(b.party, 120), code = whText_(b.code, 60);
  const qty = whNum_(b.qty), on = whNum_(b.on);
  if (!permit) throw new Error('رقم الإذن مطلوب');
  if (!code) throw new Error('كود الصنف مطلوب');
  if (!(qty > 0)) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (on !== null && !(on > 0)) throw new Error('رقم الأوردر مش صح');
  const when = b.date ? whDate_(b.date, tz) : null;
  if (b.date && !when) throw new Error('التاريخ مش صح');
  const forms = L.s.getRange(row, 1, 1, L.maxCol).getFormulas()[0];
  const cur = L.s.getRange(row, 1, 1, L.maxCol).getValues()[0];
  const isF = c => c && String(forms[c - 1] || '').trim().charAt(0) === '=';
  const force = b.force === true && on === null;
  const vals = {date: when, permit: /^\d+$/.test(permit) ? Number(permit) : permit, party: party, code: code,
    qty: qty, on: on === null ? '' : on};
  const locked = [], plan = [], snap = [];
  for (const k in vals) {
    const c = L.cols[k]; if (!c || vals[k] === null) continue;
    const old = cur[c - 1];
    const same = k === 'date' ? whDay_(old, tz) === whDay_(vals[k], tz)
      : k === 'qty' ? Number(old) === Number(vals[k])
      : String(old === null || old === undefined ? '' : old).trim() === String(vals[k]).trim();
    if (same) continue;
    if (isF(c) && !(force && (k === 'code' || k === 'party'))) { locked.push(WH_FIELD_AR[k] || k); continue; }
    plan.push({c: c, v: vals[k], f: isF(c)}); snap.push({c: c, v: old});
  }
  if (locked.length) throw new Error('الخانات دي في ' + L.tab + ' معمولة بمعادلة بتربطها برقم الأوردر (' + locked.join(' و ') + ')، فمش بتتعدّل من هنا. عدّل رقم الأوردر، أو اكتب في الشيت.');
  const back = () => { snap.forEach(p => L.s.getRange(row, p.c).setValue(p.v)); SpreadsheetApp.flush(); };
  if (!plan.length) return {ok: 1, row: row, tab: L.tab, changed: [], overwritten: []};
  plan.forEach(p => L.s.getRange(row, p.c).setValue(p.v));
  SpreadsheetApp.flush();
  const now = L.s.getRange(row, 1, 1, L.maxCol).getValues()[0];
  if (!String(now[L.cols.code - 1] === null || now[L.cols.code - 1] === undefined ? '' : now[L.cols.code - 1]).trim()) {
    back(); throw new Error('الكود مش اتسجل: خانة كود الصنف في ' + L.tab + ' بتتملى من رقم الأوردر. راجع رقم الأوردر.');
  }
  const logged = editLog_(me, L.tab, row, String(now[L.cols.permit - 1] === null || now[L.cols.permit - 1] === undefined ? '' : now[L.cols.permit - 1]).trim(),
    on, String(now[L.cols.code - 1] || '').trim(), L, plan, snap, tz);
  stockCacheClear_();
  log_(me.username, 'wh_edit_' + type, {row: row, code: code, qty: qty, on: on === null ? '' : on, customer: party});
  return {ok: 1, row: row, tab: L.tab, changed: plan.map(p => p.c), overwritten: plan.filter(p => p.f).map(p => whCol_(p.c) + row), logged: logged};
}

// ---------- an order's lines, with what was already issued against it ----------
function orderLines_(b) {
  const on = whNum_(b.on);
  if (!on || !(on > 0)) throw new Error('رقم الأوردر مش صح');
  const L = layout_(), c = L.c, n = L.s.getLastRow() - L.h;
  const out = {on: on, customer: '', lines: []};
  if (n < 1) return out;
  const v = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
  for (let i = 0; i < n; i++) {
    const r = v[i];
    if (Number(r[c.on - 1]) !== on || blank_(r[c.code - 1])) continue;
    out.customer = String(r[c.cust - 1] === null || r[c.cust - 1] === undefined ? '' : r[c.cust - 1]).trim();
    out.lines.push({code: String(r[c.code - 1]).trim(), desc: String(r[c.item - 1] === null || r[c.item - 1] === undefined ? '' : r[c.item - 1]).trim(),
      qty: Number(r[c.qty - 1]) || 0, issued: 0, remaining: Number(r[c.qty - 1]) || 0});
  }
  if (!out.lines.length) throw new Error('مفيش أوردر بالرقم ده');
  const ss = whBook_(), I = whLayout_(ss, 'issue'), last = whLastDataRow_(I), by = {};
  if (last > I.h) {
    const g = I.s.getRange(I.h + 1, 1, last - I.h, I.maxCol).getValues();
    g.forEach(r => {
      const gv = k => I.cols[k] ? r[I.cols[k] - 1] : '';
      if (Number(gv('on')) !== on) return;
      const code = String(gv('code') === null || gv('code') === undefined ? '' : gv('code')).trim().toUpperCase();
      if (code) by[code] = (by[code] || 0) + (Number(gv('qty')) || 0);
    });
  }
  out.lines.forEach(l => {
    l.issued = by[l.code.toUpperCase()] || 0;
    l.remaining = Math.round((l.qty - l.issued) * 100) / 100;
  });
  return out;
}

// ---------- order lookup from the sheet: only used when the device has no cached copy ----------
function orderFind_(b, me) {
  const q = String(b && b.q || '').trim();
  if (!q) throw new Error('اكتب رقم الأوردر أو العميل أو الكود');
  const money = me.access !== 'store';
  const L = layout_(), c = L.c, tz = SS.getSpreadsheetTimeZone();
  const up = q.toUpperCase(), isNum = /^\d+$/.test(q);
  // what was already صرف, per order line
  const issued = {};
  try {
    const I = whLayout_(whBook_(), 'issue'), lastI = whLastDataRow_(I);
    if (lastI > I.h) {
      const g = I.s.getRange(I.h + 1, 1, lastI - I.h, I.maxCol).getValues();
      for (let i = 0; i < g.length; i++) {
        const r = g[i], gv = k => I.cols[k] ? r[I.cols[k] - 1] : '';
        const on = String(whNum_(gv('on')) || '').trim(); if (!on) continue;
        const code = String(gv('code') === null || gv('code') === undefined ? '' : gv('code')).trim().toUpperCase();
        if (code) issued[on + '|' + code] = (issued[on + '|' + code] || 0) + (Number(gv('qty')) || 0);
      }
    }
  } catch (e) { Logger.log('orderFind: no issue tab: ' + e.message); }
  const hits = [];
  let end = L.s.getLastRow(), blocks = 0;
  while (end > L.h && hits.length < 60 && blocks < 25) {
    const start = Math.max(L.h + 1, end - 399);
    const v = L.s.getRange(start, 1, end - start + 1, L.maxCol).getValues();
    for (let i = v.length - 1; i >= 0 && hits.length < 60; i--) {
      const r = v[i];
      if (blank_(r[c.code - 1])) continue;
      const on = String(whNum_(r[c.on - 1]) || '');
      const cust = String(r[c.cust - 1] === null || r[c.cust - 1] === undefined ? '' : r[c.cust - 1]);
      const code = String(r[c.code - 1]).trim();
      const desc = String(r[c.item - 1] === null || r[c.item - 1] === undefined ? '' : r[c.item - 1]);
      const ok = isNum ? on === q : (on + ' ' + cust + ' ' + code + ' ' + desc).toUpperCase().indexOf(up) >= 0;
      if (!ok) continue;
      const d = r[c.date - 1], qty = (function(v){const n=Number(String(v===null||v===undefined?'':v).replace(/[,\s]/g,''));return isFinite(n)?n:0})(r[c.qty - 1]);
      hits.push({on: on, date: d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || ''),
        customer: cust, sales: String(r[c.sales - 1] === null || r[c.sales - 1] === undefined ? '' : r[c.sales - 1]),
        code: code, desc: desc, qty: qty, price: money ? (blank_(c.price ? r[c.price - 1] : '') ? null : (function(v){const n=Number(String(v===null||v===undefined?'':v).replace(/[,\s]/g,''));return isFinite(n)?n:0})(r[c.price - 1])) : null,
        issued: issued[on + '|' + code.toUpperCase()] || 0,
        remaining: Math.round((qty - (issued[on + '|' + code.toUpperCase()] || 0)) * 100) / 100});
    }
    end = start - 1; blocks++;
  }
  const map = {}, groups = [];
  hits.forEach(h => {
    const k = h.on;
    if (!map[k]) { map[k] = {on: h.on, date: h.date, customer: h.customer, sales: h.sales, lines: []}; groups.push(map[k]); }
    const ln = {code: h.code, desc: h.desc, qty: h.qty, issued: h.issued, remaining: h.remaining};
    if (money) ln.price = h.price;          // المخازن: السعر مش خارج من السيرفر أصلاً
    map[k].lines.push(ln);
  });
  return {money: money, groups: groups, scanned: blocks * 400};
}

// ---------- customer statement (كشف حساب عميل) ----------
// بنود البيع والتحصيلات من Data Analysis 2026، ورصيد أول المدة من Customer Balances 2026
const SALES_ID = '1vrEwoA3gG4iwCfdH45_KuBOPV_4P5YZRDG4Z7Y4CKKU';
const SALES_TAB = 'مبيعات';
const CUST_BAL_ID = '10lrGRQyopgRK76DHmpq48r7Y1s6bnjcf4rJrWu-CS04';
const CUST_BAL_TAB = 'ارصده عملاء';
const VAT_RATE = 0.13;
function csNorm_(v) {
  // اسم العميل هو المفتاح: تطبيع المسافات والهمزات والتاء المربوطة والتشكيل والتطويل
  return String(v === null || v === undefined ? '' : v)
    .replace(/[\u064B-\u0652\u0640]/g, '')
    .replace(/[\u0623\u0625\u0622\u0671]/g, '\u0627')
    .replace(/\u0649/g, '\u064A')
    .replace(/\u0629/g, '\u0647')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}
// بعض خلايا الشيت فيها HTML ملزوق (زي <span dir="ltr">) — بنشيل الوسوم قبل أي استخدام أو طباعة
function csClean_(v) {
  let t = String(v === null || v === undefined ? '' : v).replace(/<[^>]*>/g, ' ');
  t = t.replace(/&nbsp;/gi, ' ').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&amp;/gi, '&');
  return t.replace(/\s+/g, ' ').trim();
}
function csNum_(v) { if (typeof v === 'number') return isFinite(v) ? v : 0; const s = String(v === null || v === undefined ? '' : v).replace(/[,\s]/g, ''); const n = Number(s); return isFinite(n) ? n : 0; }
function csRound_(n) { return Math.round((Number(n) || 0) * 100) / 100; }
// رصيد أول المدة لكل عميل من تاب "ارصده عملاء". العمود بيتحدد من عنوانه (balCols_) لأنه اتحرك من R لـ B.
// الخانة الفاضية أو النص = مش مسجل، مش صفر.
function custOpenings_() {
  const out = {ok: false, error: '', map: {}};
  let cache = null; try { cache = CacheService.getScriptCache(); } catch (e) {}
  if (cache) { try { const hit = cache.get('cs_open_v3'); if (hit) return JSON.parse(hit); } catch (e) {} }
  try {
    const s = SpreadsheetApp.openById(CUST_BAL_ID).getSheetByName(CUST_BAL_TAB);
    if (!s) throw new Error('تاب ' + CUST_BAL_TAB + ' مش موجود في شيت أرصدة العملاء');
    const cols = balCols_(s), last = s.getLastRow();
    if (last >= 3) {
      const v = s.getRange(3, 1, last - 2, 16).getValues();     // A..P، والعنوان هو اللي بيحدد العمود
      for (let i = 0; i < v.length; i++) {
        const r = v[i], name = String(r[cols.name] === null || r[cols.name] === undefined ? '' : r[cols.name]).trim();
        if (!name) continue;
        const k = csNorm_(name), op = r[cols.opening];
        const rec = {name: name, code: String(r[cols.code] === null || r[cols.code] === undefined ? '' : r[cols.code]).trim(),
          opening: (typeof op === 'number' && isFinite(op)) ? op : null,
          debt: (typeof r[cols.debt] === 'number') ? r[cols.debt] : null};
        const prev = out.map[k];
        if (!prev || (prev.opening === null && rec.opening !== null)) out.map[k] = rec;
      }
    }
    out.ok = true;
    if (cache) { try { const str = JSON.stringify(out); if (str.length < 90000) cache.put('cs_open_v3', str, 1800); } catch (e) {} }
  } catch (e) { out.error = e.message || 'مش قادر أقرا شيت أرصدة العملاء'; }
  return out;
}
function csCustomerList_() {
  let cache = null; try { cache = CacheService.getScriptCache(); } catch (e) {}
  if (cache) { try { const hit = cache.get('cs_names_v3'); if (hit) return JSON.parse(hit); } catch (e) {} }
  const open = custOpenings_(), set = {};
  for (const k in open.map) set[k] = open.map[k].name;
  try {                                        // أسماء العملاء اللي في مبيعات كمان، مش بس اللي في الأرصدة
    const s = SpreadsheetApp.openById(SALES_ID).getSheetByName(SALES_TAB);
    const last = s.getLastRow();
    if (last >= 4) {
      const v = s.getRange(4, 7, last - 3, 1).getValues();
      for (let i = 0; i < v.length; i++) {
        const n = String(v[i][0] === null || v[i][0] === undefined ? '' : v[i][0]).replace(/\s+/g, ' ').trim();
        if (n && !set[csNorm_(n)]) set[csNorm_(n)] = n;
      }
    }
  } catch (e) {}
  const names = Object.keys(set).map(k => set[k]).sort((a, b) => a.localeCompare(b, 'ar'));
  const res = {ok: open.ok ? 1 : 0, error: open.error, names: names};
  if (cache) { try { const str = JSON.stringify(res); if (str.length < 90000) cache.put('cs_names_v3', str, 1800); } catch (e) {} }
  return res;
}
function custStatement_(b, me) {
  salesNeed_(me);                                   // المخازن ميشوفهوش
  const who = String(b.customer || '').trim();
  if (!who) throw new Error('اختار العميل الأول');
  const fromD = String(b.from || '').trim(), toD = String(b.to || '').trim(), force = !!(b && b.force === true);
  let cache = null; try { cache = CacheService.getScriptCache(); } catch (e) {}
  const ck = 'cs4_' + csNorm_(who) + '_' + fromD + '_' + toD;   // v3: الكشف فيه القيم قبل التقريب (grossRaw/amountRaw)
  if (cache && !force) { try { const hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) {} }
  const ss = SpreadsheetApp.openById(SALES_ID), s = ss.getSheetByName(SALES_TAB);
  if (!s) throw new Error('تاب ' + SALES_TAB + ' مش موجود في Data Analysis 2026');
  const tz = ss.getSpreadsheetTimeZone(), last = s.getLastRow(), key = csNorm_(who);
  const sales = [], colls = [];
  let totSales = 0, totVat = 0, totColl = 0;                 // حركة الفترة المطلوبة
  let allSales = 0, allColl = 0;                             // حركة السنة كلها: للمقارنة مع مديونية الشيت
  if (last >= 4) {
    const v = s.getRange(4, 1, last - 3, 19).getValues();     // A..S
    for (let i = 0; i < v.length; i++) {
      const r = v[i];
      if (csNorm_(r[6]) !== key) continue;
      const day = whDay_(r[1], tz);
      const inRange = (!fromD || day >= fromD) && (!toD || day <= toD);
      const code = csClean_(r[4]);
      const coll = csNum_(r[12]);
      const qty = csNum_(r[8]), price = csNum_(r[9]);
      const rawVal = (typeof r[10] === 'number') ? r[10] : 0;
      // سطر حركة = فيه كمية أو سعر أو قيمة، بكود أو من غير كود (نقل، مرتجعات، أصناف من غير كود)
      const hasLine = (qty !== 0 || price !== 0 || rawVal !== 0);
      if (coll) {                                           // دفعة: عميل + مبلغ في خانة التحصيلات
        allColl += coll;
        if (inRange) {
          colls.push({date: day, permit: csClean_(r[2]), amount: csRound_(coll), amountRaw: coll, note: csClean_(r[5])});
          totColl += coll;
        }
      }
      if (!hasLine) continue;                               // سطر مفيهوش لا كمية ولا سعر ولا قيمة = مش حركة
      const value = (typeof r[10] === 'number') ? r[10] : qty * price;     // القيمة قبل الضريبة
      // عمود R في الشيت = القيمة بالضريبة لما علامة ض، وعمود S نفس القيمة مش الضريبة لوحدها
      const gross = (typeof r[17] === 'number') ? r[17] : (r[7] === true ? value * (1 + VAT_RATE) : value);
      const vat = gross - value;
      allSales += gross;
      if (!inRange) continue;
      sales.push({date: day, permit: csClean_(r[2]), on: r[3], code: code,
        desc: csClean_(r[5]),
        qty: qty, price: price, value: csRound_(value), vat: csRound_(vat), gross: csRound_(gross), grossRaw: gross,
        due: whDay_(r[13], tz)});
      totSales += gross; totVat += vat;
    }
  }
  sales.sort((a, b) => String(a.date).localeCompare(String(b.date)) || String(a.permit).localeCompare(String(b.permit)));
  colls.sort((a, b) => String(a.date).localeCompare(String(b.date)) || String(a.permit).localeCompare(String(b.permit)));
  const open = custOpenings_(), rec = open.map[key] || null;
  const opening = rec ? rec.opening : null;
  // حماية: رصيد أول المدة لازم يطابق (مديونية الشيت − حركة السنة). الفرق الكبير معناه إن العمود R في الشيت
  // مش جانب الاسم الصح (الخلايا IMPORTRANGE مربوطة بعميل واحد ومش بتتحرك مع ترتيب الصفوف) → مانعرضش رقم غلط.
  const sheetDebt = (rec && typeof rec.debt === 'number' && isFinite(rec.debt)) ? rec.debt : null;
  let openingOk = null;                                      // null = مش قادر أتحقق
  if (opening !== null && sheetDebt !== null) openingOk = Math.abs((opening + allSales - allColl) - sheetDebt) <= 1;
  // أعمار الديون: اللي على العميل (الافتتاحي + المبيعات) مدين، والتحصيلات والمرتجعات دائن،
  // والدائن بيتخصم من أقدم البنود الأول (FIFO). مجموع الخانات لازم يساوي الباقي بالظبط.
  const today = whDay_(new Date(), tz);
  const useOpening = opening !== null && openingOk !== false;
  const debits = [], credits = [];
  if (useOpening && Math.abs(opening) > 0.004) (opening > 0 ? debits : credits).push({due: fromD || '', left: Math.abs(opening)});
  sales.forEach(x => { if (x.gross > 0) debits.push({due: x.due || x.date, left: x.gross}); else if (x.gross < 0) credits.push({due: x.due || x.date, left: -x.gross}); });
  let credit = totColl;
  credits.forEach(c => { credit += c.left; });
  debits.sort((a, b) => String(a.due || '').localeCompare(String(b.due || '')));
  for (const d of debits) { if (credit <= 0) break; const take = Math.min(credit, d.left); d.left -= take; credit -= take; }
  const ag = {current: 0, d30: 0, d60: 0, d90: 0, noDue: 0};
  debits.forEach(u => {
    if (u.left <= 0.005) return;
    if (!u.due) { ag.noDue += u.left; return; }
    const days = Math.round((Date.parse(today) - Date.parse(u.due)) / 86400000);
    if (!isFinite(days) || days <= 0) ag.current += u.left;
    else if (days <= 30) ag.d30 += u.left;
    else if (days <= 60) ag.d60 += u.left;
    else ag.d90 += u.left;
  });
  for (const k in ag) ag[k] = csRound_(ag[k]);
  const agTarget = useOpening ? csRound_(opening + totSales - totColl) : csRound_(totSales - totColl);
  // تقريب الخانات ممكن يفرق قرشين عن الباقي — بنظبط أكبر خانة بالفرق عشان المجموع يساوي الباقي بالظبط
  let agSum = 0; for (const k in ag) agSum += ag[k];
  const fix = csRound_(agTarget - agSum);
  if (Math.abs(fix) >= 0.005 && Math.abs(fix) <= 1) {
    const kk = ['d90', 'd60', 'd30', 'current', 'noDue'].find(k => Math.abs(ag[k]) > 0.005);
    if (kk) ag[kk] = csRound_(ag[kk] + fix);
  }
  agSum = 0; for (const k in ag) agSum += ag[k];
  ag.sum = agSum;                                   // مجموع الخانات
  ag.residue = csRound_(agTarget - agSum);          // الفرق عن الباقي (لازم يكون صفر)
  ag.unapplied = csRound_(Math.max(0, credit));     // رصيد دائن زيادة (العميل ليه فلوس)
  const res = {ok: 1, customer: who, matched: rec ? rec.name : '', code: rec ? rec.code : '',
    opening: opening === null ? null : csRound_(opening), openingKnown: opening !== null,
    openingOk: openingOk, sheetDebt: sheetDebt,
    openingError: open.ok ? '' : open.error, period: {from: fromD, to: toD},
    sales: sales, collections: colls,
    totals: {sales: csRound_(totSales - totVat), vat: csRound_(totVat), gross: csRound_(totSales),
      collections: csRound_(totColl),
      remaining: (opening === null || openingOk === false) ? null : csRound_(opening + totSales - totColl),
      remainingNoOpening: csRound_(totSales - totColl)},
    aging: ag, count: sales.length};
  if (cache) { try { const str = JSON.stringify(res); if (str.length < 90000) cache.put(ck, str, 600); } catch (e) {} }
  return res;
}

// ---------- stock balances + item card (read only) ----------
const STOCK_TAB = 'الرصيد';
const WH_WRITE = ['issue', 'receipt', 'ret'];
const STOCK_HEADS = {code: ['الكود'], desc: ['اسم الصنف'], opening: ['رصيد اول المدة'], in: ['الوارد'],
  sret: ['ارتجائع المبيعات'], pret: ['ارتجائع المشتريات'], out: ['المنصرف'], bal: ['الرصيد']};
function whNeedStock_(me) { if (!(me.access === 'admin' || me.access === 'store' || me.access === 'sales')) throw new Error('الشاشة دي للمبيعات والأدمن بس'); }
function whNeedAdmin_(me) { if (me.role !== 'admin') throw new Error('admin only'); }
// the balance tab: one row per item, every cell a formula - read only, never written
function stockLayout_(ss) {
  const s = whTab_(ss, STOCK_TAB), last = s.getLastRow();
  if (last < 2) return null;
  const probe = s.getRange(1, 1, Math.min(4, last), Math.max(1, s.getLastColumn())).getValues();
  for (let h = 0; h < probe.length; h++) {
    const names = probe[h].map(whNorm_), cols = {};
    for (const k in STOCK_HEADS) for (let i = 0; i < STOCK_HEADS[k].length && !cols[k]; i++) {
      const j = names.indexOf(whNorm_(STOCK_HEADS[k][i])); if (j >= 0) cols[k] = j + 1;
    }
    if (cols.code && cols.bal) return {s: s, h: h + 1, cols: cols, maxCol: Math.max(1, s.getLastColumn())};
  }
  throw new Error('صف العناوين مش موجود في تاب الرصيد');
}
// row number -> code, from the codes tab (the balance tab pulls column A from it with IMPORTRANGE)
function stockCodesByRow_() {
  const s = whTab_(whBook_(), STORE_CODES_TAB), last = s.getLastRow(), out = {};
  if (last < 1) return out;
  s.getRange(1, 1, last, 1).getValues().forEach((r, i) => {
    const c = String(r[0] === null || r[0] === undefined ? '' : r[0]).trim();
    if (c) out[i + 1] = c;
  });
  return out;
}
// ---------- one compact index so the device can answer order lookups without a round trip ----------
function ordersIndex_(b, me) {
  const L = layout_(), c = L.c, tz = SS.getSpreadsheetTimeZone();
  const limit = Math.min(Math.max(Number(b && b.limit) || 400, 50), 800);
  const money = me.access !== 'store';
  const key = 'ord_idx_v2_' + (money ? 'm' : 's') + '_' + limit;
  try { const hit = CacheService.getScriptCache().get(key); if (hit) return JSON.parse(hit); } catch (e) {}
  // what was already صرف against each order line: O.N + code -> qty
  const issued = {};
  try {
    const I = whLayout_(whBook_(), 'issue'), lastI = whLastDataRow_(I);
    if (lastI > I.h) {
      const g = I.s.getRange(I.h + 1, 1, lastI - I.h, I.maxCol).getValues();
      for (let i = 0; i < g.length; i++) {
        const r = g[i], gv = k => I.cols[k] ? r[I.cols[k] - 1] : '';
        const on = String(whNum_(gv('on')) || '').trim(); if (!on) continue;
        const code = String(gv('code') === null || gv('code') === undefined ? '' : gv('code')).trim().toUpperCase();
        if (!code) continue;
        const k2 = on + '|' + code;
        issued[k2] = (issued[k2] || 0) + (Number(gv('qty')) || 0);
      }
    }
  } catch (e) { Logger.log('ordersIndex: no issue tab: ' + e.message); }
  const by = {};
  try { values_('App_Log').forEach(r => { if (r[2] === 'order_added' && r[3] !== '') by[String(r[3])] = r[1]; }); } catch (e) {}
  // the last `limit` order lines, read from the bottom up in blocks
  const numv = v => { const n = Number(String(v === null || v === undefined ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; };
  const rows = [];
  let end = L.s.getLastRow(), blocks = 0;
  while (end > L.h && rows.length < limit && blocks < 12) {
    const start = Math.max(L.h + 1, end - 249);
    const v = L.s.getRange(start, 1, end - start + 1, L.maxCol).getValues();
    for (let i = v.length - 1; i >= 0 && rows.length < limit; i--) {
      const r = v[i];
      if (blank_(r[c.code - 1])) continue;
      const on = r[c.on - 1], q = numv(r[c.qty - 1]);
      const praw = c.price ? r[c.price - 1] : '', p = blank_(praw) ? null : numv(praw);
      const code = String(r[c.code - 1]).trim();
      const d = r[c.date - 1];
      rows.push([on, d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || ''),
        String(r[c.cust - 1] === null || r[c.cust - 1] === undefined ? '' : r[c.cust - 1]),
        String(r[c.sales - 1] === null || r[c.sales - 1] === undefined ? '' : r[c.sales - 1]),
        code, String(r[c.item - 1] === null || r[c.item - 1] === undefined ? '' : r[c.item - 1]), q,
        money ? p : null, r[c.cash - 1] === true ? 1 : 0,
        issued[String(whNum_(on)) + '|' + code.toUpperCase()] || 0,
        by[String(on)] || '']);
    }
    end = start - 1; blocks++;
  }
  rows.reverse();
  const res = {t: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'), money: money, rows: rows, more: end > L.h};
  try { const str = JSON.stringify(res); if (str.length < 95000) CacheService.getScriptCache().put(key, str, 300); } catch (e) {}
  return res;
}

// ---------- the item list: codes tab + movement totals (the balance tab only when it reads) ----------
function stockNum_(x) {
  if (typeof x === 'number') return isFinite(x) ? x : 0;
  const s = String(x === null || x === undefined ? '' : x).replace(/[,\s]/g, '');
  const n = Number(s); return isFinite(n) ? n : 0;
}
function stockTxt_(x) { return String(x === null || x === undefined ? '' : x).trim(); }
// الاكواد: one row per item - code, desc, opening. Same row order the balance tab pulls with IMPORTRANGE.
function stockCodesTab_(ss) {
  const s = whTab_(ss, STORE_CODES_TAB), last = s.getLastRow(), out = {s: s, h: 1, byRow: {}, byCode: {}, rows: 0};
  if (last < 1) return out;
  const probe = s.getRange(1, 1, Math.min(6, last), 3).getValues();
  for (let i = 0; i < probe.length; i++) {
    const a = whNorm_(probe[i][0]);
    if (a === whNorm_('كود') || a === whNorm_('الكود') || a.indexOf('كود') === 0) { out.h = i + 1; break; }
  }
  const n = last - out.h;
  if (n < 1) return out;
  const v = s.getRange(out.h + 1, 1, n, 3).getValues();
  v.forEach((r, i) => {
    const code = stockTxt_(r[0]); if (!code) return;
    const k = code.toUpperCase(), rowNo = out.h + 1 + i;
    out.byRow[rowNo] = k;
    if (!out.byCode[k]) out.byCode[k] = {code: code, desc: stockTxt_(r[1]), opening: stockNum_(r[2]), row: rowNo};
  });
  out.rows = n;
  return out;
}
// every movement tab, summed per item code - matched by code, never by row order
function stockMoves_(ss) {
  const agg = {};
  [['issue', 'out'], ['receipt', 'in'], ['ret', 'sret'], ['pret', 'pret']].forEach(pair => {
    const L = whLayout_(ss, pair[0]), slot = pair[1], last = whLastDataRow_(L);
    if (last <= L.h) return;
    const n = last - L.h, g = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
    for (let i = 0; i < n; i++) {
      const r = g[i], gv = k => L.cols[k] ? r[L.cols[k] - 1] : '';
      const c = stockTxt_(gv('code')).toUpperCase();
      if (!c) continue;
      const a = agg[c] || (agg[c] = {in: 0, out: 0, sret: 0, pret: 0, n: 0});
      a[slot] += stockNum_(gv('qty')); a.n++;
    }
  });
  return agg;
}
// the balance tab row by row - trusted only when it actually hands back descriptions
function stockSheet_(ss) {
  let L = null; try { L = stockLayout_(ss); } catch (e) { L = null; }   // the tab can be missing: the movement tabs still answer
  const out = {L: L, alive: false, byRow: {}, byCode: {}, rows: 0};
  if (!L) return out;
  const n = L.s.getLastRow() - L.h;
  if (n < 1) return out;
  let width = 1; for (const k in L.cols) if (L.cols[k] > width) width = L.cols[k];
  const v = L.s.getRange(L.h + 1, 1, n, width).getValues();
  let alive = 0;
  v.forEach((r, i) => {
    const d = stockTxt_(L.cols.desc ? r[L.cols.desc - 1] : '');
    if (d) alive++;
    const row = {code: stockTxt_(r[L.cols.code - 1]), desc: d,
      opening: stockNum_(L.cols.opening ? r[L.cols.opening - 1] : 0), in: stockNum_(L.cols.in ? r[L.cols.in - 1] : 0),
      sret: stockNum_(L.cols.sret ? r[L.cols.sret - 1] : 0), pret: stockNum_(L.cols.pret ? r[L.cols.pret - 1] : 0),
      out: stockNum_(L.cols.out ? r[L.cols.out - 1] : 0), bal: stockNum_(r[L.cols.bal - 1])};
    out.byRow[L.h + 1 + i] = row;
    const k = row.code.toUpperCase();
    if (k && !out.byCode[k]) out.byCode[k] = row;   // matched by code, never by row order
  });
  out.rows = n;
  out.alive = alive >= Math.max(3, Math.min(20, Math.floor(n / 10)));
  return out;
}
function stockMap_() {
  const ss = whBook_(), C = stockCodesTab_(ss), S = stockSheet_(ss), map = {};
  // الحركات بتتقرا من تابات الحركة نفسها (خلايا محلية) مش من أعمدة الاستيراد اللي جوه الرصيد
  let mv = {}, movesOk = true, movesErr = '';
  try { mv = stockMoves_(ss); } catch (e) { mv = {}; movesOk = false; movesErr = (e && e.message) ? e.message : String(e); }
  const add = (k, it) => {
    const sh = (S.alive && S.byCode[k] && S.byCode[k].desc) ? S.byCode[k] : null;
    const a = mv[k] || {in: 0, out: 0, sret: 0, pret: 0, n: 0};
    const opening = sh ? sh.opening : it.opening;
    const x = {code: it.code, desc: it.desc || (sh ? sh.desc : ''), opening: opening,
      in: sh ? sh.in : a.in, sret: sh ? sh.sret : a.sret, pret: sh ? sh.pret : a.pret, out: sh ? sh.out : a.out};
    x.balance = sh ? sh.bal : Math.round((opening + x.in + x.sret - x.pret - x.out) * 100) / 100;
    x.mv = !!(a.n);
    map[k] = x;
  };
  for (const k in C.byCode) add(k, C.byCode[k]);
  for (const k in mv) if (!map[k]) add(k, {code: k, desc: '', opening: 0, row: 0});
  const codes = Object.keys(C.byCode).length;
  return {L: S.L, map: map, rows: C.rows, src: S.alive ? 'sheet' : 'moves', codes: codes, movesOk: movesOk, movesErr: movesErr};
}
const STOCK_CACHE_SEC = 1800;   // 30 minutes; cleared the moment a movement is written or edited, and the تحديث button forces a recount
const stockFpKey_ = () => 'st3_fp_' + whCtxKey_();
// the answer is kept in slices: one cache value is capped at ~100KB, and "كل الأصناف" is bigger than that
function stockChunkKeys_(prefix, n) { const k = []; for (let i = 1; i <= n; i++) k.push(prefix + '_' + i); return k; }
function stockCachePut_(cache, prefix, str) {
  const size = 90000, n = Math.max(1, Math.ceil(str.length / size)), o = {};
  for (let i = 0; i < n; i++) o[prefix + '_' + (i + 1)] = str.slice(i * size, (i + 1) * size);
  o[prefix + '_n'] = String(n);
  cache.putAll(o, STOCK_CACHE_SEC);
}
function stockCacheGet_(cache, prefix) {
  const n = Number(cache.get(prefix + '_n') || 0); if (!n) return null;
  const keys = stockChunkKeys_(prefix, n), all = cache.getAll(keys); let s = '';
  for (let i = 0; i < keys.length; i++) { const p = all[keys[i]]; if (p === undefined || p === null) return null; s += p; }
  return s;
}
function stockCacheClear_() {
  try {
    const c = CacheService.getScriptCache(), del = [];
    ['main', 'branch'].forEach(br => ['products', 'materials'].forEach(st => {
      del.push('st3_fp_' + br + '_' + st);
      ['st3_moved', 'st3_all', 'st3_lean', 'st3_lean_all'].forEach(p => {
        const prefix = 'st3_' + br + '_' + st + '_' + p;
        const n = Number(c.get(prefix + '_n') || 0) || 0;
        if (n) del.push.apply(del, stockChunkKeys_(prefix, n));
        del.push(prefix + '_n');
      });
    }));
    for (let i = 0; i < del.length; i += 100) c.removeAll(del.slice(i, i + 100));
  } catch (e) {}
}
// cheap fingerprint: the last row of every tab the balances are built from. One cell-free call per tab.
function stockFp_(ss) {
  const tabs = [WH_TYPES.issue.tab, WH_TYPES.receipt.tab, WH_TYPES.ret.tab, WH_TYPES.pret.tab, STORE_CODES_TAB, STOCK_TAB], out = [];
  tabs.forEach(t => { let n = -1; try { n = whTab_(ss, t).getLastRow(); } catch (e) { n = -2; } out.push(n); });
  return out.join(',');
}
function stockMoved_(x) { return !!(x.mv || x.opening || x.in || x.out || x.sret || x.pret || x.balance); }
function stockBalances_(b) {
  const all = !!(b && b.all === true), force = !!(b && b.force === true), lean = !!(b && b.lean === true);
  const prefix = 'st3_' + whCtxKey_() + '_' + (lean ? (all ? 'st3_lean_all' : 'st3_lean') : (all ? 'st3_all' : 'st3_moved'));
  let cache = null; try { cache = CacheService.getScriptCache(); } catch (e) {}
  const ss = whBook_(), fp = stockFp_(ss);
  if (cache && !force) {                       // نفس الشيت بالظبط: مفيش أي قراءة غير آخر صف لكل تاب
    try {
      if (cache.get(stockFpKey_()) === fp) {
        const s = stockCacheGet_(cache, prefix);
        if (s) { const o = JSON.parse(s); if (!o.meta || !o.meta.degraded) { o.meta.cached = true; return o; } }
      }
    } catch (e) {}
  }
  const r = stockMap_();
  const m = r.map, items = [];
  if (!r.L && !(r.rows > 0)) throw new Error('شيت المخازن مش مظبوط: مفيش تاب الرصيد ولا تاب أكواد');
  let total = 0, movedCount = 0;
  for (const k in m) { total++; const mv = stockMoved_(m[k]); if (mv) movedCount++; if (all || mv) items.push(m[k]); }
  items.sort((a, b) => a.code.localeCompare(b.code));
  // rows are sent as arrays (code, desc, opening, in, sret, pret, out, balance) - a third of the bytes of named fields
  // lean: the count screen shows code, name and balance only - the movement columns are dropped on the wire
  // الجارد: منرسمش لو المصدر نفسه مش مقروء. المصدر بقى تاب الأكواد + تابات الحركة (خلايا محلية)،
  // مش أعمدة IMPORTRANGE جوه تاب الرصيد. لو تاب الرصيد مقروء بناخد أرقامه زي ما هي، ولو مش مقروء
  // بنحسب نفس الحساب اللي الشيت بيعمله: أول المدة من الأكواد + الوارد + مرتجع المبيعات - مرتجع المشتريات - المنصرف
  const degraded = !(r.codes > 0 && r.movesOk);
  const res = {rows: items.map(x => lean ? [x.code, x.desc, x.balance] : [x.code, x.desc, x.opening, x.in, x.sret, x.pret, x.out, x.balance]),
    meta: {tab: r.L ? r.L.s.getName() : STORE_CODES_TAB, header_row: r.L ? r.L.h : 0, rows: r.rows || 0, total: total, moved: movedCount, src: r.src || '', codes: r.codes || 0, moves_ok: !!r.movesOk, cached: false, degraded: degraded}};
  if (!degraded) { try { if (cache) { stockCachePut_(cache, prefix, JSON.stringify(res)); cache.put(stockFpKey_(), fp, STOCK_CACHE_SEC); } } catch (e) {} }
  return res;
}
// every movement of one item, oldest first, with the balance after each movement
// the item's row from the cached balances when the sheet hasn't moved, so opening a card doesn't recount everything
function stockRowCached_(code) {
  try {
    const c = CacheService.getScriptCache();
    if (c.get(stockFpKey_()) === stockFp_(whBook_())) {
      const s = stockCacheGet_(c, 'st3_' + whCtxKey_() + '_st3_all');
      if (s) {
        const o = JSON.parse(s), r = (o.rows || []).find(x => String(x[0]).toUpperCase() === code);
        if (r) return {code: r[0], desc: r[1], opening: r[2], in: r[3], sret: r[4], pret: r[5], out: r[6], balance: r[7]};
      }
    }
  } catch (e) {}
  return stockMap_().map[code] || null;
}
function stockCard_(b) {
  const code = whText_(b.code, 60).toUpperCase();
  if (!code) throw new Error('اكتب كود الصنف');
  const ss = whBook_(), tz = ss.getSpreadsheetTimeZone();
  const bal = stockRowCached_(code);
  const moves = [];
  [['issue', 'صرف', -1], ['receipt', 'إضافة', 1], ['ret', 'مرتجع مبيعات', 1], ['pret', 'مرتجع مشتريات', -1]].forEach(pair => {
    const type = pair[0], label = pair[1], sign = pair[2];
    const L = whLayout_(ss, type), last = whLastDataRow_(L);
    if (last <= L.h) return;
    const n = last - L.h, grid = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
    for (let i = 0; i < n; i++) {
      const r = grid[i], g = k => L.cols[k] ? r[L.cols[k] - 1] : '';
      const c = String(g('code') === null || g('code') === undefined ? '' : g('code')).trim().toUpperCase();
      if (c !== code) continue;
      const q = Number(g('qty')) || 0;
      moves.push({type: type, label: label, sign: sign, date: whDay_(g('date'), tz), permit: g('permit'),
        party: g('party'), qty: q, on: g('on'), row: L.h + 1 + i});
    }
  });
  moves.sort((a, b) => String(a.date).localeCompare(String(b.date)) || a.row - b.row);
  let run = bal ? bal.opening : 0;
  moves.forEach(m => { run += m.sign * m.qty; m.balance = Math.round(run * 100) / 100; });
  return {code: code, desc: bal ? bal.desc : '', opening: bal ? bal.opening : 0,
    sheet_balance: bal ? bal.balance : null, running_end: Math.round(run * 100) / 100,
    in: bal ? bal.in : 0, out: bal ? bal.out : 0, movements: moves};
}

// ---------- stock count (جرد): admin only, saved in the orders workbook ----------
const COUNTS_TAB = 'App_Counts';
const COUNT_HEADS = ['session', 'date', 'user', 'code', 'desc', 'book', 'actual', 'diff', 'branch', 'store'];
function countsTab_() {
  let s = SS.getSheetByName(COUNTS_TAB);
  if (!s) s = SS.insertSheet(COUNTS_TAB);
  if (s.getLastRow() === 0) s.getRange(1, 1, 1, COUNT_HEADS.length).setValues([COUNT_HEADS]).setFontWeight('bold');
  return s;
}
function countSave_(b, me) {
  whNeedAdmin_(me);
  const list = Array.isArray(b.items) ? b.items : [];
  if (!list.length) throw new Error('مفيش أصناف في الجرد');
  const m = stockMap_().map, tz = SS.getSpreadsheetTimeZone();
  const now = new Date(), stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  const session = whCtxKey_() + ' · ' + stamp + ' · ' + me.username, rows = [];
  list.forEach(it => {
    const code = whText_(it.code, 60).toUpperCase(); if (!code) return;
    const act = whNum_(it.actual); if (act === null || act < 0) return;
    const row = m[code];
    const book = row ? row.balance : 0;
    rows.push([session, stamp, me.username, row ? row.code : code, row ? row.desc : '', book, act, Math.round((act - book) * 100) / 100, WH_CTX.branch, WH_CTX.store]);
  });
  if (!rows.length) throw new Error('مفيش كميات فعلية اتكتبت');
  const s = countsTab_(), start = s.getLastRow() + 1;
  s.getRange(start, 1, rows.length, COUNT_HEADS.length).setValues(rows);
  log_(me.username, 'stock_count', {qty: rows.length});
  const diff = rows.reduce((a, r) => a + Math.abs(r[7]), 0);
  return {ok: 1, session: session, saved: rows.length, diff: Math.round(diff * 100) / 100};
}
function countSessions_() {
  const s = countsTab_(), n = s.getLastRow() - 1;
  if (n < 1) return {sessions: []};
  const v = s.getRange(2, 1, n, COUNT_HEADS.length).getValues(), by = {};
  v.forEach(r => {
    const br = String(r[8] || 'main'), st = String(r[9] || 'products');
    if (br !== WH_CTX.branch || st !== WH_CTX.store) return;   // كل جرد يخص مخزنه بس
    const k = String(r[0] || ''); if (!k) return;
    if (!by[k]) by[k] = {session: k, date: String(r[1] || ''), user: String(r[2] || ''), items: 0, diff: 0};
    by[k].items++; by[k].diff += Math.abs(Number(r[7]) || 0);
  });
  const out = Object.keys(by).map(k => by[k]).sort((a, b) => String(b.date).localeCompare(String(a.date))).slice(0, 20);
  out.forEach(x => { x.diff = Math.round(x.diff * 100) / 100; });
  return {sessions: out};
}

// Run this ONCE from the editor (select authBalances > Run) to approve access to the other spreadsheet, then redeploy a new version.
function authBalances() { Logger.log(balances_().customers.length + ' customers read'); }

// ---------- أكواد (Products Store 2026)
const STORE_ID = '17XLD6iATw9FBzNzpeTP4GD3_RP6fi_9-Zdb77ml2t00';  // Products Store 2026
const STORE_TAB = 'الاكواد';   // the master codes tab
const STORE_HEAD = 2;          // header row
const STORE_FIRST = 3;         // first data row

function codesDay_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v === null || v === undefined ? '' : v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}

function storeSheet_() {
  const s = whBook_().getSheetByName(STORE_TAB);
  if (!s) throw new Error('تاب ' + STORE_TAB + ' مش موجود في شيت المخزن المختار');
  return s;
}

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }

function storeRows_() {
  const s = storeSheet_(), last = s.getLastRow();
  if (last < STORE_FIRST) return [];
  const v = s.getRange(STORE_FIRST, 1, last - STORE_FIRST + 1, 6).getValues();
  const out = [];
  for (let i = 0; i < v.length; i++) {
    const code = str_(v[i][0]);
    if (!code) continue;
    out.push({
      row: i + STORE_FIRST,
      code: code,
      name: str_(v[i][1]).replace(/\s+/g, ' '),
      cls: str_(v[i][3]),
      perBag: v[i][4] === '' || v[i][4] === null || v[i][4] === undefined ? '' : v[i][4],
      perPallet: v[i][5] === '' || v[i][5] === null || v[i][5] === undefined ? '' : v[i][5]
    });
  }
  return out;
}

function storeCodes_() {
  try {
    return storeRows_()
      .filter(p => p.code && p.name)
      .map(p => ({code: p.code, name: p.name}));
  } catch (e) {
    Logger.log('storeCodes_: ' + e.message);
    return [];
  }
}

function mergeStore_(list) {
  const out = (list || []).slice(), seen = {};
  for (const p of out) seen[str_(p.code).toUpperCase()] = 1;
  for (const p of storeCodes_()) {
    const k = str_(p.code).toUpperCase();
    if (!k || seen[k]) continue;
    seen[k] = 1;
    out.push(p);
  }
  return out;
}

function codesAdmin_(b, me) {
  need_(me && me.role === 'admin');
  const rows = storeRows_();
  const use = {};
  try {
    const L = layout_(), n = L.s.getLastRow() - L.h;
    if (n > 0) {
      const tz = SS.getSpreadsheetTimeZone();
      const o = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
      for (let i = 0; i < n; i++) {
        const r = o[i];
        if (blank_(r[L.c.code - 1])) continue;
        const k = str_(r[L.c.code - 1]).toUpperCase();
        if (!k) continue;
        if (!use[k]) use[k] = {orders: 0, qty: 0, last: ''};
        use[k].orders++;
        use[k].qty += Number(r[L.c.qty - 1]) || 0;
        const d = codesDay_(r[L.c.date - 1], tz);
        if (d && d > use[k].last) use[k].last = d;
      }
    }
  } catch (e) { Logger.log('codesAdmin usage: ' + e.message); }

  const seen = {}, out = [];
  for (const p of rows) {
    const k = p.code.toUpperCase();
    if (seen[k]) continue;                                  // نفس قاعدة products_: أول صف بيفوز
    seen[k] = 1;
    const u = use[k] || {orders: 0, qty: 0, last: ''};
    out.push({row: p.row, code: p.code, name: p.name, cls: p.cls, perBag: p.perBag, perPallet: p.perPallet,
              orders: u.orders, qty: u.qty, last: u.last, src: 'store'});
  }
  let s2 = 0;
  try {
    for (const p of products_()) {
      const k = str_(p.code).toUpperCase();
      if (!k || seen[k]) continue;
      seen[k] = 1; s2++;
      const u = use[k] || {orders: 0, qty: 0, last: ''};
      out.push({row: 0, code: p.code, name: p.name, cls: '', perBag: '', perPallet: '',
                orders: u.orders, qty: u.qty, last: u.last, src: 's2'});
    }
  } catch (e) { Logger.log('codesAdmin sheet2: ' + e.message); }

  return {sheet: whBook_().getName(), tab: STORE_TAB, s2Only: s2, codes: out};
}

function addCode_(b, me) {
  need_(me && me.role === 'admin');
  const s = storeSheet_();
  const code = str_(b && b.code).replace(/\s+/g, '');
  const name = str_(b && b.name).replace(/\s+/g, ' ').slice(0, 200);
  if (!code) throw new Error('اكتب الكود');
  if (!name) throw new Error('اكتب اسم الصنف');
  if (code.length > 40) throw new Error('الكود طويل أوي');
  if (/^[=+\-@]/.test(code) || /^[=+\-@]/.test(name)) throw new Error('الكود أو الاسم مينفعش يبدأ بـ = أو + أو - أو @');
  if (!/^[A-Za-z0-9][A-Za-z0-9\-.\/_]*$/.test(code)) throw new Error('الكود بحروف إنجليزي وأرقام وشرطات بس، من غير مسافات');
  const k = code.toUpperCase();

  const rows = storeRows_();
  for (const p of rows) {
    if (p.code.toUpperCase() === k) {
      throw new Error('الكود موجود بالفعل: ' + p.code + ' — ' + p.name + ' (صف ' + p.row + ')');
    }
  }
  try {
    for (const p of products_()) {
      if (str_(p.code).toUpperCase() === k) {
        throw new Error('الكود موجود بالفعل في Sheet2: ' + p.code + ' — ' + p.name + ' · ضيفه في الماستر الأول');
      }
    }
  } catch (e) { if (/^الكود موجود/.test(e.message)) throw e; Logger.log('addCode products_: ' + e.message); }

  const last = s.getLastRow();
  const row = Math.max(last + 1, STORE_FIRST);
  try {
    s.getRange(row, 1).setNumberFormat('@');                // الكود يتخزن نص مهما كان شكله
    s.getRange(row, 1).setValue(code);
    s.getRange(row, 2).setValue(name);
    const cls = str_(b.cls).slice(0, 40);
    if (cls) s.getRange(row, 4).setValue(cls);
    const pb = (b.perBag === undefined || b.perBag === null || str_(b.perBag) === '') ? null : Number(b.perBag);
    const pp = (b.perPallet === undefined || b.perPallet === null || str_(b.perPallet) === '') ? null : Number(b.perPallet);
    if (pb !== null && isFinite(pb) && pb >= 0) s.getRange(row, 5).setValue(pb);
    if (pp !== null && isFinite(pp) && pp >= 0) s.getRange(row, 6).setValue(pp);
    SpreadsheetApp.flush();
  } catch (e) {
    try { s.getRange(row, 1, 1, 6).clearContent(); SpreadsheetApp.flush(); } catch (x) {}
    throw new Error('مقدرتش أضيف الكود في Products Store 2026: ' + (e.message || e) + ' — مفيش حاجة اتسجلت');
  }

  const chk = s.getRange(row, 1, 1, 2).getValues()[0];
  if (str_(chk[0]).toUpperCase() !== k) {
    try { s.getRange(row, 1, 1, 6).clearContent(); SpreadsheetApp.flush(); } catch (x) {}
    throw new Error('الكود مش مقروء بعد الحفظ — اتمسح، جرّب تاني');
  }

  try { log_(me.username, 'code_added', {row: row, code: code}); } catch (e) {}
  return {ok: 1, row: row, code: code, name: name, sheet: whBook_().getName(), tab: STORE_TAB};
}

// ---------- تقرير الفترة الكامل
function sheetDay_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v === null || v === undefined ? '' : v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/);   // يوم/شهر/سنة زي الشيت
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  const dt = new Date(s);
  return isNaN(dt.getTime()) ? '' : Utilities.formatDate(dt, tz, 'yyyy-MM-dd');
}
function isoDay_(v) {
  const m = String(v === null || v === undefined ? '' : v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : '';
}
function reportFull_(b, me) {
  salesNeed_(me);
  need_(me && me.role === 'admin');
  const L = layout_(), c = L.c, s = L.s, tz = SS.getSpreadsheetTimeZone();
  const n = s.getLastRow() - L.h;
  const from = isoDay_(b && b.from), to = isoDay_(b && b.to);
  const out = {from: from, to: to, orders: 0, qty: 0, value: 0,
    cash: {orders: 0, qty: 0, value: 0}, credit: {orders: 0, qty: 0, value: 0},
    users: [], sales: [], customers: [], items: []};
  if (n < 1) return out;
  const key = 'rep_full_' + from + '_' + to;
  try { const hit = CacheService.getScriptCache().get(key); if (hit) return JSON.parse(hit); } catch (e) {}
  const v = s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
  const by = {};
  try { values_('App_Log').forEach(r => { if (r[2] === 'order_added' && r[3] !== '') by[String(r[3])] = r[1]; }); } catch (e) {}
  const users = {}, sales = {}, custs = {}, codes = {};
  const r2 = x => Math.round(x * 100) / 100;
  const bump = (o, q, val) => { o.orders++; o.qty += q; o.value += val; };
  const skipped = {noDate: 0};
  for (let i = 0; i < n; i++) {
    const r = v[i];
    if (blank_(r[c.code - 1])) continue;
    const d = sheetDay_(r[c.date - 1], tz);
    if (!d) { skipped.noDate++; continue; }               // سطر من غير تاريخ صالح ميدخلش في تقرير فترة
    if (from && d < from) continue;
    if (to && d > to) continue;
    const q = Number(r[c.qty - 1]) || 0, p = Number(r[c.price - 1]) || 0;
    const tot = r2(q * p), isCash = r[c.cash - 1] === true;
    out.orders++; out.qty += q; out.value += tot;
    bump(isCash ? out.cash : out.credit, q, tot);
    const on = String(r[c.on - 1]);
    const u = by[on] || '(غير معروف)';
    if (!users[u]) users[u] = {user: u, orders: 0, qty: 0, value: 0};
    bump(users[u], q, tot);
    const cname = custName_(r[c.cust - 1]) || '(بدون اسم)';
    const ck = csNorm_(cname) || cname;
    if (!custs[ck]) custs[ck] = {name: cname, orders: 0, qty: 0, value: 0};
    bump(custs[ck], q, tot);
    const ccode = String(r[c.code - 1] === null || r[c.code - 1] === undefined ? '' : r[c.code - 1]).trim();
    const cd = ccode.toUpperCase();                       // الكود بحروف كبيرة عشان fa2001-s705 و FA2001-S705 يتجمعوا
    if (!codes[cd]) codes[cd] = {code: ccode, desc: '', orders: 0, qty: 0, value: 0};
    const it = codes[cd];
    bump(it, q, tot);
    const dsc = String(r[c.item - 1] === null || r[c.item - 1] === undefined ? '' : r[c.item - 1]).trim();
    if (dsc) it.desc = dsc;
    const sl = String(r[c.sales - 1] === null || r[c.sales - 1] === undefined ? '' : r[c.sales - 1]).trim().toUpperCase() || '(بدون)';
    if (!sales[sl]) sales[sl] = {letter: sl, name: SALES_NAMES[sl] || '', orders: 0, qty: 0, value: 0};
    bump(sales[sl], q, tot);
  }
  const list = (o, k) => Object.keys(o).map(x => o[x]).map(x => { x.value = r2(x.value); return x; })
    .sort((a, b) => b.value - a.value || b.orders - a.orders || String(a[k]).localeCompare(String(b[k])));
  out.value = r2(out.value); out.cash.value = r2(out.cash.value); out.credit.value = r2(out.credit.value);
  out.users = list(users, 'user');
  out.sales = list(sales, 'letter');
  out.customers = list(custs, 'name');
  out.items = list(codes, 'code');
  out.skipped = skipped;
  try { const str = JSON.stringify(out); if (str.length < 95000) CacheService.getScriptCache().put(key, str, 300); } catch (e) {}
  return out;
}


// ===== إذن المخزن للطباعة (مدمج من Voucher.gs) =====
// إذن المخزن للطباعة: كل سطور إذن واحد. رقم الإذن بيتكرر في الشيت على تواريخ وعملاء مختلفين،
// فالإذن الواحد = رقم الإذن + التاريخ + الجهة. لو الكلاينت بعت التاريخ والجهة بيطابق عليهم،
// ولو بعت الرقم لوحده بيرجّع كل الإذون اللي بالرقم ده في groups عشان الكلاينت يختار.
function warehouseVoucher_(b) {
  const type = String(b.type || '').trim().toLowerCase();
  if (!WH_TYPES[type]) throw new Error('نوع الحركة مش معروف');
  const permit = String(b.permit === null || b.permit === undefined ? '' : b.permit).trim();
  if (!permit) throw new Error('رقم الإذن مطلوب');
  const ss = whBook_(), L = whLayout_(ss, type), tz = ss.getSpreadsheetTimeZone();
  const last = whLastDataRow_(L), all = [];
  if (last > L.h) {
    const n = last - L.h, grid = L.s.getRange(L.h + 1, 1, n, L.maxCol).getValues();
    for (let i = 0; i < grid.length; i++) {
      const r = grid[i], g = k => L.cols[k] ? r[L.cols[k] - 1] : '';
      const p = String(g('permit') === null || g('permit') === undefined ? '' : g('permit')).trim();
      if (p !== permit) continue;
      const code = String(g('code') === null || g('code') === undefined ? '' : g('code')).trim();
      const qty = whNum_(g('qty'));
      if (!code && !(qty > 0)) continue;                       // سطر فاضي أو بقايا معادلات
      all.push({row: L.h + 1 + i, date: whDay_(g('date'), tz),
        party: String(g('party') === null || g('party') === undefined ? '' : g('party')).trim(),
        code: code, desc: String(g('desc') === null || g('desc') === undefined ? '' : g('desc')).trim(),
        qty: qty, on: String(g('on') === null || g('on') === undefined ? '' : g('on')).trim()});
    }
  }
  if (!all.length) throw new Error('مفيش حركة برقم الإذن ده في ' + L.tab);
  const wantDate = b.date ? whDay_(b.date, tz) : '';
  const wantParty = String(b.party === null || b.party === undefined ? '' : b.party).trim();
  // من غير تاريخ ولا جهة مبناخدش كل السطور: الإذن هو مجموعة واحدة بس (الأحدث افتراضيًا)
  let lines = (wantDate || wantParty) ? all.filter(x => (!wantDate || x.date === wantDate) && (!wantParty || x.party === wantParty)) : [];
  // اختيار افتراضي: أحدث إذن بالرقم ده، لو مفيش تطابق بالتاريخ والجهة
  const byKey = {}, keys = [];
  all.forEach(x => { const k = x.date + '|' + x.party; if (!byKey[k]) { byKey[k] = []; keys.push(k); } byKey[k].push(x); });
  const groups = keys.map(k => ({date: byKey[k][0].date, party: byKey[k][0].party, count: byKey[k].length}))
    .sort((a, c) => a.date < c.date ? 1 : a.date > c.date ? -1 : 0);
  if (!lines.length) lines = byKey[groups[0].date + '|' + groups[0].party];
  const total = lines.reduce((a, x) => a + (Number(x.qty) || 0), 0);
  return {type: type, tab: L.tab, permit: permit, date: lines[0].date, party: lines[0].party,
    on: lines[0].on || '', total: total, groups: groups,
    lines: lines.map((x, i) => ({n: i + 1, row: x.row, code: x.code, desc: x.desc, qty: x.qty, on: x.on}))};
}
