/**
 * 社群團購點餐系統（Google Apps Script）
 * 工作表：Settings / Stores / Menu / Toppings / Orders
 * 部署：部署 → 新增部署作業 → 類型「網頁應用程式」
 *       執行身分：我　／　誰可以存取：任何人
 */

const SHEETS = {
  SETTINGS: 'Settings',
  STORES: 'Stores',
  MENU: 'Menu',
  TOPPINGS: 'Toppings',
  ORDERS: 'Orders',
  SUMMARY: '統計'
};

const ORDER_HEADERS = ['訂單編號', '訂購時間', '訂購人姓名', '店家名稱', '分類', '品項名稱', '規格',
  '甜度', '冰塊', '加料', '數量', '單價', '小計', '備註', '狀態', '已付款'];

const STATUS_OK = '有效';
const STATUS_CANCEL = '已取消';
const TZ = Session.getScriptTimeZone() || 'Asia/Taipei';

/* ======================== 網頁入口 ======================== */

function doGet() {
  const title = getSettings_()['系統標題'] || '團購點餐';
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ======================== 試算表選單 ======================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🧋 點餐系統')
    .addItem('① 檢查／建立工作表', 'setupSheets')
    .addItem('② 產生「統計」工作表', 'buildSummarySheet')
    .addSeparator()
    .addItem('③ 封存本次訂單並清空', 'archiveOrders')
    .addToUi();
}

/** 建立缺少的工作表與標題列（不會覆蓋既有資料） */
function setupSheets() {
  const ss = SpreadsheetApp.getActive();
  const need = {
    Settings: ['設定項目', '設定值', '說明'],
    Stores: ['店家名稱', '類型', '菜單圖片網址', '電話', '甜度選項', '冰塊選項', '備註', '啟用'],
    Menu: ['店家名稱', '分類', '品項名稱', '規格', '單價', '甜度選項', '冰塊選項', '加料群組', '備註', '上架'],
    Toppings: ['店家名稱', '加料群組', '加料名稱', '加價', '上架'],
    Orders: ORDER_HEADERS
  };
  const created = [];
  Object.keys(need).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); created.push(name); }
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, need[name].length).setValues([need[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  SpreadsheetApp.getUi().alert(created.length ? '已建立：' + created.join('、') : '所有工作表都已存在 👍');
}

/* ======================== 共用讀取 ======================== */

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表「' + name + '」，請先執行選單「① 檢查／建立工作表」');
  return sh;
}

/** 依標題列讀成物件陣列（欄位順序可自由調整） */
function readTable_(name) {
  const values = sheet_(name).getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  return values.slice(1).map((row, i) => {
    const o = { _row: i + 2 };
    headers.forEach((h, c) => { if (h) o[h] = row[c]; });
    return o;
  });
}

function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function yes_(v) { const s = str_(v).toUpperCase(); return s === '' || ['是', 'Y', 'YES', 'TRUE', '1', 'V'].indexOf(s) >= 0; }
function list_(v) { return str_(v) ? str_(v).split(/[,，、\n]/).map(s => s.trim()).filter(String) : []; }
function num_(v) { const n = Number(String(v).replace(/[^\d.\-]/g, '')); return isNaN(n) ? 0 : n; }

function getSettings_() {
  const out = {};
  try {
    readTable_(SHEETS.SETTINGS).forEach(r => {
      const k = str_(r['設定項目']);
      if (k) out[k] = r['設定值'];
    });
  } catch (e) { /* 尚未建立 Settings */ }
  return out;
}

function parseDeadline_(v) {
  if (v instanceof Date) return v;
  const s = str_(v);
  if (!s) return null;
  const m = s.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 23), +(m[5] || 59));
}

function orderState_() {
  const s = getSettings_();
  const deadline = parseDeadline_(s['截止時間']);
  let open = str_(s['開放訂購']) !== '否';
  let reason = open ? '' : '目前未開放訂購';
  if (open && deadline && new Date() > deadline) { open = false; reason = '已超過截止時間'; }
  return {
    open: open,
    reason: reason,
    deadline: deadline ? Utilities.formatDate(deadline, TZ, 'yyyy/MM/dd HH:mm') : ''
  };
}

function checkAdmin_(pwd) {
  const real = str_(getSettings_()['管理密碼']);
  if (!real || str_(pwd) !== real) throw new Error('管理密碼錯誤');
}

/* ======================== 前端：載入菜單 ======================== */

function getInitData() {
  const s = getSettings_();
  const state = orderState_();

  const stores = readTable_(SHEETS.STORES)
    .filter(r => str_(r['店家名稱']) && yes_(r['啟用']))
    .map(r => ({
      name: str_(r['店家名稱']),
      type: str_(r['類型']),
      images: list_(r['菜單圖片網址']).map(toDirectImageUrl_),
      phone: str_(r['電話']),
      note: str_(r['備註']),
      sugar: list_(r['甜度選項']),
      ice: list_(r['冰塊選項'])
    }));
  const storeMap = {};
  stores.forEach(st => storeMap[st.name] = st);

  const toppings = {};
  readTable_(SHEETS.TOPPINGS).forEach(r => {
    if (!str_(r['加料名稱']) || !yes_(r['上架'])) return;
    const key = str_(r['店家名稱']) + '|' + str_(r['加料群組']);
    (toppings[key] = toppings[key] || []).push({ name: str_(r['加料名稱']), price: num_(r['加價']) });
  });

  const menu = [];
  readTable_(SHEETS.MENU).forEach(r => {
    const store = str_(r['店家名稱']);
    if (!storeMap[store] || !str_(r['品項名稱']) || !yes_(r['上架'])) return;
    menu.push({
      id: r._row,
      store: store,
      category: str_(r['分類']) || '其他',
      name: str_(r['品項名稱']),
      size: str_(r['規格']),
      price: num_(r['單價']),
      sugar: resolveOptions_(r['甜度選項'], storeMap[store].sugar),
      ice: resolveOptions_(r['冰塊選項'], storeMap[store].ice),
      toppings: toppings[store + '|' + str_(r['加料群組'])] || [],
      note: str_(r['備註'])
    });
  });

  return {
    title: str_(s['系統標題']) || '團購點餐',
    notice: str_(s['公告']),
    state: state,
    stores: stores,
    menu: menu
  };
}

/** 「預設」→ 店家預設選項；空白 → 不需選；其他 → 自訂清單 */
function resolveOptions_(v, def) {
  const s = str_(v);
  if (!s) return [];
  if (s === '預設') return def.slice();
  return list_(s);
}

/** Google 雲端硬碟分享連結 → 可直接顯示的圖片網址 */
function toDirectImageUrl_(url) {
  const m = url.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?.*id=)([\w-]+)/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : url;
}

/* ======================== 前端：送出訂單 ======================== */

/**
 * payload = { name, items:[{ id, qty, sugar, ice, toppings:[名稱], note }] }
 * 價格一律由伺服器依 Menu / Toppings 重新計算，避免被竄改
 */
function submitOrder(payload) {
  const name = str_(payload && payload.name);
  if (!name) throw new Error('請填寫訂購人姓名');
  if (name.length > 30) throw new Error('姓名太長');
  const items = (payload.items || []).filter(it => num_(it.qty) > 0);
  if (!items.length) throw new Error('購物車是空的');

  const state = orderState_();
  if (!state.open) throw new Error('無法送出：' + state.reason);

  const data = getInitData();
  const byId = {};
  data.menu.forEach(m => byId[m.id] = m);

  const now = new Date();
  const orderId = Utilities.formatDate(now, TZ, 'MMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
  const time = now; // 直接寫入日期物件，避免試算表時區與程式時區不同造成時間錯誤

  let total = 0;
  const rows = items.map(it => {
    const m = byId[it.id];
    if (!m) throw new Error('有品項已下架，請重新整理頁面');
    const qty = Math.min(Math.floor(num_(it.qty)), 99);
    const sugar = pick_(it.sugar, m.sugar, '甜度', m.name);
    const ice = pick_(it.ice, m.ice, '冰塊', m.name);
    const chosen = (it.toppings || []).map(t => {
      const found = m.toppings.find(x => x.name === t);
      if (!found) throw new Error(m.name + ' 的加料「' + t + '」不存在');
      return found;
    });
    const unit = m.price + chosen.reduce((a, t) => a + t.price, 0);
    const sub = unit * qty;
    total += sub;
    return [orderId, time, name, m.store, m.category, m.name, m.size, sugar, ice,
      chosen.map(t => t.name + '+' + t.price).join('、'), qty, unit, sub,
      str_(it.note).slice(0, 100), STATUS_OK, false];
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureOrderSheet_();
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, ORDER_HEADERS.length).setValues(rows);
    sh.getRange(start, 2, rows.length, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { orderId: orderId, total: total, count: rows.length };
}

function pick_(value, options, label, itemName) {
  if (!options.length) return '';
  const v = str_(value);
  if (options.length === 1 && !v) return options[0];
  if (options.indexOf(v) < 0) throw new Error('請選擇「' + itemName + '」的' + label);
  return v;
}

function ensureOrderSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEETS.ORDERS);
  if (!sh) sh = ss.insertSheet(SHEETS.ORDERS);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ======================== 前端：我的訂單 ======================== */

function readOrders_() {
  return readTable_(SHEETS.ORDERS).filter(r => str_(r['訂單編號']));
}

function lineOut_(r) {
  return {
    orderId: str_(r['訂單編號']),
    time: r['訂購時間'] instanceof Date ? Utilities.formatDate(r['訂購時間'], TZ, 'MM/dd HH:mm') : str_(r['訂購時間']).slice(5, 16),
    name: str_(r['訂購人姓名']),
    store: str_(r['店家名稱']),
    item: str_(r['品項名稱']),
    size: str_(r['規格']),
    sugar: str_(r['甜度']),
    ice: str_(r['冰塊']),
    toppings: str_(r['加料']),
    qty: num_(r['數量']),
    unit: num_(r['單價']),
    sub: num_(r['小計']),
    note: str_(r['備註']),
    paid: r['已付款'] === true || str_(r['已付款']) === '是'
  };
}

function getMyOrders(name) {
  name = str_(name);
  if (!name) return { lines: [], total: 0 };
  const lines = readOrders_()
    .filter(r => str_(r['訂購人姓名']) === name && str_(r['狀態']) !== STATUS_CANCEL)
    .map(lineOut_);
  return {
    lines: lines,
    total: lines.reduce((a, l) => a + l.sub, 0),
    paid: lines.length > 0 && lines.every(l => l.paid),
    state: orderState_()
  };
}

/** 取消一整筆訂單（只能取消自己的，且需在截止前） */
function cancelOrder(orderId, name) {
  const state = orderState_();
  if (!state.open) throw new Error('已關單，無法取消，請聯絡團購主');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEETS.ORDERS);
    const statusCol = ORDER_HEADERS.indexOf('狀態') + 1;
    let n = 0;
    readOrders_().forEach(r => {
      if (str_(r['訂單編號']) === str_(orderId) && str_(r['訂購人姓名']) === str_(name)) {
        sh.getRange(r._row, statusCol).setValue(STATUS_CANCEL);
        n++;
      }
    });
    if (!n) throw new Error('找不到這筆訂單');
    return n;
  } finally {
    lock.releaseLock();
  }
}

/* ======================== 團購主：統計 ======================== */

function computeSummary_() {
  const lines = readOrders_().filter(r => str_(r['狀態']) !== STATUS_CANCEL).map(lineOut_);

  // 依店家 → 合併「品項＋規格＋甜度＋冰塊＋加料」相同者
  const storeMap = {};
  lines.forEach(l => {
    const st = storeMap[l.store] = storeMap[l.store] || { store: l.store, items: {}, qty: 0, amount: 0 };
    const key = [l.item, l.size, l.sugar, l.ice, l.toppings].join('|');
    const it = st.items[key] = st.items[key] || {
      item: l.item, size: l.size, sugar: l.sugar, ice: l.ice, toppings: l.toppings,
      unit: l.unit, qty: 0, sub: 0, who: {}
    };
    it.qty += l.qty; it.sub += l.sub;
    it.who[l.name] = (it.who[l.name] || 0) + l.qty;
    st.qty += l.qty; st.amount += l.sub;
  });
  const stores = Object.keys(storeMap).map(k => {
    const st = storeMap[k];
    st.items = Object.keys(st.items).map(x => {
      const it = st.items[x];
      it.who = Object.keys(it.who).map(n => n + (it.who[n] > 1 ? '×' + it.who[n] : '')).join('、');
      return it;
    }).sort((a, b) => a.item.localeCompare(b.item, 'zh-Hant') || a.size.localeCompare(b.size));
    return st;
  });

  // 依訂購人 → 合併兩家店金額
  const personMap = {};
  lines.forEach(l => {
    const p = personMap[l.name] = personMap[l.name] || { name: l.name, lines: [], total: 0, paid: true, byStore: {} };
    p.lines.push(l);
    p.total += l.sub;
    p.byStore[l.store] = (p.byStore[l.store] || 0) + l.sub;
    if (!l.paid) p.paid = false;
  });
  const people = Object.keys(personMap).map(k => personMap[k]).sort((a, b) => a.name.localeCompare(b.name, 'zh-Hant'));

  return {
    stores: stores,
    people: people,
    grandQty: lines.reduce((a, l) => a + l.qty, 0),
    grandTotal: lines.reduce((a, l) => a + l.sub, 0),
    paidTotal: people.filter(p => p.paid).reduce((a, p) => a + p.total, 0),
    state: orderState_()
  };
}

function getSummary(pwd) {
  checkAdmin_(pwd);
  return computeSummary_();
}

/** 標記某人全部訂單已付款／未付款 */
function setPaid(pwd, name, paid) {
  checkAdmin_(pwd);
  const sh = sheet_(SHEETS.ORDERS);
  const col = ORDER_HEADERS.indexOf('已付款') + 1;
  readOrders_().forEach(r => {
    if (str_(r['訂購人姓名']) === str_(name) && str_(r['狀態']) !== STATUS_CANCEL) {
      sh.getRange(r._row, col).setValue(!!paid);
    }
  });
  return true;
}

/** 試算表選單：產生「統計」工作表（可直接列印或拍照給店家） */
function buildSummarySheet() {
  const sum = computeSummary_();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEETS.SUMMARY) || ss.insertSheet(SHEETS.SUMMARY);
  sh.clear();
  const out = [];
  const W = 8;
  const pad = r => { while (r.length < W) r.push(''); return r; };
  const boldRows = [];

  out.push(pad(['團購統計　產生時間：' + Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm'),
    '', '', '', '', '總杯/份數', sum.grandQty, '總金額 ' + sum.grandTotal]));
  boldRows.push(out.length);
  out.push(pad([]));

  sum.stores.forEach(st => {
    out.push(pad(['【' + st.store + '】　共 ' + st.qty + ' 份　$' + st.amount]));
    boldRows.push(out.length);
    out.push(pad(['品項', '規格', '甜度', '冰塊', '加料', '數量', '小計', '訂購人']));
    boldRows.push(out.length);
    st.items.forEach(it => out.push([it.item, it.size, it.sugar, it.ice, it.toppings, it.qty, it.sub, it.who]));
    out.push(pad([]));
  });

  out.push(pad(['【個人應付金額】']));
  boldRows.push(out.length);
  const storeNames = sum.stores.map(s => s.store);
  out.push(pad(['訂購人', '明細', storeNames[0] || '', storeNames[1] || '', '應付合計', '已付款']));
  boldRows.push(out.length);
  sum.people.forEach(p => {
    const detail = p.lines.map(l => l.item + (l.size ? '(' + l.size + ')' : '') + '×' + l.qty).join('、');
    out.push(pad([p.name, detail, p.byStore[storeNames[0]] || 0, p.byStore[storeNames[1]] || 0, p.total, p.paid ? '✔' : '']));
  });

  sh.getRange(1, 1, out.length, W).setValues(out);
  boldRows.forEach(r => sh.getRange(r, 1, 1, W).setFontWeight('bold').setBackground('#f3ece4'));
  sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 220); sh.setColumnWidth(5, 180); sh.setColumnWidth(8, 260);
  ss.setActiveSheet(sh);
}

/** 試算表選單：把 Orders 複製成「Orders_封存_日期」，再清空 Orders 供下次開團 */
function archiveOrders() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('封存訂單', '會把目前的 Orders 複製成封存工作表，然後清空 Orders。確定嗎？', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const ss = SpreadsheetApp.getActive();
  const sh = sheet_(SHEETS.ORDERS);
  const copy = sh.copyTo(ss);
  copy.setName('Orders_封存_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm'));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  ui.alert('已封存為「' + copy.getName() + '」，Orders 已清空。');
}
