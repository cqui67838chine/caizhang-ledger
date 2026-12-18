/* ============================================================
   财帐明细录 · 核心逻辑
   - 数据保存在 localStorage
   - 四个页面：清单 / 资金 / 流水 / 统计
   - 支持 Excel 导入导出（依赖 xlsx.full.min.js）与 JSON 备份
   ============================================================ */

/* ---------- 工具函数 ---------- */
function $(id) { return document.getElementById(id); }
function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]
  ));
}
function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
function today() {
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}
function lastDay(y, m) { return new Date(y, m, 0).getDate(); }

function money(n) {
  n = Number(n) || 0;
  return '¥' + n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function signed(n) { return (n >= 0 ? '+' : '') + money(n); }
function qty(n) {
  n = Number(n) || 0;
  return Number.isInteger(n) ? String(n) : String(+n.toFixed(2));
}
function round2(n) { return Math.round((Number(n) || 0) * 100) / 100; }

/* 本地简易密码哈希（djb2，非密码学强度，仅避免明文存储） */
function hashPwd(pwd) {
  const s = 'caizhang::' + String(pwd == null ? '' : pwd);
  let h = 5381;
  for (let i = 0; i < s.length; i++) { h = ((h << 5) + h) ^ s.charCodeAt(i); h = h | 0; }
  return (h >>> 0).toString(16);
}

/* 压缩图片为 dataURL（最大边 400px，JPEG），避免 localStorage 被撑爆 */
function compressImage(file, cb) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const img = new Image();
    img.onload = function () {
      const max = 400;
      let w = img.width, h = img.height;
      if (w > h && w > max) { h = Math.round(h * max / w); w = max; }
      else if (h >= w && h > max) { w = Math.round(w * max / h); h = max; }
      const canvas = document.createElement('canvas');
      canvas.width = w; canvas.height = h;
      canvas.getContext('2d').drawImage(img, 0, 0, w, h);
      cb(canvas.toDataURL('image/jpeg', 0.82));
    };
    img.onerror = function () { cb(''); };
    img.src = e.target.result;
  };
  reader.readAsDataURL(file);
}

/* 解析导入/输入中的数字：容忍千分位、货币符号、中文逗号 */
function parseNum(v) {
  if (typeof v === 'number') return v;
  if (v == null) return 0;
  const s = String(v).trim().replace(/[,，￥¥\s]/g, '');
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/* 归一化日期：支持 2026-12-18 / 2026/12/18 / Excel 序列号 */
function normDate(v) {
  if (v == null || v === '') return '';
  let s = String(v).trim();
  const m = s.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
  if (m) return m[1] + '-' + String(+m[2]).padStart(2, '0') + '-' + String(+m[3]).padStart(2, '0');
  const n = Number(s);
  if (!isNaN(n) && n > 20000 && n < 80000 && typeof XLSX !== 'undefined' && XLSX.SSF) {
    try {
      const d = XLSX.SSF.parse_date_code(n);
      return d.y + '-' + String(d.m).padStart(2, '0') + '-' + String(d.d).padStart(2, '0');
    } catch (e) {}
  }
  return s;
}

function shortMoney(n) {
  n = Math.abs(Number(n) || 0);
  if (n >= 1e8) return (n / 1e8).toFixed(1) + '亿';
  if (n >= 1e4) return (n / 1e4).toFixed(1) + '万';
  return String(Math.round(n));
}
function niceMax(v) {
  if (v <= 0) return 1;
  const exp = Math.pow(10, Math.floor(Math.log10(v)));
  const m = v / exp;
  const nice = m <= 1 ? 1 : m <= 2 ? 2 : m <= 5 ? 5 : 10;
  return nice * exp;
}
function hexToRgba(hex, a) {
  const h = hex.replace('#', '');
  const r = parseInt(h.substring(0, 2), 16), g = parseInt(h.substring(2, 4), 16), b = parseInt(h.substring(4, 6), 16);
  return 'rgba(' + r + ',' + g + ',' + b + ',' + a + ')';
}

/* ---------- 常量 ---------- */
const green = '#3e7a58', red = '#b4553f', gold = '#a67c4e';
const KEY = 'caizhang_ledger_v1';
const UPDATE_KEY = 'caizhang_update';
const APP_VERSION = '1.2.0';
const PAGES = {
  inventory: { title: 'pageInventory', sub: 'subInventory' },
  funds: { title: 'pageFunds', sub: 'subFunds' },
  cashflow: { title: 'pageCashflow', sub: 'subCashflow' },
  stats: { title: 'pageStats', sub: 'subStats' },
  settings: { title: 'pageSettings', sub: 'subSettings' }
};

/* ---------- 国际化 ---------- */
const I18N = {
  zh: {
    coverSub: '物品 · 资产 · 资金 · 流水，一处厘清',
    coverFoot: '数据保存在本地浏览器，可随时导出 Excel / 备份',
    enter: '进入',
    navInventory: '清单', navFunds: '资金', navCashflow: '流水', navStats: '统计', navSettings: '设置',
    pageInventory: '清单', pageFunds: '资金', pageCashflow: '流水', pageStats: '统计', pageSettings: '设置',
    subInventory: '记录所拥有的物品与去向', subFunds: '物品价值汇总与流动资产', subCashflow: '收入、支出与结余',
    subStats: '按月 / 季 / 年 回顾财物变化', subSettings: '账户、语言、数据与更新',
    topTotal: '总资产', topItems: '持有物品', topMonth: '本月结余',
    authRegisterTitle: '创建账户', authLoginTitle: '登录', authUsername: '用户名',
    authDisplayName: '显示名称（昵称 / 公司名，可选）', authDisplayNamePh: '例如：张三 / 某某公司',
    authPassword: '密码', authConfirm: '确认密码', authRemember: '记住我（下次免密登录）',
    authHint: '数据仅保存在本机浏览器，无需联网。', authLoginBtn: '登录', authRegisterBtn: '创建并进入',
    authEmptyUser: '请填写用户名', authPwdShort: '密码至少 4 位', authPwdMismatch: '两次密码不一致',
    authWrong: '用户名或密码错误', authWelcome: '欢迎使用', authWelcomeBack: '欢迎回来',
    authLogoutDone: '已退出登录', authOldPwd: '原密码', authPwdChanged: '密码已修改',
    authHasAccount: '已有账户？去登录', authNoAccount: '没有账户？去注册',
    authRestore: '从备份恢复（换设备时用）',
    setAccount: '账户', setNoAccount: '尚未创建账户', setNoAccountHint: '进入应用时会提示创建',
    setRemember: '记住登录', setRememberHint: '开启后下次打开自动登录',
    setChangePwd: '修改密码', setChangePwdHint: '验证原密码后设置新密码', setChangePwdBtn: '修改',
    setLogout: '退出登录', setLogoutHint: '退出后需重新输入密码', setLogoutBtn: '退出',
    setLanguage: '语言', setLangLabel: '界面语言',
    setData: '数据（导入 / 导出）',
    setImportExcel: '导入 Excel', setImportExcelHint: '从 .xlsx / .csv 导入清单、流水、资金',
    setExportExcel: '导出 Excel', setExportExcelHint: '导出多工作表 .xlsx',
    setImportJson: '导入备份', setImportJsonHint: '从 JSON 备份恢复',
    setExportJson: '导出备份', setExportJsonHint: '下载 JSON 备份',
    setImportBtn: '导入', setExportBtn: '导出',
    setUpdate: '更新', setUpdateHint: '填写更新地址后点「检查更新」，有新版会自动下载并应用。',
    setUpdateUrl: '更新地址', setUpdateUrlHint: '指向 version.json 所在目录，例如 GitHub 直链',
    setCurrentVersion: '当前版本', setCheckUpdate: '检查更新', setRestoreDefault: '还原默认',
    setUpdateNoUrl: '请先填写更新地址', setUpdateChecking: '正在检查更新…', setUpdateLatest: '已是最新版本',
    setUpdateDone: '已更新到', setUpdateFail: '更新失败，请检查地址与网络',
    setRestoreConfirm: '确定还原到本地默认版本？（会清除已下载的更新）', setRestoreDone: '已还原，即将重启应用',
    setClear: '清空数据', setClearHint: '删除本机全部记录（物品 / 资金 / 流水），不可撤销，建议先导出备份。',
    setClearConfirm: '确定清空全部记录？此操作不可撤销（建议先导出备份）。', setClearDone: '已清空数据', setClearBtn: '清空全部数据'
  },
  en: {
    coverSub: 'Items · Assets · Funds · Cash Flow — all in one place',
    coverFoot: 'Data is stored locally in your browser; export to Excel / backup anytime',
    enter: 'Enter',
    navInventory: 'Inventory', navFunds: 'Funds', navCashflow: 'Cash Flow', navStats: 'Statistics', navSettings: 'Settings',
    pageInventory: 'Inventory', pageFunds: 'Funds', pageCashflow: 'Cash Flow', pageStats: 'Statistics', pageSettings: 'Settings',
    subInventory: 'Record what you own and where it goes', subFunds: 'Item value summary & liquid assets',
    subCashflow: 'Income, expense & balance', subStats: 'Review changes by month / quarter / year',
    subSettings: 'Account, language, data & updates',
    topTotal: 'Total Assets', topItems: 'Items', topMonth: 'Month Balance',
    authRegisterTitle: 'Create Account', authLoginTitle: 'Sign In', authUsername: 'Username',
    authDisplayName: 'Display name (optional)', authDisplayNamePh: 'e.g. John / Acme Co.',
    authPassword: 'Password', authConfirm: 'Confirm password', authRemember: 'Remember me (auto sign-in)',
    authHint: 'Data is stored locally in this browser — no network needed.',
    authLoginBtn: 'Sign In', authRegisterBtn: 'Create & Enter',
    authEmptyUser: 'Please enter a username', authPwdShort: 'Password must be at least 4 characters',
    authPwdMismatch: 'Passwords do not match', authWrong: 'Incorrect username or password',
    authWelcome: 'Welcome', authWelcomeBack: 'Welcome back', authLogoutDone: 'Signed out',
    authOldPwd: 'Current password', authPwdChanged: 'Password changed',
    authHasAccount: 'Have an account? Sign in', authNoAccount: 'No account? Create one',
    authRestore: 'Restore from backup (when switching devices)',
    setAccount: 'Account', setNoAccount: 'No account yet', setNoAccountHint: 'You will be prompted to create one on entry',
    setRemember: 'Remember sign-in', setRememberHint: 'Auto sign-in next time you open',
    setChangePwd: 'Change password', setChangePwdHint: 'Verify current password to set a new one', setChangePwdBtn: 'Change',
    setLogout: 'Sign out', setLogoutHint: 'You will need your password to sign back in', setLogoutBtn: 'Sign out',
    setLanguage: 'Language', setLangLabel: 'Interface language',
    setData: 'Data (import / export)',
    setImportExcel: 'Import Excel', setImportExcelHint: 'Import items, transactions & funds from .xlsx / .csv',
    setExportExcel: 'Export Excel', setExportExcelHint: 'Export multi-sheet .xlsx',
    setImportJson: 'Import backup', setImportJsonHint: 'Restore from a JSON backup',
    setExportJson: 'Export backup', setExportJsonHint: 'Download a JSON backup',
    setImportBtn: 'Import', setExportBtn: 'Export',
    setUpdate: 'Update', setUpdateHint: 'Set an update URL, then tap "Check". New versions download & apply automatically.',
    setUpdateUrl: 'Update URL', setUpdateUrlHint: 'Directory containing version.json, e.g. a GitHub raw URL',
    setCurrentVersion: 'Current version', setCheckUpdate: 'Check update', setRestoreDefault: 'Restore default',
    setUpdateNoUrl: 'Please set an update URL first', setUpdateChecking: 'Checking for updates…', setUpdateLatest: 'You are up to date',
    setUpdateDone: 'Updated to', setUpdateFail: 'Update failed — check the URL and network',
    setRestoreConfirm: 'Restore the local default version? (removes downloaded updates)', setRestoreDone: 'Restored — restarting',
    setClear: 'Clear data', setClearHint: 'Delete all local records (items / funds / transactions). This cannot be undone — export a backup first.',
    setClearConfirm: 'Clear all records? This cannot be undone (export a backup first).', setClearDone: 'Data cleared', setClearBtn: 'Clear all data'
  }
};
function t(key) {
  const d = I18N[state.lang] || I18N.zh;
  if (d[key] != null) return d[key];
  if (I18N.zh[key] != null) return I18N.zh[key];
  return key;
}
function currentVersion() {
  try {
    const upd = JSON.parse(localStorage.getItem(UPDATE_KEY) || 'null');
    if (upd && upd.version) return upd.version;
  } catch (e) {}
  return APP_VERSION;
}

/* ---------- 数据模型 ---------- */
function defaultState() {
  return {
    version: 1,
    itemCategories: ['衣物', '鞋子', '洗漱用品', '电子设备', '家居', '其他'],
    items: [],                 // { id,name,category,quantity,unitValue,year,transferTo,status,transferDate,note,createdAt }
    funds: { openingBalance: 0, deposit: 0, investment: 0 },
    expenseCategories: ['餐饮', '交通', '日用', '医疗', '教育', '娱乐', '其他'],
    incomeCategories: ['工资', '奖金', '投资', '兼职', '其他'],
    transactions: [],          // { id,type:'income'|'expense',category,amount,date,note }
    valueLog: [],              // { id,date,source:'item'|'fund',kind,label,category,deltaQty,deltaValue }
    lang: 'zh',                // 'zh' | 'en'
    updateUrl: '',             // 远程更新地址
    account: { username: '', name: '', password: '', remembered: true }
  };
}

let state = load();
function load() {
  try {
    const raw = localStorage.getItem(KEY);
    if (raw) {
      const s = JSON.parse(raw);
      const d = defaultState();
      const st = Object.assign({}, d, s);
      st.funds = Object.assign({}, d.funds, s.funds || {});
      migrateFunds(st.funds);
      return st;
    }
  } catch (e) {}
  return defaultState();
}
/* 旧版用「现金」手动填数，新版改为「期初余额」，自动迁移 */
function migrateFunds(funds) {
  if (funds.cash != null && funds.openingBalance == null) funds.openingBalance = funds.cash;
  delete funds.cash;
}
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(state)); } catch (e) { toast('保存失败：' + e.message); }
}
function addLog(entry) { state.valueLog.push(Object.assign({ id: uid() }, entry)); }

/* 物品的“持有”口径（已转移的不计入资产） */
function ownedQty(it) { return it.status === 'owned' ? it.quantity : 0; }
function ownedValue(it) { return it.status === 'owned' ? it.quantity * it.unitValue : 0; }

/* ---------- 汇总 ---------- */
function itemTotalValue() { return state.items.reduce((s, i) => s + ownedValue(i), 0); }
function ownedQtySum() { return state.items.reduce((s, i) => s + ownedQty(i), 0); }
function totalIncome() { return state.transactions.reduce((s, t) => s + (t.type === 'income' ? t.amount : 0), 0); }
function totalExpense() { return state.transactions.reduce((s, t) => s + (t.type === 'expense' ? t.amount : 0), 0); }
/* 现金 = 期初余额 + 收入 − 支出，由流水自动计算，不可手动修改 */
function cashBalance() { return round2((state.funds.openingBalance || 0) + totalIncome() - totalExpense()); }
function fundTotal() { return cashBalance() + (state.funds.deposit || 0) + (state.funds.investment || 0); }
function totalAssets() { return itemTotalValue() + fundTotal(); }
function thisMonthProfit() {
  const k = today().slice(0, 7);
  let inc = 0, exp = 0;
  for (const t of state.transactions) if (t.date.slice(0, 7) === k) t.type === 'income' ? inc += t.amount : exp += t.amount;
  return inc - exp;
}
function buildCategorySummary() {
  const map = new Map();
  for (const c of state.itemCategories) map.set(c, { category: c, count: 0, qty: 0, value: 0 });
  for (const it of state.items) {
    if (it.status !== 'owned') continue;
    if (!map.has(it.category)) map.set(it.category, { category: it.category, count: 0, qty: 0, value: 0 });
    const e = map.get(it.category);
    e.count++; e.qty += it.quantity; e.value += it.quantity * it.unitValue;
  }
  return Array.from(map.values());
}

/* ---------- 导航与渲染入口 ---------- */
let currentPage = 'inventory';
function navigate(page) {
  currentPage = page;
  document.querySelectorAll('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.page === page));
  const meta = PAGES[page];
  $('pageTitle').textContent = t(meta.title);
  $('pageSub').textContent = t(meta.sub);
  $('content').innerHTML = '';
  if (page === 'inventory') renderInventory();
  else if (page === 'funds') renderFunds();
  else if (page === 'cashflow') renderCashflow();
  else if (page === 'stats') renderStats();
  else if (page === 'settings') renderSettings();
  applyStaticLang();
  renderTopAssets();
}
function render() { navigate(currentPage); }

function renderTopAssets() {
  const p = thisMonthProfit();
  $('topAssets').innerHTML =
    '<div class="top-chip"><div class="k">' + t('topTotal') + '</div><div class="v">' + money(totalAssets()) + '</div></div>' +
    '<div class="top-chip"><div class="k">' + t('topItems') + '</div><div class="v">' + money(itemTotalValue()) + '</div></div>' +
    '<div class="top-chip"><div class="k">' + t('topMonth') + '</div><div class="v ' + (p >= 0 ? 'pos' : 'neg') + '">' + money(p) + '</div></div>';
}

/* ============================================================
   页面一：清单
   ============================================================ */
let invSearch = '', invCat = 'all', invStatus = 'all';

function renderInventory() {
  const c = $('content');
  const cats = state.itemCategories;
  let items = state.items;
  if (invCat !== 'all') items = items.filter(i => i.category === invCat);
  if (invStatus !== 'all') items = items.filter(i => i.status === invStatus);
  if (invSearch) {
    const s = invSearch.toLowerCase();
    items = items.filter(i => (i.name + ' ' + (i.transferTo || '')).toLowerCase().includes(s));
  }

  const rows = items.map(it => {
    const tv = it.quantity * it.unitValue;
    const tr = it.status === 'transferred' ? ' class="row-transferred"' : '';
    const statusBadge = it.status === 'transferred'
      ? '<span class="badge transferred">已转移</span>' : '<span class="badge owned">持有</span>';
    const action = it.status === 'transferred'
      ? '<button class="btn ghost sm" data-act="item-restore" data-id="' + it.id + '">收回</button>'
      : '<button class="btn ghost sm" data-act="item-transfer" data-id="' + it.id + '">转移</button>';
    return '<tr' + tr + '>' +
      '<td class="photo-cell">' + (it.photo
        ? '<img src="' + it.photo + '" class="thumb" data-act="view-photo" data-id="' + it.id + '">'
        : '<span class="thumb thumb-empty">图</span>') + '</td>' +
      '<td class="name">' + esc(it.name) + '</td>' +
      '<td><span class="badge cat">' + esc(it.category) + '</span></td>' +
      '<td class="num">' + qty(it.quantity) + '</td>' +
      '<td class="num">' + money(it.unitValue) + '</td>' +
      '<td class="num amount">' + money(tv) + '</td>' +
      '<td class="num">' + (it.year || '—') + '</td>' +
      '<td>' + esc(it.transferTo || '—') + '</td>' +
      '<td>' + statusBadge + '</td>' +
      '<td style="white-space:nowrap">' +
        '<button class="btn ghost sm" data-act="item-edit" data-id="' + it.id + '">编辑</button>' +
        action +
        '<button class="btn danger sm" data-act="item-del" data-id="' + it.id + '">删除</button>' +
      '</td></tr>';
  }).join('');

  c.innerHTML =
    '<div class="cards cols-3">' +
      '<div class="stat-card"><div class="k">物品条目</div><div class="v">' + state.items.length + '</div><div class="d">条记录</div></div>' +
      '<div class="stat-card"><div class="k">持有价值</div><div class="v">' + money(itemTotalValue()) + '</div><div class="d">' + qty(ownedQtySum()) + ' 件</div></div>' +
      '<div class="stat-card"><div class="k">已转移</div><div class="v">' + qty(state.items.filter(i => i.status === 'transferred').reduce((s, i) => s + i.quantity, 0)) + '</div><div class="d">件已转出</div></div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="toolbar">' +
        '<input class="search" id="invSearch" placeholder="搜索名称 / 转移对象" value="' + esc(invSearch) + '">' +
        '<select id="invCat"><option value="all">全部类别</option>' + cats.map(c => '<option value="' + esc(c) + '"' + (c === invCat ? ' selected' : '') + '>' + esc(c) + '</option>').join('') + '</select>' +
        '<select id="invStatus"><option value="all">全部状态</option><option value="owned"' + (invStatus === 'owned' ? ' selected' : '') + '>持有</option><option value="transferred"' + (invStatus === 'transferred' ? ' selected' : '') + '>已转移</option></select>' +
        '<div class="spacer"></div>' +
        '<button class="btn ghost sm" data-act="manage-cats">管理类别</button>' +
        '<button class="btn gold" data-act="add-item">＋ 添加物品</button>' +
      '</div>' +
      '<div class="table-wrap"><table>' +
        '<thead><tr><th>照片</th><th>名称</th><th>类别</th><th class="num">数量</th><th class="num">单价</th><th class="num">总价值</th><th class="num">获得年份</th><th>转移对象</th><th>状态</th><th>操作</th></tr></thead>' +
        '<tbody>' + (rows || '<tr><td colspan="10" class="empty">暂无物品，点击右上角「添加物品」开始记录</td></tr>') + '</tbody>' +
      '</table></div>' +
    '</div>';

  $('invSearch').addEventListener('input', function () {
    const pos = this.selectionStart;
    invSearch = this.value;
    renderInventory();
    const el = $('invSearch'); el.focus(); try { el.setSelectionRange(pos, pos); } catch (e) {}
  });
  $('invCat').addEventListener('change', function () { invCat = this.value; renderInventory(); });
  $('invStatus').addEventListener('change', function () { invStatus = this.value; renderInventory(); });
}

/* ---------- 物品增删改 / 转移 ---------- */
let pendingPhoto = '';
function openItemModal(id) {
  const it = id ? state.items.find(i => i.id === id) : null;
  pendingPhoto = it ? (it.photo || '') : '';
  const cats = state.itemCategories.map(c => '<option value="' + esc(c) + '"></option>').join('');
  const html =
    '<div class="modal-head"><h3>' + (it ? '编辑物品' : '添加物品') + '</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return saveItem(event,\'' + (it ? it.id : '') + '\')">' +
      '<div class="modal-body"><div class="form-grid">' +
        '<div class="field full"><label>照片</label>' +
          '<div class="photo-box"><img id="itemPhotoPreview" class="photo-img" alt=""><span class="photo-empty" id="photoEmpty">暂无照片</span></div>' +
          '<div style="margin-top:10px;display:flex;gap:8px">' +
            '<button type="button" class="btn ghost sm" id="btnPickPhoto">选择照片</button>' +
            '<button type="button" class="btn ghost sm" id="btnClearPhoto">移除照片</button>' +
          '</div>' +
          '<input type="file" id="itemPhotoInput" accept="image/*" style="display:none">' +
        '</div>' +
        '<div class="field full"><label>名称</label><input name="name" required value="' + esc(it ? it.name : '') + '"></div>' +
        '<div class="field"><label>类别</label><input name="category" list="dlItemCats" required value="' + esc(it ? it.category : '') + '"></div>' +
        '<div class="field"><label>获得年份</label><input name="year" type="number" min="1900" max="2100" value="' + (it ? (it.year || '') : '') + '"></div>' +
        '<div class="field"><label>数量</label><input name="quantity" type="number" step="0.5" min="0" required value="' + (it ? it.quantity : 1) + '"></div>' +
        '<div class="field"><label>单价（元）</label><input name="unitValue" type="number" step="0.01" min="0" required value="' + (it ? it.unitValue : 0) + '"></div>' +
        '<div class="field"><label>状态</label><select name="status"><option value="owned"' + (!it || it.status !== 'transferred' ? ' selected' : '') + '>持有</option><option value="transferred"' + (it && it.status === 'transferred' ? ' selected' : '') + '>已转移</option></select></div>' +
        '<div class="field full"><label>转移对象（转出后填写接收人）</label><input name="transferTo" value="' + esc(it ? (it.transferTo || '') : '') + '"></div>' +
        '<div class="field full"><label>备注</label><input name="note" value="' + esc(it ? (it.note || '') : '') + '"></div>' +
      '</div><datalist id="dlItemCats">' + cats + '</datalist></div>' +
      '<div class="modal-foot"><button type="button" class="btn ghost" data-act="modal-close">取消</button><button type="submit" class="btn gold">保存</button></div>' +
    '</form>';
  openModal(html);
  setupPhoto();
}
function setupPhoto() {
  const inp = $('itemPhotoInput'), preview = $('itemPhotoPreview'), empty = $('photoEmpty');
  if (!inp) return;
  const show = function () {
    if (pendingPhoto) { preview.src = pendingPhoto; preview.style.display = 'block'; empty.style.display = 'none'; }
    else { preview.removeAttribute('src'); preview.style.display = 'none'; empty.style.display = 'block'; }
  };
  show();
  $('btnPickPhoto').addEventListener('click', function () { inp.click(); });
  $('btnClearPhoto').addEventListener('click', function () { pendingPhoto = ''; show(); });
  inp.addEventListener('change', function () {
    const file = this.files && this.files[0];
    if (!file) return;
    compressImage(file, function (dataUrl) { pendingPhoto = dataUrl; show(); toast('照片已就绪'); });
  });
}

function saveItem(ev, id) {
  ev.preventDefault();
  const f = new FormData(ev.target);
  const name = (f.get('name') || '').trim();
  const category = (f.get('category') || '').trim();
  const quantity = parseNum(f.get('quantity'));
  const unitValue = parseNum(f.get('unitValue'));
  const year = f.get('year') ? Math.round(parseNum(f.get('year'))) || '' : '';
  const status = f.get('status') || 'owned';
  const transferTo = (f.get('transferTo') || '').trim();
  const note = (f.get('note') || '').trim();
  if (!name || !category) { toast('请填写名称与类别'); return false; }
  if (quantity <= 0) { toast('数量需大于 0'); return false; }
  if (!state.itemCategories.includes(category)) state.itemCategories.push(category);

  if (id) {
    const it = state.items.find(i => i.id === id);
    if (!it) return false;
    const oldStatus = it.status;
    const oldOQ = ownedQty(it), oldOV = ownedValue(it);
    Object.assign(it, { name, category, quantity, unitValue, year, status, transferTo, note, photo: pendingPhoto || '' });
    if (status === 'transferred' && !it.transferDate) it.transferDate = today();
    const newOQ = ownedQty(it), newOV = ownedValue(it);
    const dQ = newOQ - oldOQ, dV = newOV - oldOV;
    let kind = 'edit', label = name;
    if (oldStatus === 'owned' && status === 'transferred') { kind = 'transfer'; label = name + ' → ' + (transferTo || '—'); }
    else if (oldStatus === 'transferred' && status === 'owned') { kind = 'transfer'; label = name + '（收回）'; }
    if (dQ !== 0 || dV !== 0) {
      addLog({ date: status === 'transferred' ? (it.transferDate || today()) : today(), source: 'item', kind, label, category, deltaQty: dQ, deltaValue: dV });
    }
  } else {
    const it = { id: uid(), name, category, quantity, unitValue, year, status, transferTo, transferDate: status === 'transferred' ? today() : '', note, photo: pendingPhoto || '', createdAt: today() };
    state.items.push(it);
    addLog({ date: today(), source: 'item', kind: 'add', label: name, category, deltaQty: ownedQty(it), deltaValue: ownedValue(it) });
  }
  save(); closeModal(); render(); toast('已保存');
  return false;
}

function deleteItem(id) {
  const it = state.items.find(i => i.id === id); if (!it) return;
  if (!confirm('确定删除「' + it.name + '」？')) return;
  const oq = ownedQty(it), ov = ownedValue(it);
  state.items = state.items.filter(i => i.id !== id);
  if (oq > 0 || ov > 0) addLog({ date: today(), source: 'item', kind: 'delete', label: it.name, category: it.category, deltaQty: -oq, deltaValue: -ov });
  save(); render(); toast('已删除');
}

function openTransferModal(id) {
  const it = state.items.find(i => i.id === id); if (!it) return;
  const html =
    '<div class="modal-head"><h3>转移物品</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return saveTransfer(event,\'' + id + '\')">' +
      '<div class="modal-body"><div class="form-grid">' +
        '<div class="field full"><label>物品</label><div style="padding:9px 0;font-size:15px">' + esc(it.name) + ' × ' + qty(it.quantity) + '</div></div>' +
        '<div class="field full"><label>转移对象（接收人）</label><input name="transferTo" required value=""></div>' +
        '<div class="field full"><label>转移日期</label><input name="date" type="date" value="' + today() + '"></div>' +
      '</div></div>' +
      '<div class="modal-foot"><button type="button" class="btn ghost" data-act="modal-close">取消</button><button type="submit" class="btn gold">确认转移</button></div>' +
    '</form>';
  openModal(html);
}
function saveTransfer(ev, id) {
  ev.preventDefault();
  const it = state.items.find(i => i.id === id); if (!it) return false;
  const to = (new FormData(ev.target).get('transferTo') || '').trim();
  const date = (new FormData(ev.target).get('date') || today());
  if (!to) { toast('请填写转移对象'); return false; }
  const oq = ownedQty(it), ov = ownedValue(it);
  it.status = 'transferred'; it.transferTo = to; it.transferDate = date;
  if (oq > 0 || ov > 0) addLog({ date, source: 'item', kind: 'transfer', label: it.name + ' → ' + to, category: it.category, deltaQty: -oq, deltaValue: -ov });
  save(); closeModal(); render(); toast('已转移');
  return false;
}
function restoreItem(id) {
  const it = state.items.find(i => i.id === id); if (!it) return;
  it.status = 'owned'; it.transferTo = ''; it.transferDate = '';
  addLog({ date: today(), source: 'item', kind: 'transfer', label: it.name + '（收回）', category: it.category, deltaQty: it.quantity, deltaValue: it.quantity * it.unitValue });
  save(); render(); toast('已收回');
}
function viewPhoto(id) {
  const it = state.items.find(i => i.id === id); if (!it || !it.photo) return;
  const d = document.createElement('div');
  d.className = 'lightbox';
  d.innerHTML = '<img src="' + it.photo + '"><button class="lightbox-close">×</button>';
  d.addEventListener('click', function (e) { if (e.target === d || e.target.className === 'lightbox-close') d.remove(); });
  document.body.appendChild(d);
}

/* ---------- 类别管理 ---------- */
function openItemCatModal() {
  const chips = state.itemCategories.map((c, i) => '<span class="chip">' + esc(c) + '<span class="x" data-del-cat="' + i + '">×</span></span>').join('');
  openModal(
    '<div class="modal-head"><h3>管理物品类别</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<div class="modal-body">' +
      '<div class="chips">' + (chips || '暂无类别') + '</div>' +
      '<form onsubmit="return addItemCat(event)" style="margin-top:16px"><div class="form-grid"><div class="field"><label>新增类别</label><input name="cat" placeholder="例如：书籍"></div></div><div style="margin-top:12px"><button type="submit" class="btn gold sm">添加</button></div></form>' +
    '</div>');
}
function addItemCat(ev) {
  ev.preventDefault();
  const v = (ev.target.cat.value || '').trim();
  if (v) { if (!state.itemCategories.includes(v)) state.itemCategories.push(v); save(); openItemCatModal(); renderInventory(); }
  return false;
}

function openTxCatModal() {
  const expChips = state.expenseCategories.map((c, i) => '<span class="chip">' + esc(c) + '<span class="x" data-del-exp="' + i + '">×</span></span>').join('');
  const incChips = state.incomeCategories.map((c, i) => '<span class="chip">' + esc(c) + '<span class="x" data-del-inc="' + i + '">×</span></span>').join('');
  openModal(
    '<div class="modal-head"><h3>管理流水类别</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<div class="modal-body">' +
      '<div class="sub-title">支出类别</div><div class="chips">' + (expChips || '暂无') + '</div>' +
      '<form onsubmit="return addTxCat(event,\'expense\')" style="margin:10px 0 20px"><input name="cat" class="search" placeholder="新增支出类别"></form>' +
      '<div class="sub-title">收入类别</div><div class="chips">' + (incChips || '暂无') + '</div>' +
      '<form onsubmit="return addTxCat(event,\'income\')" style="margin:10px 0 0"><input name="cat" class="search" placeholder="新增收入类别"></form>' +
    '</div>');
}
function addTxCat(ev, type) {
  ev.preventDefault();
  const v = (ev.target.cat.value || '').trim();
  if (v) { const list = type === 'income' ? state.incomeCategories : state.expenseCategories; if (!list.includes(v)) list.push(v); save(); openTxCatModal(); }
  return false;
}

/* ============================================================
   页面二：资金
   ============================================================ */
function renderFunds() {
  const c = $('content');
  const total = itemTotalValue();
  const summary = buildCategorySummary();
  const rows = summary.map(e => {
    const pct = total > 0 ? (e.value / total * 100) : 0;
    return '<tr><td><span class="badge cat">' + esc(e.category) + '</span></td>' +
      '<td class="num">' + e.count + '</td>' +
      '<td class="num">' + qty(e.qty) + '</td>' +
      '<td class="num amount">' + money(e.value) + '</td>' +
      '<td class="num">' + pct.toFixed(1) + '%</td></tr>';
  }).join('');

  const opening = state.funds.openingBalance || 0;
  const txs = state.transactions.slice().sort((a, b) => a.date.localeCompare(b.date));
  let run = opening;
  const billRows = '<tr class="tfoot"><td>—</td><td>期初余额</td><td class="num"></td><td class="num"></td><td class="num amount">' + money(opening) + '</td></tr>' +
    txs.map(t => {
      const inc = t.type === 'income' ? t.amount : 0;
      const exp = t.type === 'expense' ? t.amount : 0;
      run += inc - exp;
      return '<tr><td>' + t.date + '</td><td>' + esc(t.category) + '</td>' +
        '<td class="num pos">' + (inc ? '+' + money(inc) : '') + '</td>' +
        '<td class="num neg">' + (exp ? '-' + money(exp) : '') + '</td>' +
        '<td class="num amount">' + money(run) + '</td></tr>';
    }).join('');

  c.innerHTML =
    '<div class="cards cols-3">' +
      '<div class="stat-card"><div class="k">物品总价值</div><div class="v">' + money(total) + '</div></div>' +
      '<div class="stat-card"><div class="k">流动资产</div><div class="v">' + money(fundTotal()) + '</div><div class="d">现金 + 存款 + 投资理财</div></div>' +
      '<div class="stat-card accent"><div class="k">总资产</div><div class="v">' + money(totalAssets()) + '</div></div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">物品价值汇总 <small>按类别 · 类似 Excel</small></div></div>' +
      '<div class="table-wrap"><table>' +
        '<thead><tr><th>类别</th><th class="num">条目</th><th class="num">数量</th><th class="num">总价值</th><th class="num">占比</th></tr></thead>' +
        '<tbody>' + (rows || '<tr><td colspan="5" class="empty">暂无持有物品</td></tr>') + '</tbody>' +
        '<tfoot><tr class="tfoot"><td>合计</td><td class="num"></td><td class="num"></td><td class="num amount">' + money(total) + '</td><td class="num">100%</td></tr></tfoot>' +
      '</table></div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">现金账单 <small>由流水自动计算 · 不可手动修改</small></div></div>' +
      '<div class="cards cols-3" style="margin-bottom:14px">' +
        '<div class="stat-card accent"><div class="k">现金余额</div><div class="v">' + money(cashBalance()) + '</div><div class="d">期初 ' + money(opening) + ' + 收入 − 支出</div></div>' +
        '<div class="stat-card"><div class="k">总收入</div><div class="v pos">' + money(totalIncome()) + '</div></div>' +
        '<div class="stat-card"><div class="k">总支出</div><div class="v neg">' + money(totalExpense()) + '</div></div>' +
      '</div>' +
      '<div class="field" style="max-width:300px;margin-bottom:14px"><label>期初余额（开始记账时已有的现金，设置一次即可）</label><input type="number" step="0.01" data-fund="openingBalance" value="' + opening + '"></div>' +
      '<div class="table-wrap"><table>' +
        '<thead><tr><th>日期</th><th>说明</th><th class="num">收入</th><th class="num">支出</th><th class="num">余额</th></tr></thead>' +
        '<tbody>' + billRows + '</tbody>' +
      '</table></div>' +
      '<div style="margin-top:10px;font-size:12px;color:#a39d91">在「流水」页新增收入 / 支出，会自动计入这里的现金余额，无法直接改金额。</div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">其他资金账户 <small>存款 / 投资理财 · 手动维护</small></div></div>' +
      '<div class="fund-cards">' +
        '<div class="fund-card"><div class="k">存款</div><input type="number" step="0.01" data-fund="deposit" value="' + state.funds.deposit + '"></div>' +
        '<div class="fund-card"><div class="k">投资理财</div><input type="number" step="0.01" data-fund="investment" value="' + state.funds.investment + '"></div>' +
      '</div>' +
    '</div>';

  c.querySelectorAll('[data-fund]').forEach(el => el.addEventListener('change', function () {
    const key = this.dataset.fund;
    const nv = parseNum(this.value);
    const ov = state.funds[key];
    if (nv === ov) return;
    state.funds[key] = nv;
    if (key !== 'openingBalance') {
      addLog({ date: today(), source: 'fund', kind: 'fund', label: { deposit: '存款', investment: '投资理财' }[key], category: '资金', deltaQty: 0, deltaValue: round2(nv - ov) });
    }
    save(); renderFunds(); renderTopAssets();
  }));
}

/* ============================================================
   页面三：流水
   ============================================================ */
let txType = 'all', txCat = 'all', txSearch = '';

function renderCashflow() {
  const c = $('content');
  const allCats = Array.from(new Set([...state.expenseCategories, ...state.incomeCategories]));
  let txs = state.transactions.slice().sort((a, b) => b.date.localeCompare(a.date));
  if (txType !== 'all') txs = txs.filter(t => t.type === txType);
  if (txCat !== 'all') txs = txs.filter(t => t.category === txCat);
  if (txSearch) txs = txs.filter(t => (t.note + ' ' + t.category).toLowerCase().includes(txSearch.toLowerCase()));

  let inc = 0, exp = 0;
  for (const t of state.transactions) t.type === 'income' ? inc += t.amount : exp += t.amount;
  const profit = inc - exp;

  const rows = txs.map(t => {
    const isInc = t.type === 'income';
    return '<tr>' +
      '<td>' + t.date + '</td>' +
      '<td>' + (isInc ? '<span class="badge income">收入</span>' : '<span class="badge expense">支出</span>') + '</td>' +
      '<td><span class="badge cat">' + esc(t.category) + '</span></td>' +
      '<td class="num amount ' + (isInc ? 'pos' : 'neg') + '">' + (isInc ? '+' : '-') + money(t.amount) + '</td>' +
      '<td>' + esc(t.note || '—') + '</td>' +
      '<td style="white-space:nowrap">' +
        '<button class="btn ghost sm" data-act="tx-edit" data-id="' + t.id + '">编辑</button>' +
        '<button class="btn danger sm" data-act="tx-del" data-id="' + t.id + '">删除</button>' +
      '</td></tr>';
  }).join('');

  c.innerHTML =
    '<div class="cards">' +
      '<div class="stat-card"><div class="k">总收入</div><div class="v pos">' + money(inc) + '</div></div>' +
      '<div class="stat-card"><div class="k">总支出</div><div class="v neg">' + money(exp) + '</div></div>' +
      '<div class="stat-card"><div class="k">利润（结余）</div><div class="v ' + (profit >= 0 ? 'pos' : 'neg') + '">' + money(profit) + '</div></div>' +
      '<div class="stat-card"><div class="k">本月结余</div><div class="v ' + (thisMonthProfit() >= 0 ? 'pos' : 'neg') + '">' + money(thisMonthProfit()) + '</div></div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="toolbar">' +
        '<select id="txType"><option value="all">全部类型</option><option value="income"' + (txType === 'income' ? ' selected' : '') + '>收入</option><option value="expense"' + (txType === 'expense' ? ' selected' : '') + '>支出</option></select>' +
        '<select id="txCat"><option value="all">全部类别</option>' + allCats.map(c => '<option value="' + esc(c) + '"' + (c === txCat ? ' selected' : '') + '>' + esc(c) + '</option>').join('') + '</select>' +
        '<input class="search" id="txSearch" placeholder="搜索备注 / 类别" value="' + esc(txSearch) + '">' +
        '<div class="spacer"></div>' +
        '<button class="btn ghost sm" data-act="manage-tx-cats">管理类别</button>' +
        '<button class="btn gold" data-act="add-tx-expense">＋ 支出</button>' +
        '<button class="btn gold" data-act="add-tx-income">＋ 收入</button>' +
      '</div>' +
      '<div class="table-wrap"><table>' +
        '<thead><tr><th>日期</th><th>类型</th><th>类别</th><th class="num">金额</th><th>备注</th><th>操作</th></tr></thead>' +
        '<tbody>' + (rows || '<tr><td colspan="6" class="empty">暂无流水，点击右上角添加</td></tr>') + '</tbody>' +
      '</table></div>' +
    '</div>';

  $('txType').addEventListener('change', function () { txType = this.value; renderCashflow(); });
  $('txCat').addEventListener('change', function () { txCat = this.value; renderCashflow(); });
  $('txSearch').addEventListener('input', function () { const pos = this.selectionStart; txSearch = this.value; renderCashflow(); const el = $('txSearch'); el.focus(); try { el.setSelectionRange(pos, pos); } catch (e) {} });
}

function openTxModal(id, presetType) {
  const t = id ? state.transactions.find(x => x.id === id) : null;
  const type = t ? t.type : (presetType || 'expense');
  const cats = Array.from(new Set([...state.incomeCategories, ...state.expenseCategories])).map(c => '<option value="' + esc(c) + '"></option>').join('');
  const html =
    '<div class="modal-head"><h3>' + (t ? '编辑流水' : '添加流水') + '</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return saveTx(event,\'' + (t ? t.id : '') + '\')">' +
      '<div class="modal-body"><div class="form-grid">' +
        '<div class="field full"><label>类型</label><div style="display:flex;gap:20px;padding:6px 0">' +
          '<label style="display:flex;gap:6px;align-items:center"><input type="radio" name="type" value="income"' + (type === 'income' ? ' checked' : '') + '>收入</label>' +
          '<label style="display:flex;gap:6px;align-items:center"><input type="radio" name="type" value="expense"' + (type === 'expense' ? ' checked' : '') + '>支出</label>' +
        '</div></div>' +
        '<div class="field"><label>类别</label><input name="category" list="dlTxCats" required value="' + esc(t ? t.category : '') + '"></div>' +
        '<div class="field"><label>金额（元）</label><input name="amount" type="number" step="0.01" min="0" required value="' + (t ? t.amount : '') + '"></div>' +
        '<div class="field full"><label>日期</label><input name="date" type="date" required value="' + (t ? t.date : today()) + '"></div>' +
        '<div class="field full"><label>备注</label><input name="note" value="' + esc(t ? (t.note || '') : '') + '"></div>' +
      '</div><datalist id="dlTxCats">' + cats + '</datalist></div>' +
      '<div class="modal-foot"><button type="button" class="btn ghost" data-act="modal-close">取消</button><button type="submit" class="btn gold">保存</button></div>' +
    '</form>';
  openModal(html);
}
function saveTx(ev, id) {
  ev.preventDefault();
  const f = new FormData(ev.target);
  const type = f.get('type') || 'expense';
  const category = (f.get('category') || '').trim();
  const amount = parseNum(f.get('amount'));
  const date = f.get('date') || today();
  const note = (f.get('note') || '').trim();
  if (!category) { toast('请填写类别'); return false; }
  if (amount <= 0) { toast('金额需大于 0'); return false; }
  const list = type === 'income' ? state.incomeCategories : state.expenseCategories;
  if (!list.includes(category)) list.push(category);

  if (id) {
    const t = state.transactions.find(x => x.id === id);
    if (!t) return false;
    Object.assign(t, { type, category, amount, date, note });
  } else {
    state.transactions.push({ id: uid(), type, category, amount, date, note });
  }
  save(); closeModal(); render(); toast('已保存');
  return false;
}
function deleteTx(id) {
  const t = state.transactions.find(x => x.id === id); if (!t) return;
  if (!confirm('确定删除这条流水？')) return;
  state.transactions = state.transactions.filter(x => x.id !== id);
  save(); render(); toast('已删除');
}

/* ============================================================
   页面四：统计
   ============================================================ */
let statsMode = 'month';
const nowY = new Date().getFullYear();
let statsMonth = today().slice(0, 7);
let statsQuarter = nowY + '-Q' + (Math.floor(new Date().getMonth() / 3) + 1);
let statsYear = String(nowY);

function periodRange(mode, val) {
  if (mode === 'year') return { start: val + '-01-01', end: val + '-12-31', label: val + '年' };
  if (mode === 'month') {
    const y = Number(val.slice(0, 4)), m = Number(val.slice(5, 7));
    return { start: val + '-01', end: val + '-' + String(lastDay(y, m)).padStart(2, '0'), label: y + '年' + m + '月' };
  }
  if (mode === 'quarter') {
    const y = Number(val.slice(0, 4)), q = Number(val.slice(5).replace('Q', ''));
    const sm = (q - 1) * 3 + 1, em = sm + 2;
    return { start: y + '-' + String(sm).padStart(2, '0') + '-01', end: y + '-' + String(em).padStart(2, '0') + '-' + String(lastDay(y, em)).padStart(2, '0'), label: y + '年第' + q + '季度' };
  }
  return { start: '1900-01-01', end: '2100-12-31', label: '' };
}

function availableYears() {
  const s = new Set([String(nowY)]);
  state.transactions.forEach(t => { const y = t.date.slice(0, 4); if (y) s.add(y); });
  state.valueLog.forEach(l => { const y = l.date.slice(0, 4); if (y) s.add(y); });
  state.items.forEach(i => { if (i.year) s.add(String(i.year)); });
  return Array.from(s).sort();
}
function yearSelect(id, val) {
  return '<select id="' + id + '">' + availableYears().map(y => '<option value="' + y + '"' + (y === val ? ' selected' : '') + '>' + y + '年</option>').join('') + '</select>';
}

function renderStats() {
  const c = $('content');
  c.innerHTML =
    '<div class="toolbar">' +
      '<div class="seg">' +
        '<button data-stats-mode="month"' + (statsMode === 'month' ? ' class="active"' : '') + '>按月</button>' +
        '<button data-stats-mode="quarter"' + (statsMode === 'quarter' ? ' class="active"' : '') + '>按季度</button>' +
        '<button data-stats-mode="year"' + (statsMode === 'year' ? ' class="active"' : '') + '>按年</button>' +
      '</div>' +
      '<div id="statsPeriod"></div>' +
      '<div class="spacer"></div>' +
    '</div>' +
    '<div id="statsBody"></div>';
  c.querySelectorAll('[data-stats-mode]').forEach(b => b.addEventListener('click', function () { statsMode = this.dataset.statsMode; renderStats(); }));
  renderStatsPeriod();
  renderStatsBody();
}

function renderStatsPeriod() {
  const el = $('statsPeriod');
  if (statsMode === 'month') {
    el.innerHTML = '<input type="month" id="statsMonthInp" value="' + statsMonth + '" style="border:1px solid var(--line);border-radius:9px;padding:8px 12px;background:#fcfbf8">';
    $('statsMonthInp').addEventListener('change', function () { statsMonth = this.value; renderStatsBody(); });
  } else if (statsMode === 'quarter') {
    el.innerHTML = yearSelect('statsQYear', statsQuarter.slice(0, 4)) +
      '<select id="statsQSel" style="margin-left:8px;border:1px solid var(--line);border-radius:9px;padding:8px 12px;background:#fcfbf8">' +
      [1, 2, 3, 4].map(q => '<option value="Q' + q + '"' + (statsQuarter.endsWith('Q' + q) ? ' selected' : '') + '>第' + q + '季度</option>').join('') + '</select>';
    $('statsQYear').addEventListener('change', function () { statsQuarter = this.value + '-' + $('statsQSel').value; renderStatsBody(); });
    $('statsQSel').addEventListener('change', function () { statsQuarter = $('statsQYear').value + '-' + this.value; renderStatsBody(); });
  } else {
    el.innerHTML = yearSelect('statsYSel', statsYear);
    $('statsYSel').addEventListener('change', function () { statsYear = this.value; renderStatsBody(); });
  }
}

function currentPeriodValue() {
  if (statsMode === 'month') return $('statsMonthInp') ? $('statsMonthInp').value : statsMonth;
  if (statsMode === 'quarter') return $('statsQYear').value + '-' + $('statsQSel').value;
  return $('statsYSel').value;
}

function renderStatsBody() {
  const el = $('statsBody');
  const val = currentPeriodValue();
  const range = periodRange(statsMode, val);

  let inc = 0, exp = 0;
  for (const t of state.transactions) if (t.date >= range.start && t.date <= range.end) t.type === 'income' ? inc += t.amount : exp += t.amount;
  const profit = inc - exp;

  let dItem = 0, dFund = 0, dCash = 0;
  for (const l of state.valueLog) if (l.date >= range.start && l.date <= range.end) l.source === 'item' ? dItem += l.deltaValue : dFund += l.deltaValue;
  for (const t of state.transactions) if (t.date >= range.start && t.date <= range.end) dCash += t.type === 'income' ? t.amount : -t.amount;
  const dTotal = dItem + dFund + dCash;

  const changes = itemChangesIn(range.start, range.end);
  const buckets = statsMode === 'month' ? monthBuckets(val) : statsMode === 'quarter' ? quarterBuckets(val) : yearBuckets(val);
  const agg = aggregateTx(buckets);
  const assets = computeAssetsSeries(buckets);

  el.innerHTML =
    '<div class="cards">' +
      '<div class="stat-card"><div class="k">收入（' + range.label + '）</div><div class="v pos">' + money(inc) + '</div></div>' +
      '<div class="stat-card"><div class="k">支出</div><div class="v neg">' + money(exp) + '</div></div>' +
      '<div class="stat-card"><div class="k">利润（结余）</div><div class="v ' + (profit >= 0 ? 'pos' : 'neg') + '">' + money(profit) + '</div></div>' +
      '<div class="stat-card accent"><div class="k">资产变动</div><div class="v">' + signed(dTotal) + '</div><div class="d">物品 ' + signed(dItem) + ' · 现金 ' + signed(dCash) + ' · 账户 ' + signed(dFund) + '</div></div>' +
    '</div>' +
    '<div class="panel"><div class="panel-head"><div class="panel-title">现金流趋势</div></div>' +
      '<div class="legend"><span><i style="background:' + green + '"></i>收入</span><span><i style="background:' + red + '"></i>支出</span></div>' +
      '<canvas class="chart" id="chartCash"></canvas></div>' +
    '<div class="panel"><div class="panel-head"><div class="panel-title">财产价值变动 <small>累计总资产趋势</small></div></div>' +
      '<div class="legend"><span><i style="background:' + gold + '"></i>总资产</span></div>' +
      '<canvas class="chart" id="chartAssets"></canvas></div>' +
    '<div class="panel"><div class="panel-head"><div class="panel-title">物品变动 <small>本期间 · 多了什么 / 少了什么</small></div></div>' + renderItemChanges(changes) + '</div>';

  drawBars($('chartCash'), buckets.map(b => b.label),
    [{ name: '收入', color: green, data: agg.map(a => a.inc) }, { name: '支出', color: red, data: agg.map(a => a.exp) }]);
  drawLine($('chartAssets'), buckets.map(b => b.label),
    [{ name: '总资产', color: gold, data: assets }]);
}

function itemChangesIn(start, end) {
  const inc = [], dec = [];
  for (const l of state.valueLog) {
    if (l.date < start || l.date > end || l.source !== 'item') continue;
    if ((l.deltaQty || 0) > 0) inc.push(l); else if ((l.deltaQty || 0) < 0) dec.push(l);
  }
  return { inc, dec };
}
function renderItemChanges(changes) {
  const list = (arr, cls, sign) => {
    if (!arr.length) return '<div class="empty">本期间无' + (cls === 'pos' ? '增加' : '减少') + '记录</div>';
    return arr.map(l => '<div class="change-row"><span class="badge cat">' + esc(l.category || '') + '</span><span>' + esc(l.label) + '</span><span class="' + cls + '" style="font-weight:600">' + sign + qty(Math.abs(l.deltaQty)) + '</span><span class="muted">' + l.date + '</span></div>').join('');
  };
  return '<div class="two-col">' +
    '<div><div class="sub-title">增加（多了）</div>' + list(changes.inc, 'pos', '+') + '</div>' +
    '<div><div class="sub-title">减少（少了）</div>' + list(changes.dec, 'neg', '-') + '</div>' +
    '</div>';
}

/* ---------- 分桶与聚合 ---------- */
function monthBuckets(endStr) {
  const ey = Number(endStr.slice(0, 4)), em = Number(endStr.slice(5, 7));
  const arr = [];
  for (let i = 11; i >= 0; i--) {
    const d = new Date(ey, em - 1 - i, 1);
    const y = d.getFullYear(), m = d.getMonth() + 1;
    const key = y + '-' + String(m).padStart(2, '0');
    arr.push({ key, label: y + '/' + String(m).padStart(2, '0'), start: key + '-01', end: key + '-' + String(lastDay(y, m)).padStart(2, '0') });
  }
  return arr;
}
function quarterBuckets(endStr) {
  const ey = Number(endStr.slice(0, 4)), eq = Number(endStr.slice(5).replace('Q', ''));
  const arr = [];
  for (let i = 7; i >= 0; i--) {
    const total = ey * 4 + (eq - 1) - i;
    const yy = Math.floor(total / 4), qq = total % 4 + 1;
    const sm = (qq - 1) * 3 + 1, em = sm + 2;
    arr.push({ key: yy + '-Q' + qq, label: yy + 'Q' + qq, start: yy + '-' + String(sm).padStart(2, '0') + '-01', end: yy + '-' + String(em).padStart(2, '0') + '-' + String(lastDay(yy, em)).padStart(2, '0') });
  }
  return arr;
}
function yearBuckets(endStr) {
  const ey = Number(endStr); const arr = [];
  for (let i = 7; i >= 0; i--) { const y = ey - i; arr.push({ key: String(y), label: String(y), start: y + '-01-01', end: y + '-12-31' }); }
  return arr;
}
function aggregateTx(buckets) {
  return buckets.map(b => {
    let inc = 0, exp = 0;
    for (const t of state.transactions) {
      if (t.date >= b.start && t.date <= b.end) t.type === 'income' ? inc += t.amount : exp += t.amount;
    }
    return { inc, exp };
  });
}
function computeAssetsSeries(buckets) {
  const events = [];
  state.valueLog.forEach(l => events.push({ date: l.date, d: l.deltaValue }));
  state.transactions.forEach(t => events.push({ date: t.date, d: t.type === 'income' ? t.amount : -t.amount }));
  events.sort((a, b) => a.date.localeCompare(b.date));
  let run = state.funds.openingBalance || 0, idx = 0;
  return buckets.map(b => {
    while (idx < events.length && events[idx].date <= b.end) { run += events[idx].d; idx++; }
    return run;
  });
}

/* ---------- 图表 ---------- */
function drawBars(canvas, labels, series) {
  if (!canvas) return;
  const dpr = window.devicePixelRatio || 1;
  const w = canvas.clientWidth || 600, h = canvas.clientHeight || 260;
  canvas.width = w * dpr; canvas.height = h * dpr;
  const ctx = canvas.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, w, h);
  const padL = 52, padR = 12, padT = 14, padB = 28;
  const plotW = w - padL - padR, plotH = h - padT - padB;
  const max = niceMax(Math.max(1, ...series.flatMap(s => s.data)));
  if (!labels.length) { noData(ctx, w, h); return; }

  ctx.font = '11px ' + getComputedStyle(document.body).fontFamily;
  ctx.fillStyle = '#a39d91'; ctx.textAlign = 'right';
  const ticks = 5;
  for (let t = 0; t <= ticks; t++) {
    const v = max * t / ticks;
    const y = padT + plotH - (v / max) * plotH;
    ctx.strokeStyle = t === 0 ? '#d8d3c7' : '#efece4';
    ctx.beginPath(); ctx.moveTo(padL, y); ctx.lineTo(w - padR, y); ctx.stroke();
    ctx.fillText(shortMoney(v), padL - 8, y + 4);
  }
  const n = labels.length, groupW = plotW / n;
  const barW = Math.min(22, groupW * 0.66 / series.length);
  series.forEach((s, si) => {
    ctx.fillStyle = s.color;
    s.data.forEach((v, i) => {
      const x = padL + groupW * i + (groupW - series.length * barW) / 2 + si * barW;
      const bh = (v / max) * plotH;
      ctx.fillRect(x, padT + plotH - bh, barW, bh);
    });
  });
  ctx.fillStyle = '#6c675c'; ctx.textAlign = 'center';
  labels.forEach((lb, i) => ctx.fillText(lb, padL + groupW * i + groupW / 2, h - padB + 16));
}

function drawLine(canvas, labels, series) {
  if (!canvas) return;
  const dpr = window.devicePixelRatio || 1;
  const w = canvas.clientWidth || 600, h = canvas.clientHeight || 260;
  canvas.width = w * dpr; canvas.height = h * dpr;
  const ctx = canvas.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, w, h);
  const padL = 52, padR = 12, padT = 14, padB = 28;
  const plotW = w - padL - padR, plotH = h - padT - padB;
  const max = niceMax(Math.max(1, ...series.flatMap(s => s.data)));
  if (!labels.length) { noData(ctx, w, h); return; }

  ctx.font = '11px ' + getComputedStyle(document.body).fontFamily;
  ctx.fillStyle = '#a39d91'; ctx.textAlign = 'right';
  const ticks = 5;
  for (let t = 0; t <= ticks; t++) {
    const v = max * t / ticks;
    const y = padT + plotH - (v / max) * plotH;
    ctx.strokeStyle = t === 0 ? '#d8d3c7' : '#efece4';
    ctx.beginPath(); ctx.moveTo(padL, y); ctx.lineTo(w - padR, y); ctx.stroke();
    ctx.fillText(shortMoney(v), padL - 8, y + 4);
  }
  const n = labels.length;
  const xAt = i => n <= 1 ? padL + plotW / 2 : padL + plotW * i / (n - 1);
  series.forEach(s => {
    const pts = s.data.map((v, i) => ({ x: xAt(i), y: padT + plotH - (v / max) * plotH }));
    ctx.beginPath(); ctx.moveTo(padL, padT + plotH);
    pts.forEach(p => ctx.lineTo(p.x, p.y));
    ctx.lineTo(pts[pts.length - 1].x, padT + plotH); ctx.closePath();
    ctx.fillStyle = hexToRgba(s.color, 0.08); ctx.fill();
    ctx.beginPath(); pts.forEach((p, i) => i ? ctx.lineTo(p.x, p.y) : ctx.moveTo(p.x, p.y));
    ctx.strokeStyle = s.color; ctx.lineWidth = 2; ctx.lineJoin = 'round'; ctx.stroke();
    ctx.fillStyle = s.color;
    pts.forEach(p => { ctx.beginPath(); ctx.arc(p.x, p.y, 3, 0, Math.PI * 2); ctx.fill(); });
  });
  ctx.fillStyle = '#6c675c'; ctx.textAlign = 'center';
  labels.forEach((lb, i) => ctx.fillText(lb, xAt(i), h - padB + 16));
}
function noData(ctx, w, h) {
  ctx.fillStyle = '#a39d91'; ctx.font = '13px ' + getComputedStyle(document.body).fontFamily; ctx.textAlign = 'center';
  ctx.fillText('暂无数据', w / 2, h / 2);
}

/* ============================================================
   Excel 导入 / 导出
   ============================================================ */
const itemFields = [
  { key: 'name', label: '名称', required: true, syn: ['名称', '物品', '物品名称', '项目', '名', 'name'] },
  { key: 'category', label: '类别', syn: ['类别', '分类', '品类', 'category'] },
  { key: 'quantity', label: '数量', syn: ['数量', '件数', '个数', 'quantity', 'qty'] },
  { key: 'unitValue', label: '单价', syn: ['单价', '价格', '价值', '单价(元)', 'price', 'unit'] },
  { key: 'totalValue', label: '总价值', syn: ['总价值', '总价', '总金额', '合计', 'total'] },
  { key: 'year', label: '获得年份', syn: ['年份', '获得年份', '购入年份', '购买年份', 'year'] },
  { key: 'transferTo', label: '转移对象', syn: ['转移对象', '转移至', '接收人', '转让给', 'transfer'] },
  { key: 'status', label: '状态', syn: ['状态', 'status'] },
  { key: 'note', label: '备注', syn: ['备注', '说明', 'note', 'remark'] }
];
const txFields = [
  { key: 'date', label: '日期', required: true, syn: ['日期', '时间', 'date'] },
  { key: 'type', label: '类型', syn: ['类型', '收支', '收入支出', 'type'] },
  { key: 'category', label: '类别', syn: ['类别', '分类', '品类', 'category'] },
  { key: 'amount', label: '金额', required: true, syn: ['金额', '数额', '金额(元)', 'amount'] },
  { key: 'note', label: '备注', syn: ['备注', '说明', 'note', 'remark'] }
];

function exportExcel() {
  if (typeof XLSX === 'undefined') { toast('未加载 Excel 库（缺少 xlsx.full.min.js）'); return; }
  const items = state.items.map(i => ({
    '名称': i.name, '类别': i.category, '数量': i.quantity, '单价(元)': i.unitValue,
    '总价值(元)': round2(i.quantity * i.unitValue), '获得年份': i.year || '', '转移对象': i.transferTo || '',
    '状态': i.status === 'transferred' ? '已转移' : '持有', '备注': i.note || ''
  }));
  const summary = buildCategorySummary().map(e => ({
    '类别': e.category, '条目': e.count, '数量': e.qty, '总价值(元)': round2(e.value),
    '占比': itemTotalValue() > 0 ? round2(e.value / itemTotalValue() * 100) + '%' : '0%'
  }));
  const accounts = [
    { '项目': '期初余额', '金额(元)': state.funds.openingBalance || 0 },
    { '项目': '现金', '金额(元)': cashBalance() },
    { '项目': '存款', '金额(元)': state.funds.deposit },
    { '项目': '投资理财', '金额(元)': state.funds.investment },
    { '项目': '流动资产合计', '金额(元)': fundTotal() },
    { '项目': '物品总价值', '金额(元)': round2(itemTotalValue()) },
    { '项目': '总资产', '金额(元)': round2(totalAssets()) }
  ];
  const txs = state.transactions.map(t => ({
    '日期': t.date, '类型': t.type === 'income' ? '收入' : '支出', '类别': t.category,
    '金额(元)': t.amount, '备注': t.note || ''
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(items.length ? items : [{ '名称': '' }]), '清单');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary.length ? summary : [{ '类别': '' }]), '资金分类汇总');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(accounts), '资金账户');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(txs.length ? txs : [{ '日期': '' }]), '流水');
  XLSX.writeFile(wb, '财帐明细录_' + today() + '.xlsx');
  toast('已导出 Excel');
}

let importWb = null;
function handleExcelFile(file) {
  if (typeof XLSX === 'undefined') { toast('未加载 Excel 库（缺少 xlsx.full.min.js）'); return; }
  const reader = new FileReader();
  reader.onload = function (e) {
    importWb = XLSX.read(e.target.result, { type: 'array' });
    openImportModal(importWb);
  };
  reader.readAsArrayBuffer(file);
}
function sheetRows(sheetName) {
  if (!importWb || !importWb.Sheets[sheetName]) return null;
  const grid = XLSX.utils.sheet_to_json(importWb.Sheets[sheetName], { header: 1, raw: false, defval: '' });
  if (!grid.length) return { cols: [], rows: [] };
  const cols = grid[0].map((h, i) => ({ name: String(h == null ? '' : h).trim(), idx: i }));
  return { cols, rows: grid.slice(1) };
}
function pickColumn(names, syns) {
  for (const syn of syns) {
    for (const n of names) {
      if (!n) continue;
      const a = n.toLowerCase(), b = syn.toLowerCase();
      if (a === b || a.includes(b) || b.includes(a)) return n;
    }
  }
  return '';
}

function openImportModal(wb) {
  const names = wb.SheetNames;
  const opts = names.map(n => '<option value="' + esc(n) + '">' + esc(n) + '</option>').join('');
  openModal(
    '<div class="modal-head"><h3>导入 Excel</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return doImport(event)">' +
      '<div class="modal-body">' +
        '<div class="import-hint" style="margin-bottom:14px">选择各工作表对应的数据，并核对字段列（已按表头自动识别，可手动调整）。</div>' +
        '<section class="import-sec"><h4>① 物品清单</h4>' +
          '<div class="field" style="margin-bottom:10px"><label>工作表</label><select id="imp-item-sheet">' + opts + '</select></div>' +
          '<div id="imp-item-map"></div></section>' +
        '<section class="import-sec"><h4>② 流水</h4>' +
          '<div class="field" style="margin-bottom:10px"><label>工作表</label><select id="imp-tx-sheet">' + opts + '</select></div>' +
          '<div class="field" style="margin-bottom:10px"><label>默认类型（无「类型」列时使用）</label><select id="imp-tx-default"><option value="expense">支出</option><option value="income">收入</option></select></div>' +
          '<div id="imp-tx-map"></div></section>' +
        '<section class="import-sec"><h4>③ 资金账户</h4>' +
          '<div class="field" style="margin-bottom:10px"><label>工作表</label><select id="imp-fund-sheet">' + opts + '</select></div>' +
          '<div id="imp-fund-map"></div></section>' +
        '<label class="check"><input type="checkbox" name="append" checked> 追加到现有数据（取消勾选则先清空再导入）</label>' +
      '</div>' +
      '<div class="modal-foot"><button type="button" class="btn ghost" data-act="modal-close">取消</button><button type="submit" class="btn gold">导入</button></div>' +
    '</form>', true);
  renderItemMap(); renderTxMap(); renderFundMap();
  $('imp-item-sheet').addEventListener('change', renderItemMap);
  $('imp-tx-sheet').addEventListener('change', renderTxMap);
  $('imp-fund-sheet').addEventListener('change', renderFundMap);
}

function mapHtml(fields, prefix, cols) {
  const auto = {};
  fields.forEach(f => auto[f.key] = pickColumn(cols.map(c => c.name), f.syn));
  return fields.map(f =>
    '<div class="map-row"><label>' + f.label + (f.required ? ' *' : '') + '</label>' +
    '<select id="imp-' + prefix + '-' + f.key + '"><option value="">（不导入）</option>' +
    cols.map(c => '<option value="' + esc(c.name) + '"' + (auto[f.key] === c.name ? ' selected' : '') + '>' + esc(c.name) + '</option>').join('') +
    '</select></div>').join('');
}
function renderItemMap() {
  const r = sheetRows($('imp-item-sheet').value); const cols = r ? r.cols : [];
  $('imp-item-map').innerHTML = mapHtml(itemFields, 'item', cols);
}
function renderTxMap() {
  const r = sheetRows($('imp-tx-sheet').value); const cols = r ? r.cols : [];
  $('imp-tx-map').innerHTML = mapHtml(txFields, 'tx', cols);
}
function renderFundMap() {
  const r = sheetRows($('imp-fund-sheet').value); const cols = r ? r.cols : [];
  const nameCol = pickColumn(cols.map(c => c.name), ['项目', '名称', '项目名称', 'name']);
  const amountCol = pickColumn(cols.map(c => c.name), ['金额', '金额(元)', '数额', 'amount']);
  $('imp-fund-map').innerHTML =
    '<div class="map-row"><label>项目列</label><select id="imp-fund-name"><option value="">（不导入）</option>' +
    cols.map(c => '<option value="' + esc(c.name) + '"' + (nameCol === c.name ? ' selected' : '') + '>' + esc(c.name) + '</option>').join('') + '</select></div>' +
    '<div class="map-row"><label>金额列</label><select id="imp-fund-amount"><option value="">（不导入）</option>' +
    cols.map(c => '<option value="' + esc(c.name) + '"' + (amountCol === c.name ? ' selected' : '') + '>' + esc(c.name) + '</option>').join('') + '</select></div>';
}

function val(id) { const e = $(id); return e ? e.value : ''; }

function doImport(ev) {
  ev.preventDefault();
  const appendEl = ev.target.querySelector('input[name="append"]');
  const append = appendEl ? appendEl.checked : true;

  const itemMap = {}; itemFields.forEach(f => itemMap[f.key] = val('imp-item-' + f.key));
  const items = parseItems(val('imp-item-sheet'), itemMap);

  const txMap = {}; txFields.forEach(f => txMap[f.key] = val('imp-tx-' + f.key));
  const txs = parseTx(val('imp-tx-sheet'), txMap, val('imp-tx-default'));

  const fundRes = parseFund(val('imp-fund-sheet'), { name: val('imp-fund-name'), amount: val('imp-fund-amount') });

  if (!append) {
    state.items = []; state.transactions = []; state.funds = { openingBalance: 0, deposit: 0, investment: 0 }; state.valueLog = [];
  }
  for (const it of items) {
    const item = Object.assign({ id: uid(), createdAt: today() }, it);
    state.items.push(item);
    addLog({ date: today(), source: 'item', kind: item.status === 'transferred' ? 'transfer' : 'add', label: item.name, category: item.category, deltaQty: ownedQty(item), deltaValue: ownedValue(item) });
  }
  for (const t of txs) state.transactions.push(Object.assign({ id: uid() }, t));

  let fundApplied = false;
  if (fundRes && fundRes.changed) {
    if (fundRes.openingBalance != null && fundRes.openingBalance !== state.funds.openingBalance) {
      state.funds.openingBalance = round2(fundRes.openingBalance); fundApplied = true;
    }
    for (const k of ['deposit', 'investment']) {
      if (fundRes[k] != null && fundRes[k] !== state.funds[k]) {
        addLog({ date: today(), source: 'fund', kind: 'fund', label: { deposit: '存款', investment: '投资理财' }[k], category: '资金', deltaQty: 0, deltaValue: round2(fundRes[k] - state.funds[k]) });
        state.funds[k] = round2(fundRes[k]);
        fundApplied = true;
      }
    }
  }
  save(); closeModal(); render(); renderTopAssets();
  toast('导入完成：物品 ' + items.length + ' 条，流水 ' + txs.length + ' 条' + (fundApplied ? '，资金账户已更新' : ''));
  return false;
}

function parseItems(sheetName, map) {
  const r = sheetRows(sheetName); if (!r) return [];
  const idx = {}; r.cols.forEach(c => idx[c.name] = c.idx);
  const out = [];
  for (const row of r.rows) {
    const cell = col => (col && idx[col] != null) ? row[idx[col]] : '';
    const name = String(cell(map.name)).trim();
    if (!name) continue;
    const quantity = parseNum(cell(map.quantity)) || 1;
    let unitValue = parseNum(cell(map.unitValue));
    const totalValue = parseNum(cell(map.totalValue));
    if (!unitValue && totalValue && quantity) unitValue = totalValue / quantity;
    const transferTo = String(cell(map.transferTo)).trim();
    let status = 'owned';
    if (map.status) {
      const s = String(cell(map.status)).trim();
      if (/转|out|transfer|give|已转/i.test(s)) status = 'transferred';
    } else if (transferTo) status = 'transferred';
    const yrRaw = cell(map.year);
    const year = yrRaw === '' ? '' : Math.round(parseNum(yrRaw)) || '';
    const category = String(cell(map.category)).trim() || '其他';
    out.push({ name, category, quantity, unitValue, year, transferTo, status, transferDate: status === 'transferred' ? today() : '', note: String(cell(map.note)).trim() });
    if (!state.itemCategories.includes(category)) state.itemCategories.push(category);
  }
  return out;
}

function parseTx(sheetName, map, defType) {
  const r = sheetRows(sheetName); if (!r) return [];
  const idx = {}; r.cols.forEach(c => idx[c.name] = c.idx);
  const out = [];
  for (const row of r.rows) {
    const cell = col => (col && idx[col] != null) ? row[idx[col]] : '';
    const amount = parseNum(cell(map.amount));
    if (!amount) continue;
    let type;
    if (map.type) { const t = String(cell(map.type)).trim(); type = parseType(t) || defType; }
    else type = defType;
    const date = normDate(cell(map.date)) || today();
    const category = String(cell(map.category)).trim() || '其他';
    out.push({ type, category, amount, date, note: String(cell(map.note)).trim() });
    const list = type === 'income' ? state.incomeCategories : state.expenseCategories;
    if (!list.includes(category)) list.push(category);
  }
  return out;
}
function parseType(v) {
  if (/支出|消费|花费|expense|out|花费/i.test(v) && !/收入|in/i.test(v)) return 'expense';
  if (/收入|入账|income|in|工资|奖金/i.test(v)) return 'income';
  return '';
}

function parseFund(sheetName, map) {
  const r = sheetRows(sheetName); if (!r) return null;
  const idx = {}; r.cols.forEach(c => idx[c.name] = c.idx);
  const out = { openingBalance: null, deposit: null, investment: null, changed: false };
  if (map.name && map.amount) {
    for (const row of r.rows) {
      const nm = String(row[idx[map.name]] == null ? '' : row[idx[map.name]]).trim();
      if (!nm) continue;
      const amt = parseNum(row[idx[map.amount]]);
      if (nm.includes('期初')) out.openingBalance = amt;
      else if (nm.includes('存款') || nm.includes('储蓄')) out.deposit = amt;
      else if (nm.includes('投资') || nm.includes('理财')) out.investment = amt;
      // 「现金 / 流动资产合计 / 物品总价值 / 总资产」为自动计算，导入时忽略
    }
  }
  out.changed = out.openingBalance != null || out.deposit != null || out.investment != null;
  return out;
}

/* ============================================================
   JSON 备份 / 清空
   ============================================================ */
function exportJson() {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = '财帐明细录_备份_' + today() + '.json';
  a.click();
  URL.revokeObjectURL(a.href);
  toast('已导出备份');
}
var importingFromAuth = false;
function handleJsonFile(file) {
  const reader = new FileReader();
  reader.onload = function (e) {
    try {
      const s = JSON.parse(e.target.result);
      const d = defaultState();
      state = Object.assign({}, d, s);
      state.funds = Object.assign({}, d.funds, s.funds || {});
      migrateFunds(state.funds);
      save(); render(); renderTopAssets(); toast('备份已导入');
      if (importingFromAuth) {
        importingFromAuth = false;
        closeModal();
        if (state.account && state.account.username) showApp();
      }
    } catch (err) {
      importingFromAuth = false;
      toast('备份文件格式错误');
    }
  };
  reader.readAsText(file);
}
function clearData() {
  if (!confirm(t('setClearConfirm'))) return;
  const keep = { account: state.account, lang: state.lang, updateUrl: state.updateUrl };
  state = defaultState();
  state.account = keep.account; state.lang = keep.lang; state.updateUrl = keep.updateUrl;
  save(); render(); renderTopAssets(); toast(t('setClearDone'));
}

/* ============================================================
   账户 / 登录 / 设置 / 更新
   ============================================================ */
function applyStaticLang() {
  const navMap = { inventory: 'navInventory', funds: 'navFunds', cashflow: 'navCashflow', stats: 'navStats', settings: 'navSettings' };
  document.querySelectorAll('.nav-item').forEach(b => {
    const k = navMap[b.dataset.page];
    const spans = b.querySelectorAll('span');
    if (k && spans.length >= 2) spans[spans.length - 1].textContent = t(k);
  });
  const coverSub = document.querySelector('.cover-sub');
  const coverBtn = document.querySelector('.cover-btn');
  const coverFoot = document.querySelector('.cover-foot');
  if (coverSub) coverSub.textContent = t('coverSub');
  if (coverBtn) coverBtn.textContent = t('enter');
  if (coverFoot) coverFoot.textContent = t('coverFoot');
}

function showApp() {
  $('app').classList.remove('hidden');
  $('cover').classList.add('fade');
  setTimeout(function () { $('cover').classList.add('hidden'); }, 600);
  navigate(currentPage);
}
function showCover() {
  $('app').classList.add('hidden');
  $('cover').classList.remove('fade', 'hidden');
}
function enterApp() {
  if (!state.account || !state.account.username) openAuthModal('register');
  else if (state.account.remembered) showApp();
  else openAuthModal('login');
}

function openAuthModal(mode) {
  const isLogin = mode === 'login';
  const preUser = isLogin ? (state.account.username || '') : '';
  const logo = '<svg viewBox="0 0 48 48" xmlns="http://www.w3.org/2000/svg"><circle cx="24" cy="24" r="22" fill="#f6f5f1" stroke="#b8b4a8" stroke-width="1.6"/><circle cx="24" cy="24" r="16.5" fill="none" stroke="#d2cfc4" stroke-width="1.2"/><text x="24" y="31" text-anchor="middle" font-family="Georgia, serif" font-size="20" font-weight="600" fill="#56544d">¥</text></svg>';
  const html =
    '<div class="modal-head"><h3>' + t(isLogin ? 'authLoginTitle' : 'authRegisterTitle') + '</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return ' + (isLogin ? 'doLogin' : 'doRegister') + '(event)">' +
      '<div class="modal-body">' +
        '<div class="auth-logo">' + logo + '</div>' +
        '<div class="field" style="margin-bottom:12px"><label>' + t('authUsername') + '</label><input name="username" required value="' + esc(preUser) + '"></div>' +
        (!isLogin ? '<div class="field" style="margin-bottom:12px"><label>' + t('authDisplayName') + '</label><input name="name" placeholder="' + t('authDisplayNamePh') + '"></div>' : '') +
        '<div class="field" style="margin-bottom:12px"><label>' + t('authPassword') + '</label><input name="password" type="password" required></div>' +
        (!isLogin ? '<div class="field" style="margin-bottom:12px"><label>' + t('authConfirm') + '</label><input name="confirm" type="password" required></div>' : '') +
        '<label class="check"><input type="checkbox" name="remember" checked> ' + t('authRemember') + '</label>' +
        '<div style="margin-top:10px;font-size:12px;color:var(--ink-3)">' + t('authHint') + '</div>' +
      '</div>' +
      '<div class="modal-foot"><button type="submit" class="btn gold">' + t(isLogin ? 'authLoginBtn' : 'authRegisterBtn') + '</button></div>' +
      '<div class="auth-switch"><a href="#" data-act="auth-switch" data-to="' + (isLogin ? 'register' : 'login') + '">' + t(isLogin ? 'authNoAccount' : 'authHasAccount') + '</a></div>' +
      '<div class="auth-switch"><a href="#" data-act="auth-import">' + t('authRestore') + '</a></div>' +
    '</form>';
  openModal(html);
}
function doRegister(ev) {
  ev.preventDefault();
  const f = new FormData(ev.target);
  const username = (f.get('username') || '').trim();
  const name = (f.get('name') || '').trim() || username;
  const password = f.get('password') || '';
  const confirm = f.get('confirm') || '';
  const remember = !!f.get('remember');
  if (!username) { toast(t('authEmptyUser')); return false; }
  if (password.length < 4) { toast(t('authPwdShort')); return false; }
  if (password !== confirm) { toast(t('authPwdMismatch')); return false; }
  state.account = { username, name, password: hashPwd(password), remembered: remember };
  save(); closeModal(); showApp(); toast(t('authWelcome') + '，' + name);
  return false;
}
function doLogin(ev) {
  ev.preventDefault();
  const f = new FormData(ev.target);
  const username = (f.get('username') || '').trim();
  const password = f.get('password') || '';
  const remember = !!f.get('remember');
  if (!state.account || state.account.username !== username || state.account.password !== hashPwd(password)) {
    toast(t('authWrong')); return false;
  }
  state.account.remembered = remember;
  save(); closeModal(); showApp(); toast(t('authWelcomeBack') + '，' + state.account.name);
  return false;
}
function doLogout() {
  if (state.account) state.account.remembered = false;
  save(); closeModal(); showCover(); toast(t('authLogoutDone'));
}
function openChangePwdModal() {
  openModal(
    '<div class="modal-head"><h3>' + t('setChangePwd') + '</h3><button class="modal-close" data-act="modal-close">×</button></div>' +
    '<form onsubmit="return doChangePwd(event)">' +
      '<div class="modal-body">' +
        '<div class="field" style="margin-bottom:12px"><label>' + t('authOldPwd') + '</label><input name="old" type="password" required></div>' +
        '<div class="field" style="margin-bottom:12px"><label>' + t('authPassword') + '</label><input name="newpwd" type="password" required></div>' +
        '<div class="field"><label>' + t('authConfirm') + '</label><input name="confirm" type="password" required></div>' +
      '</div>' +
      '<div class="modal-foot"><button type="submit" class="btn gold">' + t('setChangePwdBtn') + '</button></div>' +
    '</form>');
}
function doChangePwd(ev) {
  ev.preventDefault();
  const f = new FormData(ev.target);
  const old = f.get('old') || '', np = f.get('newpwd') || '', cf = f.get('confirm') || '';
  if (hashPwd(old) !== state.account.password) { toast(t('authWrong')); return false; }
  if (np.length < 4) { toast(t('authPwdShort')); return false; }
  if (np !== cf) { toast(t('authPwdMismatch')); return false; }
  state.account.password = hashPwd(np);
  save(); closeModal(); toast(t('authPwdChanged')); return false;
}

/* ---------- 设置页 ---------- */
function renderSettings() {
  const c = $('content');
  const acc = state.account || { username: '', name: '', remembered: true };
  const hasAcc = !!acc.username;

  c.innerHTML =
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">' + t('setAccount') + '</div></div>' +
      '<div class="account-card">' +
        '<div class="account-avatar">' + (hasAcc ? esc((acc.name || acc.username).charAt(0)) : '?') + '</div>' +
        '<div>' +
          '<div style="font-size:16px;font-family:var(--serif)">' + (hasAcc ? esc(acc.name || acc.username) : t('setNoAccount')) + '</div>' +
          '<div style="font-size:12px;color:var(--ink-3)">' + (hasAcc ? '@' + esc(acc.username) + ' · ' + t('authHint') : t('setNoAccountHint')) + '</div>' +
        '</div>' +
      '</div>' +
      '<div class="set-row" style="margin-top:16px">' +
        '<div class="k">' + t('setRemember') + '<small>' + t('setRememberHint') + '</small></div>' +
        '<div class="v"><input type="checkbox" id="setRemember"' + (hasAcc && acc.remembered ? ' checked' : '') + '></div>' +
      '</div>' +
      (hasAcc ?
        '<div class="set-row">' +
          '<div class="k">' + t('setChangePwd') + '<small>' + t('setChangePwdHint') + '</small></div>' +
          '<div class="v"><button class="btn ghost sm" data-act="change-pwd">' + t('setChangePwdBtn') + '</button></div>' +
        '</div>' +
        '<div class="set-row">' +
          '<div class="k">' + t('setLogout') + '<small>' + t('setLogoutHint') + '</small></div>' +
          '<div class="v"><button class="btn ghost sm" data-act="logout">' + t('setLogoutBtn') + '</button></div>' +
        '</div>' : '') +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">' + t('setLanguage') + '</div></div>' +
      '<div class="set-row">' +
        '<div class="k">' + t('setLangLabel') + '</div>' +
        '<div class="v"><div class="seg"><button data-lang="zh"' + (state.lang === 'zh' ? ' class="active"' : '') + '>中文</button><button data-lang="en"' + (state.lang === 'en' ? ' class="active"' : '') + '>English</button></div></div>' +
      '</div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">' + t('setData') + '</div></div>' +
      '<div class="set-row"><div class="k">' + t('setImportExcel') + '<small>' + t('setImportExcelHint') + '</small></div><div class="v"><button class="btn ghost sm" data-act="import-excel">' + t('setImportBtn') + '</button></div></div>' +
      '<div class="set-row"><div class="k">' + t('setExportExcel') + '<small>' + t('setExportExcelHint') + '</small></div><div class="v"><button class="btn ghost sm" data-act="export-excel">' + t('setExportBtn') + '</button></div></div>' +
      '<div class="set-row"><div class="k">' + t('setImportJson') + '<small>' + t('setImportJsonHint') + '</small></div><div class="v"><button class="btn ghost sm" data-act="import-json">' + t('setImportBtn') + '</button></div></div>' +
      '<div class="set-row"><div class="k">' + t('setExportJson') + '<small>' + t('setExportJsonHint') + '</small></div><div class="v"><button class="btn ghost sm" data-act="export-json">' + t('setExportBtn') + '</button></div></div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title">' + t('setUpdate') + '</div></div>' +
      '<div style="font-size:12px;color:var(--ink-3);margin-bottom:12px">' + t('setUpdateHint') + '</div>' +
      '<div class="set-row">' +
        '<div class="k">' + t('setUpdateUrl') + '<small>' + t('setUpdateUrlHint') + '</small></div>' +
        '<div class="v"><input type="text" id="setUpdateUrl" placeholder="https://..." value="' + esc(state.updateUrl || '') + '"></div>' +
      '</div>' +
      '<div class="set-row">' +
        '<div class="k">' + t('setCurrentVersion') + '</div>' +
        '<div class="v"><span class="badge cat">v' + currentVersion() + '</span></div>' +
      '</div>' +
      '<div class="set-row">' +
        '<div class="k"></div>' +
        '<div class="v" style="gap:8px"><button class="btn gold sm" data-act="check-update">' + t('setCheckUpdate') + '</button><button class="btn ghost sm" data-act="restore-default">' + t('setRestoreDefault') + '</button></div>' +
      '</div>' +
    '</div>' +
    '<div class="panel">' +
      '<div class="panel-head"><div class="panel-title" style="color:var(--red)">' + t('setClear') + '</div></div>' +
      '<div style="font-size:12px;color:var(--ink-3);margin-bottom:12px">' + t('setClearHint') + '</div>' +
      '<div class="set-row"><div class="k"></div><div class="v"><button class="btn danger" data-act="clear-data">' + t('setClearBtn') + '</button></div></div>' +
    '</div>';

  c.querySelectorAll('[data-lang]').forEach(b => b.addEventListener('click', function () {
    if (state.lang === this.dataset.lang) return;
    state.lang = this.dataset.lang; save(); navigate('settings');
  }));
  const rem = $('setRemember');
  if (rem) rem.addEventListener('change', function () {
    if (!state.account || !state.account.username) { toast(t('setNoAccount')); renderSettings(); return; }
    state.account.remembered = this.checked; save();
  });
  const upd = $('setUpdateUrl');
  if (upd) upd.addEventListener('change', function () { state.updateUrl = this.value.trim(); save(); });
}

/* ---------- 更新 ---------- */
function checkUpdate() {
  const base = (state.updateUrl || '').trim().replace(/\/+$/, '');
  if (!base) { toast(t('setUpdateNoUrl')); return; }
  toast(t('setUpdateChecking'));
  fetch(base + '/version.json')
    .then(function (r) { return r.json(); })
    .then(function (v) {
      if (!v || !v.version || !v.files) throw new Error('bad manifest');
      if (v.version === currentVersion()) { toast(t('setUpdateLatest')); return; }
      return Promise.all([
        fetch(base + '/' + v.files.app).then(function (r) { return r.text(); }),
        fetch(base + '/' + v.files.style).then(function (r) { return r.text(); })
      ]).then(function (pair) {
        localStorage.setItem(UPDATE_KEY, JSON.stringify({ version: v.version, notes: v.notes || '', app: pair[0], style: pair[1], updatedAt: today() }));
        toast(t('setUpdateDone') + ' v' + v.version);
        setTimeout(function () { location.reload(); }, 1200);
      });
    })
    .catch(function () { toast(t('setUpdateFail')); });
}
function restoreDefaultUpdate() {
  if (!confirm(t('setRestoreConfirm'))) return;
  localStorage.removeItem(UPDATE_KEY);
  toast(t('setRestoreDone'));
  setTimeout(function () { location.reload(); }, 900);
}

/* ============================================================
   模态框 / 提示
   ============================================================ */
function openModal(html, wide) {
  $('modalRoot').innerHTML = '<div class="modal-overlay" data-act="modal-backdrop"><div class="modal' + (wide ? ' wide' : '') + '">' + html + '</div></div>';
}
function closeModal() { $('modalRoot').innerHTML = ''; }
let toastTimer;
function toast(msg) {
  const t = $('toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.remove('show'); }, 2400);
}

/* ============================================================
   全局事件
   ============================================================ */
document.addEventListener('click', function (e) {
  const b = e.target.closest('[data-act],[data-del-cat],[data-del-exp],[data-del-inc],[data-stats-mode]');
  if (!b) return;

  if (b.dataset.delCat != null) { state.itemCategories.splice(Number(b.dataset.delCat), 1); save(); openItemCatModal(); renderInventory(); return; }
  if (b.dataset.delExp != null) { state.expenseCategories.splice(Number(b.dataset.delExp), 1); save(); openTxCatModal(); renderCashflow(); return; }
  if (b.dataset.delInc != null) { state.incomeCategories.splice(Number(b.dataset.delInc), 1); save(); openTxCatModal(); renderCashflow(); return; }

  const act = b.dataset.act;
  if (act === 'modal-backdrop') { if (e.target === b) closeModal(); return; }
  if (act === 'modal-close') { closeModal(); return; }

  switch (act) {
    case 'add-item': openItemModal(); break;
    case 'manage-cats': openItemCatModal(); break;
    case 'item-edit': openItemModal(b.dataset.id); break;
    case 'item-del': deleteItem(b.dataset.id); break;
    case 'item-transfer': openTransferModal(b.dataset.id); break;
    case 'item-restore': restoreItem(b.dataset.id); break;
    case 'view-photo': viewPhoto(b.dataset.id); break;
    case 'add-tx-income': openTxModal(null, 'income'); break;
    case 'add-tx-expense': openTxModal(null, 'expense'); break;
    case 'manage-tx-cats': openTxCatModal(); break;
    case 'tx-edit': openTxModal(b.dataset.id); break;
    case 'tx-del': deleteTx(b.dataset.id); break;
    case 'import-excel': $('fileExcel').click(); break;
    case 'import-json': $('fileJson').click(); break;
    case 'export-excel': exportExcel(); break;
    case 'export-json': exportJson(); break;
    case 'clear-data': clearData(); break;
    case 'check-update': checkUpdate(); break;
    case 'restore-default': restoreDefaultUpdate(); break;
    case 'logout': doLogout(); break;
    case 'change-pwd': openChangePwdModal(); break;
    case 'auth-switch': openAuthModal(b.dataset.to); break;
    case 'auth-import': importingFromAuth = true; $('fileJson').click(); break;
  }
});

/* ---------- 启动 ---------- */
$('btnEnter').addEventListener('click', enterApp);
document.querySelectorAll('.nav-item').forEach(b => b.addEventListener('click', function () { navigate(b.dataset.page); }));
$('fileExcel').addEventListener('change', function () { if (this.files[0]) handleExcelFile(this.files[0]); this.value = ''; });
$('fileJson').addEventListener('change', function () { if (this.files[0]) handleJsonFile(this.files[0]); this.value = ''; });

applyStaticLang();
navigate('inventory');
if (state.account && state.account.username && state.account.remembered) showApp();
