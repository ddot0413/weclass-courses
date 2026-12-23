/**
 * WeClass 課程後台（Google Apps Script，綁定在「WeClass 課程資料庫」試算表）
 *
 * 功能
 *  1. 試算表上方選單「WeClass 課程後台」→「開啟課程後台」：在試算表裡打開後台介面（Admin.html）。
 *     只有能編輯這份試算表的 Google 帳號才打得開，所以「誰能管理課程」= 試算表的共用設定。
 *  2. 部署成「網頁應用程式」後，網址會回傳所有「上架」課程的 JSON，課程網站讀這個網址顯示課程。
 *  3. 後台上傳的照片存到雲端硬碟「WeClass 課程照片」資料夾，並設成知道連結的人可檢視，網站才能顯示。
 *
 * 資料表
 *  「方案」：一列一個課程方案。「網址代稱」是課程頁網址的英文名稱（例如 little-astronomer → weclass.tw/courses/little-astronomer/），上線後不要再改。學習成果一行一項「標題｜說明」；課程表一行一天「第 1 天｜09:00 單元一；10:40 單元二」；課程需求一行一項。
 *  「分齡」填 低年級、中年級、高年級（可多個，用頓號分隔），決定方案出現在網站「系統分齡課程包」的哪一格。
 *  「單元」：一列一個單元，用「方案編號」對應到方案（空白＝還沒放進主題，網站暫不顯示），「排序」決定單元順序。標籤用頓號「、」分隔。
 */

const SHEET_PACKS = '方案';
const SHEET_UNITS = '單元';
const PHOTO_FOLDER = 'WeClass 課程照片';
const CACHE_KEY = 'courses-json';
const WORLD_KEYS = ['sci', 'eng', 'tech', 'art'];

const PACK_HEAD = ['方案編號', '上架', '排序', '方案名稱', '類型', '適合年級', '方案介紹', '封面照片', '學習成果', '課程表', '課程需求', '網址代稱', '分齡'];
const UNIT_HEAD = ['方案編號', '排序', '單元名稱', '上課時間', '單元說明', '科學知識', '技能訓練', '科學標籤', '工程標籤', '科技標籤', '藝術標籤', '單元照片', '分齡'];

/* ── 選單 ─────────────────────────────────────────── */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('WeClass 課程後台')
    .addItem('開啟課程後台', 'openAdmin')
    .addSeparator()
    .addItem('初始化資料表（第一次使用）', 'setup')
    .addToUi();
}

function openAdmin() {
  const html = HtmlService.createHtmlOutputFromFile('Admin').setWidth(1400).setHeight(900);
  SpreadsheetApp.getUi().showModalDialog(html, 'WeClass 課程後台');
}

/* ── 第一次使用：建立「方案」「單元」兩個分頁並放入現有 11 個方案 ── */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const seed = SEED_DATA;
  let units = ss.getSheetByName(SHEET_UNITS);
  if (!units) {
    const first = ss.getSheets()[0];
    if (first && String(first.getRange(1, 1).getValue()) === '方案編號' && String(first.getRange(1, 3).getValue()) === '單元名稱') {
      first.setName(SHEET_UNITS); units = first;          // 試算表本來就有單元資料（由 CSV 匯入）
    } else {
      units = ss.insertSheet(SHEET_UNITS);
      writeTable_(units, seed.units);
    }
  }
  let packs = ss.getSheetByName(SHEET_PACKS);
  if (!packs) { packs = ss.insertSheet(SHEET_PACKS, 0); writeTable_(packs, seed.packs); }
  styleSheet_(packs, [90, 50, 50, 170, 60, 90, 320, 200, 320, 320, 320, 180, 140]);
  styleSheet_(units, [90, 50, 170, 110, 300, 220, 220, 200, 200, 200, 200, 200, 140]);
  ss.getSheets().forEach(sh => { if (sh.getName() !== SHEET_PACKS && sh.getName() !== SHEET_UNITS && sh.getLastRow() === 0) ss.deleteSheet(sh); });
  CacheService.getScriptCache().remove(CACHE_KEY);
  SpreadsheetApp.getUi().alert('完成！之後從上方選單「WeClass 課程後台 › 開啟課程後台」管理課程。');
}

function writeTable_(sh, rows) {
  sh.clear();
  sh.getRange(1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows.map(r => r.map(v => v === null || v === undefined ? '' : String(v))));
}
function styleSheet_(sh, widths) {
  sh.setFrozenRows(1);
  const lastCol = Math.max(sh.getLastColumn(), widths.length);
  sh.getRange(1, 1, 1, lastCol).setFontWeight('bold').setBackground('#E1F6F4').setFontColor('#1D4C58');
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, lastCol).setVerticalAlignment('top').setWrap(true);
}

/* ── 讀取：把兩個分頁轉成網站用的資料格式 ── */
function readCourses_(includeHidden) {
  const ss = SpreadsheetApp.getActive();
  const packSh = ss.getSheetByName(SHEET_PACKS), unitSh = ss.getSheetByName(SHEET_UNITS);
  if (!packSh || !unitSh) throw new Error('找不到「方案」或「單元」分頁，請先執行「初始化資料表」。');
  const packs = packSh.getDataRange().getDisplayValues().slice(1).filter(r => r[0]);
  const units = unitSh.getDataRange().getDisplayValues().slice(1).filter(r => r[0] && r[2]);
  const LV = ['低年級', '中年級', '高年級'];
  const lines = s => String(s || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean);
  const tags = s => String(s || '').split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  return packs
    .map(r => ({
      id: r[0].trim().toLowerCase(),
      published: r[1].trim() !== '否',
      order: Number(r[2]) || 999,
      title: r[3], type: r[4] === '進階' ? '進階' : '初階', grades: r[5], desc: r[6], intro_image: r[7],
      outcomes: lines(r[8]).map(l => { const [title, ...d] = l.split('｜'); return { title: title.trim(), desc: d.join('｜').trim() }; }),
      schedule: lines(r[9]).map(l => { const [day, ...d] = l.split('｜'); return { day: day.trim(), items: d.join('｜').split('；').map(x => x.trim()).filter(Boolean) }; }),
      requirements: lines(r[10]),
      levels: tags(r[12]).filter(x => LV.includes(x)),
      slug: String(r[11] || '').trim().toLowerCase().replace(/[^a-z0-9-]+/g, '-').replace(/^-|-$/g, ''),
      units: units.filter(u => u[0].trim().toLowerCase() === r[0].trim().toLowerCase())
        .sort((a, b) => (Number(a[1]) || 0) - (Number(b[1]) || 0))
        .map((u, i) => ({
          id: r[0].trim().toLowerCase() + 'u' + (i + 1), title: u[2], duration: u[3] || '90分鐘', desc: u[4], sci_desc: u[5], skill_desc: u[6],
          sci: tags(u[7]), eng: tags(u[8]), tech: tags(u[9]), art: tags(u[10]), img: u[11], levels: tags(u[12]).filter(x => LV.includes(x))
        }))
    }))
    .filter(p => includeHidden || (p.published && p.units.length))
    .sort((a, b) => a.order - b.order);
}

/* 還沒放進主題的單元（方案編號空白或對不到方案） */
function readLoose_() {
  const ss = SpreadsheetApp.getActive();
  const packSh = ss.getSheetByName(SHEET_PACKS), unitSh = ss.getSheetByName(SHEET_UNITS);
  const ids = new Set(packSh.getDataRange().getDisplayValues().slice(1).map(r => r[0].trim().toLowerCase()).filter(Boolean));
  const tags = s => String(s || '').split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  return unitSh.getDataRange().getDisplayValues().slice(1).filter(u => u[2] && !ids.has(String(u[0]).trim().toLowerCase()))
    .map(u => ({ title: u[2], duration: u[3] || '90分鐘', desc: u[4], sci_desc: u[5], skill_desc: u[6], sci: tags(u[7]), eng: tags(u[8]), tech: tags(u[9]), art: tags(u[10]), img: u[11], levels: tags(u[12]) }));
}

/* 單元總表（課綱單元課程包用）與分齡課表（系統分齡課程包用）：直接在試算表編輯 */
const SHEET_CATALOG = '單元總表', SHEET_PLAN = '分齡課表';
const CATALOG_HEAD = ['單元名稱', '課綱原理', '原理順序', '難易度', '建議課時', '適合年齡', '單元說明', '科學', '工程', '科技', '藝術', '對應課程方案單元', '單元照片'];
const PLAN_HEAD = ['學期', '順序', '一年級', '二年級', '三年級', '四年級', '五年級', '六年級'];
function readCurric_() {
  const ss = SpreadsheetApp.getActive(), cs = ss.getSheetByName(SHEET_CATALOG), ps = ss.getSheetByName(SHEET_PLAN);
  if (!cs) return null;
  const tags = s => String(s || '').split(/[、,，]/).map(x => x.trim()).filter(Boolean);
  const cv = cs.getDataRange().getDisplayValues(), ci = cv[0].map(h => String(h).trim()).indexOf('單元照片');
  const catalog = cv.slice(1).filter(r => String(r[0]).trim()).map(r => ({
    name: r[0].trim(), principle: r[1].trim(), order: Number(r[2]) || 0, level: /智慧/.test(r[3]) ? 6 : (Number(r[3]) || 0), mins: parseInt(r[4], 10) || 0, age: r[5].trim(),
    desc: r[6], sci: tags(r[7]), eng: tags(r[8]), tech: tags(r[9]), art: tags(r[10]), link: String(r[11] || '').trim(), img: ci >= 0 ? String(r[ci] || '').trim() : ''
  }));
  const plan = {};
  if (ps) {
    let term = '上';
    ps.getDataRange().getDisplayValues().slice(1).forEach(r => {
      if (String(r[0]).includes('下')) term = '下'; else if (String(r[0]).includes('上')) term = '上';
      if (!(Number(r[1]) >= 1)) return;
      for (let g = 1; g <= 6; g++) { const k = g + term, n = String(r[1 + g] || '').trim(); plan[k] = plan[k] || []; if (n && plan[k].indexOf(n) < 0) plan[k].push(n); }
    });
  }
  return { catalog, plan };
}

/* 後台「課綱順序」：讀單元總表、存回原理分類與原理順序 */
function getCurric() { const c = readCurric_(); if (!c) throw new Error('找不到「單元總表」分頁，請先執行一次「套用選課指南回饋_20261105」。'); return getPlan().catalog; }
function saveCurric(rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CATALOG); if (!sh) throw new Error('找不到「單元總表」分頁');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const v = sh.getDataRange().getValues(), head = v[0].map(String), cn = head.indexOf('單元名稱'), cp = head.indexOf('課綱原理'), co = head.indexOf('原理順序');
    const map = {}; (rows || []).forEach(r => { map[String(r.name).trim()] = r; });
    let n = 0;
    for (let i = 1; i < v.length; i++) { const r = map[String(v[i][cn]).trim()]; if (!r) continue; v[i][cp] = r.principle || ''; v[i][co] = r.order || ''; n++; }
    sh.getRange(1, 1, v.length, head.length).setValues(v);
    CacheService.getScriptCache().remove(CACHE_KEY);
    return { ok: true, n: n };
  } finally { lock.releaseLock(); }
}

/* 後台「分齡課表」：讀寫試算表「分齡課表」分頁（1~6 年級 × 上下學期，各一份由淺到深的單元清單，不分週次） */
function linkedPhotos_() {   // 單元總表「對應課程方案單元」→ 主題課程單元的照片
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_UNITS), m = {};
  if (sh) sh.getDataRange().getDisplayValues().slice(1).forEach(u => { if (!u[2] || !u[11]) return; const t = String(u[2]).trim();
    m[String(u[0]).trim().toUpperCase() + '｜' + t] = u[11]; if (!m['名稱｜' + t]) m['名稱｜' + t] = u[11]; });   // 也用單元名稱對：主題課程、單元課程傳過的照片不用再傳一次
  return m;
}
function getPlan() {
  const c = readCurric_() || { catalog: [], plan: {} }, lp = linkedPhotos_();
  const key = l => { const p = String(l || '').split('｜'); return p.length > 1 ? p[0].trim().toUpperCase() + '｜' + p.slice(1).join('｜').trim() : ''; };
  return { plan: c.plan || {}, catalog: (c.catalog || []).map(x => Object.assign({}, x, { linkImg: lp[key(x.link)] || lp['名稱｜' + x.name] || '' })) };
}
function savePlan(plan) {
  if (!plan || typeof plan !== 'object') throw new Error('資料格式不正確');
  const ss = SpreadsheetApp.getActive();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let sh = ss.getSheetByName(SHEET_PLAN), created = false;
    const label = { '上': '上學期（Level One）', '下': '下學期（Level Two）' };
    if (sh) {   // 沿用試算表原本的學期名稱
      sh.getDataRange().getDisplayValues().slice(1).forEach(r => { const s = String(r[0]).trim(); if (s.includes('上')) label['上'] = s; else if (s.includes('下')) label['下'] = s; });
    } else { sh = ss.insertSheet(SHEET_PLAN); created = true; }
    const list = k => { const out = []; (plan[k] || []).forEach(n => { n = String(n || '').trim(); if (n && out.indexOf(n) < 0) out.push(n); }); return out; };
    const rows = [PLAN_HEAD];
    ['上', '下'].forEach(t => {
      const cols = []; for (let g = 1; g <= 6; g++) cols.push(list(g + t));
      const n = Math.max(1, ...cols.map(a => a.length));
      for (let i = 0; i < n; i++) rows.push([i === 0 ? label[t] : '', i + 1].concat(cols.map(a => a[i] || '')));
    });
    sh.clearContents();
    sh.getRange(1, 1, rows.length, PLAN_HEAD.length).setValues(rows);
    if (created) {
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, PLAN_HEAD.length).setFontWeight('bold').setBackground('#1D4C58').setFontColor('#ffffff');
      [140, 50, 150, 150, 150, 150, 150, 150].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    }
    CacheService.getScriptCache().remove(CACHE_KEY);
    return { ok: true, filled: rows.slice(1).reduce((a, r) => a + r.slice(2).filter(Boolean).length, 0) };
  } finally { lock.releaseLock(); }
}

/* 後台：在「課綱順序」「分齡課表」點開單元，編輯單元總表的一列（orig 空白＝新增）；改名時分齡課表裡的名稱一起改 */
function saveCatalogUnit(orig, u) {
  if (!u || !String(u.name || '').trim()) throw new Error('請填單元名稱');
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SHEET_CATALOG); if (!sh) throw new Error('找不到「單元總表」分頁');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).trim());
    CATALOG_HEAD.forEach(h => { if (head.indexOf(h) < 0) { sh.getRange(1, head.length + 1).setValue(h).setFontWeight('bold'); head.push(h); } });
    const col = h => head.indexOf(h), name = String(u.name).trim(), from = String(orig || '').trim();
    const names = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => String(r[0]).trim()) : [];
    let row = from ? names.indexOf(from) : -1;
    if (from && row < 0) throw new Error('單元總表找不到「' + from + '」，可能被別人改名了，請重新開啟後台');
    if (name !== from && names.indexOf(name) >= 0) throw new Error('單元總表已經有「' + name + '」了，換個名稱');
    const r = row >= 0 ? sh.getRange(row + 2, 1, 1, head.length).getValues()[0] : Array(head.length).fill('');
    const join = a => (Array.isArray(a) ? a : String(a || '').split(/[、,，]/)).map(x => String(x).trim()).filter(Boolean).join('、');
    const lv = Number(u.level) || 0;
    const put = { '單元名稱': name, '課綱原理': String(u.principle || '').trim(), '難易度': lv === 6 ? '智慧機械' : (lv || ''), '建議課時': Number(u.mins) || '',
      '適合年齡': String(u.age || '').trim(), '單元說明': String(u.desc || ''), '科學': join(u.sci), '工程': join(u.eng), '科技': join(u.tech), '藝術': join(u.art),
      '對應課程方案單元': String(u.link || '').trim(), '單元照片': String(u.img || '').trim() };
    if (u.order !== undefined) put['原理順序'] = Number(u.order) || '';
    if (!put['課綱原理']) put['原理順序'] = '';
    Object.keys(put).forEach(h => { r[col(h)] = put[h]; });
    if (row >= 0) sh.getRange(row + 2, 1, 1, head.length).setValues([r]); else sh.appendRow(r);
    if (from && name !== from) {   // 改名：分齡課表裡的舊名稱一起換掉
      const ps = ss.getSheetByName(SHEET_PLAN);
      if (ps && ps.getLastRow() > 1) { const rg = ps.getRange(2, 3, ps.getLastRow() - 1, 6), v = rg.getValues(); let hit = false;
        v.forEach(x => x.forEach((c, i) => { if (String(c).trim() === from) { x[i] = name; hit = true; } })); if (hit) rg.setValues(v); }
    }
    CacheService.getScriptCache().remove(CACHE_KEY);
    return getPlan().catalog.filter(x => x.name === name)[0];
  } finally { lock.releaseLock(); }
}

/* 後台：單元總表的單元照片（沒有放進主題課程的單元也能有照片），上傳後立即寫回「單元照片」欄 */
function saveCatalogPhoto(name, url) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CATALOG); if (!sh) throw new Error('找不到「單元總表」分頁');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).trim());
    let ci = head.indexOf('單元照片');
    if (ci < 0) { ci = head.length; sh.getRange(1, ci + 1).setValue('單元照片').setFontWeight('bold'); }
    const names = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => String(r[0]).trim());
    const row = names.indexOf(String(name).trim()); if (row < 1) throw new Error('單元總表找不到「' + name + '」');
    sh.getRange(row + 1, ci + 1).setValue(url || '');
    CacheService.getScriptCache().remove(CACHE_KEY);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* 後台讀資料（google.script.run 呼叫） */
function getCourses() { return { courses: readCourses_(true), loose: readLoose_() }; }

/* 後台按「發布到網站」：整份覆寫兩個分頁 */
function saveCourses(courses, loose) {
  if (!Array.isArray(courses)) throw new Error('資料格式不正確');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const join = a => (a || []).join('、');
    const packRows = [PACK_HEAD], unitRows = [UNIT_HEAD];
    courses.forEach((p, pi) => {
      const id = String(p.id || ('p' + (pi + 1))).toUpperCase();
      packRows.push([id, p.published === false ? '否' : '是', pi + 1, p.title || '', p.type || '初階', p.grades || '', p.desc || '', p.intro_image || '',
        (p.outcomes || []).map(o => o.title + '｜' + o.desc).join('\n'),
        (p.schedule || []).map(d => d.day + '｜' + (d.items || []).join('；')).join('\n'),
        (p.requirements || []).join('\n'), p.slug || '', join(p.levels)]);
      (p.units || []).forEach((u, ui) => unitRows.push([id, ui + 1, u.title || '', u.duration || '90分鐘', u.desc || '', u.sci_desc || '', u.skill_desc || '',
        join(u.sci), join(u.eng), join(u.tech), join(u.art), u.img || '', join(u.levels)]));
    });
    (loose || []).forEach((u, ui) => { if (u.title) unitRows.push(['', ui + 1, u.title, u.duration || '90分鐘', u.desc || '', u.sci_desc || '', u.skill_desc || '',
      join(u.sci), join(u.eng), join(u.tech), join(u.art), u.img || '', join(u.levels)]); });
    writeTable_(ss.getSheetByName(SHEET_PACKS), packRows);
    writeTable_(ss.getSheetByName(SHEET_UNITS), unitRows);
    styleSheet_(ss.getSheetByName(SHEET_PACKS), []);
    styleSheet_(ss.getSheetByName(SHEET_UNITS), []);
    CacheService.getScriptCache().remove(CACHE_KEY);
    return { ok: true, packs: packRows.length - 1, units: unitRows.length - 1, loose: (loose || []).filter(u => u.title).length, at: new Date().toISOString() };
  } finally { lock.releaseLock(); }
}

/* 後台上傳照片：存到雲端硬碟，回傳網站可用的圖片網址 */
function uploadPhoto(dataUrl, name) {
  const m = String(dataUrl).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) throw new Error('只能上傳圖片檔');
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER);
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name || ('photo-' + Date.now())));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
}

/* ── 網站讀資料：部署成網頁應用程式後的網址 ── */
function doGet() {
  const cache = CacheService.getScriptCache();
  let json = cache.get(CACHE_KEY);
  if (!json) {
    const courses = readCourses_(false).map(p => { const c = Object.assign({}, p); delete c.published; delete c.order; return c; });
    const cur = readCurric_() || {};
    const lp = linkedPhotos_(), catalog = (cur.catalog || []).map(c => c.img || c.link ? c : Object.assign({}, c, { img: lp['名稱｜' + c.name] || '' }));   // 沒對應主題課程的單元：用同名的單元課程照片
    json = JSON.stringify({ updated: new Date().toISOString(), courses: courses, catalog: catalog, plan: cur.plan || {} });
    if (json.length < 95000) cache.put(CACHE_KEY, json, 300);   // 快取 5 分鐘；後台發布時會清掉
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* 第一次初始化用的現有課程資料（初始化完成後不會再用到） */
const SEED_DATA = {"packs": [["方案編號", "上架", "排序", "方案名稱", "類型", "適合年級", "方案介紹", "封面照片", "學習成果", "課程表", "課程需求", "網址代稱", "分齡"], ["P1", "是", 1, "STEAM小小發明家", "初階", "1~3年級", "引導孩子從做中學，體驗科學實驗與創客實作，培養基礎邏輯與手眼協調能力。", "u-p1-5.jpg", "", "第 1 天｜09:00 3D列印筆:藝術作品；10:40 3D列印筆:藝術作品\n第 2 天｜09:00 彈珠平衡迷宮；10:40 彈珠平衡迷宮\n第 3 天｜09:00 熱縮磁力釣魚；10:40 熱縮磁力釣魚\n第 4 天｜09:00 氫氣鞭炮；10:40 震盪緩降機\n第 5 天｜09:00 聲音顯示器；10:40 聲音顯示器", "", "steam-little-inventor", "低年級"], ["P2", "是", 2, "STEAM創意實驗室", "初階", "1~3年級", "結合藝術創作與科學實驗，讓孩子在色彩與機構中探索神奇的物理化學變化。", "c-p2.jpg", "", "第 1 天｜09:00 3D列印筆:藝術作品；10:40 3D列印筆:藝術作品\n第 2 天｜09:00 神奇平衡鳥 / 蝕刻鑰匙圈；10:40 神奇平衡鳥 / 蝕刻鑰匙圈\n第 3 天｜09:00 歡樂剪叉懶人爪；10:40 歡樂剪叉懶人爪\n第 4 天｜09:00 銅箔發光卡片；10:40 銅箔發光卡片\n第 5 天｜09:00 水晶寶寶小夜燈；10:40 水晶寶寶小夜燈", "", "steam-creative-lab", "低年級"], ["P3", "是", 3, "STEAM遊樂場", "初階", "1~6年級", "STEAM遊樂場開張囉！孩子們將用雙手創造出獨一無二的遊戲機，並學習作品中的物理、工程、電學知識。", "u-p3-1.jpg", "", "第 1 天｜09:00 寶石越嶺；10:40 寶石越嶺\n第 2 天｜09:00 電流急急棒；10:40 電流急急棒\n第 3 天｜09:00 轉圈圈畫圖機；10:40 電動混色戰鬥陀螺\n第 4 天｜09:00 電控螺旋迷宮；10:40 電控螺旋迷宮\n第 5 天｜09:00 電控螺旋迷宮；10:40 電控螺旋迷宮", "", "steam-playground", "低年級、中年級、高年級"], ["P4", "是", 4, "機器人運動會", "初階", "1~6年級", "親手打造五種風格迥異的機器人！透過有趣的實作與競賽，深入學習力矩、磁力、結構機構等科學原理。", "u-p4-3.jpg", "", "第 1 天｜09:00 滑雪機器人；10:40 轉圈圈機器人\n第 2 天｜09:00 磁力足球場；10:40 磁力足球場\n第 3 天｜09:00 相撲機器人大戰；10:40 相撲機器人大戰\n第 4 天｜09:00 蟲蟲爬行機器人；10:40 蟲蟲爬行機器人\n第 5 天｜09:00 蟲蟲爬行機器人；10:40 蟲蟲爬行機器人", "", "robot-sports-day", "低年級、中年級、高年級"], ["P5", "是", 5, "書桌上的小科技", "初階", "1~6年級", "發現書桌上的小科技，開啟創意之門！親手製作五款創意小物，探索連桿、磁力與電學。", "u-p5-4.jpg", "", "第 1 天｜09:00 皮克斯小檯燈；10:40 可愛槓桿垃圾桶\n第 2 天｜09:00 瘋狂扭扭筆；10:40 搖頭電風扇\n第 3 天｜09:00 搖頭電風扇；10:40 搖頭電風扇\n第 4 天｜09:00 磁吸懸浮燈；10:40 磁吸懸浮燈\n第 5 天｜09:00 磁吸懸浮燈；10:40 磁吸懸浮燈", "", "desktop-tech", "低年級、中年級、高年級"], ["P6", "是", 6, "日式壽司店", "初階", "3~6年級", "炎炎夏日來開壽司店！從分子料理到自助飲料機，充滿驚喜的開店計畫。", "c-p6.jpg", "", "第 1 天｜09:00 3D列印筆:壽司料理；10:40 3D列印筆:壽司料理\n第 2 天｜09:00 3D列印筆:壽司料理；10:40 美麗的化學鮭魚卵\n第 3 天｜09:00 日式搖獎機；10:40 日式搖獎機\n第 4 天｜09:00 自助飲料機；10:40 自助飲料機\n第 5 天｜09:00 自助飲料機；10:40 自助飲料機", "", "japanese-sushi-shop", "中年級、高年級"], ["P7", "是", 7, "小小銀行家", "初階", "3~6年級", "一窺銀行的奧妙！親身體驗銀行業務，親手打造相關的STEAM作品，培養創意思維。", "u-p7-2.jpg", "", "第 1 天｜09:00 自製藍寶石；10:40 自製藍寶石\n第 2 天｜09:00 解密小金庫；10:40 解密小金庫\n第 3 天｜09:00 解密小金庫；10:40 隱形墨水筆\n第 4 天｜09:00 存錢機器人；10:40 存錢機器人\n第 5 天｜09:00 存錢機器人；10:40 存錢機器人", "", "little-banker", "中年級、高年級"], ["P8", "是", 8, "陸海空交通大集合", "初階", "3~6年級", "探索未來交通！親手打造五款充滿創意與科技感的交通工具，激發對未來科技的興趣！", "u-p8-1.jpg", "", "第 1 天｜09:00 氣壓火箭；10:40 陸上龍舟:競速賽\n第 2 天｜09:00 陸上龍舟:競速賽；10:40 吊索纜車機器人\n第 3 天｜09:00 吊索纜車機器人；10:40 吊索纜車機器人\n第 4 天｜09:00 跑跑線控車；10:40 跑跑線控車\n第 5 天｜09:00 跑跑線控車；10:40 跑跑線控車", "", "land-sea-air-vehicles", "中年級、高年級"], ["P9", "是", 9, "智能感光小夜燈", "進階", "9~15歲", "從基礎機械工程概念、RGB燈光原理學習應用，到撰寫智能機械程式語言，並結合3D列印，製作會隨著光線變化自動開關的七彩小夜燈。", "u-p9-1.jpg", "3D列印｜學習3D列印繪圖軟體，繪製自己的小夜燈燈罩。深入淺出教學，從搜尋到修改，培養資訊科技素養。\n電機工程｜電子電路學習，串聯光線感測器及 RGB-LED 燈。基礎電子電路原理學習，裝置控制與操作概念應用。\n程式設計｜學習 Arduino 程式設計，讓七彩小夜燈成功看到環境明暗。學習閱讀電路圖與邏輯判斷，讓小夜燈發出孩子調配的色燈。", "第 1 天｜燈罩製作：3D列印繪圖軟體\n第 2 天｜Arduino電子零件串接；Arduino程式撰寫：基礎訓練\n第 3 天｜Arduino程式撰寫：RGB玩色彩；Arduino程式撰寫：小夜燈長眼睛啦！\n第 4 天｜Arduino程式：互動設計；底座設計\n第 5 天｜底座設計；組裝及調整", "適合年齡：9歲~15歲 (國小三年級以上，不含二升三年級)\n本課程學生須自備電腦、滑鼠、筆電充電線\n作業系統 Windows / Win 7 以上或 Mac / iOS 10.10 以上\n具備 Wifi 功能且可接 USB 隨身碟之筆記型電腦\n若家長電腦有設定密碼，請記得將解鎖密碼告知孩子", "smart-night-light", "高年級"], ["P10", "是", 10, "掃地機器人", "進階", "9~15歲", "從基礎機械工程概念、動力原理學習應用，到撰寫驅動機器人程式語言，並結合生活中的清潔化學，製作獨一無二的掃地機器人。", "u-p10-1.jpg", "電機工程｜電子電路學習，串聯紅外線感測器及馬達。基礎電子電路原理學習，動力裝置控制與操作概念應用。\n程式設計｜學習 Arduino 程式設計，讓掃地機器人成功閃躲障礙物。運用邏輯判斷讓機器人輕鬆打掃家中角落。\n清潔化學｜結合生活中的清潔化學，了解溶劑調配方法與吸塵器於各領域之應用。", "第 1 天｜【電路組裝】認識電子零件、電路圖閱讀、電路組裝實作\n第 2 天｜【主體底盤設計】機械結構設計、車體平衡應用、負重裝置設計\n第 3 天｜【Arduino程式基礎課程】C語言程式邏輯、程式撰寫技能、電路圖閱讀方式\n第 4 天｜【動力裝置操控】驅動板使用、馬達控制；【感測器應用】If/else程式語法、紅外線感測器應用\n第 5 天｜【清掃裝置設計及製作】打掃工具安裝、垃圾蒐集裝置、額外功能設計", "適合年齡：9歲~15歲 (國小三年級以上，不含二升三年級)\n本課程學生須自備電腦、滑鼠、筆電充電線\n作業系統 Windows / Win 7 以上或 Mac / iOS 10.10 以上\n具備 Wifi 功能且可接 USB 隨身碟之筆記型電腦\n若家長電腦有設定密碼，請記得將解鎖密碼告知孩子", "sweeping-robot", "高年級"], ["P11", "是", 11, "瘋狂投籃機", "進階", "9~15歲", "從基礎機械工程概念、拋物線物理原理學習應用，到撰寫程式語言，串接電子電路元件，並結合美學設計引導，讓孩子創作出瘋狂有趣的投籃機。", "u-p11-1.jpg", "電機工程｜電子電路學習，串聯超音波感測器、七段顯示器、錄音模組。螢幕裝置控制與感測器操作概念應用。\n機械物理｜應用機械結構原理及槓桿原理，自製投籃發射器。操作工具動手實作完成投籃機構及投射裝置。\n程式設計｜學習 Arduino 程式設計，讓投籃機可以自動計分及發出自己錄好的聲音。學習迴圈語法與邏輯判斷。", "第 1 天｜【電路組裝】認識電子零件、電路圖閱讀、電路組裝實作；【Arduino程式基礎課程】C語言程式邏輯、程式撰寫技能、電路圖閱讀方式\n第 2 天｜【Arduino程式撰寫】錄音模組；【Arduino程式撰寫】超音波感測器、If/else程式語法\n第 3 天｜【Arduino程式撰寫】七段顯示器、If/else程式語法；【發射器製作】投石機製作、拋物線原理\n第 4 天｜籃框組裝、造型設計；籃板造型設計\n第 5 天｜掛勾、主體架構；調整試玩、成果分享", "適合年齡：9歲~15歲 (國小三年級以上，不含二升三年級)\n本課程學生須自備電腦、滑鼠、筆電充電線\n作業系統 Windows / Win 7 以上或 Mac / iOS 10.10 以上\n具備 Wifi 功能且可接 USB 隨身碟之筆記型電腦\n若家長電腦有設定密碼，請記得將解鎖密碼告知孩子", "crazy-basketball-machine", "高年級"], ["P12", "是", 12, "自動分幣錄音存錢筒", "進階", "9歲以上", "STEAM 跨領域課程，結合機械工程、美學創意與 Arduino 程式設計，完成獨一無二的存錢筒：投錢進去會發出自己錄製的聲音，還會自動分類硬幣！", "u-p12-1.jpg", "物理｜從聲音的產生原理到如何數位儲存聲音，實際操作錄音模組紀錄聲音，開心學原理、玩應用。\n光學X程式｜認識 RGB 光的三原色與手機螢幕的顯色原理，上網查色碼表，用程式調配出自己喜歡的色光。\n機械X工程｜製作硬幣分類結構，了解工廠生產線內的分類原理，動手完成會自動分類硬幣的存錢筒。\n電機｜電子電路學習，串聯感測器、燈光及錄音模組，學習電子元件控制與操作概念。\n程式設計｜學習 Arduino 程式設計與邏輯判斷，讓錄音存錢筒成功發出聲音、改變光線顏色。", "第 1 天｜08:50 【電路組裝】電路圖閱讀方式、電路組裝實作；10:35 【Arduino程式基礎課程】C語言程式邏輯、程式撰寫技能\n第 2 天｜08:50 【錄音模組操作】錄音板使用、錄播聲音測試；10:35 【if/else語法學習】感測器使用、程式撰寫\n第 3 天｜08:50 【色光模組操作】RGB LED燈使用、RGB色碼測試；10:35 【if/else語法學習】程式撰寫、程式整合\n第 4 天｜08:50 【存錢筒內部機構】分幣機構製作、工具使用\n第 5 天｜08:50 【存錢筒造型設計】外觀製作、工具使用；10:35 【最後測試與裝飾】正式成果發表", "適合年齡：9歲以上 (國小三年級以上，不含二升三年級)\n本課程學生須自備電腦、滑鼠、筆電充電線\n作業系統 Windows / Win 7 以上或 Mac / iOS 10.10 以上\n具備 Wifi 功能且可接 USB 隨身碟之筆記型電腦\n若家長電腦有設定密碼，請記得將解鎖密碼告知孩子", "coin-sorting-recording-bank", "高年級"]], "units": [["方案編號", "排序", "單元名稱", "上課時間", "單元說明", "科學知識", "技能訓練", "科學標籤", "工程標籤", "科技標籤", "藝術標籤", "單元照片", "分齡"], ["P1", 1, "3D列印筆:藝術作品", "90分鐘", "引導孩子操作3D列印筆實作，了解其原理。", "3D列印機原理", "3D列印筆操作", "熱塑性塑膠", "3D列印筆使用", "3D列印原理", "造型創作", "u-p1-1.jpg", "低年級"], ["P1", 2, "彈珠平衡迷宮", "90分鐘", "引導孩子們從目標結果反推行動過程。", "生物感官系統、邏輯推導", "邏輯思考力、手眼協調能力、工具使用", "生物感官系統", "邏輯推導", "迷宮是什麼", "遊戲角色設計", "u-p1-2.jpg", "低年級"], ["P1", 3, "熱縮磁力釣魚", "90分鐘", "利用熱縮片與磁力製作有趣的釣魚遊戲。", "認識塑膠分類、磁力", "切割工具、黏合工具、熱風槍/尖嘴鉗等工具應用、彩繪技巧", "磁的特性、熱塑性塑膠", "熱風槍使用", "熱縮片製程", "海底生物創作", "u-p1-3.jpg", "低年級"], ["P1", 4, "氫氣鞭炮", "90分鐘", "利用電解水生成氣體製造安全有趣的鞭炮。", "電解水的化學反應", "滴管操作、藥劑秤量及配製、電路串接", "電與化學反應、電解原理", "化學實驗工具", "電解科技", "", "", "低年級"], ["P1", 5, "震盪緩降機", "90分鐘", "製作鐵絲啄木鳥完成緩降任務！", "摩擦力、力矩", "手工具、熱熔膠槍", "摩擦力來源與性質", "實驗與調整", "", "創意聯想訓練", "u-p1-5.jpg", "低年級"], ["P1", 6, "聲音顯示器", "90分鐘", "透過雷射將聲音視覺化，看見聲音的形狀。", "聲音的性質與產生、聲音傳播原理、共振概念", "雷射使用、剝線鉗使用", "聲音的性質與傳播", "雷射使用", "聲音視覺化科技", "聲音視覺化介紹", "u-p1-6.jpg", "低年級"], ["P2", 1, "3D列印筆:藝術作品", "90分鐘", "引導孩子操作3D列印筆實作，了解其原理。", "3D列印機原理", "3D列印筆操作", "熱塑性塑膠", "3D列印筆使用", "3D列印原理", "造型創作", "u-p2-1.jpg", "低年級"], ["P2", 2, "神奇平衡鳥 / 蝕刻鑰匙圈", "90分鐘", "探索重心與化學氧化的奇妙結合。", "重心與力矩、氧化還原反應", "實驗與試誤、蝕刻技術", "重心與力矩、氧化還原", "實驗試誤、化學實驗工具", "晶片蝕刻介紹", "創意聯想、蝕刻藝術介紹", "u-p2-2.jpg", "低年級"], ["P2", 3, "歡樂剪叉懶人爪", "90分鐘", "製作好玩的伸縮機械爪。", "認識剪叉機械結構", "量測精準度、體驗鑽床鑽洞", "剪叉結構", "量測精準度", "剪叉結構生活應用", "創意聯想", "u-p2-3.jpg", "低年級"], ["P2", 4, "銅箔發光卡片", "90分鐘", "利用銅箔膠帶繪製電路，讓孩子繪製卡片，體驗動手做的樂趣。", "電子電路觀念學習、LED", "色筆彩繪、電路圖設計", "通路斷路、電子流", "LED與銅箔使用", "導電筆科技", "創意聯想訓練", "u-p2-4.jpg", "低年級"], ["P2", 5, "水晶寶寶小夜燈", "180分鐘", "利用折射原理製作夢幻的小夜燈。", "光的折射、水晶寶寶介紹與應用", "LED使用、壓接端子", "光的折射", "LED使用", "聚丙烯酸生活應用", "色彩搭配", "u-p2-5.jpg", "低年級"], ["P3", 1, "寶石越嶺", "180分鐘", "應用定滑輪去體驗物理分力的概念，創造刺激有趣的物理遊戲機！", "定滑輪應用、物理分力概念", "切割工具練習、打結技巧", "定滑輪應用、物理分力", "切割工具", "吊掛工具機科技", "主題創意聯想", "u-p3-1.jpg", "低年級、中年級、高年級"], ["P3", 2, "電流急急棒", "180分鐘", "學習電子電路基本概念、導電材料及認識蜂鳴器元件，設計電流急急棒迷宮！", "電的物理現象、基本電路原理", "切割與黏合、剝線鉗與尖嘴鉗工具應用", "通路與斷路", "剝線鉗與蜂鳴器使用", "電的應用", "主題創意聯想", "u-p3-2.jpg", "低年級、中年級、高年級"], ["P3", 3, "轉圈圈畫圖機", "90分鐘", "學習TT馬達使用，製造出螺旋畫圖機，創造美麗炫目的圓形畫。", "圓與螺旋", "TT馬達使用、電路串接", "圓形定義、螺旋", "TT馬達使用", "螺旋應用科技", "圓形畫", "u-p3-3.jpg", "低年級、中年級、高年級"], ["P3", 4, "電動混色戰鬥陀螺", "90分鐘", "用加速器啟動急速戰鬥陀螺！快來對戰吧！", "視覺暫留效應、混色色彩學", "電路串接", "視覺暫留", "馬達使用", "玩具科技", "混色色彩學、陀螺造型", "u-p3-4.jpg", "低年級、中年級、高年級"], ["P3", 5, "電控螺旋迷宮", "270分鐘", "學習微動開關及馬達正反轉原理，設計一個超好玩的旋轉迷宮！", "認識馬達、翹翹板結構", "電路串接、90度微動開關", "通路與斷路電流", "馬達微動開關使用", "馬達科技", "迷宮設計", "u-p3-5.jpg", "低年級、中年級、高年級"], ["P4", 1, "滑雪機器人", "90分鐘", "利用槓桿機構就可以製作出最簡單的雙足機器人進行滑雪競賽", "雙足機器人演進史、平衡", "TT馬達運用", "力矩與平衡", "試誤實驗素養", "雙足機器人發展史", "造型設計", "u-p4-1.jpg", "低年級、中年級、高年級"], ["P4", 2, "轉圈圈機器人", "90分鐘", "學習如何達成靜力平衡，讓自己的轉圈圈機器人脫穎而出！", "認識重心與平衡調整技巧、認識簡易電子零件", "電路組裝", "重心與靜力平衡", "馬達使用", "電子零件應用", "造型設計", "u-p4-2.jpg", "低年級、中年級、高年級"], ["P4", 3, "磁力足球場", "180分鐘", "利用磁鐵特性，創造出好玩刺激的對戰足球台！", "認識磁力與超距力", "剪裁工具、熱熔膠槍", "磁力", "擋板結構", "磁力應用科技", "主題創意發想", "u-p4-3.jpg", "低年級、中年級、高年級"], ["P4", 4, "相撲機器人大戰", "180分鐘", "低技術相撲機器人，把對手的機器人推倒即可獲勝！啟發對機器人科技的興趣。", "摩擦力、馬達原理", "焊接技術、黏合工具、手工具", "摩擦力來源、重心", "TT馬達使用", "工程機具科技", "廢棄物重塑", "u-p4-4.jpg", "低年級、中年級、高年級"], ["P4", 5, "蟲蟲爬行機器人", "180分鐘", "利用四連桿機構製作出仿生甲蟲機器人進行格鬥賽。", "曲柄軸、四連桿結構", "電鑽工具、熱熔膠槍", "重心", "曲柄軸、四連桿機構", "機器人是什麼", "昆蟲造型設計", "u-p4-5.jpg", "低年級、中年級、高年級"], ["P5", 1, "皮克斯小檯燈", "90分鐘", "學習電子電路基本概念，結合連桿構造，製作出皮克斯小檯燈！", "連桿機構、摩擦力應用", "LED使用、壓接端子", "連桿機構", "LED使用", "各式檯燈科技", "色彩搭配", "u-p5-1.jpg", "低年級、中年級、高年級"], ["P5", 2, "可愛槓桿垃圾桶", "90分鐘", "運用槓桿原理解決生活小需求。", "槓桿原理", "熱熔膠槍", "槓桿原理", "機構調整修正", "現代垃圾桶科技", "造型設計", "u-p5-2.jpg", "低年級、中年級、高年級"], ["P5", 3, "瘋狂扭扭筆", "90分鐘", "太神奇了！這隻筆居然可以自動畫圈圈！", "認識馬達、振動是如何產生的", "電路串接", "振動", "實驗與調整", "如何製造振動", "特殊筆跡", "u-p5-3.jpg", "低年級、中年級、高年級"], ["P5", 4, "搖頭電風扇", "180分鐘", "利用四連桿機構，創造出桌上型搖頭電扇，吹出新氣象！", "四連桿機構、並聯應用", "電路串接、TT馬達運用", "四連桿機構", "電路串聯", "電風扇解構", "造型設計", "u-p5-4.jpg", "低年級、中年級、高年級"], ["P5", 5, "磁吸懸浮燈", "270分鐘", "太酷了！這盞燈的開關居然浮在空中！", "認識超距力、認識開關", "電路串接、工程調整", "磁力、通路與斷路", "翹板開關", "懸浮應用", "外觀設計", "u-p5-5.jpg", "低年級、中年級、高年級"], ["P6", 1, "3D列印筆:壽司料理", "180分鐘", "引導孩子操作3D列印筆實作，了解其原理。", "3D列印機原理", "3D列印筆操作", "點線面", "3D列印筆操作", "3D列印科技介紹", "插畫介紹", "u-p6-1.jpg", "中年級、高年級"], ["P6", 2, "美麗的化學鮭魚卵", "90分鐘", "製作化學鮭魚卵的過程中，觀察物質性質的變化以及反應時間對化學反應的影響。", "水溶液的交換反應、化學反應時間的影響", "溶液配製、反應時間控制", "溶液配製、離子交換反應", "溶液配製", "分子料理", "創意造型", "u-p6-2.jpg", "中年級、高年級"], ["P6", 3, "日式搖獎機", "180分鐘", "學習輪軸機構及機率概念，設計有趣好玩的日式搖獎機。", "力矩、轉動", "剪裁工具、黏合工具", "力矩、輪軸、數學機率", "機構調整", "機率應用", "色彩學", "u-p6-3.jpg", "中年級、高年級"], ["P6", 4, "自助飲料機", "270分鐘", "在餐廳內常常會看到的飲料機是怎麼做的呢？自己做一台在家分飲料！", "氣壓應用、自助飲料機構造", "熱熔膠槍、剪裁工具", "流體動力學", "機構調整", "飲料機原理", "創意造型", "u-p6-4.jpg", "中年級、高年級"], ["P7", 1, "自製藍寶石", "180分鐘", "學習溶解度與結晶，製作自己的藍寶石！", "認識溶解度與濃度概念", "滴管、化學器材使用", "金屬合金原理、溶解度與濃度", "化學儀器與滴管使用", "合金應用、人造寶石科技", "造型設計", "u-p7-1.jpg", "中年級、高年級"], ["P7", 2, "解密小金庫", "270分鐘", "學習鎖的科技發展史以及密碼科學，製作輪盤密碼保險箱。", "密碼鎖原理、密碼的科學", "剪裁工具、黏合工具", "密碼的科學", "調整與修正", "鎖的科技", "造型設計", "u-p7-2.jpg", "中年級、高年級"], ["P7", 3, "隱形墨水筆", "90分鐘", "結合化學和電子工程的紫外光隱形墨水筆。", "錯合物的概念、紫外光", "電路串接、藥品配製", "錯合物概念、酸鹼指示劑", "鋼筆構造介紹", "驗鈔科技", "外觀設計", "u-p7-3.jpg", "中年級、高年級"], ["P7", 4, "存錢機器人", "270分鐘", "存錢也可以很有趣，打造一台會把錢錢吃掉的機器人。", "凸輪結構、導電物質", "電路串接、機械工程調整", "導電物質、通路與斷路", "凸輪機構、電鑽使用", "各式存錢機器人", "造型設計", "u-p7-4.jpg", "中年級、高年級"], ["P8", 1, "氣壓火箭", "90分鐘", "透過製作氣壓火箭，瞭解不同飛行翼會產生不同的飛行軌跡，並決定火箭的機翼設計。", "認識流體力學", "水管鋸使用、線鋸機工具", "氣壓、空氣動力學", "水管剪使用", "火箭發展史", "太空創意聯想", "u-p8-1.jpg", "中年級、高年級"], ["P8", 2, "陸上龍舟:競速賽", "180分鐘", "引導孩子瞭解馬達原理及摩擦力應用，讓自己的龍舟機器人率先搶旗成功！", "物理平衡、摩擦力運用", "黏合工具、剪裁工具", "摩擦力應用", "輪軸機構", "汽車動力", "龍舟文化介紹", "u-p8-2.jpg", "中年級、高年級"], ["P8", 3, "吊索纜車機器人", "180分鐘", "學習曲柄軸、四連桿機構，讓機器人走鋼索橫渡懸崖！", "四連桿機構、重心平衡", "熱熔膠細部操作", "摩擦力、平衡", "四連桿機構進階運用", "纜車認識", "外型設計", "u-p8-3.jpg", "中年級、高年級"], ["P8", 4, "跑跑線控車", "270分鐘", "藉由創造電線控制車機構學習車體平衡及開關原理。", "開關原理、平衡", "黏合與剪裁、銲接工具", "通路與斷路", "TT馬達使用", "汽車動力發展史", "汽車造型設計", "u-p8-4.jpg", "中年級、高年級"], ["P9", 1, "感光小夜燈專案", "跨日大型專案", "整合3D列印與Arduino控制的完整 Maker 專案。", "通路斷路、光敏電阻原理、光的三原色", "電子零件操作、Arduino C語言程式、3D列印技術", "通路斷路、光敏電阻原理、光的三原色光", "電子零件操作、Arduino C語言程式、3D列印技術", "螢幕科技、燈的科技演進", "燈罩設計、藝術故事主題發想", "u-p9-1.jpg", "高年級"], ["P10", 1, "掃地機器人專案", "跨日大型專案", "結合感測器與動力的智能清潔機器人專案。", "通路斷路、力的平衡、紅外線原理", "馬達控制板、紅外線感測器、Arduino 程式語言", "通路斷路、力的平衡、紅外線原理", "馬達控制板、紅外線感測器、Arduino 程式語言", "汽車動力發展、吸塵器應用", "掃地機器人造型設計", "u-p10-1.jpg", "高年級"], ["P11", 1, "投籃機系統整合", "跨日大型專案", "結合拋物線發射與電子計分的完整大型機台專案。", "拋物線、超音波原理", "七段顯示器、錄音模組、Arduino 程式語言", "拋物線、超音波原理", "七段顯示器、錄音模組、Arduino 程式語言", "Arduino機器人程式語言", "籃板籃框造型設計", "u-p11-1.jpg", "高年級"], ["P12", 1, "錄音分幣存錢筒專案", "跨日大型專案", "結合錄音模組、RGB 燈光與分幣機構的 Arduino 存錢筒專案。", "光的三原色、工廠生產線分類原理、聲音儲存原理", "電子零件操作、Arduino C語言程式、剝線鉗與瓦楞板加工", "光的三原色、分類原理、聲音儲存原理", "錄音模組、RGB LED、紅外線感測器、Arduino C語言程式", "Arduino機器人程式語言、Arduino於各領域之應用", "存錢筒造型設計", "u-p12-1.jpg", "高年級"]]};
