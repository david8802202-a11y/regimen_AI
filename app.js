/* 養生板開題指令產生器
 * 參數池讀同一層的「參數池.xlsx」（SheetJS 解析）；讀不到時可手動選檔，選過的檔會存在這台瀏覽器。
 * 防撞題紀錄、複製紀錄、當天卡片都只存在這台瀏覽器（localStorage）。
 * 本頁不呼叫任何 AI API，只產生指令文字。
 *
 * 區塊：常數 → 讀 Excel 與檢查 → 抽籤 roll() → 組指令 promptText() → 卡片 → 紀錄 → 初始化
 */
'use strict';

/* ================= 常數（不在 Excel 裡，改這裡要動程式） ================= */
const POOL_FILE = '參數池.xlsx';
const KEY = 'regimen-';            // localStorage 前綴（跟醫美版分開）
const R = '__rand';
const TAGS = ['疑問', '討論', '心得'];
// 實際顯示的標籤（依過往範例文比例）：疑問 ≒ 疑問 87%／問題 13%；討論 ≒ 討論 75%／閒聊 25%；心得 ≒ 分享 65%／心得 35%
const TAG_SHOW = {疑問: [['疑問', 87], ['問題', 13]], 討論: [['討論', 75], ['閒聊', 25]], 心得: [['分享', 65], ['心得', 35]]};
// 範例文的標籤對應到哪一類
const TAG_GROUP = {疑問: '疑問', 問題: '疑問', 請益: '疑問', 詢問: '疑問', 討論: '討論', 閒聊: '討論', 心得: '心得', 分享: '心得'};
const SEASON_NAME = m => m >= 3 && m <= 5 ? '春天' : m >= 6 && m <= 8 ? '夏天' : m >= 9 && m <= 11 ? '秋天' : '冬天';
const SEASON_OFF = {春天: ['中秋', '過年', '冬至進補', '暑假'], 夏天: ['冬至進補', '過年', '中秋', '暖暖包'], 秋天: ['過年', '暑假', '冬至進補', '開學'], 冬天: ['中秋烤肉', '暑假', '開學', '吹冷氣']};
// 一定要兩個成分的情境（比較類）
const PAIR_SCENE_RE = /AB|複合/;
// 自家品牌的寫法（另外會從「自家品項」分頁的品牌欄補上），市售品牌不可以寫到這些
const OWN_BRAND_WORDS = ['營養師輕食', '營養師阿江', '阿江'];
const TEAM_PHRASES = ['想問大家', '有沒有人', '可以分享', '爬文看', '不知道', '是不是', '真的有', '會不會'];
const FILLER = new Set(['推', '推推', '同問', '謝謝分享', '我也想問', '蹲', '卡', '+1', '我也是', '想知道', '好奇']);

/* ---------- 由 Excel 填入 ---------- */
let D = {types: [], products: [], ings: {}, pains: [], scenes: [], tones: [], layouts: [], ban: [], lib: [], ownBrands: [...OWN_BRAND_WORDS]};
let ready = false, poolWarns = [], poolSig = '', poolSource = '';
let MONTH = new Date().getMonth() + 1;

/* ---------- 小工具 ---------- */
const $ = id => document.getElementById(id);
const store = {
  get(k) { try { return localStorage.getItem(KEY + k) } catch (e) { return null } },
  set(k, v) { try { localStorage.setItem(KEY + k, v); return true } catch (e) { return false } },
};
const pick = a => a[Math.floor(Math.random() * a.length)];
const rint = (a, b) => a + Math.floor(Math.random() * (b - a + 1));
function sample(a, n) { const c = [...a]; for (let i = c.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [c[i], c[j]] = [c[j], c[i]] } return c.slice(0, n) }
function wpick(items, w) { const t = items.reduce((s, x) => s + w(x), 0); if (t <= 0) return pick(items); let r = Math.random() * t; for (const x of items) { r -= w(x); if (r <= 0) return x } return items[items.length - 1] }
function esc(s) { return String(s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c])) }
const list = s => String(s || '').split(/[、,，\n]/).map(x => x.trim()).filter(Boolean);
const pct = v => { const s = String(v ?? '').trim(); if (!s) return NaN; const n = parseFloat(s); return /%$/.test(s) ? n / 100 : n > 1 ? n / 100 : n };

/* ---------- 防撞題計數（依類型分開算） ---------- */
const REC_FIELDS = ['scene', 'ing', 'pain', 'tone', 'layout', 'product', 'title'];
function mkU() {
  const m = new Map(); const key = (f, t, v) => f + '|' + t + '|' + v;
  return {n: (f, t, v) => m.get(key(f, t, v)) || 0, add: (f, t, v, w = 1) => { if (v == null || v === '') return; const k = key(f, t, v); m.set(k, (m.get(k) || 0) + w) }};
}
function pickLeast(pool, f, t, U) { if (!pool.length) return undefined; let min = Infinity; pool.forEach(v => { const c = U.n(f, t, v); if (c < min) min = c }); const c = pool.filter(v => U.n(f, t, v) === min); return pick(c.length ? c : pool) }

/* ================= 讀 Excel 與檢查 ================= */
function sheetRows(wb, name, cols, warns, required, optional = []) {
  const ws = wb.Sheets[name];
  if (!ws) { if (required) throw new Error(`找不到「${name}」分頁`); warns.push(`找不到「${name}」分頁，這部分視為空白`); return [] }
  const start = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
  const rows = XLSX.utils.sheet_to_json(ws, {header: 1, defval: '', raw: false, blankrows: true});
  const head = (rows[0] || []).map(h => String(h).trim());
  const ix = {};
  for (const [key, label] of Object.entries(cols)) {
    const i = head.findIndex(h => h.startsWith(label));
    if (i < 0) { if (optional.includes(key)) continue; throw new Error(`「${name}」分頁找不到「${label}」欄`) }
    ix[key] = i;
  }
  const out = [];
  rows.slice(1).forEach((r, k) => {
    const o = {line: start + k + 2}; let any = false;
    for (const key in ix) { const v = String(r[ix[key]] ?? '').replace(/\r/g, '').trim(); o[key] = v; if (v && key !== 'on') any = true }
    if (any) out.push(o);
  });
  return out;
}

function buildPool(wb) {
  const warns = [];
  const W = (sheet, line, msg) => warns.push(`${sheet} 第 ${line} 列：${msg}`);
  const on = (sheet, o) => { if (/^y$/i.test(o.on)) return true; if (!o.on) W(sheet, o.line, '「啟用」沒填，已略過'); return false };

  // 文章類型
  const types = [];
  sheetRows(wb, '文章類型', {name: '類型', daily: '每日篇數', push: '寫推文', brand: '品牌規則', market: '正文提市售品牌', none: '不指定成分', pair: '兩個成分', q: '疑問比例', d: '討論比例', s: '心得比例', on: '啟用'}, warns, true).forEach(o => {
    if (!on('文章類型', o)) return;
    if (!o.name) { W('文章類型', o.line, '類型空白'); return }
    if (types.some(t => t.name === o.name)) { W('文章類型', o.line, `類型「${o.name}」重複`); return }
    const brand = ['自家品項', '不提品牌', '市售品牌可選'].includes(o.brand) ? o.brand : (W('文章類型', o.line, `品牌規則「${o.brand}」看不懂，當成不提品牌`), '不提品牌');
    const num = (v, d) => { const n = pct(v); return isNaN(n) ? d : Math.max(0, Math.min(1, n)) };
    const tagW = {疑問: parseFloat(o.q) || 0, 討論: parseFloat(o.d) || 0, 心得: parseFloat(o.s) || 0};
    if (!tagW.疑問 && !tagW.討論 && !tagW.心得) { W('文章類型', o.line, '疑問、討論、心得比例都是 0，改成 35／55／10'); Object.assign(tagW, {疑問: 35, 討論: 55, 心得: 10}) }
    types.push({name: o.name, daily: Math.max(0, parseInt(o.daily) || 0), push: /^y$/i.test(o.push), brand, market: num(o.market, 0), none: num(o.none, 0), pair: num(o.pair, 0), tagW});
  });
  if (!types.length) throw new Error('「文章類型」分頁沒有任何啟用的類型');

  // 成分
  const ings = {};
  sheetRows(wb, '成分', {name: '成分', sys: '身體狀況', cmp: '常拿來比較', on: '啟用'}, warns, true, ['cmp']).forEach(o => {
    if (!on('成分', o)) return;
    if (!o.name) { W('成分', o.line, '成分空白'); return }
    if (ings[o.name]) { W('成分', o.line, `成分「${o.name}」重複`); return }
    if (!list(o.sys).length) W('成分', o.line, `「${o.name}」沒填身體狀況，配不到痛點`);
    ings[o.name] = {name: o.name, sys: list(o.sys), cmp: list(o.cmp), line: o.line};
  });
  Object.values(ings).forEach(i => { const bad = i.cmp.filter(c => !ings[c]); if (bad.length) W('成分', i.line, `比較的成分「${bad.join('、')}」不在成分分頁，已忽略`); i.cmp = i.cmp.filter(c => ings[c]) });

  // 痛點
  const pains = [];
  const sysAll = new Set(Object.values(ings).flatMap(i => i.sys));
  sheetRows(wb, '痛點', {text: '痛點', sys: '身體狀況', on: '啟用'}, warns, true).forEach(o => {
    if (!on('痛點', o)) return;
    if (!o.text) { W('痛點', o.line, '痛點空白'); return }
    if (!sysAll.has(o.sys)) W('痛點', o.line, `身體狀況「${o.sys}」在成分分頁沒有任何成分，只會在不指定成分時抽到`);
    pains.push({text: o.text, sys: o.sys});
  });

  // 自家品項
  const products = []; const ownBrands = new Set(OWN_BRAND_WORDS);
  sheetRows(wb, '自家品項', {name: '品項名稱', brand: '品牌', ing: '對應成分', on: '啟用'}, warns, false).forEach(o => {
    if (!on('自家品項', o)) return;
    if (!o.name) { W('自家品項', o.line, '品項名稱空白'); return }
    if (!ings[o.ing]) { W('自家品項', o.line, `對應成分「${o.ing}」不在成分分頁，這個品項抽不到`); return }
    if (o.brand) ownBrands.add(o.brand);
    products.push({name: o.name, brand: o.brand, ing: o.ing});
  });

  // 情境
  const scenes = []; const tnames = types.map(t => t.name);
  const lvl = (v, sheet, line, col) => { if (['要', '可', '不要'].includes(v)) return v; W(sheet, line, `${col}「${v}」看不懂，當成「可」`); return '可' };
  sheetRows(wb, '情境', {name: '情境名稱', dir: '給 AI 看的方向', desc: '情境說明', types: '適用類型', tags: '適用標籤', ing: '成分', pain: '痛點', neg: '負面', on: '啟用'}, warns, true, ['neg']).forEach(o => {
    if (!on('情境', o)) return;
    if (!o.name) { W('情境', o.line, '情境名稱空白'); return }
    const ts = list(o.types); const all = !ts.length || ts.includes('全部');
    ts.filter(t => t !== '全部' && !tnames.includes(t)).forEach(t => W('情境', o.line, `適用類型「${t}」不在文章類型分頁`));
    const tags = list(o.tags).filter(t => { if (TAGS.includes(t)) return true; W('情境', o.line, `適用標籤「${t}」看不懂`); return false });
    if (!tags.length) { W('情境', o.line, `「${o.name}」沒有可用的標籤，抽不到`); return }
    scenes.push({name: o.name, dir: o.dir || o.name, desc: o.desc || o.dir || o.name, types: all ? null : ts.filter(t => tnames.includes(t)), tags, ing: lvl(o.ing || '可', '情境', o.line, '成分'), pain: lvl(o.pain || '可', '情境', o.line, '痛點'), neg: /^y$/i.test(o.neg)});
  });

  // 語氣、排版、禁用詞
  const tones = [];
  sheetRows(wb, '語氣', {text: '語氣', tags: '適用標籤', on: '啟用'}, warns, true, ['tags']).forEach(o => { if (on('語氣', o) && o.text) tones.push({text: o.text, tags: list(o.tags).filter(t => TAGS.includes(t))}) });
  const layouts = [];
  sheetRows(wb, '排版', {name: '排版', desc: '說明', on: '啟用'}, warns, false).forEach(o => { if (on('排版', o) && o.name) layouts.push({name: o.name, desc: o.desc || o.name}) });
  if (!layouts.length) layouts.push({name: '段落分明型', desc: '分成兩三段，段落之間空一行'});
  const ban = [];
  sheetRows(wb, '禁用詞', {text: '禁用詞', on: '啟用'}, warns, false).forEach(o => { if (on('禁用詞', o) && o.text && !ban.includes(o.text)) ban.push(o.text) });

  // 範例文
  const lib = [];
  sheetRows(wb, '範例文', {t: '標籤', types: '類型', x: '全文', on: '啟用'}, warns, false, ['types']).forEach(o => {
    if (!on('範例文', o)) return;
    const x = o.x.replace(/\n{3,}/g, '\n\n').trim();
    if (!x) { W('範例文', o.line, '全文空白'); return }
    const tm = x.match(/^\[([^\]]+)\]/);
    if (!tm) W('範例文', o.line, '第一行不是「[標籤] 標題」的格式');
    lib.push({t: o.t || (tm ? tm[1] : ''), types: list(o.types), x, n: exBody(x).replace(/\s/g, '').length});
  });
  if (!lib.length) warns.push('範例文分頁是空的：指令裡不會附範例，文案語感會比較像 AI，建議補上過往實際發過的文');

  // 整體檢查
  if (!tones.length) throw new Error('「語氣」分頁沒有任何啟用的語氣');
  types.forEach(t => {
    TAGS.forEach(g => { if (t.tagW[g] > 0 && !scenes.some(s => (!s.types || s.types.includes(t.name)) && s.tags.includes(g))) warns.push(`類型「${t.name}」的${g}文沒有可用的情境，會改抽其他標籤`) });
    if (t.brand === '自家品項' && !products.length) warns.push(`類型「${t.name}」要用自家品項，但自家品項分頁沒有可用的品項`);
  });
  return {types, products, ings, pains, scenes, tones, layouts, ban, lib, ownBrands: [...ownBrands], warns};
}

/* ---------- 讀檔：先讀同一層，讀不到用手動選的檔（存在 IndexedDB） ---------- */
const IDB = {
  open() { return new Promise((ok, no) => { try { const q = indexedDB.open('regimen-prompt', 1); q.onupgradeneeded = () => q.result.createObjectStore('pool'); q.onsuccess = () => ok(q.result); q.onerror = () => no(q.error) } catch (e) { no(e) } }) },
  async get() { try { const db = await this.open(); return await new Promise(ok => { const q = db.transaction('pool').objectStore('pool').get('last'); q.onsuccess = () => ok(q.result || null); q.onerror = () => ok(null) }) } catch (e) { return null } },
  async put(v) { try { const db = await this.open(); await new Promise(ok => { const tx = db.transaction('pool', 'readwrite'); tx.objectStore('pool').put(v, 'last'); tx.oncomplete = ok; tx.onerror = ok }) } catch (e) {} },
};
function fmtDate(ts) { const d = new Date(ts); return `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}` }
function setStatus(kind, text) { const s = $('pool-status'); s.className = 'status' + (kind ? ' ' + kind : ''); s.textContent = text }
function setMsg(t) { $('pool-msg').textContent = t || '' }

function useBuffer(buf, meta) {
  if (typeof XLSX === 'undefined') { setStatus('warn', '少了 SheetJS'); setMsg('找不到 vendor/xlsx.full.min.js，請確認 vendor 資料夾跟 index.html 放在一起。'); return false }
  let res;
  try { res = buildPool(XLSX.read(new Uint8Array(buf), {type: 'array'})) }
  catch (e) { setStatus('warn', 'Excel 有誤'); setMsg(`${meta.name}：${e.message}。${ready ? '沿用目前的資料。' : '請修正後按「重新讀取」，或選另一個檔。'}`); return false }
  const sig = buf.byteLength + ':' + (meta.mtime || '');
  const changed = sig !== poolSig; poolSig = sig; poolSource = meta.source;
  poolWarns = res.warns;
  if (changed) { D = res; syncTabs(); syncFields() }
  const label = {server: `已讀取 ${POOL_FILE}`, manual: `已讀取 ${meta.name}`, cache: `使用 ${fmtDate(meta.pickedAt)} 選的檔`}[meta.source];
  setStatus(res.warns.length ? 'warn' : 'ok', label + (res.warns.length ? `（${res.warns.length} 個問題）` : ''));
  $('pool-time').textContent = meta.mtime ? '檔案修改於 ' + fmtDate(meta.mtime) : '';
  const first = !ready; ready = true; $('go').disabled = false;
  drawPool(); draw(); updateTopicInfo();
  if (first && !touched) generate();
  return true;
}
async function loadPool() {
  setStatus('', '讀取中…'); setMsg('');
  try {
    if (location.protocol === 'file:') throw new Error('file');
    const res = await fetch('./' + encodeURIComponent(POOL_FILE), {cache: 'no-cache'});
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const buf = await res.arrayBuffer(); const lm = res.headers.get('Last-Modified');
    useBuffer(buf, {source: 'server', name: POOL_FILE, mtime: lm ? Date.parse(lm) : null});
    return;
  } catch (e) { /* 直接開檔或檔案不在：改用快取或手動選檔 */ }
  const why = location.protocol === 'file:' ? '直接開檔時瀏覽器不讓頁面讀取 Excel' : `讀不到同一層的 ${POOL_FILE}`;
  if (ready && poolSource !== 'server') { setStatus('', '沿用上次選的檔'); setMsg(`${why}。Excel 有更新的話，請按「選擇 Excel 檔」重新選。`); return }
  const cached = await IDB.get();
  if (cached && cached.buf && useBuffer(cached.buf, {source: 'cache', name: cached.name, mtime: cached.mtime, pickedAt: cached.pickedAt})) {
    setMsg(`${why}，改用上次在這台瀏覽器選的「${cached.name}」。Excel 有更新的話，請按「選擇 Excel 檔」重新選。`); return;
  }
  setStatus('warn', '還沒有參數池');
  setMsg(`${why}。請按「選擇 Excel 檔」，選 ${POOL_FILE}；選過一次之後，這台瀏覽器會記住。`);
  $('pick-box').hidden = false;
}
async function onPickFile(file) {
  if (!file) return;
  const buf = await file.arrayBuffer();
  if (useBuffer(buf, {source: 'manual', name: file.name, mtime: file.lastModified})) {
    $('pick-box').hidden = true;
    setMsg('這台瀏覽器已記住這個檔，下次直接開頁面也會用它。Excel 有更新時，再按「選擇 Excel 檔」選一次。');
    IDB.put({buf, name: file.name, mtime: file.lastModified, pickedAt: Date.now()});
  }
}

/* ================= 選單 ================= */
function opts(id, items, randLabel) {
  const el = $(id); const keep = el.value; el.innerHTML = '';
  const add = (v, t) => { const x = document.createElement('option'); x.value = v; x.textContent = t; el.appendChild(x) };
  add(R, randLabel || '隨機'); items.forEach(v => add(v, v));
  el.value = [...el.options].some(o => o.value === keep) ? keep : R; el.classList.toggle('fixed', el.value !== R);
  updateBadge();
}
function updateBadge() { const n = [...document.querySelectorAll('#adv select')].filter(s => s.value !== R).length; const b = $('fixed-badge'); b.hidden = !n; b.textContent = '已指定 ' + n + ' 項' }
const typeOf = name => D.types.find(t => t.name === name);
const scenesFor = (tname, tag) => D.scenes.filter(s => (!s.types || s.types.includes(tname)) && (!tag || s.tags.includes(tag)));
function syncFields() {
  const t = typeOf(tab);
  opts('f-tag', TAGS, '依比例');
  opts('f-scene', scenesFor(tab).map(s => s.name));
  const own = t && t.brand === '自家品項';
  opts('f-product', own ? D.products.map(p => p.name) : [], own ? '隨機' : '這個類型不用');
  $('f-product').disabled = !own;
  opts('f-ing', Object.keys(D.ings), own ? '依品項' : '依情境');
  $('f-ing').disabled = own;
  opts('f-pain', D.pains.map(p => p.text), '依成分');
  opts('f-tone', D.tones.map(x => x.text));
  opts('f-len', ['40–70 字', '70–100 字', '200–300 字'], '依標籤');
}
function syncTabs() {
  const box = $('tabs'); box.innerHTML = '';
  if (!D.types.some(t => t.name === tab)) tab = D.types[0] ? D.types[0].name : '';
  D.types.forEach(t => {
    const b = document.createElement('button'); b.type = 'button'; b.className = 'tab'; b.textContent = t.name; b.setAttribute('aria-selected', t.name === tab);
    b.onclick = () => { tab = t.name; store.set('tab', tab); syncTabs(); syncFields(); generate() };
    box.appendChild(b);
  });
  const mixBox = $('mix'); mixBox.innerHTML = '';
  D.types.forEach(t => {
    if (!(t.name in mix)) mix[t.name] = t.daily;
    const l = document.createElement('label'); l.innerHTML = esc(t.name) + `<input type="number" min="0" max="10" value="${mix[t.name]}">`;
    const inp = l.querySelector('input'); inp.oninput = () => { mix[t.name] = Math.max(0, +inp.value || 0); store.set('mix', JSON.stringify(mix)) };
    mixBox.appendChild(l);
  });
}
function syncMode() {
  $('mode-single').setAttribute('aria-pressed', mode === 'single'); $('mode-mix').setAttribute('aria-pressed', mode === 'mix');
  $('single-box').hidden = mode !== 'single'; $('mix-box').hidden = mode !== 'mix';
}

/* ================= 自訂主題 ================= */
// 參數池找不到的自由主題，只抽能搭配任何主題的情境（避免抽到劑型、購買通路這種會把主題帶偏的）
const FREE_OK_SCENES = ['直球請益', '智商稅探討', '起效時間', 'AB選擇障礙', '有感心得', '無感心得', '年齡層的選擇', '男女性的選擇', '養生觀念'];
// 輸入內容帶療效或疾病時，畫面上提醒（不擋）
const TREAT_RE = /降血壓|降血糖|降血脂|降膽固醇|治療|治好|根治|痛風|癌|腫瘤|糖尿病|高血壓|憂鬱|失智|中風|心臟病|肝病|腎病|預防/;
const norm = s => String(s || '').replace(/\s/g, '').toLowerCase();
// 比對順序：自家品項 → 成分 → 自由主題
function matchTopic(topic) {
  const t = norm(topic); if (!t) return null;
  const own = D.ownBrands.filter(Boolean).sort((a, b) => b.length - a.length);
  const strip = x => own.reduce((v, b) => v.split(norm(b)).join(''), norm(x));
  const mentionsBrand = own.some(b => t.includes(norm(b)));
  const tb = strip(topic);
  const prod = D.products.find(p => { const c = strip(p.name); return c.length >= 2 && (t.includes(c) || (mentionsBrand && tb.length >= 2 && c.includes(tb))) });
  if (prod) return {topic, product: prod.name, ing: prod.ing};
  const ing = Object.keys(D.ings).sort((a, b) => b.length - a.length).find(i => t.includes(norm(i)));
  if (ing) return {topic, ing};
  return {topic, free: true};
}
function customNow() {
  const topic = $('f-topic').value.trim(), dir = $('f-dir').value.trim();
  if (!topic && !dir) return null;
  const m = topic ? matchTopic(topic) : {topic: '', free: true};
  const sameAsIng = !!(m.ing && norm(topic) === norm(m.ing));
  // 主題比成分名稱多了其他字（例如「蜂膠 PAHs 污染」）＝比較具體的題目：跟自由主題一樣只抽通用情境、不配痛點
  const narrow = !!(m.free || (m.ing && !m.product && !sameAsIng));
  return {...m, dir, sameAsIng, narrow};
}
const recentTopic = topic => recentRecs().filter(x => x.topic && norm(x.topic) === norm(topic)).length;
const SUPP_TOPIC_RE = /保健品|保健食品|維他命|維生素|魚油|益生菌|葉黃素|膠原蛋白|B群|瑪卡|UC-?II|葡萄糖胺|蔓越莓|苦瓜胜肽|酵素|NMN|推銷/;
function updateTopicInfo() {
  const el = $('topic-info'); const C = ready ? customNow() : null;
  if (!C) { el.textContent = ''; el.className = 'topic-info'; return }
  const own = D.types.find(x => x.brand === '自家品項');
  const msg = [];
  const hasPureInPlan = (mode === 'mix' ? Object.entries(mix).filter(([, v]) => +v > 0).map(([k]) => k) : [tab]).some(t => isPureHealthType(t));
  if (C.product) msg.push(`對到自家品項「${C.product}」：這批會寫成${own ? own.name : '自家品項'}文（正文約 2 成提到、其餘在推文推）`);
  else if (C.ing && C.narrow) msg.push(`對到成分「${C.ing}」，主題比較具體：直接圍繞自訂主題發揮，不抽無關具體情境、不配痛點`);
  else if (C.ing) msg.push(`對到成分「${C.ing}」：痛點和比較對象照參數池配`);
  else if (C.topic) msg.push('自訂主題：以自訂主題本身為主軸，不抽無關的具體生活情境、不配痛點');
  msg.push(C.dir ? '有填方向：不抽情境，每篇都照這個方向寫' : '每篇會換一個切入角度');
  if (mode === 'mix') msg.push('今日配比模式下，整批都會用這個主題');
  if (hasPureInPlan && C.topic && SUPP_TOPIC_RE.test(C.topic + C.dir)) msg.push('注意：目前包含「空包／閒聊」純養生類型，若要聊保健品議題建議改用「品牌釣魚」或「營養師輕食」');
  if (C.topic && TREAT_RE.test(C.topic + C.dir)) msg.push('提醒：保健品文不能寫療效，指令會要 AI 只講自己的感受跟一般營養常識');
  const n = C.topic ? recentTopic(C.topic) : 0;
  if (n) msg.push(`最近 ${windowDays} 天已經寫過這個主題 ${n} 篇`);
  const isWarn = !!(n || TREAT_RE.test(C.topic + C.dir) || (hasPureInPlan && C.topic && SUPP_TOPIC_RE.test(C.topic + C.dir)));
  el.textContent = msg.join('。'); el.className = 'topic-info' + (isWarn ? ' warn' : '');
}

/* ================= 抽籤 ================= */
const TOPIC = ['f-tag', 'f-scene', 'f-product', 'f-ing', 'f-pain'];
function fixed(id, t) { if (mode === 'mix' && TOPIC.includes(id)) return null; if (TOPIC.includes(id) && t !== tab) return null; const v = $(id).value; return v === R || $(id).disabled ? null : v }
const isOwn = s => D.ownBrands.some(b => b && String(s).includes(b));
const isPureHealthType = t => /^(空包|閒聊)$/.test(String(t || '').trim());
function getProdRatio() {
  const el = $('f-prod-ratio');
  const v = el ? parseInt(el.value, 10) : parseInt(store.get('prodRatio') || '50', 10);
  return isNaN(v) ? 0.5 : Math.max(0, Math.min(100, v)) / 100;
}
function matchOwnProductsFor(ings, pain) {
  if (!D.products.length) return [];
  if (ings && ings.length) {
    const exact = D.products.filter(p => ings.includes(p.ing));
    if (exact.length) return exact;
    const sysSet = new Set(ings.flatMap(i => D.ings[i] ? D.ings[i].sys : []));
    if (sysSet.size) {
      const bySys = D.products.filter(p => D.ings[p.ing] && D.ings[p.ing].sys.some(s => sysSet.has(s)));
      if (bySys.length) return bySys;
    }
  }
  if (pain) {
    const pObj = D.pains.find(x => x.text === pain);
    if (pObj && pObj.sys) {
      const byPainSys = D.products.filter(p => D.ings[p.ing] && D.ings[p.ing].sys.includes(pObj.sys));
      if (byPainSys.length) return byPainSys;
    }
  }
  return [];
}

function roll(t, used, custom) {
  const T = typeOf(t); const r = {type: t, pureHealth: isPureHealthType(t)};
  const C = custom || null; r.custom = C; r.topic = C ? C.topic : '';
  // 可抽的情境：自訂主題要有成分可講；自由主題只抽能搭配任何主題的；空包/閒聊只抽不談保健品的純養生情境
  const eligible = tag => {
    let pool = scenesFor(t, tag);
    if (r.pureHealth) {
      pool = pool.filter(s => s.ing === '不要');
    } else if (C) { pool = pool.filter(s => s.ing !== '不要'); if (C.narrow) pool = pool.filter(s => FREE_OK_SCENES.includes(s.name)) }
    else if (T.brand === '自家品項') pool = pool.filter(s => s.ing !== '不要');
    return pool;
  };
  // 1 標籤
  const fTag = fixed('f-tag', t), fScene = fixed('f-scene', t);
  if (C && C.dir) r.scene = {name: '自訂方向', dir: C.dir, desc: C.dir, types: null, tags: TAGS.slice(), ing: C.free ? '不要' : '要', pain: C.free ? '不要' : '可', neg: false, custom: true};
  else if (C && C.topic && !C.ing && !C.product && !fScene) {
    // 自由自訂主題且未填方向：直接以自訂主題為主軸，避免抽到分泌物、居家小物等無關具體情境
    r.scene = {name: '自訂主題切角', dir: C.topic, desc: `圍繞「${C.topic}」分享觀察、看法或提問，不要硬套其他不相干的身體部位或生活小物情境`, types: null, tags: TAGS.slice(), ing: '不要', pain: '不要', neg: false, custom: true};
  }
  else if (fScene) r.scene = D.scenes.find(s => s.name === fScene);
  let tags = TAGS.filter(g => T.tagW[g] > 0 && eligible(g).length);
  if (!tags.length) tags = TAGS.filter(g => scenesFor(t, g).length);
  // 同一批要換角度：優先抽還有「這批沒用過的情境」的標籤（這批的卡片在計數裡是 5 以上）
  const freshIn = g => eligible(g).some(s => used.n('scene', t, s.name) < 5);
  const tagsF = tags.filter(freshIn);
  r.tag = fTag || (r.scene ? wpick(r.scene.tags, g => T.tagW[g] || 1) : wpick(tagsF.length ? tagsF : tags, g => T.tagW[g] || 0));
  r.share = r.tag === '心得';
  r.dtag = wpick(TAG_SHOW[r.tag], x => x[1])[0];
  // 2 情境（自家品項類型要有成分，不抽「成分＝不要」的情境）
  if (!r.scene) {
    let pool = eligible(r.tag);
    if (!pool.length && C) pool = scenesFor(t, r.tag).filter(s => s.ing !== '不要');
    if (!pool.length) pool = scenesFor(t, r.tag);
    // 自家品項類型只抽以成分為主的情境（成分＝要），沒有才退到「可」
    if (T.brand === '自家品項') { const f = pool.filter(s => s.ing === '要'); const g = pool.filter(s => s.ing !== '不要'); pool = f.length ? f : g.length ? g : pool }
    // 自家品項遇到負面情境（智商稅…）的機會減半
    if (T.brand === '自家品項' && Math.random() < .5) { const f = pool.filter(s => !s.neg); if (f.length) pool = f }
    if (!pool.length) pool = scenesFor(t);
    // 篩完都已經在這批用過，就放寬回這個標籤所有可用的情境
    if (!pool.some(s => used.n('scene', t, s.name) < 5)) { const alt = eligible(r.tag).filter(s => used.n('scene', t, s.name) < 5); if (alt.length) pool = alt }
    const nm = pickLeast(pool.map(s => s.name), 'scene', t, used); r.scene = pool.find(s => s.name === nm);
  }
  used.add('scene', t, r.scene.name, 5);
  const S = r.scene;
  // 3 品項與成分
  r.product = null; r.ings = [];
  const fIng = fixed('f-ing', t);
  if (r.pureHealth) {
    r.ings = []; r.product = null;
  } else if (C && (C.ing || C.product)) {
    // 自訂主題對到自家品項或成分
    const p = C.product && T.brand === '自家品項' ? D.products.find(x => x.name === C.product) : null;
    if (p) { r.product = p; used.add('product', t, p.name, 5) }
    else if (T.brand === '自家品項' && D.products.length) { const q = D.products.filter(x => x.ing === C.ing); if (q.length) { r.product = pick(q); used.add('product', t, r.product.name, 5) } }
    r.ings = [C.ing];
  } else if (C && C.free) r.ings = [];
  else if (T.brand === '自家品項' && D.products.length) {
    const fp = fixed('f-product', t);
    const pn = fp || pickLeast(D.products.map(x => x.name), 'product', t, used);
    const p = D.products.find(x => x.name === pn) || D.products[0];
    r.product = p; r.ings = [p.ing]; used.add('product', t, p.name, 5);
  } else if (fIng) r.ings = [fIng];
  else {
    const want = S.ing === '要' || (S.ing === '可' && Math.random() >= T.none);
    if (want) { const nm = pickLeast(Object.keys(D.ings), 'ing', t, used); if (nm) r.ings = [nm] }
  }
  // 比較類情境一定兩個；其他情境依類型機率
  // 具體的自訂主題只在比較類情境才配第二個成分，避免焦點分散
  if (r.ings.length === 1 && (PAIR_SCENE_RE.test(S.name) || (!r.product && !(C && C.narrow) && Math.random() < T.pair))) {
    const a = D.ings[r.ings[0]];
    let cmp = a ? a.cmp : [];
    if (/複合/.test(S.name) && a) cmp = Object.values(D.ings).filter(x => x.name !== a.name && x.sys.some(s => a.sys.includes(s)) && !a.cmp.includes(x.name)).map(x => x.name);
    if (cmp.length) r.ings.push(pick(cmp));
  }
  r.ings.forEach(i => used.add('ing', t, i, 5));
  // 4 痛點：要跟成分的身體狀況對得上
  const fPain = fixed('f-pain', t);
  r.pain = null;
  const wantPain = fPain || (!(C && C.narrow) && (S.pain === '要' || (S.pain === '可' && Math.random() < .5)));
  if (fPain) r.pain = fPain;
  else if (wantPain) {
    const sys = new Set(r.ings.flatMap(i => D.ings[i] ? D.ings[i].sys : []));
    let pp = sys.size ? D.pains.filter(p => sys.has(p.sys)) : D.pains;
    if (!pp.length) pp = sys.size ? [] : D.pains;
    r.pain = pp.length ? pickLeast(pp.map(p => p.text), 'pain', t, used) : null;
  }
  if (r.pain) used.add('pain', t, r.pain, 5);
  // 5 語氣、排版
  let tp = D.tones.filter(x => !x.tags.length || x.tags.includes(r.tag)); if (!tp.length) tp = D.tones;
  r.tone = $('f-tone').value !== R ? $('f-tone').value : pickLeast(tp.map(x => x.text), 'tone', t, used); used.add('tone', t, r.tone, 5);
  const lay = pickLeast(D.layouts.map(x => x.name), 'layout', t, used); r.layout = D.layouts.find(x => x.name === lay); used.add('layout', t, lay, 5);
  // 6 字數：疑問、討論 40–100 字；心得 200–300 字
  const lv = $('f-len').value; let lo, hi;
  if (lv !== R) { const m = lv.match(/(\d+)–(\d+)/); lo = +m[1]; hi = +m[2] }
  else if (r.share) [lo, hi] = Math.random() < .5 ? [120, 180] : [180, 260];
  else if (r.tag === '疑問') [lo, hi] = wpick([[45, 65], [65, 90], [90, 115]], x => ({45: 35, 65: 45, 90: 20})[x[0]]);
  else [lo, hi] = wpick([[55, 80], [80, 110], [110, 145]], x => ({55: 35, 80: 45, 110: 20})[x[0]]);
  r.len = Math.round((lo + Math.random() * (hi - lo)) / 5) * 5;
  r.lines = Math.max(2, Math.min(r.share ? 14 : 7, Math.round(r.len / (r.share ? 22 : 16))));
  // 短文只講一件事：方向＋成分；痛點只在情境需要時才帶
  if (!r.share && r.len <= 65 && r.pain && S.pain !== '要' && !fPain) r.pain = null;
  // 7 結尾
  // 情境說明本身是在問（問是不是正常、問大家…）的討論文也一定要問
  r.askEnd = r.tag === '疑問' ? true : r.tag === '討論' ? (/問/.test(S.dir + S.desc) || Math.random() < .5) : false;
  // 8 品牌（受管理者設定的「產品討論比」控制）
  r.bodyBrand = null; r.cBrand = 0; r.cOwn = 0; r.fishOwnProduct = null;
  const neg = S.neg;
  const prodRatio = getProdRatio();
  if (r.pureHealth) {
    // 空包、閒聊：完全不談保健品與品牌
    r.product = null; r.bodyBrand = null; r.cBrand = 0; r.cOwn = 0;
  } else if (T.brand === '自家品項' && r.product) {
    if (prodRatio <= 0) {
      r.product = null; r.ownMode = 'none';
    } else {
      // 正文直提自家品項的機率依管理者設定的「產品討論比」；其餘由推文帶出
      r.ownMode = neg && T.push ? 'comment' : !T.push ? 'body' : (Math.random() < prodRatio ? 'body' : 'comment');
      if (r.ownMode === 'body') r.bodyBrand = 'own';
      else r.cOwn = wpick([1, 2, 3], x => ({1: 45, 2: 40, 3: 15})[x]);
    }
  } else if (!neg) {
    if (T.brand === '市售品牌可選' && Math.random() < T.market * (prodRatio / 0.5)) r.bodyBrand = 'market';
    // 品牌釣魚（不提品牌）：正文只講成分；推文依「產品討論比」帶出符合內容相關的營養師輕食產品（或市售品牌）
    if (T.push && Math.random() < prodRatio) {
      const matchedOwn = matchOwnProductsFor(r.ings, r.pain);
      if (matchedOwn.length && Math.random() < 0.75) {
        r.fishOwnProduct = pickLeast(matchedOwn.map(p => p.name), 'product', t, used);
        r.fishOwnProduct = matchedOwn.find(p => p.name === r.fishOwnProduct) || matchedOwn[0];
        used.add('product', t, r.fishOwnProduct.name, 5);
        r.cOwn = wpick([1, 2], x => ({1: 65, 2: 35})[x]);
      } else {
        r.cBrand = pick([1, 1, 2]);
      }
    }
  }
  r.ownWay = r.share ? '自己在吃' : pick(['觀望中，還沒買', '朋友推薦的', '剛開始吃還不知道效果']);
  // 9 標題
  r.titleStyle = r.share ? '講自己的感受或結果，不要寫有效、改善這種保證' : r.askEnd ? pick(['用問句直接問想知道的事', '用「有人…嗎」問', ...(r.ings.length ? ['用「…真的有感嗎」這種質疑口吻'] : [])]) : pick(['描述自己的狀況', '講一句看法或發現', '講一個小煩惱']);
  r.title = r.titleStyle; used.add('title', t, r.title, 5);
  r.tLen = r.len <= 65 ? [7, 13] : wpick([[8, 12], [11, 15], [14, 18]], x => ({8: 40, 11: 40, 14: 20})[x[0]]);
  // 10 推文
  r.push = T.push;
  if (r.push) {
    r.cBoo = Math.random() < .08 ? 1 : 0; r.cNeu = pick([0, 1, 1, 1, 2]); r.cPush = 10 - r.cBoo - r.cNeu;
    r.wave1 = wpick([4, 5, 6, 7], x => ({4: 12, 5: 42, 6: 36, 7: 10})[x]);
    const PURE_ST = [
      {k: 'life', w: 20, d: '分享自己平常的作息或飲食習慣，講一個具體做法'},
      {k: 'self', w: 18, d: '講自己遇過類似狀況的生活經驗或體感'},
      {k: 'short', w: 15, d: '很短地講一句自己的生活觀察或結論'},
      {k: 'follow', w: 12, d: '接前一則推文的話，補一句自己的看法'},
      {k: 'joke', w: 10, d: '開個小玩笑或輕鬆吐槽一下生活習慣'},
      {k: 'doctor', w: 10, d: '提醒不舒服或狀況持續的話可以去給醫生看，一句帶過'},
      {k: 'habit_neg', w: 8, d: '講自己以前某個習慣沒做好或太晚改的經驗'},
      {k: 'ask_detail', w: 7, d: '問發文者一個跟這篇話題相關的具體細節，用問句'},
    ];
    const SUPP_ST = [
      {k: 'self', w: 16, d: r.share ? '講自己也吃過類似的東西，感受跟發文者一樣或不一樣' : '講自己吃過的一個具體感受'},
      {k: 'tip', w: 13, d: '補一個實用的吃法提醒，例如飯前飯後或要持續觀察'},
      {k: 'life', w: 14, d: '提醒作息或飲食也很重要，講一個具體的習慣'},
      {k: 'short', w: 12, d: '很短地講一個自己的結論'},
      {k: 'follow', w: 10, d: '接前一則推文的話，補一句自己的看法'},
      {k: 'price', w: 8, d: '講一個價格、包裝或日常花費的考量'},
      {k: 'joke', w: 7, d: '開個小玩笑或輕鬆吐槽一下'},
      {k: 'doctor', w: r.pain ? 6 : 3, d: '提醒狀況嚴重的話先去檢查或看醫生，一句帶過'},
      {k: 'doubt', w: 5, d: '從花費或實際體感角度提出疑問，不要像衛教'},
      {k: 'neg', w: 5, d: '講自己吃過覺得沒感覺或不合適的經驗'},
    ].filter(s => s.w > 0);
    const ST = r.pureHealth ? PURE_ST : SUPP_ST;
    const BOO = r.pureHealth ? ['habit_neg', 'joke'] : ['doubt', 'neg', 'joke'];
    const NEU_KEYS = r.pureHealth ? ['life', 'short', 'doctor', 'habit_neg'] : ['tip', 'life', 'price', 'short', 'doctor'];
    const slots = [...Array(r.cBoo).fill('噓|'), ...Array(r.cNeu).fill('→|'), ...Array(r.cPush).fill('推|')];
    for (let i = slots.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [slots[i], slots[j]] = [slots[j], slots[i]] }
    const cnt = {}; const usedDesc = new Set(); let prev = '';
    const askAt = !r.pureHealth && Math.random() < .25 ? rint(2, 9) : -1;
    r.cPlan = slots.map((pf, i) => {
      if (i === askAt && pf !== '噓|') {
        const d = '問發文者一個具體細節，用問句';
        if (!usedDesc.has(d)) { prev = 'ask'; usedDesc.add(d); return {pf, d} }
      }
      const maxPerKey = k => (k === 'self' && !r.pureHealth) ? 1 : 1;
      let pool = ST.filter(s => (cnt[s.k] || 0) < maxPerKey(s.k) && !usedDesc.has(s.d) && s.k !== prev && (i > 0 || s.k !== 'follow'));
      if (pf === '噓|') {
        const bPool = pool.filter(s => BOO.includes(s.k));
        pool = bPool.length ? bPool : ST.filter(s => BOO.includes(s.k) && !usedDesc.has(s.d));
        if (!pool.length) pool = ST.filter(s => BOO.includes(s.k));
      }
      if (pf === '→|') {
        const nPool = pool.filter(s => NEU_KEYS.includes(s.k));
        pool = nPool.length ? nPool : ST.filter(s => NEU_KEYS.includes(s.k) && !usedDesc.has(s.d));
        if (!pool.length) pool = ST.filter(s => NEU_KEYS.includes(s.k));
      }
      if (!pool.length) pool = ST.filter(s => !usedDesc.has(s.d));
      if (!pool.length) pool = ST;
      const s = wpick(pool, x => x.w);
      cnt[s.k] = (cnt[s.k] || 0) + 1;
      usedDesc.add(s.d);
      prev = s.k;
      return {pf, d: s.d};
    });
    // 品牌推文：放在推| 的位置，不放第一則
    const free = r.cPlan.map((c, i) => i).filter(i => i >= 1 && r.cPlan[i].pf === '推|' && !/問句/.test(r.cPlan[i].d));
    const targetOwnProd = r.product || r.fishOwnProduct;
    if (r.cOwn && targetOwnProd) {
      const at = sample(free, Math.min(r.cOwn, free.length)).sort((a, b) => a - b);
      // 第一則講自己吃的感受或規格；第二則若緊接在後，用「營養師輕食+1」接話
      const brandWord = targetOwnProd.brand || '營養師輕食';
      at.forEach((i, j) => {
        const d = j === 0 ? `說自己在吃「${targetOwnProd.name}」，講一個具體的感受或規格數字，一句帶過，不要像業配`
          : at[j - 1] === i - 1 ? `接上一則，用「${brandWord}+1」開頭，再補一句自己的經驗`
          : `也提到「${targetOwnProd.name}」，講一個小細節（價格、顆粒大小、味道、買給家人吃）`;
        r.cPlan[i] = {pf: '推|', d};
      });
      r.cOwnAt = at;
      r.cOwnProdName = targetOwnProd.name;
    } else if (r.cBrand) {
      const at = sample(free, Math.min(r.cBrand, free.length));
      at.forEach(i => { r.cPlan[i] = {pf: '推|', d: '提一個自己吃過的市售品牌加品項，講一個感受'} });
    }
  }
  r.avoidPhr = sample(TEAM_PHRASES, 3);
  r.punct = wpick(['space', 'full', 'line'], k => ({space: 40, full: 32, line: 28})[k]);
  r.qmark = r.punct === 'full' && Math.random() < .55 ? '？' : '?';
  r.dots = Math.random() < .15; r.paren = Math.random() < .15;
  r.emo = Math.random() < .11 ? pick(['QQ', 'XD', '@@', '==']) : null;
  r.examples = pickExamples(r);
  return r;
}

/* ---------- 範例挑選 ---------- */
function exBody(x) { const L = x.split('\n'); const i = L.findIndex((l, k) => k > 0 && /^(推|噓)\|/.test(l)); return L.slice(1, i < 0 ? L.length : i).join('\n').trim() }
function cleanEx(x) {
  let inC = false;
  return x.split('\n').map(l => {
    if (/^(推|噓)\|/.test(l)) inC = true;
    if (!inC || !l.trim()) return l;
    const b = l.replace(/^(推|噓)\|\s*/, '').replace(/\s*\+1\s*$/, '').trim();
    return FILLER.has(b) || b.length <= 1 ? null : l;
  }).filter(l => l !== null).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}
// 範例只取正文（不寫推文的類型用）
const exNoComments = x => { const L = x.split('\n'); const k = L.findIndex((m, j) => j > 0 && /^(推|噓)\|/.test(m)); return (k < 0 ? L : L.slice(0, k)).join('\n').replace(/\n+$/, '').trim() };
function pickExamples(r) {
  if (!D.lib.length) return [];
  const own = D.ownBrands.filter(Boolean);
  const hasOwn = x => own.some(b => x.includes(b));
  const score = e => {
    // 沒有要提自家品項的文，不挑提到自家品牌的範例（避免 AI 跟著寫）
    if (!r.product && !r.fishOwnProduct && hasOwn(e.x)) return -99;
    // 純養生類型（空包、閒聊）：排除提到保健食品品類或品牌的範例
    if (r.pureHealth && (hasOwn(e.x) || /魚油|葉黃素|益生菌|膠原蛋白|B群|瑪卡|UC-?II|葡萄糖胺|蔓越莓|苦瓜胜肽|酵素|NMN|保健品|保健食品|維他命/.test(e.x))) return -99;
    let s = 0;
    if ((TAG_GROUP[e.t] || e.t) === r.tag) s += 5;
    if (e.t === r.dtag) s += 1;
    if (e.types.includes(r.type)) s += 3;
    if (r.product && hasOwn(e.x)) s += 4;
    if (!r.push && e.types.includes('空包')) s += 2;
    const d = Math.abs(e.n - r.len); s += d < 25 ? 3 : d < 60 ? 1 : -Math.min(8, (d - 60) / 30);
    if (r.ings.some(i => e.x.includes(i))) s += 3;
    if (r.topic) { const ks = r.topic.split(/[\s、,，]+/).filter(k => k.length >= 2); s += 3 * ks.filter(k => e.x.includes(k)).length }
    if (r.pain && e.x.includes(r.pain.slice(0, 2))) s += 1;
    return s + Math.random() * 2.5;
  };
  const ranked = D.lib.map(e => [score(e), e]).filter(x => x[0] > -50).sort((a, b) => b[0] - a[0]);
  const out = []; const usedT = new Set();
  for (const [, e] of ranked) { const k = e.x.split('\n')[0]; if (usedT.has(k)) continue; usedT.add(k); out.push(e); if (out.length === 2) break }
  return out.map(e => cleanEx(r.push ? e.x : exNoComments(e.x)));
}

/* ================= 組指令 ================= */
function promptText(r) {
  const ban = [...new Set([...D.ban, ...$('f-ban').value.split(/[,，、\n]/).map(s => s.trim()).filter(Boolean)])];
  const kw = $('f-kw').value.split(/[,，、\n]/).map(s => s.trim()).filter(Boolean);
  const note = $('f-note').value.trim();
  const S = r.scene; const L = [];
  const own = D.ownBrands.filter(Boolean);
  L.push(`你是台灣 PTT 養生板（Regimen）的板友，照下面的主題發一篇文${r.push ? '，再寫底下的推文' : ''}。`);
  L.push('整篇放在一個 ``` 程式碼區塊裡輸出，保留所有換行和空行，區塊外不要加任何說明；若同一則訊息一次收到多篇指令，請逐篇依序各自輸出獨立的 ``` 程式碼區塊。');
  L.push('這篇和這個對話裡之前寫過的任何文章都無關：不要沿用前面文章的開頭、格式、句型或推文寫法。');
  L.push('');
  L.push('【主題】');
  const CT = r.custom;
  if (CT && CT.topic && !CT.sameAsIng) L.push(`主題：${CT.topic}；整篇圍繞這個主題寫${CT.free ? '，提到的成分或說法要符合一般營養常識，不確定的事用「聽說」「看到有人說」帶過' : ''}`);
  if (r.pureHealth) {
    L.push('主題限制（純養生／健康話題）：這篇完全不談任何保健食品、保健品類（如魚油、益生菌、葉黃素、B群、膠原蛋白等）或任何品牌；只聊日常飲食、生活作息、運動習慣、中醫調理、身體小毛病或季節流行病');
  } else if (r.ings.length === 2) L.push(/複合/.test(S.name) ? `成分：${r.ings[0]}，想再搭配${r.ings[1]}` : `成分：${r.ings[0]}跟${r.ings[1]}`);
  else if (r.ings.length) L.push(`成分：${r.ings[0]}`);
  else if (CT && CT.free && CT.topic) L.push('成分：照主題發揮；要提到成分的話只提一個，而且要跟主題合理對應');
  else L.push('成分：不指定，照方向發揮；要提到成分的話只提一個，而且要跟內容合理對應');
  if (r.pain) L.push(r.share ? `之前的困擾：${r.pain}，用一般人的講法帶過，第一句要加「之前」「前陣子」這種過去的時間` : `困擾：${r.pain}。用一般人的講法講一句就好，它是下面方向裡的具體例子，不是另一個題目`);
  if (S.custom) { L.push(`方向：${S.dir}`); L.push('整篇只講這個方向，不要照抄這句話當標題') }
  else { L.push(`方向：${S.dir}。說明：${S.desc}`); L.push('說明只是參考，不要照抄用詞，也不要寫得太戲劇化；整篇只講這個方向，方向名稱不要直接寫進標題') }
  if (/時節|季節/.test(S.name)) L.push(`季節以現在的${SEASON_NAME(MONTH)}為準`);
  // 品牌
  if (r.product) {
    if (r.ownMode === 'body') L.push(r.share ? `正文要自然提到自己在吃的「${r.product.name}」，講真實的感受，有優點也有一個小缺點，不要寫成業配` : `正文要自然提到「${r.product.name}」，身分是${r.ownWay}，對它有一個具體的疑問；不要寫成業配`);
    else L.push(`標題和正文都不要提任何品牌，品牌留給推文；正文只講${r.ings[0]}這個成分`);
  } else if (r.pureHealth) {
    L.push(`標題、正文與推文都嚴禁出現任何保健食品品牌（包含${own.join('、')}）以及任何保健食品品類或成分名稱（如魚油、益生菌、葉黃素、B群、膠原蛋白、鈣片、酵素等）`);
  } else if (r.bodyBrand === 'market') {
    L.push(`正文自然提到 1 到 2 個台灣市面上真的有賣的保健品牌（不要用${own.join('、')}），第一次提到品牌時要帶出品項，讓人看得懂在聊什麼，例如「在看三多跟善存的綜合維他命」`);
  } else L.push(`正文和標題都不要提任何保健品牌${S.neg ? '，這篇是負面的看法，更不能點名任何品牌' : ''}`);
  if (kw.length) L.push(`必提關鍵字：${kw.join('、')}，自然放進標題或正文`);
  if (note) L.push(`補充要求：${note}`);
  L.push('');
  L.push('【寫法】照真實板友發文的樣子寫');
  const typeTitle = CT && CT.topic && !CT.product ? `；標題要讓人看得出在講「${CT.topic}」` : typeOf(r.type).brand === '不提品牌' && r.ings.length ? `；標題要有「${r.ings.join('」或「')}」這個成分名稱` : '';
  L.push(`第一行是標題，開頭用 [${r.dtag || r.tag}]，${r.titleStyle}；標籤後面的標題 ${r.tLen[0]} 到 ${r.tLen[1]} 個字${typeTitle}；不要每篇都用「怎麼辦」「怎麼解」；標題後空一行再寫正文`);
  L.push(`正文約 ${r.len} 字、${r.lines} 行左右；排版：${r.layout.name}，${r.layout.desc}；前後句要接得起來，像一個人在講同一件事`);
  if (r.share) L.push('這是心得文：講自己已經吃過的經驗跟感受，數字和細節要具體；不要向大家發問，也不要求推薦');
  else L.push(`第一行就進入主題，不要鋪陳背景故事；除了上面列的內容，不要交代年齡、職業或其他經歷`);
  if (r.tag === '疑問') L.push('最後一句把想問的事用自己的話丟給大家，不要用「你們覺得呢」「大家怎麼看」這種套話；還沒找到答案，不要寫成已經吃了有效');
  else if (r.tag === '討論') L.push(r.askEnd ? '最後一句丟一個問題給大家，不要用「你們覺得呢」這種套話' : '結尾不用問問題，用自己接下來的打算或還在猶豫的事收掉，不要用大道理或金句總結');
  L.push(`語氣：${r.tone}；這只影響講話方式，不要把語氣寫成文章內容`);
  L.push(`用詞平淡口語，不要比喻、誇飾和作文用語；不要寫「各位版友」「大大」「鄉民」這種裝熟的詞，提到別人就用「大家」「有人」；少用${r.avoidPhr.join('、')}`);
  const PUNCT = {space: '這篇句子裡不加逗號，要停頓就空一格', full: '這篇用全形「，」斷句', line: '這篇每行一個短句，行內不加逗號也不空格，靠換行斷句'};
  L.push(`標點：${PUNCT[r.punct || 'space']}；句尾不用句號；問號用「${r.qmark || '?'}」；${r.dots ? '可以有一處 ... ' : '不要用 ... '}；${r.emo ? `可以用一次「${r.emo}」也可以不用` : '不要用 XD、QQ 這類表情'}；${r.paren ? '可以有一處括號補充' : '不要用括號'}；不要用 emoji`);
  L.push('保健食品不是藥：成分跟身體狀況要符合一般營養常識，不要亂接因果；不要寫治好、根治、預防某種病、可以取代藥物，也不要保證有效；比較嚴重的症狀可以帶一句有去看醫生');
  L.push(`現在是 ${MONTH} 月，${SEASON_NAME(MONTH)}，不要出現不符時間的事，例如${SEASON_OFF[SEASON_NAME(MONTH)].join('、')}`);
  L.push('PTT 用繁體 Big5 編碼：不要用 emoji、簡體字或特殊符號，會變成問號');
  if (ban.length) L.push(`禁用詞：${ban.join('、')}`);
  L.push('');
  if (r.push) {
    L.push('【推文】');
    L.push(`剛好 10 則：正文後空一行寫第一批 ${r.wave1} 則，再空一行寫第二批 ${10 - r.wave1} 則；每則獨立一行，不要編號、條列符號或粗體，寫完自己數一次`);
    L.push(`照下面的安排寫：「推|」「噓|」照寫${r.cBoo ? '，噓文是不認同發文者的想法，語氣可以直但不要人身攻擊' : ''}；「→|」是中立推文，輸出時那一行前面不加任何符號，也不要寫「中立」；冒號後面的說明不要寫進推文`);
    r.cPlan.forEach((c, i) => { if (i === r.wave1) L.push('（這裡空一行，接第二批）'); L.push(`第${i + 1}則 ${c.pf}：${c.d}`) });
    const rules = [
      '10 則講的事都要不一樣；直接回應發文者問題的最多兩則，其他照安排寫',
      '推文是一般網友隨手回，不要像衛教或業配；講原理的推文整串最多一則',
      `每則 25 字以內，大部分 8 到 20 字；像手機隨手打的，停頓多半用空格，偶爾用逗號`,
      r.pureHealth ? `推文也完全不要提任何保健食品、保健品類或品牌（包含${own.join('、')}）` : r.cOwnAt ? `除了安排好提「${r.cOwnProdName}」的那幾則，其他推文不要提任何品牌` : r.cBrand ? `安排好的那則可以提市售品牌，但不要提${own.join('、')}；其他推文不要提品牌` : '推文不要提任何品牌',
      '推文也不能寫治好、根治、保證有效這種話',
      '除了安排好的那一則，其他推文不要用問句；不要用「原PO」稱呼發文者；不要寫單獨一個「+1」「同問」「推推」「蹲」「想知道」這種看不出在回什麼的推文',
      '不要無故加入地名，也不要扮演藥師、醫生、藥局老闆這類特定身分',
      '每則推文就是一行，不要把一則拆成兩行寫',
    ];
    L.push(...sample(rules, rules.length));
  } else L.push('【推文】不要寫推文，正文寫完就結束。');
  if (r.examples.length) {
    L.push('');
    L.push('【範例】以下是過往實際發過的文，只學長度、斷行、語氣' + (r.push ? '和推文的感覺' : '') + '，不要抄內容、標題或句子：');
    r.examples.forEach((x, i) => { L.push(''); L.push(`--- 範例 ${i + 1} ---`); L.push(x) });
  }
  return L.filter((x, i, a) => x !== '' || a[i - 1] !== '').join('\n');
}

/* ================= 卡片 ================= */
let mode = store.get('mode') === 'single' ? 'single' : 'mix';
let tab = store.get('tab') || '';
let mix = {}; try { mix = JSON.parse(store.get('mix') || '{}') || {} } catch (e) { mix = {} }
let cards = [];
let RECS = []; try { RECS = JSON.parse(store.get('hist') || '[]') } catch (e) { RECS = [] }
if (!Array.isArray(RECS)) RECS = [];
let touched = false;
let windowDays = [7, 14, 30].includes(+store.get('win')) ? +store.get('win') : 14;
const recentRecs = () => { const since = Date.now() - windowDays * 864e5; return RECS.filter(x => x.ts >= since) };
let seq = 0;
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

function cardRec(c) { const r = c.r; return {type: c.type, topic: r.topic || '', scene: r.scene.name, ing: r.ings.join('、'), pain: r.pain || '', tone: r.tone, layout: r.layout.name, product: r.product ? r.product.name : '', title: r.title, tag: r.tag} }
function newUsed(except) {
  const U = mkU(); const now = Date.now();
  const addRec = (x, w) => REC_FIELDS.forEach(f => { if (f === 'ing') String(x.ing || '').split('、').filter(Boolean).forEach(i => U.add('ing', x.type, i, w)); else U.add(f, x.type, x[f], w) });
  recentRecs().forEach(x => addRec(x, (now - x.ts) / 864e5 <= 3 ? 2 : 1));
  cards.forEach(c => { if (c !== except) addRec(cardRec(c), 5) });
  return U;
}
function make(t, used, custom) { const r = roll(t, used, custom); return {id: ++seq, uid: uid(), type: t, r, text: promptText(r), pinned: false, fresh: true} }
function plan() {
  if (mode === 'single') { const n = Math.max(1, Math.min(10, +$('f-count').value || 1)); return Array(n).fill(tab) }
  const out = []; D.types.forEach(t => { for (let i = 0; i < (+mix[t.name] || 0); i++) out.push(t.name) }); return out;
}
const todayKey = () => { const d = new Date(); return d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate() };
function saveCards() {
  const data = JSON.stringify({day: todayKey(), cards: cards.map(c => ({uid: c.uid, type: c.type, r: c.r, text: c.text, pinned: c.pinned, copiedAt: c.copiedAt || null}))});
  $('cards-msg').textContent = store.set('cards', data) ? '' : '瀏覽器儲存空間滿了，卡片沒有存起來。可以到複製紀錄清掉舊紀錄。';
}
function restoreCards() {
  try {
    const s = JSON.parse(store.get('cards') || 'null');
    if (!s || s.day !== todayKey() || !Array.isArray(s.cards) || !s.cards.length) return false;
    cards = s.cards.map(c => ({...c, id: ++seq, fresh: false})); touched = true; draw(); return true;
  } catch (e) { return false }
}
function generate() {
  if (!ready) return;
  touched = true;
  const kept = cards.filter(c => c.pinned || c.copiedAt);
  cards = [...kept];
  const want = plan();
  kept.forEach(p => { const i = want.indexOf(p.type); if (i > -1) want.splice(i, 1) });
  const used = newUsed();
  // 自訂主題對到自家品項：整批寫成自家品項類型的文
  const C = customNow();
  const ownT = D.types.find(x => x.brand === '自家品項');
  const list2 = want.map(t => C && C.product && ownT ? ownT.name : t);
  list2.filter(t => typeOf(t) && scenesFor(t).length).forEach(t => cards.push(make(t, used, C)));
  updateTopicInfo();
  draw(); saveCards();
}
function regenOne(card) {
  if (!ready) return;
  touched = true;
  // 已複製的卡片重抽＝這篇不用了，從紀錄移除
  if (card.copiedAt && RECS.some(x => x.id === card.uid)) { RECS = RECS.filter(x => x.id !== card.uid); saveRecs(); drawHist(); drawPool() }
  const nc = make(card.type, newUsed(card), card.r.custom || null);
  cards[cards.indexOf(card)] = nc; draw(); saveCards();
}
const fmtTime = ts => { const d = new Date(ts); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') };
function highlight(t) { return esc(t).replace(/^(【[^】]+】)/gm, '<span class="k">$1</span>').replace(/^(推\||噓\|)/gm, '<span class="d">$1</span>') }
function drawProgress() {
  const el = $('progress'); if (!cards.length) { el.hidden = true; return }
  const done = cards.filter(c => c.copiedAt).length, total = cards.length;
  const start = new Date(); start.setHours(0, 0, 0, 0);
  const mine = RECS.filter(x => x.ts >= start.getTime()).length;
  el.innerHTML = `這批 <b>${done} / ${total}</b> 篇已複製` + (total - done ? `<span class="left">還有 ${total - done} 篇沒複製</span>` : '<span class="pc full">這批都複製完了</span>') + `<span class="hint">今天這台瀏覽器一共複製了 ${mine} 篇${$('f-test').checked ? '（測試模式不計）' : ''}</span>`;
  el.hidden = false;
}
function draw() {
  const box = $('cards'); box.innerHTML = '';
  if (!cards.length) { box.innerHTML = `<p class="note">${ready ? '目前沒有卡片，按「產生指令」。' : '參數池讀進來之後就會產生指令。'}</p>`; drawProgress(); return }
  cards.forEach((c, i) => {
    const r = c.r;
    const el = document.createElement('article'); el.className = 'card' + (c.pinned ? ' pinned' : '') + (c.copiedAt ? ' done' : '') + (c.fresh ? ' new' : ''); c.fresh = false;
    const chips = [['cat', c.type], ['tag', '[' + (r.dtag || r.tag) + ']'], ['', r.scene.name], ['', r.ings.join('＋') || (r.topic ? '' : '不指定成分')]].filter(x => x[1]);
    if (r.custom) chips.splice(1, 0, ['topic', '主題：' + (r.topic || '自訂方向')]);
    if (r.product) chips.push(['own', r.product.name + (r.ownMode === 'comment' ? '（推文）' : '')]);
    else if (r.fishOwnProduct && r.cOwnAt) chips.push(['own', r.fishOwnProduct.name + '（釣魚推文）']);
    if (c.copiedAt) chips.unshift(['donechip', '已複製 ' + fmtTime(c.copiedAt)]);
    const head = document.createElement('div'); head.className = 'card-head';
    head.innerHTML = '<span class="no">#' + String(i + 1).padStart(2, '0') + '</span>' + chips.map(([k, v]) => '<span class="chip ' + k + '">' + esc(v) + '</span>').join('');
    const sub = document.createElement('div'); sub.className = 'card-sub';
    sub.textContent = [r.pain || '', '語氣：' + r.tone, r.layout.name, '約 ' + r.len + ' 字', r.push ? '推文 10 則' : '不寫推文'].filter(Boolean).join(' · ');
    const tools = document.createElement('div'); tools.className = 'card-tools';
    const msg = document.createElement('span'); msg.className = 'copied';
    const bPin = document.createElement('button'); bPin.type = 'button'; bPin.className = 'ghost small'; bPin.textContent = c.pinned ? '已保留' : '保留'; bPin.setAttribute('aria-pressed', c.pinned);
    bPin.onclick = () => { touched = true; c.pinned = !c.pinned; draw(); saveCards() };
    const bRe = document.createElement('button'); bRe.type = 'button'; bRe.className = 'ghost small'; bRe.textContent = '重抽'; bRe.disabled = c.pinned || !ready;
    bRe.onclick = () => {
      if (c.copiedAt && bRe.dataset.confirm !== '1') { bRe.dataset.confirm = '1'; bRe.textContent = '確定重抽？'; msg.textContent = '這篇會從紀錄移除'; setTimeout(() => { bRe.dataset.confirm = ''; bRe.textContent = '重抽'; msg.textContent = '' }, 3000); return }
      regenOne(c);
    };
    const bCp = document.createElement('button'); bCp.type = 'button'; bCp.className = c.copiedAt ? 'ghost small' : 'copy-main small'; bCp.textContent = c.copiedAt ? '再複製一次' : '複製指令';
    bCp.onclick = () => copy(c, msg, el);
    tools.append(msg, bPin, bRe, bCp); head.appendChild(tools);
    const det = document.createElement('details'); det.className = 'prompt'; if (c.open) det.open = true; det.ontoggle = () => { c.open = det.open };
    const sm = document.createElement('summary'); sm.textContent = '查看指令內容';
    const pre = document.createElement('pre'); pre.className = 'term'; pre.innerHTML = highlight(c.text);
    det.append(sm, pre); el.append(head, sub, det); box.appendChild(el);
  });
  drawProgress();
}
function copyAll() {
  if (!cards.length) return;
  const allText = cards.map((c, i) => `【第 ${i + 1} 篇｜${c.type}】\n${c.text}`).join('\n\n====================\n\n');
  const elMsg = $('copy-all-msg');
  const markAll = () => {
    // 觸發下方每張卡片的「複製指令」按鈕邏輯，同步標記已複製、寫入複製紀錄與更新狀態
    const btns = document.querySelectorAll('#cards .card .card-tools button.copy-main, #cards .card .card-tools button.ghost.small:last-child');
    if (btns.length === cards.length) {
      btns.forEach(b => b.click());
    } else {
      const now = Date.now();
      cards.forEach(c => { if (!c.copiedAt) c.copiedAt = now; log(c); });
      saveCards();
      draw();
    }
    if (elMsg) {
      elMsg.textContent = `已複製全部 ${cards.length} 篇指令（並同步執行每篇複製）`;
      setTimeout(() => { elMsg.textContent = ''; }, 1800);
    }
  };
  try {
    navigator.clipboard.writeText(allText).then(markAll, () => {
      const ta = document.createElement('textarea'); ta.value = allText; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); markAll(); } catch (e) {}
      document.body.removeChild(ta);
    });
  } catch (e) {}
}

function copy(c, msg, el) {
  const markDone = () => { if (!c.copiedAt) c.copiedAt = Date.now(); log(c); saveCards() };
  const ok = () => { msg.textContent = '已複製'; markDone(); setTimeout(draw, 700) };
  const fb = () => {
    const dd = el.querySelector('details'); if (dd) dd.open = true;
    const pre = el.querySelector('pre'); const rg = document.createRange(); rg.selectNodeContents(pre); const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
    msg.textContent = '已選取，請按 Ctrl/⌘+C'; markDone();
  };
  try { navigator.clipboard.writeText(c.text).then(ok, fb) } catch (e) { fb() }
}

/* ================= 紀錄（只存在這台瀏覽器） ================= */
function saveRecs() { if (!store.set('hist', JSON.stringify(RECS))) { RECS = RECS.slice(0, 150); store.set('hist', JSON.stringify(RECS)) } }
function log(c) {
  touched = true;
  if ($('f-test').checked || RECS.some(x => x.id === c.uid)) return;
  const r = c.r;
  RECS.unshift({id: c.uid, ...cardRec(c), ts: Date.now(), sum: [c.type, r.topic ? '主題:' + r.topic : '', '[' + (r.dtag || r.tag) + ']', r.scene.name, r.ings.join('＋'), r.product ? r.product.name : ''].filter(Boolean).join(' / '), text: c.text});
  RECS = RECS.slice(0, 300); saveRecs(); drawHist(); drawPool(); drawProgress();
}
function drawHist() {
  $('hist-title').textContent = `複製紀錄（${RECS.length}）`;
  const box = $('hist-list'); box.innerHTML = '';
  RECS.slice(0, 120).forEach(h => {
    const row = document.createElement('div'); row.className = 'hist-item';
    const tm = document.createElement('time'); tm.textContent = fmtDate(h.ts);
    const sp = document.createElement('span'); sp.textContent = h.sum || ''; sp.title = sp.textContent;
    const tools = document.createElement('div'); tools.className = 'inline';
    if (h.text) { const b = document.createElement('button'); b.type = 'button'; b.className = 'ghost small'; b.textContent = '再複製'; b.onclick = () => { try { navigator.clipboard.writeText(h.text).then(() => { b.textContent = '已複製'; setTimeout(() => b.textContent = '再複製', 1400) }, () => { b.textContent = '無法複製' }) } catch (e) { b.textContent = '無法複製' } }; tools.appendChild(b) }
    const del = document.createElement('button'); del.type = 'button'; del.className = 'ghost small'; del.textContent = '移除';
    del.onclick = () => { if (del.dataset.confirm !== '1') { del.dataset.confirm = '1'; del.textContent = '確定移除？'; setTimeout(() => { del.dataset.confirm = ''; del.textContent = '移除' }, 2500); return } RECS = RECS.filter(x => x !== h); saveRecs(); drawHist(); drawPool(); drawProgress() };
    tools.appendChild(del); row.append(tm, sp, tools); box.appendChild(row);
  });
  if (!RECS.length) box.innerHTML = '<p class="hint">還沒有紀錄。按卡片上的「複製指令」就會記一筆。</p>';
}
function resetRecords() {
  const range = $('reset-range').value, btn = $('reset-go'), msg = $('reset-msg');
  const start = new Date(); start.setHours(0, 0, 0, 0);
  const targets = RECS.filter(x => range === 'all' || x.ts >= start.getTime());
  if (!targets.length) { msg.textContent = '沒有符合的紀錄'; return }
  if (btn.dataset.confirm !== '1') { btn.dataset.confirm = '1'; btn.textContent = `確定刪除 ${targets.length} 筆？`; msg.textContent = '刪除後無法復原，再按一次才會執行'; setTimeout(() => { btn.dataset.confirm = ''; btn.textContent = '清除本機紀錄' }, 4000); return }
  btn.dataset.confirm = ''; btn.textContent = '清除本機紀錄';
  const ids = new Set(targets.map(x => x.id)); RECS = RECS.filter(x => !ids.has(x.id)); saveRecs(); drawHist(); drawPool(); drawProgress();
  msg.textContent = `已刪除 ${targets.length} 筆`;
}
function drawPool() {
  const rec = recentRecs();
  const st = [[`近 ${windowDays} 天已用`, rec.length], ['文章類型', D.types.length], ['自家品項', D.products.length], ['成分', Object.keys(D.ings).length], ['痛點', D.pains.length], ['情境', D.scenes.length], ['語氣', D.tones.length], ['範例文', D.lib.length]];
  $('pool-stats').innerHTML = st.map(([k, v]) => `<div class="stat"><b>${v}</b><span>${esc(k)}</span></div>`).join('');
  $('pool-warn-box').hidden = !poolWarns.length;
  $('pool-warn-title').textContent = `Excel 有 ${poolWarns.length} 個地方要檢查`;
  $('pool-warns').innerHTML = poolWarns.map(w => '<li>' + esc(w) + '</li>').join('');
}

/* ================= 初始化 ================= */
function init() {
  $('mode-single').onclick = () => { mode = 'single'; store.set('mode', mode); syncMode(); generate(); updateTopicInfo() };
  $('mode-mix').onclick = () => { mode = 'mix'; store.set('mode', mode); syncMode(); generate(); updateTopicInfo() };
  $('preset-daily').onclick = () => { D.types.forEach(t => mix[t.name] = t.daily); store.set('mix', JSON.stringify(mix)); syncTabs(); generate() };
  [['f-ban', 'ban'], ['f-kw', 'kw'], ['f-note', 'note']].forEach(([i, k]) => { $(i).value = store.get(k) || ''; $(i).addEventListener('input', () => store.set(k, $(i).value)) });
  { const pr = $('f-prod-ratio'), pv = $('prod-ratio-val');
    if (pr && pv) {
      const savedPr = store.get('prodRatio');
      if (savedPr !== null && savedPr !== '') pr.value = savedPr;
      pv.textContent = pr.value + '%';
      pr.addEventListener('input', () => { pv.textContent = pr.value + '%'; store.set('prodRatio', pr.value); });
      pr.addEventListener('change', () => { if (ready) generate(); });
    }
  }
  $('form').addEventListener('change', e => { if (e.target.tagName === 'SELECT') { e.target.classList.toggle('fixed', e.target.value !== R); updateBadge() } });
  $('form').addEventListener('submit', e => { e.preventDefault(); generate() });
  $('regen').onclick = generate;
  $('clearpin').onclick = () => { cards.forEach(c => c.pinned = false); draw(); saveCards() };
  if ($('copy-all')) $('copy-all').onclick = copyAll;
  $('reset').onclick = () => { document.querySelectorAll('#adv select').forEach(s => { s.value = R; s.classList.remove('fixed') }); updateBadge() };
  $('reset-go').onclick = resetRecords;
  { const tst = $('f-test'); try { tst.checked = sessionStorage.getItem(KEY + 'test') === '1' } catch (e) {}
    const sync = () => { $('testbar').hidden = !tst.checked; drawProgress(); try { sessionStorage.setItem(KEY + 'test', tst.checked ? '1' : '0') } catch (e) {} };
    tst.addEventListener('change', sync); $('test-off').onclick = () => { tst.checked = false; sync() }; sync() }
  $('f-win').value = String(windowDays);
  $('f-win').addEventListener('change', () => { windowDays = +$('f-win').value; store.set('win', String(windowDays)); drawPool() });
  { const cur = new Date().getMonth() + 1, el = $('f-month');
    for (let m = 1; m <= 12; m++) { const o = document.createElement('option'); o.value = String(m); o.textContent = m + ' 月' + (m === cur ? '（本月）' : ''); el.appendChild(o) }
    el.value = String(cur); el.addEventListener('change', () => { MONTH = +el.value; generate() }) }
  ['f-topic', 'f-dir'].forEach(i => $(i).addEventListener('input', updateTopicInfo));
  $('topic-clear').onclick = () => { $('f-topic').value = ''; $('f-dir').value = ''; updateTopicInfo() };
  $('pool-refresh').onclick = loadPool;
  const fileIn = $('pool-file');
  [$('pool-pick'), $('pick-big')].forEach(b => b.onclick = () => fileIn.click());
  fileIn.addEventListener('change', () => { onPickFile(fileIn.files[0]); fileIn.value = '' });
  $('go').disabled = true;
  syncMode(); drawHist();
  if (!restoreCards()) draw();
  drawPool(); loadPool();
}
init();
