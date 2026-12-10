/* 霸凌事件表件產生器 — 所有資料只存在本機瀏覽器（localStorage），文件在瀏覽器內產生，不連外。 */
{
'use strict';

/* ---------- 小工具 ---------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
const ID_RE = /^[a-z0-9]{4,24}$/i;
const WEEK = '日一二三四五六';
const CNUM = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
const pad = (n) => String(n).padStart(2, '0');
let toastTimer;
function toast(msg, { ms = 4500, label, action } = {}) {
  const t = $('#toast'); $('#toastMsg').textContent = msg;
  const b = $('#toastAct'); b.hidden = !action; b.textContent = label || ''; b.onclick = action ? () => { t.classList.remove('show'); action(); } : null;
  t.classList.add('show'); clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), ms);
}

/* 日期 */
function parseISO(s) { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; }
const toISO = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const isoToday = () => toISO(new Date());
const dateOK = (s) => { const d = parseISO(s); return !!d && d.getFullYear() >= 2000 && d.getFullYear() <= 2100; };
const roc = (s) => { const d = parseISO(s); return d ? `${d.getFullYear() - 1911}年${d.getMonth() + 1}月${d.getDate()}日` : ''; };
const rocYear = (s) => { const d = parseISO(s); return d ? String(d.getFullYear() - 1911) : ''; };
// 回執「填寫日期」的年份：家長填寫期間（收到通知～繳回期限）在同一年就自動帶入，跨年則留空讓家長手寫
function fillYear(I, p) {
  const from = dateOK(I.收件日期) ? I.收件日期 : isoToday();
  const to = dateOK(I.繳回期限) ? I.繳回期限 : dateOK(p.日期) ? p.日期 : from;
  const a = from <= to ? from : to;
  return rocYear(a) === rocYear(to) ? rocYear(to) : '＿＿＿';
}
const wk = (s) => { const d = parseISO(s); return d ? WEEK[d.getDay()] : ''; };
const rocW = (s) => (s ? `${roc(s)}（${wk(s)}）` : '');
const rocDT = (s) => (s ? `${roc(s)} ${s.slice(11, 16)}` : '');
function schoolYearOf(s) { const d = parseISO(s) || new Date(); return String(d.getFullYear() - 1911 - (d.getMonth() + 1 >= 8 ? 0 : 1)); }
function semesterOf(s) { const d = parseISO(s) || new Date(); const m = d.getMonth() + 1; return m >= 8 || m === 1 ? '一' : '二'; }
function addDays(s, n) { const d = parseISO(s); if (!d) return ''; d.setDate(d.getDate() + n); return toISO(d); }
function addMonths(s, n) { const d = parseISO(s); if (!d) return ''; const day = d.getDate(); d.setDate(1); d.setMonth(d.getMonth() + n); const last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate(); d.setDate(Math.min(day, last)); return toISO(d); }
function addHours(dt, h) { const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(dt || ''); if (!m) return ''; const d = new Date(+m[1], +m[2] - 1, +m[3], +m[4] + h, +m[5]); return `${toISO(d)}T${pad(d.getHours())}:${pad(d.getMinutes())}`; }
const daysBetween = (a, b) => Math.round((parseISO(b) - parseISO(a)) / 864e5);
function timeParts(t) {
  if (!/^\d{1,2}:\d{2}/.test(t || '')) return { 時段: '', 時: '', 分: '' };
  const [h, m] = t.split(':').map(Number);
  return { 時段: h < 12 ? '上午' : h === 12 ? '中午' : '下午', 時: String(h % 12 === 0 ? 12 : h % 12), 分: pad(m) };
}
const tmText = (t) => { const p = timeParts(t); return p.時段 ? `${p.時段}${p.時}時${p.分}分` : ''; };
function addMinutes(t, n) { if (!/^\d{1,2}:\d{2}/.test(t || '')) return ''; const [h, m] = t.split(':').map(Number); const x = Math.min(h * 60 + m + n, 23 * 60 + 59); return `${pad(Math.floor(x / 60))}:${pad(x % 60)}`; }
const lines = (s) => String(s || '').split(/\r?\n/).map((x) => x.trim()).filter(Boolean);
const safeName = (s) => String(s || '').replace(/[^\p{L}\p{N} ._-]/gu, '').trim() || '未命名';
// 從 PDF 或 Word 貼上的隱藏控制字元會讓 Word 檔壞掉，先清掉
const clean = (v) => (typeof v !== 'string' ? v : [...v.replace(/\u000B/g, '\n').replace(/[\u0000-\u0008\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')]
  .filter((ch) => !(ch.length === 1 && ch >= '\uD800' && ch <= '\uDFFF')).join(''));
const deepClean = (o) => (Array.isArray(o) ? o.map(deepClean) : o && typeof o === 'object' ? Object.fromEntries(Object.entries(o).map(([k, v]) => [k, deepClean(v)])) : clean(o));
const endDot = (s) => { const t = String(s || '').trim(); return !t || /[。．.！？]$/.test(t) ? t : t + '。'; };

/* ---------- 工作日：人事總處辦公日曆 + 集中維護不上班日 + 本機不上班日 ---------- */
const CAL = window.TW_OFFICE_CALENDAR || {};
const EXTRA = (Array.isArray(window.TW_EXTRA_OFFDAYS) ? window.TW_EXTRA_OFFDAYS : []).filter((x) => x && /^\d{4}-\d{2}-\d{2}$/.test(x.date));
let offCache = null;
function offMap() {
  if (offCache) return offCache;
  const m = new Map();
  Object.values(CAL).forEach((y) => (y.off || []).forEach((d) => m.set(d, '國定假日')));
  EXTRA.forEach((x) => m.set(x.date, x.note || '停班'));
  (S.settings.停班日 || []).forEach((x) => { if (x && /^\d{4}-\d{2}-\d{2}$/.test(x.日期)) m.set(x.日期, x.說明 || '停班'); });
  return (offCache = m);
}
const workSet = () => new Set(Object.values(CAL).flatMap((y) => y.work || []));
function isWorkday(s) {
  if (offMap().has(s)) return false;
  if (workSet().has(s)) return true;
  const d = parseISO(s).getDay(); return d !== 0 && d !== 6;
}
// 始日不算，回傳第 n 個工作日
function addWorkdays(s, n) { let d = s; if (!dateOK(d)) return ''; let k = 0; while (k < n) { d = addDays(d, 1); if (isWorkday(d)) k++; } return d; }
// 從 a 之後到 b（含）有幾個工作日；b 在 a 之前時回傳負數
function workdaysUntil(a, b) {
  if (!dateOK(a) || !dateOK(b)) return null;
  if (b === a) return 0;
  const sign = b > a ? 1 : -1; let [x, y] = sign > 0 ? [a, b] : [b, a]; let n = 0;
  while (x < y) { x = addDays(x, 1); if (isWorkday(x)) n++; }
  return sign > 0 ? n : -Math.max(1, n);
}
const calCovers = (s) => !!CAL[String(parseISO(s)?.getFullYear())];

/* ---------- 固定資料 ---------- */
const REJECT = [
  ['一', '非屬本準則所規定之事件', ''],
  ['二', '無具體之內容', ''],
  ['三', '檢舉人未具真實姓名或足以識別其身分之資訊', '但檢舉內容包括行為人及具體行為者，不在此限。'],
  ['四', '同一事件已不受理或已作成終局實體處理', ''],
  ['五', '檢舉事件已撤回檢舉', '依同條第2項，撤回檢舉之事件，學校認有必要者，得受理及本於職權繼續調查處理。'],
];
const ROLES = ['召集人', '執行秘書', '學務人員', '輔導人員', '未兼行政職務之教師代表', '家長代表', '外聘專家學者', '學生代表', '行政人員'];
const PARTY = ['檢舉人', '被行為人', '行為人', '證人', '其他'];
const DOCS = {
  review_meeting: { label: '審查小組會議紀錄＋簽到表', form: '表件 2' },
  accept_letter: { label: '受理通知函', form: '表件 3-1' },
  reject_letter: { label: '不受理通知函', form: '表件 3-2' },
  team_meeting: { label: '處理小組開會通知單＋簽到表', form: '表件 5-1' },
  interview_notice: { label: '調查訪談工作通知單', form: '本校表件' },
};
const STEPS = [
  { key: 'basic', no: '1', title: '案件資料' },
  { key: 'review', no: '2', title: '審查小組會議' },
  { key: 'letter', no: '3', title: '受理／不受理通知' },
  { key: 'team', no: '4', title: '處理小組會議' },
  { key: 'interview', no: '5', title: '訪談通知單' },
  { key: 'deadline', no: '6', title: '期限與結案' },
];
const BAD_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

/* ---------- 儲存（含多分頁保護） ---------- */
const KEY = 'bullyDocs.v1', REV = KEY + '.rev', CURK = 'bullyDocs.cur';
const VERSION = 2;
const blankSettings = () => ({ 學校全銜: '', 學校簡稱: '', 小組名稱: '防制校園霸凌因應小組', 主管機關: '臺南市政府教育局', 副知機關: '臺南市政府教育局', 聯絡人: '', 聯絡電話: '', 審查地點: '', 處理地點: '', 字號字頭: '', 名冊: [], 停班日: [] });
const blankState = () => ({ v: VERSION, settings: blankSettings(), cases: [], current: null, step: {}, tpl: {}, lastExport: 0, lastChange: 0 });
let S = blankState();
let storageOK = true, baseRev = 0, pending = false, stale = false, saveTimer, curId = null;
const readRev = () => { try { return Number(localStorage.getItem(REV) || 0); } catch (e) { return 0; } };
const str = (v) => (v == null ? '' : typeof v === 'string' ? v : typeof v === 'number' || typeof v === 'boolean' ? String(v) : '');
const obj = (v) => (v && typeof v === 'object' && !Array.isArray(v) ? v : {});
const arr = (v) => (Array.isArray(v) ? v : []);

function fixSettings(x) {
  const s = Object.assign(blankSettings(), obj(x));
  ['學校全銜', '學校簡稱', '小組名稱', '主管機關', '副知機關', '聯絡人', '聯絡電話', '審查地點', '處理地點', '字號字頭'].forEach((k) => { s[k] = str(s[k]); });
  s.名冊 = arr(s.名冊).filter((r) => r && typeof r === 'object').map((r) => ({ id: ID_RE.test(r.id) ? r.id : uid(), 編組職稱: str(r.編組職稱), 姓名: str(r.姓名), 職稱: str(r.職稱), 性別: ['女', '男'].includes(r.性別) ? r.性別 : '', 審查: !!r.審查 }));
  s.停班日 = arr(s.停班日).filter((r) => r && typeof r === 'object').map((r) => ({ 日期: str(r.日期), 說明: str(r.說明) }));
  s.範例 = !!s.範例;
  return s;
}
function fixCase(c0, settings = S.settings) {
  const c = obj(c0);
  c.id = ID_RE.test(c.id) ? c.id : uid();
  c.建立 = Number(c.建立) || Date.now(); c.更新 = Number(c.更新) || c.建立;
  ['案號', '簡稱', '檢舉日期', '檢舉人姓名', '檢舉人地址', '備註'].forEach((k) => { c[k] = str(c[k]); });
  const R = c.審查 = Object.assign({ 日期: '', 開始: '', 結束: '', 地點: '', 主持人: '', 紀錄: '', 列席: '無', 說明: '說明如通報單，詳如附件一。', 決議: '受理', 款次: '一', 理由: '', 其他決議: '請導師持續關懷相關人員。\n輔導室提供相關諮商協助。', 委員: null, 統計: null }, obj(c.審查));
  if (!['受理', '不受理'].includes(R.決議)) R.決議 = '受理';
  if (!REJECT.some((r) => r[0] === R.款次)) R.款次 = '一';
  // 舊版以姓名記錄出席；轉成當時名冊的快照
  if (!Array.isArray(R.委員) && R.出席 && typeof R.出席 === 'object') {
    R.委員 = settings.名冊.filter((r) => r.審查 && r.姓名).map((r) => ({ id: r.id, 編組職稱: r.編組職稱, 職稱: r.職稱, 性別: r.性別, 姓名: r.姓名, 出席: R.出席[r.姓名] !== false }));
    R.統計 = rosterStats(settings);
  }
  delete R.出席;
  if (Array.isArray(R.委員)) R.委員 = R.委員.filter((r) => r && typeof r === 'object').map((r) => ({ id: ID_RE.test(r.id) ? r.id : uid(), 編組職稱: str(r.編組職稱), 職稱: str(r.職稱), 性別: str(r.性別), 姓名: str(r.姓名), 出席: r.出席 !== false }));
  c.函 = Object.assign({ 發文日期: '', 發文字號: '', 速別: '普通件', 密等: '密件', 附件: '', 附件不受理: '陳情書格式1份', 附陳情書: true, 副本: '', 檔號: '', 保存年限: '', 承辦資訊: true, 送達方式: '', 送達日期: '' }, obj(c.函));
  c.當事人 = arr(c.當事人).filter((x) => x && typeof x === 'object').map((x) => ({ 身分: ['行為人', '被行為人', '證人'].includes(x.身分) ? x.身分 : '被行為人', 姓名: str(x.姓名), 班級: str(x.班級) }));
  c.會議 = arr(c.會議).filter((m) => m && typeof m === 'object').map((m) => { const x = Object.assign(newMeeting(c, true), m); x.簽到 = arr(x.簽到).map((r) => ({ 身分別: str(r?.身分別), 姓名: str(r?.姓名) })); return x; });
  c.訪談 = Object.assign({ 繳回期限: '', 收件日期: '', 地點: '', 法定說明: true, 簽收表: true, 受訪者: [] }, obj(c.訪談));
  c.訪談.受訪者 = arr(c.訪談.受訪者).filter((p) => p && typeof p === 'object').map((p) => ({ 姓名: str(p.姓名), 身分: PARTY.includes(p.身分) ? p.身分 : '其他', 案號: str(p.案號), 日期: str(p.日期), 時間: str(p.時間) }));
  c.時程 = Object.assign({ 知悉: '', 通報: '', 組成: '', 會前會: '', 延長: 0, 調和成立: '', 報告完成: '', 委員會決議: '', 終局處理: '', 結果通知: '', 函報: '', 結果送達: '', 結案: '' }, obj(c.時程));
  c.時程.延長 = Math.max(0, Math.min(2, Number(c.時程.延長) || 0));
  return c;
}
function newCase() {
  const st = S.settings;
  return fixCase({ id: uid(), 建立: Date.now(), 審查: { 地點: st.審查地點 }, 函: { 發文字號: st.字號字頭, 副本: st.副知機關 }, 會議: [], 訪談: { 地點: st.處理地點 } });
}
function newMeeting(c, bare) {
  const prev = !bare && c.會議.length ? c.會議[c.會議.length - 1] : null;
  return { id: uid(), 次數: prev ? Number(prev.次數 || 0) + 1 : 1, 類別: prev ? prev.類別 : '調查', 日期: '', 時間: '', 地點: prev ? prev.地點 : S.settings.處理地點,
    主持人: prev ? prev.主持人 : '本案處理小組召集人(召集人由調查會議中推選)', 簽到: prev ? prev.簽到.map((r) => ({ ...r })) : [{ 身分別: '處理小組委員', 姓名: '' }, { 身分別: '處理小組委員', 姓名: '' }, { 身分別: '處理小組委員', 姓名: '' }],
    列席: prev ? prev.列席 : '', 抄本: prev ? prev.抄本 : '', 空白列: prev ? prev.空白列 : 2, 含通知單: true };
}
function normalize(raw) {
  const d = obj(raw); const x = blankState();
  x.settings = fixSettings(d.settings);
  x.cases = arr(d.cases).filter((c) => c && typeof c === 'object').map((c) => fixCase(c, x.settings));
  const seen = new Set(); x.cases.forEach((c) => { if (seen.has(c.id)) c.id = uid(); seen.add(c.id); });
  x.step = Object.fromEntries(Object.entries(obj(d.step)).filter(([k, v]) => ID_RE.test(k) && STEPS.some((s) => s.key === v)));
  x.tpl = Object.fromEntries(Object.entries(obj(d.tpl)).filter(([k, v]) => DOCS[k] && v && typeof v.b64 === 'string').map(([k, v]) => [k, { b64: v.b64, name: str(v.name) }]));
  x.current = ID_RE.test(d.current) ? d.current : null;
  x.lastExport = Number(d.lastExport) || 0; x.lastChange = Number(d.lastChange) || 0;
  return x;
}
let loadError = '';
function load() {
  try {
    const raw = localStorage.getItem(KEY);
    if (raw) { const parsed = JSON.parse(raw); if ((Number(parsed.v) || 1) > VERSION) { loadError = '資料來自較新版本的網站，這個版本只能檢視、不會儲存。請更新網站檔案。'; stale = true; } S = normalize(parsed); }
  } catch (e) { storageOK = false; loadError = '讀取瀏覽器中的資料時發生錯誤。'; }
  offCache = null; baseRev = readRev();
  try { curId = sessionStorage.getItem(CURK); } catch (e) { curId = null; }
  if (!curId || !S.cases.some((c) => c.id === curId)) curId = S.cases.some((c) => c.id === S.current) ? S.current : null;
}
function flushSave() {
  if (!pending || stale) return !stale;
  if (readRev() !== baseRev) { pending = false; staleTab(); return false; }
  try { localStorage.setItem(KEY, JSON.stringify(S)); baseRev += 1; localStorage.setItem(REV, String(baseRev)); pending = false; storageOK = true; return true; }
  catch (e) { storageOK = false; toast('無法儲存到瀏覽器（空間不足或被封鎖）。請立刻用「備份與還原」匯出備份。', { ms: 10000 }); return false; }
}
function save(now, { data = true } = {}) {
  if (stale) return false;
  if (data) { S.lastChange = Date.now(); const c = cur(); if (c) c.更新 = Date.now(); }
  pending = true; clearTimeout(saveTimer);
  if (now) return flushSave();
  saveTimer = setTimeout(flushSave, 250); return true;
}
function staleTab() {
  stale = true;
  const m = $('#main');
  m.insertAdjacentHTML('afterbegin', `<div class="banner bad" id="staleBanner"><span>這個網站在另一個分頁有新的修改。為避免互相覆蓋，這個分頁已暫停儲存，最後在這裡輸入的內容沒有存下來。</span><button class="btn small" type="button" data-act="reload">重新整理</button></div>`);
  m.scrollIntoView({ block: 'start' });
}
window.addEventListener('storage', (e) => {
  if (e.key !== REV || stale) return;
  if (pending) { staleTab(); return; }
  const keepStep = S.step; load(); S.step = Object.assign({}, keepStep, S.step);
  renderSide(); if (!$('#dlg').open) renderMain();
  toast('已同步另一個分頁的修改');
});
const flush = () => { if (pending) flushSave(); };
window.addEventListener('pagehide', flush);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') flush(); });

const cur = () => S.cases.find((c) => c.id === curId);
function setCurrent(id) { curId = id; S.current = id; try { sessionStorage.setItem(CURK, id || ''); } catch (e) { /* 不支援時只記在記憶體 */ } save(false, { data: false }); }

/* ---------- 路徑綁定 ---------- */
function rootOf(p) { return p.startsWith('s:') ? S.settings : cur(); }
function keysOf(p) { const ks = p.slice(2).split('.'); if (ks.some((k) => BAD_KEYS.has(k))) throw new Error('bad path'); return ks; }
function getPath(p) { let o = rootOf(p); for (const k of keysOf(p)) { if (o == null) return undefined; o = o[k]; } return o; }
function setPath(p, v) { const ks = keysOf(p); let o = rootOf(p); ks.slice(0, -1).forEach((k) => { if (o[k] == null) o[k] = {}; o = o[k]; }); o[ks[ks.length - 1]] = v; }
const val = (p) => esc(getPath(p) ?? '');

/* ---------- 表單元件 ---------- */
let fid = 0;
function field(label, path, { type = 'text', req, wide, list, ph, derive, opts, rows, note } = {}) {
  const id = 'f' + (++fid); const did = derive || note ? id + 'd' : '';
  const aria = `${req ? ' aria-required="true"' : ''}${did ? ` aria-describedby="${did}"` : ''}`;
  let input;
  if (type === 'select') input = `<select id="${id}" data-b="${esc(path)}"${aria}>${opts.map((o) => { const [v, t] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(v)}"${String(getPath(path) ?? '') === v ? ' selected' : ''}>${esc(t)}</option>`; }).join('')}</select>`;
  else if (type === 'textarea') input = `<textarea id="${id}" data-b="${esc(path)}" rows="${rows || 3}" placeholder="${esc(ph || '')}"${aria}>${val(path)}</textarea>`;
  else input = `<input id="${id}" type="${type}" data-b="${esc(path)}" value="${val(path)}"${list ? ` list="${list}"` : ''}${ph ? ` placeholder="${esc(ph)}"` : ''}${type === 'number' ? ' min="0"' : ''}${aria}>`;
  const extra = derive ? `<span class="derive" id="${did}" data-d="${esc(derive)}"></span>` : note ? `<span class="derive" id="${did}" style="color:var(--mute)">${esc(note)}</span>` : '';
  return `<label class="f${wide ? ' wide' : ''}" for="${id}"><span>${esc(label)}${req ? '<em aria-hidden="true">＊</em><span class="sr-only">（必填）</span>' : ''}</span>${input}${extra}</label>`;
}
const check = (label, path) => `<div class="choice"><label><input type="checkbox" data-b="${esc(path)}"${getPath(path) ? ' checked' : ''}> ${esc(label)}</label></div>`;
const radios = (path, options, name) => `<div class="choice" role="radiogroup" aria-label="${esc(name)}">${options.map((o) => `<label><input type="radio" name="${esc(path)}" value="${esc(o)}" data-b="${esc(path)}"${getPath(path) === o ? ' checked' : ''}> ${esc(o)}</label>`).join('')}</div>`;
function datalists() {
  const names = S.settings.名冊.filter((r) => r.姓名);
  return `<datalist id="dlNames">${names.map((r) => `<option value="${esc(r.姓名)}"></option><option value="${esc(r.姓名 + (r.職稱 || ''))}"></option>`).join('')}</datalist>
  <datalist id="dlSign">${['處理小組委員', '工作小組', '列席人員', '紀錄'].map((r) => `<option value="${r}"></option>`).join('')}</datalist>`;
}

/* ---------- 期限 ---------- */
function nodes(c) {
  const T = c.時程, R = c.審查, F = c.函;
  const decided = dateOK(R.日期), rej = decided && R.決議 === '不受理';
  const L = [];
  L.push({ k: '通報', short: '校安通報', label: '校安通報', rule: '知悉後24小時內', basis: '準則第17條', kind: 'hr', start: T.知悉, due: addHours(T.知悉, 24), done: T.通報, needs: '知悉時間（步驟1）', go: 'basic' });
  L.push({ k: '受理通知', short: '受理通知', label: '書面通知檢舉人是否受理', rule: '接獲檢舉日起20個工作日內', basis: '準則第25條第4項', kind: 'wd', start: c.檢舉日期, due: addWorkdays(c.檢舉日期, 20), done: F.發文日期, needs: '接獲檢舉日期（步驟1）', go: 'letter', doneNote: '取自步驟3的發文日期' });
  if (rej) {
    L.push({ k: '陳情', short: '陳情期間', label: '檢舉人陳情期間', rule: '收受不受理通知次日起30日', basis: '準則第26條', kind: 'day', info: true, start: F.送達日期, due: addDays(F.送達日期, 30), done: T.結案, needs: '檢舉人收受日期',
      edit: [['c:函.送達日期', '檢舉人收受日期'], ['c:時程.結案', '結案日期']] });
    return L;
  }
  const acc = decided ? R.日期 : '';
  L.push({ k: '組成', short: '組成小組', label: '組成處理小組', rule: '受理後5個工作日內', basis: '準則第27條第1項', kind: 'wd', start: acc, due: addWorkdays(acc, 5), done: T.組成, needs: '審查會議決議受理（步驟2）', edit: [['c:時程.組成', '處理小組組成日']] });
  L.push({ k: '會前會', short: '會前會', label: '召開會前會', rule: '處理小組組成日起10個工作日內', basis: '臺南市處理流程', kind: 'wd', start: T.組成, due: addWorkdays(T.組成, 10), done: T.會前會, needs: '處理小組組成日', edit: [['c:時程.會前會', '會前會日期']] });
  L.push({ k: '報告', short: '完成報告', label: '完成調查或調和報告', rule: `會前會日起2個月${T.延長 ? `，已延長${T.延長}次` : '，可延長2次、每次1個月'}`, basis: '準則第43條；臺南市以會前會起算', kind: 'mo', start: T.會前會, due: addMonths(T.會前會, 2 + T.延長), done: T.報告完成, needs: '會前會日期', ext: true,
    edit: [['c:時程.調和成立', '調和成立日（調和時填）'], ['c:時程.報告完成', '報告完成日']] });
  if (dateOK(T.調和成立)) L.push({ k: '調和報告', short: '調和報告', label: '完成調和報告', rule: '調和成立後7個工作日內', basis: '準則第34條', kind: 'wd', start: T.調和成立, due: addWorkdays(T.調和成立, 7), done: T.報告完成, needs: '調和成立日', doneNote: '與上一項共用報告完成日' });
  L.push({ k: '終局', short: '終局處理', label: '終局實體處理', rule: '防制委員會決議後15個工作日內', basis: '準則第46條第1項', kind: 'wd', start: T.委員會決議, due: addWorkdays(T.委員會決議, 15), done: T.終局處理, needs: '防制委員會決議日', edit: [['c:時程.委員會決議', '防制委員會決議日'], ['c:時程.終局處理', '終局實體處理日']] });
  L.push({ k: '結果通知', short: '結果通知', label: '書面通知當事人處理結果（附報告）', rule: '終局處理後10個工作日內', basis: '準則第46條第2項', kind: 'wd', start: T.終局處理, due: addWorkdays(T.終局處理, 10), done: T.結果通知, needs: '終局實體處理日', edit: [['c:時程.結果通知', '結果通知發文日']] });
  L.push({ k: '函報', short: '函報教育局', label: '函報教育局', rule: '終局處理後5個工作日內', basis: '臺南市處理流程；準則第62條', kind: 'wd', start: T.終局處理, due: addWorkdays(T.終局處理, 5), done: T.函報, needs: '終局實體處理日', edit: [['c:時程.函報', '函報日期']] });
  L.push({ k: '救濟', short: '救濟期間', label: '陳情／申訴期間', rule: '當事人收受結果次日起30日', basis: '準則第49條；學生申訴辦法', kind: 'day', info: true, start: T.結果送達, due: addDays(T.結果送達, 30), done: T.結案, needs: '當事人收受結果日期', edit: [['c:時程.結果送達', '當事人收受結果日期'], ['c:時程.結案', '結案日期']] });
  return L;
}
function status(n, today = isoToday()) {
  if (n.done && (n.kind === 'hr' ? /T\d/.test(n.done) : dateOK(n.done))) {
    const late = n.due && n.done > n.due;
    return { cls: late ? 'warn' : 'ok', dot: '✓', text: `${n.info ? '已結案' : '完成'} ${n.kind === 'hr' ? rocDT(n.done) : roc(n.done)}${late ? '（逾期完成）' : ''}`, done: true };
  }
  if (!n.start || !n.due) return { cls: '', na: true, dot: '', text: `待填${n.needs}` };
  if (n.kind === 'hr') {
    const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(n.due); const ms = new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) - Date.now();
    return ms < 0 ? { cls: 'bad', dot: '!', text: '已逾期' } : { cls: ms < 6 * 36e5 ? 'warn' : '', dot: '', text: `剩${Math.ceil(ms / 36e5)}小時` };
  }
  if (n.info) { const d = daysBetween(today, n.due); return d < 0 ? { cls: 'ok', dot: '✓', text: '期間已屆滿，可結案' } : { cls: '', dot: '', text: `剩${d}天` }; }
  if (n.kind === 'wd') {
    const w = workdaysUntil(today, n.due);
    if (w < 0) return { cls: 'bad', dot: '!', text: `已逾期${-w}個工作日` };
    if (w === 0) return { cls: 'bad', dot: '!', text: '今天到期' };
    return { cls: w <= 3 ? 'warn' : '', dot: '', text: `剩${w}個工作日` };
  }
  const d = daysBetween(today, n.due);
  if (d < 0) return { cls: 'bad', dot: '!', text: `已逾期${-d}天` };
  if (d === 0) return { cls: 'bad', dot: '!', text: '今天到期' };
  return { cls: d <= 14 ? 'warn' : '', dot: '', text: `剩${d}天` };
}
const dueKey = (n) => (n.kind === 'hr' ? n.due.slice(0, 10) : n.due);
function nextDue(c) {
  if (dateOK(c.時程.結案)) return { closed: true, cls: 'ok', text: '已結案' };
  const L = nodes(c).map((n) => ({ n, s: status(n) })).filter((x) => !x.s.done && !x.s.na);
  if (!L.length) return null;
  const main = L.filter((x) => !x.n.info); const pick = (main.length ? main : L).sort((a, b) => (dueKey(a.n) < dueKey(b.n) ? -1 : 1))[0];
  return { n: pick.n, cls: pick.s.cls, text: `${pick.n.short} ${pick.s.text}`, due: dueKey(pick.n) };
}

/* ---------- 側欄 ---------- */
function stageLabel(c) {
  if (dateOK(c.時程.結案)) return '已結案';
  if (c.審查.決議 === '不受理' && c.審查.日期) return '不受理';
  if (c.訪談.受訪者.length) return '調查訪談中';
  if (c.會議.length) return '處理小組階段';
  if (c.審查.日期) return '已審查・' + c.審查.決議;
  return '待審查';
}
function renderSide() {
  const box = $('#caseList');
  $('#icsAll').hidden = !S.cases.some((c) => icsEvents(c).length);
  if (!S.cases.length) { box.innerHTML = '<div class="empty">還沒有案件</div>'; return; }
  const q = ($('#caseSearch').value || '').trim();
  const hit = (c) => !q || [c.案號, c.簡稱, c.檢舉人姓名, c.備註, roc(c.檢舉日期), ...c.訪談.受訪者.map((p) => p.姓名)].some((x) => String(x || '').includes(q));
  const sortBy = $('#caseSort').value;
  const list = S.cases.filter(hit).map((c) => ({ c, d: nextDue(c) }));
  list.sort((a, b) => {
    if (sortBy === 'due') {
      const ca = a.d?.closed ? 2 : a.d?.due ? 0 : 1, cb = b.d?.closed ? 2 : b.d?.due ? 0 : 1;
      if (ca !== cb) return ca - cb;
      if (a.d?.due && b.d?.due && a.d.due !== b.d.due) return a.d.due < b.d.due ? -1 : 1;
    }
    return b.c.建立 - a.c.建立;
  });
  if (!list.length) { box.innerHTML = '<div class="empty">找不到符合的案件</div>'; return; }
  box.innerHTML = list.map(({ c, d }) => `<button type="button" class="case" data-case="${esc(c.id)}" aria-current="${c.id === curId}"><b>${esc(c.簡稱 || c.案號 || '未填案號')}</b><span>${esc(c.簡稱 ? (c.案號 || '未填案號') + '・' : '')}${esc(stageLabel(c))}</span>${d ? `<span class="badge ${d.cls}">${esc(d.text)}</span>` : ''}</button>`).join('');
}

/* ---------- 主畫面 ---------- */
function backupBanner() {
  if (!S.cases.length || S.lastChange <= S.lastExport) return '';
  const days = S.lastExport ? Math.floor((Date.now() - S.lastExport) / 864e5) : null;
  if (days !== null && days < 7) return '';
  return `<div class="banner"><span>有尚未備份的資料（上次備份：${days === null ? '從未' : days + ' 天前'}）。清除瀏覽紀錄、換電腦或學校電腦的還原卡，都可能讓資料消失。</span><button class="btn small" type="button" data-act="export">立即匯出備份</button></div>`;
}
const modeText = () => (location.protocol === 'file:' ? '本機檔案模式（與網址版的資料不互通）' : '網址版（與本機檔案模式的資料不互通）');
function renderMain() {
  const c = cur(); const m = $('#main');
  if (!c) { m.innerHTML = (loadError ? `<div class="banner bad">${esc(loadError)}</div>` : '') + backupBanner() + welcome(); return; }
  const step = S.step[c.id] || 'basic';
  const nd = nextDue(c);
  m.innerHTML = `${datalists()}${backupBanner()}
  <div class="casehead"><h2>${esc(c.簡稱 || '案號 ' + (c.案號 || '（尚未填寫）'))}</h2>
    ${nd ? `<button type="button" class="badge ${nd.cls}" data-step="deadline" id="headDue" style="border:0;cursor:pointer;font-size:14px">${esc(nd.text)}</button>` : ''}
    <span class="meta">${storageOK ? '自動儲存在這台電腦' : '目前無法自動儲存，請記得匯出備份'}</span>
    <span style="margin-left:auto"></span><button class="btn small" type="button" data-act="zipAll">下載本案全部文件（.zip）</button></div>
  <nav class="rail" aria-label="處理流程">${STEPS.map((s) => `<button type="button" data-step="${s.key}" aria-current="${s.key === step}"><small>步驟 ${s.no}</small><strong>${s.title}</strong><i data-status="${s.key}"></i></button>`).join('')}</nav>
  <section id="stepBody">${STEP_VIEWS[step](c)}</section>
  <p class="foot">依《校園霸凌防制準則》第39條，當事人、檢舉人、證人之姓名及足以辨識身分之資料應予保密。本網站不會把資料傳到任何地方。資料存在：${esc(modeText())}。</p>
  <p class="foot"><button class="btn small danger" type="button" data-act="delCase">刪除此案件</button></p>`;
  refresh();
}

function welcome() {
  const hasSchool = !!S.settings.學校全銜 && !S.settings.範例;
  return `<div class="welcome">
    <h2>填一次資料，產生整套霸凌事件表件</h2>
    <p>依臺南市教育局「校園霸凌事件相關表件」與本校使用的通知單設計。輸入案件資料後，按一下就能下載排好版的 Word 檔，並自動提醒各項法定期限。</p>
    <ol class="steps0">
      <li><div><b>學校設定（只需一次）</b>填學校名稱、承辦人，以及防制委員會名冊。名冊會自動帶入審查會議簽到表與性別比例。${hasSchool ? '　<span style="color:var(--ok)">已完成</span>' : ''}</div></li>
      <li><div><b>新增案件</b>填校安通報編號、檢舉日期與檢舉人。</div></li>
      <li><div><b>照流程往下填</b>審查小組會議 → 受理／不受理通知函 → 處理小組會議簽到表 → 訪談工作通知單，每一步都有「產生 Word」按鈕；「期限與結案」會算出每個法定期限，也能加入手機行事曆。</div></li>
    </ol>
    <div class="row">
      ${hasSchool ? '' : '<button class="btn primary" type="button" data-act="settings">先填學校設定</button>'}
      <button class="btn${hasSchool ? ' primary' : ''}" type="button" data-act="newCase">新增${S.cases.length ? '' : '第一個'}案件</button>
      <button class="btn" type="button" data-act="sample">載入範例案件試試看</button>
    </div>
    <p class="foot">資料只存在這台電腦的這個瀏覽器，不會上傳。換電腦時請用「備份與還原」匯出、匯入。目前：${esc(modeText())}。</p>
  </div>`;
}

const STEP_VIEWS = {
  basic: (c) => `<div class="card"><h3 tabindex="-1">案件資料</h3><p class="hint">這些資料會帶入後面所有表件與期限計算。</p>
    <div class="grid">
      ${field('校安通報編號', 'c:案號', { req: 1, ph: '例：3748957' })}
      ${field('案件簡稱（只存在網站，不會印出）', 'c:簡稱', { ph: '例：七年三班 籃球場推擠' })}
      ${field('接獲檢舉日期', 'c:檢舉日期', { type: 'date', req: 1, derive: 'deadline' })}
      ${field('檢舉人姓名', 'c:檢舉人姓名', { req: 1, ph: '通知函的受文者' })}
      ${field('檢舉人地址', 'c:檢舉人地址', { wide: 1, ph: '通知函「正本」用，可留空' })}
      ${field('知悉時間', 'c:時程.知悉', { type: 'datetime-local', derive: 'report' })}
      ${field('校安通報時間', 'c:時程.通報', { type: 'datetime-local', note: '知悉後24小時內應完成校安通報（準則第17條）' })}
      ${field('備註（只存在網站，不會印出）', 'c:備註', { type: 'textarea', wide: 1, rows: 2 })}
    </div>
    <div class="sub-card"><h4>當事人</h4>
      <p class="hint" style="margin:0 0 10px">填一次就好，「訪談通知單」可以一鍵帶入，一起產生通知單。</p>
      ${c.當事人.length ? `<table class="t stack"><thead><tr><th>身分</th><th>姓名</th><th>班級座號（不會印出）</th><th></th></tr></thead><tbody>${c.當事人.map((x, i) => `<tr>
        <td data-l="身分"><select aria-label="身分" data-b="c:當事人.${i}.身分" style="min-width:7em">${['行為人', '被行為人', '證人'].map((o) => `<option${x.身分 === o ? ' selected' : ''}>${o}</option>`).join('')}</select></td>
        <td data-l="姓名"><input type="text" aria-label="姓名" data-b="c:當事人.${i}.姓名" value="${esc(x.姓名)}"></td>
        <td data-l="班級座號"><input type="text" aria-label="班級座號" data-b="c:當事人.${i}.班級" value="${esc(x.班級)}" placeholder="例：801-05"></td>
        <td><button class="iconbtn" type="button" title="刪除" aria-label="刪除第${i + 1}位當事人" data-act="delParty" data-i="${i}">×</button></td></tr>`).join('')}</tbody></table>` : ''}
      <div class="row" style="margin-top:8px"><button class="btn small" type="button" data-act="addParty" data-v="行為人">＋ 行為人</button><button class="btn small" type="button" data-act="addParty" data-v="被行為人">＋ 被行為人</button><button class="btn small" type="button" data-act="addParty" data-v="證人">＋ 證人</button></div>
    </div>
    <ul class="warns" data-w="basic"></ul>
    <div class="gen"><button class="btn primary" type="button" data-step="review">下一步：審查小組會議</button></div></div>`,

  review: (c) => {
    const R = c.審查;
    if (!Array.isArray(R.委員) || !R.委員.length) { snapshot(c); if (R.委員.length) save(); }
    const att = Array.isArray(R.委員) && R.委員.length ? `<div class="choice">${R.委員.map((r, i) => `<label><input type="checkbox" data-b="c:審查.委員.${i}.出席"${r.出席 ? ' checked' : ''}> ${esc(r.姓名)}<small style="color:var(--mute)">${esc([r.編組職稱, r.職稱].filter(Boolean).join('・'))}</small></label>`).join('')}</div>`
      : `<p class="hint">名冊裡還沒有勾選「審查小組」的委員。<button class="btn small" type="button" data-act="settings">到學校設定填名冊</button></p>`;
    return `<div class="card"><h3 tabindex="-1">審查小組會議 <small style="color:var(--mute);font-weight:400">${DOCS.review_meeting.form}</small></h3>
    <p class="hint">產生「會議紀錄」與「簽到表」兩頁。決議受理或不受理，會決定下一步的通知函與期限。</p>
    <div class="grid">
      ${field('會議日期', 'c:審查.日期', { type: 'date', req: 1, derive: 'wk:c:審查.日期' })}
      ${field('開會時間', 'c:審查.開始', { type: 'time', req: 1, derive: 'tm:c:審查.開始' })}
      ${field('散會時間', 'c:審查.結束', { type: 'time', req: 1, derive: 'tm:c:審查.結束' })}
      ${field('會議地點', 'c:審查.地點')}
      ${field('會議主持人', 'c:審查.主持人', { req: 1, list: 'dlNames', ph: '例：王○○主任' })}
      ${field('紀錄（做會議紀錄的人）', 'c:審查.紀錄', { list: 'dlNames' })}
      ${field('列席單位及人員', 'c:審查.列席', { wide: 1 })}
    </div>
    <div class="sub-card"><h4>出席委員（審查小組）<span style="margin-left:auto"></span><button class="btn small" type="button" data-act="resnap">依目前名冊重新帶入</button></h4>${att}
      <p class="hint" style="margin:8px 0 0">開會當時的委員名單會存在這個案件裡，之後名冊換屆不會改到這次的紀錄。勾選實際出席者，會寫進紀錄的「出席委員」。</p></div>
    <div class="grid" style="margin-top:14px">${field('說明', 'c:審查.說明', { type: 'textarea', wide: 1, rows: 2 })}</div>
    <div class="sub-card"><h4>決議</h4>${radios('c:審查.決議', ['受理', '不受理'], '決議')}
      <div data-show="reject" style="margin-top:12px">
        <div class="grid">${field('不受理事由（準則第25條第1項）', 'c:審查.款次', { type: 'select', opts: REJECT.map((r) => [r[0], `第${r[0]}款　${r[1]}`]) })}</div>
        <div class="law" id="rejectLaw"></div>
        <div class="grid" style="margin-top:12px">${field('具體理由（必填，會印在會議紀錄與不受理通知函）', 'c:審查.理由', { type: 'textarea', wide: 1, rows: 3, req: 1, ph: '例：檢舉書僅載明某日一次口角，未載明持續性之行為或其他具體事實。' })}</div>
        <div class="law">依準則第25條第4項，不受理之書面通知應敘明理由；不受理須經審查小組委員<strong>全體一致同意</strong>。通知函會告知檢舉人得於收受次日起30日內陳情（準則第26條）。</div>
      </div>
      <div class="grid" style="margin-top:12px">${field('其他決議（一行一項，會接在受理／不受理之後編號）', 'c:審查.其他決議', { type: 'textarea', wide: 1, rows: 3 })}</div>
    </div>
    <ul class="warns" data-w="review"></ul>
    <div class="gen"><button class="btn primary" type="button" data-gen="review_meeting">產生審查小組會議紀錄＋簽到表（Word）</button><button class="btn" type="button" data-step="letter">下一步：通知函</button></div></div>`;
  },

  letter: (c) => {
    const rej = c.審查.決議 === '不受理';
    const key = rej ? 'reject_letter' : 'accept_letter';
    const dl = addWorkdays(c.檢舉日期, 20);
    return `<div class="card"><h3 tabindex="-1">${DOCS[key].label} <small style="color:var(--mute);font-weight:400">${DOCS[key].form}</small></h3>
    <p class="hint">依審查會議決議（目前：<strong>${esc(c.審查.決議)}</strong>）自動選用。要改決議請回到「審查小組會議」。</p>
    <div class="law">${dl ? `依準則第25條第4項，應於接獲檢舉日起20個工作日內書面通知檢舉人：期限 <strong>${esc(rocW(dl))}</strong>（已扣除國定假日與設定的不上班日）。` : '尚未填接獲檢舉日期，無法計算通知期限。'}</div>
    <div class="law">受文者：${esc(c.檢舉人姓名 || '（未填）')}君（檢舉人）　正本地址：${esc(c.檢舉人地址 || '（未填，正本只印姓名）')}　<button class="btn small" type="button" data-step="basic">修改</button></div>
    <div class="grid" style="margin-top:14px">
      ${field('發文日期', 'c:函.發文日期', { type: 'date', req: 1, derive: 'roc:c:函.發文日期' })}
      ${field('發文字號', 'c:函.發文字號', { req: 1, ph: '例：南○學字第1150001234號' })}
      ${field('速別', 'c:函.速別', { type: 'select', opts: ['普通件', '速件', '最速件'] })}
      ${field('密等及解密條件或保密期限', 'c:函.密等', { note: '一般填「密件」' })}
      ${rej ? field('附件', 'c:函.附件不受理') : field('附件', 'c:函.附件', { ph: '無則留空' })}
      ${field('副本', 'c:函.副本', { ph: '例：臺南市政府教育局', note: '臺南市流程規定應副知教育局' })}
      ${field('檔號', 'c:函.檔號', { note: '依學校文書規定，不確定可留空' })}
      ${field('保存年限', 'c:函.保存年限', { note: '依學校文書規定，不確定可留空' })}
    </div>
    <div style="margin-top:12px">${check('在函的右上方列出承辦人與電話（取自學校設定）', 'c:函.承辦資訊')}</div>
    <div class="sub-card"><h4>附件</h4>
      ${rej ? check('一併產生附件：陳情書格式（檢舉人不服不受理時使用，準則第26條）', 'c:函.附陳情書') : '<p class="hint" style="margin:0">受理通知函依規定不需附件。</p>'}
      <p class="hint" style="margin:8px 0 0">「陳情書」（給被行為人）與「申訴書」（給行為人）是終局處理後結果通知函的附件（表件 7-4、7-5），不在審查階段。</p></div>
    <div class="sub-card"><h4>送達</h4><div class="grid">
      ${field('送達方式', 'c:函.送達方式', { type: 'select', opts: [['', '—'], '雙掛號', '親送簽收', '電子郵件', '其他'] })}
      ${field('檢舉人收受日期', 'c:函.送達日期', { type: 'date', derive: 'roc:c:函.送達日期' })}
    </div><p class="hint" style="margin:8px 0 0">選「親送簽收」時，函的最後會附上一頁「文件簽收紀錄表」。${rej ? '收受日期用來計算檢舉人30日陳情期間（準則第26條）。' : ''}</p></div>
    <ul class="warns" data-w="letter"></ul>
    <div class="gen"><button class="btn primary" type="button" data-gen="${key}">產生${DOCS[key].label}（Word）</button>${rej ? '<button class="btn" type="button" data-step="deadline">下一步：期限與結案</button>' : '<button class="btn" type="button" data-step="team">下一步：處理小組會議</button>'}</div></div>`;
  },

  team: (c) => `<div class="card"><h3 tabindex="-1">處理小組會議 <small style="color:var(--mute);font-weight:400">${DOCS.team_meeting.form}</small></h3>
    <p class="hint">調查或調和當天的簽到表，可一併產生開會通知單。每開一次會新增一筆。</p>
    ${c.審查.決議 === '不受理' ? '<div class="law">此案審查決議為不受理，通常不需要處理小組會議。</div>' : ''}
    <div class="law">依準則第39條保密規定，受訪學生與家長不要列在這張簽到表；會前會與調和會議不得錄音錄影，調查訪談則應全程錄音錄影。</div>
    ${c.會議.map((m, i) => meetingCard(m, i)).join('')}
    <div class="gen"><button class="btn" type="button" data-act="addMeeting">＋ ${c.會議.length ? '新增下一次會議（沿用上次委員）' : '新增第一次會議'}</button><button class="btn" type="button" data-step="interview">下一步：訪談通知單</button></div></div>`,

  interview: (c) => {
    const P = c.訪談.受訪者;
    return `<div class="card"><h3 tabindex="-1">調查訪談工作通知單</h3>
    <p class="hint">每位受訪者一頁（通知單＋陪同出席回執聯），全部合併成一個 Word 檔，最後附一張列出所有受訪者的文件簽收紀錄表；也可以只產生某一位。學年度與學期依訪談日期自動判斷，回執的填寫年份依繳回期限自動帶入。</p>
    <p class="hint">通知單使用免費的「芫荽」字體。列印的電腦若還沒安裝，Word 會先用其他字體代替；請到 <a href="https://github.com/ButTaiwan/iansui" target="_blank" rel="noopener noreferrer">github.com/ButTaiwan/iansui</a> 下載安裝。</p>
    <div class="grid">
      ${field('回執繳回期限', 'c:訪談.繳回期限', { type: 'date', req: 1, derive: 'roc:c:訪談.繳回期限' })}
      ${field('簽收紀錄表日期', 'c:訪談.收件日期', { type: 'date', derive: 'roc:c:訪談.收件日期', note: '留空可在紙本上手寫' })}
      ${field('訪談地點', 'c:訪談.地點', { req: 1 })}
    </div>
    <div class="sub-card"><h4>受訪者 <span class="hint" style="margin:0;font-weight:400">${P.length} 人</span></h4>
      ${P.length ? `<table class="t stack"><thead><tr><th>姓名</th><th>身分（不會印出）</th><th>案號（併案時可改）</th><th>訪談日期</th><th>時間</th><th></th></tr></thead><tbody>
      ${P.map((p, i) => `<tr>
        <td data-l="姓名"><input type="text" class="nm" aria-label="姓名" data-b="c:訪談.受訪者.${i}.姓名" value="${esc(p.姓名)}"></td>
        <td data-l="身分"><select aria-label="身分" data-b="c:訪談.受訪者.${i}.身分" style="min-width:7em">${PARTY.map((o) => `<option${p.身分 === o ? ' selected' : ''}>${o}</option>`).join('')}</select></td>
        <td data-l="案號"><input type="text" class="cn" aria-label="案號" data-b="c:訪談.受訪者.${i}.案號" value="${esc(p.案號)}" placeholder="${esc(c.案號 || '同本案')}"></td>
        <td data-l="訪談日期"><input type="date" aria-label="訪談日期" data-b="c:訪談.受訪者.${i}.日期" value="${esc(p.日期)}"><span class="derive" data-d="wk:c:訪談.受訪者.${i}.日期"></span></td>
        <td data-l="時間"><input type="time" aria-label="時間" data-b="c:訪談.受訪者.${i}.時間" value="${esc(p.時間)}"></td>
        <td style="white-space:nowrap"><button class="btn small" type="button" data-gen="interview_notice" data-one="${i}">只產生此人</button><button class="iconbtn" type="button" title="刪除" aria-label="刪除第${i + 1}位受訪者" data-act="delPerson" data-i="${i}">×</button></td></tr>`).join('')}</tbody></table>` : '<p class="hint">尚未加入受訪者。</p>'}
      <div class="row" style="margin-top:10px">${c.當事人.some((x) => x.姓名) ? `<button class="btn${P.length ? '' : ' primary'}" type="button" data-act="importParties">從案件資料帶入當事人（${c.當事人.filter((x) => x.姓名).length} 人）</button>` : ''}<button class="btn" type="button" data-act="addPerson">＋ 新增受訪者</button><span class="hint" style="margin:0">新增時會沿用上一位的日期，時間往後 30 分鐘。</span></div>
    </div>
    <div style="margin-top:12px">${check('通知單說明加上：全程錄音錄影、未成年得由家長陪同、無正當理由不到場的效果、保密（準則第39、41條）', 'c:訪談.法定說明')}</div>
    <div style="margin-top:6px">${check('最後附「文件簽收紀錄表」（學生領取通知單時當場簽名，留校存查）', 'c:訪談.簽收表')}</div>
    <ul class="warns" data-w="interview"></ul>
    <div class="gen"><button class="btn primary" type="button" data-gen="interview_notice">產生全部 ${P.length} 份通知單（Word）</button></div></div>`;
  },

  deadline: (c) => {
    const L = nodes(c);
    const years = [...new Set(L.flatMap((n) => [n.start, n.due]).filter((d) => dateOK(String(d).slice(0, 10))).map((d) => String(d).slice(0, 4)))].filter((y) => !CAL[y]);
    return `<div class="card"><h3 tabindex="-1">期限與結案</h3>
    <p class="hint">依您填的日期自動計算。工作日已扣除週末、人事行政總處公布的國定假日，以及「學校設定 → 不上班日」（颱風假等）。</p>
    ${years.length ? `<div class="banner">尚未內建 ${esc(years.join('、'))} 年的辦公日曆，這些年份只扣除週末與自訂的不上班日。</div>` : ''}
    <ol class="tl" data-sig="${esc(deadlineSig(c))}">${L.map((n) => timelineItem(c, n)).join('')}</ol>
    <div class="gen"><button class="btn primary" type="button" data-act="ics">加入行事曆（.ics）</button><span class="note">匯入 Google 日曆或 Outlook 後，手機會提醒。網站沒有開啟時不會提醒，日期變動後請重新匯出。行事曆只寫案號，不寫學生姓名。</span></div></div>`;
  },
};

const nodeSub = (n) => [n.rule, n.basis, n.due ? (n.kind === 'hr' ? `期限 ${rocDT(n.due)}` : `期限 ${rocW(n.due)}`) : '', n.doneNote || ''].filter(Boolean).join('・');
function timelineItem(c, n) {
  const s = status(n);
  const edit = (n.edit || []).map(([p, label]) => field(label, p, { type: 'date', derive: `roc:${p}` })).join('');
  const go = n.go ? `<button class="btn small" type="button" data-step="${n.go}">到步驟${STEPS.findIndex((x) => x.key === n.go) + 1}填寫</button>` : '';
  const ext = n.ext && !s.done && n.start ? `<div class="row" style="align-self:center">${c.時程.延長 < 2 ? '<button class="btn small" type="button" data-act="extend">記錄延長一個月</button>' : ''}${c.時程.延長 ? '<button class="btn small" type="button" data-act="unextend">取消一次延長</button>' : ''}<span class="hint" style="margin:0">延長須通知當事人（準則第43條）</span></div>` : '';
  return `<li class="${s.na ? 'na' : ''}" data-node="${esc(n.k)}"><span class="dot ${s.cls}" aria-hidden="true">${s.dot}</span>
    <div class="what"><b>${esc(n.label)}</b><small>${esc(nodeSub(n))}</small></div>
    <span class="badge ${s.cls}">${esc(s.text)}</span>
    ${edit || go || ext ? `<div class="ins">${edit}${go}${ext}</div>` : ''}</li>`;
}

function meetingCard(m, i) {
  const b = `c:會議.${i}`;
  return `<div class="sub-card" data-meeting="${i}"><h4><span data-mtitle>第 ${esc(m.次數)} 次${esc(m.類別)}會議</span></h4>
    <div class="grid">
      ${field('第幾次', `${b}.次數`, { type: 'number' })}
      ${field('會議類別', `${b}.類別`, { type: 'select', opts: [['調查', '調查'], ['調和', '調和'], ['會前', '會前會']] })}
      ${field('日期', `${b}.日期`, { type: 'date', req: 1, derive: `wk:${b}.日期` })}
      ${field('開始時間', `${b}.時間`, { type: 'time', req: 1, derive: `tm:${b}.時間` })}
      ${field('地點', `${b}.地點`)}
      ${field('主持人', `${b}.主持人`, { wide: 1 })}
      ${field('列席者', `${b}.列席`, { ph: '例：本案工作小組成員○○○' })}
      ${field('抄本（另送一份的單位）', `${b}.抄本`, { ph: '例：本校學務處' })}
      ${field('簽到表加印空白列', `${b}.空白列`, { type: 'number' })}
    </div>
    <h4 style="margin-top:14px">簽到名單</h4>
    <table class="t stack"><thead><tr><th>身分別</th><th>姓名</th><th></th></tr></thead><tbody>
    ${m.簽到.map((r, j) => `<tr><td data-l="身分別"><input type="text" list="dlSign" aria-label="身分別" data-b="${b}.簽到.${j}.身分別" value="${esc(r.身分別)}"></td><td data-l="姓名"><input type="text" list="dlNames" aria-label="姓名" data-b="${b}.簽到.${j}.姓名" value="${esc(r.姓名)}"></td><td><button class="iconbtn" type="button" title="刪除" aria-label="刪除此列" data-act="delSign" data-i="${i}" data-j="${j}">×</button></td></tr>`).join('')}
    </tbody></table>
    <div class="row" style="margin-top:8px"><button class="btn small" type="button" data-act="addSign" data-i="${i}">＋ 加一列</button></div>
    <div style="margin-top:12px">${check('同時產生「開會通知單」（第一頁）', `${b}.含通知單`)}</div>
    <ul class="warns" data-w="team${i}"></ul>
    <div class="gen"><button class="btn primary" type="button" data-gen="team_meeting" data-i="${i}" data-mbtn>產生第 ${esc(m.次數)} 次會議${m.含通知單 ? '通知單＋' : ''}簽到表（Word）</button><button class="btn small danger" type="button" data-act="delMeeting" data-i="${i}">刪除這次會議</button></div></div>`;
}

/* ---------- 文件資料 ---------- */
function rosterStats(s = S.settings) {
  const r = s.名冊.filter((x) => x.姓名);
  return { 總數: r.length, 女: r.filter((x) => x.性別 === '女').length, 男: r.filter((x) => x.性別 === '男').length, 有性別: r.some((x) => x.性別) };
}
function snapshot(c) {
  c.審查.委員 = S.settings.名冊.filter((r) => r.審查 && r.姓名).map((r) => ({ id: r.id, 編組職稱: r.編組職稱, 職稱: r.職稱, 性別: r.性別, 姓名: r.姓名, 出席: true }));
  c.審查.統計 = rosterStats();
}
function build(key, c, opt = {}) {
  const s = S.settings; const W = [];
  const need = (v, msg) => { if (!String(v ?? '').trim()) W.push(msg); };
  const needDate = (v, label) => { if (!v) W.push(`尚未填${label}`); else if (!dateOK(v)) W.push(`${label}的年份不正確（日期欄請用西元年，115年＝2026年）`); };
  need(c.案號, '尚未填寫校安通報編號（案件資料）');
  if (s.範例) W.push('學校設定仍是範例資料，請到「學校設定」改成貴校資料');
  if (key === 'review_meeting') {
    const R = c.審查, t1 = timeParts(R.開始), t2 = timeParts(R.結束);
    need(s.學校全銜, '學校設定缺少「學校全銜」（簽到表標題用）');
    needDate(R.日期, '會議日期'); need(R.開始, '尚未填開會時間'); need(R.結束, '尚未填散會時間'); need(R.主持人, '尚未填會議主持人');
    if (R.開始 && R.結束 && R.結束 <= R.開始) W.push('散會時間早於或等於開會時間，請確認');
    const panel = Array.isArray(R.委員) && R.委員.length ? R.委員 : s.名冊.filter((r) => r.審查 && r.姓名).map((r) => ({ ...r, 出席: true }));
    const present = panel.filter((r) => r.出席);
    if (!panel.length) W.push('沒有審查小組委員名單，簽到表與出席委員會是空的（請到學校設定的名冊勾選審查小組）');
    else if (panel.length !== 3) W.push(`審查小組應由校長指派3人組成（準則第24條），目前名單有 ${panel.length} 人`);
    if (R.決議 === '不受理') {
      need(R.理由, '不受理須寫具體理由（準則第25條第4項：不受理之書面通知應敘明理由）');
      if (panel.length && present.length < panel.length) W.push('不受理須經審查小組委員全體一致同意，目前有委員未出席');
    }
    const st = R.統計 || rosterStats();
    if (!st.有性別) W.push('名冊未填性別，性別比例會留空白');
    const rej = REJECT.find((r) => r[0] === R.款次) || REJECT[0];
    return { W, name: `${c.案號 || '未填案號'}_審查小組會議紀錄`, data: {
      學校全銜: s.學校全銜, 案號: c.案號, 會議時間: roc(R.日期), 會議星期: wk(R.日期), 時段: t1.時段, 會議時: t1.時, 會議分: t1.分,
      結束時段: t2.時段, 結束時: t2.時, 結束分: t2.分, 會議地點: R.地點, 會議主持人: R.主持人, 紀錄: R.紀錄,
      出席委員: present.map((r) => r.姓名 + '委員').join('、'), 列席人員: R.列席 || '無', 說明: R.說明,
      受理: R.決議 === '受理', 不受理: R.決議 === '不受理', 不受理款次: rej[0], 不受理事由: rej[1], 不受理理由: endDot(R.理由), 其他決議: lines(R.其他決議),
      簽到名單: panel.map((r) => ({ 編組職稱: r.編組職稱, 職稱: r.職稱, 性別: r.性別, 姓名: r.姓名 })),
      審查委員數: String(panel.length), 出席人數: String(present.length),
      委員總數: st.總數 ? String(st.總數) : '______', 女性人數: st.總數 && st.有性別 ? String(st.女) : '_____', 男性人數: st.總數 && st.有性別 ? String(st.男) : '_____' } };
  }
  if (key === 'accept_letter' || key === 'reject_letter') {
    const F = c.函, R = c.審查, rej = REJECT.find((r) => r[0] === R.款次) || REJECT[0];
    need(s.學校全銜, '學校設定缺少「學校全銜」'); need(c.檢舉人姓名, '尚未填檢舉人姓名（案件資料）');
    needDate(c.檢舉日期, '接獲檢舉日期（案件資料）'); needDate(R.日期, '審查會議日期'); needDate(F.發文日期, '發文日期'); need(F.發文字號, '尚未填發文字號');
    if (key === 'reject_letter') { need(R.理由, '不受理須寫具體理由（到「審查小組會議」填寫）'); if (!F.附陳情書) W.push('函的說明四寫「檢附陳情書格式1份」，但沒有勾選產生陳情書'); }
    if (F.送達方式 === '親送簽收' && !F.送達日期) W.push('親送簽收：簽收紀錄表的日期會留白，可在簽收時手寫');
    const dl = addWorkdays(c.檢舉日期, 20);
    if (dateOK(F.發文日期) && dl && F.發文日期 > dl) W.push(`發文日期晚於接獲檢舉後第20個工作日（${roc(dl)}），已逾期`);
    if (dateOK(F.發文日期) && dateOK(R.日期) && F.發文日期 < R.日期) W.push('發文日期早於審查會議日期');
    if (!/教育局/.test(F.副本)) W.push('副本沒有列教育局（臺南市流程規定通知函應副知教育局）');
    if (F.承辦資訊 && !s.聯絡人) W.push('學校設定缺少承辦人，函的右上方會只印「承辦人：」');
    return { W, name: `${c.案號 || '未填案號'}_${key === 'accept_letter' ? '受理' : '不受理'}通知函`, data: {
      學校全銜: s.學校全銜, 承辦資訊: !!F.承辦資訊, 聯絡人: s.聯絡人, 聯絡電話: s.聯絡電話, 檔號: F.檔號, 保存年限: F.保存年限,
      檢舉人姓名: c.檢舉人姓名, 發文日期: roc(F.發文日期), 發文字號: F.發文字號, 速別: F.速別, 密等: F.密等,
      附件: key === 'reject_letter' ? F.附件不受理 : F.附件, 副本: F.副本, 案號: c.案號, 檢舉日期: roc(c.檢舉日期), 審查日期: roc(R.日期),
      有地址: !!c.檢舉人地址, 檢舉人地址: c.檢舉人地址, 不受理款次: rej[0], 不受理事由: rej[1], 不受理理由: endDot(R.理由), 主管機關: s.主管機關 || '主管機關',
      附陳情書: key === 'reject_letter' && !!F.附陳情書, 親送: F.送達方式 === '親送簽收', 簽收日期: roc(F.送達日期) } };
  }
  if (key === 'team_meeting') {
    const m = c.會議[opt.i]; const t = timeParts(m.時間);
    need(s.學校全銜, '學校設定缺少「學校全銜」'); needDate(m.日期, '會議日期'); need(m.時間, '尚未填開始時間');
    const rows = m.簽到.filter((r) => r.姓名 || r.身分別);
    if (!rows.some((r) => r.姓名)) W.push('簽到名單還沒有姓名（會印出空白列）');
    if (m.含通知單) need(s.聯絡人, '學校設定缺少承辦人（開會通知單的聯絡人）');
    if (rows.some((r) => /學生|家長|監護/.test(r.身分別))) W.push('簽到名單列了學生或家長，依準則第39條保密規定，建議改用個別簽收單');
    const blanks = Array.from({ length: Math.max(0, Math.min(20, Number(m.空白列) || 0)) }, () => ({ 身分別: '', 姓名: '' }));
    const members = m.簽到.filter((r) => r.姓名 && /委員/.test(r.身分別)).map((r) => (/委員$/.test(r.姓名) ? r.姓名 : r.姓名 + '委員'));
    return { W, name: `${c.案號 || '未填案號'}_第${m.次數}次處理小組${m.類別}會議${m.含通知單 ? '通知單及' : ''}簽到表`, data: {
      學校全銜: s.學校全銜, 學年度: schoolYearOf(m.日期), 學期: semesterOf(m.日期), 案號: c.案號, 次數: String(m.次數), 會議類別: m.類別,
      會議日期: roc(m.日期), 會議星期: wk(m.日期), 時段: t.時段, 會議時: t.時, 會議分: t.分, 會議地點: m.地點, 主持人: m.主持人,
      聯絡人: s.聯絡人, 聯絡電話: s.聯絡電話, 出席者: members.join('、'), 列席者: m.列席 || '無', 抄本: m.抄本, 含開會通知單: !!m.含通知單,
      簽到名單: [...rows.map((r) => ({ 身分別: r.身分別, 姓名: r.姓名 })), ...blanks] } };
  }
  if (key === 'interview_notice') {
    const I = c.訪談; let P = I.受訪者.map((p, i) => ({ p, i }));
    if (opt.one != null) P = P.filter((x) => x.i === Number(opt.one));
    need(s.學校簡稱 || s.學校全銜, '學校設定缺少「學校簡稱」（通知單標題用）'); need(s.聯絡人, '學校設定缺少承辦人（通知單聯絡人）');
    needDate(I.繳回期限, '回執繳回期限'); need(I.地點, '尚未填訪談地點');
    if (I.收件日期 && !dateOK(I.收件日期)) W.push('簽收紀錄表日期的年份不正確');
    if (!P.length) W.push('尚未加入受訪者');
    P.forEach(({ p, i }) => {
      const who = `第${i + 1}位受訪者`;
      if (!p.姓名) W.push(`${who}尚未填姓名`);
      if (!p.日期 || !p.時間) W.push(`${who}尚未填訪談日期或時間`); else if (!dateOK(p.日期)) W.push(`${who}的訪談日期年份不正確`);
      if (dateOK(I.繳回期限) && dateOK(p.日期) && I.繳回期限 > p.日期) W.push(`${who}的訪談日期早於回執繳回期限`);
    });
    const mins = (p) => { const [h, m] = (p.時間 || '0:0').split(':').map(Number); return h * 60 + m; };
    const A = I.受訪者.filter((p) => p.身分 === '行為人'), B = I.受訪者.filter((p) => p.身分 === '被行為人');
    if (A.some((a) => B.some((b) => a.日期 && a.日期 === b.日期 && Math.abs(mins(a) - mins(b)) < 60))) W.push('行為人與被行為人同一天訪談且間隔不到60分鐘，請安排不同候訪處，避免變相對質（準則第39條）');
    const one = opt.one != null && P[0] ? `_受訪者${P[0].i + 1}` : '';
    return { W, name: `${c.案號 || '未填案號'}_訪談工作通知單${one}`, data: {
      學校簡稱: s.學校簡稱 || s.學校全銜, 小組名稱: s.小組名稱 || '防制校園霸凌因應小組', 學年度: schoolYearOf(P[0]?.p.日期), 學期: semesterOf(P[0]?.p.日期), 訪談地點: I.地點, 聯絡人: s.聯絡人, 聯絡電話: s.聯絡電話, 法定說明: !!I.法定說明,
      受訪者: P.map(({ p }) => { const t = timeParts(p.時間); const day = dateOK(p.日期) ? `${roc(p.日期)}（${wk(p.日期)}）` : '＿＿＿年＿＿月＿＿日（＿）';
        return { 姓名: p.姓名, 案號: p.案號 || c.案號, 訪談日期: roc(p.日期), 訪談星期: wk(p.日期), 訪談時間: day + (t.時段 ? tmText(p.時間) : '＿＿午＿＿時＿＿分'),
        學年度: schoolYearOf(p.日期), 學期: semesterOf(p.日期), 時段: t.時段, 訪談時: t.時, 訪談分: t.分, 繳回時間: dateOK(I.繳回期限) ? roc(I.繳回期限) : '＿＿月＿＿日', 收件日期: roc(I.收件日期), 填寫年: fillYear(I, p) }; }), 簽收表: !!I.簽收表 } };
  }
  throw new Error('unknown doc ' + key);
}

/* ---------- 產生 Word ---------- */
function b64ToBytes(b64) { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
function bytesToB64(u8) { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
const tplB64 = (key) => S.tpl[key]?.b64 || window.BUILTIN_TEMPLATES[key].b64;
function renderBytes(b64, data) {
  const doc = new window.docxtemplater(new window.PizZip(b64ToBytes(b64)), { paragraphLoop: true, linebreaks: true, nullGetter: () => '' });
  doc.render(deepClean(data));
  const z = doc.getZip(); Object.keys(z.files).filter((n) => z.files[n].dir).forEach((n) => delete z.files[n]);
  return z.generate({ type: 'uint8array', compression: 'DEFLATE' });
}
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
function download(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 60000);
}
function tplErrorText(e) {
  const list = e?.properties?.errors || [e];
  const zh = (x) => {
    const P = x.properties || {}; const tag = String(P.xtag || P.context || '').slice(0, 20);
    const msg = { unclosed_tag: `欄位「{${tag}」少了右大括號 }`, unopened_tag: `欄位「${tag}}」少了左大括號 {`, duplicate_open_tag: `「${tag}」多了一個 {`,
      duplicate_close_tag: `「${tag}」多了一個 }`, unclosed_loop: `區塊「{#${tag}}」沒有對應的結尾 {/${tag}}`, unopened_loop: `結尾「{/${tag}}」沒有對應的開頭`,
      closing_tag_does_not_match_opening_tag: `區塊開頭與結尾名稱不一致（${tag}）`, invalid_xml_characters: `欄位「${tag}」含有 Word 無法接受的特殊字元（常見於從 PDF 或 Word 複製）` }[P.id];
    return msg || x.message || String(x);
  };
  return list.map(zh).slice(0, 4).join('；');
}
// 自訂對話框（瀏覽器內建 confirm 在部分環境會被擋）
function ask({ title, html, ok = '確定', no = '取消', check }) {
  return new Promise((resolve) => {
    const d = $('#ask'); $('#askTitle').textContent = title; $('#askBody').innerHTML = html; $('#askOk').textContent = ok; $('#askNo').textContent = no;
    const done = (v) => { d.close(); resolve(v); };
    $('#askOk').onclick = () => { if (check && !check()) return; done(true); };
    $('#askNo').onclick = () => done(false);
    d.oncancel = (e) => { e.preventDefault(); done(false); };
    d.showModal(); (check ? $('#askBody input') : $('#askNo'))?.focus();
  });
}
async function generate(key, opt) {
  const c = cur(); if (!c) return;
  let r;
  try { r = build(key, c, opt); } catch (e) { console.error(e); toast('產生失敗：資料讀取錯誤', { ms: 8000 }); return; }
  if (r.W.length) {
    const go = await ask({ title: `還有 ${r.W.length} 項提醒`, html: `<ul class="cl">${r.W.map((w) => `<li>${esc(w)}</li>`).join('')}</ul><p class="hint" style="margin:8px 0 0">可以回去補填，或先產生、空白處再手寫。</p>`, ok: '仍要產生', no: '回去補填' });
    if (!go) { const ul = $('.warns:not(:empty)'); if (ul) { ul.scrollIntoView({ block: 'center' }); } return; }
  }
  try {
    download(new Blob([renderBytes(tplB64(key), r.data)], { type: DOCX_MIME }), safeName(r.name) + '.docx');
    toast(`已下載「${safeName(r.name)}.docx」。Chrome／Edge 可按 Ctrl+J 開啟下載清單。`, { ms: 7000 });
  } catch (e) {
    console.error(e);
    toast('產生失敗：' + tplErrorText(e) + (S.tpl[key] ? '（目前使用自訂範本，可在學校設定還原預設範本）' : ''), { ms: 10000 });
  }
}
function zipAll() {
  const c = cur(); if (!c) return;
  const jobs = [['review_meeting', {}], [c.審查.決議 === '不受理' ? 'reject_letter' : 'accept_letter', {}]];
  if (c.審查.決議 !== '不受理') { c.會議.forEach((m, i) => jobs.push(['team_meeting', { i }])); if (c.訪談.受訪者.length) jobs.push(['interview_notice', {}]); }
  const z = new window.PizZip(); let ok = 0; const fails = []; let warns = 0;
  for (const [k, o] of jobs) {
    try { const r = build(k, c, o); warns += r.W.length; z.file(safeName(r.name) + '.docx', renderBytes(tplB64(k), r.data)); ok++; } catch (e) { fails.push(DOCS[k].label); }
  }
  if (!ok) { toast('沒有可以打包的文件：' + fails.join('、') + '產生失敗', { ms: 8000 }); return; }
  download(z.generate({ type: 'blob', compression: 'DEFLATE' }), safeName(`${c.案號 || '未填案號'}_霸凌事件表件`) + '.zip');
  toast(`已打包 ${ok} 份文件` + (fails.length ? `；${fails.join('、')}產生失敗` : '') + (warns ? `；共有 ${warns} 項提醒，請開檔檢查空白處` : ''), { ms: 8000 });
}

/* ---------- 行事曆（.ics） ---------- */
const icsEsc = (s) => String(s).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
function icsFold(line) {
  const out = []; let cur = ''; let bytes = 0;
  for (const ch of line) { const b = new TextEncoder().encode(ch).length; if (bytes + b > (out.length ? 73 : 74)) { out.push(cur); cur = ''; bytes = 0; } cur += ch; bytes += b; }
  out.push(cur); return out.join('\r\n ');
}
function icsEvents(c) {
  return nodes(c).map((n) => ({ n, s: status(n) })).filter((x) => !x.s.done && !x.s.na && x.n.due).map(({ n }) => n);
}
function makeICS(list) {
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//bullyforms//霸凌事件表件產生器//ZH', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH', 'X-WR-CALNAME:霸凌案件期限'];
  list.forEach(({ c, n }) => {
    const title = `霸凌案 ${c.案號 || '未填案號'}：${n.label}${n.info ? '屆滿' : '期限'}`;
    const desc = `${n.rule}（${n.basis}）。期限 ${n.kind === 'hr' ? rocDT(n.due) : rocW(n.due)}。日期有變動時，請從網站重新匯出。`;
    L.push('BEGIN:VEVENT', `UID:${c.id}-${n.k}@bullyforms`, `DTSTAMP:${stamp}`);
    if (n.kind === 'hr') { const d = n.due.replace(/[-:]/g, ''); L.push(`DTSTART:${d}00`, 'DURATION:PT30M'); }
    else { const d = n.due.replace(/-/g, ''); L.push(`DTSTART;VALUE=DATE:${d}`, `DTEND;VALUE=DATE:${addDays(n.due, 1).replace(/-/g, '')}`); }
    L.push(icsFold(`SUMMARY:${icsEsc(title)}`), icsFold(`DESCRIPTION:${icsEsc(desc)}`));
    if (n.kind !== 'hr') L.push('BEGIN:VALARM', 'ACTION:DISPLAY', icsFold(`DESCRIPTION:${icsEsc(title)}`), 'TRIGGER:-PT39H', 'END:VALARM', 'BEGIN:VALARM', 'ACTION:DISPLAY', icsFold(`DESCRIPTION:${icsEsc(title)}`), 'TRIGGER:-PT15H', 'END:VALARM');
    L.push('END:VEVENT');
  });
  L.push('END:VCALENDAR');
  return L.join('\r\n') + '\r\n';
}
function exportICS(cases) {
  const list = cases.flatMap((c) => icsEvents(c).map((n) => ({ c, n })));
  if (!list.length) { toast('目前沒有尚未完成、可計算的期限'); return; }
  const name = cases.length === 1 ? `霸凌案件期限_${cases[0].案號 || '未填案號'}` : `霸凌案件期限_全部_${isoToday().replace(/-/g, '')}`;
  download(new Blob([makeICS(list)], { type: 'text/calendar;charset=utf-8' }), safeName(name) + '.ics');
  toast(`已匯出 ${list.length} 個期限。用 Google 日曆「設定 → 匯入」或直接以 Outlook 開啟。`, { ms: 8000 });
}

/* ---------- 即時更新（星期、警告、流程狀態、期限） ---------- */
function stepStatus(c) {
  const R = c.審查, rej = R.決議 === '不受理' && R.日期, nd = nextDue(c);
  return {
    basic: c.案號 && c.檢舉日期 && c.檢舉人姓名 ? ['done', '已填'] : ['', '待填'],
    review: R.日期 && R.開始 && R.結束 ? ['done', '決議' + R.決議] : ['', '待填'],
    letter: c.函.發文字號 && dateOK(c.函.發文日期) ? ['done', '已發文'] : ['', '待填'],
    team: rej ? ['skip', '不適用'] : c.會議.length ? ['done', `${c.會議.length} 次`] : ['', '尚無'],
    interview: rej ? ['skip', '不適用'] : c.訪談.受訪者.length ? ['done', `${c.訪談.受訪者.length} 人`] : ['', '尚無'],
    deadline: nd ? [nd.cls === 'ok' ? 'done' : nd.cls, nd.text] : ['', '待填日期'],
  };
}
function rosterSummary() {
  const el = $('#rosterSum'); if (!el) return;
  const st = rosterStats(); const panel = S.settings.名冊.filter((x) => x.姓名 && x.審查).length;
  el.textContent = `目前 ${st.總數} 人（女 ${st.女}、男 ${st.男}），勾選審查小組 ${panel} 人。` + (st.總數 && (st.總數 < 5 || st.總數 > 11) ? '高級中等以下學校防制委員會應為5至11人（準則第7條），請確認。' : '') + (st.總數 && panel !== 3 ? '校長應指派3人組成審查小組（準則第24條）。' : '');
}
function refresh() {
  rosterSummary();
  const c = cur(); if (!c) return;
  $$('[data-d]').forEach((el) => {
    const d = el.dataset.d; el.classList.remove('bad');
    if (d === 'deadline') { const dl = addWorkdays(c.檢舉日期, 20); el.textContent = c.檢舉日期 && !dateOK(c.檢舉日期) ? '年份不正確：日期欄請用西元年（115年＝2026年）' : dl ? `通知是否受理期限：${rocW(dl)}（第20個工作日）` : ''; if (c.檢舉日期 && !dateOK(c.檢舉日期)) el.classList.add('bad'); return; }
    if (d === 'report') { const due = addHours(c.時程.知悉, 24); el.textContent = due ? `校安通報期限：${rocDT(due)}` : ''; return; }
    const [kind, ...rest] = d.split(':'); const v = getPath(rest.join(':'));
    if ((kind === 'wk' || kind === 'roc') && v && !dateOK(v)) { el.textContent = '年份不正確：日期欄請用西元年（115年＝2026年）'; el.classList.add('bad'); return; }
    el.textContent = kind === 'wk' ? (v ? `${roc(v)}（星期${wk(v)}）${offMap().has(v) ? `・${offMap().get(v)}` : ''}` : '') : kind === 'roc' ? roc(v) : kind === 'tm' ? tmText(v) : '';
  });
  $$('[data-show="reject"]').forEach((el) => { el.hidden = c.審查.決議 !== '不受理'; });
  const law = $('#rejectLaw'); if (law) { const r = REJECT.find((x) => x[0] === c.審查.款次) || REJECT[0]; law.textContent = `第${r[0]}款：${r[1]}。${r[2]}`; }
  const fill = (k, list) => { const ul = $(`[data-w="${k}"]`); if (ul) ul.innerHTML = list.map((w) => `<li>${esc(w)}</li>`).join(''); };
  if ($('[data-w="basic"]')) {
    const W = []; if (!c.案號) W.push('尚未填寫校安通報編號'); if (!c.檢舉日期) W.push('尚未填接獲檢舉日期'); else if (!dateOK(c.檢舉日期)) W.push('接獲檢舉日期的年份不正確');
    if (!c.檢舉人姓名) W.push('尚未填檢舉人姓名');
    const n = nodes(c)[0]; const s = status(n); if (s.cls === 'bad') W.push('校安通報已超過知悉後24小時');
    fill('basic', W);
  }
  if ($('[data-w="review"]')) fill('review', build('review_meeting', c).W);
  if ($('[data-w="letter"]')) fill('letter', build(c.審查.決議 === '不受理' ? 'reject_letter' : 'accept_letter', c).W);
  c.會議.forEach((m, i) => {
    const card = $(`[data-meeting="${i}"]`); if (!card) return;
    fill(`team${i}`, build('team_meeting', c, { i }).W);
    $('[data-mtitle]', card).textContent = `第 ${m.次數} 次${m.類別 === '會前' ? '會前' : m.類別}會議`;
    $('[data-mbtn]', card).textContent = `產生第 ${m.次數} 次會議${m.含通知單 ? '通知單＋' : ''}簽到表（Word）`;
  });
  if ($('[data-w="interview"]')) fill('interview', build('interview_notice', c).W);
  const ss = stepStatus(c);
  $$('[data-status]').forEach((el) => { const [cls, txt] = ss[el.dataset.status]; el.className = cls; el.textContent = txt; });
  const h = $('.casehead h2'); if (h) h.textContent = c.簡稱 || '案號 ' + (c.案號 || '（尚未填寫）');
  const hd = $('#headDue'); const nd = nextDue(c); if (hd && nd) { hd.className = `badge ${nd.cls}`; hd.textContent = nd.text; }
}
// 期限頁：結構沒變時只更新文字，避免打字時游標跳走；有新增或減少項目才整頁重畫
const deadlineSig = (c) => nodes(c).map((n) => n.k + (n.ext && n.start && !status(n).done ? 'E' + c.時程.延長 : '')).join('|');
function refreshDeadlinePage() {
  const c = cur(); if (!c || (S.step[c.id] || 'basic') !== 'deadline') return;
  const ol = $('#stepBody .tl'); if (!ol) return;
  if (ol.dataset.sig !== deadlineSig(c)) {
    const a = document.activeElement?.dataset?.b;
    $('#stepBody').innerHTML = STEP_VIEWS.deadline(c); refresh();
    if (a) $(`#stepBody [data-b="${CSS.escape(a)}"]`)?.focus();
    return;
  }
  nodes(c).forEach((n) => {
    const li = $(`li[data-node="${n.k}"]`, ol); if (!li) return; const s = status(n);
    li.classList.toggle('na', !!s.na);
    const dot = $('.dot', li); dot.className = `dot ${s.cls}`; dot.textContent = s.dot;
    $('.what small', li).textContent = nodeSub(n);
    const b = $(':scope > .badge', li); b.className = `badge ${s.cls}`; b.textContent = s.text;
  });
}

/* ---------- 對話框：學校設定 / 備份 / 說明 ---------- */
function openDialog(title, html) { $('#dlgTitle').textContent = title; $('#dlgBody').innerHTML = html; const d = $('#dlg'); if (!d.open) d.showModal(); }
function settingsHTML() {
  const s = S.settings;
  const years = Object.entries(CAL).map(([y, v]) => `${Number(y) - 1911}年`).join('、');
  return `${s.範例 ? '<div class="banner"><span>目前是「載入範例」帶入的範例學校資料，正式使用前請改成貴校資料。</span><button class="btn small" type="button" data-act="clearSample">清除範例學校資料</button></div>' : ''}
  <div class="grid">
    ${field('學校全銜', 's:學校全銜', { req: 1, ph: '例：臺南市立○○高級中學' })}
    ${field('學校簡稱', 's:學校簡稱', { ph: '例：○○中學（通知單標題）' })}
    ${field('訪談通知單上的小組名稱', 's:小組名稱', { note: '準則已改由處理小組負責調查，請依學校實際名稱填寫' })}
    ${field('主管機關（陳情受理機關）', 's:主管機關', { note: '市立學校為臺南市政府教育局' })}
    ${field('通知函副知機關', 's:副知機關')}
    ${field('承辦人／聯絡人', 's:聯絡人', { ph: '例：○○○組長' })}
    ${field('聯絡電話', 's:聯絡電話', { ph: '例：06-1234567轉19' })}
    ${field('發文字號開頭', 's:字號字頭', { ph: '例：南○學字第' })}
    ${field('審查會議預設地點', 's:審查地點', { ph: '例：學務處' })}
    ${field('處理小組／訪談預設地點', 's:處理地點', { ph: '例：行政大樓三樓會議室' })}
  </div>
  <div class="sub-card"><h4>防制委員會名冊（表件 0）</h4>
    <p class="hint">勾選「審查小組」（校長指派的3位審查委員）的人會列在審查會議簽到表；全部委員用來計算「本會委員人數」與性別比例。</p>
    <table class="t stack"><thead><tr><th>編組職稱</th><th>姓名</th><th>職稱</th><th>性別</th><th>審查小組</th><th></th></tr></thead><tbody>
    ${s.名冊.map((r, i) => `<tr>
      <td data-l="編組職稱"><input type="text" list="dlRoles2" aria-label="編組職稱" data-b="s:名冊.${i}.編組職稱" value="${esc(r.編組職稱)}"></td>
      <td data-l="姓名"><input type="text" aria-label="姓名" data-b="s:名冊.${i}.姓名" value="${esc(r.姓名)}"></td>
      <td data-l="職稱"><input type="text" aria-label="職稱" data-b="s:名冊.${i}.職稱" value="${esc(r.職稱)}"></td>
      <td data-l="性別"><select aria-label="性別" data-b="s:名冊.${i}.性別" style="min-width:5em">${['', '女', '男'].map((o) => `<option value="${o}"${r.性別 === o ? ' selected' : ''}>${o || '—'}</option>`).join('')}</select></td>
      <td class="c" data-l="審查小組"><input type="checkbox" aria-label="列入審查小組" data-b="s:名冊.${i}.審查"${r.審查 ? ' checked' : ''}></td>
      <td><button class="iconbtn" type="button" aria-label="上移" title="上移" data-act="upRow" data-i="${i}">↑</button><button class="iconbtn" type="button" aria-label="刪除" title="刪除" data-act="delRow" data-i="${i}">×</button></td></tr>`).join('')}
    </tbody></table>
    <datalist id="dlRoles2">${ROLES.map((r) => `<option value="${r}"></option>`).join('')}</datalist>
    <div class="row" style="margin-top:8px"><button class="btn small" type="button" data-act="addRow">＋ 新增委員</button>${s.名冊.length ? '' : '<button class="btn small" type="button" data-act="roster0">套用教育局名冊格式（列出各編組職稱）</button>'}</div>
    <p class="hint" id="rosterSum" style="margin:10px 0 0"></p>
  </div>
  <div class="sub-card"><h4>不上班日（颱風假、臨時停班、校內補假）</h4>
    <p class="hint">期限計算已內建 ${esc(years)}人事行政總處辦公日曆${EXTRA.length ? `，以及集中維護的 ${EXTRA.length} 個不上班日（offdays.js）` : ''}。只有本校停班的日子請加在這裡（只存在這台電腦）。</p>
    ${s.停班日.length ? `<table class="t stack"><thead><tr><th>日期</th><th>說明</th><th></th></tr></thead><tbody>${s.停班日.map((r, i) => `<tr><td data-l="日期"><input type="date" aria-label="日期" data-b="s:停班日.${i}.日期" value="${esc(r.日期)}"></td><td data-l="說明"><input type="text" aria-label="說明" data-b="s:停班日.${i}.說明" value="${esc(r.說明)}" placeholder="例：颱風停班"></td><td><button class="iconbtn" type="button" aria-label="刪除" title="刪除" data-act="delOff" data-i="${i}">×</button></td></tr>`).join('')}</tbody></table>` : ''}
    <div class="row" style="margin-top:8px"><button class="btn small" type="button" data-act="addOff">＋ 新增不上班日</button></div>
  </div>
  <details class="sub-card"><summary><strong>Word 範本管理（進階）</strong></summary>
    <p class="hint">想改文字或版面：先下載範本，用 Word 修改（保留大括號裡的欄位，例如 <code>{案號}</code>），再上傳。自訂範本只存在這台電腦，檔案請小於 1 MB。</p>
    <table class="t stack"><thead><tr><th>文件</th><th>目前使用</th><th></th></tr></thead><tbody>
    ${Object.entries(DOCS).map(([k, d]) => `<tr><td data-l="文件">${esc(d.label)}<br><small style="color:var(--mute)">${esc(d.form)}</small></td><td data-l="目前使用">${S.tpl[k] ? `自訂（${esc(S.tpl[k].name)}）` : '預設'}</td>
      <td style="white-space:nowrap"><button class="btn small" type="button" data-act="tplDown" data-k="${k}">下載</button>
      <label class="btn small" style="display:inline-flex;align-items:center">上傳<input type="file" class="sr-only" accept=".docx" data-act="tplUp" data-k="${k}"></label>
      ${S.tpl[k] ? `<button class="btn small" type="button" data-act="tplReset" data-k="${k}">還原預設</button>` : ''}
      <button class="btn small" type="button" data-act="tplFields" data-k="${k}">欄位</button></td></tr>`).join('')}
    </tbody></table><div id="tplFieldsOut" class="law" hidden></div>
  </details>
  <div class="row" style="margin-top:16px"><button class="btn primary" type="button" data-act="dlgDone">完成</button><span class="hint" style="margin:0">輸入的內容會自動儲存。</span></div>`;
}
function backupHTML() {
  const last = S.lastExport ? new Date(S.lastExport).toLocaleString('zh-TW') : '從未';
  return `<p>資料只存在這台電腦的瀏覽器（${esc(modeText())}）。換電腦、換瀏覽器，或清除瀏覽紀錄前，請先匯出備份檔，並妥善保管（內含學生個資，不要用 LINE 或電子郵件傳送）。</p>
  <p class="hint">上次匯出備份：${esc(last)}</p>
  <div class="row"><button class="btn primary" type="button" data-act="export">匯出備份檔（.json）</button>
  <label class="btn" style="display:inline-flex;align-items:center">匯入備份檔<input type="file" class="sr-only" accept=".json,application/json" data-act="import"></label></div>
  <p class="hint" style="margin-top:12px">匯入前會先列出會新增、覆蓋哪些案件，由您確認後才會套用。</p>
  <div class="sub-card"><h4>清除這台電腦上的資料</h4><p class="hint">在公用電腦使用完畢時建議清除。清除後無法復原。</p>
  <button class="btn danger" type="button" data-act="wipe">清除所有案件與設定</button></div>`;
}
function helpHTML() {
  return `<h4>流程</h4><ol>
  <li>「學校設定」填一次學校資料與防制委員會名冊。</li>
  <li>左上「新增案件」，填校安通報編號、檢舉日期、檢舉人、知悉時間。</li>
  <li>依序完成：審查小組會議 → 受理／不受理通知函 → 處理小組會議簽到表 → 訪談工作通知單。每一步按「產生 Word」即下載。</li>
  <li>「期限與結案」會依日期算出每個法定期限；按「加入行事曆」可匯入 Google 日曆或 Outlook，讓手機提醒。</li>
  <li>不受理通知函會附上陳情書格式（準則第26條）；送達方式選「親送簽收」時，函後面會附文件簽收紀錄表。</li>
  <li>紅色提醒不會擋住產生，只提醒可能漏填或日期不合理之處。</li></ol>
  <h4>三個小組的關係</h4><ul>
  <li>防制委員會：學校常設，5至11人。</li>
  <li>審查小組：校長從防制委員會指派3人，決定受理或不受理。</li>
  <li>處理小組：受理後5個工作日內組成，負責調和或調查，委員過半數應外聘。</li></ul>
  <h4>期限怎麼算</h4><ul>
  <li>工作日：始日不算，扣除週末、人事行政總處公布的國定假日、集中維護的停班日，以及「學校設定 → 不上班日」。</li>
  <li>完成報告：依臺南市流程，從會前會日起算2個月；每延長一次加1個月，最多2次，延長須通知當事人。</li>
  <li>網站沒有開啟時不會提醒；要手機提醒請把期限加入行事曆。</li></ul>
  <h4>常見問題</h4><ul>
  <li>下載的檔案在哪裡：Chrome／Edge 按 Ctrl+J 開啟下載清單。iPad 在「檔案」App 的「下載項目」。</li>
  <li>換電腦怎麼辦：舊電腦「備份與還原 → 匯出」，新電腦「匯入」。網址版與雙擊 index.html 開啟的本機版，資料彼此不互通。</li>
  <li>表件內容依臺南市教育局 115 年 2 月公告版本整理；教育局更新表件時，可用「Word 範本管理」換成新範本。</li></ul>`;
}

/* ---------- 匯入（先驗證、再預覽、最後一次套用） ---------- */
let pendingImport = null;
function importPreview(text) {
  let d;
  try { d = JSON.parse(text); } catch (e) { throw new Error('檔案不是有效的備份檔'); }
  if (!d || typeof d !== 'object' || !Array.isArray(d.cases)) throw new Error('不是本網站匯出的備份檔');
  if ((Number(d.v) || 1) > VERSION) throw new Error('備份檔來自較新版本的網站，請先更新網站檔案');
  const incoming = normalize({ settings: d.settings, cases: d.cases, tpl: d.tpl, v: d.v });
  const local = new Map(S.cases.map((c) => [c.id, c]));
  const add = incoming.cases.filter((c) => !local.has(c.id));
  const same = incoming.cases.filter((c) => local.has(c.id));
  const localNewer = same.filter((c) => (local.get(c.id).更新 || 0) > (c.更新 || 0));
  pendingImport = { incoming, exported: d.exported };
  const hasLocalSchool = !!S.settings.學校全銜 && !S.settings.範例;
  const tplCount = Object.keys(incoming.tpl).length;
  return `<p>備份檔：${d.exported ? esc(new Date(d.exported).toLocaleString('zh-TW')) + ' 匯出，' : ''}共 ${incoming.cases.length} 件案件。</p>
    <ul class="cl"><li>新案件 ${add.length} 件，會直接加入。</li>${same.length ? `<li>本機也有的案件 ${same.length} 件${localNewer.length ? `（其中 ${localNewer.length} 件本機的版本比較新）` : ''}。</li>` : ''}</ul>
    ${same.length ? `<fieldset class="sub-card" style="margin-top:8px"><legend>本機也有的案件</legend>${radiosRaw('impMode', [['newer', '保留較新的版本（建議）'], ['backup', '一律用備份檔'], ['local', '一律保留本機']], 'newer')}</fieldset>` : ''}
    <div class="choice" style="margin-top:12px;flex-direction:column;align-items:flex-start">
      <label><input type="checkbox" id="impSettings"${hasLocalSchool ? '' : ' checked'}> 一併匯入學校設定與名冊（會取代本機的學校設定）</label>
      ${tplCount ? `<label><input type="checkbox" id="impTpl"> 一併匯入 ${tplCount} 份自訂 Word 範本（會取代本機的同名範本）</label>` : ''}
      ${S.cases.length ? '<label><input type="checkbox" id="impBackup" checked> 匯入前先下載目前資料的備份</label>' : ''}
    </div>
    <div class="row" style="margin-top:16px"><button class="btn primary" type="button" data-act="doImport">確認匯入</button><button class="btn" type="button" data-act="cancelImport">取消</button></div>`;
}
const radiosRaw = (name, opts, v) => `<div class="choice" style="flex-direction:column;align-items:flex-start">${opts.map(([k, t]) => `<label><input type="radio" name="${name}" value="${k}"${k === v ? ' checked' : ''}> ${esc(t)}</label>`).join('')}</div>`;
function doImport() {
  if (!pendingImport) return;
  const { incoming } = pendingImport;
  const mode = $('input[name="impMode"]:checked')?.value || 'newer';
  if ($('#impBackup')?.checked) exportData(true);
  const next = JSON.parse(JSON.stringify(S));
  if ($('#impSettings')?.checked) next.settings = incoming.settings;
  if ($('#impTpl')?.checked) Object.assign(next.tpl, incoming.tpl);
  const map = new Map(next.cases.map((c) => [c.id, c]));
  incoming.cases.forEach((c) => {
    const l = map.get(c.id);
    if (!l || mode === 'backup' || (mode === 'newer' && (c.更新 || 0) >= (l.更新 || 0))) map.set(c.id, c);
  });
  next.cases = [...map.values()];
  S = normalize(next); offCache = null; pendingImport = null;
  if (!cur()) curId = S.cases[0]?.id || null;
  save(true); $('#dlg').close(); renderSide(); renderMain(); toast(`已匯入 ${incoming.cases.length} 件案件`);
}

/* ---------- 範例 ---------- */
function loadSample() {
  if (!S.settings.學校全銜) {
    Object.assign(S.settings, { 範例: true, 學校全銜: '臺南市立範例高級中學', 學校簡稱: '範例中學', 聯絡人: '林○○組長', 聯絡電話: '06-0000000轉00', 字號字頭: '南範學字第', 審查地點: '學務處', 處理地點: '行政大樓三樓會議室',
      名冊: [['召集人', '張○○', '校長', '男', false], ['執行秘書', '李○○', '學務主任', '女', true], ['學務人員', '王○○', '生輔組長', '男', true], ['輔導人員', '陳○○', '輔導主任', '女', true], ['家長代表', '黃○○', '家長會代表', '女', false], ['外聘專家學者', '吳○○', '大學教授', '男', false], ['學生代表', '周○○', '學生會長', '女', false]].map(([編組職稱, 姓名, 職稱, 性別, 審查]) => ({ id: uid(), 編組職稱, 姓名, 職稱, 性別, 審查 })) });
  }
  const c = newCase(); const today = isoToday(); const back = (n) => { let d = today; let k = 0; while (k < n) { d = addDays(d, -1); if (isWorkday(d)) k++; } return d; };
  Object.assign(c, { 案號: '0000001', 簡稱: '範例：籃球場推擠', 檢舉日期: back(12), 檢舉人姓名: '範例家長', 檢舉人地址: '臺南市○○區○○路○號', 備註: '這是範例案件，可放心修改或刪除。' });
  c.時程.知悉 = `${back(12)}T10:00`; c.時程.通報 = `${back(12)}T15:30`;
  Object.assign(c.審查, { 日期: back(7), 開始: '15:00', 結束: '15:20', 主持人: '李○○主任', 紀錄: '王○○' });
  snapshot(c);
  Object.assign(c.函, { 發文日期: back(5), 發文字號: '南範學字第1150000001號', 送達方式: '雙掛號', 送達日期: back(3) });
  c.時程.組成 = back(3);
  c.會議.push(Object.assign(newMeeting(c), { 類別: '會前', 日期: addWorkdays(today, 3), 時間: '09:00', 簽到: [{ 身分別: '處理小組委員', 姓名: '甲○○' }, { 身分別: '處理小組委員', 姓名: '乙○○' }, { 身分別: '處理小組委員', 姓名: '丙○○' }] }));
  c.當事人 = [{ 身分: '行為人', 姓名: '範例學生乙', 班級: '801-05' }, { 身分: '被行為人', 姓名: '範例學生甲', 班級: '801-12' }];
  Object.assign(c.訪談, { 繳回期限: addWorkdays(today, 5), 地點: S.settings.處理地點, 受訪者: [{ 姓名: '範例學生甲', 身分: '被行為人', 案號: '', 日期: addWorkdays(today, 8), 時間: '09:20' }, { 姓名: '範例學生乙', 身分: '行為人', 案號: '', 日期: addWorkdays(today, 8), 時間: '10:30' }] });
  S.cases.push(c); S.step[c.id] = 'deadline'; setCurrent(c.id); save(true); renderSide(); renderMain();
  toast('已載入範例案件（學校與人名都是範例），可以看看期限，或直接產生 Word 試試', { ms: 7000 });
}

/* ---------- 事件 ---------- */
document.addEventListener('input', (e) => {
  const t = e.target; const p = t.dataset?.b; if (!p) return;
  if (t.type === 'radio' && !t.checked) return;
  let v = t.type === 'checkbox' ? t.checked : t.type === 'number' ? (t.value === '' ? '' : Number(t.value)) : clean(t.value);
  try { setPath(p, v); } catch (err) { return; }
  if (p === 's:學校全銜' && S.settings.範例) S.settings.範例 = false;
  if (p.startsWith('s:停班日')) offCache = null;
  save();
  refreshDeadlinePage(); refresh(); renderSide();
});

let lastDeleted = null;
document.addEventListener('click', async (e) => {
  const t = e.target.closest('button,[data-case]'); if (!t) return;
  const c = cur();
  if (t.dataset.case) { setCurrent(t.dataset.case); renderSide(); renderMain(); window.scrollTo(0, 0); return; }
  if (t.dataset.step) {
    S.step[curId] = t.dataset.step; save(false, { data: false }); renderMain();
    const h = $('#stepBody h3'); if (h) { h.focus({ preventScroll: true }); $('#main').scrollIntoView({ block: 'start' }); }
    return;
  }
  if (t.dataset.gen) { generate(t.dataset.gen, { i: t.dataset.i != null ? Number(t.dataset.i) : undefined, one: t.dataset.one }); return; }
  const a = t.dataset.act; if (!a) return;
  const i = Number(t.dataset.i), j = Number(t.dataset.j);
  switch (a) {
    case 'settings': openSettings(); break;
    case 'newCase': addCase(); break;
    case 'sample': loadSample(); break;
    case 'reload': location.reload(); break;
    case 'delCase': {
      if (!(await ask({ title: '刪除此案件？', html: `<p>案件「${esc(c.簡稱 || c.案號 || '未填案號')}」的所有資料會從這台電腦刪除。刪除後 10 秒內可以復原。</p>`, ok: '刪除', no: '取消' }))) break;
      const idx = S.cases.findIndex((x) => x.id === c.id); lastDeleted = { c: S.cases[idx], idx };
      S.cases.splice(idx, 1); setCurrent(S.cases[0]?.id || null); save(true); renderSide(); renderMain();
      toast(`已刪除案件「${c.案號 || '未填案號'}」`, { ms: 10000, label: '復原', action: () => { if (!lastDeleted) return; S.cases.splice(lastDeleted.idx, 0, lastDeleted.c); setCurrent(lastDeleted.c.id); lastDeleted = null; save(true); renderSide(); renderMain(); } });
      break;
    }
    case 'addParty': c.當事人.push({ 身分: t.dataset.v || '被行為人', 姓名: '', 班級: '' }); save(); renderMain(); $$('[data-b^="c:當事人."][data-b$=".姓名"]').pop()?.focus(); break;
    case 'delParty': {
      const removed = c.當事人.splice(i, 1)[0]; save(); renderMain();
      toast(`已刪除當事人「${removed.姓名 || '未填姓名'}」`, { ms: 8000, label: '復原', action: () => { c.當事人.splice(i, 0, removed); save(); renderMain(); } });
      break;
    }
    case 'importParties': {
      const P = c.訪談.受訪者; const have = new Set(P.map((x) => x.姓名).filter(Boolean));
      const add = c.當事人.filter((x) => x.姓名 && !have.has(x.姓名));
      if (!add.length) { toast('案件資料裡的當事人都已經在受訪者名單中'); break; }
      let last = P[P.length - 1];
      add.forEach((x) => { const p = { 姓名: x.姓名, 身分: x.身分, 案號: '', 日期: last ? last.日期 : (c.會議[c.會議.length - 1]?.日期 || ''), 時間: last ? addMinutes(last.時間, 30) : '' }; P.push(p); last = p; });
      save(); renderMain(); toast(`已帶入 ${add.length} 位當事人，請確認每位的訪談時間`, { ms: 6000 });
      break;
    }
    case 'addMeeting': c.會議.push(newMeeting(c)); save(); renderMain(); $$('[data-meeting]').pop()?.scrollIntoView({ block: 'start' }); break;
    case 'delMeeting':
      if (await ask({ title: '刪除這次會議？', html: `<p>第 ${esc(c.會議[i].次數)} 次會議的資料會被刪除。</p>`, ok: '刪除' })) { c.會議.splice(i, 1); save(); renderMain(); }
      break;
    case 'addSign': c.會議[i].簽到.push({ 身分別: '', 姓名: '' }); save(); { const card = $(`[data-meeting="${i}"]`); card.outerHTML = meetingCard(c.會議[i], i); refresh(); $$(`[data-b^="c:會議.${i}.簽到."]`).slice(-2)[0]?.focus(); } break;
    case 'delSign': c.會議[i].簽到.splice(j, 1); save(); { const card = $(`[data-meeting="${i}"]`); card.outerHTML = meetingCard(c.會議[i], i); refresh(); $(`[data-meeting="${i}"] [data-act="addSign"]`)?.focus(); } break;
    case 'addPerson': {
      const P = c.訪談.受訪者; const last = P[P.length - 1];
      P.push({ 姓名: '', 身分: last ? '被行為人' : '檢舉人', 案號: '', 日期: last ? last.日期 : (c.會議[c.會議.length - 1]?.日期 || ''), 時間: last ? addMinutes(last.時間, 30) : '' });
      save(); renderMain(); const ins = $$('[data-b$=".姓名"]', $('#stepBody')); ins[ins.length - 1]?.focus(); break;
    }
    case 'delPerson':
      if (await ask({ title: '移除這位受訪者？', html: `<p>第 ${i + 1} 位受訪者的資料會被移除。</p>`, ok: '移除' })) { c.訪談.受訪者.splice(i, 1); save(); renderMain(); }
      break;
    case 'resnap':
      if (!c.審查.委員?.length || await ask({ title: '依目前名冊重新帶入？', html: '<p>出席勾選會重設為全部出席。</p>', ok: '重新帶入' })) { snapshot(c); save(); renderMain(); }
      break;
    case 'extend': c.時程.延長 = Math.min(2, c.時程.延長 + 1); save(); refreshDeadlinePage(); renderSide(); toast('已記錄延長。延長須通知當事人（準則第43條），請另發延長通知函。', { ms: 8000 }); break;
    case 'unextend': c.時程.延長 = Math.max(0, c.時程.延長 - 1); save(); refreshDeadlinePage(); renderSide(); break;
    case 'ics': exportICS([c]); break;
    case 'addRow': S.settings.名冊.push({ id: uid(), 編組職稱: '', 姓名: '', 職稱: '', 性別: '', 審查: false }); save(); openSettings(); $$('#dlgBody [data-b$=".編組職稱"]').pop()?.focus(); break;
    case 'delRow': {
      const removed = S.settings.名冊.splice(i, 1)[0]; save(); openSettings();
      toast(`已刪除委員「${removed.姓名 || '未填姓名'}」`, { ms: 8000, label: '復原', action: () => { S.settings.名冊.splice(i, 0, removed); save(); if ($('#dlg').open) openSettings(); } });
      break;
    }
    case 'upRow': if (i > 0) { const R = S.settings.名冊; [R[i - 1], R[i]] = [R[i], R[i - 1]]; save(); openSettings(); } break;
    case 'addOff': S.settings.停班日.push({ 日期: '', 說明: '' }); offCache = null; save(); openSettings(); $$('#dlgBody [data-b^="s:停班日."][type=date]').pop()?.focus(); break;
    case 'delOff': S.settings.停班日.splice(i, 1); offCache = null; save(); openSettings(); break;
    case 'clearSample':
      if (await ask({ title: '清除範例學校資料？', html: '<p>學校設定與名冊會清空，範例案件不受影響。</p>', ok: '清除' })) { S.settings = blankSettings(); offCache = null; save(true); openSettings(); }
      break;
    case 'tplDown': { const k = t.dataset.k; download(new Blob([b64ToBytes(tplB64(k))], { type: DOCX_MIME }), `範本_${DOCS[k].label}.docx`); break; }
    case 'tplReset': delete S.tpl[t.dataset.k]; save(true); openSettings(); toast('已還原為預設範本'); break;
    case 'tplFields': { const k = t.dataset.k; const out = $('#tplFieldsOut'); out.hidden = false; out.textContent = `${DOCS[k].label} 使用的欄位：` + tplTags(tplB64(k)).join('、'); break; }
    case 'export': exportData(); break;
    case 'zipAll': zipAll(); break;
    case 'doImport': doImport(); break;
    case 'cancelImport': pendingImport = null; openDialog('備份與還原', backupHTML()); break;
    case 'roster0':
      S.settings.名冊 = ROLES.slice(0, 8).map((r) => ({ id: uid(), 編組職稱: r, 姓名: '', 職稱: r === '召集人' ? '校長' : '', 性別: '', 審查: false })); save(); openSettings(); break;
    case 'dlgDone': $('#dlg').close(); break;
    case 'wipe': {
      const ok = await ask({ title: '清除這台電腦上的所有資料？',
        html: `<p>所有案件、學校設定與自訂範本都會刪除，無法復原。建議先匯出備份。</p><ul class="cl"><li>「下載」資料夾裡的 Word、.zip、.ics 與備份檔也含個資，請一併刪除或移到學校指定位置。</li><li>公用電腦建議用無痕視窗使用。</li></ul><label class="f" style="margin-top:10px"><span>請輸入「清除」兩個字確認</span><input type="text" id="wipeWord" autocomplete="off"></label>`,
        ok: '清除所有資料', no: '取消', check: () => $('#wipeWord').value.trim() === '清除' });
      if (!ok) break;
      try { localStorage.removeItem(KEY); localStorage.setItem(REV, String(readRev() + 1)); } catch (_) { /* ignore */ }
      S = blankState(); offCache = null; baseRev = readRev(); pending = false; setCurrent(null); $('#dlg').close(); renderSide(); renderMain(); toast('已清除');
      break;
    }
  }
});
document.addEventListener('change', (e) => {
  const t = e.target; if (t.type !== 'file' || !t.files?.[0]) return;
  const f = t.files[0]; const act = t.dataset.act;
  const rd = new FileReader();
  if (act === 'import') {
    rd.onload = () => {
      try { openDialog('確認匯入', importPreview(String(rd.result))); } catch (err) { toast('匯入失敗：' + err.message, { ms: 8000 }); }
    };
    rd.readAsText(f);
  } else if (act === 'tplUp') {
    const k = t.dataset.k;
    if (f.size > 1024 * 1024) { toast('範本檔超過 1 MB，請先壓縮範本裡的圖片再上傳', { ms: 8000 }); t.value = ''; return; }
    rd.onload = () => {
      const b64 = bytesToB64(new Uint8Array(rd.result));
      try { renderBytes(b64, {}); } catch (err) { toast('這個範本無法使用：' + tplErrorText(err), { ms: 10000 }); return; }
      const tags = tplTags(b64); const full = tags.filter((x) => /[｛｝]/.test(x)).length || /[｛｝]/.test(new window.PizZip(b64ToBytes(b64)).file('word/document.xml').asText());
      const prev = S.tpl[k]; S.tpl[k] = { b64, name: f.name };
      if (!save(true)) { if (prev) S.tpl[k] = prev; else delete S.tpl[k]; save(true); toast('瀏覽器空間不足，範本沒有存下來', { ms: 8000 }); return; }
      openSettings(); toast('已改用自訂範本：' + f.name + (full ? '。注意：範本中有全形大括號「｛｝」，那些地方不會被替換。' : ''), { ms: 8000 });
    };
    rd.readAsArrayBuffer(f);
  }
  t.value = '';
});
function tplTags(b64) {
  try { const xml = new window.PizZip(b64ToBytes(b64)).file('word/document.xml').asText().replace(/<[^>]+>/g, ''); return [...new Set([...xml.matchAll(/\{([^{}]+)\}/g)].map((m) => m[1]))]; } catch (e) { return []; }
}
function exportData(silent) {
  const d = new Date(); const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}`;
  download(new Blob([JSON.stringify({ app: 'bullyDocs', v: VERSION, exported: d.toISOString(), settings: S.settings, cases: S.cases, tpl: S.tpl }, null, 1)], { type: 'application/json' }), `霸凌表件備份_${stamp}.json`);
  S.lastExport = Date.now(); save(true, { data: false });
  if (!silent) { toast('已匯出備份檔。內含學生個資，請存到學校指定的位置，不要用 LINE 或電子郵件傳送。', { ms: 8000 }); if ($('#dlg').open && $('#dlgTitle').textContent === '備份與還原') openDialog('備份與還原', backupHTML()); else renderMain(); }
}
function openSettings() { openDialog('學校設定', settingsHTML()); refresh(); }
function addCase() {
  const c = newCase(); S.cases.push(c); S.step[c.id] = 'basic'; setCurrent(c.id); save(true); renderSide(); renderMain(); $('[data-b="c:案號"]')?.focus();
  try { navigator.storage?.persist?.(); } catch (e) { /* 不支援就算了 */ }
}
$('#newCase').addEventListener('click', addCase);
$('#navSettings').addEventListener('click', openSettings);
$('#navBackup').addEventListener('click', () => openDialog('備份與還原', backupHTML()));
$('#navHelp').addEventListener('click', () => openDialog('使用說明', helpHTML()));
$('#dlgClose').addEventListener('click', () => $('#dlg').close());
$('#dlg').addEventListener('close', () => { pendingImport = null; renderSide(); renderMain(); });
$('#caseSearch').addEventListener('input', renderSide);
$('#caseSort').addEventListener('change', renderSide);
$('#icsAll').addEventListener('click', () => exportICS(S.cases));
document.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); flush(); toast('資料會自動儲存；要帶到別台電腦請用「備份與還原」匯出'); } });

/* ---------- 啟動 ---------- */
load();
if (!window.docxtemplater || !window.PizZip || !window.BUILTIN_TEMPLATES) {
  $('#main').innerHTML = '<div class="card"><h3>網站檔案不完整</h3><p>找不到 lib 資料夾或 templates.js。請確認整個資料夾都已解壓縮或上傳，再打開 index.html。</p></div>';
} else {
  renderSide(); renderMain();
  if (!storageOK) toast('這個瀏覽器不允許儲存資料，關閉前請匯出備份', { ms: 10000 });
  setInterval(() => { if (document.visibilityState === 'visible' && !pending) { renderSide(); const hd = $('#headDue'); const c = cur(); if (hd && c) { const nd = nextDue(c); if (nd) { hd.className = `badge ${nd.cls}`; hd.textContent = nd.text; } } } }, 10 * 60 * 1000);
}
}
