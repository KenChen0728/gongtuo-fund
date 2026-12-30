import { createFirebaseStore, createDemoStore } from './data.js';
import { colName } from './xlsx.js';
import { sampleData } from './sample.js';

const VERSION = '2026.12.30.5';
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => (n < 0 ? '-' : '') + Math.abs(Math.round(n || 0)).toLocaleString('en-US');
const pct = (a, b) => b ? Math.round(a / b * 100) : 0;
const ls = { get(k) { try { return localStorage.getItem(k) } catch (e) { return null } }, set(k, v) { try { localStorage.setItem(k, v) } catch (e) { } } };

/* ===== 日期 ===== */
const clock = () => new Date();          // 預覽版會換掉這行，用來試 1 月的畫面
const NOW = clock();
const CY = NOW.getFullYear() - 1911, CM = NOW.getMonth() + 1, CD = NOW.getDate();
const ymNum = (y, m) => y * 100 + m;
const ymKey = (y, m) => `${y}-${String(m).padStart(2, '0')}`;
const CYM = ymNum(CY, CM);
const TODAY = `${CM}/${CD}`;
const TODAY_ISO = `${NOW.getFullYear()}-${String(NOW.getMonth() + 1).padStart(2, '0')}-${String(NOW.getDate()).padStart(2, '0')}`;
const shiftYM = (y, m, d) => { let t = y * 12 + (m - 1) + d; return { y: Math.floor(t / 12), m: t % 12 + 1 }; };
const daysIn = (y, m) => new Date(y + 1911, m, 0).getDate();

/* ===== 固定資料 ===== */
const NURSERIES = {
  wandan: { rsPers: ['1-6', '7-9'], short: '萬丹', code: '萬', full: '屏東縣萬丹鄉公設民營托嬰中心', tax: '00451325', assoc: '中華頭心手希望教育協會' },
  yuying: { short: '育英', code: '育', full: '屏東縣內埔鄉育英公設民營托嬰中心', tax: '00451697', assoc: '中華頭心手希望教育協會' },
  gongzheng: { short: '公正', code: '公', full: '屏東縣屏東市公正公設民營托嬰中心', tax: '94574090', assoc: '中華頭心手希望教育協會', reserved: 11 },
  shoutian: { short: '壽天', code: '壽', full: '高雄市岡山區壽天公共托嬰中心', tax: '61189590', assoc: '中華頭心手希望教育協會' },
};
const DEFAULT_CATS = [
  { src: '委辦費-業務費', items: ['影印機', '愛托付系統', '飲水機', '保全', '計畫督導津貼', '通訊網路費', '電費', '場地費', '保險', '消防申報', '外聘督導費', '104系統', '日常消耗用品', '行政文書辦公', '環境維護消毒', '冷氣清洗', '維修', '電腦維修及採購', '購置設備'] },
  { src: '營運收入支應-業務費', items: ['員工福利', '專業提升研習費', '教學活動及節慶活動用品', '玩具書籍', '幼兒退費'] },
  { src: '營運收入支應-餐點費', items: ['幼兒食材'] },
  { src: '營運收入支應-兒童團體保險', items: ['兒童團體保險'] },
  { src: '提升托育品質-業務費', items: ['業務費'] },
  { src: '提升托育品質-人事費', items: ['人事費'] },
  { src: '委辦費-行管費', items: ['行政管理費'] },
];
const SETTINGS_REV = 5;
// 委辦費-業務費的細項：上面那串是萬丹的；其他三間預設只有這 6 項，不用的可以在設定刪除、再加自己的。01 號四間都是計畫督導津貼
const OTHER_WB = ['影印機', '網路通訊費', '愛托付', '保險', '計畫督導津貼', '104系統'];
const OTHER_CATS = DEFAULT_CATS.map((g, i) => i ? g : { ...g, items: [...OTHER_WB] });
for (const n of ['yuying', 'gongzheng', 'shoutian']) NURSERIES[n].cats = OTHER_CATS;
const DEFAULTS = { rev: SETTINGS_REV, firstItem: '計畫督導津貼', pi: '', admBudget: 0, manualUntil: {}, director: '', reserved: 9, petty: 30000, supervisor: 5000, staff: [], wbPersonBudget: 0, wbPersonUsedBefore: 0, wbBizTotal: 0, budget: {}, usedBefore: {}, cats: DEFAULT_CATS, receiptNext: 1, receiptSkip: [], vendors: {} };
// 經費來源：內建的有顏色和報表位置；各公托自己加的（例如開辦費）列在年度報表下方的「其他經費來源」
const SRC_CLS = { '委辦費-業務費': 'wb', '委辦費-人事費': 'wb', '委辦費-行管費': 'adm', '營運收入支應-業務費': 'op', '營運收入支應-人事費': 'op', '營運收入支應-年終獎金': 'op', '營運收入支應-餐點費': 'food', '營運收入支應-兒童團體保險': 'ins', '提升托育品質-業務費': 'q', '提升托育品質-人事費': 'q' };
const COMMON = ['幼兒食材', '教學活動及節慶活動用品', '日常消耗用品', '行政文書辦公', '員工福利', '玩具書籍'];
const INCOME_SRC = ['優化比', '提升托育品質', '縣府補助款', '其他'];

/* ===== 狀態 ===== */
let store = null, NID = null, DEMO = false;
const S = () => store.state;
let N = { ...DEFAULTS };                 // 目前公托的設定（含預設）
// 12 月先填好的明年預算（budNext）到了那一年就換上：先在畫面上算好，再由 promoteBudget 存進資料庫（見「明年預算」）
let PROMO = null;
function refreshN() { PROMO = budPromo(S().settings); N = { ...DEFAULTS, ...(NURSERIES[NID] || {}), ...(S().settings || {}), ...(PROMO || {}) }; if (!N.cats || !N.cats.length) N.cats = DEFAULT_CATS; }
const cats = () => N.cats;
// 116 年起代班薪資記委辦業務費的「臨時/代理人員工資」（Ken 12/07）：116 年起自動列進委辦業務費細項（設定預算、業務費明細），115 年不出現
const SUB_CAT = '臨時/代理人員工資', subBiz = y => y >= 116;
const wbItems = (y = CY) => { const it = (cats().find(g => g.src === '委辦費-業務費') || DEFAULT_CATS[0]).items; return subBiz(y) && !it.includes(SUB_CAT) && !(N.wbOut || []).includes(SUB_CAT) ? [...it, SUB_CAT] : it };
let invKeep = null;
const invSrc = cat => invKeep && cat === invKeep.cat && invKeep.src ? invKeep.src : srcOf(cat);
const srcOf = cat => { for (const g of cats()) if (g.items.includes(cat)) return g.src; return '營運收入支應-業務費'; };
const pill = src => `<span class="pill p-${SRC_CLS[src] || 'cus'}">${esc(src)}</span>`;
const isCustomSrc = src => !!src && !(src in SRC_CLS);
const allSrcs = () => [...Object.keys(SRC_CLS), ...cats().map(g => g.src).filter(s => isCustomSrc(s))].filter((s, i, a) => a.indexOf(s) === i);
const amt = x => (+x.qty || 1) * (+x.price || 0);
const isWB = v => v.src === '委辦費-業務費' || v.src === '委辦費-人事費';

/* ===== 資料查詢 ===== */
const invoices = () => S().invoices.filter(x => !x.deleted);
const openInv = () => invoices().filter(x => !x.voucher);
// 零用金本期：主任代墊的發票，加上生日禮金、考核獎金（主任代墊的人事憑證，沒有發票，用憑證本身列進清單）
const isBdayV = v => v.kind === 'hr' && (v.hrType === 'bday' || /生日禮金/.test(v.desc || ''));
function bdayPetty(v) {
  const dt = new Date(v.createdAt || Date.now()), same = dt.getFullYear() - 1911 === v.y && dt.getMonth() + 1 === v.m;
  const [c, ...rest] = (v.desc || '').split('-'), old = rest.length && c === '員工福利', merit = isMeritV(v);
  return { id: 'v:' + v.no, isV: true, vno: v.no, payer: '主任', y: v.y, m: v.m, d: same ? dt.getDate() : 1, ym: v.ym, cat: merit ? '考核獎金' : '員工福利', desc: merit ? `${v.meritPeriod || ''}考核獎金（${v.payee}）` : old ? rest.join('-') : v.desc, qty: 1, price: +v.amount || 0, voucher: v.no };
}
const pettyOpen = () => [...invoices().filter(x => x.payer === '主任' && !x.settled), ...vouchers().filter(v => (isBdayV(v) || isMeritV(v)) && !v.settled).map(bdayPetty)];
const vouchers = () => S().vouchers.filter(v => !v.deleted);
const vouchersOf = (y, m) => vouchers().filter(v => v.y === y && v.m === m);
// 要附「領款收據」的憑證：生日禮金、考核獎金（人事憑證），外聘督導費（發票合併的憑證）
const isMeritV = v => v.kind === 'hr' && (v.hrType === 'merit' || /考核獎金/.test(v.desc || ''));
// 講師費：類別「專業提升研習費」的發票可以標成講師費，依講師資格的時薪 × 時數算金額（時薪各間在設定改）
const LECT_CAT = '專業提升研習費';
const LECT_LV = [{ k: 'staff', t: '公托員工', def: 800 }, { k: 'assoc', t: '協會員工', def: 1000 }, { k: 'ext', t: '外聘講師', def: 2000 }];
const lectRate = k => { const v = +((N.lectRates || {})[k]); const d = LECT_LV.find(x => x.k === k); return v > 0 ? v : d ? d.def : 0 };
const lectLvName = k => (LECT_LV.find(x => x.k === k) || {}).t || '';
const VINV_LOADED = new Set();   // 已另外讀過發票的舊憑證
const vInvs = v => (v.ids || []).map(id => S().invoices.find(x => x.id === id)).filter(Boolean);
const isLectV = v => v.kind === 'inv' && vInvs(v).some(x => x.lect);
const isExtV = v => v.kind === 'inv' && (/外聘督導/.test(v.cat || '') || (v.ids || []).some(id => /外聘督導/.test((S().invoices.find(x => x.id === id) || {}).cat || '')));
const rcvKind = v => v.kind === 'hr' ? (isBdayV(v) ? 'bday' : isMeritV(v) ? 'merit' : '') : isLectV(v) ? 'lect' : isExtV(v) ? 'ext' : '';
const rcvTodo = (y, m) => vouchersOf(y, m).filter(v => rcvKind(v) && !v.printed);   // 要附領據、還沒印的
const printBtn = v => `<button type="button" class="edit${rcvKind(v) && !v.printed ? ' now' : ''}" data-printv="${esc(v.no)}">${rcvKind(v) ? '列印＋領據' : '列印'}</button>`;
const rcvPill = v => rcvKind(v) ? `<span class="pill ${v.printed ? 'p-rcv' : 'p-todo'}">${v.printed ? '附領據・已印' : '領據還沒填印'}</span>` : '';
// 人事費頁、憑證頁上方：還沒填印的領據，一張一顆按鈕
function rcvTodoBox(y, m) {
  const list = rcvTodo(y, m); if (!list.length) return '';
  return `<div class="status info rcvtodo"><b>有 ${list.length} 張要附領據的憑證還沒填寫列印</b>（生日禮金、考核獎金、外聘督導費、講師費）。按「列印＋領據」可以填領款人的地址、身分證字號後印出，也可以留空給本人手寫。
   <div class="list" style="margin-top:8px">${list.map(v => `<div class="row"><div class="main"><div class="title">${esc(v.no)}　${esc(v.desc)}</div><div class="meta"><span>${esc(v.kind === 'inv' ? payeeLabel(v) : v.payee)}</span></div></div><span class="amount">${fmt(v.amount)}</span>${printBtn(v)}</div>`).join('')}</div></div>`;
}
const printableOf = (y, m) => vouchersOf(y, m).filter(v => v.kind === 'inv' || rcvKind(v)).sort((a, b) => a.no.localeCompare(b.no));
const unprintedAll = () => vouchers().filter(v => v.kind === 'inv' && !v.printed);
const pre = (y, m) => N.code + y + String(m).padStart(2, '0');
// 下一個憑證編號：保留號碼之後，最小的還沒用過的號碼（垃圾桶裡的也算用過；在垃圾桶「永久刪除」後才空出來）
function nextNo(y = CY, m = CM, extra = []) {
  const p = pre(y, m), used = new Set([...S().vouchers.map(v => v.no), ...extra].filter(no => no.startsWith(p)).map(no => +no.slice(p.length) || 0));
  let n = Math.max(+N.reserved || 0, +monthDoc(y, m).vUsedTo || 0) + 1; while (used.has(n)) n++;   // 這個月手寫已經用到的號碼之後才開始
  return p + String(n).padStart(2, '0');
}
function sortPetty(list) { const key = x => x.voucher ? '0' + x.voucher : '1'; return list.slice().sort((a, b) => key(a).localeCompare(key(b)) || a.ym - b.ym || a.d - b.d); }
const monthDoc = (y, m) => S().months[ymKey(y, m)] || {};
const activeKids = () => S().kids.filter(k => k.active !== false && !k.deleted).sort((a, b) => a.seat - b.seat);
/* 入托日期（12/22）：還沒入托的月份不列進名單，月費、報表、簽收單都不算；沒填的照舊每個月都在。已經印過收據的照樣列 */
const startYM = k => k && k.start ? ymNum(+k.start.slice(0, 4) - 1911, +k.start.slice(5, 7)) : 0;
const startMD = k => `${+k.start.slice(5, 7)}/${+k.start.slice(8, 10)}`;
const kidHome = (k, y, m) => startYM(k) > ymNum(y, m) ? { y: Math.floor(startYM(k) / 100), m: startYM(k) % 100 } : { y, m };   // 資料要記在哪個月
function monthKids(y, m) {
  const doc = monthDoc(y, m), ids = Object.keys(doc.fees || {}), ym = ymNum(y, m);
  const byId = id => S().kids.find(k => k.id === id && !k.deleted), inMonth = k => startYM(k) <= ym || (doc.rcptNos || {})[k.id];
  if (ym >= CYM) { const a = activeKids(); const extra = ids.map(byId).filter(k => k && !a.includes(k)); return [...a, ...extra].filter(inMonth).sort((a, b) => a.seat - b.seat); }
  return ids.map(byId).filter(Boolean).filter(inMonth).sort((a, b) => a.seat - b.seat);
}
const laterKids = (y, m) => activeKids().filter(k => startYM(k) > ymNum(y, m));

/* ===== 計算 ===== */
// 餐點費的月齡以每月 1 號為準：到 1 號已滿幾個月（1 號生日當天算滿）
const ageMonths = (birth, y, m) => { if (!birth) return 99; const [by, bm, bd] = birth.split('-').map(Number); return (y + 1911) * 12 + m - (by * 12 + bm) - ((bd || 1) > 1 ? 1 : 0); };
function kidCalc(k, f, y, m) {
  f = f || {};
  const am = ageMonths(k.birth, y, m), mealFull = am < 6 ? 0 : am < 12 ? 300 : 600;
  const day1 = startYM(k) === ymNum(y, m) ? +k.start.slice(8, 10) : 1, autoDays = day1 > 1 ? new Date(y + 1911, m, 0).getDate() - day1 + 1 : null;   // 月中入托：從入托那天算到月底的日曆天（12/22）
  const days = f.days === '' || f.days == null ? autoDays : +f.days;
  const autoFee = days == null ? 12000 : days * 400;
  const autoMeal = mealFull === 0 ? 0 : (days == null ? mealFull : days * (mealFull / 30));   // 600 元一天 20，300 元一天 10
  // 月費、餐點費預設系統算；手改過（feeOv、mealOv 有填）就用手改的
  const has = v => v !== '' && v != null, fee = has(f.feeOv) ? +f.feeOv : autoFee, meal = has(f.mealOv) ? +f.mealOv : autoMeal;
  return { fee, meal, am, autoFee, autoMeal, days, autoDays, ovFee: has(f.feeOv), ovMeal: has(f.mealOv), total: fee + meal + (+f.late || 0) + (+f.ins || 0) + (+f.refund || 0) };
}
const feeTotal = (y, m) => { const d = monthDoc(y, m); return monthKids(y, m).reduce((a, k) => a + kidCalc(k, (d.fees || {})[k.id], y, m).total, 0); };
function chNum(n) {
  const d = '零壹貳參肆伍陸柒捌玖', u = ['仟', '佰', '拾', ''];
  const four = x => { let s = '', z = false; const t = String(x).padStart(4, '0'); for (let i = 0; i < 4; i++) { const c = +t[i]; if (c === 0) { if (s) z = true } else { if (z) s += '零'; z = false; s += d[c] + u[i] } } return s };
  n = Math.round(Math.abs(n)); if (!n) return '零元整';
  const w = Math.floor(n / 10000), r = n % 10000; let s = '';
  if (w) s += four(w) + '萬';
  if (r) { if (w && r < 1000) s += '零'; s += four(r); }
  return s + '元整';
}
// 收據日期：每月可以自己選；沒選就用設定的「每月幾號」（預設 15 號），遇週六、週日順延
const isoOf = r => `${r.y + 1911}-${String(r.m).padStart(2, '0')}-${String(r.d).padStart(2, '0')}`;
const fromISO = s => { const [Y, M, D] = String(s).split('-').map(Number); return Y && M && D ? { y: Y - 1911, m: M, d: D } : null; };
function autoReceiptDate(y, m, want = +N.rcptDay || 15) {
  const day = Math.max(1, Math.min(want, daysIn(y, m))), dt = new Date(y + 1911, m - 1, day);
  while (dt.getDay() === 0 || dt.getDay() === 6) dt.setDate(dt.getDate() + 1);
  return { y: dt.getFullYear() - 1911, m: dt.getMonth() + 1, d: dt.getDate() };
}
function receiptDate(y, m) { const r = fromISO(monthDoc(y, m).rcptDate || ''); return r ? { ...r, set: true } : autoReceiptDate(y, m); }
// 個別收據的日期：勾選改過的用自己的；請款收據沒改過時，用設定的「優化比／契約價金預設幾號」，沒設就跟月費一樣
const kidRcptDate = (y, m, kid) => fromISO(((monthDoc(y, m).kidDates || {})[kid]) || '') || receiptDate(y, m);
const XR_DAY = { opt: 'rcptDayOpt', contract: 'rcptDayContract' };
const xrDefDate = (y, m, type) => { const day = +N[XR_DAY[type]]; return day ? autoReceiptDate(y, m, day) : receiptDate(y, m) };
const xrDate = (y, m, r) => fromISO(r.date || '') || xrDefDate(y, m, r.type);
const md = r => `${r.m}/${r.d}`;
const rocDate = r => `${r.y} 年 ${String(r.m).padStart(2, '0')} 月 ${String(r.d).padStart(2, '0')} 日`;
// 請款收據：優化比（1、4、7、10 月，繳款人預設屏東縣政府）、契約價金（1、2、7、10 月，繳款人預設協會），也可以另開其他收據。
// 和月費收據共用同一本號碼。存在每月資料的 xr（每張一個 key，刪除寫 null）
const CNUM = ['', '一', '二', '三', '四'];
const XR_TYPES = {
  // 優化比：1–3 月是第一期，4 月請款；4–6 月第二期 7 月請款；7–9 月第三期 10 月請款；10–12 月第四期隔年 1 月請款
  opt: { t: '優化比補助款', months: [1, 4, 7, 10], payer: () => N.payGov || '屏東縣政府', memo: () => '', desc: (y, m) => m === 1 ? `${y - 1}年第四期優化比補助款` : `${y}年第${CNUM[[4, 7, 10].indexOf(m) + 1] || ''}期優化比補助款` },
  contract: { t: '契約價金', months: [1, 2, 7, 10], payer: () => N.payAssoc || '中華頭心手希望教育協會', memo: () => '', desc: (y, m) => m === 1 ? `${y - 1}年第四期契約價金` : `${y}年第${({ 2: '一', 7: '二', 10: '三' })[m] || ''}期契約價金` },
  other: { t: '其他收據', months: [], payer: () => '', memo: () => '', desc: () => '' },
};
const monthXR = d => Object.entries(d.xr || {}).filter(([, r]) => r).map(([id, r]) => ({ ...r, id })).sort((a, b) => (a.at || 0) - (b.at || 0));
// 預設金額：契約價金找去年同一期，其他找最近一張同類的
function xrDefaultAmount(type, y, m) {
  const all = Object.values(S().months).flatMap(d => monthXR(d).map(r => ({ ...r, y: d.y, m: d.m }))).filter(r => r.type === type && +r.amount);
  if (type === 'contract') { const same = all.find(r => r.y === y - 1 && r.m === m); if (same) return same.amount; }
  all.sort((a, b) => ymNum(b.y, b.m) - ymNum(a.y, a.m) || (b.at || 0) - (a.at || 0));
  return all.length ? all[0].amount : '';
}
// 收據號碼每年從 001 重新開始。115 年以前沿用舊的單一設定（receiptNext、receiptSkip），之後每年分開記
const RCPT_OLD_Y = 115;
const rcptNext = y => { const v = (N.receiptNextY || {})[y]; return v != null ? +v || 1 : y <= RCPT_OLD_Y ? +N.receiptNext || 1 : 1; };
const rcptSkip = y => (N.receiptSkipY || {})[y] || (y <= RCPT_OLD_Y ? N.receiptSkip || [] : []);
const rcptNo = n => String(n).padStart(3, '0');
// 收據號碼：印過的孩子固定用印的那一號；還沒印過的，從「下一張收據」往後排（跳過協會借用的號碼）
function receiptNos(y, m, kids) {
  const d = monthDoc(y, m), fixed = { ...(d.rcptNos || {}) };
  if (d.rcptStart && !d.rcptNos) {        // 舊資料：只記了起始號碼，照名單順序推回去
    let n = d.rcptStart; const skip = rcptSkip(y);
    for (const k of kids) { while (skip.includes(n)) n++; fixed[k.id] = n++; }
  }
  const used = new Set([...Object.values(fixed), ...monthXR(d).map(r => r.no).filter(Boolean)]), skip = new Set(rcptSkip(y));
  let n = rcptNext(y);
  return kids.map(k => { if (fixed[k.id]) return fixed[k.id]; while (used.has(n) || skip.has(n)) n++; used.add(n); return n++; });
}
/* 薪資：amount 是薪資總額。拆單（split）時 wb 是委辦費-人事費付的，其餘（總額−wb）是營運收入支應-人事費，
   另外有一張「薪資(2)」人事憑證（編號接在後面）。舊資料：amount 是委辦那一份，另有薪資(2) 憑證 */
const split2Of = (y, m, name) => vouchersOf(y, m).find(v => v.kind === 'hr' && v.payee === name && (v.hrType === 'split' || /薪資\(2\)$/.test(v.desc || '')));
const payAmt = r => r.split ? +r.wb || 0 : +r.amount || 0;                 // 這一列算在 paySrc 的金額（拆單的營運那份在薪資(2) 憑證）
const paySrc = r => r.split ? '委辦費-人事費' : r.src;
function payView(y, m, r) {          // 畫面用：總額、是否拆單、委辦付多少
  if (r.split) return { total: +r.amount || 0, split: true, wb: +r.wb || 0 };
  const v2 = monthDoc(y, m).payroll && split2Of(y, m, r.name);
  return v2 ? { total: (+r.amount || 0) + (+v2.amount || 0), split: true, wb: +r.amount || 0 } : { total: r.amount, split: false, wb: '' };
}
function payrollRows(y, m) {
  const d = monthDoc(y, m);
  if (d.payroll) return d.payroll;
  const prev = shiftYM(y, m, -1), pd = monthDoc(prev.y, prev.m).payroll || [];
  // 還沒存的月份：照上個月帶（含拆單）
  return (N.staff || []).map(name => { const p = pd.find(r => r.name === name); return p ? { name, src: p.src, amount: p.amount, ...(p.split ? { split: true, wb: p.wb } : {}) } : { name, src: '委辦費-人事費', amount: '' }; });
}
const yearMonths = () => Object.values(S().months).filter(d => d.y === CY);
/* ===== 年度經費報表（照萬丹 115 年「每月報表」的列別） =====
   補登月份（系統啟用前，從 Excel 匯入）用 months.manual；其他月份由系統資料算 */
const manualUntil = y => +((N.manualUntil || {})[y]) || 0;
const AN_INC = [['fee', '月費收入'], ['opt', '優化比'], ['q', '提升托育品質']];
const AN_GROUPS = [
  { g: '營運收入\n支應', key: 'op', rows: [['opHR', '人事'], ['opBiz', '業務'], ['opBonus', '年終'], ['opMeal', '餐點'], ['opIns', '兒童團體保險']] },
  { g: '提升托育\n品質', key: 'qq', rows: [['qHR', '人事'], ['qBiz', '業務']] },
];
const AN_WB = [['wbHR', '人事'], ['wbBiz', '業務']];
const SRC_KEY = { '營運收入支應-人事費': 'opHR', '營運收入支應-業務費': 'opBiz', '營運收入支應-年終獎金': 'opBonus', '營運收入支應-餐點費': 'opMeal', '營運收入支應-兒童團體保險': 'opIns', '提升托育品質-人事費': 'qHR', '提升托育品質-業務費': 'qBiz', '委辦費-人事費': 'wbHR', '委辦費-業務費': 'wbBiz', '委辦費-行管費': 'adm' };
const emptyMonth = () => ({ fee: 0, opt: 0, q: 0, other: 0, sub: {}, cus: {}, cusIn: {}, opHR: 0, opBiz: 0, opBonus: 0, opMeal: 0, opIns: 0, qHR: 0, qBiz: 0, wbHR: 0, wbBiz: 0, adm: 0 });
const incomesOf = (y, m) => S().incomes.filter(x => x.y === y && x.m === m);
function addIncomes(r, list) {
  for (const x of list) {
    const a = +x.amount || 0;
    if (x.source === '優化比') r.opt += a; else if (x.source === '提升托育品質') r.q += a;
    else if (x.source === '縣府補助款') { const l = x.label || '縣府補助款'; r.sub[l] = (r.sub[l] || 0) + a } else r.other += a;
  }
}
function addPayroll(r, y, m) {
  const d = monthDoc(y, m);
  for (const p of d.payroll || []) r[paySrc(p) === '委辦費-人事費' ? 'wbHR' : 'opHR'] += payAmt(p);
  if (d.payroll) r.wbBiz += +(d.supervisor ?? N.supervisor) || 0;
}
function addVouchers(r, list) {
  for (const v of list) {
    if (isCustomSrc(v.src)) { r.cus[v.src] = (r.cus[v.src] || 0) + (+v.amount || 0); continue }
    r[SRC_KEY[v.src] || (v.src.startsWith('提升') ? 'qBiz' : 'opBiz')] += +v.amount || 0;
  }
}
function sysMonth(y, m) {
  const r = emptyMonth(); r.fee = feeTotal(y, m);
  addIncomes(r, incomesOf(y, m)); addPayroll(r, y, m); addVouchers(r, vouchersOf(y, m));
  return r;
}
/* 補登的月份：Excel 的數字，再加上補登之後才在系統新增的憑證、撥款收入。
   Excel 這個月沒有月費（或人事費）時，改用系統裡的月費（或人事費）。
   月費頁已經用來開收據的月份（印過收據），月費改用月費頁的應收，之後在月費頁改的金額才會跟著進報表（12/14 萬丹 11 月 252,729 vs Excel 252,619）。 */
const manualAt = (y, m) => +((monthDoc(y, m).manual || {}).at) || 0;
const addedAfterImport = x => (x.createdAt || 0) > manualAt(x.y, x.m);
function manualExtra(y, m) {
  const r = emptyMonth(), at = manualAt(y, m);
  for (const x of (monthDoc(y, m).manual || {}).rows || []) { const a = +x.a || 0; if (x.k === 'sub') r.sub[x.l] = (r.sub[x.l] || 0) + a; else if (x.k === 'cus' || x.k === 'cusIn') r[x.k][x.l] = (r[x.k][x.l] || 0) + a; else if (x.k in r && typeof r[x.k] === 'number') r[x.k] += a; }
  const vs = vouchersOf(y, m).filter(v => (v.createdAt || 0) > at), inc = incomesOf(y, m).filter(x => (x.createdAt || 0) > at);
  const d = monthDoc(y, m), feeSys = feeTotal(y, m), feeXls = r.fee;
  const feeFix = !!(d.manual || {}).feeFix;          // 月費在「修改補登金額」手動改過：照改的，不用月費頁的應收
  const feePart = !!r.fee && feeSys > 0 && feeSys <= r.fee - 10000;          // 月費頁比 Excel 少一個孩子以上：只填了幾位就印收據，照 Excel（12/16 公正 9 月）
  const sysFee = !feeFix && !feePart && feeSys > 0 && (!r.fee || !!d.rcptPrinted || Object.keys(d.rcptNos || {}).length > 0 || !!d.rcptStart), sysPay = !r.wbHR && !r.opHR && !!monthDoc(y, m).payroll;
  if (sysFee) r.fee = feeSys;
  if (sysPay) addPayroll(r, y, m);
  addIncomes(r, inc); addVouchers(r, vs);
  return { r, vs, inc, sysFee, sysPay, feeXls, feeFix, feeSys, feePart };
}
const manualMonth = (y, m) => manualExtra(y, m).r;
const manualPayroll = (y, m) => m <= manualUntil(y) && manualExtra(y, m).sysPay;   // 補登月份但人事費用系統的
// 這個月要用哪一種：補登、系統、還沒到（空白）。還沒到的月份（例如 11 月看 12 月）等那個月 1 號才列進報表；
// 下個月的月費、生日禮金可以先在月費頁、人事費頁做，只是報表先不算（11/23 Hedy）
const monthMode = (y, m) => m <= manualUntil(y) ? 'manual' : ymNum(y, m) <= CYM ? 'sys' : 'future';
function annual(y) {
  const months = Array.from({ length: 12 }, (_, i) => { const mode = monthMode(y, i + 1); return { mode, d: mode === 'manual' ? manualMonth(y, i + 1) : mode === 'sys' ? sysMonth(y, i + 1) : null } });
  const vals = k => months.map(x => x.d ? x.d[k] : null);
  const sum = a => a.reduce((t, v) => t + (v || 0), 0);
  const subs = []; months.forEach(x => x.d && Object.keys(x.d.sub).forEach(l => { if (!subs.includes(l)) subs.push(l) }));
  const inc = AN_INC.map(([k, t]) => ({ k, t, v: vals(k) }));
  const sub = subs.map(l => ({ k: 'sub', l, t: l, v: months.map(x => x.d ? (x.d.sub[l] ?? null) : null) }));
  const other = vals('other'); if (sum(other)) sub.push({ k: 'other', t: '其他收入', v: other });
  const groups = AN_GROUPS.map(g => ({ ...g, rows: g.rows.map(([k, t]) => ({ k, t, v: vals(k) })) }));
  const YB = yearBud(y), wb = [{ k: 'wbHR', t: '人事', b: YB.p, v: vals('wbHR') }, { k: 'wbBiz', t: '業務', b: YB.b, v: vals('wbBiz') }];
  const adm = { k: 'adm', t: `${y}年度\n行管費`, b: YB.a, v: vals('adm') };
  const incRows = [...inc, ...sub], expRows = [...groups.flatMap(g => g.rows), ...wb, adm];
  const loss = months.map((x, i) => x.d ? sum(incRows.map(r => r.v[i])) - sum(expRows.map(r => r.v[i])) : null);
  for (const r of [...incRows, ...expRows]) r.total = sum(r.v);
  for (const r of [...wb, adm]) { r.left = r.b - r.total; r.pct = r.b ? r.total / r.b : 0 }
  const incTotal = sum(incRows.map(r => r.total)), opTotal = sum(groups.flatMap(g => g.rows).map(r => r.total));
  const expBudget = opTotal + sum([...wb, adm].map(r => r.b));     // 範本「支出(含補助)」：委辦和行管費用預算全額計
  const cusNames = []; months.forEach(x => x.d && [...Object.keys(x.d.cus || {}), ...Object.keys(x.d.cusIn || {})].forEach(l => { if (!cusNames.includes(l)) cusNames.push(l) }));
  const CB = YB.cb; Object.keys(CB).forEach(l => { if (+CB[l] && !cusNames.includes(l)) cusNames.push(l) });
  // 其他經費來源：收到（Excel 收入區）、已用；沒有設預算時，用收到的金額當預算算剩餘
  const cus = cusNames.map(l => { const v = months.map(x => x.d ? (x.d.cus || {})[l] ?? null : null), inc = months.map(x => x.d ? (x.d.cusIn || {})[l] ?? null : null), total = sum(v), incTotal = sum(inc), b = +CB[l] || incTotal; return { t: l, v, total, inc, incTotal, b, left: b - total } });
  return { y, months, cus, inc, sub, groups, wb, adm, incRows, expRows, loss, lossTotal: sum(loss), incTotal, expTotal: sum(expRows.map(r => r.total)), expBudget, opTotal };
}
function wbPersonUsed() { const A = annual(CY); return (manualUntil(CY) ? 0 : +N.wbPersonUsedBefore || 0) + A.wb[0].total; }
function wbUsed(cat) {
  let u = +(N.usedBefore || {})[cat] || 0; const mu = manualUntil(CY);
  for (const v of vouchers()) if (v.y === CY && (v.m > mu || addedAfterImport(v)) && v.src === '委辦費-業務費' && v.cat === cat) u += v.amount;
  if (cat === N.firstItem) for (const d of yearMonths()) if ((d.m > mu || manualPayroll(d.y, d.m)) && d.payroll) u += +(d.supervisor ?? N.supervisor) || 0;
  return u;
}
// 委辦業務費總共用了多少：有補登時用年度報表的數字（補登＋系統），沒有補登時用各細項加總（含啟用前已用）
const wbBizUsed = () => manualUntil(CY) ? annual(CY).wb[1].total : wbItems().reduce((a, k) => a + wbUsed(k), 0);
function monthExpense(y, m) { const A = annual(y); return A.expRows.reduce((t, r) => t + (r.v[m - 1] || 0), 0); }
const monthIncome = (y, m) => { const A = annual(y); return A.incRows.reduce((t, r) => t + (r.v[m - 1] || 0), 0); };
function getAlerts() {
  const a = [];
  if (needAllBk()) a.push({ go: 'bkall', t: `月底備份：請下載四間公托的每月報表和備份，存到電腦或雲端硬碟，萬一系統出問題資料還在。` });
  if (+N.wbPersonBudget > 0) {
    const remain = N.wbPersonBudget - wbPersonUsed();
    const cur = payrollRows(CY, CM).filter(r => paySrc(r) === '委辦費-人事費').reduce((x, r) => x + payAmt(r), 0);
    if (cur > 0 && remain < cur) a.push({ go: 'staff', t: `委辦人事費剩 ${fmt(remain)} 元，不夠支付本月薪資約 ${fmt(cur)} 元，這個月要拆單。` });
  }
  const low = lowItems();
  if (low.length) a.push({ go: 'report', t: `委辦業務費有 ${low.length} 項快用完或超支：${low.join('、')}。到「報表」按「補足」，從還有餘額的項目挪過去。` });
  return a;
}

/* ===== 提示 ===== */
let toastT, UNDO = null;
// 存檔後的提示：沒有網路時講清楚只存在本機，還沒上傳
const OFFLINE_OK = /^(已(儲存|刪除|復原|救回|新增|設定|結算|取消|標記|印)|收據已印好)/;
function toast(msg, undo) {
  const t = $('#toast'); UNDO = undo || null;
  if (!navigator.onLine && !DEMO && OFFLINE_OK.test(msg)) msg = msg.replace(/[。]?$/, '') + '。目前離線，已先存在本機，連線後會自動上傳。';
  t.innerHTML = `<span>${esc(msg)}</span>${undo ? '<button type="button" class="undo" id="undoBtn">復原</button>' : ''}`;
  t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; UNDO = null }, undo ? 6000 : msg.length > 30 ? 5000 : 2800);
}
const fail = msg => e => { console.error(e); toast(e && e.code === 'offline' ? '這個動作需要網路，請連上網路後再試一次。' : (msg || '沒有存到，請再按一次。')); };
let netState = { pending: 0 };
function renderNet() {
  const b = $('#netBar'); let t = '';
  if (netState.readError) t = netState.readError.includes('resource-exhausted') ? '今天的使用量已滿，明天會恢復。這不代表沒有資料，請明天再開，並告訴管理者。' : netState.readError.includes('permission') ? '資料讀取失敗，這個序號可能沒有使用權限，請通知管理者。' : '現在讀不到資料，可能是網路不穩。這不代表沒有資料，請晚點再開。';
  else if (!navigator.onLine) t = netState.pending ? '現在沒有網路，剛才的動作還沒存好。連上網路後會自動補存，在那之前請不要關掉 App。' : '現在沒有網路，畫面可能不是最新的。';
  else if (netState.writeError) t = '有一筆資料沒有存成功，請重新整理後確認。';
  b.textContent = t; b.hidden = !t;
}

/* ===== 啟動與登入 ===== */
async function boot() {
  if (/Line\//i.test(navigator.userAgent)) $('#lineHint').hidden = false;
  const demo = new URLSearchParams(location.search).has('demo') || sessionStorage.getItem('gongtuo.demo') === '1';
  await startStore(demo);
  if ('serviceWorker' in navigator && !DEMO_ONLY) navigator.serviceWorker.register('sw.js').then(reg => {
    reg.addEventListener('updatefound', () => { const w = reg.installing; w && w.addEventListener('statechange', () => { if (w.state === 'installed' && navigator.serviceWorker.controller) $('#updateBtn').hidden = false; }); });
  }).catch(() => { });
}
const DEMO_ONLY = location.protocol === 'file:';
async function startStore(demo) {
  DEMO = demo;
  try { store = demo ? createDemoStore(() => sampleData({ CY, CM })) : await createFirebaseStore({ year: CY, ym: CYM }); }
  catch (e) { console.error(e); $('#bootMsg').textContent = '無法連線到資料庫，請確認網路後重新開啟。如果一直這樣，請告訴管理者。'; return; }
  // 預算還沒換年度就要改預算（挪用、儲存）時，先把換年度的內容一起寫進去，前一年的才不會被蓋掉。還原備份（有 rev）照備份原樣
  { const raw = store.setSettings; store.setSettings = p => raw.call(store, PROMO && !('rev' in p) && ['cats', 'wbOut', 'wbKeep', 'budget', 'usedBefore', 'wbBizTotal', 'wbPersonBudget', 'admBudget', 'cusBudget', 'contractY'].some(k => k in p) ? { ...PROMO, ...p, contractY: { ...PROMO.contractY, ...(p.contractY || {}) } } : p); }
  store.onStatus(s => { const had = netState.readError; Object.assign(netState, s); renderNet(); if (s.readError && !had) render(); });
  store.onData(() => onData());
  store.onAuth(info => {
    $('#boot').hidden = true;
    if (!info) { showLogin(); return; }
    if (info.error) { showLogin(info.error === 'nomember' ? '這個序號還沒有設定是哪一間公托，請通知管理者。' : '登入後讀取資料失敗，請確認網路後再試一次。'); return; }
    NID = info.nid; firstData = true; ADMIN = !!info.admin;
    $('#login').hidden = true; $('#app').hidden = false;
    $('#demoBar').hidden = !DEMO;
    renderAdminBar();
    refreshN(); go('home');
  });
}
// 管理者：上方固定顯示目前在哪一間，可以切換
let ADMIN = false;
function renderAdminBar() {
  const b = $('#adminBar'); b.hidden = !ADMIN; if (!ADMIN) return;
  b.innerHTML = `<label class="check" style="flex-wrap:wrap;font-weight:700">管理者模式：目前在
    <select id="adminNid" style="width:auto;min-height:40px">${Object.entries(NURSERIES).map(([k, v]) => `<option value="${k}" ${k === NID ? 'selected' : ''}>${v.short}公托</option>`).join('')}</select>
    <span style="font-weight:400">修改會直接存到這一間。</span></label>`;
}
document.addEventListener('change', e => {
  if (e.target.id !== 'adminNid') return;
  const n = e.target.value; ls.set('gongtuo.adminNid', n);
  NID = n; firstData = true; sel.clear();
  store.switchNursery(n); refreshN(); renderAdminBar(); go('home');
  toast(`已切換到${NURSERIES[n].short}公托。`);
});
function showLogin(msg) {
  $('#app').hidden = true; $('#login').hidden = false; $('#mergebar').hidden = true;
  const e = $('#loginErr'); e.textContent = msg || ''; e.hidden = !msg;
}
$('#fLogin').addEventListener('submit', async e => {
  e.preventDefault();
  const btn = $('#loginGo'), err = $('#loginErr');
  err.hidden = true; btn.setAttribute('aria-disabled', 'true'); btn.textContent = '登入中…';
  try { await store.login($('#serial').value); }
  catch (x) {
    const c = x.code || '';
    err.textContent = c === 'format' ? '序號是英文字母和數字，例如 7K3P-92QX，請再確認一次。'
      : c.includes('too-many') ? '嘗試太多次，請過幾分鐘再試。'
      : c.includes('network') ? '現在沒有網路，請連上網路後再登入。'
      : '序號不正確，請再確認一次。';
    err.hidden = false;
  }
  btn.removeAttribute('aria-disabled'); btn.textContent = '登入';
});
$('#tryDemo').onclick = () => { sessionStorage.setItem('gongtuo.demo', '1'); location.reload(); };
async function leaveDemo() { sessionStorage.removeItem('gongtuo.demo'); location.href = location.pathname; }

let firstData = true;
function onData() {
  if (!NID) return;
  const st = S();
  if (st.loaded.settings && !st.settings && !DEMO) { store.setSettings({ ...DEFAULTS, ...NURSERIES[NID], createdAt: Date.now() }).catch(fail()); return; }
  if (st.settings && !DEMO && (st.settings.rev || 1) < SETTINGS_REV) { const p = upgradeSettings(st.settings); if (p) store.setSettings(p).catch(() => { }); }
  refreshN(); promoteBudget();
  if (firstData && st.loaded.invoices && st.loaded.vouchers && st.settings) {
    firstData = false; purgeTrash(); maybeAlert();
  }
  render();
}
// 改版時補上新的預設：只改還是舊預設值的欄位，自己改過的不動
function upgradeSettings(cur, nid = NID) {
  const NID = nid, p = { rev: SETTINGS_REV }, F = '計畫督導津貼', OLDF = '計畫主持費';
  if (NID === 'gongzheng' && (cur.reserved ?? 9) === 9) p.reserved = 11;
  if (NID === 'shoutian' && cur.assoc === '高雄市岡山區壽天公共托嬰中心') p.assoc = '中華頭心手希望教育協會';
  // rev 4：01 號四間都叫計畫督導津貼。之前改成計畫主持費的改回來（類別、預算、已用金額一起）
  let cs = Array.isArray(cur.cats) ? cur.cats : null;
  const ren = o => (o && o[OLDF] != null && o[F] == null) ? (r => { r[F] = o[OLDF]; delete r[OLDF]; return r })({ ...o }) : null;
  if (cur.firstItem === OLDF) p.firstItem = F;
  if (cs && cs.some(g => g.items.includes(OLDF))) { cs = cs.map(g => ({ ...g, items: g.items.map(x => x === OLDF ? F : x).filter((x, i, a) => a.indexOf(x) === i) })); p.cats = cs }
  const b = ren(cur.budget), u = ren(cur.usedBefore); if (b) p.budget = b; if (u) p.usedBefore = u;
  // rev 3：萬丹以外的委辦業務費細項改成 6 項。還是舊預設（沒改過）的才換；已經填了預算或已用金額的細項保留
  if (NID !== 'wandan' && (cur.rev || 1) < 3) {
    const g0 = cs && cs.find(g => g.src === '委辦費-業務費');
    const same = (a, c) => a.length === c.length && a.every(x => c.includes(x));
    if (g0 && same(g0.items, DEFAULT_CATS[0].items)) {
      const bb = b || cur.budget || {}, uu = u || cur.usedBefore || {};
      const keep = g0.items.filter(x => !OTHER_WB.includes(x) && (+bb[x] || +uu[x]));
      p.cats = cs.map(g => g === g0 ? { ...g, items: [...OTHER_WB, ...keep] } : g);
    }
  }
  // rev 5：提升托育品質分成業務費、人事費兩項（原本的「提升托育品質」改名「業務費」，再加人事費）
  if ((cur.rev || 1) < 5) {
    let c5 = p.cats || cs;
    if (c5) {
      c5 = c5.map(g => g.src === '提升托育品質-業務費' ? { ...g, items: [...new Set([...g.items.map(x => x === '提升托育品質' ? '業務費' : x), '業務費'])] } : g);
      if (!c5.some(g => g.src === '提升托育品質-人事費')) { const i = c5.findIndex(g => g.src === '提升托育品質-業務費'); c5.splice(i < 0 ? c5.length : i + 1, 0, { src: '提升托育品質-人事費', items: ['人事費'] }) }
      p.cats = c5;
    }
  }
  return p;
}
function purgeTrash() {
  const limit = Date.now() - 30 * 864e5, ops = [];
  for (const x of S().invoices) if (x.deleted && x.deletedAt < limit) ops.push({ c: 'invoices', id: x.id, remove: true });
  for (const v of S().vouchers) if (v.deleted && !v.purged && v.deletedAt < limit) ops.push({ c: 'vouchers', id: v.no, data: { no: v.no, y: v.y, m: v.m, ym: v.ym, kind: v.kind, deleted: true, deletedAt: v.deletedAt, purged: true, amount: 0, ids: [], desc: '' }, merge: false });   // 滿 30 天只清內容，編號仍算用過
  for (const k of S().kids) if (k.deleted && k.deletedAt < limit) ops.push({ c: 'kids', id: k.id, remove: true });
  if (ops.length) store.batch(ops).catch(() => { });
}
function maybeAlert(force) {
  const a = getAlerts(); if (!a.length) return;
  const ack = ls.get('gongtuo.ack.' + NID);
  const twentieth = `${NOW.getFullYear()}-${String(CM).padStart(2, '0')}-20`;
  if (!force && ack && !(CD >= 20 && ack < twentieth)) return;
  $('#alertList').innerHTML = a.map(x => `<li>${esc(x.t)}</li>`).join('');
  $('#alertOk').checked = false; $('#alertGo').setAttribute('aria-disabled', 'true');
  if (!$('#dlgAlert').open) $('#dlgAlert').showModal();
}

/* ===== 頁面 ===== */
const NAMES = { home: '本月', inv: '發票', fee: '月費與收據', report: '報表', vou: '憑證與列印', cash: '零用金結算', staff: '人事費', trash: '垃圾桶', set: '設定', help: '說明' };
const IN_MORE = ['vou', 'cash', 'staff', 'trash', 'set', 'help'];
let view = 'home', sel = new Set(), invFilter = 'all', cashTab = 'list';
const cashOff = new Set();          // 本期沒勾選、這次先不結算的發票（預設全部勾選）
const guardView = () => view === 'set' || view === 'staff' || view === 'report';
const SEL_M = { vou: { y: CY, m: CM }, fee: { y: CY, m: CM }, staff: { y: CY, m: CM }, food: { y: CY, m: CM } };
// 設定、人事費改到一半就要離開時，先問一下
function leaveGuard(next) {
  if (!(dirty && guardView())) return next();
  ask('還沒儲存', `<p class="hint">這一頁有修改還沒按「儲存」，離開的話這些修改不會留下來。</p>`, () => { dirty = false; setTimeout(next, 0) }, '不儲存，離開', 'btn danger');
}
function go(v, force) {
  if (!force && v !== view && dirty && guardView()) return leaveGuard(() => go(v, true));
  dirty = false; if (v !== view) { FP = null; alertOpen = false }
  document.querySelectorAll('dialog[open]').forEach(d => { if (d.id !== 'dlgAlert') d.close() });
  view = v; $('#app').dataset.view = v; $('#pageName').textContent = NAMES[v]; $('#helpQ').hidden = v === 'help';
  document.querySelectorAll('.tab[data-view]').forEach(b => { if (b.dataset.view === v) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current') });
  $('#moreBtn').toggleAttribute('data-on', IN_MORE.includes(v));
  if (v !== 'inv') sel.clear();
  closeMore(); render(); window.scrollTo(0, 0);
}
function render() {
  if (!NID || $('#app').hidden) return;
  $('#brandName').innerHTML = `${esc(N.short)}公托經費${DEMO ? '<span class="demo-tag">範例</span>' : ''}`;
  $('#today').textContent = `民國 ${CY} 年 ${CM} 月`;
  $('#headExtra').innerHTML = '';
  // 右上角：這個月下一張憑證的編號，點了到「憑證與列印」
  const nx = $('#nextNo'); nx.hidden = !['home', 'inv', 'vou', 'staff', 'cash'].includes(view);
  if (!nx.hidden) nx.innerHTML = `下一張<span class="nx-long">憑證</span> <b>${esc(nextNo(CY, CM))}</b>`;
  ({ home, inv: invView, fee, report, vou, cash, staff, trash, set, help })[view]();
  // 讀不到資料時，空白的地方不能寫成「沒有資料」
  if (netState.readError && view !== 'set' && view !== 'help') {
    $('#view').insertAdjacentHTML('afterbegin', '<div class="status" role="alert" style="font-weight:700">資料讀取失敗，下面的數字和清單可能不完整，不代表資料不見了。請確認網路後重新整理。</div>');
    document.querySelectorAll('#view .empty').forEach(e => e.textContent = '讀取失敗，這裡暫時看不到資料。');
  }
  updateMerge(); renderAlerts(); renderNet();
  $('#add').hidden = innerWidth < 1000 && !(view === 'home' || view === 'inv');
}
// 重要提醒：首頁完整列出；其他頁收成一行「重要提醒（2）」，點了才展開（11/23 Hedy）
let alertOpen = false;
function renderAlerts() {
  const a = getAlerts(), b = $('#alertBar'), full = view === 'home' || alertOpen; b.hidden = !a.length;
  b.classList.toggle('mini', !full);
  b.innerHTML = (view === 'home' ? `<b>重要提醒（${a.length}）</b>` : `<button type="button" class="alerthead" id="alertToggle" aria-expanded="${full}"><b>重要提醒（${a.length}）</b><span>${full ? '收起 ︿' : '點開看 ﹀'}</span></button>`)
    + (full ? a.map(x => `<button type="button" data-go="${x.go}"><span>${esc(x.t)}</span><span aria-hidden="true">›</span></button>`).join('') : '');
}
function monthNav(key) {
  const s = SEL_M[key];
  return `<div class="monthnav"><button type="button" class="btn" data-mnav="${key}" data-d="-1" aria-label="上個月">‹</button><b>${s.y} 年 ${s.m} 月</b><button type="button" class="btn" data-mnav="${key}" data-d="1" aria-label="下個月">›</button>${s.y !== CY || s.m !== CM ? `<button type="button" class="btn" data-mnav="${key}" data-d="0">回到本月</button>` : ''}</div>`;
}
function bar(name, used, budget) {
  const p = pct(used, budget), cls = p >= 95 ? 'bad' : p >= 85 ? 'warn' : '';
  if (!budget) return `<div><span class="title">${name}</span><div class="meta">還沒輸入今年預算，請到「報表 → 委辦費預算與挪用 → 設定預算」填寫。</div></div>`;
  return `<div><div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap"><span class="title">${name}</span><span class="meta" style="margin:0">已用 <b class="${cls ? 'when-' + cls : ''}">${p}%</b>・剩 ${fmt(budget - used)} 元</span></div><div class="kpibar ${cls}"><i style="width:${Math.min(p, 100)}%"></i></div></div>`;
}

function home() {
  const open = openInv(), po = pettyOpen(), unp = unprintedAll();
  const todo = [];
  const needSetup = [];
  if (!N.director) needSetup.push('主任姓名');
  if (!N.pi) needSetup.push('計畫主持人');
  if (!(N.staff || []).length) needSetup.push('員工名單');
  if (!activeKids().length) needSetup.push('幼兒名單（在「月費」新增）');
  if (+N.wbBizTotal && budYear() < CY) todo.push({ gobud: 1, t: `委辦費預算還是 ${budYear()} 年的`, m: `到「報表 → 委辦費預算與挪用 → 設定預算」，依 ${CY} 年契約書填寫` });
  if (+N.wbBizTotal && budYear() === CY) { const z = zeroItems(CY, N.budget || {}, +N.wbBizTotal); if (z.length) todo.push({ gobud: 1, t: `${z.length} 項委辦業務費沒有編預算`, m: `${z.join('、')}。按「儲存 ${CY} 年預算」，確認要不要移到營運收入支應` }) }
  if (!+N.wbBizTotal) todo.push({ gobud: 1, t: '還沒輸入今年的委辦費預算', m: '到「報表 → 委辦費預算與挪用 → 設定預算」，依契約書填寫' });
  if (open.length) todo.push({ go: 'inv', t: `${open.length} 張發票還沒做憑證`, m: '到「發票」勾選同一類別，合併成憑證' });
  if (unp.length) todo.push({ go: 'vou', t: `${unp.length} 張憑證還沒印`, m: `委辦費 ${unp.filter(isWB).length} 張用一般紙，其他 ${unp.filter(v => !isWB(v)).length} 張用色紙` });
  if (po.length) { const t = po.reduce((a, x) => a + amt(x), 0); todo.push({ go: 'cash', t: `零用金有 ${po.length} 張還沒結算`, m: `合計 ${fmt(t)} 元，餘額 ${fmt(N.petty - t)} 元` }); }
  { const rt = rcvTodo(CY, CM); if (rt.length) todo.push({ go: rt.every(v => v.kind === 'hr') ? 'staff' : 'vou', t: `${rt.length} 張憑證的領據還沒填寫列印`, m: '生日禮金、考核獎金、外聘督導費、講師費要附領款收據，按「列印＋領據」' }); }
  { const miss = bdayMissing(CY, CM); if (miss.length) todo.push({ go: 'staff', t: `本月 ${miss.join('、')} 生日，生日禮金憑證還沒做`, m: '到「人事費」按「儲存本月人事費」會一起建立' }); }
  if (activeKids().length && !monthDoc(CY, CM).rcptPrinted) { const r = receiptDate(CY, CM); todo.push({ go: 'fee', t: `本月收據還沒印（${activeKids().length} 位）`, m: `收據日期 ${r.m}/${r.d}` }); }
  { const xl = monthXR(monthDoc(CY, CM)), due = Object.entries(XR_TYPES).filter(([k, T]) => T.months.includes(CM) && !xl.some(r => r.type === k && r.printed)).map(([, T]) => T.t); if (due.length) todo.push({ go: 'fee', t: `本月要開請款收據：${due.join('、')}`, m: '到「月費」頁下方的「請款收據」填寫並列印' }); }
  $('#view').innerHTML = `
  ${needSetup.length ? `<button type="button" class="card setupcard linkrow" data-go="set" style="text-align:left"><div class="title">第一次使用，請先完成設定</div><div class="meta">還沒填：${needSetup.map(esc).join('、')}</div></button>` : ''}
  <section><h2>要做的事<small>${todo.length} 件</small></h2>
   ${todo.length ? `<div class="list todo">${todo.map(t => `<button type="button" class="row linkrow" ${t.gobud ? 'data-gobud="1"' : `data-go="${t.go}"`}><div class="main"><div class="title">${esc(t.t)}</div><div class="meta">${esc(t.m)}</div></div><span class="go" aria-hidden="true">›</span></button>`).join('')}</div>` : '<div class="empty">目前沒有要處理的事。</div>'}
  </section>
  <div class="card" style="flex-direction:row;align-items:center;flex-wrap:wrap;gap:8px 12px">
   <div class="main"><div class="title">新增發票的方式：${MODE === 'step' ? '一步一步模式' : '一般模式'}</div><div class="meta">${MODE === 'step' ? '一次問一件事，每一步只按一個按鈕。' : '一個畫面填完所有欄位。'}只影響這台裝置。</div></div>
   <button type="button" class="edit" data-mode="${MODE === 'step' ? 'normal' : 'step'}">${MODE === 'step' ? '改成一般模式' : '改成一步一步'}</button>
  </div>`;
}
function rowInv(x, withTick) {
  const payer = x.payer === '主任' ? '<span class="pill p-dir">主任代墊</span>' : `<span class="pill p-vendor">${esc(x.payer)}</span>`;
  const tick = withTick && !x.voucher ? `<button type="button" class="tick" role="checkbox" aria-checked="${sel.has(x.id)}" data-sel="${x.id}" aria-label="選取 ${esc(x.desc)}"><i>✓</i>選取</button>` : '';
  return `<div class="row">${tick}<div class="main"><div class="title">${esc(x.cat)}${x.cat === '幼兒食材' ? '' : '：' + esc(x.desc)}${x.food ? `<span class="meta" style="display:inline;margin-left:6px">（${esc(x.food)}）</span>` : ''}</div>
   <div class="meta">${payer}${pill(x.src)}<span>${x.y !== CY ? x.y + '/' : ''}${x.m}/${x.d}</span>${x.qty > 1 ? `<span>${x.qty} × ${fmt(x.price)}</span>` : ''}${x.voucher ? `<span class="pill p-done">${esc(x.voucher)}</span>` : ''}${x.settled && !x.voucher ? '<span class="pill p-todo">已結算</span>' : ''}</div></div>
   <span class="amount">${fmt(amt(x))}</span><button type="button" class="edit" data-edit="${x.id}">修改</button></div>`;
}
/* 還沒做憑證的發票：照「類別＋付款對象＋經費來源」分組，一組就是可以合成一張憑證的發票 */
function invGroupsHTML(list) {
  const gs = invGroups(list), n = gs.filter(g => !isWB(g[0])).length, lab = t => `<div class="grplab">${t}</div>`;
  if (!n || n === gs.length) return gs.map(grpInv).join('');
  return lab('色紙：營運收入支應、提升托育品質等') + gs.slice(0, n).map(grpInv).join('') + lab('一般紙：委辦費') + gs.slice(n).map(grpInv).join('');
}
function invGroups(list) {
  const order = new Map(); cats().forEach(g => g.items.forEach(i => order.has(i) || order.set(i, order.size)));
  const m = new Map();
  for (const x of list) { const k = [x.cat, x.payer, x.src].join('\u0001'); if (!m.has(k)) m.set(k, []); m.get(k).push(x) }
  const first = g => g[0].ym * 100 + g[0].d;
  const wb = g => isWB(g[0]) ? 1 : 0;          // 色紙（營運收入支應、提升托育品質⋯）排上面，委辦費（一般紙）排下面
  return [...m.values()].map(g => g.sort((a, b) => a.ym - b.ym || a.d - b.d)).sort((a, b) =>
    wb(a) - wb(b) || (order.get(a[0].cat) ?? 1e6) - (order.get(b[0].cat) ?? 1e6) || a[0].cat.localeCompare(b[0].cat) ||
    (a[0].payer === '主任' ? 0 : 1) - (b[0].payer === '主任' ? 0 : 1) || first(a) - first(b));
}
const grpAll = ids => ids.every(id => sel.has(id));
function syncGrpBtns() { document.querySelectorAll('[data-selgrp]').forEach(b => { const on = grpAll(b.dataset.selgrp.split(',')); b.textContent = on ? '取消這組' : '全選這組'; b.setAttribute('aria-pressed', on) }) }
function grpInv(g) {
  const x0 = g[0], ids = g.map(x => x.id), payer = x0.payer === '主任' ? '<span class="pill p-dir">主任代墊</span>' : `<span class="pill p-vendor">${esc(x0.payer)}</span>`;
  const on = grpAll(ids);
  return `<div class="list grp"><div class="grph"><div class="main"><div class="title">${esc(x0.cat)}</div><div class="meta">${payer}${pill(x0.src)}<span>${g.length} 張・共 <b class="amount">${fmt(g.reduce((a, x) => a + amt(x), 0))}</b> 元</span></div></div>
   ${g.length > 1 ? `<button type="button" class="edit" data-selgrp="${ids.join(',')}" aria-pressed="${on}">${on ? '取消這組' : '全選這組'}</button>` : ''}</div>
   ${g.map(x => {
    const what = x.cat === '幼兒食材' ? (x.food || x.desc || '幼兒食材') : x.desc;
    return `<div class="row"><button type="button" class="tick" role="checkbox" aria-checked="${sel.has(x.id)}" data-sel="${x.id}" aria-label="選取 ${esc(what)}"><i>✓</i>選取</button>
     <div class="main"><div class="title">${esc(what)}</div><div class="meta"><span>${x.y !== CY ? x.y + '/' : ''}${x.m}/${x.d}</span>${x.qty > 1 ? `<span>${x.qty} × ${fmt(x.price)}</span>` : ''}${x.settled ? '<span class="pill p-todo">已結算</span>' : ''}</div></div>
     <span class="amount">${fmt(amt(x))}</span><button type="button" class="edit" data-edit="${x.id}">修改</button></div>`;
  }).join('')}</div>`;
}
function invView() {
  const flt = x => invFilter === 'all' || (invFilter === 'dir' ? x.payer === '主任' : x.payer !== '主任');
  const open = openInv().filter(flt).sort((a, b) => a.ym - b.ym || a.d - b.d);
  const done = invoices().filter(x => x.voucher && x.ym >= ymNum(shiftYM(CY, CM, -1).y, shiftYM(CY, CM, -1).m)).filter(flt).sort((a, b) => b.voucher.localeCompare(a.voucher));
  $('#headExtra').innerHTML = `<div class="chips" role="group" aria-label="篩選">${[['all', '全部'], ['dir', '主任代墊'], ['ven', '付給廠商']].map(([k, t]) => `<button type="button" class="chip" aria-pressed="${invFilter === k}" data-filter="${k}">${t}</button>`).join('')}</div>`;
  $('#view').innerHTML = `
  <p class="hint">同一組的發票可以合成一張憑證：按「全選這組」或自己勾選，再按下方「合併成憑證」，編號、受款人、用途說明和金額都會自動帶入。</p>
  <section><h2>還沒做憑證<small>${open.length} 張</small></h2>
   ${open.length ? invGroupsHTML(open) : `<div class="empty">${S().loaded.invoices ? '目前沒有還沒做憑證的發票。按「＋ 新增發票」開始記帳。' : '正在載入發票…'}</div>`}</section>
  <section><h2>最近已做憑證<small>上個月起 ${done.length} 張；已做憑證或已結算的不能修改</small></h2>
   ${done.length ? `<div class="list">${done.map(x => rowInv(x)).join('')}</div>` : '<div class="empty">還沒有。</div>'}</section>`;
}
function updateMerge() {
  const mb = $('#mergebar');
  _updateMerge(mb);
  // 合併列出現時，頁面下方多留它的高度，最後一張發票才不會被蓋住
  $('#app').style.setProperty('--mb', mb.hidden ? '0px' : (mb.offsetHeight + 12) + 'px');
}
function _updateMerge(mb) {
  if (view !== 'inv' || !sel.size || $('#app').hidden) { mb.hidden = true; $('#add').style.visibility = ''; return }
  const list = [...sel].map(id => S().invoices.find(x => x.id === id)).filter(Boolean);
  if (!list.length) { sel.clear(); mb.hidden = true; return }
  const catsSet = new Set(list.map(x => x.cat)), payers = new Set(list.map(x => x.payer));
  const ok = catsSet.size === 1 && payers.size === 1;
  mb.innerHTML = `<div class="main"><div class="title">已選 ${list.length} 張・<span class="amount">${fmt(list.reduce((a, x) => a + amt(x), 0))}</span> 元</div>
   ${ok ? `<div class="meta">${esc(list[0].cat)}・${pill(list[0].src)}</div>` : `<div class="why">${catsSet.size > 1 ? '只有同一類別可以合併，請取消不同類別的發票。' : '付款對象不同，不能合在同一張憑證。'}</div>`}</div>
   <button type="button" class="btn" id="selClear">取消選取</button>
   <button type="button" class="btn primary" id="selMerge" ${ok ? '' : 'aria-disabled="true"'}>合併成憑證</button>`;
  mb.hidden = false;
  if (innerWidth < 1000) $('#add').style.visibility = 'hidden';
}
function fee() {
  const { y, m } = SEL_M.fee, kids = monthKids(y, m), d = monthDoc(y, m), fees = d.fees || {};
  const nos = receiptNos(y, m, kids), rd = receiptDate(y, m);
  const total = kids.reduce((a, k) => a + kidCalc(k, fees[k.id], y, m).total, 0);
  $('#headExtra').innerHTML = monthNav('fee');
  $('#view').innerHTML = `
  <div class="rdate"><label for="rDate">${m} 月收據日期</label><input type="date" id="rDate" value="${isoOf(rd)}" max="9999-12-31">${rd.set ? '<button type="button" class="btn" id="rDateReset">改回預設</button>' : ''}<span class="meta">收據上印「${rocDate(rd)}」。${rd.set ? '這是這個月自己選的日期。' : `預設每月 ${+N.rcptDay || 15} 號，遇週末順延，可以改成別天。`}</span></div>
  <div class="tally"><span>應收<b>${fmt(total)}</b></span><span>收據號碼<b style="font-size:18px">${kids.length ? rcptNo(Math.min(...nos)) + '–' + rcptNo(Math.max(...nos)) : '—'}</b></span><span class="${d.rcptPrinted ? '' : 'warn'}">收據<b style="font-size:18px">${d.rcptPrinted ? '已印' : '還沒印'}</b></span></div>
  <div class="actions start"><button type="button" class="btn primary" id="printRcptAll" ${kids.length ? '' : 'aria-disabled="true"'}>列印收據</button><button type="button" class="btn" id="addKid">＋ 新增幼兒</button><button type="button" class="btn" id="fpStart" ${FP ? 'aria-pressed="true"' : ''}>${FP ? '✓ 勾選多張中' : '勾選多張（改日期／一起印）'}</button></div>
  <div class="actions start"><button type="button" class="btn" id="printSign" ${kids.length ? '' : 'aria-disabled="true"'}>家長簽收單（${m} 月）</button><button type="button" class="btn" id="exportFee">匯出 ${y} 年月費 Excel</button>${ADMIN ? `<button type="button" class="btn" id="feeAll">管理者：四間 ${y} 年月費 Excel</button>` : ''}</div>
  ${FP ? `<div class="status info"><b>已勾 <span id="fpTopCount">${FP.size}</span> 張。</b>勾好之後在畫面最下方：<br>・要<b>一起印</b>：按「列印勾選的」，號碼從下一號依序給勾選的。<br>・要<b>改日期</b>：選日期後按「套用日期」，只改勾選的這幾張，沒勾的維持 ${md(rd)}。<br>只印一張的話，不用勾選，直接按那位孩子的「印這張」。</div>` : ''}
  <p class="hint">名單沿用上個月，月費和餐點費依上課天數和生日自動算。有延托、保險、退費的孩子，按「修改」再填。${d.rcptPrinted ? '印過的號碼不會再變；之後新增的孩子會用新的號碼。' : '收據號碼在列印時確定，印之前可能會變。'}</p>
  ${kids.some(k => kidDup(k, kids)) ? '<p class="status">名單裡有座號或姓名重複的幼兒，月費可能算了兩次。多出來的那一筆請按「刪除」；座號打錯的請按「修改」，在「基本資料」改座號。</p>' : ''}
  ${earlierUnprinted(y, m) ? `<p class="status">${earlierUnprinted(y, m)} 月的收據還沒印。先印這個月的話，${earlierUnprinted(y, m)} 月的號碼會排在這個月後面。</p>` : ''}
  ${kids.length ? `<div class="list">${kids.map((k, i) => {
    const f = fees[k.id] || {}, c = kidCalc(k, f, y, m), ex = [];
    if (c.days != null) ex.push(`上課 ${c.days} 天${f.days === '' || f.days == null ? '（入托日算到月底）' : ''}`);
    ex.push(`月費 ${fmt(c.fee)}${c.ovFee ? '（手改）' : ''}`); ex.push(c.meal || c.ovMeal ? `餐點費 ${fmt(c.meal)}${c.ovMeal ? '（手改）' : ''}` : '未滿 6 個月不收餐點費');
    if (+f.late) ex.push(`延托 ${fmt(f.late)}${f.lateNote ? `（${esc(f.lateNote)}）` : ''}`); if (+f.ins) ex.push(`保險 ${fmt(f.ins)}`);
    const own = (d.kidDates || {})[k.id] && kidRcptDate(y, m, k.id), dup = kidDup(k, kids), mid = startYM(k) === ymNum(y, m) && +k.start.slice(8, 10) > 1;
    return `<div class="row">${fpTick('k:' + k.id, k.name)}<div class="main"><div class="title">${k.seat}. ${esc(k.name)}${k.active === false ? ' <span class="pill p-todo">已離開</span>' : ''}</div><div class="meta">${mid ? `<span>${startMD(k)} 入托</span>` : ''}${dup ? `<span class="when-warn">${normName(dup.name) === normName(k.name) ? '名單裡有同名的' : '座號重複'}</span>` : ''}<span>收據 ${rcptNo(nos[i])}</span><span class="${own ? 'when-warn' : ''}">日期 ${md(own || kidRcptDate(y, m, k.id))}${own ? '（自己改的）' : ''}</span>${(d.rcptNos || {})[k.id] ? '<span class="pill p-done">已印</span>' : ''}${ex.map(e => `<span>${e}</span>`).join('')}${+f.refund ? `<span class="when-bad">退費 ${fmt(f.refund)}${f.refundNote ? `（${esc(f.refundNote)}）` : ''}</span>` : ''}</div></div><span class="amount">${fmt(c.total)}</span><div class="acts"><button type="button" class="edit" data-kid="${k.id}">修改</button><button type="button" class="edit" data-rcpt1="${k.id}">印這張</button>${dup ? `<button type="button" class="edit" data-delkid="${k.id}">刪除</button>` : ''}</div></div>`
  }).join('')}</div>` : `<div class="empty">${ymNum(y, m) >= CYM ? '還沒有幼兒名單。按「＋ 新增幼兒」，輸入座號、姓名和生日。' : '這個月沒有月費紀錄。'}</div>`}
  ${laterKids(y, m).length ? `<section><h2>還沒入托<small>入托那個月才會出現在名單、開始算月費</small></h2><div class="list">${laterKids(y, m).map(k => `<div class="row"><div class="main"><div class="title">${k.seat}. ${esc(k.name)}</div><div class="meta"><span>${+k.start.slice(0, 4) - 1911} 年 ${startMD(k)} 入托</span></div></div><div class="acts"><button type="button" class="edit" data-kid="${k.id}">修改</button></div></div>`).join('')}</div></section>` : ''}
  ${xrSection(y, m, d)}
  <section><h2>備註<small>自動編號，列在月費表下方</small></h2>
   <div class="list">${monthNotes(d).map((n, i) => { const k = S().kids.find(x => x.id === n.kid); return `<div class="row"><div class="main"><div class="title">${i + 1}. ${esc(k ? k.name : '')} ${esc(n.text)}</div>${n.textPrinted != null && n.textPrinted !== n.text ? '<div class="meta"><span class="when-warn">收據印後改過備註，要重印這位的收據才會更新</span></div>' : ''}</div><div class="acts"><button type="button" class="edit" data-editnote="${esc(n.key)}">修改</button><button type="button" class="edit" data-delnote="${esc(n.key)}">刪除</button></div></div>` }).join('') || '<div class="row"><div class="main meta">還沒有備註。</div></div>'}</div>
  </section>
  ${kids.length && voidNos(d).length ? `<p class="hint">作廢的收據：${voidNos(d).map(rcptNo).join('、')} 號（幼兒資料已刪除），這些號碼不會再用到，紙本請註明作廢。</p>` : ''}
  ${rcptSkip(y).length ? `<p class="hint">${y} 年已標記協會借用：${rcptSkip(y).slice(-10).map(rcptNo).join('、')} 號，收據會跳過這些號碼。</p>` : ''}
  ${FP ? `<div style="height:190px"></div><div class="mergebar fpbar" id="fpBar"><div class="fprow"><div class="title" id="fpCount">已勾 ${FP.size} 張</div>
    <button type="button" class="btn" id="fpAll">${kids.length && kids.every(k => FP.has('k:' + k.id)) ? '全部不選' : '全選月費'}</button><button type="button" class="btn" id="fpCancel">結束勾選</button></div>
    <div class="fprow"><span class="fplab">改日期</span><label class="fpdate"><span class="sr">日期</span><input type="date" id="fpDate" value="${FPD || isoOf(rd)}" max="9999-12-31"></label><button type="button" class="btn" id="fpApply" aria-disabled="${!FP.size}">套用日期</button>
    <button type="button" class="btn primary" id="fpPrint" aria-disabled="${![...FP].some(id => id.startsWith('k:'))}">列印勾選的</button></div></div>` : ''}`;
}
// 印月費收據：kids 可以是全部或勾選的幾位。號碼照名單順序算，勾選的先拿到號碼；全部都印過才算「已印」
function printReceipts(y, m, kids, hasXr) {
  const all = monthKids(y, m), nos = receiptNos(y, m, kids);          // 印過的用原號碼，沒印過的從下一個空號依序給
  return openPreview({
    title: `收據（${kids.length} 位，每頁一位三聯）`, pages: kids.map((k, i) => receiptPage(k, nos[i], y, m)), goText: `列印收據（${kids.length} 頁）`,
    onPrint: () => {
      const d = monthDoc(y, m), fees = {}, rcptNos = {}; kids.forEach((k, i) => { fees[k.id] = (d.fees || {})[k.id] || {}; rcptNos[k.id] = nos[i] });
      const done = all.every(k => rcptNos[k.id] || (d.rcptNos || {})[k.id]);
      const noteMap = {}; Object.entries(d.noteMap || {}).forEach(([key, n]) => { if (n && n.textPrinted != null && rcptNos[n.kid]) noteMap[key] = { ...n, textPrinted: null } });
      const notes = (d.notes || []).some(n => n && n.textPrinted != null && rcptNos[n.kid]) ? d.notes.map(n => n && rcptNos[n.kid] ? { ...n, textPrinted: null } : n) : null;
      store.set('months', ymKey(y, m), { y, m, fees, rcptNos, ...(done ? { rcptPrinted: true } : {}), ...(Object.keys(noteMap).length ? { noteMap } : {}), ...(notes ? { notes } : {}) }).catch(fail());
      const top = Math.max(...nos); if (top + 1 > rcptNext(y)) store.setSettings({ receiptNextY: { [y]: top + 1 } }).catch(fail());
      if (kids.length < all.length) { FP = null; render() }
      toast(done ? '收據已印好。' : `已印 ${kids.length} 張，還有 ${all.filter(k => !rcptNos[k.id] && !(d.rcptNos || {})[k.id]).length} 張沒印。${hasXr ? '請款收據請在下方各自按「列印」。' : ''}`);
    }
  });
}
// 勾選改日期：FP 是勾選的收據（k:幼兒 id、x:請款收據 id），FPD 是選的日期
let FP = null, FPD = '';
const fpTick = (id, name) => FP ? `<button type="button" class="tick" role="checkbox" aria-checked="${FP.has(id)}" data-fpick="${esc(id)}" aria-label="選取 ${esc(name)}"><i>✓</i>選取</button>` : '';
function fpSync() { const { y, m } = SEL_M.fee, ks = monthKids(y, m); $('#fpCount').textContent = `已勾 ${FP.size} 張`; if ($('#fpTopCount')) $('#fpTopCount').textContent = FP.size; $('#fpApply').setAttribute('aria-disabled', String(!FP.size)); $('#fpPrint').setAttribute('aria-disabled', String(![...FP].some(id => id.startsWith('k:')))); $('#fpAll').textContent = ks.length && ks.every(k => FP.has('k:' + k.id)) ? '全部不選' : '全選月費'; document.querySelectorAll('[data-fpick]').forEach(b => b.setAttribute('aria-checked', FP.has(b.dataset.fpick))) }
function fpApply() {
  const { y, m } = SEL_M.fee, iso = $('#fpDate').value, r = fromISO(iso), d = monthDoc(y, m);
  if (!r) return toast('請選日期。'); if (!FP.size) return toast('請先勾選收據。');
  const kidDates = {}, xr = {}; let printed = 0;
  for (const id of FP) {
    const [t, k] = [id.slice(0, 1), id.slice(2)];
    if (t === 'k') { kidDates[k] = iso === isoOf(receiptDate(y, m)) ? null : iso; if (d.rcptPrinted) printed++ }
    else { const x = (d.xr || {})[k]; if (!x) continue; xr[k] = { date: iso === isoOf(xrDefDate(y, m, x.type)) ? '' : iso }; if (x.printed) printed++ }
  }
  const patch = { y, m }; if (Object.keys(kidDates).length) patch.kidDates = kidDates; if (Object.keys(xr).length) patch.xr = xr;
  store.set('months', ymKey(y, m), patch).catch(fail());
  const n = FP.size; FP = null; FPD = '';
  toast(`已把 ${n} 張收據的日期改成 ${r.y}/${r.m}/${r.d}。${printed ? `其中 ${printed} 張已經印過，要重印才會換成新日期。` : ''}`);
  render();
}
// 請款收據區：這個月固定要開的（優化比、契約價金）先列出來，按「填寫」建立；另外可以加其他收據
function xrSection(y, m, d) {
  const list = monthXR(d), due = Object.entries(XR_TYPES).filter(([k, T]) => T.months.includes(m) && !list.some(r => r.type === k));
  const rows = [
    ...due.map(([k, T]) => `<div class="row"><div class="main"><div class="title">${T.t}收據</div><div class="meta"><span>繳款人 ${esc(T.payer())}</span><span class="when-warn">還沒填金額</span></div></div><button type="button" class="edit" data-xrnew="${k}">填寫</button></div>`),
    ...list.map(r => `<div class="row">${fpTick('x:' + r.id, r.desc)}<div class="main"><div class="title">${esc(r.desc || XR_TYPES[r.type]?.t || '收據')}</div><div class="meta"><span>${r.no ? '收據 ' + rcptNo(r.no) : '號碼在列印時確定'}</span><span>日期 ${md(xrDate(y, m, r))}</span><span>繳款人 ${esc(r.payer)}</span>${r.memo ? '' : '<span class="when-warn">摘要空白</span>'}${r.printed ? '<span>已印</span>' : '<span class="when-warn">還沒印</span>'}</div></div><span class="amount">${fmt(r.amount)}</span><button type="button" class="edit" data-xr="${r.id}">修改</button><button type="button" class="edit" data-xrprint="${r.id}">列印</button></div>`),
  ];
  return `<section><h2>請款收據<small>1、4、7、10 月優化比；1、2、7、10 月契約價金</small></h2>
   <div class="list">${rows.join('') || '<div class="row"><div class="main meta">這個月沒有固定要開的請款收據。</div></div>'}</div>
   <div class="actions start"><button type="button" class="btn" data-xrnew="other">＋ 其他收據</button></div></section>`;
}
function openXR(y, m, type, id) {
  const d = monthDoc(y, m), r = id ? (d.xr || {})[id] : null, T = XR_TYPES[r ? r.type : type] || XR_TYPES.other, rd = receiptDate(y, m);
  const v = r || { type, payer: T.payer(), desc: T.desc(y, m), memo: T.memo(y, m), amount: xrDefaultAmount(type, y, m) };
  ask(`${r ? '修改' : '新增'}${T.t}收據（${y} 年 ${m} 月）`, `
   <label>繳款人<input type="text" id="xrPayer" value="${esc(v.payer)}"></label>
   <label>名稱（列在月費頁，不印在收據上）<input type="text" id="xrDesc" value="${esc(v.desc)}" placeholder="例如：${y}年第一期優化比補助款"></label>
   <label>摘要（印在收據中間）<textarea id="xrMemo" rows="3" placeholder="協會提供的文字貼在這裡">${esc(v.memo || '')}</textarea></label>
   <div class="two"><label>金額（元）<input type="number" id="xrAmt" inputmode="numeric" value="${esc(v.amount)}"></label><label>收據日期<input type="date" id="xrDate" value="${isoOf(xrDate(y, m, v))}" max="9999-12-31"></label></div>
   <p class="hint" style="font-size:14px">${r && r.no ? `收據號碼 ${rcptNo(r.no)}，重印也是同一號。` : '收據號碼和月費收據共用，按「列印」時才確定。'}${type === 'other' && !r ? '' : '繳款人的預設可以到「設定 → 收據」改。'}</p>
   ${r ? `<div class="actions start"><button type="button" class="btn" data-xrdel="${id}">刪除這張收據</button></div>` : ''}`, () => {
    const amount = +$('#xrAmt').value, payer = $('#xrPayer').value.trim(), desc = $('#xrDesc').value.trim(), memo = $('#xrMemo').value.trim(), date = $('#xrDate').value;
    if (!payer || !desc) { toast('請填繳款人和名稱。'); return false }
    if (!(amount > 0)) { toast('請填金額。'); return false }
    const key = id || 'x' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const rec = { ...(r || {}), type: r ? r.type : type, payer, desc, memo, amount, date: date && date !== isoOf(xrDefDate(y, m, r ? r.type : type)) ? date : '', at: r ? r.at || Date.now() : Date.now() };
    store.set('months', ymKey(y, m), { y, m, xr: { [key]: rec } }).catch(fail());
    toast(r ? '已儲存。' : `已新增，按「列印」就可以印。`);
  }, '儲存');
}
function printXR(y, m, id) {
  const d = monthDoc(y, m), r = (d.xr || {})[id]; if (!r) return;
  let no = r.no;
  if (!no) {          // 還沒印過：從「下一張收據」往後找沒用過、沒被協會借用的號碼
    const used = new Set(), skip = new Set(rcptSkip(y));
    for (const md of Object.values(S().months)) if (md.y === y) { Object.values(md.rcptNos || {}).forEach(n => used.add(n)); monthXR(md).forEach(x => x.no && used.add(x.no)); }
    no = rcptNext(y); while (used.has(no) || skip.has(no)) no++;
  }
  const date = xrDate(y, m, r);
  openPreview({
    title: `${r.desc}（收據 ${rcptNo(no)}）`, pages: [rcptPage({ no, y, date, payer: r.payer, desc: r.memo || '', total: +r.amount, third: '第三聯：繳款人留存聯' })], goText: '列印收據',
    onPrint: () => {
      store.set('months', ymKey(y, m), { y, m, xr: { [id]: { ...r, no, printed: true } } }).catch(fail());
      if (no + 1 > rcptNext(y)) store.setSettings({ receiptNextY: { [y]: no + 1 } }).catch(fail());
      toast(`收據 ${rcptNo(no)} 已印好。`);
    }
  });
}
// 月費備註：每則一個 key 分開存，兩台裝置同時新增不會互相蓋掉（舊資料的 notes 陣列照樣顯示）
/* 新增錯或重複的幼兒可以刪除（12/16 公正）：放垃圾桶 30 天可救回。
   印過收據的也能刪（12/17 公正）：那個號碼作廢、不再使用，和刪除請款收據的規則一樣；離開請用「畢業／離開」 */
const normName = s => String(s || '').replace(/\s+/g, '');
// 這位幼兒印過的收據：哪個月、幾號
function kidRcpts(id) {
  return Object.values(S().months).filter(d => (d.rcptNos || {})[id] || ((d.rcptStart || d.rcptPrinted) && !d.rcptNos && (d.fees || {})[id])).map(d => {
    const ks = monthKids(d.y, d.m), i = ks.findIndex(k => k.id === id); return { d, no: (d.rcptNos || {})[id] || (i < 0 ? 0 : receiptNos(d.y, d.m, ks)[i]) };
  }).filter(x => x.no).sort((a, b) => ymNum(a.d.y, a.d.m) - ymNum(b.d.y, b.d.m));
}
// 作廢的號碼：印過收據、幼兒資料已經刪除的
const voidNos = d => Object.entries(d.rcptNos || {}).filter(([id]) => { const k = S().kids.find(x => x.id === id); return !k || k.deleted }).map(([, n]) => n).sort((a, b) => a - b);
const kidDup = (k, list) => list.find(x => x !== k && x.id !== k.id && x.active !== false && k.active !== false && (normName(x.name) === normName(k.name) || +x.seat === +k.seat));
function delKid(k) {
  // 各月應收會少多少，先講清楚
  const ms = Object.values(S().months).filter(d => (d.fees || {})[k.id]).sort((a, b) => ymNum(a.y, a.m) - ymNum(b.y, b.m)).map(d => ({ d, a: kidCalc(k, d.fees[k.id], d.y, d.m).total }));
  const { y, m } = SEL_M.fee; if (ymNum(y, m) >= CYM && !ms.some(x => x.d.y === y && x.d.m === m)) ms.push({ d: { y, m }, a: kidCalc(k, {}, y, m).total });
  const done = kidRcpts(k.id), same = kidDup(k, activeKids()), sameR = same ? kidRcpts(same.id) : [], noOf = x => `${x.d.m} 月 ${rcptNo(x.no)} 號`;
  const miss = same ? done.filter(x => !sameR.some(s => s.d === x.d)) : [];          // 這筆印過、另一筆還沒印的月份
  const warn = done.length ? `<p class="status">這筆印過收據：<b>${done.map(noOf).join('、')}</b>。刪除後${done.length > 1 ? '這些' : '這個'}號碼作廢、不再使用，紙本請註明作廢。</p>${same ? `<p class="hint">留下來的是另一筆「${same.seat}. ${esc(same.name)}」，${done.map(x => { const s = sameR.find(r => r.d === x.d); return s ? `收據是 ${noOf(s)}` : `${x.d.m} 月還沒印收據` }).join('、')}。${miss.length ? `給家長的如果是 ${miss.map(x => rcptNo(x.no)).join('、')} 號，請按「取消」，改刪另一筆。` : ''}</p>` : ''}` : '';
  $('#dlgKid').open && $('#dlgKid').close();
  ask('刪除這筆幼兒資料', `<p class="hint">${k.seat}. ${esc(k.name)}</p>${warn}<p class="hint">${ms.length ? `刪除後，${ms.map(x => `${x.d.m} 月應收少 ${fmt(x.a)} 元`).join('、')}，年度報表跟著改。` : ''}${done.length ? '' : '還沒印的收據號碼會往前補。'}</p><p class="hint">適合用在新增錯、重複的資料。孩子畢業或離開，請改按「畢業／離開」，之前的紀錄才會留著。</p>`, () => {
    // 舊資料只記起始號碼的月份，先把每位的號碼固定下來，刪掉一位後其他人的號碼才不會往前移；其他人都印過的月份改成「已印」
    const ops = [{ c: 'kids', id: k.id, data: { deleted: true, deletedAt: Date.now() } }];
    for (const d of Object.values(S().months)) {
      const ks = monthKids(d.y, d.m); if (!ks.some(x => x.id === k.id)) continue;
      const rest = ks.filter(x => x.id !== k.id), nos = d.rcptStart && !d.rcptNos ? Object.fromEntries(receiptNos(d.y, d.m, ks).map((n, i) => [ks[i].id, n])) : null, has = nos || d.rcptNos || {};
      const all = !d.rcptPrinted && rest.length && rest.every(x => has[x.id]);
      if (nos || all) ops.push({ c: 'months', id: ymKey(d.y, d.m), data: { y: d.y, m: d.m, ...(nos ? { rcptNos: nos } : {}), ...(all ? { rcptPrinted: true } : {}) } });
    }
    store.batch(ops).catch(fail('沒有刪除成功，請再試一次。'));
    toast(done.length ? `已刪除。收據 ${done.map(x => rcptNo(x.no)).join('、')} 號作廢，紙本請註明。30 天內可以在垃圾桶救回。` : '已刪除，30 天內可以在垃圾桶救回。', () => { store.update('kids', k.id, { deleted: false, deletedAt: null }).catch(fail()); toast('已復原') });
  }, done.length ? '刪除，收據作廢' : '刪除');
}
function monthNotes(d) {
  const old = (d.notes || []).map((n, i) => ({ ...n, key: 'old' + i, at: 0 }));
  const map = Object.entries(d.noteMap || {}).filter(([, n]) => n).map(([key, n]) => ({ ...n, key }));
  const gone = new Set(S().kids.filter(k => k.deleted).map(k => k.id));          // 刪除的幼兒，備註也不列
  return [...old, ...map].filter(n => !gone.has(n.kid)).sort((a, b) => (a.at || 0) - (b.at || 0));
}
// 這個月之前（今年）有孩子但收據還沒印的月份
function earlierUnprinted(y, m) {
  for (const d of Object.values(S().months)) if (ymNum(d.y, d.m) < ymNum(y, m) && d.y === y && !d.rcptPrinted && Object.keys(d.fees || {}).length) return d.m;
  return 0;
}
// 委辦業務費細項：剩餘、快用完（剩不到一成）或超支的項目
const wbLeft = k => (+(N.budget || {})[k] || 0) - wbUsed(k);
const lowItems = () => wbItems().filter(k => { const b = +(N.budget || {})[k] || 0, r = wbLeft(k); return r < 0 || (b > 0 && r !== 0 && r < b * .1); });
const wbMoves = () => (N.wbMoves || []).filter(x => x.y === CY);
// 挪用預算：從還有餘額的項目轉到不夠的項目，業務費總額不變
function moveDialog(to, needOv, onDone) {
  const items = wbItems(), dflt = to || lowItems().sort((a, b) => wbLeft(a) - wbLeft(b))[0] || items[0];
  ask('挪用委辦業務費', `<div class="mvgrid"><label class="mv-to">轉入（不夠用的項目）<select id="mvTo">${items.map(k => `<option value="${esc(k)}" ${k === dflt ? 'selected' : ''}>${esc(k)}（剩 ${fmt(wbLeft(k))}）</option>`).join('')}</select></label>
    <div class="mv-from"><div style="font-weight:700;margin-bottom:6px">從哪一項轉出<small class="meta" style="margin-left:8px">照餘額多到少排</small></div><div id="mvFrom" class="list"></div></div>
    <label class="mv-amt">挪用金額（元）<input type="number" id="mvAmt" inputmode="numeric" min="1"></label>
    <p class="err mv-err" id="mvErr" hidden></p>
    <p class="hint mv-hint" style="font-size:14px;margin:0">業務費總額不變，只是兩項的預算互相調整。挪用紀錄留在「報表 → 委辦業務費細項」，可以還原。</p></div>`, () => {
    const t = $('#mvTo').value, f = (document.querySelector('[name=mvFrom]:checked') || {}).value, a = Math.round(+$('#mvAmt').value || 0);
    const err = m => { $('#mvErr').textContent = m; $('#mvErr').hidden = false; return false };
    if (!f) return err('請選要從哪一項轉出。');
    if (a <= 0) return err('請輸入挪用金額。');
    if (a > wbLeft(f)) return err(`${f} 只剩 ${fmt(wbLeft(f))} 元，不夠轉出 ${fmt(a)} 元。`);
    const B = { ...(N.budget || {}) }; B[f] = (+B[f] || 0) - a; B[t] = (+B[t] || 0) + a;
    const rec = { id: Date.now().toString(36), y: CY, date: TODAY, from: f, to: t, amount: a };
    store.setSettings({ budget: B, wbMoves: [...(N.wbMoves || []), rec] }).catch(fail());
    toast(`已從${f}挪 ${fmt(a)} 元到${t}。`, () => undoMove(rec.id));
    if (onDone) setTimeout(onDone, 250);
  }, '挪用');
  const fill = () => {
    const t = $('#mvTo').value, need = needOv && t === to ? needOv : Math.max(0, -wbLeft(t));
    const src = items.filter(k => k !== t && wbLeft(k) > 0).sort((a, b) => wbLeft(b) - wbLeft(a));
    $('#mvFrom').innerHTML = src.map((k, i) => `<label class="row check" style="margin:0"><input type="radio" name="mvFrom" value="${esc(k)}" ${i === 0 ? 'checked' : ''}><span class="main">${esc(k)}</span><span class="amount">剩 ${fmt(wbLeft(k))}</span></label>`).join('') || '<div class="row"><div class="main meta">其他項目都沒有餘額了。</div></div>';
    const pick = () => { const f = (document.querySelector('[name=mvFrom]:checked') || {}).value; $('#mvAmt').value = need && f ? Math.min(need, wbLeft(f)) : ''; $('#mvErr').hidden = true };
    $('#mvFrom').onchange = pick; pick();
  };
  $('#mvTo').onchange = fill; fill();
}
function undoMove(id) {
  const r = (N.wbMoves || []).find(x => x.id === id); if (!r) return;
  const B = { ...(N.budget || {}) }; B[r.from] = (+B[r.from] || 0) + r.amount; B[r.to] = (+B[r.to] || 0) - r.amount;
  store.setSettings({ budget: B, wbMoves: (N.wbMoves || []).filter(x => x.id !== id) }).catch(fail());
  toast(`已還原：${r.to}的 ${fmt(r.amount)} 元還給${r.from}。`);
}
// 其他經費來源（各公托自己加的，或從 Excel 補登進來的，例如開辦費）
const cusSrcNames = (y = CY) => y < CY ? [...new Set([...Object.keys(yearBud(y).cb), ...annual(y).cus.map(r => r.t)])] : [...new Set([...cats().map(g => g.src).filter(isCustomSrc), ...Object.keys(N.cusBudget || {}), ...annual(CY).cus.map(r => r.t)])];
// 報表頁「委辦費預算與挪用」：設定預算（原本在設定頁）
let BUD_OPEN = false, BUD_Y = CY;          // BUD_Y：正在填哪一年的預算；12 月可以先填明年
const budNextOn = () => CM === 12;
const prevOn = () => CM === 1 && CY - 1 >= RS_Y0;          // 1 月還可以改去年的預算和補登金額（12/30）；去年的資料 1 月本來就會載入
const budYears = () => budNextOn() ? [CY, CY + 1] : prevOn() ? [CY - 1, CY] : [CY];
const budTag = v => v > CY ? '（先填）' : v < CY ? '（去年）' : '（今年）';
function budgetEditor() {
  if (!budYears().includes(BUD_Y)) BUD_Y = CY;
  const y = BUD_Y, nx = y > CY, pv = y < CY, PB = pv ? yearBud(y) : null, old = !nx && !pv && +N.wbBizTotal > 0 && budYear() < CY, X = nx && (N.budNext || {}).y === y ? N.budNext : null;
  const V = nx ? { p: (X || {}).p, b: (X || {}).b, a: (X || {}).a, items: (X || {}).items || {}, cb: (X || {}).cb || {} } : pv ? PB : { p: N.wbPersonBudget, b: N.wbBizTotal, a: N.admBudget, items: N.budget || {}, cb: N.cusBudget || {} };
  const U = old ? {} : pv ? PB.ub : N.usedBefore || {}, items = pv ? prevItems(y) : budRows(y), outs = pv ? [] : nx ? (X || {}).out || [] : outNow(), ask0 = X && !X.out ? zeroItems(y, V.items, +V.b || 0) : [], bsum = items.reduce((a, k) => a + (+V.items[k] || 0), 0);
  return `  <details class="card pickbox" id="budBox" ${!+N.wbBizTotal || BUD_OPEN ? 'open' : ''}><summary>設定 ${y} 年預算${nx ? '（先填）' : budNextOn() ? `（可以先填 ${CY + 1} 年）` : pv ? '（去年）' : prevOn() ? `（1 月還可以改 ${CY - 1} 年）` : ''}</summary>
   ${budYears().length > 1 ? `<div class="budseg" role="group" aria-label="要填哪一年的預算">${budYears().map(v => `<button type="button" class="btn" data-budy="${v}" aria-pressed="${v === y}">${v === y ? '✓ ' : ''}${v} 年${budTag(v)}</button>`).join('')}</div>` : ''}
   ${pv ? `<p class="status info" id="budState">正在改<b>去年（${y} 年）</b>的預算，只影響 ${y} 年的報表和收支表，不會動到 ${CY} 年。</p>` : nx ? `<p class="status info" id="budState">${X ? `已先填好 ${y} 年預算，` : ''}${y}/1/1 起自動換上，在那之前不影響 ${CY} 年的預算和報表。</p>${ask0.length ? `<p class="status warn">${ask0.length} 項沒有填金額，請再按一次「儲存 ${y} 年預算」，確認要不要移到營運收入支應。</p>` : ''}` : old ? `<p class="status warn" id="budState">下面還是 ${budYear()} 年的金額，請改成 ${CY} 年契約書的金額再儲存。${budYear()} 年的會另外留著。</p>` : ''}
   <div class="two"><label>${y} 年委辦人事費<input type="number" id="sPB" inputmode="numeric" value="${V.p || ''}"></label>${nx ? '' : `<label>系統啟用前已用的人事費<input type="number" id="sPU" inputmode="numeric" value="${old ? '' : (pv ? PB.pb : N.wbPersonUsedBefore) || ''}"></label>`}</div>
   <div class="two"><label>${y} 年委辦業務費總額<input type="number" id="sBT" inputmode="numeric" value="${V.b || ''}"></label><label>${y} 年行管費<input type="number" id="sAdm" inputmode="numeric" value="${V.a || ''}"></label></div>
   <p class="hint" style="font-size:14px">依 ${y} 年契約書填寫，各細項預算加總要等於業務費總額。${subBiz(y) && !pv ? '沒有填金額的項目，儲存時會問要不要移到「營運收入支應-業務費」。' : ''}${nx || pv ? '' : '年中要挪用時，建議用上方的「挪用預算」，會留下紀錄；也可以直接在這裡改兩個項目的預算。「啟用前已用」只有今年開始使用系統前已經花掉的金額要填。'}</p>
   <div class="tablewrap bgrid"><table><thead><tr><th>項目</th><th>${y} 年預算</th><th${nx ? ' class="num"' : ''}>${nx ? `${CY} 年` : '啟用前已用'}</th></tr></thead><tbody>
    ${items.map((k, i) => `<tr><td>${esc(k)}${outs.includes(k) ? `<span class="budout">${nx ? `${y}/1/1 起改記營運收入支應` : '改記營運收入支應，填金額會移回來'}</span>` : ''}</td><td><input type="number" inputmode="numeric" data-bud="${i}" aria-label="${esc(k)} ${y} 年預算" value="${V.items[k] || ''}"></td><td${nx ? ' class="num"' : ''}>${nx ? fmt((N.budget || {})[k] || 0) : `<input type="number" inputmode="numeric" data-used="${i}" aria-label="${esc(k)} 啟用前已用" value="${U[k] || ''}">`}</td></tr>`).join('')}
   </tbody><tbody id="budNew"></tbody><tfoot><tr><td>細項合計</td><td id="bSum">${fmt(bsum)}</td><td></td></tr></tfoot></table></div>
   ${pv ? '' : '<div class="actions start"><button type="button" class="btn" id="budAdd">＋ 新增項目</button></div>'}
   <p class="err" id="bWarn" ${bsum && +V.b && bsum !== +V.b ? '' : 'hidden'}>細項合計和業務費總額不一樣，請再確認。</p>
   ${(() => { const names = cusSrcNames(y); return names.length ? `<div class="title" style="margin-top:6px">其他經費來源的年度預算</div><p class="hint" style="font-size:14px">例如開辦費。填了會列在年度報表最下方「其他經費來源」，顯示預算、已用和剩餘；不算進上方損益。</p>
   <div class="tablewrap bgrid"><table><thead><tr><th>經費來源</th><th>${y} 年預算</th></tr></thead><tbody>${names.map((k, i) => `<tr><td>${esc(k)}</td><td><input type="number" inputmode="numeric" data-cusbud="${i}" value="${+V.cb[k] || ''}"></td></tr>`).join('')}</tbody></table></div>` : '' })()}
   <div class="actions start"><button type="button" class="btn primary" id="saveBudget">儲存 ${y} 年預算</button></div>
  </details>`;
}
/* 明年預算：12 月先填的存在設定 budNext（{ y, p, b, a, items, cb }），不動今年的。
   到了那一年，第一次打開時換成正式預算；前一年的整份留在 contractY，「啟用前已用」歸零。s＝資料庫裡的設定，不需要換就回傳 null */
function budPromo(s) {
  const x = (s || {}).budNext; if (!x || !(x.y > 0) || CY < x.y) return null;
  const by = Math.max(RS_Y0, ...Object.keys(s.contractY || {}).map(Number)); if (by >= x.y) return null;          // 已經有那一年的預算（例如 1 月自己填了），不蓋掉
  const zero = o => Object.fromEntries(Object.keys(o || {}).map(k => [k, 0]));          // 設定是合併寫入，舊項目要明確歸零
  const p = +x.p || 0, b = +x.b || 0, a = +x.a || 0, cs = s.cats && s.cats.length ? s.cats : (NURSERIES[NID] || {}).cats || DEFAULT_CATS;
  const C = x.add || x.out ? { cats: catsMove(cs, { add: x.add, out: x.out, back: (s.wbOut || []).filter(k => !(x.out || []).includes(k)) }), wbOut: x.out || [] } : {};          // 12/29 以前先填的沒有 add、out，類別不動
  return {
    ...C, ...(x.keep ? { wbKeep: { [x.y]: x.keep } } : {}),
    wbPersonBudget: p, wbPersonUsedBefore: 0, wbBizTotal: b, admBudget: a, budget: { ...zero(s.budget), ...(x.items || {}) }, usedBefore: zero(s.usedBefore), cusBudget: { ...zero(s.cusBudget), ...(x.cb || {}) },
    contractY: { ...(s.contractY || {}), [by]: { p: +s.wbPersonBudget || 0, b: +s.wbBizTotal || 0, a: +s.admBudget || 0, items: { ...(s.budget || {}) }, ub: { ...(s.usedBefore || {}) }, pb: +s.wbPersonUsedBefore || 0, cb: { ...(s.cusBudget || {}) }, ord: ordOf(cs, s.wbOut, by) }, [x.y]: { p, b, a } },
    budNext: null,
  };
}
/* 委辦業務費類別跟著預算走（12/29，116 年起）：沒編預算的項目移到「營運收入支應-業務費」（wbOut），補上金額就移回來；
   已經記過的發票、憑證不動。年中挪到剩 0 的、今年已經有憑證的、01 號、選過「留在委辦費」的（wbKeep）都不移。
   先填明年時，只記在 budNext（add 新增的項目、out 要移的、keep 留下的），1/1 換預算時才一起動類別 */
const WB = '委辦費-業務費', OPB = '營運收入支應-業務費';
const outNow = () => (N.wbOut || []).filter(k => k === SUB_CAT || (cats().find(g => g.src === OPB) || { items: [] }).items.includes(k));          // 移走後又在類別清單刪掉的不算
const ordOf = (cs, out, y) => { const it = (cs.find(g => g.src === WB) || DEFAULT_CATS[0]).items; return subBiz(y) && !it.includes(SUB_CAT) && !(out || []).includes(SUB_CAT) ? [...it, SUB_CAT] : [...it] };
function budRows(y) {          // 設定預算表格的列：現在的細項、移到營運收入支應的（填金額就移回來）、先填時新增的
  const X = y > CY && (N.budNext || {}).y === y ? N.budNext : {}; return [...new Set([...wbItems(y), ...outNow(), ...(X.add || [])])];
}
// 沒有編預算、要問要不要移走的項目。細項合計和總額對不上，表示可能還沒填完，先不問
function zeroItems(y, B, total, added = 0) {          // added：這次新增的項目金額合計
  const rows = budRows(y), sum = added + rows.reduce((a, k) => a + (+B[k] || 0), 0); if (!subBiz(y) || !sum || (total && sum !== total)) return [];
  const X = y > CY && (N.budNext || {}).y === y ? N.budNext : {}, keep = y > CY ? X.keep || [] : (N.wbKeep || {})[y] || [], out = y > CY ? [] : outNow();
  return rows.filter(k => !(+B[k] > 0) && k !== N.firstItem && !keep.includes(k) && !out.includes(k) && (y > CY || !(wbUsed(k) - (budYear() < y ? +(N.usedBefore || {})[k] || 0 : 0) > 0 || wbMoves().some(m => m.from === k || m.to === k))));
}
// 先填的明年預算會怎麼動類別（還沒到 1/1，類別清單先標出來）
const nextPlan = () => { const x = N.budNext && N.budNext.y > CY ? N.budNext : {}; return { y: x.y, out: (x.out || []).filter(k => !outNow().includes(k)), add: x.add || [] } };
function catPlanNote() {
  const P = nextPlan(); if (!P.out.length && !P.add.length) return '';
  return `<div class="status info" id="catPlan"><b>${P.y}/1/1 起會自動調整（今天到年底，${CY} 年的發票照現在的類別）</b>
   ${P.out.length ? `<div>移到營運收入支應-業務費：${P.out.map(esc).join('、')}</div>` : ''}${P.add.length ? `<div>新增到委辦費-業務費：${P.add.map(esc).join('、')}</div>` : ''}</div>`;
}
function catsMove(cs, { add = [], out = [], back = [] }) {
  const c = structuredClone(cs), grp = src => { let g = c.find(g => g.src === src); if (!g) c.push(g = { src, items: [] }); return g }, wb = grp(WB), op = grp(OPB);
  const drop = (g, k) => { const i = g.items.indexOf(k); if (i >= 0) g.items.splice(i, 1); return i >= 0 };
  add.forEach(k => { if (!c.some(g => g.items.includes(k))) wb.items.push(k) });
  out.forEach(k => { if (drop(wb, k) && !op.items.includes(k)) op.items.push(k) });
  back.forEach(k => { if (drop(op, k) && !wb.items.includes(k)) wb.items.push(k) });
  return c;
}
let promoting = '';
function promoteBudget() {          // 每間只試一次；沒存成功（例如離線）時畫面照樣是新年度的，下次打開再存
  if (!PROMO || promoting === NID) return;
  promoting = NID; store.updateSettings(budPromo).catch(e => console.warn('換年度預算沒有存成功，下次打開再試', e));
}
// 代收代辦的支出分開列，不併進「營運收入支應 業務費用」（12/28 決定，取代 12/16 的併入）；keep＝金額 0 也列
const passRows = (ins, q, keep) => [['兒童團體保險', ins], ['提升托育品質獎勵計畫', q]].filter(x => keep || x[1]);
/* ===== 成果報告用收支表 =====
   和年度經費報表不同：縣府補助款、委辦費、行管費都用契約金額，不看實際入帳和實際支出；年盈餘＝收入總計－各項支出 */
const RS_Y0 = 115;                        // 系統從 115 年開始用
let RS_Y = CY, RS_OLD = null, RS_N = null;             // 正在看哪一年；以前年度的資料另外讀（平常只載入今年，一月連去年）
let RS_F = 1, RS_T = 12, RS_FULL = true;  // 從幾月到幾月；1–12 月給縣府的可以選要不要列補助款和盈餘
let RS_REAL = false;                       // 1–12 月分兩種（12/17 決定）：給縣府＝年度經費（契約金額）；實際盈餘＝當年實際入帳、實際支出，自己看的
const rsPers = () => [...new Set([...(N.rsPers || []), '1-12'])].sort((a, b) => +a.split('-')[1] - +b.split('-')[1] || parseInt(b) - parseInt(a));   // 各間自己存的繳交期間
const perT = (f = RS_F, t = RS_T) => f === t ? `${f}月` : `${f}-${t}月`;
const rsAll = () => RS_F === 1 && RS_T === 12, rsReal = () => RS_REAL && rsAll(), rsFull = () => rsReal() || (RS_FULL && rsAll());
const rsYears = () => Array.from({ length: CY - RS_Y0 + 1 }, (_, i) => CY - i);
const rsLoaded = y => y === CY || (CM === 1 && y === CY - 1) || (!!RS_OLD && RS_OLD.nid === NID && RS_OLD.y === y);
function rsWith(y, fn) {                  // 看以前年度時，暫時把那一年的資料加進來算
  if (y === CY || (CM === 1 && y === CY - 1)) return fn();
  const st = S(), o = RS_OLD.data, mix = (a, b) => { const ids = new Set(b.map(x => x.id)); return [...a.filter(x => !ids.has(x.id)), ...b] };
  return withNursery(NID, { ...st, vouchers: mix(st.vouchers, o.vouchers), incomes: mix(st.incomes, o.incomes), months: { ...st.months, ...o.months } }, fn);
}
async function rsPick(y) {
  RS_Y = y; if (rsLoaded(y)) return render();
  const nid = NID; render();
  try { const data = await store.fetchYear(y); if (nid !== NID || RS_Y !== y) return; RS_OLD = { nid, y, data }; render() }
  catch (e) { console.error(e); if (nid === NID && RS_Y === y) { RS_Y = CY; render() } toast(`${y} 年的資料沒有讀到，請確認網路後再選一次。`) }
}
// 1 月改去年的預算（12/30）：今年的預算已經換上時，只寫 contractY[去年]；還沒換上時，設定裡的就是去年的，照原本的地方存
const prevItems = y => { const B = yearBud(y); return [...new Set([...(B.ord || wbItems(y)), ...Object.keys(B.items).filter(k => +B.items[k]), ...Object.keys(B.ub).filter(k => +B.ub[k])])] };
function savePrevBudget(y, v) {          // v：{ p, b, a, items, ub, pb, cb }
  if (budYear() > y) return store.setSettings({ contractY: { ...(N.contractY || {}), [y]: { ...((N.contractY || {})[y] || {}), ...v, ord: yearBud(y).ord || wbItems(y) } } });
  return store.setSettings({ budget: v.items, usedBefore: v.ub, wbBizTotal: v.b, wbPersonBudget: v.p, wbPersonUsedBefore: v.pb, admBudget: v.a, cusBudget: v.cb, contractY: contractKeep(y, { p: v.p, b: v.b, a: v.a }) });
}
// 契約金額、細項預算每年不同，設定只放最新一年的。新的一年第一次儲存預算時，把前一年的整份留在 contractY，前一年的報表才不會跟著變
const budYear = () => Math.max(RS_Y0, ...Object.keys(N.contractY || {}).map(Number));          // 設定裡現在的預算是哪一年的
const budNow = () => ({ p: +N.wbPersonBudget || 0, b: +N.wbBizTotal || 0, a: +N.admBudget || 0 });
const budSnap = () => ({ ...budNow(), items: { ...(N.budget || {}) }, ub: { ...(N.usedBefore || {}) }, pb: +N.wbPersonUsedBefore || 0, cb: { ...(N.cusBudget || {}) }, ord: wbItems(budYear()) });
function contractKeep(y, v) { const o = { ...(N.contractY || {}) }, by = budYear(); if (y > by) o[by] = budSnap(); o[y] = y >= by ? v : { ...(o[y] || {}), ...v }; return o }
function contractOf(y) { const by = budYear(); return y >= by ? { ...budNow(), stale: y > by } : (N.contractY || {})[y] || { p: 0, b: 0, a: 0 } }
// 刪掉或改名的項目，預算數字還留在資料庫（設定是合併寫入，刪不掉）。清單上的細項合計已經等於總額時，留下來的是多出來的，不算（12/30 公正匯出多兩欄）
function dropLeft(y, c) {
  const it = c.items || {}, ub = c.ub || {}, ok = new Set(c.ord || wbItems(y)); if (y >= budYear()) outNow().forEach(k => ok.add(k));
  if (!+c.b || [...ok].reduce((a, k) => a + (+it[k] || 0), 0) !== +c.b) return c;
  S().vouchers.forEach(v => { if (v.y === y && !v.deleted && v.src === WB && v.cat) ok.add(v.cat) });
  const keep = o => Object.fromEntries(Object.entries(o).filter(([k]) => ok.has(k))); return { ...c, items: keep(it), ub: keep(ub) };
}
const yearBud = y => { const c = dropLeft(y, y >= budYear() ? budSnap() : (N.contractY || {})[y] || {}); return { p: +c.p || 0, b: +c.b || 0, a: +c.a || 0, items: c.items || {}, ub: c.ub || {}, pb: +c.pb || 0, cb: c.cb || {}, ord: c.ord || null } };
const isKH = () => N.full.startsWith('高雄市');
const monthList = a => { const out = []; for (const m of a) { const l = out[out.length - 1]; if (l && l[1] === m - 1) l[1] = m; else out.push([m, m]) } return out.map(([x, y]) => x === y ? x : `${x}–${y}`).join('、') + ' 月' };
// 家長繳的兒童團體保險費：已經算在月費收入裡（月費頁的應收、Excel 的總計都有加）。月費頁有逐位的保險費；Excel 補登的月份只有月費總數，要另外填
function insIncome(y) {
  let sys = 0; const miss = [];
  for (let m = 1; m <= 12; m++) {
    const mode = monthMode(y, m); if (mode === 'future') continue;
    if (mode === 'manual') { const x = manualExtra(y, m); if (!x.sysFee) { if (x.feeXls) miss.push(m); continue } }
    const f = monthDoc(y, m).fees || {}; sys += monthKids(y, m).reduce((t, k) => t + (+(f[k.id] || {}).ins || 0), 0);
  }
  const rec = (N.insIn || {})[y], key = miss.join(','), ok = !!rec && rec.ms === key;
  return { sys, miss, key, rec, ready: !miss.length || ok, total: sys + (miss.length && ok ? +rec.a || 0 : 0) };
}
// 補助款實際入帳情形：名稱寫著別的年度（例如「114年第四期補助款」）的是前一年度的；隔年才入帳的本年度款也找得到
function fundNote(y, A, contract) {
  const yr = l => +((/(\d{3})\s*年/.exec(l) || [])[1]) || 0, adj = l => /差額|契變/.test(l), term = l => adj(l) ? '' : (/第\s*([一二三四])\s*期/.exec(l) || [])[1] || '';
  const subs = A.sub.filter(r => r.k === 'sub' && r.total), got = subs.reduce((a, r) => a + r.total, 0);
  const prior = subs.filter(r => yr(r.l) && yr(r.l) < y), own = subs.filter(r => !prior.includes(r));
  const later = y < CY ? annual(y + 1).sub.filter(r => r.k === 'sub' && r.total && yr(r.l) === y) : [];
  const name = l => term(l) ? `第${term(l)}期` : '補助款', left = contract - own.reduce((a, r) => a + r.total, 0) - later.reduce((a, r) => a + r.total, 0);
  const out = [got ? `本年度實際入帳 ${fmt(got)} 元${prior.length ? `，含${prior.map(r => `${yr(r.l) === y - 1 ? '前一年度' : yr(r.l) + '年度'}${name(r.l)} ${fmt(r.total)} 元`).join('、')}` : ''}` : '本年度補助款還沒有入帳紀錄'];
  if (later.length) out.push(`本年度${later.map(r => `${name(r.l)} ${fmt(r.total)} 元`).join('、')}於 ${y + 1} 年入帳`);
  if (contract && left > 0) {
    const all = [...own, ...later], no = ['一', '二', '三', '四'].filter(t => !all.some(r => term(r.l) === t));
    out.push(no.length && all.every(r => term(r.l) || adj(r.l)) ? `本年度${no.map(t => `第${t}期`).join('、')} ${fmt(left)} 元尚未撥付` : `本年度還有 ${fmt(left)} 元尚未撥付`);
  } else if (contract && left < 0) out.push(`本年度入帳比契約金額多 ${fmt(-left)} 元`);
  return out.join('；') + '。';
}
// 優化比算屬於本年度的（12/16 決定，和縣府的年度報告一樣）：第一期 4 月才請款，所以 1–3 月入帳的是前一年第四期，不列
// 1–12 月要寫滿四期：第四期隔年才入帳，有入帳用實際金額，還沒入帳先用最近一期的金額
function optOf(y, f, t, A) {
  const v = A.inc.find(r => r.k === 'opt').v, sum = (a, b) => v.slice(a - 1, b).reduce((x, n) => x + (n || 0), 0), got = v.slice(3).filter(Boolean);
  const o = { prev: f <= 3 ? sum(f, Math.min(t, 3)) : 0, q4: 0, est: false }, own = t > 3 ? sum(Math.max(f, 4), t) : 0;
  if (f === 1 && t === 12 && got.length < 4) {
    const next = y < CY ? annual(y + 1).inc.find(r => r.k === 'opt').v.slice(0, 3).reduce((x, n) => x + (n || 0), 0) : 0;
    if (next) o.q4 = next; else if (got.length && (y < CY || CM === 12)) { o.q4 = got[got.length - 1]; o.est = true }
  }
  return { ...o, total: own + o.q4 };
}
const optNote = o => [...(o.prev ? [`優化比不含 1–3 月入帳的 ${fmt(o.prev)} 元（前一年第四期）`] : []), ...(o.q4 ? [`優化比已加上本年第四期 ${fmt(o.q4)} 元${o.est ? '（還沒入帳，先用最近一期的金額，入帳後自動換成實際金額）' : '（隔年入帳）'}`] : [])].join('；');
function resultData(y) {
  const A = annual(y), c = contractOf(y), R = {}; for (const r of [...A.inc, ...A.groups.flatMap(g => g.rows)]) R[r.k] = r.total;
  const opt = optOf(y, 1, 12, A), optGot = R.opt; R.opt = opt.total;
  const contract = c.p + c.b + c.a, inc = contract + R.fee + R.opt + R.q, ins = insIncome(y), qOut = R.qHR + R.qBiz;
  const exp = [['委辦費 人事費用', c.p], ['營運收入支應 人事費用', R.opHR + R.opBonus], ['委辦費 業務費用', c.b], ['營運收入支應 業務費用', R.opBiz], ['餐點費用支出', R.opMeal], ...passRows(R.opIns, qOut, true), ['行政管理費', c.a]];
  const left = inc - exp.reduce((a, x) => a + x[1], 0); exp.push([`${y}年盈餘`, left]);
  const expTotal = exp.reduce((a, x) => a + x[1], 0);
  // 另一條路核對：年度經費報表的年盈餘，扣掉實際入帳的補助款、加回委辦和行管費的實際支出，優化比換成屬於本年度的，應該等於這裡的盈餘
  const other = A.sub.filter(r => r.k === 'other').reduce((a, r) => a + r.total, 0), subIn = A.sub.reduce((a, r) => a + r.total, 0);
  const left2 = A.lossTotal - optGot + R.opt - subIn + A.wb[0].total + A.wb[1].total + A.adm.total;
  const warn = [], diff = (t, a, b) => warn.push({ pass: 1, t: `${t}：收 ${fmt(a)} 元，付 ${fmt(b)} 元，差 ${fmt(Math.abs(a - b))} 元（${a > b ? '收的比付的多' : '付的比收的多'}）` });
  if (!c.p || !c.b || !c.a) warn.push({ t: `${y} 年的契約金額還沒填完：${[['委辦人事費', c.p], ['委辦業務費', c.b], ['行管費', c.a]].filter(x => !x[1]).map(x => x[0]).join('、')}`, bud: y === CY });
  else if (c.stale) warn.push({ t: `契約金額還是前一年的，請先把「設定預算」改成 ${y} 年的金額`, bud: true });
  if (Math.round(inc) !== Math.round(expTotal)) warn.push({ t: `收入總計 ${fmt(inc)} 元和支出總計 ${fmt(expTotal)} 元不相等，差 ${fmt(Math.abs(inc - expTotal))} 元，請先不要使用這張表，截圖給管理者` });
  else if (Math.round(left) !== Math.round(left2)) warn.push({ t: `盈餘和年度經費報表核對不起來，差 ${fmt(Math.abs(left - left2))} 元，請先不要使用這張表，截圖給管理者` });
  if (ins.ready && Math.round(ins.total) !== Math.round(R.opIns)) diff('兒童團體保險', ins.total, R.opIns);
  if (Math.round(R.q) !== Math.round(qOut)) diff('提升托育品質', R.q, qOut);
  const out = [...(other ? [`其他收入 ${fmt(other)} 元`] : []), ...A.cus.filter(r => r.total || r.incTotal).map(r => r.t)];
  if (out.length) warn.push({ t: `這張表沒有列入：${out.join('、')}` });
  return {
    y, ins, warn, insOut: R.opIns, q: R.q, qOut,
    title: `${N.full}${y}年度收支表`,
    inc: [[isKH() ? '市府補助款' : '縣府補助款', contract], ['月費收入', R.fee], ['優化比收入', R.opt], ['提升托育品質獎勵計畫', R.q]], incTotal: inc, exp, expTotal,
    notes: [fundNote(y, A, contract), '兒童團體保險費、提升托育品質獎勵計畫為代收代辦，收支相同。'],
  };
}
// 實際盈餘（12/17 決定）：收入用當年實際入帳的補助款、優化比，支出用實際花掉的金額；盈餘和年度經費報表的「年盈餘」相同
function realData(y) {
  const A = annual(y), G = resultData(y), R = {}; for (const r of [...A.inc, ...A.groups.flatMap(g => g.rows)]) R[r.k] = r.total;
  const sub = A.sub.filter(r => r.k === 'sub').reduce((a, r) => a + r.total, 0), other = A.sub.filter(r => r.k === 'other').reduce((a, r) => a + r.total, 0), c = contractOf(y);
  const inc = [[G.inc[0][0], sub], ['月費收入', R.fee], ['優化比收入', R.opt], ['提升托育品質獎勵計畫', R.q], ...(other ? [['其他收入', other]] : [])], incTotal = inc.reduce((a, x) => a + x[1], 0);
  const exp = [['委辦費 人事費用', A.wb[0].total], ['營運收入支應 人事費用', R.opHR + R.opBonus], ['委辦費 業務費用', A.wb[1].total], ['營運收入支應 業務費用', R.opBiz], ['餐點費用支出', R.opMeal], ...passRows(R.opIns, G.qOut, true), ['行政管理費', A.adm.total]];
  const left = incTotal - exp.reduce((a, x) => a + x[1], 0); exp.push([`${y}年實際盈餘`, left]);
  const warn = G.warn.filter(w => w.pass), cus = A.cus.filter(r => r.total || r.incTotal).map(r => r.t), early = optOf(y, 1, 12, A).prev;
  if (Math.round(left) !== Math.round(A.lossTotal)) warn.push({ t: `盈餘和年度經費報表差 ${fmt(Math.abs(left - A.lossTotal))} 元，請先不要使用這張表，截圖給管理者` });
  if (cus.length) warn.push({ t: `這張表沒有列入：${cus.join('、')}` });
  const gov = G.exp[G.exp.length - 1][1], d = [[G.inc[0][0], sub - G.inc[0][1]], ['優化比', R.opt - G.inc[2][1]], ['其他收入', other], ['委辦費和行管費沒用完（或超出）', c.p + c.b + c.a - A.wb[0].total - A.wb[1].total - A.adm.total]].filter(x => Math.round(x[1]));
  return {
    ...G, warn, title: `${N.full}${y}年度實際收支表`, inc, incTotal, exp, expTotal: exp.reduce((a, x) => a + x[1], 0),
    notes: [`補助款、優化比為 ${y} 年 1–12 月實際入帳金額，月費為應收金額，支出為實際支出金額。`, fundNote(y, A, c.p + c.b + c.a), ...(early ? [`優化比含 1–3 月入帳的前一年第四期 ${fmt(early)} 元。`] : [])],
    cmp: `給${G.inc[0][0].slice(0, 2)}的盈餘是 ${fmt(gov)} 元，${Math.round(left - gov) ? `實際盈餘${left > gov ? '多' : '少'} ${fmt(Math.abs(left - gov))} 元：${d.map(([k, v]) => `${k} ${v > 0 ? '+' : '−'}${fmt(Math.abs(v))}`).join('、')}` : '和實際盈餘相同'}。`,
  };
}
const rsData = y => rsReal() ? realData(y) : resultData(y);
const rsRows = D => [...D.inc.map(([t, a], i) => ({ s: '收入', n: i ? 0 : D.inc.length + 1, t, a })), { s: '收入', t: '收入總計', a: D.incTotal, sum: 1 }, ...D.exp.map(([t, a], i) => ({ s: '支出', n: i ? 0 : D.exp.length + 1, t, a })), { s: '支出', t: '支出總計', a: D.expTotal, sum: 1 }];
// 成果報告的期間表（Hedy 12/16 給的報告格式）：收入、經費支出兩張表，不列補助款、總計、盈餘；委辦費寫這段期間實際支出
function periodData(y, f, t) {
  const A = annual(y), R = {}, sum = r => r.v.slice(f - 1, t).reduce((a, v) => a + (v || 0), 0);
  for (const r of [...A.inc, ...A.groups.flatMap(g => g.rows), ...A.wb, A.adm]) R[r.k] = sum(r);
  const opt = optOf(y, f, t, A); R.opt = opt.total;
  const qOut = R.qHR + R.qBiz, other = A.sub.filter(r => r.k === 'other').reduce((a, r) => a + sum(r), 0), T = `${y}年度${perT(f, t)}`;
  const inc = [['月費收入', R.fee], ['優化比收入', R.opt], ...(R.q ? [['提升托育品質獎勵計畫', R.q]] : [])];
  const exp = [['委辦費 人事費用', R.wbHR], ['營運收入支應 人事費用', R.opHR + R.opBonus], ['委辦費 業務費用', R.wbBiz], ['營運收入支應 業務費用', R.opBiz], ['餐點費用支出', R.opMeal], ...passRows(R.opIns, qOut)];          // 行政管理費是代收代辦，付款時間不一定，不列（12/16 決定）
  // 沒有任何支出的月份：多半是系統啟用前、還沒補登
  const none = []; for (let m = f; m <= t; m++) if (monthMode(y, m) !== 'future' && !A.expRows.some(r => r.v[m - 1])) none.push(m);
  const out = [...(other ? [`其他收入 ${fmt(other)} 元`] : []), ...A.cus.filter(r => sum(r) || r.inc.slice(f - 1, t).some(Boolean)).map(r => r.t)], warn = [];
  if (none.length) warn.push({ t: `${monthList(none)}沒有支出資料。如果是系統啟用前的月份，請先按上方的「從 Excel 補登」` });
  if (out.length) warn.push({ t: `這兩張表沒有列入：${out.join('、')}` });
  const total = A.expRows.reduce((a, r) => a + sum(r), 0), add = exp.reduce((a, x) => a + x[1], 0) + R.adm;
  if (Math.round(total) !== Math.round(add)) warn.push({ t: `支出合計和年度經費報表差 ${fmt(Math.abs(total - add))} 元，請先不要使用，截圖給管理者` });
  return { y, f, t, R, opt, total, qOut, warn, parts: [{ title: `${T}收入`, rows: inc }, { title: `${T}經費支出`, head: ['經費來源', '經費金額'], rows: exp }] };
}
const won = n => `${n < 0 ? '-' : ''}$${fmt(Math.abs(n))} 元`;
function perClipHTML(D) {
  const f = "font-family:'標楷體','DFKai-SB',serif;color:#000000", td = (x, al, w) => `<td width="${w}" style="width:${w * .75}pt;border:1px solid #000000;padding:4pt 10pt;vertical-align:middle;"><p align="${al}" style="margin-top:0cm;margin-bottom:0.01pt;line-height:normal;text-align:${al};font-size:14pt;${f}">${x}</p></td>`;
  return D.parts.map((p, i) => `<p style="margin:${i ? 18 : 0}pt 0 8pt;font-size:16pt;${f}">${esc(p.title)}</p><table border="1" cellspacing="0" cellpadding="0" width="605" style="width:454pt;border-collapse:collapse;border:1px solid #000000"><tbody>${p.head ? `<tr>${td(p.head[0], 'center', 320)}${td(p.head[1], 'center', 285)}</tr>` : ''}${p.rows.map(([t, a]) => `<tr>${td(esc(t), 'center', 320)}${td(won(a), 'right', 285)}</tr>`).join('')}</tbody></table>`).join('');
}
const perText = D => D.parts.map(p => [p.title, ...(p.head ? [p.head.join('\t')] : []), ...p.rows.map(([t, a]) => `${t}\t${won(a)}`)].join('\r\n')).join('\r\n\r\n');
/* 那段期間的經費明細 Excel。期間裡有從 Excel 補登的月份時，系統只有每月合計、沒有逐張明細，請使用者附原本的 Excel */
const perManual = (y, f, t) => { const a = []; for (let m = f; m <= Math.min(t, manualUntil(y)); m++) a.push(m); return a };
async function rsXlsx() {
  if (!rsLoaded(RS_Y)) return toast('資料還在讀取，請稍等一下。');
  try {
    const { writeXlsx } = await import('./xlsx.js'), y = RS_Y, f = RS_F, t = RS_T;
    // 每月報表的盈餘是實際入帳的，給縣府的附件不放（12/17 決定）
    const sheets = rsWith(y, () => rsReal() ? [annualSheet(annual(y)), hrSheet(y), bizSheet(y)] : rsAll() ? [hrSheet(y), bizSheet(y)] : [hrSheet(y, f, t), bizSheet(y, f, t)]);
    if (download(`${N.short}經費明細-${y}年${rsReal() ? '' : perT()}.xlsx`, writeXlsx(sheets), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')) toast('已下載經費明細 Excel。');
  } catch (e) { console.error(e); toast('下載沒有成功，請再試一次。') }
}
// 貼到 Word 用：格式全部寫在每一格裡，Word 才留得住
function rsClipHTML(D) {
  const f = "font-family:'標楷體','DFKai-SB',serif;color:#000000", td = (w, al, x, o = '') => `<td width="${w}"${o} style="width:${w * .75}pt;border:1px solid #000000;padding:3pt 6pt;vertical-align:middle;${x}"><p align="${al}" style="margin-top:0cm;margin-bottom:0.01pt;line-height:normal;text-align:${al};font-size:12pt;${f}">`;
  const b = (r, x) => r.sum ? `<b>${x}</b>` : x, bg = r => r.sum ? 'background:#F2F2F2;' : '', bgA = r => r.sum ? ' bgcolor="#F2F2F2"' : '';
  return `<p align="center" style="margin:0 0 6pt;text-align:center;font-size:16pt;${f}"><b>${esc(D.title)}</b></p><table border="1" cellspacing="0" cellpadding="0" width="605" style="width:454pt;border-collapse:collapse;border:1px solid #000000"><tbody><tr>${['類別', '項目', '金額（元）'].map((h, i) => `${td([90, 345, 170][i], 'center', 'background:#F2F2F2;', ' bgcolor="#F2F2F2"')}<b>${h}</b></p></td>`).join('')}</tr>${rsRows(D).map(r => `<tr>${r.n ? `${td(90, 'center', '', ` rowspan="${r.n}"`)}${r.s}</p></td>` : ''}${td(345, 'left', bg(r), bgA(r))}${b(r, esc(r.t))}</p></td>${td(170, 'right', bg(r), bgA(r))}${b(r, fmt(r.a))}</p></td></tr>`).join('')}</tbody></table>${D.notes.map((n, i) => `<p style="margin:${i ? 0 : 4}pt 0 0;font-size:10pt;${f}">${esc(n)}</p>`).join('')}`;
}
const rsText = D => [D.title, '類別\t項目\t金額（元）', ...rsRows(D).map(r => `${r.s}\t${r.t}\t${fmt(r.a)}`), ...D.notes].join('\r\n');
async function rsCopy() {
  if (!rsLoaded(RS_Y)) return toast('資料還在讀取，請稍等一下。');
  const full = rsFull(), D = rsWith(RS_Y, () => full ? rsData(RS_Y) : periodData(RS_Y, RS_F, RS_T)), html = full ? rsClipHTML(D) : perClipHTML(D), text = full ? rsText(D) : perText(D); let ok = false;
  try { await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]); ok = true } catch (e) { }
  if (!ok) {          // 不支援新寫法的瀏覽器：用複製事件把格式放進去
    const h = e => { e.preventDefault(); e.clipboardData.setData('text/html', html); e.clipboardData.setData('text/plain', text); ok = true };
    document.addEventListener('copy', h); try { ok = document.execCommand('copy') && ok } catch (e) { ok = false } document.removeEventListener('copy', h);
  }
  toast(ok ? '表格已複製。到 Word 按「貼上」（Ctrl+V）就可以。' : '這個瀏覽器不能複製表格，請改按「下載 Word 檔」。');
}
async function rsDocx() {
  if (!rsLoaded(RS_Y)) return toast('資料還在讀取，請稍等一下。');
  try {
    const { writeDocx } = await import('./xlsx.js');
    if (!rsFull()) {
      const P = rsWith(RS_Y, () => periodData(RS_Y, RS_F, RS_T));
      if (download(`${N.short}${P.y}年${perT()}成果報告收支表.docx`, writeDocx({ parts: P.parts.map(x => ({ ...x, rows: x.rows.map(([t, a]) => [t, won(a)]) })) }), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')) toast('已下載 Word 檔。');
      return;
    }
    const D = rsWith(RS_Y, () => rsData(RS_Y));
    if (download(`${N.short}${D.y}年度${rsReal() ? '實際' : '成果報告'}收支表.docx`, writeDocx({ title: D.title, head: ['類別', '項目', '金額（元）'], widths: [1300, 5200, 2572], rows: rsRows(D).map(r => ({ group: r.s, first: !!r.n, label: r.t, value: fmt(r.a), sum: !!r.sum })), notes: D.notes }), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')) toast('已下載 Word 檔。');
  } catch (e) { console.error(e); toast('下載沒有成功，請再試一次。') }
}
function resultSection() {
  if (RS_N !== NID) { RS_N = NID; RS_Y = CY; RS_F = 1; RS_T = 12; RS_FULL = true; RS_REAL = false }          // 管理者換一間公托時，回到今年
  const ys = rsYears(), y = RS_Y, cur = `${RS_F}-${RS_T}`, pers = rsPers(), opt = (v, n) => `<option value="${v}" ${v === n ? 'selected' : ''}>${v} 月</option>`, ms = Array.from({ length: 12 }, (_, i) => i + 1);
  const head = `<h2>成果報告與核銷報表<small>選月份，收支表、支出摘要、經費明細一次產出</small></h2>
   <div class="card rspick">
    <div class="seg" role="group" aria-label="繳交期間">${pers.map(p => `<button type="button" class="btn" data-rsper="${p}" aria-pressed="${p === cur}">${p === cur ? '✓ ' : ''}${p.replace('-', '–')} 月</button>`).join('')}</div>
    <div class="rsrange">${ys.length > 1 ? `<label>年度<select id="rsYear">${ys.map(v => `<option value="${v}" ${v === y ? 'selected' : ''}>民國 ${v} 年</option>`).join('')}</select></label>` : ''}<label>從<select id="rsF">${ms.map(m => opt(m, RS_F)).join('')}</select></label><label>到<select id="rsT">${ms.map(m => opt(m, RS_T)).join('')}</select></label>
    ${!pers.includes(cur) ? `<button type="button" class="btn" id="rsKeep">把 ${cur.replace('-', '–')} 月存成常用</button>` : cur !== '1-12' ? '<button type="button" class="btn" id="rsDrop">從常用移除</button>' : ''}</div>
    ${rsAll() ? `<div class="rskind"><span class="hint" ${'style="font-size:15px"'}>收入和盈餘怎麼算</span><div class="seg" role="group" aria-label="收入和盈餘怎麼算">${[[0, `給${isKH() ? '市府' : '縣府'}（年度經費）`], [1, '實際盈餘（實際入帳）']].map(([v, n]) => `<button type="button" class="btn" data-rsreal="${v}" aria-pressed="${!!v === RS_REAL}">${!!v === RS_REAL ? '✓ ' : ''}${n}</button>`).join('')}</div></div>` : ''}
   </div>`;
  if (!rsLoaded(y)) return `${head}<div class="card"><p class="hint">正在讀取 ${y} 年的資料…</p></div>`;
  return head + rsWith(y, () => rsBody(y));
}
function rsBody(y) {
  const all = rsAll(), full = rsFull(), real = rsReal(), gov = isKH() ? '市府' : '縣府', P = periodData(y, RS_F, RS_T), D = all ? rsData(y) : null, I = D && D.ins, small = 'style="font-size:15px"';
  // 1–12 月才比對代收代辦（期間內收和付常不同月）
  const warn = full ? D.warn : [...P.warn, ...(D ? D.warn.filter(w => w.pass) : [])], man = perManual(y, RS_F, RS_T), late = y === CY && RS_T >= CM;
  const okLine = !D ? [] : [...(I.ready && (I.total || D.insOut) && Math.round(I.total) === Math.round(D.insOut) ? [`兒童團體保險收付都是 ${fmt(D.insOut)} 元`] : []), ...((D.q || D.qOut) && Math.round(D.q) === Math.round(D.qOut) ? [`提升托育品質收付都是 ${fmt(D.qOut)} 元`] : [])];
  const sheet = full ? `<div class="rstitle">${esc(D.title)}</div>
    <table class="rstable"><thead><tr><th>類別</th><th>項目</th><th>金額（元）</th></tr></thead><tbody>${rsRows(D).map(r => `<tr${r.sum ? ' class="sum"' : ''}>${r.n ? `<th rowspan="${r.n}" scope="rowgroup">${r.s}</th>` : ''}<td>${r.t.split(' ').map(x => `<span>${esc(x)}</span>`).join(' ')}</td><td class="num">${fmt(r.a)}</td></tr>`).join('')}</tbody></table>
    ${D.notes.map(n => `<p class="rsnote">${esc(n)}</p>`).join('')}`
    : P.parts.map(p => `<div class="rstitle left">${esc(p.title)}</div><table class="rstable pair">${p.head ? `<thead><tr>${p.head.map(h => `<th>${h}</th>`).join('')}</tr></thead>` : ''}<tbody>${p.rows.map(([t, a]) => `<tr><td>${t.split(' ').map(x => `<span>${esc(x)}</span>`).join(' ')}</td><td class="num">${won(a)}</td></tr>`).join('')}</tbody></table>`).join('');
  return `
   ${warn.length ? `<div class="rswarn" role="status"><b>使用前請先確認</b><ul>${warn.map(w => `<li>${esc(w.t)}${w.bud ? ' <button type="button" class="btn" data-gobud="1">設定預算</button>' : ''}</li>`).join('')}</ul></div>` : ''}
   <h3 class="rsh">1. 收支表<small>${real ? '自己看的，不是給' + gov + '的' : '貼到成果報告'}</small></h3>
   ${all && !real ? `<label class="check" style="font-weight:400"><input type="checkbox" id="rsFull" ${full ? 'checked' : ''}> 列出補助款、總計和盈餘（補助款用年度契約金額）</label>` : ''}
   <div class="card rscard">${sheet}</div>
   <div class="actions start"><button type="button" class="btn primary" id="rsCopy">複製表格（貼到 Word）</button><button type="button" class="btn" id="rsDocx">下載 Word 檔</button></div>
   ${real ? `<p class="hint" ${small}>${D.cmp}</p>` : ''}
   ${!real && optNote(P.opt) ? `<p class="hint" ${small}>${optNote(P.opt)}。</p>` : ''}
   ${!full && P.R.adm ? `<p class="hint" ${small}>行政管理費 ${fmt(P.R.adm)} 元是代收代辦，沒有列在這張表。</p>` : ''}
   ${okLine.length ? `<p class="hint" ${small}>已核對：${okLine.join('；')}。</p>` : ''}
   ${late ? `<p class="hint" ${small}>目前算到 ${CM} 月，${CM} 月的帳全部做完前金額還會變動。</p>` : ''}
   ${I && I.miss.length ? `<div class="card" style="gap:8px"><div class="title">${I.ready ? '補登月份的兒童團體保險費' : '請填補登月份的兒童團體保險費'}</div>
    <p class="hint" ${small}>${monthList(I.miss)}的月費是從 Excel 補登的，只有總數。請看原本「收費」工作表的「保險費」欄，填這幾個月家長繳的合計，系統才能比對收付。這個金額已經算在月費收入裡，不會重複加。${I.rec && !I.ready ? `補登的月份有變動，請重新確認（原本填 ${fmt(I.rec.a)} 元）。` : ''}</p>
    <div class="actions start" style="align-items:end"><label>家長繳的合計（元）<input type="number" inputmode="numeric" id="rsIns" min="0" value="${I.rec ? +I.rec.a || 0 : ''}"></label><button type="button" class="btn" id="saveRsIns">儲存</button></div></div>` : ''}
   ${real ? `<h3 class="rsh">2. 年度經費明細<small>含每月報表</small></h3>
   <div class="actions start"><button type="button" class="btn" id="rsXlsx">下載 ${y} 年經費明細（Excel）</button></div>` : `<h3 class="rsh">2. 經費支出摘要<small>原本的核銷報表</small></h3>
   <div class="card rscard"><table class="rstable pair"><tbody>${govRows(y, RS_F, RS_T).map(([a, b]) => `<tr><td>${esc(a)}</td><td class="num long">${b}</td></tr>`).join('')}</tbody></table></div>
   <div class="actions start"><button type="button" class="btn" id="govReport">列印支出摘要</button></div>
   <h3 class="rsh">3. 經費明細<small>附件</small></h3>
   ${!all && man.length ? `<p class="hint" ${small}>${monthList(man)}是從 Excel 補登的，系統只有每月合計。這段期間的經費明細請附原本的 Excel。</p>` : `${man.length ? `<p class="hint" ${small}>${monthList(man)}是從 Excel 補登的，明細裡只有每月合計一列。</p>` : ''}<div class="actions start"><button type="button" class="btn" id="rsXlsx">下載 ${curT()} 經費明細（Excel）</button></div>`}`}`;
}
const curT = () => perT().replace('-', '–').replace('月', ' 月');
function report() {
  const A = annual(CY), mu = manualUntil(CY);
  const wbB = +N.wbBizTotal || 0, wbU = wbBizUsed();
  const inc = S().incomes.filter(x => x.y === CY).sort((a, b) => a.m - b.m), pinc = prevOn() ? S().incomes.filter(x => x.y === CY - 1).sort((a, b) => a.m - b.m) : [];
  $('#headExtra').innerHTML = `<div class="actions"><button type="button" class="btn" id="toResult">成果報告與核銷報表</button></div>`;
  $('#view').innerHTML = `
  <div class="tally"><span>年收入<b>${fmt(A.incTotal)}</b></span><span>年支出<b>${fmt(A.expTotal)}</b></span><span class="${A.lossTotal < 0 ? 'bad' : ''}">年盈餘<b>${fmt(A.lossTotal)}</b></span></div>
  <section><h2>年度經費報表<small>民國 ${CY} 年，依憑證月份歸月</small></h2>
   <div class="actions start"><button type="button" class="btn primary" id="printYear">列印（A4 橫式）</button><button type="button" class="btn" id="exportYear">匯出 Excel</button></div>
   <div class="tablewrap anwrap">${annualHTML(A)}</div>
   <div class="card" style="gap:8px">
    <div class="title">系統啟用前的月份</div>
    <p class="hint" style="font-size:15px">${mu ? `1–${mu} 月用從 Excel 補登的數字，再加上補登之後才在系統新增的憑證和撥款收入；${mu < 12 ? `${mu + 1} 月起用系統裡的資料。` : ''}` : '還沒補登。系統啟用前的月份，可以從原本的 Excel（每月報表）匯入。'}</p>${addedNote(CY)}
    <div class="actions start"><button type="button" class="btn" id="importYear">從 Excel 補登</button>${mu ? '<button type="button" class="btn" id="manEdit">修改補登金額</button>' : ''}${mu ? `<label class="check" style="font-weight:400">補登到<select id="muSel" style="width:auto;min-height:44px">${Array.from({ length: 13 }, (_, i) => `<option value="${i}" ${i === mu ? 'selected' : ''}>${i ? i + ' 月' : '不使用補登'}</option>`).join('')}</select></label>` : ''}</div>
   </div>
  </section>
  ${prevOn() ? prevSection() : ''}
  <section id="rsSec">${resultSection()}</section>
  <section><h2>委辦費使用情形</h2><div class="card">${bar('委辦人事費', wbPersonUsed(), +N.wbPersonBudget || 0)}${bar('委辦業務費', wbU, wbB)}${+N.admBudget ? bar(`${CY}年度行管費`, A.adm.total, +N.admBudget) : ''}</div></section>
  <section><h2>撥款收入<small>優化比、提升托育品質、縣府補助款，到帳那個月輸入</small></h2>
   <div class="list">${inc.map(incRow).join('') || `<div class="row"><div class="main meta">${mu ? `${mu + 1} 月起還沒有撥款收入。` : '今年還沒有撥款收入。'}</div></div>`}</div>
   ${pinc.length ? `<details class="card pickbox"><summary>去年（${CY - 1} 年）記的撥款（${pinc.length} 筆）</summary><div class="list">${pinc.map(incRow).join('')}</div></details>` : ''}
   <div class="actions start"><button type="button" class="btn" id="addIncome">＋ 新增撥款收入</button></div>
  </section>
  <section id="budSec"><h2>委辦費預算與挪用<small>各項預算、挪用額度都在這裡改</small></h2>
  ${(() => { const low = lowItems(); return low.length ? `<section><h2 style="font-size:16px">不夠用的項目<small>按「補足」從還有餘額的項目挪過去</small></h2><div class="list">${low.map(k => { const r = wbLeft(k); return `<div class="row"><div class="main"><div class="title">${esc(k)}</div><div class="meta"><span class="${r < 0 ? 'when-warn' : ''}">${r < 0 ? `超支 ${fmt(-r)} 元` : `只剩 ${fmt(r)} 元`}</span></div></div><button type="button" class="edit" data-move="${esc(k)}">補足</button></div>` }).join('')}</div></section>` : '' })()}
  <details class="card pickbox" ${lowItems().length || wbMoves().length ? 'open' : ''}><summary>委辦業務費細項（${wbItems().length} 項）</summary>
  ${mu ? `<p class="hint" style="font-size:14px">1–${mu} 月是補登的總數，沒有分細項；細項的「已用」要在下方「設定預算」的「啟用前已用」填各項目 1–${mu} 月用掉的金額。</p>` : ''}
  <div class="tablewrap"><table class="wbtable"><thead><tr><th>項目</th><th class="num">預算</th><th class="num">已用</th><th class="num">剩餘</th><th style="min-width:120px">使用率</th></tr></thead>
  <tbody>${wbItems().map(k => { const u = wbUsed(k), b = +(N.budget || {})[k] || 0, p = pct(u, b), cls = p >= 100 ? 'bad' : p >= 90 ? 'warn' : ''; return `<tr><td>${k}</td><td class="num">${fmt(b)}</td><td class="num">${fmt(u)}</td><td class="num ${b - u < 0 ? 'neg' : ''}">${fmt(b - u)}</td><td><div class="kpibar ${cls}"><i style="width:${Math.min(p, 100)}%"></i></div><span class="meta" style="margin:0">${b ? p + '%' : '—'}</span></td></tr>` }).join('')}</tbody></table></div>
  ${wbMoves().length ? `<div style="font-weight:700">挪用紀錄</div><div class="list">${wbMoves().slice().reverse().map(x => `<div class="row"><div class="main"><div class="title">${esc(x.from)} → ${esc(x.to)}</div><div class="meta"><span>${esc(x.date)}</span>${x.auto ? '<span>建立憑證時自動挪用</span>' : ''}</div></div><span class="amount">${fmt(x.amount)}</span><button type="button" class="edit" data-unmove="${esc(x.id)}">還原</button></div>`).join('')}</div>` : ''}
  <div class="actions start"><button type="button" class="btn primary" data-move="">挪用預算</button><button type="button" class="btn" data-gobud="1">設定預算</button></div></details>
  ${budgetEditor()}
  </section>`;
}
const incPeriods = y => [`${y - 1}年第四期補助款`, '第一期補助款', '第二期補助款', '第三期補助款', '第四期補助款'];
const incRow = x => `<div class="row"><div class="main"><div class="title">${x.m} 月・${esc(x.source === '縣府補助款' && x.label ? x.label : x.source)}</div>${x.note ? `<div class="meta">${esc(x.note)}</div>` : ''}</div><span class="amount">${fmt(x.amount)}</span><button type="button" class="edit" data-delincome="${x.id}">刪除</button></div>`;
// 1 月限定：去年的帳要改，從這裡進去（12/30）
function prevSection() {
  const y = CY - 1, A = annual(y), mu = manualUntil(y), B = yearBud(y), sum = Object.values(B.items).reduce((a, v) => a + (+v || 0), 0);
  return `<section id="prevSec"><h2>去年（${y} 年）的帳<small>1 月還可以改，2 月起收起來</small></h2>
   <div class="tally" style="margin-bottom:8px"><span>${y} 年收入<b>${fmt(A.incTotal)}</b></span><span>${y} 年支出<b>${fmt(A.expTotal)}</b></span><span class="${A.lossTotal < 0 ? 'bad' : ''}">${y} 年盈餘<b>${fmt(A.lossTotal)}</b></span></div>
   <div class="card" style="gap:8px">
    ${sum && B.b && sum !== B.b ? `<p class="status warn">${y} 年委辦業務費細項合計 ${fmt(sum)}，和總額 ${fmt(B.b)} 不一樣，請按「修改 ${y} 年預算」檢查。</p>` : ''}
    ${addedNote(y)}
    <div class="actions start">${mu ? `<button type="button" class="btn" id="manEditPrev">修改 ${y} 年補登金額</button>` : ''}<button type="button" class="btn" id="budPrev">修改 ${y} 年預算</button></div>
   </div></section>`;
}
// 補登月份另外加了哪些：列給使用者核對
/* 修改補登金額：只改那個月的數字，不動補登時間，補登後在系統新增的憑證照樣會加 */
const ME_ROWS = [...AN_INC, ...AN_GROUPS.flatMap(g => g.rows.map(([k, t]) => [k, t === '兒童團體保險' ? t : `${g.key === 'op' ? '營運收入支應' : '提升托育品質'}-${t}`])), ['wbHR', '委辦費-人事'], ['wbBiz', '委辦費-業務'], ['adm', '行管費']].map(([k, t]) => [k, t === '提升托育品質' ? '提升托育品質（收入）' : t]);
let ME_M = 0, ME_Y = CY;          // ME_Y：正在改哪一年的（1 月可以改去年）
function meRows(m) {
  const x = manualExtra(ME_Y, m), rows = (monthDoc(ME_Y, m).manual || {}).rows || [], sumK = k => rows.filter(r => r.k === k).reduce((a, r) => a + (+r.a || 0), 0);
  const ls = [...new Set(rows.filter(r => r.l).map(r => r.k + '|' + r.l))].map(id => { const [k, ...l] = id.split('|'), lb = l.join('|'); return { k, l: lb, t: k === 'cusIn' ? `${lb}（收入）` : lb, a: rows.filter(r => r.k === k && r.l === lb).reduce((a, r) => a + (+r.a || 0), 0) } });
  const std = ME_ROWS.map(([k, t]) => ({ k, t, a: k === 'fee' && x.sysFee ? x.feeSys : sumK(k) }));
  return { x, list: [...std.slice(0, 3), ...ls.filter(r => r.k === 'sub'), ...std.slice(3), ...ls.filter(r => r.k !== 'sub')] };
}
function meBody(m) {
  const { x, list } = meRows(m);
  return `<p class="hint" style="font-size:15px">只改打錯的那一格，其他不用動。儲存後年度報表、成果報告會一起更新。</p>
   ${x.sysFee && x.feeXls ? `<p class="status">這個月印過收據，月費目前用月費頁的應收 ${fmt(x.feeSys)}，Excel 補登的是 ${fmt(x.feeXls)}。改這裡的月費，就會照你填的。</p>` : ''}
   ${x.feeFix && x.feeSys ? `<label class="check" style="font-weight:400"><input type="checkbox" id="meAuto"> 月費改回用月費頁的應收 ${fmt(x.feeSys)}</label>` : ''}
   <div class="two">${list.map((r, i) => `<label>${esc(r.t)}<input type="number" inputmode="numeric" data-me="${i}" value="${r.a || ''}" placeholder="0"></label>`).join('')}</div>`;
}
function openManEdit(y = CY) {
  const mu = manualUntil(y); if (!mu) return;
  if (ME_Y !== y) ME_M = 0; ME_Y = y;
  ME_M = ME_M >= 1 && ME_M <= mu ? ME_M : mu;
  ask(y < CY ? `修改 ${y} 年（去年）補登金額` : '修改補登金額', `<label>月份<select id="meM">${Array.from({ length: mu }, (_, i) => `<option value="${i + 1}" ${i + 1 === ME_M ? 'selected' : ''}>${i + 1} 月</option>`).join('')}</select></label><div id="meBox" style="display:flex;flex-direction:column;gap:10px">${meBody(ME_M)}</div>`, () => {
    const m = ME_M, { x, list } = meRows(m), man = monthDoc(y, m).manual || {}, ch = [];
    let feeFix = !!man.feeFix, rows = (man.rows || []).slice();
    list.forEach((r, i) => {
      const v = Math.round(+$(`[data-me="${i}"]`).value || 0); if (v === Math.round(r.a)) return;
      ch.push(`${r.t} ${fmt(r.a)} → ${fmt(v)}`);
      rows = rows.filter(o => !(o.k === r.k && (o.l || '') === (r.l || ''))); if (v) rows.push({ k: r.k, ...(r.l ? { l: r.l } : {}), a: v });
      if (r.k === 'fee') feeFix = true;
    });
    const auto = $('#meAuto') && $('#meAuto').checked; if (auto) feeFix = false;
    if (!ch.length && !auto) { toast('金額沒有改變。'); return false }
    const old = { rows: man.rows || [], feeFix: !!man.feeFix }, put = o => store.set('months', ymKey(y, m), { y, m, manual: { rows: o.rows, at: man.at ?? Date.now(), feeFix: o.feeFix } }).catch(fail());
    put({ rows, feeFix }); toast(`已修改 ${y < CY ? `${y} 年 ` : ''}${m} 月：${ch.join('、') || '月費改回用月費頁的應收'}。`, () => { put(old); toast('已復原') });
  }, '儲存');
}
function addedNote(y) {
  const mu = manualUntil(y), out = [];
  for (let m = 1; m <= mu; m++) {
    const x = manualExtra(y, m), parts = [];
    if (x.sysFee) parts.push(x.feeXls ? `月費 ${fmt(x.r.fee)}（用月費頁的應收${x.feeXls !== x.r.fee ? `，Excel 是 ${fmt(x.feeXls)}` : ''}）` : `月費 ${fmt(x.r.fee)}（Excel 沒有，用系統的）`);
    if (x.feePart && !x.feeFix) parts.push(`月費 ${fmt(x.feeXls)}（照 Excel；月費頁只有 ${fmt(x.feeSys)}，可能只填了幾位，沒有採用）`);
    if (x.feeFix) parts.push(`月費 ${fmt(x.feeXls)}（手動改的${x.feeSys && x.feeSys !== x.feeXls ? `，月費頁的應收是 ${fmt(x.feeSys)}` : ''}）`);
    if (x.sysPay) parts.push('人事費（Excel 沒有，用系統的）');
    if (x.vs.length) parts.push(`憑證 ${x.vs.length} 張共 ${fmt(x.vs.reduce((a, v) => a + (+v.amount || 0), 0))}`);
    if (x.inc.length) parts.push(`撥款收入 ${fmt(x.inc.reduce((a, v) => a + (+v.amount || 0), 0))}`);
    const far = x.sysFee && x.feeXls && Math.abs(x.feeSys - x.feeXls) >= 10000;          // 差到一個孩子的月費：月費頁可能只填了幾位，或有重複的
    if (parts.length) out.push(`<li>${m} 月：${parts.join('、')}${far ? `<br><b class="when-warn">月費頁和 Excel 差 ${fmt(Math.abs(x.feeSys - x.feeXls))} 元，請確認哪個才對。Excel 才對的話，按「修改補登金額」把月費改成正確的。</b>` : ''}</li>`);
  }
  return out.length ? `<p class="hint" style="font-size:15px;margin-bottom:0">補登月份另外加上或改過的：</p><ul class="hint" style="font-size:15px;margin:0;padding-left:1.4em">${out.join('')}</ul>` : '';
}
function vou() {
  const { y, m } = SEL_M.vou;
  const list = vouchersOf(y, m).sort((a, b) => a.no.localeCompare(b.no));
  const pr = printableOf(y, m), unp = pr.filter(v => !v.printed);
  const d = monthDoc(y, m), pay = d.payroll || [];
  $('#headExtra').innerHTML = monthNav('vou');
  $('#view').innerHTML = `
  <div class="tally"><span class="${unp.length ? 'warn' : ''}">還沒印<b>${unp.length}</b></span><span>一般紙／色紙<b>${unp.filter(isWB).length} / ${unp.filter(v => !isWB(v)).length}</b></span><span>下一個編號<b>${nextNo(y, m).slice(-2)}</b></span></div>
  ${d.vUsedTo ? `<p class="hint" style="font-size:15px">這個月手寫的憑證已經用到 ${pre(y, m)}${String(d.vUsedTo).padStart(2, '0')}，系統從下一號開始。</p>` : ''}
  <div class="actions start"><button type="button" class="btn primary" id="printV" ${pr.length ? '' : 'aria-disabled="true"'}>列印憑證</button><button type="button" class="btn" id="exportBiz">匯出 ${y} 年業務費明細（Excel）</button><button type="button" class="btn" id="vStart">設定起始編號</button></div>
  <p class="hint">還沒印的會先勾好；印過的要補印，再自己勾起來。一頁印一張，先印委辦費（一般紙），再印其他經費來源（色紙）。01 到 ${String(N.reserved).padStart(2, '0')} 保留給${esc(N.firstItem)}和薪資。</p>
  ${pay.length ? `<details class="card pickbox"><summary>人事費（01–${String(pay.length + 1).padStart(2, '0')}，清冊另外製作）</summary><div class="list">
    <div class="row"><div class="main"><div class="title"><span class="amount">${pre(y, m)}01</span>　${esc(N.firstItem)}</div><div class="meta">${pill('委辦費-業務費')}</div></div><span class="amount">${fmt(d.supervisor ?? N.supervisor)}</span></div>
    ${pay.map((r, i) => `<div class="row"><div class="main"><div class="title"><span class="amount">${pre(y, m)}${String(i + 2).padStart(2, '0')}</span>　${esc(r.name)} ${y}年${m}月薪資</div><div class="meta">${pill(paySrc(r))}${r.split ? `<span>拆單：總額 ${fmt(r.amount)}，營運那份在薪資(2)</span>` : ''}</div></div><span class="amount">${fmt(payAmt(r))}</span></div>`).join('')}</div></details>` : ''}
  ${list.length ? `<div class="list">${list.map(v => `<div class="row"><div class="main"><div class="title"><span class="amount">${esc(v.no)}</span>　${esc(v.desc)}</div>
    <div class="meta">${pill(v.src)}<span>受款人：${esc(v.kind === 'inv' ? payeeLabel(v) : v.payee)}</span>${v.kind === 'inv' || rcvKind(v) ? `${v.printed ? `<span class="pill p-done">已印 ${esc(v.printedAt)}</span>` : '<span class="pill p-todo">還沒印</span>'}${rcvKind(v) ? '<span class="pill p-rcv">附領據</span>' : ''}<span>${isWB(v) ? '一般紙' : '色紙'}</span>` : '<span>另外製作</span>'}${v.note ? `<span>備註：${esc(v.note.length > 24 ? v.note.slice(0, 24) + '…' : v.note)}</span>` : ''}${v.printed && v.notePrinted != null && v.notePrinted !== (v.note || '') ? '<span class="when-warn">印後改過備註，要重印紙本才會更新</span>' : ''}${v.printed && v.amountPrinted != null && v.amountPrinted !== v.amount ? `<span class="when-warn">印後改過金額（紙本是 ${fmt(v.amountPrinted)}）</span>` : ''}</div></div>
    <span class="amount">${fmt(v.amount)}</span><div class="acts">${v.kind === 'inv' ? `<button type="button" class="edit" data-vinv="${esc(v.no)}">修改</button>` : ''}${v.kind === 'inv' || rcvKind(v) ? printBtn(v) : ''}<button type="button" class="edit" data-vnote="${esc(v.no)}">備註</button><button type="button" class="edit" data-cancelv="${esc(v.no)}">取消</button></div></div>`).join('')}</div>` : '<div class="empty">這個月還沒有憑證。到「發票」勾選發票，就能合併成憑證。</div>'}`;
}
const pettyPicked = () => sortPetty(pettyOpen()).filter(x => !cashOff.has(x.id));
const nextSettleN = () => Math.max(0, ...S().settlements.filter(s => s.y === CY && s.m === CM).map(s => +s.n || 0)) + 1;
function cash() {
  const po = sortPetty(pettyOpen()), pt = po.reduce((a, x) => a + amt(x), 0);
  const pk = po.filter(x => !cashOff.has(x.id)), pkt = pk.reduce((a, x) => a + amt(x), 0), allOn = pk.length === po.length;
  $('#headExtra').innerHTML = `<div class="chips" role="group" aria-label="切換">${[['list', '代墊結報清單'], ['food', '食材費統計']].map(([k, t]) => `<button type="button" class="chip" aria-pressed="${cashTab === k}" data-cash="${k}">${t}</button>`).join('')}</div>`;
  if (cashTab === 'food') {
    const { y, m } = SEL_M.food;
    const f = invoices().filter(x => x.cat === '幼兒食材' && x.y === y && x.m === m).sort((a, b) => a.d - b.d);
    $('#view').innerHTML = `${monthNav('food')}<p class="hint">新增發票時選「幼兒食材」並填寫買了哪些食材，就會自動列在這裡（依發票日期，可看最近三個月）。</p>
    <div class="list">${f.map(x => `<div class="row"><div class="main"><div class="title">${x.m}/${x.d} 幼兒食材</div><div class="meta">${esc(x.food)}</div></div><span class="amount">${fmt(amt(x))}</span></div>`).join('') || '<div class="row"><div class="main meta">這個月沒有食材發票。</div></div>'}
    <div class="row"><div class="main"><div class="title">合計</div></div><span class="amount">${fmt(f.reduce((a, x) => a + amt(x), 0))}</span></div></div>
    <div class="actions start"><button type="button" class="btn" id="printFood" ${f.length ? '' : 'aria-disabled="true"'}>列印食材費統計</button></div>`;
    return;
  }
  const done = S().settlements.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
  $('#view').innerHTML = `
  <div class="tally"><span>本期合計<b>${fmt(pt)}</b></span><span>代墊金<b>${fmt(N.petty)}</b></span><span class="${N.petty - pt < 5000 ? 'bad' : ''}">餘額<b>${fmt(N.petty - pt)}</b></span></div>
  <section><h2>本期<small>${po.length} 張，主任代墊的發票、生日禮金和考核獎金</small></h2>
  <p class="hint">照憑證編號排列，會計可以拿著憑證依序對帳；還沒做憑證的排在最後。預設全部勾選；這次先不結算的，把勾勾拿掉，會留到下一次。</p>
  ${po.length ? `<div class="actions start" style="align-items:center"><button type="button" class="btn" id="cashAll">${allOn ? '全部不選' : '全部勾選'}</button><span class="meta" style="margin:0">已勾選 ${pk.length} 張，共 ${fmt(pkt)} 元</span></div>
  <div class="list">${po.map(x => `<div class="row"><button type="button" class="tick" role="checkbox" aria-checked="${!cashOff.has(x.id)}" data-cashsel="${x.id}" aria-label="結算 ${esc(x.desc)}"><i>✓</i>結算</button><div class="main"><div class="title">${esc(x.cat)}${x.cat === '幼兒食材' ? '' : '：' + esc(x.desc)}</div><div class="meta"><span>${x.m}/${x.d}</span>${x.qty > 1 ? `<span>${x.qty} × ${fmt(x.price)}</span>` : ''}${x.voucher ? `<span class="pill p-done">${esc(x.voucher)}</span>` : '<span class="pill p-todo">還沒做憑證</span>'}</div></div><span class="amount">${fmt(amt(x))}</span></div>`).join('')}</div>
   <div class="actions start"><button type="button" class="btn primary" id="settle" ${pk.length ? '' : 'aria-disabled="true"'}>${allOn ? '結算到今天' : `結算勾選的 ${pk.length} 張`}</button><button type="button" class="btn" id="printCash">預覽結報清單</button></div>` : '<div class="empty">本期還沒有主任代墊的發票。</div>'}
  </section>
  <section><h2>已結算</h2>
   ${done.length ? `<div class="list">${done.map(s => `<div class="row"><div class="main"><div class="title">${s.m} 月第 ${s.n} 次結算・${esc(s.date)}</div><div class="meta">${s.rows.length} 張發票</div></div><span class="amount">${fmt(s.total)}</span><div class="acts"><button type="button" class="edit" data-printset="${s.id}">列印</button><button type="button" class="edit" data-unsettle="${s.id}">退回</button></div></div>`).join('')}</div><p class="hint" style="font-size:15px">結算後才發現問題：按「退回」，這次的發票會回到本期，改好再重新結算。</p>` : '<div class="empty">還沒有結算紀錄。</div>'}
  </section>`;
}
function staff() {
  const { y, m } = SEL_M.staff, d = monthDoc(y, m), rows = payrollRows(y, m), saved = !!d.payroll;
  const remain = (+N.wbPersonBudget || 0) - wbPersonUsed();
  const hr = vouchersOf(y, m).filter(v => v.kind === 'hr');
  $('#headExtra').innerHTML = monthNav('staff');
  $('#view').innerHTML = `${rcvTodoBox(y, m)}
  <div class="card">${bar('委辦人事費', wbPersonUsed(), +N.wbPersonBudget || 0)}${N.wbPersonBudget && remain < rows.filter(r => r.src === '委辦費-人事費').reduce((a, r) => a + (+r.amount || 0), 0) ? `<p class="hint" style="font-size:15px">委辦人事費不夠這個月的薪資：選一位按「拆單」，在 ① 填委辦費付多少，② 營運收入支應-人事費會自動算出（總額減委辦）。</p>` : ''}</div>
  ${!(N.staff || []).length ? '<div class="empty">還沒有員工名單，請先到「設定 → 員工名單」填寫。</div>' : `
  <p class="hint">薪資清冊另外製作，這裡填每位員工的<b>薪資總額</b>，改完按「儲存本月人事費」。委辦人事費不夠時按「拆單」，填委辦費付多少，其餘自動算成營運收入支應。編號前面都是 ${pre(y, m)}。${saved ? '' : '<b>這個月還沒儲存。</b>'}</p>
  <div class="list paylist">
   <div class="row"><div class="main"><div class="title"><span class="amount">01</span>　${esc(N.pi || '（請到設定填計畫主持人）')}</div><div class="meta">${esc(N.firstItem)}・${pill('委辦費-業務費')}</div></div>
    <label class="payamt">金額<input type="number" inputmode="numeric" id="supAmt" value="${d.supervisor ?? N.supervisor}"></label></div>
   ${rows.map((r, i) => { const pv = payView(y, m, r), v2 = split2Of(y, m, r.name); return `<div class="row payrow"><div class="main"><div class="title"><span class="amount">${String(i + 2).padStart(2, '0')}</span>　${esc(r.name)}</div>
    <select data-psrc="${i}" aria-label="${esc(r.name)} 經費來源" ${pv.split ? 'hidden' : ''}><option ${r.src === '委辦費-人事費' ? 'selected' : ''}>委辦費-人事費</option><option ${r.src === '營運收入支應-人事費' ? 'selected' : ''}>營運收入支應-人事費</option></select><span class="meta" data-splitlab="${i}" ${pv.split ? '' : 'hidden'}>委辦＋營運收入支應（拆單）</span></div>
    <label class="payamt">薪資總額<input type="number" inputmode="numeric" value="${pv.total}" data-pamt="${i}"></label><button type="button" class="edit" data-split="${i}" aria-pressed="${pv.split}">${pv.split ? '取消拆單' : '拆單'}</button>
    <div class="splitbox" data-splitbox="${i}" ${pv.split ? '' : 'hidden'}>
     <label class="payamt">① 委辦費-人事費付<input type="number" inputmode="numeric" value="${pv.split ? pv.wb : ''}" data-pwb="${i}"></label>
     <div class="payamt">② 營運收入支應-人事費付（自動）<b data-pop="${i}">${pv.split ? fmt(pv.total - pv.wb) : '—'}</b></div>
     ${v2 ? `<div class="meta" style="flex-basis:100%">營運那份的憑證：${esc(v2.no)}</div>` : ''}
    </div></div>` }).join('')}
  </div>
  ${rows.length + 1 > N.reserved ? `<p class="err">員工人數超過保留的編號（${N.reserved} 個），請到設定調整。</p>` : ''}
  ${(() => { const bs = bdayStaff(m), miss = bdayMissing(y, m); if (!bs.length) return ''; return (miss.length ? `<div class="status info" style="margin-top:8px">本月生日：${miss.map(esc).join('、')}。按「儲存本月人事費」時會一起建立生日禮金憑證（每張 ${fmt(bdayAmt())} 元）。</div>` : `<p class="hint" style="font-size:15px">本月生日禮金已建立：${bs.map(esc).join('、')}。</p>`) })()}
  <div class="actions start"><button type="button" class="btn primary" id="savePay">儲存本月人事費</button><button type="button" class="btn" id="exportStaff">匯出 ${y} 年人事費明細（Excel）</button>${bdayMissing(y, m).length ? `<button type="button" class="btn" id="bdayMake">只建立生日禮金</button>` : ''}</div>`}
  ${m === 12 && (N.staff || []).length ? `<section><h2>${y}年度年終獎金<small>每位員工填金額，按「建立年終獎金憑證」一次做好</small></h2>
   <div class="list paylist">${(N.staff || []).map((n, i) => { const v = bonusOf(y, n), last = bonusOf(y - 1, n); return `<div class="row"><div class="main"><div class="title">${esc(n)}</div><div class="meta">${pill('營運收入支應-年終獎金')}${v ? `<span class="pill p-done">${esc(v.no)}</span>` : last ? `<span>去年 ${fmt(last.amount)}</span>` : ''}</div></div>${v ? `<span class="amount">${fmt(v.amount)}</span>` : `<label class="payamt">金額<input type="number" inputmode="numeric" data-bonus="${i}" value="${esc(bonusDraft[n] || '')}"></label>`}</div>` }).join('')}</div>
   <div class="actions start"><button type="button" class="btn primary" id="bonusMake" ${(N.staff || []).every(n => bonusOf(y, n)) ? 'aria-disabled="true"' : ''}>建立年終獎金憑證</button></div>
   <p class="hint" style="font-size:14px">金額空白或 0 的不會建立。已經建立的顯示憑證編號；要改金額，到下方按「取消」再重新填。</p></section>` : ''}
  ${(N.staff || []).length ? meritSection(y, m) : ''}
  <section><h2>其他人事支出<small>編號自動接在這個月最新一號之後</small></h2>
   <div class="actions start"><button type="button" class="btn" data-hr="bday">＋ 生日禮金</button><button type="button" class="btn" data-hr="sub">＋ 代班薪資</button><button type="button" class="btn" data-hr="bonus">＋ 年終獎金</button></div>
   ${hr.length ? `<div class="list">${hr.map(v => `<div class="row"><div class="main"><div class="title"><span class="amount">${esc(v.no)}</span>　${esc(v.desc)}</div><div class="meta">${pill(v.src)}<span>${esc(v.payee)}</span>${rcvPill(v)}</div></div><span class="amount">${fmt(v.amount)}</span><div class="acts">${rcvKind(v) ? printBtn(v) : ''}<button type="button" class="edit" data-cancelv="${esc(v.no)}">取消</button></div></div>`).join('')}</div><p class="hint" style="font-size:14px">生日禮金、考核獎金按「列印＋領據」，先填領款收據（地址、身分證可以留空給本人手寫），再印粘存單和下面的領款收據。</p>` : ''}
  </section>`;
}
function trash() {
  const dk = S().kids.filter(k => k.deleted);
  const di = S().invoices.filter(x => x.deleted), dv = S().vouchers.filter(v => v.deleted && !v.purged);
  const left = t => Math.max(0, 30 - Math.floor((Date.now() - t) / 864e5));
  $('#view').innerHTML = `<p class="hint">刪除的發票、幼兒和取消的憑證會在這裡放 30 天，任何一台裝置都能救回來；滿 30 天自動清除（憑證編號仍然保留，不會再用到）。</p>
  <section><h2>發票<small>${di.length} 張</small></h2>${di.length ? `<div class="list">${di.map(x => `<div class="row"><div class="main"><div class="title">${esc(x.cat)}：${esc(x.desc)}</div><div class="meta"><span>${x.m}/${x.d}</span><span>還剩 ${left(x.deletedAt)} 天</span></div></div><span class="amount">${fmt(amt(x))}</span><button type="button" class="edit" data-restorei="${x.id}">救回</button></div>`).join('')}</div>` : '<div class="empty">垃圾桶是空的。</div>'}</section>
  ${dk.length ? `<section><h2>幼兒<small>${dk.length} 位</small></h2><div class="list">${dk.map(k => `<div class="row"><div class="main"><div class="title">${k.seat}. ${esc(k.name)}</div><div class="meta"><span>還剩 ${left(k.deletedAt)} 天</span></div></div><button type="button" class="edit" data-restorek="${k.id}">救回</button></div>`).join('')}</div></section>` : ''}
  <section><h2>取消的憑證<small>${dv.length} 張</small></h2>${dv.length ? `<div class="list">${dv.map(v => `<div class="row"><div class="main"><div class="title">${esc(v.no)}　${esc(v.desc)}</div><div class="meta"><span>還剩 ${left(v.deletedAt)} 天</span></div></div><span class="amount">${fmt(v.amount)}</span><div class="acts"><button type="button" class="edit" data-restorev="${esc(v.no)}">救回</button><button type="button" class="edit" data-purgev="${esc(v.no)}">永久刪除</button></div></div>`).join('')}</div><p class="hint" style="font-size:15px">取消的憑證編號不會再用到。要讓下一張新憑證沿用同一個編號，按「永久刪除」。</p>` : '<div class="empty">沒有取消的憑證。</div>'}</section>`;
}
function set() {
  $('#view').innerHTML = `
  <section><h2>新增發票的方式<small>只影響這台裝置，兩種方式存下來的資料完全一樣</small></h2>
   <div class="bigopts">
    <button type="button" class="bigopt" data-mode="normal" aria-pressed="${MODE === 'normal'}"><span>一般模式<br><small>一個畫面填完所有欄位，熟悉的人比較快。</small></span><span aria-hidden="true">${MODE === 'normal' ? '✓' : ''}</span></button>
    <button type="button" class="bigopt" data-mode="step" aria-pressed="${MODE === 'step'}"><span>一步一步模式<br><small>一次問一件事，每一步只按一個按鈕，字也比較大。</small></span><span aria-hidden="true">${MODE === 'step' ? '✓' : ''}</span></button>
   </div></section>
  <div class="status info">${ADMIN ? `管理者模式：目前在${esc(N.short)}公托，可以在上方切換。` : `目前登入：${esc(N.short)}公托${DEMO ? '（範例資料）' : ''}。只看得到、改得到${esc(N.short)}的資料。`}</div>
  <details class="card pickbox" ${!N.director ? 'open' : ''}><summary>公托資料</summary>
   <div class="two"><label>簡稱<input type="text" id="sShort" value="${esc(N.short)}"></label><label>憑證代字<input type="text" id="sCode" value="${esc(N.code)}" maxlength="2"></label></div>
   <label>全名（收據抬頭）<input type="text" id="sFull" value="${esc(N.full)}"></label>
   <div class="two"><label>統一編號<input type="text" id="sTax" inputmode="numeric" value="${esc(N.tax)}"></label><label>目前主任（預設代墊人）<input type="text" id="sDir" value="${esc(N.director)}"></label></div>
   <div class="two"><label>保留給人事的編號<input type="number" id="sRes" inputmode="numeric" value="${N.reserved}"></label><label>每月代墊金（元）<input type="number" id="sPetty" inputmode="numeric" value="${N.petty}"></label></div>
   <div class="two"><label>計畫主持人（01 號受款人）<input type="text" id="sPI" value="${esc(N.pi || '')}"></label><label>01 號：${esc(N.firstItem)}（每月）<input type="number" id="sSup" inputmode="numeric" value="${N.supervisor}"></label></div>
   <label>粘存單抬頭（辦理協會）<input type="text" id="sAssoc" value="${esc(N.assoc)}"></label>
   <div class="actions start"><button type="button" class="btn primary" id="saveBasic">儲存公托資料</button></div>
  </details>
  <details class="card pickbox" ${!(N.staff || []).length ? 'open' : ''}><summary>員工名單（${(N.staff || []).length} 位）</summary>
   <label>一行一位，順序就是薪資憑證的編號順序（第一位是 02）<textarea id="sStaff" style="min-height:160px">${esc((N.staff || []).join('\n'))}</textarea></label>
   <div class="actions start"><button type="button" class="btn primary" id="saveStaff">儲存員工名單</button></div>
   <div style="font-weight:700;margin-top:8px">生日月份（自動做生日禮金）</div>
   <p class="hint" style="font-size:14px">只記月份。到了那個月，按「人事費 → 儲存本月人事費」時會自動建立生日禮金憑證，首頁也會提醒。改了員工名單要先儲存名單，這裡才會出現新名字。</p>
   ${(N.staff || []).length ? `<div class="list">${(N.staff || []).map((n, i) => `<div class="row"><div class="main"><div class="title">${esc(n)}</div></div><select data-bday="${i}" aria-label="${esc(n)} 生日月份" style="width:auto;min-width:110px"><option value="">不發</option>${Array.from({ length: 12 }, (_, k) => `<option value="${k + 1}" ${bdayOf(n) === k + 1 ? 'selected' : ''}>${k + 1} 月</option>`).join('')}</select></div>`).join('')}</div>
   <div class="two"><label>生日禮金金額（元）<input type="number" inputmode="numeric" id="sBdayAmt" value="${bdayAmt()}"></label><div></div></div>
   <div class="actions start"><button type="button" class="btn primary" id="saveBday">儲存生日月份</button></div>` : '<div class="empty">先填好員工名單並儲存。</div>'}
  </details>
  <details class="card pickbox"><summary>講師費時薪</summary>
   <p class="hint" style="font-size:14px">發票類別選「${LECT_CAT}」、勾「這筆是講師費」時，依講師資格的時薪 × 時數算金額。改了只影響之後新增的講師費，已經記過的不會變。</p>
   <div class="three">${LECT_LV.map(o => `<label>${o.t}（元／小時）<input type="number" inputmode="numeric" min="1" data-lrate="${o.k}" value="${lectRate(o.k)}"></label>`).join('')}</div>
   <div class="actions start"><button type="button" class="btn primary" id="saveLect">儲存時薪</button></div>
  </details>
  <details class="card pickbox"><summary>收據</summary>
   <div class="two"><label>${CY} 年下一張收據從幾號開始<input type="number" id="sRcpt" inputmode="numeric" value="${rcptNext(CY)}"></label><label>收據日期預設每月幾號<input type="number" id="sRDay" inputmode="numeric" min="1" max="31" value="${+N.rcptDay || 15}"></label></div>
   <p class="hint" style="font-size:14px">印過收據後，號碼會自動接下去，每年 1 月從 001 號重新開始。收據日期遇週六、週日順延，每個月也可以在「月費」頁最上面改。</p>
   <div class="two"><label>優化比收據預設幾號（空白＝跟月費一樣）<input type="number" id="sRDayOpt" inputmode="numeric" min="1" max="31" value="${+N.rcptDayOpt || ''}"></label><label>契約價金收據預設幾號（空白＝跟月費一樣）<input type="number" id="sRDayCon" inputmode="numeric" min="1" max="31" value="${+N.rcptDayContract || ''}"></label></div>
   <label>領款收據「茲收到」後面的單位<input type="text" id="sRcvUnit" value="${esc(rcvUnitText())}"></label>
   <div class="two"><label>優化比收據繳款人<input type="text" id="sPayGov" value="${esc(N.payGov || '屏東縣政府')}"></label><label>契約價金收據繳款人<input type="text" id="sPayAssoc" value="${esc(N.payAssoc || '中華頭心手希望教育協會')}"></label></div>
   <div class="actions start"><button type="button" class="btn primary" id="saveRcpt">儲存</button></div>
  </details>
  <div class="card" style="gap:6px"><div class="title">委辦費預算</div><p class="hint" style="font-size:15px">預算和挪用都移到「報表」頁的「委辦費預算與挪用」，改金額、挪用額度都在那裡。</p><div class="actions start"><button type="button" class="btn" data-gobud="1">到報表改預算</button></div></div>
  <details class="card pickbox"><summary>類別清單（選了類別，經費來源就自動帶出）</summary>
   <p class="hint" style="font-size:14px">用不到的項目按 ✕ 刪除，再用下方「＋ 新增類別」加自己的名稱；只有 01 號（${esc(N.firstItem)}）不能刪。刪除不影響已經記過的發票和憑證。</p>
   ${catPlanNote()}
   ${cats().map(g => `<div><div class="meta" style="margin:0 0 4px">${pill(g.src)}</div><div class="chips">${g.items.length ? '' : '<span class="hint" style="font-size:14px">已經沒有項目，要用時再從下方新增。</span>'}${g.items.map(x => `<span class="chip"><span>${esc(x)}${g.src === WB && nextPlan().out.includes(x) ? `<small class="chipnext">${N.budNext.y}/1/1 移到營運收入支應</small>` : ''}</span>${!canDelCat(g.src, x) ? '' : `<button type="button" class="chipx" data-delsrc="${esc(g.src)}" data-delcat="${esc(x)}" aria-label="刪除 ${esc(x)}">✕</button>`}</span>`).join('')}</div></div>`).join('')}
   <div class="two"><label>新類別名稱<input type="text" id="sNewCat"></label><label>經費來源<select id="sNewSrc">${allSrcs().map(s => `<option>${esc(s)}</option>`).join('')}<option value="__new">＋ 新的經費來源…</option></select></label></div>
   <label id="sNewSrcWrap" hidden>新的經費來源名稱<input type="text" id="sNewSrcName" placeholder="例如：開辦費"></label>
   <p class="hint" style="font-size:14px">要記別的經費（例如開辦費），選「＋ 新的經費來源」，再填這筆經費底下的第一個類別。自己加的經費來源會列在年度經費報表下方，不算進每月損益。</p>
   <div class="actions start"><button type="button" class="btn" id="addCat">＋ 新增類別</button></div>
  </details>
  <details class="card pickbox"><summary>重要提醒的規則</summary>
   <p class="hint" style="font-size:15px">登入時會跳出重要提醒，勾選並按「已了解」後，下次登入不再跳出；每月 20 號以後第一次登入會再跳一次。提醒會一直顯示在頁面最上方（首頁完整列出，其他頁收成一行，點開才展開），處理好才消失。</p>
   <div class="actions start"><button type="button" class="btn" id="demoAlert">再看一次提醒</button></div>
  </details>
  <details class="card pickbox" id="bkCard" ${needAllBk() ? 'open' : ''}><summary>備份</summary>
   ${ADMIN ? `<div class="status ${needAllBk() ? '' : 'info'}">管理者：一次下載四間公托的每月報表（Excel，一間一張工作表）和備份（還原用）。${allBkDone() ? `這台裝置上次下載的是 ${String(allBkDone()).slice(0, -2)} 年 ${+String(allBkDone()).slice(-2)} 月的。` : '這台裝置還沒下載過。'}每月 25 號起會提醒。<br>「四間的月費」給協會出納用：一間一張工作表，1～12 月左右排開。</div>
   <div class="actions start"><button type="button" class="btn primary" id="backupAll">一次下載四間</button><button type="button" class="btn" id="feeAll">四間的月費（Excel）</button></div>` : ''}
   <p class="hint" style="font-size:15px">資料存在雲端，換手機或電腦都還在。建議每個月下載一份備份存到電腦。萬一資料被改錯，可以用備份檔還原。</p>
   <div class="actions start"><button type="button" class="btn" id="backup">下載備份</button><button type="button" class="btn" id="restore">從備份還原</button></div>
  </details>
  <div class="actions start"><button type="button" class="btn logout" id="logout">${DEMO ? '離開範例資料' : '登出這台裝置'}</button></div>
  <p class="ver">版本 ${VERSION}・遇到問題時，把畫面截圖傳給管理者，並告知這個版本號。</p>${COPYRIGHT}`;
}
// 使用說明：每個主題一張真實畫面＋步驟；各頁右上「？這頁怎麼用」直接跳到對應主題
const HELP = [
  { id: 'start', t: '第一次使用', shot: 'set', steps: ['到「更多 → 設定」，打開「公托資料」，填主任姓名和計畫主持人（01 號受款人），按「儲存公托資料」。', '打開「員工名單」，一行一位，順序就是薪資憑證的編號（第一位是 02）。', '到「報表」頁的「委辦費預算與挪用 → 設定預算」，依契約書填人事費、業務費總額和各細項。12 月可以在上方選明年先填好明年的預算，1/1 自動換上。要加新的細項，按「＋ 新增項目」填名稱和金額，類別會自動增加。116 年起沒有填金額的細項，儲存時會列出來問要不要改記「營運收入支應-業務費」；之後補上金額會自動移回來。', '到「月費」按「＋ 新增幼兒」，輸入座號、姓名和生日。'] },
  { id: 'add', t: '輸入發票', shot: 'dlginv', steps: ['拿到發票就按「＋ 新增發票」。', '代墊人預設是主任；付給廠商的選「付給廠商」並填廠商名稱。', '年、月已帶好，選日期、類別，填品名、數量和單價。經費來源會依類別自動帶出。', '講師費：類別選「專業提升研習費」，勾「這筆是講師費」，點選講師資格（公托員工、協會員工、外聘講師），填時數（0.5 小時為單位），金額自動算好，可以再改。合併成憑證後按「列印＋領據」給講師簽名。各資格的時薪在「設定 → 講師費時薪」改。', '不習慣一個畫面填很多欄位，可以在「本月」或「設定」改成一步一步模式。'] },
  { id: 'merge', t: '合併成憑證', shot: 'merge', steps: ['到「發票」，還沒做憑證的發票會照「類別＋付款對象」分組，同一組就能合成一張憑證。要印色紙的（營運收入支應、提升托育品質）排上面，委辦費（一般紙）排下面。', '按組名右邊的「全選這組」，或自己勾選要合併的幾張。', '按下方「合併成憑證」，編號、受款人、經費來源、用途說明、金額都會自動帶入。', '需要時可以改用途說明，或加一行備註（會印在簽章欄下方）。', '建立憑證需要網路，避免兩台裝置用到同一個編號。'] },
  { id: 'print', t: '列印憑證', shot: 'print', steps: ['到「更多 → 憑證與列印」，按「列印憑證」。', '還沒印的會先勾好；要補印的，在「要印哪幾張」清單自己勾起來。', '先印第 1 批委辦費（一般紙），再印第 2 批其他經費來源（色紙），畫面會說要放幾張色紙。', '可以左右滑動或按「上一張／下一張」看每一張。電腦和平板的預覽上方有「－ ＋」可以放大縮小，按「符合視窗」回到原本大小（手機不顯示，避免誤觸）。', '這個月有在系統之外先做過憑證（手寫、Excel）：按「設定起始編號」填已經用到第幾號，系統從下一號接著編。頁面右上角的「下一張憑證」隨時顯示下一張的編號。', '印出後才發現發票金額錯了：按那張憑證的「修改」，選要改的發票，改好後憑證金額、結報清單和年度報表會一起更新，編號不變。紙本手改就好，不一定要重印。', '憑證做好後還要補備註（例如「11/20 園務會議，誤餐費」）：按那張憑證的「備註」修改，不用取消重做。已經印過的，改了要重印才會出現在紙上，也可以直接手寫。', '按「匯出業務費明細（Excel）」，下載照協會格式的全年業務費經費明細：每張憑證一列，金額放在對應的欄（委辦業務費各細項、兒童團體保險、營運收入支應、餐點費、提升托育品質、行管費），上面有預算和黃色的剩餘。營運收入支應、餐點費這幾欄的預算系統沒有，匯出後自己填。'] },
  { id: 'cash', t: '零用金結算', shot: 'cash', steps: ['每月兩次，到「更多 → 零用金結算」。', '清單列主任代墊的發票，還有生日禮金、考核獎金（主任代墊），照憑證編號排列，會計可以拿著憑證依序對帳。', '預設全部勾選；這次只要結算其中幾張，把其他的勾勾拿掉，沒勾的會留到下一次。', '按「結算到今天」。還有發票沒做憑證、憑證沒印的，會先提醒你。', '結算過的清單在下方「已結算」，可以再列印；結算後才發現問題，按「退回」，發票回到本期改好再重新結算。'] },
  { id: 'staff', t: '人事費', shot: 'staff', steps: ['薪資清冊做好後，到「更多 → 人事費」。', '每位員工填這個月的「薪資總額」，經費來源預設委辦費-人事費。', '委辦人事費不夠時，按那位員工的「拆單」：下面會多兩行，① 填委辦費-人事費付多少，② 營運收入支應-人事費自動算（總額減委辦）。按「儲存本月人事費」時，營運那份會另外建一張「薪資(2)」憑證。', '按「儲存本月人事費」。員工的生日月份在「設定 → 員工名單」填好，生日那個月儲存人事費時會自動建立生日禮金（預設 500 元），首頁也會提醒。', '生日禮金、考核獎金和外聘督導費的憑證要附領款收據：建立後人事費頁最上面會列出「還沒填寫列印」的，按綠色的「列印＋領據」先填領款收據（日期、姓名、服務單位等；地址和身分證字號可以留空給領款人手寫，填了也不會存起來），印成上面粘存單、下面領款收據。', '考核獎金：打開「考核獎金（一次填所有員工）」，選期別，每位員工選等第（優等 5,000、甲等 3,000 會自動帶入，可改），按「建立考核獎金憑證」。', '12 月會多一區「年度年終獎金」，每位員工直接填金額，按「建立年終獎金憑證」一次做好。代班薪資和其他月份的生日禮金、年終獎金在下方「其他人事支出」新增。', '按「匯出人事費明細（Excel）」，下載照協會格式的全年人事費經費明細：每月薪資、薪資(2)、生日禮金、考核獎金、年終獎金每張一列，上面有委辦人事費預算、已用幾 %、剩餘。系統啟用前已用、從 Excel 補登的月份各一列合計（灰底）。看哪一年就匯出哪一年，要匯出去年的，先把月份切到去年。', '116 年起按「＋ 代班薪資」會記委辦費-業務費（項目「臨時/代理人員工資」），各間要在 116 年的預算裡加這一項；委辦業務費不夠時和其他業務費一樣自動挪用、拆單。115 年的照舊記人事費。'] },
  { id: 'fee', t: '月費與收據', shot: 'fee', steps: ['新增幼兒時填「入托日期」：下個月才入托的，這個月不會列進名單、不算月費，先列在下方「還沒入托」；月中入托的，上課天數自動從入托那天算到月底（日曆天，含週末、假日），要調整再填「上課天數」。', '新增錯或重複的幼兒，按「修改」再按「刪除」，30 天內可以在垃圾桶救回；印過收據的也能刪，那個號碼會作廢、不再使用，紙本請註明作廢；孩子畢業、離開請按「畢業／離開」。', '名單沿用上個月，月費和餐點費依上課天數和生日自動算。餐點費看孩子到當月 1 號滿幾個月：未滿 6 個月不收、未滿 1 歲 300 元、滿 1 歲 600 元。', '有延托、保險、退費的孩子，按「修改」填寫；退費填負數。延托日期、退費原因（選填）會印在家長簽收單的金額後面。備註會列在月費表下方，也會印在那位孩子的收據摘要裡；打錯了按那則備註的「修改」，收據已經印過的，改完要重印那一張。月費、餐點費預設系統算，要改金額就在「修改」裡的「月費」「餐點費」欄填數字，清空就回到系統算的。', '按「家長簽收單」印這個月給家長簽名的學費明細，一頁 10 位（2 欄 × 5 列）。按「匯出月費 Excel」下載全年的月費表：1～12 月左右排開，每個月有編碼（收據號碼）、座號、姓名、月費、餐費、保險費、延托費、退費、總計、合計和備註，每記一個月就多一個月。', '按「列印收據」，每位孩子一頁三聯。收據號碼在列印時確定，印過的不會再變；每年 1 月從 001 號重新開始。', '收據日期在頁面最上面，預設每月 15 號（遇週末順延），每個月可以自己改；預設幾號在「設定 → 收據」改，優化比、契約價金也可以設不同的預設日。', '每位孩子那一列都寫收據號碼和日期；只印一張就按那一列的「印這張」。', '要一次印好幾張，或改好幾張的日期：按「勾選多張（改日期／一起印）」，勾選後在畫面最下方按「列印勾選的」，或選日期按「套用日期」（只改勾選的，沒勾的維持原日期）。', '頁面下方「請款收據」：1、4、7、10 月會出現優化比（繳款人預設屏東縣政府；1 月是前一年第四期），1、2、7、10 月會出現契約價金（繳款人預設協會）。按「填寫」確認金額、貼上摘要，再按「列印」。其他要開的收據按「＋ 其他收據」。'] },
  { id: 'report', t: '報表', shot: 'report', steps: ['「年度經費報表」照每月報表的格式，自動算每月收入、支出、損益，和委辦費、行管費用了幾 %。', '優化比、提升托育品質、縣府補助款到帳時，按「＋ 新增撥款收入」；補助款要選期別（第一期、第二期⋯），每一期各一列。', '按「列印（A4 橫式）」印一頁；按「匯出 Excel」下載和原本格式一樣的 Excel（標楷體、顏色、公式），有三個分頁：每月報表、人事費明細、業務費明細。', '交成果報告、核銷資料時，按右上角「成果報告與核銷報表」，先選月份（例如 1–6 月），常交的期間可以「存成常用」。下面會一次產出三樣：收支表（按「複製表格」貼到 Word，或下載 Word 檔）、經費支出摘要（列印）、那段期間的經費明細 Excel。', '選 1–12 月時，收入和盈餘有兩種算法：「給縣府（年度經費）」的補助款用年度契約金額，優化比寫滿今年四期，附件不含每月報表；「實際盈餘（實際入帳）」用今年實際收到、實際花掉的金額，和年度經費報表的年盈餘相同，自己看的，下面會寫兩種差多少、差在哪裡。', '給縣府的優化比只算今年的：1–3 月入帳的是前一年第四期，不列。兒童團體保險、提升托育品質是代收代辦，在支出單獨列，不算進營運收入支應業務費用；選 1–12 月時會比對收付；從 Excel 補登的月份要另外填家長繳的保險費合計。', '委辦業務費有項目快用完或超支時，報表頁會列出「不夠用的項目」，按「補足」選要從哪一項轉出、金額，業務費總額不變；挪用紀錄可以還原。', '合併成憑證時委辦業務費不夠：只剩一個項目還有錢時，系統自動把那項的錢挪過來、不夠的部分拆給營運收入支應-業務費；每一項都沒錢時，整張改由營運收入支應付，同一個項目只有第一張會自動寫備註說明原因，發票照原本的類別記就好，不用另外新增類別；兩項以上各剩一點時，要自己挪錢或選拆單。', '系統啟用前的月份，按「從 Excel 補登」選原本的經費明細檔，核對數字後按「補登」。補登的金額打錯了，按「修改補登金額」選月份直接改，不用重新匯入。每年 1 月，報表頁會多「去年的帳」，還可以改去年的補登金額和預算；去年漏記的撥款，按「＋ 新增撥款收入」，月份選「去年 ○ 月」。補登之後才在系統新增的憑證、撥款收入會自動加上去；Excel 那個月沒有月費的，用系統算的月費。Excel 裡系統沒有固定位置的列（例如開辦費）可以勾選匯入成「其他經費來源」，列在報表最下方，連年度預算一起帶入；已經補登過的話，選「只加入勾選的其他經費來源」，原本的數字不會動。要交縣府時按「成果報告與核銷報表」。'] },
  { id: 'trash', t: '刪錯了怎麼辦', shot: 'trash', steps: ['刪除的發票、取消的憑證會在「更多 → 垃圾桶」放 30 天。', '按「救回」就回到原本的地方，任何一台裝置都能救。', '剛刪掉時，畫面下方的提示也有「復原」可以按。', '憑證做錯想沿用同一個編號：先取消憑證，再到垃圾桶按「永久刪除」，下一張新做的憑證就會用這個編號。'] },
  { id: 'backup', t: '備份與還原', shot: 'backup', steps: ['建議每個月到「更多 → 設定 → 備份」按「下載備份」，存到電腦。', '萬一資料被改錯，按「從備份還原」，選那個備份檔。', '還原前會先自動下載一份目前的資料，還原錯了還能再還原回來。', '備份之後才新增的資料不會被刪掉。', '管理者每月 25 號起會看到提醒，到「設定 → 備份」按「一次下載四間」，會下載四間的每月報表（Excel）和備份（還原用）兩個檔案。還原時選這個四間的備份檔也可以，會自動取出目前這間。', '協會出納要四間的月費：管理者到「設定 → 備份」按「四間的月費（Excel）」，或在月費頁按「管理者：四間月費 Excel」（匯出月費頁正在看的那一年）。一個檔案、一間一張工作表，1～12 月左右排開。'] },
  { id: 'install', t: '安裝成 App', steps: ['iPhone、iPad：用 Safari 開啟，按分享 →「加入主畫面」。', 'Android：用 Chrome 開啟，按右上選單 →「加到主畫面」或「安裝應用程式」。', '電腦（Windows、Mac、Chromebook）：用 Chrome 或 Edge 開啟，按網址列右邊的安裝圖示。', '從 LINE 點開的話，請先選「用預設瀏覽器開啟」，登入才會留下來。'] },
];
const HELP_OF = { home: 'add', inv: 'merge', fee: 'fee', report: 'report', vou: 'print', cash: 'cash', staff: 'staff', trash: 'trash', set: 'start' };
let helpTopic = '';
const COPYRIGHT = '<p class="copyright">© 2026 公托經費記帳・僅供四間公托內部使用</p>';
function help() {
  $('#view').innerHTML = `<nav class="card" aria-label="說明目錄"><div class="title">想知道哪一件事？</div><div class="chips">${HELP.map(h => `<button type="button" class="chip" data-helpto="${h.id}">${h.t}</button>`).join('')}</div></nav>
  ${HELP.map((h, i) => `<section class="card helpsec" id="h-${h.id}"><h2>${i + 1}. ${h.t}</h2>
    <div class="helpbody">${h.shot ? `<img class="helpshot" src="help/${h.shot}.webp" alt="${h.t}的畫面" loading="lazy" width="390" height="560">` : ''}
    <ol class="helpsteps">${h.steps.map(x => `<li>${esc(x)}</li>`).join('')}</ol></div></section>`).join('')}
  <p class="hint">說明裡的畫面都是範例資料，名字和金額都是虛構的。</p>
  <p class="ver">版本 ${VERSION}・遇到問題時，把畫面截圖傳給管理者，並告知這個版本號。</p>${COPYRIGHT}`;
  if (helpTopic) { const el = $('#h-' + helpTopic); helpTopic = ''; if (el) requestAnimationFrame(() => el.scrollIntoView({ block: 'start' })); }
}

/* ===== 紙本內容 ===== */
// 受款人：自己公托的人（主任代墊、員工名單上的老師）前面加「X公托」；計畫主持人和廠商照名稱；已經寫「X公托 姓名」的照寫的
const isPI = n => !!n && !!N.pi && N.pi.trim() === n.trim();
const ownName = n => !!n && !isPI(n) && [N.director, ...(N.staff || [])].some(x => x && x.trim() === n.trim());
const payeeOwn = v => !!v.own || ownName(v.payee) || (v.kind === 'inv' && (v.ids || []).some(id => S().invoices.find(x => x.id === id)?.payer === '主任'));
const nurseryPrefix = (n, own) => !n || /公托/.test(n) || !own ? n || '' : `${N.short}公托 ${n}`;
const payeeLabel = v => nurseryPrefix(v.payee, payeeOwn(v));
// 金額國字大寫：4000 → 肆仟、500 → 伍佰、10500 → 壹萬零伍佰
function cnMoney(n) {
  n = Math.round(Math.abs(+n || 0)); if (!n) return '零';
  const D = '零壹貳參肆伍陸柒捌玖', U = ['', '拾', '佰', '仟'];
  const sec = x => { let o = '', zero = false; for (let i = 3; i >= 0; i--) { const d = Math.floor(x / 10 ** i) % 10; if (d) { if (zero && o) o += '零'; o += D[d] + U[i]; zero = false } else zero = true } return o };
  const parts = [[Math.floor(n / 1e8), '億'], [Math.floor(n / 1e4) % 1e4, '萬'], [n % 1e4, '']];
  let o = '', gap = false;
  for (const [x, u] of parts) { if (x) { if (o && (gap || x < 1000)) o += '零'; o += sec(x) + u; gap = false } else if (o) gap = true }
  return o;
}
/* 領款收據（貼在粘存單虛線下面）：生日禮金、考核獎金、外聘督導費、講師費。
   地址、身分證字號只在列印前填在視窗裡，不會存起來；空白就印成讓領款人手寫的格子。 */
const rcvUnitText = () => N.rcvUnit || `${N.assoc}-${N.short}公托`;
function rcvDefault(v) {
  const k = rcvKind(v), today = new Date();
  const base = { kind: k, date: `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`, unit: rcvUnitText(), addr: '', idno: '' };
  if (k === 'bday') return { ...base, name: v.payee, who: '員工', reason: `${v.m}月生日禮金`, org: N.full, detail: `生日禮金 ${v.amount}元` };
  if (k === 'merit') return { ...base, name: v.payee, who: '', reason: `${v.meritPeriod || ''}考核獎金`, org: N.full, detail: `${v.meritPeriod || ''}考核結果為${v.meritGrade || '　　'}，獎勵新台幣${cnMoney(v.amount)}元整。` };
  const inv = (v.ids || []).map(id => S().invoices.find(x => x.id === id)).filter(Boolean).sort((a, b) => a.ym - b.ym || a.d - b.d);
  if (k === 'lect') {          // 服務單位依講師資格先帶好：公托員工＝本園公托全名、協會員工＝協會名稱、外聘講師留空（都可以改）
    const lv = ((inv.find(x => x.lect) || {}).lect || {}).lv;
    return { ...base, name: v.own ? '' : v.payee, who: '', reason: '講師費', org: lv === 'staff' ? N.full : lv === 'assoc' ? N.assoc : '',
      detail: inv.map(x => `${x.y}年${x.m}月${x.d}日 講師費 ${amt(x)}元`).join('\n') };
  }
  const nm = ((inv[0] || {}).desc || '').match(/^\s*(\S+?)\s*老師/);
  return { ...base, name: nm ? nm[1] : '', who: '', reason: '老師外聘督導費用', org: '', detail: inv.map(x => `${x.y}年${x.m}月${x.d}日 外聘督導費用 ${amt(x)}元`).join('\n') };
}
function rcvSlip(v, r) {
  const [Y, M, D] = (r.date || '').split('-').map(Number), blank = w => `<span class="rblank" style="min-width:${w}em"></span>`;
  const val = (t, w) => t ? esc(t) : blank(w);
  return `<div class="rcv"><h4 style="margin:10px 0 4px;letter-spacing:12px">領款收據</h4>
  <div style="text-align:right">${Y ? `${Y - 1911} 年 ${M} 月 ${D} 日` : '　　年　　月　　日'}</div>
  <p>茲收到${esc(r.unit)} 發給 ${r.who ? esc(r.who) + ' ' : ''}<u>&nbsp;${val(r.name, 5)}&nbsp;</u> ${esc(r.reason)}</p>
  <p>新臺幣 ${cnMoney(v.amount)} 元整</p><p style="padding-left:3em">此據。</p><p>領款人：</p>
  <div class="rlines"><div>姓名：${r.name ? esc(r.name) : '<span class="rblank" style="width:5cm"></span>'}<span style="margin-left:${r.name ? '5cm' : '0.3em'}">（簽章）</span></div><div>服務單位：${val(r.org, 16)}</div><div>戶籍地址：${val(r.addr, 22)}</div><div>身分證字號（或護照號碼）：${val(r.idno, 12)}</div><div>款項內容及計算說明：</div><div style="padding-left:2em;white-space:pre-wrap">${r.detail ? esc(r.detail) : blank(22)}</div></div></div>`;
}
function voucherSheet(v, rcv) {
  const s = String(Math.round(v.amount)).padStart(6, ' ').split('');
  if (rcv === undefined && rcvKind(v)) rcv = rcvDefault(v);
  // 生日禮金、考核獎金由主任代墊，受款人印主任
  const payee = v.kind === 'hr' && (isBdayV(v) || isMeritV(v)) ? nurseryPrefix(N.director || v.payee, true) : payeeLabel(v);
  return `<h3>${esc(N.assoc)}</h3><h4>支出憑證粘存單</h4>
  <div style="margin:0 0 6px">受款人：${esc(payee)}</div>
  <table><thead><tr><th rowspan="2">憑證編號</th><th rowspan="2">經費來源</th><th rowspan="2">用途說明</th><th colspan="6">金額</th></tr>
  <tr>${['十萬', '萬', '千', '百', '十', '元'].map(t => `<th class="dig">${t}</th>`).join('')}</tr></thead>
  <tbody><tr><td style="white-space:nowrap">${esc(v.no)}</td><td style="white-space:nowrap">${esc(v.src)}</td><td>${esc(N.short)}公托-${esc(v.desc)}</td>${s.map(c => `<td class="dig">${c.trim()}</td>`).join('')}</tr></tbody></table>
  <div class="sign"><span>經手人</span><span>計畫主持人</span><span>會計</span><span>出納</span><span>理事長</span></div>
  ${v.note ? `<div class="pnote">備註：${esc(v.note)}</div>` : ''}
  <div class="cut">憑　證　黏　貼　線</div>${rcv ? rcvSlip(v, rcv) : '<div class="glue">（以下貼發票）</div>'}`;
}
// 列印單張憑證：要附領據的先填領據資料（不會存起來）
function printVoucher(v) {
  const done = () => store.update('vouchers', v.no, { printed: true, printedAt: TODAY, amountPrinted: null, notePrinted: null }).catch(fail());
  if (!rcvKind(v)) return openPreview({ title: `支出憑證 ${v.no}`, pages: [voucherSheet(v)], onPrint: done });
  const r = rcvDefault(v), f = (id, label, val, ph = '', area) => `<label>${label}${area ? `<textarea id="${id}" rows="2" placeholder="${ph}">${esc(val)}</textarea>` : `<input type="text" id="${id}" value="${esc(val)}" placeholder="${ph}">`}</label>`;
  ask(`${v.no} 領款收據`, `<p class="hint" style="font-size:14px">這些資料只用來列印，<b>不會存起來</b>。空白的欄位會印成空格，讓領款人手寫。</p>
   <div class="two"><label>日期<input type="date" id="rvDate" value="${r.date}" max="9999-12-31"></label>${f('rvName', '領款人姓名', r.name)}</div>
   ${f('rvReason', `發給事由（印在「發給 ${r.name || '姓名'}」後面）`, r.reason)}
   ${f('rvOrg', '服務單位', r.org, '空白＝手寫')}
   ${f('rvAddr', '戶籍地址', '', '空白＝手寫')}
   ${f('rvId', '身分證字號（或護照號碼）', '', '空白＝手寫')}
   ${f('rvDetail', '款項內容及計算說明', r.detail, '', true)}`, () => {
    const g = id => $('#' + id).value.trim();
    const rr = { ...r, date: g('rvDate'), name: g('rvName'), reason: g('rvReason'), org: g('rvOrg'), addr: g('rvAddr'), idno: g('rvId'), detail: g('rvDetail') };
    setTimeout(() => openPreview({ title: `支出憑證＋領款收據 ${v.no}`, pages: [voucherSheet(v, rr)], onPrint: done }));
  }, '預覽列印');
}
/* 表格太長時自動分頁（Ken 12/15，公正 12 月結報清單超過一頁、下面被切掉）：
   在畫面外放一張和列印一樣大的 A4 量高度，一頁放到滿就換下一頁；每頁都有標題和表頭，續頁標「（續）」，
   合計和簽章只在最後一頁。firstCell：每頁第一列後面要加的合併格（結報清單的餘額）。多留 24px 給列印字型的差異 */
function tablePages({ top, thead, rows, foot, after = '', firstCell }) {
  const meas = document.createElement('div'); meas.className = 'a4'; meas.style.cssText = 'position:fixed;left:-10000px;top:0;transform:none;height:auto';
  document.body.appendChild(meas);
  const build = (pi, rs, last) => `${top(pi)}<table>${thead}<tbody>${rs.map((r, i) => i === 0 && firstCell ? r.replace(/<\/tr>$/, firstCell(pi, rs.length) + '</tr>') : r).join('')}${last ? foot : ''}</tbody></table>${last ? after : ''}`;
  const fits = h => { meas.innerHTML = h; return meas.offsetHeight <= 1123 - 24 };   // .a4 高 1123px（297mm）
  const pages = []; let i = 0, pi = 0;
  try {
    while (true) {
      if (fits(build(pi, rows.slice(i), true)) || rows.length - i <= 1) { pages.push(build(pi, rows.slice(i), true)); break }
      let k = 1; while (i + k < rows.length - 1 && fits(build(pi, rows.slice(i, i + k + 1), false))) k++;
      pages.push(build(pi, rows.slice(i, i + k), false)); i += k; pi++;
    }
  } finally { meas.remove() }
  return pages;
}
function cashSheet(rows, title, y, m) {
  const t = rows.reduce((a, x) => a + amt(x), 0), bal = N.petty - t;
  return tablePages({
    top: pi => `<h3>${esc(N.short)}公托${y}年 ${m}月業務費代墊金結報清單${pi ? '（續）' : ''}</h3><div style="text-align:center;margin:4px 0 10px">${esc(title)}</div>`,
    thead: '<thead><tr><th>月</th><th>日</th><th>內容</th><th>數量</th><th>單價</th><th>總價</th><th>餘額</th></tr></thead>',
    rows: rows.map(x => `<tr><td>${x.m}</td><td>${x.d}</td><td>${esc(x.cat)}${x.cat === '幼兒食材' ? '' : '：' + esc(x.desc)}</td><td>${x.qty > 1 ? x.qty : ''}</td><td>${x.qty > 1 ? fmt(x.price) : ''}</td><td style="text-align:right">${fmt(amt(x))}</td></tr>`),
    firstCell: (pi, n) => `<td rowspan="${n}" style="text-align:center">${pi ? '' : fmt(bal)}</td>`,
    foot: `<tr><td colspan="5" style="text-align:center;font-weight:700">合計</td><td style="text-align:right;font-weight:700">${fmt(t)}</td><td></td></tr>`,
    after: '<div style="margin-top:16px;line-height:2.4">製表：<br>經手人：<br>覆核：</div>',
  });
}
function foodSheet(y, m) {
  const f = invoices().filter(x => x.cat === '幼兒食材' && x.y === y && x.m === m).sort((a, b) => a.d - b.d);
  return tablePages({
    top: pi => `<h3>${y}年${m}月份食材費統計${pi ? '（續）' : ''}</h3><br>`,
    thead: '<thead><tr><th>月</th><th>日</th><th>內容</th><th>總價</th></tr></thead>',
    rows: f.map(x => `<tr><td>${x.m}</td><td>${x.d}</td><td>幼兒食材（${esc(x.food)}）</td><td style="text-align:right">${fmt(amt(x))}</td></tr>`),
    foot: `<tr><td colspan="3" style="text-align:right;font-weight:700">合計</td><td style="text-align:right;font-weight:700">${fmt(f.reduce((a, x) => a + amt(x), 0))}</td></tr>`,
  });
}
function receiptPage(k, no, y, m) {
  const f = (monthDoc(y, m).fees || {})[k.id] || {}, c = kidCalc(k, f, y, m);
  const parts = [`${y}年${m}月月費${c.fee}元`]; if (c.meal) parts.push(`${m}月餐點費${c.meal}元`);
  if (+f.late) parts.push(`延托費${f.late}元`); if (+f.ins) parts.push(`保險費${f.ins}元`); if (+f.refund) parts.push(`退費${Math.abs(f.refund)}元`);
  // 這位孩子這個月的備註，也印在收據的摘要裡（三聯都有）
  const notes = monthNotes(monthDoc(y, m)).filter(n => n.kid === k.id).map(n => n.text).filter(Boolean);
  return rcptPage({ no, y, date: kidRcptDate(y, m, k.id), payer: k.name, desc: parts.join('；') + (notes.length ? '\n備註：' + notes.join('；') : ''), total: c.total, third: '第三聯：家長留存聯', fee: true });
}
// fee：月費收據聯別「公托／帳務／家長」（12/03），下面只有經手人一欄；請款收據（契約價金、優化比等給縣府、協會的）聯別「公托／帳務／繳款人」，下面經手人、會計、出納、理事長四欄（12/04 更正）
function rcptPage({ no, y, date, payer, desc, total, third, fee }) {
  const one = lab => `<div style="display:flex"><div style="flex:1"><h3 style="font-size:18px">${esc(N.full)}</h3><h4 style="margin:2px 0 6px;font-size:16px">收據 RECEIPT</h4>
   <div class="rhead"><span>日期：${rocDate(date)}<br>統一編號：${esc(N.tax)}</span><span>（${y}）${esc(N.short)}收字第 <b>${rcptNo(no)}</b> 號</span></div>
   <table class="rbox"><thead><tr><th style="width:19%">繳款人 PAYER</th><th>摘要 DESCRIPTION</th><th style="width:16%">金額 AMOUNT</th></tr></thead>
   <tbody><tr><td>${esc(payer)}</td><td class="rdesc" style="white-space:pre-line">${esc(desc)}</td><td style="text-align:right">$${fmt(total)}</td></tr>
   <tr><td colspan="3" style="height:auto">金額 AMOUNT　新臺幣 ${chNum(total)}</td></tr></tbody></table>
   ${!fee ? '<div class="rstamp"><span>經手人：</span><span>會計：</span><span>出納：</span><span>理事長：</span></div>' : '<div style="font-size:14px;margin-top:4px">經手人：</div>'}</div><div class="side-note">${lab}</div></div>`;
  // 三聯平均分配：一頁切成三等份，裁切線剛好在 1/3、2/3
  return `<div class="r3"><div class="rcopy">${one('第一聯：公托留存聯')}</div><div class="rcopy">${one('第二聯：帳務留存聯')}</div><div class="rcopy">${one(third)}</div></div>`;
}
/* 收據摘要字太多時，三聯各自塞不下（下面的蓋章欄會被切掉，Ken 12/14）：依序 ① 摘要縮行距 ② 抬頭和上方留白縮小
   ③ 摘要、繳款人的字縮小（最小 11px），蓋章欄下面至少留 1 公分蓋章。還是放不下就提醒把摘要改短。
   畫面和列印的 .a4 尺寸一樣（794px＝210mm），在畫面上量；列印的上邊距多約 4px，所以多留 6px */
function fitRcpt(root) {
  let over = false;
  root.querySelectorAll('.r3 .rcopy').forEach(box => {
    const inner = box.firstElementChild, tds = [...box.querySelectorAll('.rbox tbody tr:first-child td')];
    box.classList.remove('tight'); tds.forEach(td => { td.style.fontSize = ''; td.style.lineHeight = '' });
    const avail = () => { const cs = getComputedStyle(box); return box.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom) - 6 - 38 };
    if (inner.offsetHeight <= avail()) return;
    tds.forEach(td => { td.style.lineHeight = '1.3' });
    if (inner.offsetHeight <= avail()) return;
    box.classList.add('tight');
    let size = parseFloat(getComputedStyle(tds[1] || box).fontSize) || 15;
    while (inner.offsetHeight > avail() && size > 11) { size -= 0.5; tds.forEach(td => { td.style.fontSize = size + 'px' }) }
    if (inner.offsetHeight > avail()) over = true;
  });
  return over;
}
// 金額寫法照範本：$1,234；負數 ($1,234)
const money = v => v == null ? '' : v < 0 ? `<span class="neg">(${'$' + fmt(-v)})</span>` : '$' + fmt(v);
const ZERO_BLANK = new Set(['fee', 'opt', 'q', 'sub', 'other', 'qHR', 'qBiz', 'adm']);
const cellV = (r, v) => v == null || (v === 0 && ZERO_BLANK.has(r.k)) ? '' : money(v);
const anTitle = () => `${N.full.startsWith('高雄市') ? '高雄市' : '屏東縣'}政府委託${N.assoc}辦理<br>${N.full}`;
function annualHTML(A) {
  const mcells = r => r.v.map((v, i) => `<td class="m${A.months[i].mode === 'manual' ? ' man' : ''}">${cellV(r, v)}</td>`).join('');
  let h = `<table class="antable"><thead><tr class="an-h"><th colspan="3"></th>${Array.from({ length: 12 }, (_, i) => `<th>${i + 1}月</th>`).join('')}<th>總額</th><th></th></tr></thead><tbody>`;
  A.inc.forEach((r, i) => h += `<tr class="an-lav"><th colspan="3">${r.t}</th>${mcells(r)}<td class="m">${money(r.total)}</td>${i === 0 ? `<th rowspan="${A.inc.length}" class="anside">年收入</th>` : ''}</tr>`);
  A.sub.forEach((r, i) => h += `<tr class="an-yel"><th colspan="3">${esc(r.t)}</th>${mcells(r)}<td class="m">${money(r.total)}</td>${i === 0 ? `<th rowspan="${A.sub.length}" class="anside"></th>` : ''}</tr>`);
  A.groups.forEach(g => g.rows.forEach((r, i) => h += `<tr class="${g.key === 'op' ? 'an-blue' : 'an-green'}">${i === 0 ? `<th rowspan="${g.rows.length}">${g.g.replace('\n', '<br>')}</th>` : ''}<th colspan="2">${r.t}</th>${mcells(r)}<td class="m">${money(r.total)}</td>${i === 0 ? `<th rowspan="${g.rows.length}" class="anside">${g.key === 'op' ? '年支出' : '支出'}</th>` : ''}</tr>`));
  A.wb.forEach((r, i) => h += `<tr class="an-green">${i === 0 ? '<th rowspan="2" class="an-lavc">委辦支出</th>' : ''}<th>${r.t}</th><td class="m">${money(r.b)}</td>${mcells(r)}<td class="m">${money(r.left)}</td><td class="anside">${r.b ? Math.round(r.pct * 100) + '%' : ''}</td></tr>`);
  h += `<tr class="an-gray"><th colspan="2" class="admlab">${A.adm.t.replace('\n', '<br>')}</th><td class="m">${money(A.adm.b)}</td>${mcells(A.adm)}<td class="m">${money(A.adm.left)}</td><td class="anside">${A.adm.b ? Math.round(A.adm.pct * 100) + '%' : ''}</td></tr>`;
  h += `<tr class="an-lav"><th colspan="3">每月損益</th>${A.loss.map(v => `<td class="m">${money(v)}</td>`).join('')}<td class="m">${money(A.lossTotal)}</td><th class="anside">年盈餘</th></tr></tbody></table>`;
  if (A.cus.length) h += `<table class="antable ancus"><thead><tr><th>其他經費來源（不算進上方損益）</th><th>年度預算</th>${Array.from({ length: 12 }, (_, i) => `<th>${i + 1}月</th>`).join('')}<th>總額</th><th>剩餘</th></tr></thead><tbody>${A.cus.map(r => `${r.incTotal ? `<tr><th>${esc(r.t)}（收入）</th><td class="m"></td>${r.inc.map(v => `<td class="m">${v ? money(v) : ''}</td>`).join('')}<td class="m">${money(r.incTotal)}</td><td class="m"></td></tr>` : ''}<tr><th>${esc(r.t)}${r.incTotal ? '（支出）' : ''}</th><td class="m">${r.b ? money(r.b) : ''}</td>${r.v.map(v => `<td class="m">${v ? money(v) : ''}</td>`).join('')}<td class="m">${money(r.total)}</td><td class="m">${r.b ? money(r.left) : ''}</td></tr>`).join('')}</tbody></table>`;
  h += `<table class="anbox"><tr><th>收入（含補助）</th><td>${money(A.incTotal)}</td></tr><tr><th>支出（含補助）</th><td>${money(A.expBudget)}</td></tr><tr><th>盈餘（含補助）</th><td>${money(A.incTotal - A.expBudget)}</td></tr></table>`;
  return h;
}
function annualPrint(A) {
  return `<div class="anprint"><div class="antitle">${anTitle()}</div>${annualHTML(A)}
  <p class="annote">「支出（含補助）」的委辦人事費、委辦業務費、行管費以預算全額計算。${manualUntil(A.y) ? `1–${manualUntil(A.y)} 月為系統啟用前補登的數字。` : ''}列印日期 ${CY}/${CM}/${CD}</p></div>`;
}
// 匯出 Excel：版面、顏色、框線、公式都照範本
function annualSheet(A) {
  const C = {}, M = [], rows = { 1: 42.75 }, FMT = '"$"#,##0_);[Red]\\("$"#,##0\\)';
  const col = i => String.fromCharCode(65 + i);                 // 0→A
  const put = (ref, v, st, f) => C[ref] = { v, f, s: st };
  const fill = { h: 'FAEDA0', lav: 'E5DFEC', yel: 'FFFFCC', blue: 'DAEEF3', green: 'EAF1DD', gray: 'F2F2F2' };
  const box = (r1, c1, r2, c2, v, st) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) put(col(c) + r, r === r1 && c === c1 ? v : null, st); if (r1 !== r2 || c1 !== c2) M.push(`${col(c1)}${r1}:${col(c2)}${r2}`) };
  const t = `${N.full.startsWith('高雄市') ? '高雄市' : '屏東縣'}政府委託${N.assoc}辦理\n${N.full}`;
  box(1, 0, 1, 16, t, { wrap: true, border: false });
  box(2, 0, 2, 2, null, { fill: fill.h });
  for (let m = 0; m < 12; m++) put(col(3 + m) + 2, `${m + 1}月`, { fill: fill.h });
  put('P2', '總額', { fill: fill.h }); put('Q2', null, { fill: fill.h });
  let r = 3;
  const monthRow = (row, f, rr) => { row.v.forEach((v, i) => put(col(3 + i) + rr, v == null || (v === 0 && ZERO_BLANK.has(row.k)) ? null : v, { fill: f, fmt: FMT })) };
  const sumRow = (rr, f) => put('P' + rr, null, { fill: f, fmt: FMT }, `SUM(D${rr}:O${rr})`);
  const incStart = r;
  A.inc.forEach((row, i) => { box(r, 0, r, 2, row.t, { fill: fill.lav }); monthRow(row, fill.lav, r); sumRow(r, fill.lav); C['P' + r].v = row.total; r++ });
  box(incStart, 16, r - 1, 16, '年收入', { fill: fill.lav });
  if (A.sub.length) { const s0 = r; A.sub.forEach(row => { box(r, 0, r, 2, row.t, { fill: fill.yel }); monthRow(row, fill.yel, r); sumRow(r, fill.yel); C['P' + r].v = row.total; r++ }); box(s0, 16, r - 1, 16, null, { fill: fill.yel }) }
  const incEnd = r - 1, opStart = r;
  for (const g of A.groups) {
    const f = g.key === 'op' ? fill.blue : fill.green, g0 = r;
    g.rows.forEach(row => { box(r, 1, r, 2, row.t, { fill: f }); monthRow(row, f, r); sumRow(r, f); C['P' + r].v = row.total; r++ });
    box(g0, 0, r - 1, 0, g.g, { fill: f, wrap: true }); box(g0, 16, r - 1, 16, g.key === 'op' ? '年支出' : '支出', { fill: f });
  }
  const opEnd = r - 1, wb0 = r;
  A.wb.forEach(row => {
    put('B' + r, row.t, { fill: fill.green }); put('C' + r, row.b, { fill: fill.green, fmt: FMT }); monthRow(row, fill.green, r);
    put('P' + r, row.left, { fill: fill.green, fmt: FMT }, `C${r}-SUM(D${r}:O${r})`); put('Q' + r, row.pct, { fill: fill.green, fmt: '0%' }, `IF(C${r}=0,0,1-P${r}/C${r})`); r++;
  });
  box(wb0, 0, r - 1, 0, '委辦支出', { fill: fill.lav });
  const adm = r; rows[r] = 30.6;
  box(r, 0, r, 1, A.adm.t, { fill: fill.gray, bold: true, color: '003399', wrap: true }); put('C' + r, A.adm.b, { fill: fill.gray, fmt: FMT }); monthRow(A.adm, fill.gray, r);
  put('P' + r, A.adm.left, { fill: fill.gray, fmt: FMT }, `C${r}-SUM(D${r}:O${r})`); put('Q' + r, A.adm.pct, { fill: fill.gray, fmt: '0%' }, `IF(C${r}=0,0,1-P${r}/C${r})`); r++;
  box(r, 0, r, 2, '每月損益', { fill: fill.lav });
  A.loss.forEach((v, i) => { const c = col(3 + i); put(c + r, v, { fill: fill.lav, fmt: FMT }, `SUM(${c}${incStart}:${c}${incEnd})-SUM(${c}${opStart}:${c}${adm})`) });
  put('P' + r, A.lossTotal, { fill: fill.lav, fmt: FMT }, `SUM(D${r}:O${r})`); put('Q' + r, '年盈餘', { fill: fill.lav }); r += 2;
  const lab = { align: 'left' }, val = { align: 'left', fmt: '"$"#,##0;[Red]"$"#,##0' };
  box(r, 1, r, 2, '收入(含補助)', lab); box(r, 3, r, 4, A.incTotal, val); C['D' + r].f = `SUM(P${incStart}:P${incEnd})`;
  box(r + 1, 1, r + 1, 2, '支出(含補助)', lab); box(r + 1, 3, r + 1, 4, A.expBudget, val); C['D' + (r + 1)].f = `SUM(P${opStart}:P${opEnd},C${wb0}:C${adm})`;
  box(r + 2, 1, r + 2, 2, '盈餘(含補助)', lab); box(r + 2, 3, r + 2, 4, A.incTotal - A.expBudget, val); C['D' + (r + 2)].f = `D${r}-D${r + 1}`;
  if (A.cus.length) {          // 各公托自己加的經費來源：放在最下面，上面的列號和原檔一樣
    r += 4; box(r, 0, r, 1, '其他經費來源（不算進損益）', { bold: true }); put('C' + r, '年度預算', {}); for (let i = 0; i < 12; i++) put(col(3 + i) + r, `${i + 1}月`, {}); put('P' + r, '總額', {}); put('Q' + r, '剩餘', {}); r++;
    for (const x of A.cus) {
      if (x.incTotal) { box(r, 0, r, 1, `${x.t}（收入）`, {}); monthRow({ v: x.inc }, null, r); put('P' + r, x.incTotal, { fmt: FMT }, `SUM(D${r}:O${r})`); r++ }
      box(r, 0, r, 1, x.incTotal ? `${x.t}（支出）` : x.t, {}); if (x.b) put('C' + r, x.b, { fmt: FMT }); monthRow(x, null, r); put('P' + r, x.total, { fmt: FMT }, `SUM(D${r}:O${r})`); if (x.b) put('Q' + r, x.left, { fmt: FMT }, `C${r}-P${r}`); r++
    }
  }
  return { name: '每月報表', cells: C, merges: M, rows, landscape: true, cols: [10.75, 4.25, 12, 12.5, 12.5, 14.4, 13.9, 12.5, 12.5, 12.6, 13.4, 12.5, 12.5, 12.5, 12.5, 16.6, 7.5] };
}
async function exportYear() {
  try {
    const { writeXlsx } = await import('./xlsx.js');
    const blob = writeXlsx([annualSheet(annual(CY)), hrSheet(CY), bizSheet(CY)]);   // 三個分頁：每月報表、人事費明細、業務費明細
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `${N.short}經費明細-${CY}年.xlsx`; document.body.appendChild(a); a.click(); a.remove();
    toast('已匯出 Excel。');
  } catch (e) { console.error(e); toast('匯出沒有成功，請再試一次。') }
}
// 從 Excel 補登：讀「每月報表」，依左邊的名稱對應到系統的列別
function mapImported(cells) {
  const at = (c, r) => cells[c + r], txt = v => v == null ? '' : String(v).replace(/\s+/g, '');
  let head = 0, mcol = {};
  for (let r = 1; r <= 60 && !head; r++) { const m = {}; for (let i = 0; i < 26; i++) { const c = colName(i), t = txt(at(c, r)); const mm = /^(\d{1,2})月$/.exec(t); if (mm) m[+mm[1]] = c } if (m[1] && m[12]) { head = r; mcol = m } }
  if (!head) return null;
  const months = Array.from({ length: 12 }, () => []), budgets = {}, unknown = [];
  // 收入區、支出區：範本右邊有「年收入」「年支出」標記；沒有標記時，第一個「○○支出」或有人事／業務分項的群組開始算支出區。
  // 各間的 Excel 列會加加減減，沒有固定位置的列（例如開辦費）照它在哪一區決定是收到的錢還是花掉的錢（11/23 公正）
  let group = '', expArea = false;
  const rowText = r => Array.from({ length: 30 }, (_, i) => txt(at(colName(i), r))).join('|');
  const put = (m, row) => { if (row.a) months[m - 1].push(row) };
  const num = v => typeof v === 'number' ? Math.round(v) : 0;
  for (let r = head + 1; r <= head + 60; r++) {
    const A = txt(at('A', r)), B = txt(at('B', r));
    if (!A && !B) continue;
    if (/^-?[\d.,]+$/.test(A)) { group = ''; continue }          // A 欄只有數字的是別人隨手算的合計，不是經費來源
    if (A === '總收入' || A.includes('含補助') || B.includes('含補助')) { group = ''; continue }          // 下方的合計區跳過；再下面若有其他列（例如開辦費）照樣讀
    if (A.includes('每月損益') || A.includes('年盈餘')) { group = ''; continue }
    if (A && B) group = A; else if (A) group = '';
    // 同一個來源分成「收入」「支出」兩列（A 欄合併、B 欄寫收入／支出，或名稱後面加（收入）（支出））：照寫的分，名稱用同一個（12/30 公正開辦費）
    const known = /營運|自籌|委辦|提升|補助|行管|月費|優化/.test(A || group), pair = !known && group ? /^(收入|撥款|支出|已用)$/.exec(B) : null, tag = !known && !group && /^(.+?)[（(](收入|支出)[）)]$/.exec(A), io = pair ? pair[1] : tag ? tag[2] : '';
    if (io) {
      const c = at('C', r);
      unknown.push({ label: pair ? group : tag[1], vals: Array.from({ length: 12 }, (_, i) => num(at(mcol[i + 1], r))), budget: typeof c === 'number' ? num(c) : 0, inc: /收入|撥款/.test(io) }); continue
    }
    const rt = rowText(r);
    if (/年收入|^收入|\|收入\|/.test(rt) && !/年支出/.test(rt)) expArea = false;
    if (/年支出/.test(rt) || (A && /人事|業務|年終|餐|保險/.test(B)) || /支出|支應/.test(A)) expArea = true;
    let k = null, l = null;
    const g = group;
    if (g) {
      const sub = B.includes('人事') ? 'HR' : B.includes('業務') ? 'Biz' : B.includes('年終') ? 'Bonus' : B.includes('餐') ? 'Meal' : B.includes('保險') ? 'Ins' : '';
      if (/營運|自籌/.test(g) && sub) k = 'op' + sub;
      else if (g.includes('提升') && (sub === 'HR' || sub === 'Biz')) k = 'q' + sub;
      else if (g.includes('委辦') && (sub === 'HR' || sub === 'Biz')) { k = 'wb' + sub; if (typeof at('C', r) === 'number') budgets[k] = num(at('C', r)) }
      else if (g.includes('補助') && !expArea) { k = 'sub'; l = g + B }          // 「補助款｜第一期」這種兩欄寫法
    } else if (A === '月費收入') k = 'fee';
    else if (A === '優化比') k = 'opt';
    else if (A === '提升托育品質') k = 'q';
    else if (A.includes('行管費')) { k = 'adm'; if (typeof at('C', r) === 'number') budgets.adm = num(at('C', r)) }
    else if (A.includes('補助')) { k = 'sub'; l = String(at('A', r)).trim() }
    if (!k) {          // 沒對應到的列（例如只有這間有的開辦費）：先記下來，預覽時讓使用者勾選要不要匯入成「其他經費來源」
      const label = (g ? g + (B ? '-' + B : '') : A || B).trim(), vals = Array.from({ length: 12 }, (_, i) => num(at(mcol[i + 1], r)));
      // 收入區的列（例如開辦費撥款）當作這個經費來源的預算，支出區的列才是已用；同名的兩列不會加在一起變兩倍（公正 11/23）
      const inc = g ? !expArea && !/支出|支應/.test(g) : /收入|撥款|捐款/.test(A) ? true : /支出/.test(A) ? false : !expArea;
      unknown.push({ label, vals, budget: typeof at('C', r) === 'number' ? num(at('C', r)) : 0, inc }); continue
    }
    for (let m = 1; m <= 12; m++) put(m, { k, ...(l ? { l } : {}), a: num(at(mcol[m], r)) });
  }
  return { months, budgets, unknown };
}
function importPreview(res, file) {
  const keys = [...AN_INC, ['sub', '縣府補助款'], ...AN_GROUPS.flatMap(g => g.rows.map(([k, t]) => [k, (g.key === 'op' ? '營運' : '提升') + t])), ['wbHR', '委辦人事'], ['wbBiz', '委辦業務'], ['adm', '行管費']];
  const tot = (m, k) => res.months[m].filter(x => x.k === k).reduce((a, x) => a + x.a, 0);
  const def = Math.max(0, Math.min(12, CM - 1));
  const B = res.budgets;
  ask('從 Excel 補登', `<p class="hint">讀到「${esc(file)}」的每月報表。請核對下面的數字和 Excel 一樣（單位：元）。</p>
   <div class="tablewrap" style="max-height:40vh;overflow:auto"><table class="imptable"><thead><tr><th>項目</th>${Array.from({ length: 12 }, (_, i) => `<th class="num">${i + 1}月</th>`).join('')}</tr></thead><tbody>
   ${keys.map(([k, t]) => `<tr><td>${t}</td>${Array.from({ length: 12 }, (_, m) => `<td class="num">${tot(m, k) ? fmt(tot(m, k)) : ''}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
   ${res.unknown.length ? `<div class="card" style="gap:6px;padding:10px"><div class="title">其他的列</div><p class="hint" style="font-size:14px">這些列系統沒有固定位置。勾起來的會匯入成「其他經費來源」（例如開辦費），列在年度報表最下方，不算進上方損益：收入區的列算「收到」，支出區的列算「已用」；Excel 上有預算的話也一起帶入。合計、小計這類不用勾。沒有勾的，之前補登過的金額會保留。</p>
    ${res.unknown.map((u, i) => { const tot = u.vals.reduce((a, b) => a + b, 0), junk = /合計|小計|總計|損益|盈餘|收入|支出/.test(u.label); return `<label class="check" style="font-weight:400"><input type="checkbox" data-impcus="${i}" ${(tot || u.budget) && !junk ? 'checked' : ''}> <span><b>${esc(u.label)}</b>${u.inc ? `（收入）${tot ? `　收到 ${fmt(tot)}` : ''}${u.budget ? `　預算 ${fmt(u.budget)}` : ''}${tot || u.budget ? '' : '　（沒有金額）'}` : `${res.unknown.some(x => x.inc && x.label === u.label) ? '（支出）' : ''}${u.budget ? `　預算 ${fmt(u.budget)}` : ''}${tot ? `　已用 ${fmt(tot)}` : '　（沒有金額）'}`}</span></label>` }).join('')}</div>` : ''}
   ${manualUntil(CY) ? `<div class="card" style="gap:6px;padding:10px"><div class="title">今年已經補登過 1–${manualUntil(CY)} 月</div>
    <label class="check" style="font-weight:400"><input type="radio" name="impMode" value="cus" ${res.unknown.length ? 'checked' : ''}> 只加入上面勾選的其他經費來源（例如開辦費），原本補登的數字、補登到幾月都不變</label>
    <label class="check" style="font-weight:400"><input type="radio" name="impMode" value="all" ${res.unknown.length ? '' : 'checked'}> 全部重新補登（Excel 有更新過時用；補登之後在系統新增的憑證，會從這次補登的時間重新算）</label></div>` : ''}
   <div class="two"><label>年度<select id="impY"><option value="${CY}">民國 ${CY} 年</option><option value="${CY - 1}">民國 ${CY - 1} 年</option></select></label>
   <label>補登到幾月<select id="impM">${Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}" ${i + 1 === def ? 'selected' : ''}>${i + 1} 月</option>`).join('')}</select></label></div>
   <p class="hint" style="font-size:14px">補登的月份用 Excel 的數字；之後的月份用系統裡的資料。之後可以在報表頁改。</p>
   ${B.wbHR || B.wbBiz || B.adm ? `<label class="check"><input type="checkbox" id="impB" checked> 預算也一起更新：委辦人事費 ${fmt(B.wbHR || 0)}、委辦業務費 ${fmt(B.wbBiz || 0)}、行管費 ${fmt(B.adm || 0)}</label>` : ''}`, () => {
    const y = +$('#impY').value, mu = +$('#impM').value;
    const pick = res.unknown.filter((u, i) => (document.querySelector(`[data-impcus="${i}"]`) || {}).checked);
    // 支出區的列匯入成已用；收入區的列（加上 Excel 上的預算欄）匯入成預算
    const budOf = {}, names = [...new Set(pick.map(u => u.label))];
    pick.forEach(u => { if (u.budget) budOf[u.label] = (budOf[u.label] || 0) + u.budget });
    const cusRows = i => pick.filter(u => u.vals[i]).map(u => ({ k: u.inc ? 'cusIn' : 'cus', l: u.label, a: u.vals[i] }));
    const hasBud = Object.keys(budOf).length;
    if ((document.querySelector('[name=impMode]:checked') || {}).value === 'cus') {          // 只加其他經費來源：其他補登的數字和時間不動
      if (!pick.length) { toast('請先勾選要加入的列（例如開辦費）。'); return false }
      const labs = names, ops = [];
      for (let i = 0; i < 12; i++) {
        const man = monthDoc(y, i + 1).manual, add = cusRows(i);
        if (!man && !add.length) continue;
        const rows = [...((man || {}).rows || []).filter(x => !((x.k === 'cus' || x.k === 'cusIn') && labs.includes(x.l))), ...add];
        ops.push({ c: 'months', id: ymKey(y, i + 1), data: { y, m: i + 1, manual: { rows, at: (man || {}).at || Date.now() } } });
      }
      if (ops.length) store.batch(ops).catch(fail());
      if (y === CY && hasBud) store.setSettings({ cusBudget: { ...(N.cusBudget || {}), ...budOf } }).catch(fail());
      return toast(`已加入其他經費來源：${labs.join('、')}。其他補登的數字沒有變。`);
    }
    // 其他經費來源（例如開辦費）沒有勾選的，保留原本補登的，不會因為重新補登就不見（12/30）
    const keepCus = i => ((monthDoc(y, i + 1).manual || {}).rows || []).filter(x => (x.k === 'cus' || x.k === 'cusIn') && !names.includes(x.l));
    const ops = res.months.map((rows, i) => ({ c: 'months', id: ymKey(y, i + 1), data: { y, m: i + 1, manual: { rows: [...rows, ...cusRows(i), ...keepCus(i)], at: Date.now(), feeFix: false } } }));
    store.batch(ops).catch(fail());
    const patch = { manualUntil: { ...(N.manualUntil || {}), [y]: mu } };
    if ($('#impB') && $('#impB').checked) {
      const old = contractOf(y);
      if (y >= budYear()) { if (B.wbHR) patch.wbPersonBudget = B.wbHR; if (B.wbBiz) patch.wbBizTotal = B.wbBiz; if (B.adm) patch.admBudget = B.adm }          // 補登前一年的，不動今年的預算
      patch.contractY = contractKeep(y, { p: B.wbHR || old.p, b: B.wbBiz || old.b, a: B.adm || old.a });
    }
    if (y === CY && hasBud) patch.cusBudget = { ...(N.cusBudget || {}), ...budOf };
    store.setSettings(patch).catch(fail());
    toast(`已補登 ${y} 年 1–${mu} 月。${names.length ? `其他經費來源：${names.join('、')}。` : ''}`);
  }, '補登');
}
$('#importFile').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    const { readXlsx } = await import('./xlsx.js');
    const x = await readXlsx(await f.arrayBuffer(), '每月報表');
    const res = mapImported(x.cells);
    if (!res) return toast(`在「${x.sheet}」找不到 1月到 12月的標題列，請確認是每月報表。`);
    importPreview(res, f.name);
  } catch (err) { console.error(err); toast('這個檔案讀不出來，請確認是 Excel 檔（.xlsx）。') }
});
// 支出摘要：全部從年度經費報表的每月數字算（補登月份才不會變 0）；委辦費已用算到選的最後一個月
function govRows(y, f, t) {
  const { R, total } = periodData(y, f, t), A = annual(y), c = yearBud(y), noMan = !manualUntil(y);
  const upto = r => r.v.slice(0, t).reduce((a, v) => a + (v || 0), 0), pU = upto(A.wb[0]) + (noMan ? c.pb : 0), bU = upto(A.wb[1]) + (noMan ? Object.values(c.ub).reduce((a, v) => a + (+v || 0), 0) : 0);
  const use = (u, b) => b ? `${fmt(u)} ／ ${fmt(b)} 元（${pct(u, b)}%），剩 ${fmt(b - u)} 元` : `${fmt(u)} 元（還沒填預算）`, q = R.qHR + R.qBiz, op = R.opHR + R.opBiz + R.opBonus + R.opMeal + R.opIns;
  return [['期間總支出', fmt(total) + ' 元'], ['委辦人事費支出', fmt(R.wbHR) + ' 元'], [`委辦業務費支出（含${N.firstItem}）`, fmt(R.wbBiz) + ' 元'], ['營運收入支應支出', fmt(op) + ' 元'],
    ...(q ? [['提升托育品質支出', fmt(q) + ' 元']] : []), ...(R.adm ? [['行政管理費支出', fmt(R.adm) + ' 元']] : []),
    ['人事費支出（委辦＋營運收入支應' + (R.qHR ? '＋提升托育品質' : '') + '）', fmt(R.wbHR + R.opHR + R.opBonus + R.qHR) + ' 元'],
    [`委辦人事費到 ${t} 月：已用／預算`, use(pU, c.p)], [`委辦業務費到 ${t} 月：已用／預算`, use(bU, c.b)]];
}
function govSheet(y, f, t) {
  return `<h3>${esc(N.full)}</h3><h4>${y}年 ${perT(f, t).replace('-', '–').replace('月', ' 月')}經費支出摘要</h4>
  <table><tbody>${govRows(y, f, t).map(([a, b]) => `<tr><td>${esc(a)}</td><td style="text-align:right">${b}</td></tr>`).join('')}</tbody></table>
  <p style="font-size:13px;margin-top:12px">列印日期 ${CY}/${CM}/${CD}${!manualUntil(y) && (yearBud(y).pb || Object.values(yearBud(y).ub).some(v => +v)) ? '；委辦費已用包含系統啟用前的金額（設定預算填的）' : ''}</p>`;
}

/* ===== 預覽（一頁一張、可滑動） ===== */
const PV = { pages: [], i: 0, onPrint: null, zoom: +ls.get('gongtuo.pvzoom') || 0 };   // zoom 0＝符合視窗；電腦、平板可以用按鈕放大縮小（記在這台裝置）
// 列印用標楷體：電腦有內建標楷體就用；手機沒有，改用網路上的楷體（第一次預覽時才載入，不拖慢開啟）
let kaiLoaded = false;
function loadKai() {
  if (kaiLoaded) return; kaiLoaded = true;
  const l = document.createElement('link'); l.rel = 'stylesheet';
  l.href = 'https://fonts.googleapis.com/css2?family=LXGW+WenKai+TC&display=swap';
  document.head.appendChild(l);
}
function openPreview(o) {
  loadKai(); PV.land = !!o.land; $('#pvView').classList.toggle('land', PV.land);
  PV.pages = o.pages; PV.onPrint = o.onPrint || null;
  $('#pTitle').textContent = o.title;
  $('#pTools').innerHTML = o.tools || ''; $('#pTools').hidden = !o.tools;
  $('#pSide').innerHTML = o.side || ''; $('#pSide').hidden = !o.side; $('#pGrid').classList.toggle('withside', !!o.side);
  $('#pGo').textContent = o.goText || '列印';
  $('#pGo').setAttribute('aria-disabled', String(!PV.pages.length));
  if (!$('#dlgPrint').open) $('#dlgPrint').showModal();
  const keep = o.keep ? PV.i : 0;
  $('#pvStrip').innerHTML = PV.pages.length ? PV.pages.map(p => `<div class="a4slot"><div class="a4box"><div class="a4${PV.land ? ' land' : ''}">${p}</div></div></div>`).join('') : '<div class="a4slot"><div class="empty" style="margin:24px">這一批沒有勾選的頁面。</div></div>';
  if (fitRcpt($('#pvStrip'))) toast('收據摘要太長，縮到最小字還是放不下，印出來下面會被切掉，請把摘要改短一點。');
  pvFit(); pvGo(keep, false);
}
const PV_STEPS = [.3, .4, .5, .6, .75, .9, 1, 1.25, 1.5];
const pvZoomable = () => matchMedia('(min-width:700px)').matches;          // 手機不顯示縮放，避免誤觸
function pvFitS() { const vp = $('#pvView'), [w, h] = PV.land ? [1123, 794] : [794, 1123]; return Math.min(1, (vp.clientWidth - 24) / w, Math.max(300, innerHeight - (pvZoomable() ? 300 : innerHeight * .45)) / h) }
function pvFit() {
  const vp = $('#pvView'); if (!vp.clientWidth) return;
  const fit = pvFitS(), z = pvZoomable() && PV.zoom ? PV.zoom : 0, s = z || fit;
  vp.style.setProperty('--s', s.toFixed(4)); vp.classList.toggle('zoomed', !!z && s > fit + .001);
  $('#pvZoom').hidden = !pvZoomable(); $('#pvZLbl').textContent = `${Math.round(s * 100)}%`; $('#pvZFit').setAttribute('aria-pressed', String(!z));
  $('#pvZOut').disabled = s <= PV_STEPS[0] + .001; $('#pvZIn').disabled = s >= PV_STEPS[PV_STEPS.length - 1] - .001;
}
function pvZoom(d) {
  const cur = PV.zoom || pvFitS();
  PV.zoom = d === 0 ? 0 : d > 0 ? (PV_STEPS.find(x => x > cur + .001) || PV_STEPS[PV_STEPS.length - 1]) : ([...PV_STEPS].reverse().find(x => x < cur - .001) || PV_STEPS[0]);
  ls.set('gongtuo.pvzoom', String(PV.zoom)); pvFit(); pvGo(PV.i, false);
}
function pvGo(i, anim = true) {
  const n = PV.pages.length; PV.i = Math.max(0, Math.min(i, n - 1));
  const st = $('#pvStrip');
  if (!anim) { st.style.transition = 'none'; st.style.transform = `translateX(${-PV.i * 100}%)`; void st.offsetWidth; st.style.transition = ''; }
  else st.style.transform = `translateX(${-PV.i * 100}%)`;
  $('#pvNav').hidden = n < 2;
  $('#pvPos').textContent = n ? `第 ${PV.i + 1} 張，共 ${n} 張` : '';
  $('#pvPrev').disabled = PV.i === 0; $('#pvNext').disabled = PV.i >= n - 1;
  document.querySelectorAll('.pickrow').forEach(r => r.toggleAttribute('data-cur', +r.dataset.idx === PV.i));
}
(function () {
  const vp = $('#pvView'), st = $('#pvStrip'); let x0 = 0, y0 = 0, dx = 0, dir = null, t0 = 0, id = null;
  // 放大時拖曳是捲動，換頁用按鈕
  vp.addEventListener('pointerdown', e => { if (PV.pages.length < 2 || vp.classList.contains('zoomed')) return; id = e.pointerId; x0 = e.clientX; y0 = e.clientY; dx = 0; dir = null; t0 = performance.now() });
  vp.addEventListener('pointermove', e => {
    if (e.pointerId !== id) return;
    const mx = e.clientX - x0, my = e.clientY - y0;
    if (!dir) { if (Math.abs(mx) < 8 && Math.abs(my) < 8) return; dir = Math.abs(mx) > Math.abs(my) ? 'x' : 'y'; if (dir === 'x') { vp.setPointerCapture(id); st.style.transition = 'none' } }
    if (dir !== 'x') return;
    dx = mx; let d = dx; const n = PV.pages.length; if ((PV.i === 0 && d > 0) || (PV.i === n - 1 && d < 0)) d /= 3;
    st.style.transform = `translateX(calc(${-PV.i * 100}% + ${d}px))`;
  });
  const end = e => { if (e.pointerId !== id) return; id = null; if (dir !== 'x') return; st.style.transition = '';
    const w = vp.clientWidth, v = Math.abs(dx) / Math.max(1, performance.now() - t0); let ni = PV.i;
    if (Math.abs(dx) > w / 2 || (v > .5 && Math.abs(dx) > 40)) ni += dx < 0 ? 1 : -1; pvGo(ni) };
  vp.addEventListener('pointerup', end); vp.addEventListener('pointercancel', end);
  $('#pvPrev').onclick = () => pvGo(PV.i - 1); $('#pvNext').onclick = () => pvGo(PV.i + 1);
  $('#pvZIn').onclick = () => pvZoom(1); $('#pvZOut').onclick = () => pvZoom(-1); $('#pvZFit').onclick = () => pvZoom(0);
  $('#dlgPrint').addEventListener('keydown', e => { if (e.key === 'ArrowLeft') pvGo(PV.i - 1); if (e.key === 'ArrowRight') pvGo(PV.i + 1) });
  addEventListener('resize', () => { if ($('#dlgPrint').open) { pvFit(); pvGo(PV.i, false) } });
})();
$('#pGo').onclick = async () => {
  if (!PV.pages.length) return toast('這一批沒有勾選要印的頁面。');
  $('#printArea').innerHTML = PV.pages.map(p => `<div class="a4${PV.land ? ' land' : ''}">${p}</div>`).join('');
  try { await Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2000))]) } catch (e) { }
  if ($('#printArea .r3')) { const pa = $('#printArea'); pa.style.cssText = 'display:block;position:fixed;left:-10000px;top:0'; fitRcpt(pa); pa.style.cssText = '' }
  $('#pageSize').textContent = PV.land ? '@page{size:A4 landscape;margin:0}' : '';
  try { await Promise.race([document.fonts.ready, new Promise(r => setTimeout(r, 2000))]) } catch (e) { }   // 等字型載好再印
  window.print();
  if (PV.onPrint) PV.onPrint();
};

/* 憑證列印：預設勾還沒印的，印過的可自己勾回來補印 */
const VP = { batch: 1, chosen: new Set(), open: innerWidth >= 1000 };
$('#pSide').addEventListener('toggle', e => { if (e.target.tagName === 'DETAILS') VP.open = e.target.open }, true);
function startVoucherPrint() {
  const { y, m } = SEL_M.vou, l = printableOf(y, m);
  VP.chosen = new Set(l.filter(v => !v.printed).map(v => v.no));
  VP.batch = l.some(v => isWB(v) && VP.chosen.has(v.no)) || !l.some(v => !isWB(v) && VP.chosen.has(v.no)) ? 1 : 2;
  showVP();
}
function showVP(keep) {
  const { y, m } = SEL_M.vou, l = printableOf(y, m), inB = l.filter(v => VP.batch === 1 ? isWB(v) : !isWB(v));
  const cnt = b => l.filter(v => (b === 1 ? isWB(v) : !isWB(v)) && VP.chosen.has(v.no)).length;
  const selV = inB.filter(v => VP.chosen.has(v.no));
  const tools = `<div class="chips" role="group" aria-label="選擇批次">${[[1, `第 1 批：委辦費・一般紙 ${cnt(1)} 張`], [2, `第 2 批：其他來源・色紙 ${cnt(2)} 張`]].map(([k, t]) => `<button type="button" class="chip" aria-pressed="${VP.batch === k}" data-batch="${k}">${t}</button>`).join('')}</div>
   <p class="hint" style="font-size:15px;margin-top:8px">${VP.batch === 1 ? '這一批用一般紙。' : `印這一批前，請在影印機放 <b>${cnt(2)} 張色紙</b>。`}</p>`;
  const side = `<details class="pickbox" ${VP.open ? 'open' : ''}><summary>要印哪幾張（已勾 ${selV.length}，共 ${inB.length} 張）</summary>
   <p class="hint" style="font-size:14px">還沒印的已先勾好；要補印的，把它勾起來。</p>
   <div class="pickscroll">${inB.map(v => `<div class="pickrow" data-idx="${selV.indexOf(v)}"><label class="check"><input type="checkbox" data-vpick="${esc(v.no)}" ${VP.chosen.has(v.no) ? 'checked' : ''}><span><b>${esc(v.no)}</b> ${esc(v.desc)}<br><span class="meta" style="display:inline">${v.printed ? '已印 ' + esc(v.printedAt) : '還沒印'}・${fmt(v.amount)} 元</span></span></label>${VP.chosen.has(v.no) ? `<button type="button" class="edit" data-jump="${selV.indexOf(v)}">看</button>` : ''}</div>`).join('') || '<p class="hint">這一批沒有憑證。</p>'}</div></details>`;
  openPreview({
    title: `列印憑證（${y} 年 ${m} 月）`, pages: selV.map(v => voucherSheet(v)), tools, side, keep,
    goText: VP.batch === 1 ? `列印第 1 批（${selV.length} 張）` : `列印第 2 批（${selV.length} 張色紙）`,
    onPrint: () => {
      store.batch(selV.map(v => ({ c: 'vouchers', id: v.no, update: { printed: true, printedAt: TODAY, amountPrinted: null, notePrinted: null } }))).catch(fail());
      selV.forEach(v => VP.chosen.delete(v.no));
      if (VP.batch === 1 && cnt(2)) { VP.batch = 2; toast(`第 1 批已印好。接著印第 2 批，請先放 ${cnt(2)} 張色紙。`); }
      else toast(`已印 ${selV.length} 張，已標記「已印」。`);
      setTimeout(() => showVP(), 0);
    }
  });
}

/* ===== 新增／修改發票 ===== */
let editId = null, MODE = ls.get('gongtuo.mode') || 'normal';
function vendorsList() { $('#vendors').innerHTML = [...new Set(invoices().filter(i => i.payer !== '主任').map(i => i.payer))].map(v => `<option value="${esc(v)}">`).join('') }
function fillInvForm(x) {
  const y = $('#iY'), m = $('#iM'), d = $('#iD'), c = $('#iCat');
  y.innerHTML = [CY - 1, CY].map(v => `<option value="${v}">民國 ${v} 年</option>`).join('');
  m.innerHTML = Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}">${i + 1} 月</option>`).join('');
  d.innerHTML = '<option value="">選日期</option>' + Array.from({ length: 31 }, (_, i) => `<option value="${i + 1}">${i + 1} 日</option>`).join('');
  invKeep = x && !cats().some(g => g.items.includes(x.cat)) ? { cat: x.cat, src: x.src } : null;   // 項目已從清單刪掉的舊發票：保留原本的類別和經費來源
  c.innerHTML = '<option value="">請選類別</option>' + cats().filter(g => g.items.length).map(g => `<optgroup label="${esc(g.src)}">${g.items.map(i => `<option>${esc(i)}</option>`).join('')}</optgroup>`).join('') + (invKeep ? `<option value="${esc(invKeep.cat)}">${esc(invKeep.cat)}（已刪除的項目）</option>` : '') + '<option value="__other">其他（自己新增）</option>';
  $('#iOtherSrc').innerHTML = allSrcs().map(s => `<option>${esc(s)}</option>`).join('');
  $('#iPayer').options[0].textContent = `主任代墊（${N.director || '主任'}）`;
  $('#iPayer').value = x ? (x.payer === '主任' ? '主任' : '廠商') : '主任';
  $('#iVendor').value = x && x.payer !== '主任' ? x.payer : '';
  y.value = x ? x.y : CY; m.value = x ? x.m : CM; d.value = x ? x.d : '';
  c.value = x ? x.cat : ''; $('#iDesc').value = x ? x.desc : ''; $('#iFood').value = x ? x.food : '';
  $('#iQty').value = x ? x.qty : 1; $('#iPrice').value = x ? x.price : ''; $('#iOtherName').value = '';
  lectForm(x && x.lect);
  // 在憑證裡：付款對象、類別（經費來源）不能改，也不能刪，要先取消憑證。
  // 只有結算過（憑證已取消或還沒做）：類別可以改、可以刪，結報清單一起更新；付款對象仍是主任，不能改
  const inV = !!(x && x.voucher), inS = !!(x && x.settled), lk = inV || inS;
  ['iPayer', 'iVendor'].forEach(id => $('#' + id).disabled = lk); $('#iCat').disabled = inV;
  $('#iLock').hidden = !lk;
  if (lk) $('#iLock').textContent = inV ? `這張發票在${lockWhere(x)}裡，付款對象和類別（經費來源）不能改，也不能刪；要改請先到「憑證與列印」取消憑證。改了金額，憑證${inS ? '和結報清單' : ''}會一起更新。`
    : `這張發票已列在${lockWhere(x)}，付款對象不能改。改了類別或金額，結報清單會一起更新；刪除會從結報清單拿掉。`;
  $('#iDel').hidden = !x || inV; $('#invTitle').textContent = x ? '修改發票' : '新增發票';
  const hasLect = cats().some(g => g.items.includes(LECT_CAT));
  $('#iQuickWrap').dataset.ok = hasLect && !inV ? '1' : '';
  syncInv();
}
function syncInv() {
  $('#iVendorWrap').hidden = $('#iPayer').value !== '廠商';
  const cat = $('#iCat').value, other = cat === '__other';
  $('#iOtherWrap').hidden = !other;
  const src = other ? $('#iOtherSrc').value : (cat ? invSrc(cat) : '');
  $('#iSrc').innerHTML = src ? pill(src) : '選了類別會自動帶出';
  $('#iFoodWrap').hidden = cat !== '幼兒食材';
  $('#iLectWrap').hidden = cat !== LECT_CAT; $('#iLectBox').hidden = cat !== LECT_CAT || !$('#iLect').checked;
  $('#iQtyWrap').hidden = !$('#iLectBox').hidden;
  $('#iQuickWrap').hidden = $('#iQuickWrap').dataset.ok !== '1' || !$('#iLectBox').hidden; $('#iPriceLab').textContent = $('#iLectBox').hidden ? '單價（元）' : '金額（元，可以改）';
  if (!$('#iLectBox').hidden) lectCalcLine();
  if (cat === '幼兒食材' && !$('#iDesc').value) $('#iDesc').value = '幼兒食材';
  $('#iTotal').textContent = fmt((+$('#iQty').value || 1) * (+$('#iPrice').value || 0));
}
['iPayer', 'iCat', 'iOtherSrc'].forEach(id => $('#' + id).addEventListener('change', syncInv));
// 講師費：選資格、填時數 → 數量 1、單價＝時薪 × 時數（之後可以手改單價）
function lectForm(l) {
  $('#iLectLv').innerHTML = LECT_LV.map(o => `<label class="check" style="font-weight:400;min-height:44px"><input type="radio" name="iLv" value="${o.k}" ${l && l.lv === o.k ? 'checked' : ''}> ${o.t}　${fmt(lectRate(o.k))} 元／小時</label>`).join('');
  $('#iLect').checked = !!l; $('#iHours').value = l ? l.hours : '';
}
const lectLv = () => (document.querySelector('[name="iLv"]:checked') || {}).value || '';
const lectCalc = () => { const lv = lectLv(), h = +$('#iHours').value; return lv && h > 0 ? Math.round(lectRate(lv) * h) : 0 };
function lectCalcLine() {
  const lv = lectLv(), h = +$('#iHours').value, c = lectCalc(), p = +$('#iPrice').value;
  $('#iLectCalc').textContent = !lv ? '請點選講師資格。' : !(h > 0) ? '請填時數。' : `${fmt(lectRate(lv))} 元 × ${h} 小時 ＝ ${fmt(c)} 元${p && p !== c ? `（金額已手改成 ${fmt(p)} 元）` : ''}`;
}
function lectApply() { const c = lectCalc(); if (c) { $('#iQty').value = 1; $('#iPrice').value = c } syncInv() }
$('#iLect').addEventListener('change', () => { if ($('#iLect').checked) { $('#iQty').value = 1; if (!$('#iDesc').value.trim()) $('#iDesc').value = '講師費'; lectApply() } else syncInv() });
$('#iLectLv').addEventListener('change', lectApply);
$('#iLectQuick').addEventListener('click', () => {          // 一鍵：類別選好、勾講師費、打開資格和時數
  $('#iCat').value = LECT_CAT; $('#iLect').checked = true; $('#iQty').value = 1;
  if (!$('#iDesc').value.trim()) $('#iDesc').value = '講師費';
  lectApply(); $('#iLectBox').scrollIntoView({ block: 'nearest' });
});
$('#iHours').addEventListener('input', lectApply);
$('#iHours').addEventListener('invalid', e => { e.preventDefault(); toast('時數請以 0.5 小時為單位，例如 1、1.5、2。') });   // 不用瀏覽器內建的提示泡泡，改用同一句中文
['iQty', 'iPrice'].forEach(id => $('#' + id).addEventListener('input', syncInv));
function addCategory(name, src) {
  const cs = structuredClone(cats()); const g = cs.find(g => g.src === src);
  if (g) { if (g.items.includes(name)) return; g.items.push(name) } else cs.push({ src, items: [name] });
  store.setSettings({ cats: cs }).catch(fail());
}
// 可以刪的：委辦費-業務費的細項（01 號除外）、自己加的經費來源和類別。餐點、團保、行管費這些系統用到的不給刪
const canDelCat = (src, x) => x !== N.firstItem;
// 刪除類別：只從選單拿掉，已經記過的發票、憑證照舊。01 號的項目不能刪（人事費頁要用）
function delCategory(src, name, btn) {
  const used = S().invoices.filter(x => !x.deleted && x.cat === name).length, bud = +(N.budget || {})[name] || 0;
  const warn = [used ? `已經有 ${used} 張發票用這個項目，舊的發票不受影響，但之後新增發票選不到。` : '', bud ? `這個項目有填預算 ${fmt(bud)} 元，刪除後預算加總會少這一筆，請記得到「委辦費預算」重新分配。` : ''].filter(Boolean).join('');
  ask('你確定要刪除此經費來源嗎？', `<p class="hint">要刪除「${esc(name)}」（${esc(src)}）。${warn}</p><p class="hint">刪錯了可以按提示上的「復原」，或再用「＋ 新增類別」加回來。</p>`, () => {
    const before = structuredClone(cats());
    const cs = before.map(g => g.src === src ? { ...g, items: g.items.filter(x => x !== name) } : g).filter(g => g.items.length || !isCustomSrc(g.src));
    store.setSettings({ cats: cs }).catch(fail());
    if (dirty && btn) btn.closest('.chip')?.remove();          // 設定頁有沒存的修改時畫面不會重畫，先自己拿掉
    toast(`已刪除「${name}」。`, () => { store.setSettings({ cats: before }).catch(fail()); toast('已復原') });
  }, '刪除', 'btn primary');
}
// 已做成憑證或已結算的發票在哪裡
function lockWhere(x) {
  const v = x.voucher && S().vouchers.find(v => v.no === x.voucher), st = x.settled && S().settlements.find(s => s.id === x.settled);
  return [v ? `憑證 ${v.no}${v.printed ? '（已印）' : ''}` : '', st ? `${st.m} 月第 ${st.n} 次結報清單` : ''].filter(Boolean).join('和') || '憑證';
}
function openEditInv(id) { editId = id; vendorsList(); fillInvForm(S().invoices.find(x => x.id === id)); $('#dlgInv').showModal() }
// 修改發票：已做成憑證或已結算的先說明改了會一起更新什麼
function editInvGuard(id) {
  const x = S().invoices.find(i => i.id === id); if (!x) return;
  if (!x.voucher && !x.settled) return openEditInv(id);
  const what = [x.voucher && '憑證金額', x.settled && '結報清單', '年度經費報表'].filter(Boolean).join('、');
  ask(x.voucher ? `這張發票在憑證 ${x.voucher} 裡` : '這張發票已經結算', `<p class="hint">這張發票在${lockWhere(x)}裡。改了金額後，${what}會一起更新，編號不變。</p><p class="hint">紙本已經手改的話不用重印；要重印也可以，${x.voucher ? '到「更多 → 憑證與列印」按那張的「列印」' : ''}${x.voucher && x.settled ? '，' : ''}${x.settled ? '到「更多 → 零用金結算 → 已結算」按「列印」' : ''}。</p>`, () => { setTimeout(() => openEditInv(id)) }, '繼續修改');
}
// 已做成憑證或已結算的發票改了之後：憑證金額、結報清單一起更新。回傳要告訴使用者的變動
function updateLockedInvoice(id, doc) {
  const old = S().invoices.find(x => x.id === id), nx = { ...old, ...doc }, ops = [{ c: 'invoices', id, update: doc }], msg = [];
  const v = old.voucher && S().vouchers.find(v => v.no === old.voucher);
  if (v) {
    const v2 = v.split2 && S().vouchers.find(x => x.no === v.split2 && !x.deleted);
    const amount = (v.ids || []).reduce((a, i) => a + (i === id ? amt(nx) : amt(S().invoices.find(x => x.id === i) || {})), 0) - (v2 ? +v2.amount || 0 : 0);
    if (amount !== v.amount) {
      ops.push({ c: 'vouchers', id: v.no, update: { amount, ...(v.printed && v.amountPrinted == null ? { amountPrinted: v.amount } : {}) } });
      msg.push(`憑證 ${v.no} 改成 ${fmt(amount)} 元（原 ${fmt(v.amount)} 元）`);
    }
  }
  const st = old.settled && S().settlements.find(s => s.id === old.settled);
  const same = r => r && r.m === old.m && r.d === old.d && r.cat === old.cat && r.desc === old.desc && +r.qty === +old.qty && +r.price === +old.price;
  let i = st ? (st.ids || []).indexOf(id) : -1;                  // 清單的列和 ids 同順序；對不上時用原本的內容找
  if (st && !same(st.rows[i])) i = st.rows.findIndex(same);
  if (st && i >= 0) {
    const rows = st.rows.map((r, k) => k === i ? { ...r, m: nx.m, d: nx.d, cat: nx.cat, desc: nx.desc, qty: nx.qty, price: nx.price } : r), total = rows.reduce((a, r) => a + amt(r), 0);
    ops.push({ c: 'settlements', id: st.id, update: { rows, total } });
    if (total !== st.total) msg.push(`${st.m} 月第 ${st.n} 次結報清單改成 ${fmt(total)} 元（原 ${fmt(st.total)} 元）`);
  }
  store.batch(ops).catch(fail());
  return msg.join('；');
}
function saveInvoice(data, id) {
  const doc = { ...data, ym: ymNum(data.y, data.m) };
  if (id) return store.update('invoices', id, doc).catch(fail());
  const nid = store.newId('invoices');
  return store.set('invoices', nid, { ...doc, voucher: null, settled: null, deleted: false, createdAt: Date.now() }, false).catch(fail());
}
$('#fInv').addEventListener('submit', e => {
  const payer = $('#iPayer').value === '主任' ? '主任' : $('#iVendor').value.trim();
  let cat = $('#iCat').value; const d = +$('#iD').value, price = +$('#iPrice').value, desc = $('#iDesc').value.trim();
  const y = +$('#iY').value, m = +$('#iM').value, isLect = cat === LECT_CAT && $('#iLect').checked, hrs = +$('#iHours').value;
  let msg = '';
  if (!payer) msg = '請填廠商名稱。'; else if (!d) msg = '請選發票日期。'; else if (d > daysIn(y, m)) msg = `${m} 月沒有 ${d} 日，請再確認日期。`; else if (!cat) msg = '請選類別。';
  else if (cat === '__other' && !$('#iOtherName').value.trim()) msg = '請填新類別名稱。'; else if (!desc) msg = '請填內容。';
  else if (isLect && !lectLv()) msg = '請點選講師資格。'; else if (isLect && (!(hrs > 0) || Math.round(hrs * 2) !== hrs * 2)) msg = '時數請以 0.5 小時為單位，例如 1、1.5、2。';
  else if (!(price > 0)) msg = isLect ? '金額要大於 0。' : '單價要大於 0。';
  if (msg) { e.preventDefault(); toast(msg); return }
  let src;
  if (cat === '__other') { cat = $('#iOtherName').value.trim(); src = $('#iOtherSrc').value; addCategory(cat, src) } else src = invSrc(cat);
  const doc = { y, m, d, payer, cat, src, desc, qty: isLect ? 1 : +$('#iQty').value || 1, price, food: cat === '幼兒食材' ? $('#iFood').value.trim() : '', lect: isLect ? { lv: lectLv(), rate: lectRate(lectLv()), hours: hrs } : null };
  const old = editId && S().invoices.find(x => x.id === editId);
  if (old && (old.voucher || old.settled)) { const c = updateLockedInvoice(editId, { ...doc, ym: ymNum(y, m) }); return toast(c ? `已儲存。${c}。` : '已儲存。') }
  saveInvoice(doc, editId);
  toast(editId ? '已儲存' : payer === '主任' ? '已儲存，也列進零用金清單了。' : '已儲存。');
});
$('#iDel').onclick = () => {
  const id = editId, x = S().invoices.find(i => i.id === id), st = x && x.settled && S().settlements.find(s => s.id === x.settled);
  if (st) {          // 結算過的發票：從結報清單拿掉，總額跟著改
    const i = (st.ids || []).indexOf(id), rows = st.rows.filter((_, k) => k !== i), ids = st.ids.filter(v => v !== id), total = rows.reduce((a, r) => a + amt(r), 0);
    return ask('刪除這張發票', `<p class="hint">這張發票列在${st.m} 月第 ${st.n} 次結報清單。刪除後清單會拿掉這一張，總額從 ${fmt(st.total)} 元改成 ${fmt(total)} 元，紙本請手改或重印。</p><p class="hint">發票放進垃圾桶 30 天，可以救回（救回後回到零用金清單，要重新結算）。</p>`, () => {
      $('#dlgInv').close(); sel.delete(id);
      store.batch([{ c: 'invoices', id, update: { deleted: true, deletedAt: Date.now(), settled: null } }, { c: 'settlements', id: st.id, update: { rows, ids, total } }]).catch(fail('沒有刪除成功，請再試一次。'));
      toast(`已刪除，${st.m} 月第 ${st.n} 次結報清單改成 ${fmt(total)} 元。`, () => { store.batch([{ c: 'invoices', id, update: { deleted: false, deletedAt: null, settled: st.id } }, { c: 'settlements', id: st.id, update: { rows: st.rows, ids: st.ids, total: st.total } }]).catch(fail()); toast('已復原') });
    }, '刪除', 'btn danger');
  }
  $('#dlgInv').close(); sel.delete(id);
  store.update('invoices', id, { deleted: true, deletedAt: Date.now() }).catch(fail('沒有刪除成功，請再試一次。'));
  toast('已刪除，30 天內可以在垃圾桶救回。', () => { store.update('invoices', id, { deleted: false, deletedAt: null }).catch(fail()); toast('已復原') });
};

/* 一步一步模式 */
const W = {};
function openWiz() {
  Object.assign(W, { step: 0, payer: '', vendor: '', y: CY, m: CM, d: 0, cat: '', src: '', desc: '', food: '', qty: 1, price: '', err: '', done: false, other: false, otherName: '', otherSrc: '營運收入支應-業務費' });
  vendorsList(); wizRender(); if (!$('#dlgWiz').open) $('#dlgWiz').showModal();
}
const wizSteps = () => ['payer', ...(W.payer === '廠商' ? ['vendor'] : []), 'date', 'cat', 'what', 'money', 'confirm'];
function wizSummary() {
  return `<dl class="sumlist"><dt>誰付的</dt><dd>${W.payer === '主任' ? '主任代墊（' + esc(N.director || '主任') + '）' : esc(W.vendor)}</dd>
  <dt>日期</dt><dd>${W.y} 年 ${W.m} 月 ${W.d} 日</dd>
  <dt>類別</dt><dd>${esc(W.cat)}<br>${pill(W.src)}</dd>
  <dt>${W.cat === '幼兒食材' ? '食材' : '品名'}</dt><dd>${esc(W.cat === '幼兒食材' ? W.food : W.desc)}</dd>
  <dt>金額</dt><dd>${W.cat === LECT_CAT && W.lectOn ? `講師費（${lectLvName(W.lv)}，${W.hours} 小時）` : W.qty > 1 ? `${W.qty} × ${fmt(W.price)} = ` : ''}${fmt(W.qty * W.price)} 元</dd></dl>`;
}
function wizRender() {
  const steps = wizSteps(), key = W.done ? 'done' : steps[W.step], n = steps.length;
  const err = W.err ? `<p class="err" role="alert">${esc(W.err)}</p>` : '';
  const inv_ = W.err ? 'class="invalid"' : '';
  const next = '<div class="actions"><button type="button" class="btn primary" data-wiz="next" style="min-height:52px;min-width:140px;font-size:18px">下一步</button></div>';
  let b = '';
  switch (key) {
    case 'payer': b = `<h2>這張發票是誰付的錢？</h2><div class="bigopts">
      <button type="button" class="bigopt" data-wiz="payer" data-v="主任" aria-pressed="${W.payer === '主任'}"><span>主任代墊<br><small>${esc(N.director || '主任')}先付，會列進零用金</small></span><span aria-hidden="true">›</span></button>
      <button type="button" class="bigopt" data-wiz="payer" data-v="廠商" aria-pressed="${W.payer === '廠商'}"><span>付給廠商<br><small>直接付款給店家</small></span><span aria-hidden="true">›</span></button></div>`; break;
    case 'vendor': b = `<h2>付給哪一家廠商？</h2><label>廠商名稱<input type="text" id="wVendor" list="vendors" value="${esc(W.vendor)}" placeholder="例如：清涼冷氣工程行" ${inv_}></label>${err}${next}`; break;
    case 'date': {
      const dim = daysIn(W.y, W.m);
      b = `<h2>發票上的日期是哪一天？</h2><div class="srcline" style="font-size:17px">民國 ${W.y} 年 <select id="wM" style="width:auto;font-size:17px" aria-label="月份">${Array.from({ length: 12 }, (_, i) => `<option value="${i + 1}" ${W.m === i + 1 ? 'selected' : ''}>${i + 1} 月</option>`).join('')}</select>　點一下日期</div>
      <div class="daygrid">${Array.from({ length: dim }, (_, i) => `<button type="button" data-wiz="day" data-v="${i + 1}" aria-pressed="${W.d === i + 1}">${i + 1}</button>`).join('')}</div>`; break;
    }
    case 'cat': b = `<h2>買的是哪一類？</h2><div style="display:flex;flex-direction:column;gap:6px"><div class="title">常用</div><div class="catgrid">${COMMON.filter(i => cats().some(g => g.items.includes(i))).map(i => `<button type="button" data-wiz="cat" data-v="${esc(i)}" aria-pressed="${W.cat === i && !(i === LECT_CAT && W.lectOn)}">${esc(i)}</button>`).join('')}${cats().some(g => g.items.includes(LECT_CAT)) ? `<button type="button" data-wiz="cat" data-v="__lect" aria-pressed="${W.cat === LECT_CAT && !!W.lectOn}">講師費（按時數算）</button>` : ''}</div></div><p class="hint" style="font-size:15px">找不到的話，往下看全部類別。</p>${cats().filter(g => g.items.length).map(g => `<div style="display:flex;flex-direction:column;gap:6px"><div>${pill(g.src)}</div><div class="catgrid">${g.items.map(i => `<button type="button" data-wiz="cat" data-v="${esc(i)}" aria-pressed="${W.cat === i}">${esc(i)}</button>`).join('')}</div></div>`).join('')}
      <div class="catgrid"><button type="button" data-wiz="cat" data-v="__other" aria-pressed="${W.other}">其他（自己新增）</button></div>
      ${W.other ? `<label>新類別名稱<input type="text" id="wOther" value="${esc(W.otherName)}" ${inv_}></label><label>經費來源<select id="wOtherSrc">${Object.keys(SRC_CLS).map(s => `<option ${s === W.otherSrc ? 'selected' : ''}>${s}</option>`).join('')}</select></label>${err}${next}` : ''}`; break;
    case 'what': b = W.cat === '幼兒食材'
      ? `<h2>這張幼兒食材的發票買了哪些食材？</h2><label>食材（用頓號分開，會列在食材費統計）<input type="text" id="wFood" value="${esc(W.food)}" placeholder="例如：豬瘦絞肉、絲瓜" ${inv_}></label>${err}${next}`
      : `<h2>買了什麼？</h2><label>品名（會寫在憑證和結報清單上）<input type="text" id="wDesc" value="${esc(W.desc)}" placeholder="例如：光泉豆漿" ${inv_}></label>${err}${next}`; break;
    case 'money': if (W.cat === LECT_CAT) { b = wizLect(err, next); break }
      b = `<h2>多少錢？</h2><div class="two"><label>數量<input type="number" inputmode="numeric" id="wQty" value="${W.qty}" min="1"></label><label>單價（元）<input type="number" inputmode="numeric" id="wPrice" value="${W.price}" placeholder="0" ${inv_}></label></div><div class="totalline"><span>總價</span><b id="wTotal">${fmt((+W.qty || 1) * (+W.price || 0))}</b></div>${err}${next}`; break;
    case 'confirm': b = `<h2>請確認，沒問題就按「儲存」</h2>${wizSummary()}<p class="hint" style="font-size:15px">要改哪一項，按左上角「‹ 上一步」回去改。</p><div class="actions"><button type="button" class="btn primary" data-wiz="save" style="min-height:52px;min-width:140px;font-size:18px">儲存</button></div>`; break;
    case 'done': b = `<div class="donecheck" aria-hidden="true">✓</div><h2 style="text-align:center;justify-content:center">已儲存</h2>${wizSummary()}<p class="hint" style="font-size:15px">${W.payer === '主任' ? '也已經列進零用金結報清單。' : '付給廠商的發票不會列進零用金。'}</p>
      <div class="actions"><button type="button" class="btn" data-wiz="close">完成</button><button type="button" class="btn primary" data-wiz="again">再新增一張</button></div>`; break;
  }
  $('#wizBody').innerHTML = `<div class="wiztop">${W.step > 0 && !W.done ? '<button type="button" class="back" data-wiz="back">‹ 上一步</button>' : ''}<span class="prog">${W.done ? '' : `第 ${W.step + 1} 步，共 ${n} 步`}</span>${W.done ? '' : '<button type="button" class="btn" data-wiz="close">關閉</button>'}</div>${b}`;
  const f = $('#wizBody input'); if (f && !('ontouchstart' in window)) f.focus();
}
function wizNext() {
  const key = wizSteps()[W.step]; W.err = '';
  if (key === 'vendor') { W.vendor = $('#wVendor').value.trim(); if (!W.vendor) W.err = '請填廠商名稱。' }
  if (key === 'cat') { W.otherName = $('#wOther').value.trim(); W.otherSrc = $('#wOtherSrc').value; if (!W.otherName) W.err = '請填新類別名稱。'; else { W.cat = W.otherName; W.src = W.otherSrc } }
  if (key === 'what') { if (W.cat === '幼兒食材') { W.food = $('#wFood').value.trim(); W.desc = '幼兒食材'; if (!W.food) W.err = '請填這張發票買了哪些食材。' } else { W.desc = $('#wDesc').value.trim(); if (!W.desc) W.err = '請填品名。' } }
  if (key === 'money') {
    if (W.cat === LECT_CAT && W.lectOn) {
      W.hours = +$('#wHours').value; W.qty = 1; W.price = +$('#wPrice').value || 0;
      if (!W.lv) W.err = '請點選講師資格。'; else if (!(W.hours > 0) || Math.round(W.hours * 2) !== W.hours * 2) W.err = '時數請以 0.5 小時為單位，例如 1、1.5、2。'; else if (!(W.price > 0)) W.err = '金額要大於 0。';
    } else { W.qty = +$('#wQty').value || 1; W.price = +$('#wPrice').value || 0; if (!(W.price > 0)) W.err = '請填單價，要大於 0。' }
  }
  if (!W.err) W.step++;
  wizRender();
}
// 一步一步模式的講師費：先選是不是講師費，再點資格、填時數，金額自動算（可以改）
function wizLect(err, next) {
  const on = W.lectOn, calc = W.lv && W.hours > 0 ? Math.round(lectRate(W.lv) * W.hours) : 0;
  return `<h2>多少錢？</h2><div class="catgrid"><button type="button" data-wiz="lecton" data-v="1" aria-pressed="${on}">講師費（按時數算）</button><button type="button" data-wiz="lecton" data-v="0" aria-pressed="${!on}">其他研習費用</button></div>
   ${on ? `<div class="title" style="margin-top:8px">講師資格</div><div class="catgrid">${LECT_LV.map(o => `<button type="button" data-wiz="lv" data-v="${o.k}" aria-pressed="${W.lv === o.k}">${o.t}<br>${fmt(lectRate(o.k))} 元／小時</button>`).join('')}</div>
   <div class="two"><label>時數（0.5 小時為單位）<input type="number" inputmode="decimal" step="0.5" min="0.5" id="wHours" value="${W.hours || ''}"></label><label>金額（元，可以改）<input type="number" inputmode="numeric" id="wPrice" value="${W.price || calc || ''}"></label></div>
   <p class="hint" style="font-size:15px" id="wLectCalc">${W.lv && W.hours > 0 ? `${fmt(lectRate(W.lv))} 元 × ${W.hours} 小時 ＝ ${fmt(calc)} 元` : '點選資格、填時數，金額會自動算。'}</p>`
    : `<div class="two"><label>數量<input type="number" inputmode="numeric" id="wQty" value="${W.qty}" min="1"></label><label>單價（元）<input type="number" inputmode="numeric" id="wPrice" value="${W.price}" placeholder="0"></label></div><div class="totalline"><span>總價</span><b id="wTotal">${fmt((+W.qty || 1) * (+W.price || 0))}</b></div>`}${err}${next}`;
}
function wizClick(t) {
  const a = t.dataset.wiz, v = t.dataset.v;
  if (a === 'back') { W.step--; W.err = ''; return wizRender() }
  if (a === 'close') { $('#dlgWiz').close(); return render() }
  if (a === 'again') { return openWiz() }
  if (a === 'payer') { W.payer = v; W.step++; return wizRender() }
  if (a === 'day') { W.d = +v; W.step++; return wizRender() }
  if (a === 'cat' && v === '__lect') { W.other = false; W.cat = LECT_CAT; W.src = srcOf(LECT_CAT); W.lectOn = true; W.qty = 1; if (!W.desc) W.desc = '講師費'; W.step++; return wizRender() }
  if (a === 'cat') { if (v === '__other') { W.other = true; W.err = ''; return wizRender() } W.other = false; W.cat = v; W.src = srcOf(v); if (v === '幼兒食材') W.desc = '幼兒食材'; W.step++; return wizRender() }
  if (a === 'lecton') { W.lectOn = v === '1'; if (W.lectOn) W.qty = 1; W.err = ''; return wizRender() }
  if (a === 'lv') { W.lv = v; const h = +($('#wHours') || {}).value || W.hours; W.hours = h; if (h > 0) W.price = Math.round(lectRate(v) * h); W.err = ''; return wizRender() }
  if (a === 'next') return wizNext();
  if (a === 'save') {
    if (W.other) addCategory(W.cat, W.src);
    saveInvoice({ lect: W.cat === LECT_CAT && W.lectOn ? { lv: W.lv, rate: lectRate(W.lv), hours: W.hours } : null, y: W.y, m: W.m, d: W.d, payer: W.payer === '主任' ? '主任' : W.vendor, cat: W.cat, src: W.src, desc: W.desc, qty: W.qty, price: W.price, food: W.cat === '幼兒食材' ? W.food : '' });
    W.done = true; return wizRender();
  }
}
$('#dlgWiz').addEventListener('change', e => { if (e.target.id === 'wM') { W.m = +e.target.value; if (W.d > daysIn(W.y, W.m)) W.d = 0; wizRender() } });
$('#dlgWiz').addEventListener('input', e => {
  if (e.target.id === 'wHours') {          // 講師費：改時數就重算金額
    W.hours = +e.target.value; const c = W.lv && W.hours > 0 ? Math.round(lectRate(W.lv) * W.hours) : 0;
    if (c) { W.price = c; $('#wPrice').value = c; $('#wLectCalc').textContent = `${fmt(lectRate(W.lv))} 元 × ${W.hours} 小時 ＝ ${fmt(c)} 元` }
    return;
  }
  if (e.target.id === 'wQty' || e.target.id === 'wPrice') { const t = $('#wTotal'); if (t) t.textContent = fmt((+$('#wQty').value || 1) * (+$('#wPrice').value || 0)) }
});
$('#dlgWiz').addEventListener('keydown', e => { if (e.key === 'Enter' && !e.isComposing && e.target.tagName === 'INPUT') { e.preventDefault(); wizNext() } });

/* ===== 合併成憑證 ===== */
const autoDesc = list => { const cat = list[0].cat; if (cat === '幼兒食材') return '幼兒食材'; if (/外聘督導/.test(cat)) return [...new Set(list.map(x => `${x.m}/${x.d}${x.desc}`))].join('、'); return cat + '：' + [...new Set(list.map(x => x.desc))].join('、'); };
/* 委辦業務費超支防呆（Hedy 11/23）：建立憑證時那一項會變負數，就要先選「從其他項目挪錢」或「拆成兩張憑證」
   （委辦那張付到剩餘為止、發票貼這張；營運收入支應-業務費那張付超出的部分，類別沿用、編號接下一號）。不能照樣建立。
   自動處理（Ken 12/04）：委辦業務費只剩「一個項目」還有錢時不用選，直接幫忙處理——
   這個項目就是有錢的那項 → 自動拆單；這個項目沒錢、另外剛好一項有錢 → 先自動把那項的錢挪過來，不夠再拆單；
   每一項都沒錢 → 整張改由營運收入支應付。兩項以上各剩一點時，照原本自己挪錢或選拆單。 */
let MG = null;
function mergeGuardCalc(list) {
  const f = list[0];
  return f && f.src === '委辦費-業務費' ? guardCalc(f.cat, list.reduce((a, x) => a + amt(x), 0)) : null;
}
// 某個委辦業務費項目要付 total 元時，預算夠不夠、要怎麼處理（建立憑證、116 年起的代班薪資共用）
function guardCalc(cat, total) {
  if (outNow().includes(cat)) return { cat, total, left: 0, over: total, split: true, auto: 'whole', none: true };          // 今年沒編預算的：移走以前記的發票、代班薪資，整張由營運收入支應付
  if (!+N.wbBizTotal || !wbItems().includes(cat)) return null;
  const left = wbLeft(cat); if (total <= left) return null;
  const g = { cat, total, left: Math.max(0, left), over: total - Math.max(0, left), split: false, auto: '' };
  const rich = wbItems().filter(k => wbLeft(k) > 0);
  if (left > 0 && rich.length === 1) { g.split = true; g.auto = 'split' }
  else if (left <= 0 && !rich.length) { g.split = true; g.auto = 'whole' }
  else if (left <= 0 && rich.length === 1) {
    const mv = Math.min(wbLeft(rich[0]), total);
    Object.assign(g, { split: true, auto: 'move', moveFrom: rich[0], moveAmt: mv, left: mv, over: total - mv });
  }
  return g;
}
// 同一個項目今年第一張改由營運收入支應付的（整張或拆單）才寫備註說明原因，之後的不用再寫（12/30）；取消的不算
const outNote = (g, word) => S().vouchers.some(v => !v.deleted && v.y === CY && v.cat === g.cat && v.src === '營運收入支應-業務費' && (v.srcFrom || v.splitOf)) ? ''
  : `委辦費-業務費「${g.cat}」${g.none ? '今年未編預算' : '已無餘額'}，${word}由營運收入支應-業務費支付。`;
function mergeGuardShow() {
  const box = $('#mGuard'), go = $('#mGo'), list = [...sel].map(id => S().invoices.find(x => x.id === id)).filter(Boolean);
  const keep = MG && MG.split; MG = mergeGuardCalc(list); if (MG && keep) MG.split = true;
  box.hidden = !MG;
  if (!MG) { go.removeAttribute('aria-disabled'); go.textContent = '建立憑證'; $('#mNo').textContent = nextNo(); return }
  const n1 = nextNo(), n2 = nextNo(CY, CM, [n1]), whole = MG.left <= 0;
  if (MG.auto) {
    const mvLine = MG.auto === 'move' ? `<div>先從「${esc(MG.moveFrom)}」挪 <b>${fmt(MG.moveAmt)}</b> 元到「${esc(MG.cat)}」（挪用紀錄在「報表」，可以還原）</div>` : '';
    const plan = whole ? `<div>${esc(n1)}　營運收入支應-業務費　<b>${fmt(MG.total)}</b>（類別「${esc(MG.cat)}」，發票貼這張）</div>`
      : MG.over <= 0 ? `<div>${esc(n1)}　委辦費-業務費　<b>${fmt(MG.total)}</b></div>`
      : `<div>${esc(n1)}　委辦費-業務費　<b>${fmt(MG.left)}</b>（發票貼這張）</div><div>${esc(n2)}　營運收入支應-業務費　<b>${fmt(MG.over)}</b>（類別「${esc(MG.cat)}」）</div>`;
    const why = MG.none ? `「${esc(MG.cat)}」今年沒有編委辦預算，這張整張改由營運收入支應付。` : MG.auto === 'whole' ? '委辦業務費每一項都沒有餘額了，這張整張改由營運收入支應付。'
      : MG.auto === 'move' ? `「${esc(MG.cat)}」已經沒有餘額，委辦業務費只剩「${esc(MG.moveFrom)}」還有 ${fmt(wbLeft(MG.moveFrom))} 元，已自動處理：`
      : `「${esc(MG.cat)}」只剩 ${fmt(MG.left)} 元，這張 ${fmt(MG.total)} 元，已自動拆成兩張：`;
    box.innerHTML = `<b>${why}</b><div class="mgplan">${mvLine}${plan}</div>`;
    go.textContent = whole ? '建立憑證（營運收入支應）' : MG.over > 0 ? '建立兩張憑證' : '建立憑證';
    go.removeAttribute('aria-disabled'); return;
  }
  box.innerHTML = `<b>${esc(MG.cat)}${whole ? '已經沒有餘額' : `只剩 ${fmt(MG.left)} 元`}，這張 ${fmt(MG.total)} 元，做了會超支 ${fmt(MG.over)} 元。</b>請先選一種處理方式：
   <div class="mgopts"><button type="button" class="btn" id="mgMove">從其他項目挪錢</button><button type="button" class="btn" id="mgSplit" aria-pressed="${MG.split}">${MG.split ? '✓ ' : ''}${whole ? '整張改由營運收入支應付' : '拆成兩張憑證'}</button></div>
   ${MG.split ? `<div class="mgplan">${whole ? `<div>${esc(n1)}　營運收入支應-業務費　<b>${fmt(MG.total)}</b>（類別「${esc(MG.cat)}」，發票貼這張）</div>` : `<div>${esc(n1)}　委辦費-業務費　<b>${fmt(MG.left)}</b>（發票貼這張）</div><div>${esc(n2)}　營運收入支應-業務費　<b>${fmt(MG.over)}</b>（類別「${esc(MG.cat)}」）</div>`}</div>` : ''}`;
  go.textContent = MG.split ? (whole ? '建立憑證（營運收入支應）' : '建立兩張憑證') : '建立憑證';
  if (MG.split) go.removeAttribute('aria-disabled'); else go.setAttribute('aria-disabled', 'true');
}
// 只剩一項有錢時，自動把那項的錢挪到要付的項目（挪用紀錄標「建立憑證時自動挪用」，可以還原）
function autoMove(g) {
  const B = { ...(N.budget || {}) }; B[g.moveFrom] = (+B[g.moveFrom] || 0) - g.moveAmt; B[g.cat] = (+B[g.cat] || 0) + g.moveAmt;
  return store.setSettings({ budget: B, wbMoves: [...(N.wbMoves || []), { id: Date.now().toString(36), y: CY, date: TODAY, from: g.moveFrom, to: g.cat, amount: g.moveAmt, auto: true }] });
}
/* 116 年起代班薪資記「委辦費-業務費」，項目「臨時/代理人員工資」（116 年經費支應表，Ken 12/07）；115 年以前照舊記人事費。
   一樣在人事費頁新增、只打金額；委辦業務費不夠時和其他業務費一樣：只剩一項有錢就自動挪用、拆單，都沒錢整筆改營運收入支應-業務費 */
let HG = null;
function hrGuardShow(y, m) {
  const box = $('#hrGuard'); if (!box) return;
  const a = +$('#hrAmt').value || 0, keep = HG && HG.split;
  HG = y === CY && a > 0 && (N.budget || {})[SUB_CAT] != null ? guardCalc(SUB_CAT, a) : null;   /* 還沒填這項預算時不擋，只提醒 */ if (HG && keep) HG.split = true;
  box.hidden = !HG; if (!HG) return;
  const n1 = nextNo(y, m), n2 = nextNo(y, m, [n1]), whole = HG.left <= 0;
  const plan = !HG.split ? '' : `<div class="mgplan">${HG.auto === 'move' ? `<div>先從「${esc(HG.moveFrom)}」挪 <b>${fmt(HG.moveAmt)}</b> 元到「${esc(SUB_CAT)}」（挪用紀錄在「報表」，可以還原）</div>` : ''}${whole ? `<div>${esc(n1)}　營運收入支應-業務費　<b>${fmt(HG.total)}</b></div>`
    : HG.over <= 0 ? `<div>${esc(n1)}　委辦費-業務費　<b>${fmt(HG.total)}</b></div>` : `<div>${esc(n1)}　委辦費-業務費　<b>${fmt(HG.left)}</b></div><div>${esc(n2)}　營運收入支應-業務費　<b>${fmt(HG.over)}</b></div>`}</div>`;
  const why = HG.none ? `「${esc(SUB_CAT)}」今年沒有編委辦預算，這筆由營運收入支應付。` : HG.auto === 'whole' ? '委辦業務費每一項都沒有餘額了，這筆整筆改由營運收入支應付。'
    : HG.auto === 'move' ? `「${esc(SUB_CAT)}」已經沒有餘額，委辦業務費只剩「${esc(HG.moveFrom)}」還有 ${fmt(wbLeft(HG.moveFrom))} 元，已自動處理：`
    : HG.auto === 'split' ? `「${esc(SUB_CAT)}」只剩 ${fmt(HG.left)} 元，已自動拆成兩張：`
    : `「${esc(SUB_CAT)}」${whole ? '已經沒有餘額' : `只剩 ${fmt(HG.left)} 元`}，會超支 ${fmt(HG.over)} 元。要從其他項目挪錢，請先按取消，到「報表」按「補足」；或是：<div class="mgopts"><button type="button" class="btn" id="hgSplit" aria-pressed="${HG.split}">${HG.split ? '✓ ' : ''}${whole ? '整筆改由營運收入支應付' : '拆成兩張憑證'}</button></div>`;
  box.innerHTML = `<b>${why}</b>${plan}`;
}
async function createSubBiz(y, m, name, a) {
  const g = HG, base = { payee: name, cat: SUB_CAT, hrType: 'sub', desc: `${y}年${m}月代班薪資(${name})` };
  if (!g) return [await createHrVoucher({ ...base, src: '委辦費-業務費', amount: a })];
  const moved = g.auto === 'move' ? `已自動從「${g.moveFrom}」挪 ${fmt(g.moveAmt)} 元到「${SUB_CAT}」。` : '';
  if (moved) await autoMove(g);
  if (g.left <= 0) return [await createHrVoucher({ ...base, src: '營運收入支應-業務費', srcFrom: '委辦費-業務費', amount: a, note: outNote(g, '整筆') })];
  if (g.over <= 0) return [await createHrVoucher({ ...base, src: '委辦費-業務費', amount: a, note: moved })];
  const v1 = await createHrVoucher({ ...base, src: '委辦費-業務費', amount: g.left, note: moved });
  const v2 = await createHrVoucher({ ...base, src: '營運收入支應-業務費', amount: g.over, splitOf: v1.no, note: `與憑證 ${v1.no}（委辦費-業務費）同一筆代班薪資，共 ${fmt(a)} 元，本張支付超出委辦預算的 ${fmt(g.over)} 元。` }, [v1.no]);
  await store.update('vouchers', v1.no, { split2: v2.no, note: [moved, `代班薪資共 ${fmt(a)} 元，其中 ${fmt(g.over)} 元由營運收入支應-業務費支付（憑證 ${v2.no}）。`].filter(Boolean).join('　') });
  return [v1, v2];
}
function openMerge() {
  const list = [...sel].map(id => S().invoices.find(x => x.id === id)).filter(Boolean).sort((a, b) => a.ym - b.ym || a.d - b.d);
  MG = null;
  $('#mNo').textContent = nextNo();
  $('#mPayee').textContent = list[0].payer === '主任' ? `${N.short}公托 ${N.director || '主任'}（主任代墊）` : nurseryPrefix(list[0].payer, ownName(list[0].payer));
  $('#mSrc').innerHTML = pill(list[0].src);
  $('#mDesc').value = autoDesc(list); $('#mNote').value = '';
  $('#mCount').textContent = list.length; $('#mAmt').textContent = fmt(list.reduce((a, x) => a + amt(x), 0));
  mergeGuardShow();
  $('#dlgMerge').showModal();
}
async function createInvVoucher(list, desc, note, ov = {}, extra = []) {
  for (let tries = 0; tries < 3; tries++) {
    const f = list[0], no = nextNo(CY, CM, extra);
    const v = { no, y: CY, m: CM, ym: CYM, payee: f.payer === '主任' ? (N.director || '主任') : f.payer, own: f.payer === '主任', src: f.src, desc, note: note || '', amount: list.reduce((a, x) => a + amt(x), 0), ids: list.map(x => x.id), kind: 'inv', cat: f.cat, printed: false, printedAt: '', deleted: false, createdAt: Date.now(), ...ov };
    try { await store.createVoucher(v, v.ids); return v; }
    catch (e) { if (e.code !== 'taken') throw e; await new Promise(r => setTimeout(r, 600)); }
  }
  throw { code: 'taken-again' };
}
$('#fMerge').addEventListener('submit', e => {
  e.preventDefault();
  const list = [...sel].map(id => S().invoices.find(x => x.id === id)).filter(Boolean).sort((a, b) => a.ym - b.ym || a.d - b.d);
  const btn = $('#mGo');
  if (btn.getAttribute('aria-disabled') === 'true') return toast(MG ? `${MG.cat}的委辦費不夠，請先選「從其他項目挪錢」或「${MG.left <= 0 ? '整張改由營運收入支應付' : '拆成兩張憑證'}」。` : '建立中，請稍候。');
  const desc = $('#mDesc').value.trim(), g = MG && MG.split ? { ...MG } : null, label = btn.textContent; let note = $('#mNote').value.trim();
  btn.setAttribute('aria-disabled', 'true'); btn.textContent = '建立中…';
  const join = (a, b) => [a, b].filter(Boolean).join('　');
  const moved = g && g.auto === 'move' ? `已自動從「${g.moveFrom}」挪 ${fmt(g.moveAmt)} 元到「${g.cat}」。` : '';
  const doMove = () => moved ? autoMove(g) : Promise.resolve();
  if (moved) note = join(note, moved);
  const job = !g ? createInvVoucher(list, desc, note).then(v => [v])
    : moved && g.over <= 0 ? doMove().then(() => createInvVoucher(list, desc, note)).then(v => [v])
    : g.left <= 0 ? createInvVoucher(list, desc, join(note, outNote(g, '整張')), { src: '營運收入支應-業務費', srcFrom: '委辦費-業務費' }).then(v => [v])
    : (async () => {
      await doMove();
      const v1 = await createInvVoucher(list, desc, note, { amount: g.left });
      const v2 = await createInvVoucher(list, desc, join('', `發票正本附於憑證 ${v1.no}（委辦費-業務費）；發票共 ${fmt(g.total)} 元，本張支付超出委辦預算的 ${fmt(g.over)} 元。`), { src: '營運收入支應-業務費', amount: g.over, ids: [], splitOf: v1.no }, [v1.no]);
      await store.update('vouchers', v1.no, { split2: v2.no, note: join(note, `發票共 ${fmt(g.total)} 元，其中 ${fmt(g.over)} 元由營運收入支應-業務費支付（憑證 ${v2.no}）。`) });
      return [v1, v2];
    })();
  job.then(vs => {
    sel.clear(); MG = null; $('#dlgMerge').close(); render();
    const rv = vs.map(v => S().vouchers.find(x => x.no === v.no) || v).find(v => rcvKind(v));
    if (!rv) return toast(`已建立憑證 ${vs.map(v => v.no).join('、')}。要印的時候到「更多 → 憑證與列印」。`);
    askRcvNow(rv, vs);
  })
    .catch(fail('沒有建立成功，請確認網路後再按一次。'))
    .finally(() => { btn.removeAttribute('aria-disabled'); btn.textContent = label === '建立中…' ? '建立憑證' : label });
});
// 建立好要附領據的憑證（講師費、外聘督導費）：當場問要不要填領據並列印，不用再去找按鈕
function askRcvNow(v, vs) {
  const what = rcvKind(v) === 'lect' ? '講師費' : rcvKind(v) === 'ext' ? '外聘督導費' : '這張憑證';
  ask(`已建立憑證 ${vs.map(x => x.no).join('、')}`, `<p class="hint" style="font-size:16px">${what}要附<b>領款收據</b>給領款人簽名，現在就可以填寫並列印。</p>
   <p class="hint" style="font-size:14px">稍後再印：到「憑證與列印」按那張的「列印＋領據」。</p>`, () => { setTimeout(() => printVoucher(S().vouchers.find(x => x.no === v.no) || v)) }, '填領據並列印');
  const c = $('#dlgAsk [data-close]'), old = c.textContent; c.textContent = '稍後再印';
  $('#dlgAsk').addEventListener('close', () => { c.textContent = old }, { once: true });
}
async function createHrVoucher(data, extra = []) {
  for (let tries = 0; tries < 3; tries++) {
    const v = { no: nextNo(SEL_M.staff.y, SEL_M.staff.m, extra), y: SEL_M.staff.y, m: SEL_M.staff.m, ym: ymNum(SEL_M.staff.y, SEL_M.staff.m), kind: 'hr', cat: null, note: '', printed: false, printedAt: '', deleted: false, createdAt: Date.now(), ...data };
    try { await store.createVoucher(v, []); return v; }
    catch (e) { if (e.code !== 'taken') throw e; await new Promise(r => setTimeout(r, 600)); }
  }
  throw { code: 'taken-again' };
}
// 一次建好幾張人事憑證（生日禮金、年終獎金），編號依序接下去
async function createHrBatch(list) {
  const made = [];
  for (const data of list) made.push(await createHrVoucher(data, made.map(v => v.no)));
  return made;
}
/* 生日禮金：設定裡記員工的生日月份（只記月份），那個月儲存人事費時自動建立 */
const bdayAmt = () => +N.bdayAmt || 500;
const bdayOf = n => +((Array.isArray(N.staffBday) ? N.staffBday : []).find(x => x.n === n) || {}).m || 0;   // 存成陣列 [{n, m}]，整份取代
const bdayStaff = m => (N.staff || []).filter(n => bdayOf(n) === m);
// 這個月已經有這位員工的生日禮金（取消的也算，避免取消後又自動做出來）
const hasBday = (y, m, name) => S().vouchers.some(v => v.kind === 'hr' && v.y === y && v.m === m && v.payee === name && (v.hrType === 'bday' || /生日禮金/.test(v.desc || '')));
const bdayMissing = (y, m) => bdayStaff(m).filter(n => !hasBday(y, m, n));
const bdayData = (y, m, name, a = bdayAmt()) => ({ payee: name, src: '營運收入支應-人事費', desc: `${m}月${name}生日禮金`, amount: a, hrType: 'bday' });   // 印成「萬丹公托-12月○○○生日禮金」
function makeBdays(y, m, lead) {
  const miss = bdayMissing(y, m); if (!miss.length) return Promise.resolve([]);
  return createHrBatch(miss.map(n => bdayData(y, m, n))).then(vs => { toast(`${lead || ''}已建立 ${vs.length} 張生日禮金：${vs.map(v => `${v.no}（${v.payee}）`).join('、')}。接著按上方的「列印＋領據」填寫領據。`); return vs }).catch(fail('生日禮金沒有建立成功，請確認網路後再試一次。'));
}
/* 年終獎金：12 月在人事費頁一次填所有員工 */
const bonusOf = (y, name) => S().vouchers.find(v => !v.deleted && v.kind === 'hr' && v.y === y && v.payee === name && (v.hrType === 'bonus' || /年終獎金/.test(v.desc || '')));
const bonusDraft = {};
const MERIT = { 優等: 5000, 甲等: 3000, 乙等: 0 };
let meritPer = null;          // 這次要做的考核期別，例如「115年度上半年」
const meritDraft = {};          // { 姓名: { g: 等第, a: 金額 } }，畫面重畫不會不見
const meritOf = (per, name) => S().vouchers.find(v => !v.deleted && isMeritV(v) && v.meritPeriod === per && v.payee === name);
const meritData = (per, name, g, a) => ({ payee: name, src: '營運收入支應-人事費', desc: `${per}考核獎金`, amount: a, hrType: 'merit', meritPeriod: per, meritGrade: g });
function meritSection(y, m) {
  const per = meritPer || `${m <= 6 ? y - 1 : y}年度${m <= 6 ? '下' : '上'}半年`, staffs = N.staff || [];
  const opts = ['', ...Object.keys(MERIT)];
  return `<details class="card pickbox" id="meritBox" ${meritPer ? 'open' : ''}><summary>考核獎金（一次填所有員工）</summary>
   <label>考核期別<select id="meritPer">${[y - 1, y].flatMap(yy => [`${yy}年度上半年`, `${yy}年度下半年`]).map(o => `<option ${o === per ? 'selected' : ''}>${o}</option>`).join('')}</select></label>
   <div class="list paylist">${staffs.map((n, i) => { const v = meritOf(per, n), dr = meritDraft[n] || {}; return `<div class="row"><div class="main"><div class="title">${esc(n)}</div><div class="meta">${v ? `<span class="pill p-done">${esc(v.no)}</span><span>${esc(v.meritGrade || '')}</span>` : `<select data-mgrade="${i}" aria-label="${esc(n)} 考核等第" style="width:auto">${opts.map(o => `<option value="${o}" ${o === (dr.g || '') ? 'selected' : ''}>${o || '等第'}</option>`).join('')}</select>`}</div></div>${v ? `<span class="amount">${fmt(v.amount)}</span>` : `<label class="payamt">金額<input type="number" inputmode="numeric" data-mamt="${i}" value="${esc(dr.a ?? '')}"></label>`}</div>` }).join('')}</div>
   <div class="actions start"><button type="button" class="btn primary" id="meritMake">建立考核獎金憑證</button></div>
   <p class="hint" style="font-size:14px">選等第會帶入金額（優等 5,000、甲等 3,000，可以改）。金額空白或 0 的不會建立。經費來源：營運收入支應-人事費。每張都會附領款收據，也會列進零用金結報清單（主任代墊）。</p></details>`;
}
const bonusData = (y, name, a) => ({ payee: name, src: '營運收入支應-年終獎金', desc: `${y}年度年終獎金(${name})`, amount: a, hrType: 'bonus' });

/* ===== 孩子 ===== */
let kidId = null;
function kidFields() { const ov = id => $(id).value === '' ? '' : +$(id).value; return { feeOv: ov('#kFeeOv'), mealOv: ov('#kMealOv'), days: $('#kDays').value === '' ? '' : +$('#kDays').value, late: $('#kLate').value === '' ? '' : +$('#kLate').value, ins: $('#kIns').value === '' ? '' : +$('#kIns').value, refund: $('#kRefund').value === '' ? '' : +$('#kRefund').value, lateNote: $('#kLateNote').value.trim(), refundNote: $('#kRefundNote').value.trim() } }
function kidSync() {
  const { y, m } = kidHome({ start: $('#kStart').value }, SEL_M.fee.y, SEL_M.fee.m);
  const k = { birth: $('#kBirth').value, start: $('#kStart').value };
  const f = kidFields(), c = kidCalc(k, f, y, m);
  $('#kDays').placeholder = c.autoDays ? `系統算 ${c.autoDays} 天` : '全月不用填';
  $('#kCalc').textContent = `月費 ${fmt(c.fee)}＋餐點費 ${fmt(c.meal)}${+f.late ? `＋延托 ${fmt(f.late)}` : ''}${+f.ins ? `＋保險 ${fmt(f.ins)}` : ''}${+f.refund ? `－退費 ${fmt(-f.refund)}` : ''}`;
  $('#kTotal').textContent = fmt(c.total);
  $('#kFeeOv').placeholder = `系統算 ${fmt(c.autoFee)}`; $('#kMealOv').placeholder = `系統算 ${fmt(c.autoMeal)}`;
  $('#kOvNote').hidden = !(c.ovFee || c.ovMeal);
  if (k.birth) $('#kInfo').textContent = mealInfo(c, y, m);
  const s = $('#kStart').value, sk = { start: s }, ym = ymNum(SEL_M.fee.y, SEL_M.fee.m), cm = SEL_M.fee.m;
  $('#kStartNote').textContent = !s ? '沒填的話，每個月都會列在名單。' : startYM(sk) > ym ? `${cm} 月不列、不算月費，${+s.slice(5, 7)} 月起才出現在名單。` : startYM(sk) === ym && +s.slice(8, 10) > 1 ? `${cm} 月中才入托，上課天數從 ${+s.slice(5, 7)}/${+s.slice(8, 10)} 算到月底，共 ${new Date(SEL_M.fee.y + 1911, cm, 0).getDate() - +s.slice(8, 10) + 1} 天（含週末、假日），要改請填「上課天數」。` : `${cm} 月照常列在名單。`;
}
const mealInfo = (c, y, m) => `${y} 年 ${m} 月・到 ${m}/1 滿 ${Math.max(0, c.am)} 個月，${c.am < 6 ? '未滿 6 個月不收餐點費' : c.am < 12 ? '餐點費 300 元' : '餐點費 600 元'}`;
/* 日期用下拉選單（民國年／月／日），不用手機內建的選日期（12/22）。值仍放在隱藏欄位，格式 YYYY-MM-DD */
function dselInit(id, years, blank) {
  const h = $('#' + id), box = document.querySelector(`.dsel[data-for="${id}"]`), lab = box.dataset.label;
  box.innerHTML = [['y', years.map(y => [y, `民國 ${y} 年`])], ['m', Array.from({ length: 12 }, (_, i) => [i + 1, `${i + 1} 月`])], ['d', Array.from({ length: 31 }, (_, i) => [i + 1, `${i + 1} 日`])]]
    .map(([k, o]) => `<select data-p="${k}" aria-label="${lab}（${k === 'y' ? '年' : k === 'm' ? '月' : '日'}）"><option value="">${k === 'y' ? (blank || '年') : k === 'm' ? '月' : '日'}</option>${o.map(([v, n]) => `<option value="${v}">${n}</option>`).join('')}</select>`).join('');
  const sel = p => box.querySelector(`[data-p="${p}"]`);
  box.onchange = () => {
    const y = +sel('y').value, m = +sel('m').value, n = y && m ? new Date(y + 1911, m, 0).getDate() : 31;
    [...sel('d').options].forEach(o => o.hidden = +o.value > n); if (+sel('d').value > n) sel('d').value = n;
    const d = +sel('d').value; h.value = y && m && d ? `${y + 1911}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}` : '';
    h.dispatchEvent(new Event('input', { bubbles: true }));
  };
  box.set = () => { const v = h.value, [Y, M, D] = v ? v.split('-').map(Number) : [];
    if (v && !years.includes(Y - 1911)) sel('y').insertAdjacentHTML('beforeend', `<option value="${Y - 1911}">民國 ${Y - 1911} 年</option>`);
    sel('y').value = v ? Y - 1911 : ''; sel('m').value = v ? M : ''; sel('d').value = v ? D : ''; };
}
function openKid(id) {
  const k0 = id ? S().kids.find(x => x.id === id) : null, { y, m } = kidHome(k0, SEL_M.fee.y, SEL_M.fee.m); kidId = id;
  const k = k0, f = id ? ((monthDoc(y, m).fees || {})[id] || {}) : {};
  const nextSeat = Math.max(0, ...activeKids().map(x => +x.seat || 0)) + 1;
  $('#kTitle').textContent = k ? `${k.seat}. ${k.name}` : '新增幼兒';
  const c = k ? kidCalc(k, f, y, m) : null;
  $('#kInfo').textContent = k ? mealInfo(c, y, m) : '填座號、姓名和生日，月費和餐點費會自動算。';
  $('#kBasic').open = !k;
  $('#kSeat').value = k ? k.seat : nextSeat; $('#kName').value = k ? k.name : ''; $('#kBirth').value = k ? k.birth || '' : ''; $('#kStart').value = k ? k.start || '' : `${SEL_M.fee.y + 1911}-${String(SEL_M.fee.m).padStart(2, '0')}-01`;
  dselInit('kBirth', Array.from({ length: 6 }, (_, i) => CY - 5 + i)); dselInit('kStart', [CY - 1, CY, CY + 1], '沒填');
  document.querySelectorAll('#fKid .dsel').forEach(b => b.set());
  $('#kFeeOv').value = f.feeOv ?? ''; $('#kMealOv').value = f.mealOv ?? ''; $('#kDays').value = f.days ?? ''; $('#kLate').value = f.late ?? ''; $('#kIns').value = f.ins ?? ''; $('#kRefund').value = f.refund ?? ''; $('#kLateNote').value = f.lateNote || ''; $('#kRefundNote').value = f.refundNote || ''; $('#kNote').value = '';
  $('#kLeave').hidden = !k || k.active === false; $('#kRcpt').hidden = !k; $('#kDel').hidden = !k;
  kidSync(); $('#dlgKid').showModal();
}
['kDays', 'kLate', 'kIns', 'kRefund', 'kBirth', 'kStart', 'kFeeOv', 'kMealOv'].forEach(id => $('#' + id).addEventListener('input', kidSync));
$('#fKid').addEventListener('submit', e => {
  const name = $('#kName').value.trim(), seat = +$('#kSeat').value, birth = $('#kBirth').value, start = $('#kStart').value, f = kidFields();
  const { y, m } = kidHome({ start }, SEL_M.fee.y, SEL_M.fee.m);          // 還沒入托的，資料記在入托那個月
  let msg = '';
  if (!name) msg = '請填姓名。'; else if (!(seat > 0)) msg = '請填座號。'; else if (!birth) msg = '請填生日，餐點費要依生日計算。'; else if (+f.refund > 0) msg = '退費請填負數，例如 -800。';
  if (msg) { e.preventDefault(); $('#kBasic').open = true; toast(msg); return }
  // 同名或同座號先問，避免同一位加兩次
  const was = kidId && S().kids.find(x => x.id === kidId), moved = !was || normName(was.name) !== normName(name) || +was.seat !== seat;
  const same = moved && kidDup({ id: kidId, name, seat }, activeKids()), save = () => {
  const id = kidId || store.newId('kids');
  const ops = [{ c: 'kids', id, data: { seat, name, birth, start, active: true } }];
  const note = $('#kNote').value.trim(), d = monthDoc(y, m);
  const patch = { y, m, fees: { [id]: f } };
  if (note) patch.noteMap = { ['n' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)]: { kid: id, text: note, at: Date.now() } };
  ops.push({ c: 'months', id: ymKey(y, m), data: patch });
  store.batch(ops).catch(fail());
  toast(ymNum(y, m) > ymNum(SEL_M.fee.y, SEL_M.fee.m) ? `已儲存。${y} 年 ${m} 月才入托，列在下方「還沒入托」，${m} 月起才出現在名單。` : '已儲存');
  };
  if (!same) return save();
  e.preventDefault();
  ask('名單裡已經有了', `<p class="hint">名單裡已經有「${same.seat}. ${esc(same.name)}」，${normName(same.name) === normName(name) ? '名字一樣' : '座號一樣'}。</p><p class="hint">如果是同一位，請按「取消」，回名單修改原本那一筆，不然月費會算兩次。</p>`, () => { save(); $('#dlgKid').close() }, '還是要儲存');
});
$('#kDel').onclick = () => { const k = S().kids.find(x => x.id === kidId); if (k) delKid(k) };
$('#kLeave').onclick = () => {
  const k = S().kids.find(x => x.id === kidId); $('#dlgKid').close();
  ask('畢業／離開', `<p class="hint">${esc(k.name)} 從下個月起不會出現在月費名單，這個月的資料保留。</p>`, () => {
    const { y, m } = SEL_M.fee;
    store.batch([{ c: 'kids', id: k.id, data: { active: false, leftAt: ymKey(y, m) } }, { c: 'months', id: ymKey(y, m), data: { y, m, fees: { [k.id]: (monthDoc(y, m).fees || {})[k.id] || {} } } }]).catch(fail());
    toast(`已設定 ${k.name} 離開。`);
  }, '確定');
};
$('#kRcpt').onclick = () => {
  const { y, m } = SEL_M.fee, k = S().kids.find(x => x.id === kidId);
  const kids = monthKids(y, m), i = kids.indexOf(k), no = receiptNos(y, m, kids)[i];
  $('#dlgKid').close();
  openPreview({ title: `收據：${k.name}`, pages: [receiptPage({ ...k, birth: $('#kBirth').value || k.birth }, no, y, m)] });
};

/* ===== 通用對話框 ===== */
function ask(title, body, onOk, okText, okClass) {
  $('#aTitle').textContent = title; $('#aBody').innerHTML = body; $('#aOk').textContent = okText || '確定'; $('#aOk').className = okClass || 'btn primary'; $('#aOk').hidden = okText === null;
  $('#fAsk').onsubmit = e => { if (onOk() === false) e.preventDefault() };
  $('#dlgAsk').showModal();
}
document.querySelectorAll('[data-close]').forEach(b => b.onclick = () => b.closest('dialog').close());
// 點視窗外面關閉：只有真的點在框外才算（框內的空白邊不算）；
// 有輸入東西的視窗（發票、幼兒、建立憑證、一步一步、簡單表單）打了字就不會因為點外面或按 Esc 而不見，要按「取消」才放棄
const GUARDED = ['dlgInv', 'dlgKid', 'dlgMerge', 'dlgWiz', 'dlgAsk'];
const isDirty = d => d.dataset.dirty === '1';
const KEEP_MSG = '還沒儲存，打的內容都還在。要放棄這次輸入，請按「取消」。';
document.querySelectorAll('dialog:not(#dlgAlert)').forEach(d => {
  d.addEventListener('click', e => {
    if (e.target !== d) return;
    const r = d.getBoundingClientRect();
    const inside = e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom;
    if (inside) return;
    if (GUARDED.includes(d.id) && isDirty(d)) return toast(KEEP_MSG);
    d.close();
  });
  if (!GUARDED.includes(d.id)) return;
  const mark = e => { if (e.target.matches('input,select,textarea')) d.dataset.dirty = '1' };
  d.addEventListener('input', mark); d.addEventListener('change', mark);
  d.addEventListener('cancel', e => { if (isDirty(d)) { e.preventDefault(); toast(KEEP_MSG) } });   // Esc、Android 返回鍵
  d.addEventListener('close', () => { d.dataset.dirty = '' });
});
// 一步一步模式：選過任何一步就算有輸入，完成儲存後就不算
$('#dlgWiz').addEventListener('click', e => { const b = e.target.closest('[data-wiz]'); if (!b) return; const a = b.dataset.wiz; if (['payer', 'day', 'cat', 'next'].includes(a)) $('#dlgWiz').dataset.dirty = '1'; if (a === 'save' || a === 'again') $('#dlgWiz').dataset.dirty = '' }, true);
$('#dlgAlert').addEventListener('cancel', e => { e.preventDefault(); toast('請先勾選「我已了解」，再按「已了解」。') });
$('#alertOk').addEventListener('change', e => $('#alertGo').setAttribute('aria-disabled', String(!e.target.checked)));
$('#fAlert').addEventListener('submit', e => { if (!$('#alertOk').checked) { e.preventDefault(); toast('請先勾選「我已了解」，再按「已了解」。'); return } ls.set('gongtuo.ack.' + NID, TODAY_ISO) });

/* ===== 結算 ===== */
function doSettle() {
  const po = pettyPicked();
  if (!po.length) return toast('請先勾選要結算的發票。');
  const n = nextSettleN(), left = pettyOpen().length - po.length;
  const id = store.newId('settlements');
  const rows = po.map(x => ({ m: x.m, d: x.d, cat: x.cat, desc: x.desc, qty: x.qty, price: x.price, voucher: x.voucher || '' }));
  const total = po.reduce((a, x) => a + amt(x), 0);
  store.batch([{ c: 'settlements', id, data: { n, y: CY, m: CM, date: TODAY, ids: po.map(x => x.id), rows, total, createdAt: Date.now() }, merge: false },
  ...po.map(x => x.isV ? { c: 'vouchers', id: x.vno, update: { settled: id } } : { c: 'invoices', id: x.id, update: { settled: id } })]).catch(fail());
  toast(`已結算 ${CM} 月第 ${n} 次，可以在「已結算」列印清單。${left ? `沒勾選的 ${left} 張留在本期。` : ''}`);
}
// 退回結算：刪掉這次的結報清單，發票回到本期
function unsettle(id) {
  const st = S().settlements.find(s => s.id === id); if (!st) return;
  const isV = i => i.startsWith('v:'), vno = i => i.slice(2);
  const ids = (st.ids || []).filter(i => isV(i) ? S().vouchers.some(v => v.no === vno(i) && v.settled === id) : S().invoices.some(x => x.id === i && x.settled === id));
  const op = (i, val) => isV(i) ? { c: 'vouchers', id: vno(i), update: { settled: val } } : { c: 'invoices', id: i, update: { settled: val } };
  ask(`退回 ${st.m} 月第 ${st.n} 次結算`, `<p class="hint">這次結算的 ${ids.length} 張發票（${fmt(st.total)} 元）會回到「本期」，可以修改、刪除後再重新結算。這張結報清單會刪除，已經印出的紙本請作廢。</p>${st.n < Math.max(...S().settlements.filter(s => s.y === st.y && s.m === st.m).map(s => +s.n || 0)) ? `<p class="hint">後面還有第 ${st.n + 1} 次以後的結算，退回後「第 ${st.n} 次」這個次數會空著。</p>` : ''}`, () => {
    store.batch([{ c: 'settlements', id, remove: true }, ...ids.map(i => op(i, null))]).catch(fail('沒有退回成功，請再試一次。'));
    toast(`已退回，${ids.length} 張回到本期。`, () => { const { id: _, ...data } = st; store.batch([{ c: 'settlements', id, data, merge: false }, ...ids.map(i => op(i, id))]).catch(fail()); toast('已復原') });
  }, '退回', 'btn danger');
}

/* ===== 匯出、備份 ===== */
// 管理者月底備份：每月 25 號起提醒下載這個月的；1–24 號還沒下載上個月的也會提醒。記在這台裝置
const allBkTarget = () => CD >= 25 ? ymNum(CY, CM) : (({ y, m }) => ymNum(y, m))(shiftYM(CY, CM, -1));
const allBkDone = () => +(ls.get('gongtuo.allbk') || 0);
const needAllBk = () => ADMIN && allBkDone() < allBkTarget();
// 用別間公托的資料暫時算報表（年度報表的函式都讀目前的 store 和 N）
function withNursery(n, data, fn) {
  const sv = store, sn = NID;
  store = { state: { settings: null, invoices: [], vouchers: [], settlements: [], kids: [], months: {}, incomes: [], ...data, loaded: {} } }; NID = n; refreshN();
  try { return fn() } finally { store = sv; NID = sn; refreshN() }
}
async function backupAll() {
  if (!ADMIN) return;
  if (!navigator.onLine && !DEMO) return toast('下載四間的資料需要網路。');
  toast('正在準備四間公托的資料…');
  try {
    const ids = Object.keys(NURSERIES), all = {};
    for (const n of ids) all[n] = await store.fetchAll(n);
    const { writeXlsx } = await import('./xlsx.js');
    const sheets = ids.map(n => withNursery(n, all[n], () => ({ ...annualSheet(annual(CY)), name: `${N.short}每月報表` })));
    const a = download(`四間公托每月報表-${CY}年-${TODAY_ISO}.xlsx`, writeXlsx(sheets), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    await new Promise(r => setTimeout(r, 600));
    const b = download(`經費備份-四間公托-${TODAY_ISO}.json`, JSON.stringify({ app: 'gongtuo-fund', version: VERSION, kind: 'all', exportedAt: new Date().toISOString(), nurseries: all }, null, 1), 'application/json');
    if (a && b) { ls.set('gongtuo.allbk', String(allBkTarget())); render(); toast('已下載兩個檔案：四間的每月報表（Excel）和四間的備份（還原用）。請存到電腦或雲端硬碟。') }
  } catch (e) { console.error(e); toast('下載沒有完成，請確認網路後再試一次。') }
}
function download(name, text, type) {
  try { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type })); a.download = name; document.body.appendChild(a); a.click(); a.remove(); return true }
  catch (e) { toast('下載沒有成功，請再試一次。'); return false }
}
const csv = rows => '﻿' + rows.map(r => r.map(c => `"${String(c ?? '').replace(/"/g, '""')}"`).join(',')).join('\r\n');
/* ===== 明細 Excel（照協會的範本）：業務費、人事費、月費年度表 ===== */
const XF = '#,##0_ ;[Red]\\-#,##0\\ ', XACC = '_-"$"* #,##0_-;\\-"$"* #,##0_-;_-"$"* "-"??_-;_-@';
const HR_SRCS = ['委辦費-人事費', '營運收入支應-人事費', '營運收入支應-年終獎金', '提升托育品質-人事費'];
const isHRsrc = s => HR_SRCS.includes(s);
const xlTitle = () => `${N.full.startsWith('高雄市') ? '高雄市' : '屏東縣'}政府委託${N.assoc}辦理\n${N.full}`;
async function saveXlsx(sheet, name) {
  try {
    const { writeXlsx } = await import('./xlsx.js');
    const a = document.createElement('a'); a.href = URL.createObjectURL(writeXlsx(sheet)); a.download = name; document.body.appendChild(a); a.click(); a.remove();
    toast('已匯出 Excel。');
  } catch (e) { console.error(e); toast('匯出沒有成功，請再試一次。') }
}
// 每個月第 01 號的計畫督導津貼（存人事費時一起記），也列進業務費明細
function supRows(y) {
  const out = [];
  for (let m = 1; m <= 12; m++) { const d = monthDoc(y, m); if (d.payroll && paySys(y, m)) out.push({ no: pre(y, m) + '01', payee: N.pi || '', src: '委辦費-業務費', cat: N.firstItem, desc: `${y}年${m}月${N.firstItem}`, amount: +(d.supervisor ?? N.supervisor) || 0 }) }
  return out;
}
// 每月薪資（01 之後的編號，清冊另外製作），列進人事費明細
function payRowsOf(y) {
  const out = [];
  for (let m = 1; m <= 12; m++) if (paySys(y, m)) (monthDoc(y, m).payroll || []).forEach((r, i) => out.push({ no: pre(y, m) + String(i + 2).padStart(2, '0'), payee: r.name, src: paySrc(r), desc: `${y}年${m}月薪資`, amount: payAmt(r) }));
  return out;
}
const byNo = (a, b) => a.no.localeCompare(b.no);
// 補登月份（從 Excel 匯入）：只列補登之後才在系統新增的；Excel 裡的金額每個月一列合計。系統啟用前已用的也一列
const inSys = (y, m, v) => m > manualUntil(y) || addedAfterImport(v);
const paySys = (y, m) => m > manualUntil(y) || manualPayroll(y, m);
function manualRaw(y, m) { const r = { cus: {} }; for (const x of (monthDoc(y, m).manual || {}).rows || []) { const a = +x.a || 0; if (x.k === 'cusIn') continue; if (x.k === 'cus') r.cus[x.l] = (r.cus[x.l] || 0) + a; else r[x.k] = (r[x.k] || 0) + a } return r }   // 收到的錢（cusIn）不是支出，不列進業務費明細
const manualNote = (y, m) => ({ no: '', payee: '', desc: `${y}年${m}月（從 Excel 補登的合計，明細見原本的帳）`, sum: true });
const payeeOf = v => v.kind === 'inv' ? payeeLabel(v) : v.payee;

function bizSheet(y, f = 1, t = 12) {          // f、t：只列這段期間；剩餘會扣掉前面月份已經用的
  const YB = yearBud(y), part = f > 1 || t < 12, inR = v => { const m = v.m || +String(v.no).slice(-4, -2); return m >= f && m <= t };
  const C = {}, M = [], rows = { 1: 53.25, 2: 13.5, 3: 13.5, 4: 30, 5: 17.25, 6: 37.15 };
  const L = colName, put = (r, c, v, s, f) => C[L(c) + r] = { v, f, s };
  const box = (r1, c1, r2, c2, v, s) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) put(r, c, r === r1 && c === c1 ? v : null, s); if (r1 !== r2 || c1 !== c2) M.push(`${L(c1)}${r1}:${L(c2)}${r2}`) };
  const whole = [...supRows(y), ...vouchers().filter(v => v.y === y && !isHRsrc(v.src) && inSys(y, v.m, v))].sort(byNo), list = whole.filter(inR), early = whole.filter(v => !inR(v) && (v.m || +String(v.no).slice(-4, -2)) < f);
  // 開頭的合計列：系統啟用前已用（委辦業務費各細項）、補登月份 Excel 的金額（委辦業務費以外）
  const head0 = [];
  const UB = Object.fromEntries(Object.entries(YB.ub).filter(([, a]) => +a));
  if (Object.keys(UB).length && f === 1) head0.push({ no: '', payee: '', src: '委辦費-業務費', desc: '系統啟用前已用（設定預算填的金額）', byCat: UB, amount: Object.values(UB).reduce((a, b) => a + +b, 0), sum: true });
  const BIZ_K = { opBiz: '營運收入支應-業務費', opMeal: '營運收入支應-餐點費', opIns: '營運收入支應-兒童團體保險', qBiz: '提升托育品質-業務費', adm: '委辦費-行管費' };
  for (let m = f; m <= Math.min(t, manualUntil(y)); m++) { const r = manualRaw(y, m); Object.entries(BIZ_K).forEach(([k, src]) => { if (+r[k]) head0.push({ ...manualNote(y, m), src, amount: +r[k] }) }); Object.entries(r.cus).forEach(([src, a]) => { if (+a) head0.push({ ...manualNote(y, m), src, amount: +a }) }) }
  list.unshift(...head0);
  // 委辦業務費細項：設定裡的項目，加上憑證用到但設定已經刪掉的
  const items = [...(YB.ord || wbItems())].filter(k => k !== SUB_CAT || subBiz(y));          /* 以前年度用當年的細項 */ list.forEach(v => (v.byCat ? Object.keys(v.byCat) : v.src === '委辦費-業務費' && v.cat ? [v.cat] : []).forEach(k => { if (!items.includes(k)) items.push(k) }));
  const cus = [...new Set(list.filter(v => isCustomSrc(v.src)).map(v => v.src))], risk = cus.find(s => /風險/.test(s));
  const n = items.length, cIns = 4 + n, cOp = cIns + 1, cMeal = cIns + 2, cQ = cIns + 3, cTot = cIns + 4, cAdm = cIns + 5, cRisk = cIns + 6;
  const extra = cus.filter(s => s !== risk), last = cRisk + extra.length, cMon = last + 1;
  const colOf = v => v.byCat ? 4 : v.src === '委辦費-業務費' ? 4 + items.indexOf(v.cat) : v.src === '營運收入支應-兒童團體保險' ? cIns : v.src === '營運收入支應-餐點費' ? cMeal
    : v.src.startsWith('提升') ? cQ : v.src === '委辦費-行管費' ? cAdm : v.src === risk ? cRisk : isCustomSrc(v.src) ? cRisk + 1 + extra.indexOf(v.src) : cOp;
  const hd = { wrap: true }, pink = 'FDE9D9', yel = 'FFFF00', top = 7, end = Math.max(top + list.length - 1, top + 24);
  box(1, 0, 1, last, xlTitle(), { fill: 'CFE2F3', sz: 17, wrap: true });
  box(2, 0, 5, 3, '業務費  經費明細表', { fill: pink, sz: 18 });
  box(2, 4, 2, 3 + n, '委辦費業務費', { fill: 'DBE5F1' });
  box(3, 4, 3, 3 + n, null, { fmt: XF }); C[L(4) + 3].f = `SUM(${L(4)}5:${L(3 + n)}5)`; C[L(4) + 3].v = items.reduce((a, k) => a + (+YB.items[k] || 0), 0);
  items.forEach((k, i) => { put(4, 4 + i, k, { ...hd, fmt: XF }); put(5, 4 + i, +YB.items[k] || null, { bold: true, fmt: XF }) });
  box(2, cIns, 3, cIns, null, { fill: 'EAF1DD' }); put(4, cIns, '兒童團體保險', { ...hd, fill: 'EAF1DD' }); put(5, cIns, null, { bold: true, fmt: XF });
  const head = (c, t, fill) => { box(2, c, 4, c, t, { ...hd, fill }); put(5, c, null, { bold: true, fmt: XF }) };
  head(cOp, '營運收入\n支應', 'DAEEF3'); head(cMeal, '餐點費', 'DAEEF3'); head(cQ, `${y}年\n提升托育品質`, 'E5DFEC'); head(cTot, '總計'); head(cAdm, `${y}年度\n行管費`, 'F2F2F2'); head(cRisk, risk || '風險預備金', 'FAEDA0');
  // 資料列用金額那一欄的表頭顏色（Hedy 11/23）；委辦費（業務費、行管費）一律白色
  const rowFill = { [cIns]: 'EAF1DD', [cOp]: 'DAEEF3', [cMeal]: 'DAEEF3', [cQ]: 'E5DFEC', [cRisk]: 'FAEDA0' };
  extra.forEach((s, i) => head(cRisk + 1 + i, s));
  if (YB.a) C[L(cAdm) + 5].v = YB.a;
  extra.concat(risk ? [risk] : []).forEach(s => { const b = +YB.cb[s]; if (b) C[L(s === risk ? cRisk : cRisk + 1 + extra.indexOf(s)) + 5].v = b });
  C[L(cTot) + 5].f = `SUM(${L(4)}5:${L(cQ)}5)`;
  ['支出憑證編號', '廠商/代墊/受款人', '經費來源', '用途說明'].forEach((t, i) => put(6, i, t, { fill: pink, wrap: true, ...(i === 2 ? { color: 'FF0000' } : {}), ...(i === 3 ? { sz: 14 } : {}) }));
  const rng = c => `${L(c)}${top}:${L(c)}${end}`, amtAt = (v, c) => v.byCat ? (c >= 4 && c < 4 + n ? +v.byCat[items[c - 4]] || 0 : 0) : colOf(v) === c ? +v.amount || 0 : 0, sumOf = c => list.reduce((a, v) => a + amtAt(v, c), 0);
  // 前面月份已經用的（不在這張表上）：委辦業務費各細項、行管費、有預算的其他經費來源
  const AP = part && f > 1 ? annual(y) : null, before = r => Math.round(r.v.slice(0, f - 1).reduce((x, v) => x + (v || 0), 0));
  const prior = c => !AP ? 0 : c < 4 + n ? (+UB[items[c - 4]] || 0) + early.filter(v => v.src === '委辦費-業務費' && v.cat === items[c - 4]).reduce((x, v) => x + (+v.amount || 0), 0) : c === cAdm ? before(AP.adm) : c >= cRisk ? (x => x ? before(x) : 0)(AP.cus.find(x => x.t === (c === cRisk ? risk : extra[c - cRisk - 1]))) : 0;
  for (let c = 4; c <= last; c++) {
    const used = c === cTot ? list.filter(v => colOf(v) <= cQ).reduce((a, v) => a + (+v.amount || 0), 0) : sumOf(c), b = C[L(c) + 5] && C[L(c) + 5].v;
    if (c === cOp || c === cMeal || c === cTot) put(6, c, used, { fill: yel, fmt: XF }, `SUBTOTAL(9,${rng(c)})`);       // 這三欄範本是「已用」，其他是「剩餘」
    else { const pre = prior(c); put(6, c, (+b || 0) - used - pre, { fill: yel, fmt: XF }, `${L(c)}5-SUM(${rng(c)})${pre ? `-${pre}` : ''}`) }
  }
  list.forEach((v, i) => {
    const r = top + i, c0 = colOf(v); rows[r] = 33;
    const fc = v.sum ? 'F2F2F2' : !v.byCat && rowFill[c0], g = fc ? { fill: fc } : {}, gAt = c => v.sum || c <= cTot || c === c0 ? g : {};
    put(r, 0, v.no, g); put(r, 1, v.sum ? '' : payeeOf(v), { ...g, wrap: true }); put(r, 2, v.src, { ...g, wrap: true }); put(r, 3, v.desc, { ...g, wrap: true, align: 'left' });
    for (let c = 4; c <= last; c++) put(r, c, amtAt(v, c) || null, { ...gAt(c), fmt: XF });
    put(r, cTot, c0 <= cQ ? +v.amount || 0 : 0, { ...g, fmt: XF }, `SUM(${L(4)}${r}:${L(cQ)}${r})`);
  });
  for (let r = top + list.length; r <= end; r++) { rows[r] = 33; for (let c = 0; c <= last; c++) put(r, c, null, { fmt: c > 3 ? XF : undefined }) }
  // 右邊的輔助欄（照範本）：月份、篩選後筆數、委辦業務費小計
  const nb = { border: false };
  list.forEach((v, i) => {
    const r = top + i;
    put(r, cMon, v.no ? `${+v.no.slice(-4, -2)}月` : '', { ...nb, sz: 14 }, `IF(A${r}="","",VALUE(MID(A${r},${v.no ? v.no.length - 3 : 5},2))&"月")`);
    put(r, cMon + 1, v.no ? 1 : 0, nb, `SUBTOTAL(103,A${r})`);
    put(r, cMon + 2, colOf(v) < cIns ? +v.amount || 0 : 0, { ...nb, fmt: XF }, `SUM(${L(4)}${r}:${L(3 + n)}${r})`);
  });
  return { name: `${y}年${part ? perT(f, t) : ''}${N.short}委辦費-業務費`.slice(0, 31), cells: C, merges: M, rows, landscape: true, paper: 8, tall: true, titles: '$1:$6', freeze: 'E7', filter: `A6:${L(cMon)}${end}`,
    cols: [16.5, 24, 24.8, 58.8, ...items.map(() => 12.2), 14.6, 15.1, 12, 14.5, 16, 16.5, 14.5, ...extra.map(() => 14), 10.6, 8.8, 11] };
}
function hrSheet(y, f = 1, t = 12) {
  const YB = yearBud(y), part = f > 1 || t < 12, inR = v => { const m = v.m || +String(v.no).slice(-4, -2); return m >= f && m <= t };
  const C = {}, M = [], rows = { 1: 53.25 };
  const L = colName, put = (r, c, v, s, f) => C[L(c) + r] = { v, f, s };
  const box = (r1, c1, r2, c2, v, s) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) put(r, c, r === r1 && c === c1 ? v : null, s); if (r1 !== r2 || c1 !== c2) M.push(`${L(c1)}${r1}:${L(c2)}${r2}`) };
  const list = [...payRowsOf(y), ...vouchers().filter(v => v.y === y && isHRsrc(v.src) && inSys(y, v.m, v))].filter(inR).sort(byNo), head0 = [];
  if (f === 1 && !manualUntil(y) && YB.pb) head0.push({ no: '', payee: '', src: '委辦費-人事費', desc: '系統啟用前已用（設定預算填的金額）', amount: YB.pb, sum: true });
  const HR_K = { wbHR: '委辦費-人事費', opHR: '營運收入支應-人事費', opBonus: '營運收入支應-年終獎金', qHR: '提升托育品質-人事費' };
  for (let m = f; m <= Math.min(t, manualUntil(y)); m++) { const r = manualRaw(y, m); Object.entries(HR_K).forEach(([k, src]) => { if (+r[k]) head0.push({ ...manualNote(y, m), src, amount: +r[k] }) }) }
  list.unshift(...head0);
  const colOf = v => 4 + HR_SRCS.indexOf(v.src), pink = 'FDE9D9', yel = 'FFFF00', top = 8, end = Math.max(top + list.length - 1, top + 24);
  const used = s => list.filter(v => v.src === s).reduce((a, v) => a + (+v.amount || 0), 0);
  box(1, 0, 1, 8, xlTitle(), { fill: 'CFE2F3', sz: 17, wrap: true });
  box(2, 0, 6, 3, '人事費 - 經費明細表', { fill: pink });
  put(2, 4, '委辦費人事費', { fill: 'E5DFEC', fmt: XF });
  box(2, 5, 5, 5, '營運收入支應\n(預估)', { fill: 'EAF1DD', wrap: true }); box(2, 6, 5, 6, '年終獎金', { fill: 'DAEEF3', wrap: true }); box(2, 7, 5, 7, '提升托育品質', { fill: 'FFF2CC', wrap: true }); box(2, 8, 5, 8, '總計', {});
  const B = YB.p, pre = f > 1 ? Math.round(annual(y).wb[0].v.slice(0, f - 1).reduce((a, v) => a + (v || 0), 0) + (manualUntil(y) ? 0 : YB.pb)) : 0, wbU = used('委辦費-人事費') + pre, plus = pre ? `+${pre}` : '', minus = pre ? `-${pre}` : '';
  put(3, 4, B || null, { bold: true, fmt: XF }); put(4, 4, '人事費', {}); put(5, 4, B ? wbU / B : 0, { fmt: '0%' }, `IF(E3=0,0,${pre ? `(E7${plus})` : 'E7'}/E3)`);
  put(6, 4, B - wbU, { bold: true, fmt: XF }, `E3-E7${minus}`); [5, 6, 7].forEach(c => put(6, c, null, { bold: true, fmt: XF })); put(6, 8, B - wbU, { bold: true, fmt: XF }, 'SUM(E6:F6)');
  ['支出憑證編號', '廠商/代墊/\n受款人', '經費來源', '用途說明'].forEach((t, i) => put(7, i, t, { fill: pink, wrap: true, ...(i === 2 ? { color: 'FF0000' } : {}) }));
  HR_SRCS.forEach((s, i) => put(7, 4 + i, used(s), { fill: yel, fmt: XF }, `SUBTOTAL(9,${L(4 + i)}${top}:${L(4 + i)}${end})`));
  put(7, 8, list.reduce((a, v) => a + (+v.amount || 0), 0), { fill: yel, fmt: XF }, `SUBTOTAL(9,I${top}:I${end})`);
  list.forEach((v, i) => {
    const r = top + i; rows[r] = 24;
    // 資料列用金額那一欄的表頭顏色（Hedy 11/23）；委辦費人事費一律白色
    const fc = v.sum ? 'F2F2F2' : ['', 'EAF1DD', 'DAEEF3', 'FFF2CC'][colOf(v) - 4], g = fc ? { fill: fc } : {};
    put(r, 0, v.no, g); put(r, 1, v.payee, { ...g, wrap: true }); put(r, 2, v.src, { ...g, wrap: true }); put(r, 3, v.desc, { ...g, wrap: true, align: 'left' });
    for (let c = 4; c <= 7; c++) put(r, c, c === colOf(v) ? +v.amount || 0 : null, { ...g, fmt: XF });
    put(r, 8, +v.amount || 0, { ...g, fmt: XF }, `SUM(E${r}:H${r})`);
  });
  for (let r = top + list.length; r <= end; r++) { rows[r] = 24; for (let c = 0; c <= 8; c++) put(r, c, null, { fmt: c > 3 ? XF : undefined }) }
  list.forEach((v, i) => { const r = top + i; put(r, 9, v.no ? `${+v.no.slice(-4, -2)}月` : '', { border: false }, `IF(A${r}="","",VALUE(MID(A${r},${v.no ? v.no.length - 3 : 5},2))&"月")`); put(r, 10, v.no ? 1 : 0, { border: false }, `SUBTOTAL(103,A${r})`) });
  return { name: `${y}年${part ? perT(f, t) : ''}${N.short}委辦費-人事費`.slice(0, 31), cells: C, merges: M, rows, tall: true, titles: '$1:$7', freeze: 'E8', filter: `A7:J${end}`, cols: [18.4, 17.2, 25.9, 52.6, 18, 16.9, 16.9, 16.9, 17.4, 6.8, 3] };
}
// 月費年度表：1～12 月左右排開，每個月一塊（照「115年收費」），下面接合計和備註
const FEE_HEAD = ['F2DBDB', 'FCE4D6', 'E2EFDA', 'DDEBF7', 'FFF2CC', 'EDEDED'];
function feeYearSheet(y) {
  const C = {}, M = [], L = colName, put = (r, c, v, s, f) => C[L(c) + r] = { v, f, s }, W = 9;
  const show = m => ymNum(y, m) <= CYM || Object.keys(monthDoc(y, m).fees || {}).length;
  const blocks = Array.from({ length: 12 }, (_, i) => { const m = i + 1, kids = show(m) ? monthKids(y, m) : []; return { m, kids, nos: receiptNos(y, m, kids), d: monthDoc(y, m) } });
  const maxK = Math.max(1, ...blocks.map(b => b.kids.length)), sumR = 2 + maxK, noteR = sumR + 1;
  let maxNotes = 0;
  for (const b of blocks) {
    const c0 = (b.m - 1) * W, fees = b.d.fees || {}, col = FEE_HEAD[(b.m - 1) % FEE_HEAD.length];
    ['編碼', '座號', '姓名', `${b.m}月`, `${b.m}月餐費`, '保險費', '延托費', `${b.m}月退費`, '總計'].forEach((t, i) => put(1, c0 + i, t, { fill: i === 0 ? col : i < 3 ? 'CCC0D9' : 'FDE9D9' }));
    for (let r = 0; r < maxK; r++) {
      const k = b.kids[r], R = 2 + r, f = k ? fees[k.id] || {} : {}, c = k ? kidCalc(k, f, y, b.m) : null;
      put(R, c0, k ? rcptNo(b.nos[r]) : null, { fill: col }); put(R, c0 + 1, k ? +k.seat || null : null, { fill: 'CCC0D9' }); put(R, c0 + 2, k ? k.name : null, { fill: 'CCC0D9' });
      const vals = c ? [c.fee, c.meal, +f.ins || 0, +f.late || 0, +f.refund || 0] : [null, null, null, null, null];
      vals.forEach((v, i) => put(R, c0 + 3 + i, v, { fmt: XACC, align: 'right' }));
      put(R, c0 + 8, c ? c.total : null, { fmt: XACC, align: 'right' }, k ? `SUM(${L(c0 + 3)}${R}:${L(c0 + 7)}${R})` : undefined);
    }
    put(sumR, c0, '合計', { bold: true }); put(sumR, c0 + 1, null, {}); put(sumR, c0 + 2, b.kids.length ? `${b.kids.length} 位` : null, {});
    for (let i = 3; i < W; i++) { const cl = L(c0 + i), v = b.kids.reduce((a, k) => { const f = fees[k.id] || {}, c = kidCalc(k, f, y, b.m); return a + [c.fee, c.meal, +f.ins || 0, +f.late || 0, +f.refund || 0, c.total][i - 3] }, 0); put(sumR, c0 + i, b.kids.length ? v : null, { bold: true, fmt: XACC, align: 'right' }, b.kids.length ? `SUM(${cl}2:${cl}${sumR - 1})` : undefined) }
    const notes = monthNotes(b.d).map((n2, i) => { const k = S().kids.find(x => x.id === n2.kid); return `${i + 1}. ${k ? k.name + ' ' : ''}${n2.text}` });
    maxNotes = Math.max(maxNotes, notes.length);
    b.notes = notes;
  }
  for (const b of blocks) {
    const c0 = (b.m - 1) * W, mg = (r, v) => { for (let i = 0; i < W; i++) put(r, c0 + i, i ? null : v, { align: 'left', wrap: true }); M.push(`${L(c0)}${r}:${L(c0 + W - 1)}${r}`) };
    mg(noteR, '備註：'); for (let i = 0; i < maxNotes; i++) mg(noteR + 1 + i, b.notes[i] || null);
  }
  const rows = {}; for (let i = 0; i < maxNotes; i++) rows[noteR + 1 + i] = 33;
  return { name: `${y}年收費`, cells: C, merges: M, rows, nofit: true, colBreaks: Array.from({ length: 11 }, (_, i) => (i + 1) * W), titles: '$1:$1', freeze: 'A2', cols: Array.from({ length: 12 }, () => [5.5, 5.5, 9, 10.4, 10, 8.5, 8.5, 9.8, 11]).flat() };
}
function exportBiz() { const y = SEL_M.vou.y; saveXlsx(bizSheet(y), `${y}年${N.short}委辦費-業務費經費明細.xlsx`) }
function exportStaff() { const y = SEL_M.staff.y; saveXlsx(hrSheet(y), `${y}年${N.short}委辦費-人事費經費明細.xlsx`) }
// 管理者：四間的月費全年表，一間一張工作表（協會出納每月要用）
async function feeAll(y) {
  if (!ADMIN) return;
  if (!navigator.onLine && !DEMO) return toast('下載四間的資料需要網路。');
  toast('正在準備四間公托的月費…');
  try {
    const ids = Object.keys(NURSERIES), all = {};
    for (const n of ids) all[n] = await store.fetchAll(n);
    const sheets = ids.map(n => withNursery(n, all[n], () => ({ ...feeYearSheet(y), name: `${N.short}${y}年收費`.slice(0, 31) })));
    const { writeXlsx } = await import('./xlsx.js');
    const a = document.createElement('a'); a.href = URL.createObjectURL(writeXlsx(sheets)); a.download = `四間公托月費-${y}年-${TODAY_ISO}.xlsx`; document.body.appendChild(a); a.click(); a.remove();
    toast('已下載四間的月費 Excel（一間一張工作表）。');
  } catch (e) { console.error(e); toast('下載沒有完成，請確認網路後再試一次。') }
}
function exportFee() { const y = SEL_M.fee.y; saveXlsx(feeYearSheet(y), `${y}年${N.short}收費.xlsx`) }
// 家長簽收單：一頁 2×5 格（照「幼兒學費明細」），延托和退費的日期／原因印在金額後面
function signPages(y, m) {
  const kids = monthKids(y, m), fees = monthDoc(y, m).fees || {}, pages = [];
  const cell = k => {
    const f = fees[k.id] || {}, c = kidCalc(k, f, y, m), note = t => t ? ` (${esc(t)})` : '';
    return `<td><div>${esc(N.full)}</div><div><span>${m}月份</span><span>幼生：${esc(k.name)}</span></div><div><span>月費：$${fmt(c.fee)}</span><span>保險費：$${fmt(+f.ins || 0)}</span></div>
      <div><span>餐點費：$${fmt(c.meal)}</span>${+f.late ? `<span>逾時費：$${fmt(f.late)}${note(f.lateNote)}</span>` : ''}</div><div>退費：${+f.refund ? `$${fmt(-f.refund)}${note(f.refundNote)}` : ''}</div>
      <div><span>總計：${fmt(c.total)}</span><span>家長簽名：</span></div></td>`;
  };
  for (let i = 0; i < kids.length; i += 10) {
    const part = kids.slice(i, i + 10), trs = [];
    for (let j = 0; j < 10; j += 2) trs.push(`<tr>${part[j] ? cell(part[j]) : '<td></td>'}${part[j + 1] ? cell(part[j + 1]) : '<td></td>'}</tr>`);
    pages.push(`<div class="signpage"><h3>${esc(N.full)}${y}年${m}月幼兒學費明細</h3><table class="signtab">${trs.join('')}</table></div>`);
  }
  return pages;
}
function printSign(y, m) {
  const n = monthKids(y, m).length; if (!n) return toast('這個月沒有幼兒名單。');
  openPreview({ title: `家長簽收單（${y} 年 ${m} 月，${n} 位）`, pages: signPages(y, m), goText: `列印簽收單（${Math.ceil(n / 10)} 頁）` });
}
const BK_COLS = ['invoices', 'vouchers', 'settlements', 'kids', 'incomes'];
async function backup(label = '') {
  if (!navigator.onLine && !DEMO) { toast('下載備份需要網路，才能拿到完整的資料。'); return false }
  toast('正在準備備份…');
  try {
    const all = await store.fetchAll();
    const data = { app: 'gongtuo-fund', version: VERSION, nursery: NID, exportedAt: new Date().toISOString(), ...all };
    const ok = download(`經費備份-${N.short}-${TODAY_ISO}${label}.json`, JSON.stringify(data, null, 1), 'application/json');
    if (ok) toast(label ? '已先下載目前資料的備份。' : '備份已下載，請存到電腦。');
    return ok;
  } catch (e) { console.error(e); toast('備份沒有成功，請確認網路後再試一次。'); return false }
}
// 從備份還原：同一筆資料改回備份當時的內容；備份之後才新增的資料保留，不刪除
function checkBackup(d) {
  if (!d || typeof d !== 'object' || !d.nursery || !d.exportedAt) return '這個檔案不是經費記帳的備份。';
  if (!NURSERIES[d.nursery]) return '這個檔案不是經費記帳的備份。';
  if (d.nursery !== NID) return `這是${NURSERIES[d.nursery].short}公托的備份，不能還原到${N.short}公托。`;
  for (const c of BK_COLS) if (d[c] != null && !Array.isArray(d[c])) return '備份檔案的內容不完整，沒辦法還原。';
  if (d.months != null && typeof d.months !== 'object') return '備份檔案的內容不完整，沒辦法還原。';
  return '';
}
async function restoreFrom(d) {
  if (store.clear) store.clear();          // 只有範例模式有：先清掉虛構資料，才不會和備份混在一起
  const ops = [];
  for (const c of BK_COLS) for (const x of d[c] || []) { if (!x || !x.id) continue; const { id, ...data } = x; ops.push({ c, id: String(id), data, merge: false }); }
  for (const [id, x] of Object.entries(d.months || {})) { if (!x) continue; const { id: _, ...data } = x; ops.push({ c: 'months', id, data, merge: false }); }
  if (d.settings) await store.setSettings(d.settings);
  for (let i = 0; i < ops.length; i += 400) { await store.batch(ops.slice(i, i + 400)); toast(`還原中…（${Math.min(i + 400, ops.length)} / ${ops.length}）`); }
  return ops.length;
}
$('#restoreFile').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  let d; try { d = JSON.parse(await f.text()) } catch (x) { return toast('這個檔案打不開，請確認是下載的備份檔（.json）。') }
  if (d && d.kind === 'all' && d.nurseries) {          // 管理者下載的四間合併備份：取出目前這間
    if (!d.nurseries[NID]) return toast(`這個備份裡沒有${N.short}公托的資料。`);
    d = { ...d.nurseries[NID], app: d.app, version: d.version, nursery: NID, exportedAt: d.exportedAt };
  }
  const bad = checkBackup(d); if (bad) return toast(bad);
  const cnt = c => (d[c] || []).length, when = new Date(d.exportedAt);
  ask('從備份還原', `<p class="hint">備份時間：${when.getFullYear() - 1911} 年 ${when.getMonth() + 1} 月 ${when.getDate()} 日 ${String(when.getHours()).padStart(2, '0')}:${String(when.getMinutes()).padStart(2, '0')}<br>發票 ${cnt('invoices')} 張、憑證 ${cnt('vouchers')} 張、幼兒 ${cnt('kids')} 位。</p>
    <p class="hint">還原後，備份裡有的資料會改回備份當時的內容；備份之後才新增的資料會保留，不會被刪掉。</p>
    <p class="hint">按「還原」後，會先自動下載一份目前資料的備份，萬一還原錯了還可以再還原回來。</p>`, () => {
    if (!navigator.onLine && !DEMO) { toast('還原需要網路，請連上網路後再試一次。'); return false }
    (async () => {
      if (!(await backup('-還原前'))) return toast('目前資料的備份沒有下載成功，所以沒有還原。');
      try { const n = await restoreFrom(d); toast(`已還原 ${n} 筆資料。`) }
      catch (x) { console.error(x); toast('還原沒有完成，請確認網路後再試一次。已寫入的部分會保留。') }
    })();
  }, '還原', 'btn danger');
});

/* ===== 事件 ===== */
document.addEventListener('click', e => {
  const t = e.target.closest('button'); if (!t) return;
  if (t.id === 'undoBtn') { const f = UNDO; UNDO = null; $('#toast').hidden = true; return f && f() }
  if (t.dataset.wiz) return wizClick(t);
  if (t.id === 'helpQ') { helpTopic = HELP_OF[view] || ''; return go('help') }
  if (t.dataset.helpto) { const el = $('#h-' + t.dataset.helpto); return el && el.scrollIntoView({ block: 'start', behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' }) }
  if (t.dataset.go === 'bkall') { go('set'); const c = $('#bkCard'); if (c) { c.open = true; c.scrollIntoView({ block: 'start' }) } return }
  if (t.dataset.go) return go(t.dataset.go);
  if (t.dataset.view && t.classList.contains('tab')) return go(t.dataset.view);
  if (t.dataset.mode) { MODE = t.dataset.mode; ls.set('gongtuo.mode', MODE); render(); return toast(MODE === 'step' ? '已改成一步一步模式（只有這台裝置）。' : '已改成一般模式（只有這台裝置）。') }
  if (t.dataset.mnav && dirty && view === 'staff') return leaveGuard(() => t.click());
  if (t.dataset.mnav) { FP = null; const s = SEL_M[t.dataset.mnav], d = +t.dataset.d; const r = d === 0 ? { y: CY, m: CM } : shiftYM(s.y, s.m, d); s.y = r.y; s.m = r.m; dirty = false; return render() }
  if (t.dataset.sel) { const id = t.dataset.sel; sel.has(id) ? sel.delete(id) : sel.add(id); t.setAttribute('aria-checked', sel.has(id)); syncGrpBtns(); return updateMerge() }
  if (t.dataset.selgrp) { const ids = t.dataset.selgrp.split(','); if (grpAll(ids)) ids.forEach(id => sel.delete(id)); else { sel.clear(); ids.forEach(id => sel.add(id)) } document.querySelectorAll('[data-sel]').forEach(b => b.setAttribute('aria-checked', sel.has(b.dataset.sel))); syncGrpBtns(); return updateMerge() }
  if (t.dataset.edit) { const id = t.dataset.edit; if (t.closest('#dlgAsk')) { $('#dlgAsk').close(); return setTimeout(() => editInvGuard(id)) } return editInvGuard(id) }
  if (t.dataset.vnote) {          // 憑證做好後也能改備註（印在簽章欄下方）
    const v = S().vouchers.find(x => x.no === t.dataset.vnote); if (!v) return;
    return ask(`憑證 ${v.no} 的備註`, `<label>備註（選填，會印在簽章欄下方）<textarea id="vNoteIn" placeholder="例如：115年11月20日園務會議，誤餐費一人120元，故此次核銷XXX元">${esc(v.note || '')}</textarea></label>${v.printed ? '<p class="hint" style="font-size:15px">這張已經印過了：改好後要重印才會出現在紙上，也可以直接在紙本上手寫。</p>' : ''}`, () => {
      const note = $('#vNoteIn').value.trim(); if (note === (v.note || '')) return;
      store.update('vouchers', v.no, { note, ...(v.printed && v.notePrinted == null ? { notePrinted: v.note || '' } : {}) }).then(() => toast('備註已儲存。')).catch(fail());
    }, '儲存備註');
  }
  if (t.dataset.vinv) {          // 憑證的「修改」：一張發票直接改；好幾張先選要改哪一張
    const v = S().vouchers.find(x => x.no === t.dataset.vinv), list = (v.ids || []).map(id => S().invoices.find(x => x.id === id)).filter(Boolean);
    if (!list.length && (v.ids || []).length && !VINV_LOADED.has(v.no)) {   // 舊憑證的發票還沒載入：先讀進來再打開
      VINV_LOADED.add(v.no); toast('讀取這張憑證的發票…');
      return store.loadVoucherInvoices(v.no).then(n => { const b = n && document.querySelector(`[data-vinv="${CSS.escape(v.no)}"]`); if (b) b.click(); else if (!n) toast('找不到這張憑證的發票，可能已經刪除。') })
        .catch(e => { VINV_LOADED.delete(v.no); fail('讀取失敗，請確認網路後再試一次。')(e) });
    }
    if (list.length === 1) return editInvGuard(list[0].id);
    return ask(`修改憑證 ${v.no} 的發票`, `<p class="hint">這張憑證有 ${list.length} 張發票，要改哪一張？改了金額，憑證金額會一起更新。</p><div class="list">${list.map(x => `<div class="row"><div class="main"><div class="title">${esc(x.cat === '幼兒食材' && x.food ? x.food : x.desc)}</div><div class="meta"><span>${x.m}/${x.d}</span>${x.qty > 1 ? `<span>${x.qty} × ${fmt(x.price)}</span>` : ''}</div></div><span class="amount">${fmt(amt(x))}</span><button type="button" class="edit" data-edit="${x.id}">修改</button></div>`).join('')}</div>`, () => {}, null);
  }
  if (t.dataset.filter) { invFilter = t.dataset.filter; sel.clear(); return render() }
  if (t.dataset.cash) { cashTab = t.dataset.cash; return render() }
  if (t.dataset.batch) { VP.batch = +t.dataset.batch; return showVP() }
  if (t.dataset.jump !== undefined) return pvGo(+t.dataset.jump);
  if (t.dataset.kid) return openKid(t.dataset.kid);
  if (t.dataset.delkid) { const k = S().kids.find(x => x.id === t.dataset.delkid); return k && delKid(k) }
  if (t.dataset.restorek) { store.update('kids', t.dataset.restorek, { deleted: false, deletedAt: null }).catch(fail()); return toast('已救回這位幼兒。') }
  if (t.dataset.rcpt1) { const { y, m } = SEL_M.fee, k = monthKids(y, m).find(x => x.id === t.dataset.rcpt1); if (k) return printReceipts(y, m, [k]) }
  if (t.id === 'fpStart') { FP = FP ? null : new Set(); FPD = ''; return render() }
  if (t.dataset.fpick) { if (!FP) return; const id = t.dataset.fpick; FP.has(id) ? FP.delete(id) : FP.add(id); return fpSync() }
  if (t.id === 'fpAll') { const { y, m } = SEL_M.fee, ks = monthKids(y, m), all = ks.every(k => FP.has('k:' + k.id)); ks.forEach(k => all ? FP.delete('k:' + k.id) : FP.add('k:' + k.id)); return fpSync() }
  if (t.id === 'fpPrint') { const { y, m } = SEL_M.fee, ks = monthKids(y, m).filter(k => FP.has('k:' + k.id)); if (!ks.length) return toast('請先勾選月費收據。'); return printReceipts(y, m, ks, [...FP].some(id => id.startsWith('x:'))) }
  if (t.id === 'fpCancel') { FP = null; FPD = ''; return render() }
  if (t.id === 'fpApply') return t.getAttribute('aria-disabled') === 'true' ? toast('請先勾選收據。') : fpApply();
  if (t.dataset.delcat) return delCategory(t.dataset.delsrc, t.dataset.delcat, t);
  if (t.dataset.xrnew) { const { y, m } = SEL_M.fee; return openXR(y, m, t.dataset.xrnew) }
  if (t.dataset.xr) { const { y, m } = SEL_M.fee; return openXR(y, m, null, t.dataset.xr) }
  if (t.dataset.xrprint) { const { y, m } = SEL_M.fee; return printXR(y, m, t.dataset.xrprint) }
  if (t.dataset.xrdel) {
    const { y, m } = SEL_M.fee, id = t.dataset.xrdel, r = (monthDoc(y, m).xr || {})[id]; $('#dlgAsk').close();
    store.set('months', ymKey(y, m), { y, m, xr: { [id]: null } }).catch(fail());
    return toast(r && r.no ? `已刪除收據 ${rcptNo(r.no)}。這個號碼不會再用到，紙本請註明作廢。` : '已刪除收據。', () => { store.set('months', ymKey(y, m), { y, m, xr: { [id]: r } }).catch(fail()); toast('已復原') });
  }
  if (t.id === 'rDateReset') { const { y, m } = SEL_M.fee; store.set('months', ymKey(y, m), { y, m, rcptDate: null }).catch(fail()); const r = autoReceiptDate(y, m); return toast(`${m} 月收據日期改回 ${r.m}/${r.d}。`) }
  if (t.id === 'nextNo') { SEL_M.vou = { y: CY, m: CM }; return go('vou') }
  if (t.id === 'mgMove' && MG) return moveDialog(MG.cat, MG.over, mergeGuardShow);
  if (t.id === 'mgSplit' && MG) { MG.split = !MG.split; return mergeGuardShow() }
  if (t.id === 'hgSplit' && HG) { HG.split = !HG.split; const { y, m } = SEL_M.staff; return hrGuardShow(y, m) }
  if (t.id === 'alertToggle') { alertOpen = !alertOpen; return renderAlerts() }
  if (t.dataset.printv) return printVoucher(S().vouchers.find(x => x.no === t.dataset.printv));
  if (t.dataset.cancelv) {
    const v = S().vouchers.find(x => x.no === t.dataset.cancelv);
    if (v.settled) { const st = S().settlements.find(s => s.id === v.settled); return toast(`這張已列在${st ? `${st.m} 月第 ${st.n} 次` : ''}零用金結報清單，請先到「零用金結算」按「退回」再取消。`) }
    const mate = S().vouchers.find(x => !x.deleted && (x.no === v.split2 || x.no === v.splitOf)), both = [v, mate].filter(Boolean);
    return ask(`取消憑證 ${both.map(x => x.no).join('、')}`, `<p class="hint">${esc(v.desc)}，${fmt(v.amount)} 元。${mate ? `這張和 ${esc(mate.no)} 是同一批發票拆成的兩張，會一起取消。` : ''}取消後${v.kind === 'inv' ? '這些發票會回到「還沒做憑證」，' : ''}憑證放進垃圾桶 30 天，可以救回。編號不會被重複使用；想讓下一張沿用這個編號，取消後到「更多 → 垃圾桶」按「永久刪除」。</p>`, () => {
      store.batch([...both.map(x => ({ c: 'vouchers', id: x.no, update: { deleted: true, deletedAt: Date.now() } })), ...both.flatMap(x => (x.ids || []).map(id => ({ c: 'invoices', id, update: { voucher: null } })))]).catch(fail());
      toast(`已取消 ${both.map(x => x.no).join('、')}。`);
    }, mate ? '取消這兩張憑證' : '取消這張憑證', 'btn danger');
  }
  if (t.dataset.purgev) {
    const v = S().vouchers.find(x => x.no === t.dataset.purgev); if (!v) return;
    // 拆單的兩張一起刪，不留下單獨一張營運收入的憑證
    const both = [v, S().vouchers.find(x => x.deleted && (x.no === v.split2 || x.no === v.splitOf))].filter(Boolean).sort((a, b) => a.no < b.no ? -1 : 1), nos = both.map(x => x.no).join('、');
    return ask(`永久刪除 ${nos}`, `<p class="hint">${both.length > 1 ? '這兩張是同一筆發票拆成的憑證，會一起刪除。' : ''}刪除後沒辦法救回，${esc(nos)} ${both.length > 1 ? '這兩個' : '這個'}編號會空出來，下一張新做的${v.m} 月憑證會用這個編號。</p>${both.some(x => x.printed) ? '<p class="hint">已經印過的紙本請作廢，以免和新的那張同號。</p>' : ''}`, () => {
      store.batch(both.map(x => ({ c: 'vouchers', id: x.no, remove: true }))).catch(fail('沒有刪除成功，請再試一次。'));
      toast(`已永久刪除，下一張${v.m} 月憑證會用 ${both[0].no}。`);
    }, '永久刪除', 'btn danger');
  }
  if (t.dataset.cashsel) { const id = t.dataset.cashsel; cashOff.has(id) ? cashOff.delete(id) : cashOff.add(id); return render() }
  if (t.dataset.unsettle) return unsettle(t.dataset.unsettle);
  if (t.dataset.rsper) { [RS_F, RS_T] = t.dataset.rsper.split('-').map(Number); return render() }
  if (t.dataset.rsreal) { RS_REAL = t.dataset.rsreal === '1'; return render() }
  if (t.dataset.budy) { const v = +t.dataset.budy; if (v === BUD_Y) return; return leaveGuard(() => { BUD_Y = v; BUD_OPEN = true; render() }) }
  if (t.id === 'budPrev') { const show = () => { const b = $('#budBox'); if (b) { b.open = true; b.scrollIntoView({ block: 'start', behavior: 'smooth' }) } }; if (BUD_Y === CY - 1) return show(); return leaveGuard(() => { BUD_Y = CY - 1; BUD_OPEN = true; render(); show() }) }
  if (t.id === 'budAdd') { $('#budNew').insertAdjacentHTML('beforeend', '<tr><td><input type="text" class="newname" data-newname aria-label="新項目名稱" placeholder="項目名稱"></td><td><input type="number" inputmode="numeric" data-newbud aria-label="新項目預算" placeholder="金額"></td><td></td></tr>'); return $('#budNew tr:last-child input').focus() }
  if (t.dataset.gobud) { BUD_OPEN = true; if (BUD_Y !== CY && !(dirty && view === 'report')) { BUD_Y = CY; if (view === 'report') render() } const done = () => { const b = $('#budBox'); if (b) { b.open = true; b.scrollIntoView({ block: 'start', behavior: 'smooth' }) } }; if (view === 'report') return done(); go('report'); return setTimeout(done, 60) }
  if (t.dataset.move != null) return moveDialog(t.dataset.move);
  if (t.dataset.unmove) { const r = (N.wbMoves || []).find(x => x.id === t.dataset.unmove); if (!r) return; return ask('還原挪用', `<p class="hint">把${esc(r.to)}的 ${fmt(r.amount)} 元還給${esc(r.from)}？${wbLeft(r.to) < r.amount ? `還原後${esc(r.to)}會超支 ${fmt(r.amount - wbLeft(r.to))} 元。` : ''}</p>`, () => undoMove(r.id), '還原') }
  if (t.dataset.restorei) { store.update('invoices', t.dataset.restorei, { deleted: false, deletedAt: null }).catch(fail()); toast('已救回這張發票。'); return }
  if (t.dataset.restorev) {
    const v = S().vouchers.find(x => x.no === t.dataset.restorev);
    const bad = (v.ids || []).some(id => { const x = S().invoices.find(i => i.id === id); return !x || x.voucher || x.deleted; });
    if (bad) return toast('這張憑證的發票已經做成別的憑證或被刪除，沒辦法救回。請重新勾選發票建立。');
    const mate = S().vouchers.find(x => x.deleted && (x.no === v.split2 || x.no === v.splitOf)), both = [v, mate].filter(Boolean);
    store.batch([...both.map(x => ({ c: 'vouchers', id: x.no, update: { deleted: false, deletedAt: null } })), ...both.flatMap(x => (x.ids || []).map(id => ({ c: 'invoices', id, update: { voucher: x.no } })))]).catch(fail()); toast(`已救回 ${both.map(x => x.no).join('、')}。`);
    return;
  }
  if (t.dataset.printset) { const s = S().settlements.find(x => x.id === t.dataset.printset); return openPreview({ title: `代墊金結報清單（${s.m} 月第 ${s.n} 次）`, pages: cashSheet(s.rows, `${s.m} 月第 ${s.n} 次結算（${s.date}）`, s.y, s.m) }) }
  if (t.dataset.editnote) {          // 修改月費備註：只改文字，順序和編號不變
    const { y, m } = SEL_M.fee, key = t.dataset.editnote, d = monthDoc(y, m), n = monthNotes(d).find(x => x.key === key); if (!n) return;
    const k = S().kids.find(x => x.id === n.kid), printed = !!(d.rcptNos || {})[n.kid];
    return ask(`修改備註${k ? `（${k.name}）` : ''}`, `<label>備註<textarea id="noteEditIn">${esc(n.text || '')}</textarea></label>${printed ? '<p class="hint" style="font-size:15px">這位孩子的收據已經印過：改好後要重印這張收據，紙上才會換成新的備註。</p>' : ''}`, () => {
      const text = $('#noteEditIn').value.trim();
      if (!text) { toast('備註不能是空白。不要這則備註請按「刪除」。'); return false }
      if (text === (n.text || '')) return;
      const keep = printed && n.textPrinted == null ? { textPrinted: n.text || '' } : {};
      if (key.startsWith('old')) {      // 舊資料的備註陣列
        const notes = [...(d.notes || [])], i = +key.slice(3); notes[i] = { ...notes[i], text, ...keep };
        store.set('months', ymKey(y, m), { y, m, notes }).catch(fail());
      } else store.set('months', ymKey(y, m), { y, m, noteMap: { [key]: { ...(d.noteMap || {})[key], text, ...keep } } }).catch(fail());
      toast(printed ? '備註已修改。這位的收據已經印過，要重印才會更新。' : '備註已修改。');
    }, '儲存');
  }
  if (t.dataset.delnote) {
    const { y, m } = SEL_M.fee, key = t.dataset.delnote, d = monthDoc(y, m);
    if (key.startsWith('old')) {      // 舊資料的備註陣列
      const notes = [...(d.notes || [])], i = +key.slice(3), n = notes[i];
      notes.splice(i, 1); store.set('months', ymKey(y, m), { y, m, notes }).catch(fail());
      return toast('已刪除備註。', () => { const cur = [...(monthDoc(y, m).notes || [])]; cur.splice(i, 0, n); store.set('months', ymKey(y, m), { y, m, notes: cur }).catch(fail()); toast('已復原') });
    }
    const n = (d.noteMap || {})[key];
    store.set('months', ymKey(y, m), { y, m, noteMap: { [key]: null } }).catch(fail());
    return toast('已刪除備註。', () => { store.set('months', ymKey(y, m), { y, m, noteMap: { [key]: n } }).catch(fail()); toast('已復原') });
  }
  if (t.dataset.delincome) { const id = t.dataset.delincome; return ask('刪除撥款收入', '<p class="hint">確定要刪除這筆撥款收入嗎？</p>', () => { store.remove('incomes', id).catch(fail()); toast('已刪除。') }, '刪除', 'btn danger') }
  if (t.dataset.split) {          // 拆單：在這一列下面多兩行（① 委辦付多少、② 營運自動算），按「儲存本月人事費」才存
    const i = t.dataset.split, box = document.querySelector(`[data-splitbox="${i}"]`), on = box.hidden;
    box.hidden = !on; document.querySelector(`[data-psrc="${i}"]`).hidden = on; document.querySelector(`[data-splitlab="${i}"]`).hidden = !on;
    t.textContent = on ? '取消拆單' : '拆單'; t.setAttribute('aria-pressed', String(on)); dirty = true;
    const wb = document.querySelector(`[data-pwb="${i}"]`);
    if (on && wb.value === '') { const tot = +document.querySelector(`[data-pamt="${i}"]`).value || 0, others = [...document.querySelectorAll('[data-pamt]')].reduce((a, el) => { const k = el.dataset.pamt; if (k === i) return a; const sp = !document.querySelector(`[data-splitbox="${k}"]`).hidden; return a + (sp ? +document.querySelector(`[data-pwb="${k}"]`).value || 0 : document.querySelector(`[data-psrc="${k}"]`).value === '委辦費-人事費' ? +el.value || 0 : 0) }, 0);
      const { y, m } = SEL_M.staff, before = wbPersonUsed() - payrollRows(y, m).filter(r => paySrc(r) === '委辦費-人事費').reduce((a, r) => a + payAmt(r), 0);
      wb.value = Math.max(0, Math.min(tot, (+N.wbPersonBudget || 0) - before - others)); }
    paySync(i); if (on) wb.focus();
    return;
  }
  if (t.dataset.hr) {
    const kind = t.dataset.hr, { y, m } = SEL_M.staff;
    const staffOpts = (N.staff || []).map(n => `<option>${esc(n)}</option>`).join('');
    const remain = (+N.wbPersonBudget || 0) - wbPersonUsed();
    const title = { bday: '新增生日禮金', sub: '新增代班薪資', bonus: '新增年終獎金' }[kind];
    const sb = kind === 'sub' && subBiz(y);
    const body = sb
      ? `<label>代班人員姓名<input type="text" id="hrName"></label><label>金額<input type="number" inputmode="numeric" id="hrAmt"></label><p class="hint">${y} 年起代班薪資記「${y === CY && outNow().includes(SUB_CAT) ? OPB : WB}」，項目「${SUB_CAT}」。</p>${y === CY && !outNow().includes(SUB_CAT) && +N.wbBizTotal && (N.budget || {})[SUB_CAT] == null ? `<p class="status warn">${y} 年的預算還沒填「${SUB_CAT}」，請到「報表 → 委辦費預算與挪用 → 設定預算」填上；這筆先照樣記委辦費-業務費。</p>` : ''}<div class="status warn mguard" id="hrGuard" hidden></div>`
      : kind === 'sub'
      ? `<label>代班人員姓名<input type="text" id="hrName"></label><label>金額<input type="number" inputmode="numeric" id="hrAmt"></label><label>經費來源<select id="hrSrc"><option ${remain > 0 ? 'selected' : ''}>委辦費-人事費</option><option ${remain > 0 ? '' : 'selected'}>營運收入支應-人事費</option></select></label>`
      : `<label>員工<select id="hrName">${staffOpts}</select></label><label>金額<input type="number" inputmode="numeric" id="hrAmt" value="${kind === 'bday' ? bdayAmt() : ''}"></label>`;
    ask(title, body + `<p class="hint">會編在 ${nextNo(y, m)}。</p>`, () => {
      const name = $('#hrName').value.trim(), a = +$('#hrAmt').value || 0;
      if (!name || !(a > 0)) { toast('請填姓名和金額。'); return false }
      if (sb) {
        hrGuardShow(y, m);
        if (HG && !HG.split) { toast('委辦業務費不夠，請先選處理方式。'); return false }
        createSubBiz(y, m, name, a).then(vs => { HG = null; render(); toast(`已新增 ${vs.map(v => v.no).join('、')}。`) }).catch(fail('沒有建立成功，請確認網路後再試一次。'));
        return;
      }
      const data = kind === 'bday' ? bdayData(y, m, name, a)
        : kind === 'bonus' ? bonusData(y, name, a)
          : { payee: name, src: $('#hrSrc').value, desc: `${y}年${m}月代班薪資(${name})`, amount: a };
      createHrVoucher(data).then(v => toast(`已新增 ${v.no}。`)).catch(fail('沒有建立成功，請確認網路後再試一次。'));
    }, '新增');
    if (sb) { HG = null; $('#hrAmt').oninput = () => hrGuardShow(y, m) }
    return;
  }
  switch (t.id) {
    case 'add': if (MODE === 'step') return openWiz(); editId = null; vendorsList(); fillInvForm(null); return $('#dlgInv').showModal();
    case 'moreBtn': return $('#tabs').classList.contains('open') ? closeMore() : openMore();
    case 'moreShade': return closeMore();
    case 'leaveDemo': return leaveDemo();
    case 'updateBtn': return location.reload();
    case 'selClear': sel.clear(); return render();
    case 'selMerge': if (t.getAttribute('aria-disabled') === 'true') return toast('只有同一類別、同一個付款對象的發票可以合併。'); return openMerge();
    case 'vStart': {
      const { y, m } = SEL_M.vou, d = monthDoc(y, m), cur = +d.vUsedTo || 0;
      return ask(`${m} 月憑證起始編號`, `<p class="hint">這個月在系統之外（手寫、Excel）已經做過憑證的話，填最後用到的號碼，系統會從下一號接著編，不會重複。沒有就留空白。</p>
        <label>這個月已經用到第幾號（${pre(y, m)}<b>__</b>）<input type="number" id="vUsed" inputmode="numeric" min="0" max="99" value="${cur || ''}" placeholder="例如 15"></label>`, () => {
        const v = $('#vUsed').value === '' ? 0 : Math.floor(+$('#vUsed').value);
        if (!(v >= 0 && v <= 99)) { toast('請填 0 到 99 的號碼。'); return false }
        const clash = vouchersOf(y, m).filter(x => +x.no.slice(pre(y, m).length) <= v && +x.no.slice(pre(y, m).length) > (+N.reserved || 0));
        store.set('months', ymKey(y, m), { y, m, vUsedTo: v }).catch(fail());
        const used = new Set(vouchersOf(y, m).concat(S().vouchers.filter(x => x.deleted && x.y === y && x.m === m)).map(x => +x.no.slice(pre(y, m).length))); let nx = Math.max(v, +N.reserved || 0) + 1; while (used.has(nx)) nx++;
        toast(v ? `已設定，${m} 月下一張憑證從 ${pre(y, m)}${String(nx).padStart(2, '0')} 開始。${clash.length ? `注意：系統裡已經有 ${clash.map(x => x.no).join('、')}，號碼和手寫的重疊，請確認。` : ''}` : '已清除，從保留號碼之後開始編。');
      }, '儲存');
    }
    case 'printV': if (t.getAttribute('aria-disabled') === 'true') return toast('這個月還沒有憑證可以印。'); return startVoucherPrint();
    case 'cashAll': { const po = pettyOpen(), allOn = po.every(x => !cashOff.has(x.id)); po.forEach(x => allOn ? cashOff.add(x.id) : cashOff.delete(x.id)); return render() }
    case 'settle': {
      if (t.getAttribute('aria-disabled') === 'true') return toast('請先勾選要結算的發票。');
      const po = pettyPicked(), noV = po.filter(x => !x.voucher), rest = pettyOpen().length - po.length;
      const unp = [...new Set(po.filter(x => x.voucher && !x.isV).map(x => x.voucher))].map(no => S().vouchers.find(v => v.no === no)).filter(v => v && !v.printed);
      const total = po.reduce((a, x) => a + amt(x), 0);
      if (noV.length || unp.length) return ask('結算前請先確認', `<p class="hint">下面這些還沒處理，結算後就不容易補：</p>
        <div class="list">${noV.length ? `<button type="button" class="row linkrow" data-go="inv"><div class="main"><div class="title">${noV.length} 張發票還沒做憑證</div><div class="meta">${noV.map(x => esc(x.cat === '幼兒食材' ? '幼兒食材' : x.desc)).join('、')}</div></div><span class="go" aria-hidden="true">›</span></button>` : ''}
        ${unp.length ? `<button type="button" class="row linkrow" data-go="vou"><div class="main"><div class="title">${unp.length} 張憑證還沒印</div><div class="meta">${unp.map(v => esc(v.no)).join('、')}</div></div><span class="go" aria-hidden="true">›</span></button>` : ''}</div>
        <p class="hint" style="font-size:15px">按上面的項目可以直接去處理。確定這次先不處理，再按「仍要結算」。</p>`, doSettle, '仍要結算', 'btn');
      return ask('結算到今天', `<p class="hint">會把勾選的 ${po.length} 張主任代墊（發票、生日禮金、考核獎金）結成 ${CM} 月第 ${nextSettleN()} 次結報清單，合計 ${fmt(total)} 元。${rest ? `沒勾選的 ${rest} 張留在本期，下次再結算。` : '結算後清單會清空，重新累計。'}</p>`, doSettle, '結算');
    }
    case 'printCash': return openPreview({ title: '代墊金結報清單（本期，還沒結算）', pages: cashSheet(pettyPicked(), '本期（尚未結算）', CY, CM) });
    case 'printFood': { const { y, m } = SEL_M.food; return openPreview({ title: '食材費統計', pages: foodSheet(y, m) }) }
    case 'printRcptAll': {
      const { y, m } = SEL_M.fee, kids = monthKids(y, m); if (!kids.length) return toast('還沒有幼兒名單。');
      return printReceipts(y, m, kids);
    }
    case 'addKid': return openKid(null);
    // 協會借用號碼的按鈕 12/03 拿掉（協會改成自己登入各間開收據）；之前標記過的號碼照樣跳過（rcptSkip）
    case 'savePay': {
      const { y, m } = SEL_M.staff, q = (k, i) => document.querySelector(`[data-${k}="${i}"]`);
      const rows = payrollRows(y, m).map((r, i) => {
        const total = +q('pamt', i).value || 0, split = !q('splitbox', i).hidden;
        return split ? { name: r.name, src: '委辦費-人事費', amount: total, split: true, wb: +q('pwb', i).value || 0 } : { name: r.name, src: q('psrc', i).value, amount: total };
      });
      const bad = rows.find(r => r.split && (r.wb <= 0 || r.wb >= r.amount));
      if (bad) return toast(`${bad.name} 拆單的金額不對：① 委辦費付的要大於 0、小於薪資總額。不拆單請按「取消拆單」。`);
      store.set('months', ymKey(y, m), { y, m, payroll: rows, supervisor: +$('#supAmt').value || 0 }).catch(fail());
      // 拆單的營運那份：沒有就建一張「薪資(2)」，金額變了就改，取消拆單就把那張取消
      const make = [], ops = [];
      for (const r of rows) {
        const v2 = split2Of(y, m, r.name);
        if (r.split) { const op = r.amount - r.wb; if (!v2) make.push({ payee: r.name, src: '營運收入支應-人事費', desc: `${y}年${m}月薪資(2)`, amount: op, hrType: 'split' }); else if (+v2.amount !== op) ops.push({ c: 'vouchers', id: v2.no, update: { amount: op } }); }
        else if (v2 && !v2.settled) ops.push({ c: 'vouchers', id: v2.no, update: { deleted: true, deletedAt: Date.now() } });
      }
      if (ops.length) store.batch(ops).catch(fail());
      const after = () => bdayMissing(y, m).length ? makeBdays(y, m, `已儲存 ${m} 月人事費，也`) : null;
      if (make.length) return createHrBatch(make).then(vs => { toast(`已儲存 ${m} 月人事費。拆單的營運那份另外建了 ${vs.map(v => `${v.no}（${v.payee}）`).join('、')}。`); after() }).catch(fail('拆單的憑證沒有建立成功，請確認網路後再按一次儲存。'));
      if (after()) return;
      return toast(`已儲存 ${m} 月人事費。${ops.length ? '拆單的營運那份已一起更新。' : ''}`);
    }
    case 'meritMake': {
      const { y } = SEL_M.staff, per = $('#meritPer').value;
      const list = (N.staff || []).map(n => ({ n, ...(meritDraft[n] || {}) })).filter(r => +r.a > 0 && !meritOf(per, r.n));
      if (!list.length) return toast('請先選等第或填金額。');
      const total = list.reduce((a, r) => a + +r.a, 0);
      return ask('建立考核獎金憑證', `<p class="hint">${esc(per)}考核獎金，會建立 ${list.length} 張，共 ${fmt(total)} 元：</p><div class="list">${list.map(r => `<div class="row"><div class="main"><div class="title">${esc(r.n)}</div><div class="meta"><span>${esc(r.g || '')}</span></div></div><span class="amount">${fmt(+r.a)}</span></div>`).join('')}</div>`, () => {
        createHrBatch(list.map(r => meritData(per, r.n, r.g || '', +r.a))).then(vs => {
          vs.forEach(v => delete meritDraft[v.payee]); meritPer = per;
          if (!dirty) render(); else toast('已建立，存好人事費後畫面會更新。');
          toast(`已建立 ${vs.length} 張考核獎金：${vs[0].no}～${vs[vs.length - 1].no}。接著按上方的「列印＋領據」填寫領據。`);
        }).catch(fail('沒有全部建立成功，請確認網路後再試一次；已建立的會顯示編號。'));
      }, '建立');
    }
    case 'bdayMake': { const { y, m } = SEL_M.staff; return makeBdays(y, m) }
    case 'bonusMake': {
      if (t.getAttribute('aria-disabled') === 'true') return toast('每位員工的年終獎金都已經建立了。');
      const { y } = SEL_M.staff, list = (N.staff || []).map((n, i) => ({ n, a: +(document.querySelector(`[data-bonus="${i}"]`) || {}).value || 0 })).filter(r => r.a > 0 && !bonusOf(y, r.n));
      if (!list.length) return toast('請先填年終獎金金額。');
      const total = list.reduce((a, r) => a + r.a, 0);
      return ask('建立年終獎金憑證', `<p class="hint">會建立 ${list.length} 張，共 ${fmt(total)} 元，經費來源是營運收入支應-年終獎金：</p><div class="list">${list.map(r => `<div class="row"><div class="main"><div class="title">${esc(r.n)}</div></div><span class="amount">${fmt(r.a)}</span></div>`).join('')}</div>`, () => {
        createHrBatch(list.map(r => bonusData(y, r.n, r.a))).then(vs => {
          vs.forEach(v => delete bonusDraft[v.payee]);
          if (dirty) vs.forEach(v => { const i = (N.staff || []).indexOf(v.payee), inp = document.querySelector(`[data-bonus="${i}"]`); if (inp) inp.closest('label').outerHTML = `<span class="amount">${fmt(v.amount)}（${esc(v.no)}）</span>` }); else render();
          toast(`已建立 ${vs.length} 張年終獎金：${vs[0].no}～${vs[vs.length - 1].no}。`);
        }).catch(fail('沒有全部建立成功，請確認網路後再試一次；已建立的會顯示編號。'));
      }, '建立');
    }
    case 'addIncome': { const periods = incPeriods(CY), mOpt = (y, m, t) => `<option value="${y}-${m}" ${y === CY && m === CM ? 'selected' : ''}>${t}</option>`, ms = Array.from({ length: 12 }, (_, i) => i + 1);
      return ask('新增撥款收入', `<div class="two"><label>到帳月份<select id="inM">${prevOn() ? `<optgroup label="${CY} 年（今年）">${ms.map(m => mOpt(CY, m, `${m} 月`)).join('')}</optgroup><optgroup label="${CY - 1} 年（去年）">${ms.reverse().map(m => mOpt(CY - 1, m, `去年 ${m} 月`)).join('')}</optgroup>` : ms.map(m => mOpt(CY, m, `${m} 月`)).join('')}</select></label><label>來源<select id="inS">${INCOME_SRC.map(s => `<option>${s}</option>`).join('')}</select></label></div>
      <div id="inPWrap" hidden><label>期別（年度報表上每一期各一列）<select id="inP">${periods.map(p => `<option>${p}</option>`).join('')}<option value="__other">其他（自己填）</option></select></label><label id="inPOther" hidden>名稱<input type="text" id="inPO" placeholder="例如：契變第一~第三期補助款差額"></label></div>
      <label>金額<input type="number" inputmode="numeric" id="inA"></label><label>說明（選填）<input type="text" id="inN"></label>`, () => {
      const a = +$('#inA').value || 0; if (!(a > 0)) { toast('請填金額。'); return false }
      const src = $('#inS').value; let label = '';
      if (src === '縣府補助款') { label = $('#inP').value === '__other' ? $('#inPO').value.trim() : $('#inP').value; if (!label) { toast('請填補助款名稱。'); return false } }
      const [y, m] = $('#inM').value.split('-').map(Number); store.set('incomes', store.newId('incomes'), { y, m, ym: ymNum(y, m), source: src, label, amount: a, note: $('#inN').value.trim(), createdAt: Date.now() }, false).catch(fail()); toast(y < CY ? `已新增到去年（${y} 年）${m} 月。` : '已新增。')
    }, '新增'); }
    case 'exportBiz': return exportBiz();
    case 'exportStaff': return exportStaff();
    case 'exportFee': return exportFee();
    case 'printSign': return printSign(SEL_M.fee.y, SEL_M.fee.m);
    case 'exportYear': return exportYear();
    case 'printYear': return openPreview({ title: `年度經費報表（${CY} 年）`, pages: [annualPrint(annual(CY))], land: true });
    case 'importYear': return $('#importFile').click();
    case 'manEdit': return openManEdit();
    case 'manEditPrev': return openManEdit(CY - 1);
    case 'toResult': return $('#rsSec').scrollIntoView({ block: 'start', behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth' });
    case 'rsCopy': return rsCopy();
    case 'rsDocx': return rsDocx();
    case 'saveRsIns': {
      const v = $('#rsIns').value.trim(), y = RS_Y; if (v === '' || !(+v >= 0)) return toast('請填家長繳的兒童團體保險費合計，沒有收就填 0。');
      const key = rsWith(y, () => insIncome(y)).key; store.setSettings({ insIn: { [y]: { a: Math.round(+v), ms: key } } }).catch(fail()); return toast('已儲存，收付已重新比對。')
    }
    case 'govReport': { if (!rsLoaded(RS_Y)) return toast('資料還在讀取，請稍等一下。'); const y = RS_Y; return openPreview({ title: `${y} 年 ${curT()}經費支出摘要`, pages: [rsWith(y, () => govSheet(y, RS_F, RS_T))] }) }
    case 'rsXlsx': return rsXlsx();
    case 'rsKeep': store.setSettings({ rsPers: [...(N.rsPers || []), `${RS_F}-${RS_T}`] }).catch(fail()); return toast(`已儲存常用期間 ${curT()}。`);
    case 'rsDrop': { const k = `${RS_F}-${RS_T}`, old = N.rsPers || []; store.setSettings({ rsPers: old.filter(p => p !== k) }).catch(fail()); return toast(`已從常用移除 ${curT()}。`, () => store.setSettings({ rsPers: old }).catch(fail())) }
    case 'demoAlert': return getAlerts().length ? maybeAlert(true) : toast('目前沒有重要提醒。');
    case 'backup': return backup();
    case 'backupAll': return backupAll();
    case 'feeAll': return feeAll(view === 'fee' ? SEL_M.fee.y : CY);
    case 'restore': return $('#restoreFile').click();
    case 'logout': return ask(DEMO ? '離開範例資料' : '登出這台裝置', `<p class="hint">${DEMO ? '範例資料不會保留。' : '登出後要重新輸入序號才能進入。資料都存在雲端，不會不見。'}</p>`, () => { if (DEMO) leaveDemo(); else store.logout().then(() => location.reload()) }, DEMO ? '離開' : '登出', 'btn danger');
    case 'saveBasic': {
      const p = { short: $('#sShort').value.trim(), code: $('#sCode').value.trim(), full: $('#sFull').value.trim(), tax: $('#sTax').value.trim(), director: $('#sDir').value.trim(), pi: $('#sPI').value.trim(), reserved: +$('#sRes').value || 9, petty: +$('#sPetty').value || 0, supervisor: +$('#sSup').value || 0, assoc: $('#sAssoc').value.trim() };
      if (!p.code || !p.short) return toast('簡稱和憑證代字不能空白。');
      store.setSettings(p).catch(fail()); return toast('已儲存公托資料。');
    }
    case 'saveBday': {
      const list = []; (N.staff || []).forEach((n, i) => { const v = +(document.querySelector(`[data-bday="${i}"]`) || {}).value; if (v) list.push({ n, m: v }) });
      store.setSettings({ staffBday: list, bdayAmt: +$('#sBdayAmt').value || 500 }).catch(fail());
      return toast(`已儲存 ${list.length} 位員工的生日月份。`);
    }
    case 'saveStaff': { const staff = $('#sStaff').value.split('\n').map(s => s.trim()).filter(Boolean); store.setSettings({ staff }).catch(fail()); return toast(`已儲存 ${staff.length} 位員工。`) }
    case 'saveLect': {
      const r = {}; for (const o of LECT_LV) { const v = +document.querySelector(`[data-lrate="${o.k}"]`).value; if (!(v > 0)) return toast(`請填${o.t}的時薪。`); r[o.k] = v }
      store.setSettings({ lectRates: r }).catch(fail()); return toast('講師費時薪已儲存。');
    }
    case 'saveRcpt': {
      const n = +$('#sRcpt').value, day = +$('#sRDay').value; if (!(n > 0)) return toast('請填號碼。'); if (!(day >= 1 && day <= 31)) return toast('收據日期請填 1 到 31。');
      const dOpt = +$('#sRDayOpt').value || 0, dCon = +$('#sRDayCon').value || 0;
      if (dOpt > 31 || dCon > 31 || dOpt < 0 || dCon < 0) return toast('日期請填 1 到 31，或留空白。');
      store.setSettings({ receiptNextY: { [CY]: n }, rcptDay: day, rcptDayOpt: dOpt, rcptDayContract: dCon, payGov: $('#sPayGov').value.trim() || '屏東縣政府', payAssoc: $('#sPayAssoc').value.trim() || '中華頭心手希望教育協會', rcvUnit: $('#sRcvUnit').value.trim() }).catch(fail()); return toast('已儲存。')
    }
    case 'saveBudget': {
      if (clock().getFullYear() - 1911 !== CY) { dirty = true; return toast('已經跨年了，這個畫面還是去年的。請重新整理後再填。') }
      const budget = {}, usedBefore = {}, nx = BUD_Y > CY, y = BUD_Y, pv = y < CY, add = [], rows = pv ? prevItems(y) : budRows(y); BUD_OPEN = true;
      const stop = m => { dirty = true; toast(m) };
      rows.forEach((k, i) => { budget[k] = +document.querySelector(`[data-bud="${i}"]`).value || 0; if (!nx) usedBefore[k] = +document.querySelector(`[data-used="${i}"]`).value || 0 });
      for (const tr of document.querySelectorAll('#budNew tr')) {
        const name = tr.querySelector('[data-newname]').value.trim(), amt = +tr.querySelector('[data-newbud]').value || 0; if (!name && !amt) continue;
        if (!name) return stop('新增的項目請填名稱。'); if (!(amt > 0)) return stop(`請填「${name}」的金額。`);
        const g = cats().find(g => g.items.includes(name)); if (rows.includes(name) || add.includes(name)) return stop(`「${name}」已經有了，請直接在那一列填金額。`);
        if (g) return stop(`「${name}」已經是「${g.src}」的類別，請換一個名稱。`);
        add.push(name); budget[name] = amt;
      }
      const total = +$('#sBT').value || 0, sum = Object.values(budget).reduce((a, b) => a + b, 0);
      const cusBudget = {}; cusSrcNames(y).forEach((k, i) => { const el = document.querySelector(`[data-cusbud="${i}"]`); if (el) cusBudget[k] = +el.value || 0 });   // 清空的存 0（設定是合併寫入，不能只少一個 key）
      const p = +$('#sPB').value || 0, a = +$('#sAdm').value || 0, diff = total && sum !== total ? `，但細項合計 ${fmt(sum)} 和總額 ${fmt(total)} 不一樣，請再確認。` : '';
      if (pv) {
        savePrevBudget(y, { p, b: total, a, items: budget, ub: usedBefore, pb: +$('#sPU').value || 0, cb: cusBudget }).catch(fail());
        return toast(`已儲存 ${y} 年（去年）預算${diff || `，${CY} 年的沒有變。`}`);
      }
      const X = nx && (N.budNext || {}).y === y ? N.budNext : {};
      if (nx && !p && !total && !a && !sum) { if (!N.budNext) return toast('還沒填金額。'); store.setSettings({ budNext: null }).catch(fail()); return toast(`已清除先填的 ${y} 年預算。`) }
      // 年中（預算已經是今年的）直接把金額改成 0 的，當作挪用，不移走
      const mid = !nx && budYear() === CY ? rows.filter(k => !budget[k] && +(N.budget || {})[k] > 0) : [], pu = nx ? 0 : +$('#sPU').value || 0;
      const save = (out, stay) => {
        const extra = [add.length ? `新增 ${add.join('、')}` : ''];
        if (nx) {
          const adds = [...(X.add || []).filter(k => budget[k] > 0 && !cats().some(g => g.items.includes(k))), ...add], old = Object.fromEntries(Object.keys(X.items || {}).map(k => [k, 0]));
          store.setSettings({ budNext: { y, p, b: total, a, items: { ...old, ...budget }, cb: cusBudget, add: adds, out, keep: stay } }).catch(fail());
          return toast(diff ? `已儲存 ${y} 年預算${diff}` : `已儲存 ${y} 年預算，${y}/1/1 起自動換上${out.length ? `，${out.length} 項改記營運收入支應` : ''}。`);
        }
        const was = outNow(), back = was.filter(k => budget[k] > 0), patch = {};
        if (add.length || out.length || back.length) patch.cats = catsMove(cats(), { add, out, back });
        if (out.length || back.length) patch.wbOut = [...was.filter(k => !back.includes(k)), ...out];
        if (stay.length) patch.wbKeep = { [y]: stay };
        store.setSettings({ budget, usedBefore, wbBizTotal: total, wbPersonBudget: p, wbPersonUsedBefore: pu, admBudget: a, cusBudget, contractY: contractKeep(CY, { p, b: total, a }), ...patch }).catch(fail());
        if (out.length) extra.push(`${out.join('、')}改記營運收入支應`); if (back.length) extra.push(`${back.join('、')}移回委辦費`);
        const ex = extra.filter(Boolean).join('；'); toast(diff ? `已儲存 ${CY} 年預算${diff}` : `已儲存 ${CY} 年預算${ex ? '：' + ex : ''}。`);
      };
      const kept = [...new Set([...(nx ? X.keep || [] : (N.wbKeep || {})[y] || []), ...mid])].filter(k => !(budget[k] > 0));
      const zero = zeroItems(y, budget, total, add.reduce((x, k) => x + budget[k], 0)).filter(k => !mid.includes(k) && !(nx && (X.add || []).includes(k)));
      if (!zero.length) return save([], kept);
      dirty = true;          // 視窗按取消時，表格裡填的還沒存
      return ask(`${zero.length} 項沒有填金額`, `<p class="hint" style="font-size:16px">勾選的項目，${nx ? `${y}/1/1 起` : '之後'}記發票時經費來源改成<b>營運收入支應-業務費</b>。已經記過的發票和憑證不變。</p>
       <div class="zerolist">${zero.map((k, i) => `<label class="check"><input type="checkbox" data-zero="${i}" checked> ${esc(k)}</label>`).join('')}</div>
       <p class="hint" style="font-size:14px">要留在委辦費的請取消勾選。之後補上金額，會自動移回委辦費。用不到的項目，請到「設定 → 類別清單」刪除。</p>`, () => {
        const out = zero.filter((k, i) => $(`[data-zero="${i}"]`).checked); dirty = false; save(out, [...kept, ...zero.filter(k => !out.includes(k))]); render();
      }, '確定並儲存');
    }
    case 'addCat': {
      const name = $('#sNewCat').value.trim(); if (!name) return toast('請填類別名稱。');
      let src = $('#sNewSrc').value;
      if (src === '__new') { src = $('#sNewSrcName').value.trim(); if (!src) return toast('請填新的經費來源名稱。') }
      if (cats().some(g => g.items.includes(name))) return toast(`「${name}」已經有了。`);
      addCategory(name, src); return toast(`已新增類別「${name}」（${src}）。`)
    }
  }
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.id === 'rsYear') return rsPick(+t.value);
  if (t.id === 'meM') {
    const r = meRows(ME_M).list; if (r.some((x, i) => Math.round(+$(`[data-me="${i}"]`).value || 0) !== Math.round(x.a))) { t.value = ME_M; return toast(`${ME_M} 月改的金額還沒儲存，請先按「儲存」。`) }
    ME_M = +t.value; $('#meBox').innerHTML = meBody(ME_M); return;
  }
  if (t.id === 'rsF') { RS_F = +t.value; if (RS_T < RS_F) RS_T = RS_F; return render() }
  if (t.id === 'rsT') { RS_T = +t.value; if (RS_F > RS_T) RS_F = RS_T; return render() }
  if (t.id === 'rsFull') { RS_FULL = t.checked; return render() }
  if (t.id === 'muSel') { store.setSettings({ manualUntil: { ...(N.manualUntil || {}), [CY]: +t.value } }).catch(fail()); return toast(+t.value ? `改成補登到 ${t.value} 月。` : '不使用補登的數字。') }
  if (t.id === 'inM') { const o = $('#inP').options[0]; o.textContent = incPeriods(+t.value.split('-')[0])[0]; o.value = o.textContent; return }          // 選去年時，「前一年第四期」也跟著換
  if (t.id === 'inS') { $('#inPWrap').hidden = t.value !== '縣府補助款'; return }
  if (t.id === 'fpDate') { FPD = t.value; return }
  if (t.id === 'rDate') {
    const { y, m } = SEL_M.fee, r = fromISO(t.value), d = monthDoc(y, m);
    if (!r) return toast('請選日期。');
    store.set('months', ymKey(y, m), { y, m, rcptDate: t.value }).catch(fail());
    return toast(`${m} 月收據日期改成 ${r.y}/${r.m}/${r.d}。${d.rcptPrinted ? '這個月的收據已經印過，要重印才會換成新日期。' : ''}`);
  }
  if (t.id === 'inP') { $('#inPOther').hidden = t.value !== '__other'; return }
  if (t.id === 'sNewSrc') { $('#sNewSrcWrap').hidden = t.value !== '__new'; if (t.value === '__new') $('#sNewSrcName').focus(); return }
  if (t.dataset.vpick) { t.checked ? VP.chosen.add(t.dataset.vpick) : VP.chosen.delete(t.dataset.vpick); return showVP(true) }
});
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'spA') $('#spB').textContent = fmt(+t.dataset.sp - (+t.value || 0));
  if (t.dataset.bud !== undefined || t.dataset.newbud !== undefined || t.id === 'sBT') { const s = [...document.querySelectorAll('[data-bud],[data-newbud]')].reduce((a, x) => a + (+x.value || 0), 0); $('#bSum').textContent = fmt(s); const tot = +$('#sBT').value || 0; $('#bWarn').hidden = !(s && tot && s !== tot) }
});
function openMore() { $('#tabs').classList.add('open'); $('#moreShade').hidden = false; $('#moreBtn').setAttribute('aria-expanded', 'true') }
function closeMore() { $('#tabs').classList.remove('open'); $('#moreShade').hidden = true; $('#moreBtn').setAttribute('aria-expanded', 'false') }
addEventListener('resize', () => updateMerge());
addEventListener('online', renderNet); addEventListener('offline', renderNet);
// 設定、人事頁有還沒儲存的修改時，別台裝置的資料更新不要把畫面重畫掉
let dirty = false;
// 年終獎金的金額另外記（bonusDraft），畫面重畫也不會不見，所以不算「還沒儲存」
function paySync(i) {
  const tot = +(document.querySelector(`[data-pamt="${i}"]`) || {}).value || 0, wbEl = document.querySelector(`[data-pwb="${i}"]`), out = document.querySelector(`[data-pop="${i}"]`);
  if (!wbEl || !out) return; const wb = +wbEl.value || 0, op = tot - wb;
  out.textContent = wbEl.value === '' ? '—' : op < 0 ? `委辦比總額多 ${fmt(-op)}，請改小` : fmt(op); out.classList.toggle('when-bad', op < 0);
}
document.addEventListener('input', e => { const ds = e.target.dataset || {}; if (ds.pamt != null || ds.pwb != null) paySync(ds.pamt ?? ds.pwb);
  if (ds.mamt != null || ds.mgrade != null) { const n = (N.staff || [])[+(ds.mamt ?? ds.mgrade)], r = meritDraft[n] = meritDraft[n] || {};
    if (ds.mgrade != null) { r.g = e.target.value; if (e.target.value in MERIT) { r.a = MERIT[e.target.value]; const inp = document.querySelector(`[data-mamt="${ds.mgrade}"]`); if (inp) inp.value = r.a } } else r.a = e.target.value; return }
  if (e.target.dataset.bonus != null) { bonusDraft[(N.staff || [])[+e.target.dataset.bonus]] = e.target.value; return } if (e.target.closest('#view') && (view === 'set' || view === 'staff' || (view === 'report' && e.target.closest('#budBox')))) dirty = true }, true);
document.addEventListener('change', e => { const ds = e.target.dataset || {}; if (ds.bonus != null || ds.mamt != null || ds.mgrade != null) return;
  if (e.target.id === 'meritPer') { meritPer = e.target.value; return render() } if (e.target.closest('#view') && (view === 'set' || view === 'staff' || (view === 'report' && e.target.closest('#budBox')))) dirty = true }, true);
document.addEventListener('click', e => { const b = e.target.closest('button'); if (b && /^save|^addCat$|^logout$/.test(b.id || '')) dirty = false; if (b && b.dataset.mode) dirty = false }, true);
const _render = render;
render = function () { if (dirty && guardView()) return; _render(); };

// 滑鼠停在數字欄捲動頁面時，瀏覽器會偷偷加減金額（278000 變 277999）：捲動時先離開欄位
document.addEventListener('wheel', e => { const a = document.activeElement; if (a && a.type === 'number' && a === e.target) a.blur() }, { capture: true, passive: true });
window.__app = { go, get store() { return store }, upgrade: upgradeSettings, fillInv: fillInvForm, openWiz, annual, nextNo, purgeTrash, wbUsed, wbPersonUsed, feeTotal, wbItems, resultData, periodData, rsWith, rsClipHTML, perClipHTML, bizSheet, hrSheet };   // 自動測試用
boot();
