import * as XLSX from 'xlsx';
import { createClient } from '@supabase/supabase-js';
import LOGO from './logo.png';
import { TREE, SRC, PAY, AUTH, LAND, landFor, fits, upgrade, PT, ST, GOAL, statesFor, goalsFor, stagesFor, proj, isCap } from './tree.js';

/* ---------- إعدادات ---------- */
const SB_URL = 'https://uakmtakkctlkjvuityug.supabase.co', SB_KEY = 'sb_publishable_qHWTZdtAJgTlYMmYuGq2mA_6nE8nX-J';
const CLOUD = location.protocol === 'https:' && /github\.io$/.test(location.hostname);
const APP = 'دفتر البناء';
export const STAGES = TREE.map(n => n.t);
const KINDS = ['خامات','مصنعيات','نقل وتشوين','رسوم','إكراميات','مرتجع وإيراد'];
const UNITS = ['عدد','طن','شيكارة','م³','م²','متر','ألف','كجم','لتر','لفة','يوم','ساعة','مقطوعية'];
const CPI0 = {2014:10.07,2015:10.37,2016:13.81,2017:29.51,2018:14.40,2019:9.15,2020:5.04,2021:5.21,2022:13.90,2023:33.88,2024:28.27,2025:14.07,2026:14.1};

/* ---------- أدوات ---------- */
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const lat = s => String(s ?? '').replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/٫/g, '.').replace(/[٬,]/g, '');
const num = v => { if (typeof v === 'number') return v; const s = lat(v).trim(); if (!s) return null; const n = Number(s); return isFinite(n) ? n : null; };
const fmt = (n, d = 0) => (n == null || !isFinite(n)) ? '—' : (Math.abs(n) < .5 / 10 ** d ? 0 : Number(n)).toLocaleString('en-US', { maximumFractionDigits: d });
const neg = (n, d) => `<bdi dir="ltr">${fmt(n, d)}</bdi>`;
const egp = n => `${neg(n)} <small>ج.م</small>`;
const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
const dm = s => s ? s.split('-').reverse().join('/') : 'بلا تاريخ';
const MON = ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
const monthName = m => m ? MON[+m.slice(5) - 1] + ' ' + m.slice(0, 4) : 'بلا تاريخ';
const norm = s => String(s ?? '').toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/[\u064B-\u0652\u0640]/g, '');
const addMonths = (iso, m) => { const [y, mo, d] = iso.split('-').map(Number); const t = new Date(Date.UTC(y, mo - 1 + m, 1)); const last = new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 0)).getUTCDate(); t.setUTCDate(Math.min(d, last)); return t.toISOString().slice(0, 10); };
const sum = (a, f) => a.reduce((t, x) => t + (f ? f(x) : x), 0);
const I = p => `<svg viewBox="0 0 24 24" aria-hidden="true">${p}</svg>`;
const IC = {
  home: I('<path d="M4 20V9l8-5 8 5v11M9 20v-6h6v6"/>'), list: I('<path d="M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2zM9 8h6M9 12h6"/>'),
  rep: I('<path d="M4 20h16M7 20v-7M12 20V5M17 20v-10"/>'), val: I('<path d="M4 17l5-5 4 3 7-8M15 7h5v5"/>'), due: I('<path d="M4 6h16v14H4zM4 10h16M8 3v4M16 3v4M9 15l2 2 4-4"/>'),
  tree: I('<path d="M18 4v16M18 8h-6M18 16h-6"/><circle cx="9" cy="8" r="2.5"/><circle cx="9" cy="16" r="2.5"/>'),
  set: I('<path d="M4 7h10M18 7h2M4 17h2M10 17h10"/><circle cx="16" cy="7" r="2"/><circle cx="8" cy="17" r="2"/>'), plus: I('<path d="M12 5v14M5 12h14"/>'),
  x: I('<path d="M6 6l12 12M18 6L6 18"/>'), warn: I('<path d="M12 4l9 16H3zM12 10v4M12 17v.5"/>'), search: I('<circle cx="11" cy="11" r="6"/><path d="M16 16l4 4"/>'), swap: I('<path d="M8 5v14M8 5L5 8M8 5l3 3M16 19V5M16 19l-3-3M16 19l3-3"/>')
};
let tt;
function toast(m, undo) { const t = $('#toast'); t.innerHTML = `<span>${esc(m)}</span>${undo ? '<button>تراجع</button>' : ''}`; t.className = 'on'; clearTimeout(tt); tt = setTimeout(() => t.className = '', undo ? 6000 : 3200); if (undo) $('button', t).onclick = () => { undo(); t.className = ''; }; }

/* ---------- التخزين المحلي + المزامنة ---------- */
let idb = null, sb = null, user = null, recs = new Map(), syncing = false, syncErr = '', pushT;
const openDB = name => new Promise((ok, no) => { const r = indexedDB.open(name, 1); r.onupgradeneeded = () => { r.result.createObjectStore('recs', { keyPath: 'id' }); r.result.createObjectStore('meta'); }; r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
const tx = (store, mode, f) => new Promise((ok, no) => { if (!idb) return ok(null); const t = idb.transaction(store, mode), q = f(t.objectStore(store)); t.oncomplete = () => ok(q && q.result); t.onerror = t.onabort = () => no(t.error); });
async function loadLocal(name) {
  recs = new Map(); try { idb = await openDB(name); (await tx('recs', 'readonly', s => s.getAll()) || []).forEach(r => recs.set(r.id, r)); const up = [...recs.values()].filter(r => r.type === 'entry' && !r.deleted).map(r => ({ r, d: upgrade(r.data) })).filter(o => o.d !== o.r.data).map(o => ({ ...o.r, data: o.d })); if (up.length) await saveNow(up); } catch (e) { idb = null; toast('المتصفح لا يسمح بالحفظ على هذا الجهاز. صدّر نسخة قبل الإغلاق.'); }
}
const alive = (type, book) => [...recs.values()].filter(r => r.type === type && !r.deleted && (book === undefined || r.book === book));
// الاشتراك: القفل الفعلي في قاعدة البيانات (bld_active)، وهذا لعرضه للمستخدم
let sub = null, price = null;
const subKey = () => 'bld-sub-' + (user?.id || '');
const subUntil = () => { if (!sub) return null; const a = sub.paid_until ? Date.parse(sub.paid_until) : 0, b = Date.parse(sub.trial_ends_at) || 0; return Math.max(a, b); };
const locked = () => !!(user && sub && sub.state !== 'owner' && (sub.state === 'blocked' || subUntil() <= Date.now()));
const subDays = () => Math.max(0, Math.ceil((subUntil() - Date.now()) / 864e5));
const setSub = d => { sub = d; try { localStorage.setItem(subKey(), JSON.stringify(d)); } catch (e) {} };
async function loadSub() { try { if (!sub) sub = JSON.parse(localStorage.getItem(subKey()) || 'null'); } catch (e) {} try { const [a, b] = await Promise.all([sb.rpc('bld_status'), sb.from('bld_pricing').select('*').maybeSingle()]); if (a.data) setSub(a.data); if (b.data) price = b.data; } catch (e) {} }
function save(list) { if (locked()) { closeSheet(); go('sub'); toast(sub.state === 'blocked' ? 'الحساب موقوف، ولم يُحفظ التعديل' : 'انتهت مدة الاستخدام، ولم يُحفظ التعديل'); throw new Error('LOCKED'); } return saveNow(list); }
async function saveNow(list) {
  const now = Date.now(); list = [].concat(list).map(r => ({ deleted: false, ...r, updated: now, dirty: 1 }));
  list.forEach(r => recs.set(r.id, r)); memo = {};
  try { await tx('recs', 'readwrite', s => { list.forEach(r => s.put(r)); }); } catch (e) { toast('تعذّر الحفظ على الجهاز. المساحة قد تكون ممتلئة.'); }
  if (user) { clearTimeout(pushT); pushT = setTimeout(sync, 800); }
}
const put = (type, book, data, id) => { const r = { id: id || uid(), type, book, data }; save(r); return r; };
const del = r => { save({ ...r, deleted: true }); toast('تم الحذف', () => { save({ ...r, deleted: false }); render(); }); };
async function sync() {
  if (!user || syncing) return; syncing = true; syncErr = ''; badge(); let changed = false;
  try {
    const lim = limitOf(), over = new Set([...recs.values()].filter(r => r.type === 'book' && !r.deleted).sort((a, b) => (a.dirty || 0) - (b.dirty || 0) || a.updated - b.updated).slice(lim < Infinity ? lim : 1e9).filter(r => r.dirty).map(r => r.id)); held = over.size;
    const d = locked() ? [] : [...recs.values()].filter(r => r.dirty && !over.has(r.id) && !over.has(r.book));
    for (let i = 0; i < d.length; i += 200) {
      const part = d.slice(i, i + 200);
      const { error } = await sb.from('bld_records').upsert(part.map(r => ({ user_id: user.id, id: r.id, book_id: r.book || '', type: r.type, data: r.data, deleted: !!r.deleted, updated_at: r.updated })));
      if (error) throw error;
      const done = part.map(r => recs.get(r.id)).filter((r, k) => r.updated === part[k].updated).map(r => ({ ...r, dirty: 0 }));
      done.forEach(r => recs.set(r.id, r)); await tx('recs', 'readwrite', s => { done.forEach(r => s.put(r)); });
    }
    let since = await tx('meta', 'readonly', s => s.get('since')) || '1970-01-01T00:00:00Z', from = 0, max = since;
    const lo = new Date(new Date(since) - 60000).toISOString();
    for (;;) {
      const { data, error } = await sb.from('bld_records').select('id,book_id,type,data,deleted,updated_at,synced_at').gte('synced_at', lo).order('synced_at').order('id').range(from, from + 999);
      if (error) throw error;
      const fresh = data.filter(r => { const c = recs.get(r.id); return !c || Number(r.updated_at) > c.updated; }).map(r => ({ id: r.id, book: r.book_id, type: r.type, data: r.data, deleted: r.deleted, updated: Number(r.updated_at), dirty: 0 }));
      if (fresh.length) { changed = true; fresh.forEach(r => recs.set(r.id, r)); await tx('recs', 'readwrite', s => { fresh.forEach(r => s.put(r)); }); }
      if (data.length) max = data[data.length - 1].synced_at; if (data.length < 1000) break; from += 1000;
    }
    await tx('meta', 'readwrite', s => s.put(max, 'since'));
  } catch (e) { syncErr = navigator.onLine ? (/PROJECT_LIMIT/.test(e.message) ? 'تجاوزت عدد المشروعات في باقتك' : e.message || 'خطأ') : 'offline'; }
  syncing = false; badge(); if (changed) { memo = {}; if (!$('.sheet')) render(); }
}
function badge() { const b = $('#sync'); if (!b) return; if (!user) { b.textContent = 'محفوظ على هذا الجهاز'; return; } const n = [...recs.values()].filter(r => r.dirty).length; b.textContent = syncing ? 'جارٍ الحفظ…' : syncErr === 'offline' ? 'بلا إنترنت: سيُحفظ لاحقًا' : syncErr ? 'لم تكتمل المزامنة' : held ? 'مشروع فوق حد الباقة: لم يُرفع' : n ? 'بانتظار المزامنة' : 'محفوظ في حسابك'; b.dataset.bad = syncErr ? 1 : ''; }

/* ---------- النموذج والحسابات ---------- */
let held = 0, memo = {}, S = { page: 'home', book: null, f: {}, rep: 'stage', n: 80, from: '', to: '' };
const once = (k, f) => memo[k] ??= f();
const books = () => alive('book').sort((a, b) => (a.data.created || '').localeCompare(b.data.created || ''));
const book = () => recs.get(S.book);
const entries = () => once('e' + S.book, () => alive('entry', S.book).map(r => ({ ...r.data, id: r.id, r })).sort((a, b) => (b.date || '').localeCompare(a.date || '')));
const paid = () => entries().filter(x => x.status !== 'غير مدفوع');
const leaves = () => once('l' + S.book, () => paid().flatMap(x => {
  if (!x.lines?.length) return [x]; const L = x.lines.map((l, i) => ({ ...x, lines: null, qty: null, price: null, unit: '', pkey: '', ...l, stage: x.stage, parent: x.id, node: l.node || x.node })), rest = Math.round((x.amount - sum(L, l => l.amount)) * 100) / 100;
  return rest ? [...L, { ...x, lines: null, item: x.item + ' (غير مفصّل)', qty: null, price: null, pkey: '', amount: rest }] : L;
}));
const cpi = () => ({ ...CPI0, ...(recs.get('cpi')?.data || {}) });
const priceId = k => 'price:' + k;
const prices = () => once('p', () => Object.fromEntries(alive('price').map(r => [r.data.key, r.data])));
export function factor(date, table, now = today()) { if (!date) return 1; let f = 1; for (let y = +date.slice(0, 4) + 1; y <= +now.slice(0, 4); y++) f *= 1 + (table[y] || 0) / 100; return f; }
// المقترح: آخر سعر وحدة معروف للخامة، وإلا فالتضخم التراكمي منذ تاريخ الصرف حتى تاريخ التسعير
function revalue(x, date) {
  const p = x.pkey && prices()[x.pkey]; if (p && x.qty > 0 && p.price > 0) return { v: x.qty * p.price, m: 'price' };
  return { v: x.amount * factor(x.date, cpi(), date), m: 'cpi' };
}
const valuation = () => once('v' + S.book, () => { const o = { paid: 0, land: 0 }; for (const x of paid()) o[isCap(x.stage) ? 'land' : 'paid'] += x.amount; return o; });
/* ---------- إعادة التسعير ---------- */
const r2 = v => Math.round(v * 100) / 100, J = '¦', pctOf = (n, b) => b ? (n / b - 1) * 100 : 0;
const sgn = v => '\u2066' + (v > 0 ? '+' : '') + fmt(v, Math.abs(v) < 100 ? 1 : 0) + '%\u2069';
const bnd = n => { const m = n % 100; return n === 1 ? 'بند واحد' : n === 2 ? 'بندان' : `${fmt(n)} ${m >= 3 && m <= 10 ? 'بنود' : m >= 11 ? 'بندًا' : 'بند'}`; };
const rKey = x => [x.stage, x.group || (x.node || '').split(' > ')[0] || 'غير مصنف', (x.item || '').trim(), x.unit || ''].join(J);
// كل بند صرف مرة واحدة: العمليات المتشابهة في الاسم والوحدة داخل بند العمل نفسه تُجمع معًا
const rItems = () => once('ri' + S.book, () => {
  const m = new Map(); for (const x of leaves()) { if (isCap(x.stage)) continue; const key = rKey(x), [s, g, i, u] = key.split(J), o = m.get(key) || { key, s, g, i, u, q: 0, p: 0, L: [] }; o.p += x.amount; o.q = x.qty > 0 && o.q != null ? o.q + x.qty : null; o.L.push(x); m.set(key, o); }
  const L = [...m.values()]; L.forEach(o => { o.p = r2(o.p); if (o.q) o.q = Math.round(o.q * 1e4) / 1e4; }); return L.sort((a, b) => STAGES.indexOf(a.s) - STAGES.indexOf(b.s) || b.p - a.p);
});
const snaps = () => alive('snap', S.book).sort((a, c) => (c.data.date || '').localeCompare(a.data.date || '') || c.updated - a.updated);
const rBaseMap = () => once('rb' + S.rp.base, () => new Map((recs.get(S.rp.base)?.data.lines || []).map(l => [[l.s, l.g, l.i, l.u].join(J), l])));
const rBase = o => { const l = rBaseMap().get(o.key); return l ? r2(l.n + o.p - l.p) : o.p; }, rNow = o => S.rp.R[o.key] ?? rBase(o);
const rSug = o => once('rs' + S.rp.date + o.key, () => { const R = o.L.map(x => revalue(x, S.rp.date)); return { v: r2(sum(R, z => z.v)), m: R.some(z => z.m === 'price') ? 'price' : 'cpi' }; });
const rHit = o => !S.rp.q || lat(o.i + ' ' + o.g + ' ' + o.s).includes(lat(S.rp.q).trim());
const rOf = id => rItems().filter(o => (id === '*' || o.key === id || o.key.startsWith(id + J)) && (id === '*' || rHit(o)));
const rSet = (o, v) => { v = r2(v); if (Math.abs(v - rBase(o)) < .005) delete S.rp.R[o.key]; else S.rp.R[o.key] = v; };
const rpK = () => 'bld-rp-' + (user?.id || '') + S.book;
const rpStore = () => { const { sel, open, q, ...d } = S.rp; try { localStorage.setItem(rpK(), JSON.stringify(d)); } catch (e) {} };
const rpLoad = () => { if (S.rp?.book === S.book) return S.rp; S.rp = null; try { const d = JSON.parse(localStorage.getItem(rpK()) || 'null'); if (d) S.rp = { ...d, sel: new Set(), open: new Set(), q: '' }; } catch (e) {} return S.rp; };
const rpDrop = () => { S.rp = null; try { localStorage.removeItem(rpK()); } catch (e) {} };
const rName = d => 'تسعير ' + dm(d);
const rpNew = o => { S.rp = { book: S.book, id: '', name: rName(today()), date: today(), base: '', land: book().data.landPrice || null, R: {}, sel: new Set(), open: new Set(), q: '', ...o }; rpStore(); };
// متوسط المتر بالتسعير الجديد، بنفس توزيع المبنى والسور المحفوظ في الدفتر
const rAvg = () => { const A = book().data.builtArea; if (!A) return null; const by = new Map(); for (const o of rItems()) { const n = rNow(o); for (const x of o.L) { const id = x.parent || x.id; by.set(id, (by.get(id) || 0) + (o.p ? x.amount * n / o.p : n / o.L.length)); } } return adjCalc(book().data.split || {}, x => by.get(x.id) ?? x.amount).b / A; };
const rTot = () => { const L = rItems(), a = book().data.landArea; return { paid: sum(L, o => o.p), base: sum(L, rBase), now: sum(L, rNow), n: L.filter(o => S.rp.R[o.key] != null).length, all: L.length, landNow: a && pj().base === 'L' && S.rp.land ? a * S.rp.land : null }; };
function rRow(lv, id, t, meta) {
  const o = lv === 2 && rItems().find(x => x.key === id), op = S.rp.open.has(id) || !!S.rp.q;
  return `<div class="rr l${lv}" data-r="${esc(id)}"><input type="checkbox" data-rp="sel" aria-label="تحديد ${esc(t)}"><div class="rt">${lv < 2 ? `<button data-act="rtog" data-id="${esc(id)}" aria-expanded="${op}"><b>${esc(t)}</b></button>` : `<b>${esc(t)}</b>`}<i>${meta}</i><button class="link sm" data-act="rsug" data-id="${esc(id)}"></button></div><label><span>نسبة الرفع %</span><input data-rp="pct" inputmode="decimal" placeholder="0"></label>${o ? (o.q ? `<label><span>سعر ${esc(o.u || 'الوحدة')}</span><input data-rp="unit" inputmode="decimal"></label>` : '<label class="no"></label>') : '<label class="no"></label>'}<label><span>التكلفة الجديدة</span><input data-rp="tot" inputmode="decimal"></label></div>`;
}
function rList() {
  const L = rItems().filter(rHit), out = [], R = S.rp, g1 = (A, f) => { const m = new Map(); A.forEach(o => { const k = f(o); m.has(k) ? m.get(k).push(o) : m.set(k, [o]); }); return [...m]; }, op = k => R.open.has(k) || R.q;
  for (const [s, A] of g1(L, o => o.s)) { out.push(rRow(0, s, s, `دُفع ${neg(sum(A, o => o.p))} · ${bnd(A.length)}`)); if (op(s)) for (const [g, B] of g1(A, o => o.g)) { const k = s + J + g; out.push(rRow(1, k, g, `دُفع ${neg(sum(B, o => o.p))} · ${bnd(B.length)}`)); if (op(k)) for (const o of B) { const d = o.L.map(x => x.date).filter(Boolean).sort(); out.push(rRow(2, o.key, o.i, `دُفع ${neg(o.p, 2)}${o.q ? ` · ${neg(o.q, 3)} ${esc(o.u)}` : ''}${d.length ? ' · ' + (d[0].slice(0, 4) === d.at(-1).slice(0, 4) ? d[0].slice(0, 4) : d[0].slice(0, 4) + ' - ' + d.at(-1).slice(0, 4)) : ''}`)); } } }
  return out.join('') || '<p class="hint pad">لا توجد بنود بهذا الاسم.</p>';
}
function rPatch() {
  const R = S.rp, by = new Map(), add = (k, o) => by.has(k) ? by.get(k).push(o) : by.set(k, [o]); for (const o of rItems()) if (rHit(o)) { add(o.s, o); add(o.s + J + o.g, o); add(o.key, o); }
  $$('.rr').forEach(e => { const L = by.get(e.dataset.r) || [], b = sum(L, rBase), n = sum(L, rNow), sg = sum(L, o => rSug(o).v), p = pctOf(n, b), f = k => $(`[data-rp=${k}]`, e), c = L.filter(o => R.sel.has(o.key)).length;
    f('pct').value = Math.abs(p) < .005 ? '' : fmt(p, 2); f('tot').value = fmt(n, 2); if (f('unit')) f('unit').value = fmt(n / L[0].q, 2); f('sel').checked = c === L.length; f('sel').indeterminate = c > 0 && c < L.length; e.classList.toggle('ch', L.some(o => R.R[o.key] != null)); const q = $('[data-act=rsug]', e); q.textContent = `المقترح ${fmt(sg)} (${sgn(pctOf(sg, b))})`; q.title = L.length === 1 && rSug(L[0]).m === 'price' ? 'حسب آخر سعر وحدة مسجّل' : 'حسب التضخم منذ تاريخ الصرف وأسعار الخامات المسجّلة'; });
  const T = rTot(), a = rAvg(); $('#rtot').innerHTML = `<b>${egp(T.now)}</b><i>${sgn(pctOf(T.now, T.paid))} عن المدفوع · المعدّل ${fmt(T.n)} من ${bnd(T.all)}${a ? ` · المتر ${neg(a)} ج.م` : ''}</i>`;
  $('#rsel').hidden = !R.sel.size; $('#rseln').textContent = `المحدد: ${bnd(R.sel.size)}`; rpStore();
}
function rApply(L, f, msg) { const old = { ...S.rp.R }, rp = S.rp; L.forEach(o => rSet(o, f(o))); rPatch(); if (msg) toast(msg, () => { rp.R = old; if (S.page === 'reprice' && S.rp === rp) rPatch(); }); }
const rPct = t => { const v = num(String(t).replace(/[%٪]/g, '')); if (v == null || v < -100 || v > 100000) { toast('اكتب نسبة صحيحة، مثل 40'); return null; } return v; };
function rpChange(t) {
  const k = t.dataset.rp;
  if (k === 'name') { S.rp.name = t.value.trim(); return rpStore(); }
  if (k === 'date') { const auto = S.rp.name === rName(S.rp.date) || !S.rp.name; if (!t.value) return render(); S.rp.date = t.value; if (auto) S.rp.name = rName(t.value); rpStore(); return render(); }
  if (k === 'base') { S.rp.base = t.value; S.rp.R = {}; rpStore(); return render(); }
  if (k === 'land') { S.rp.land = num(t.value) || null; rpStore(); return render(); }
  const id = t.closest('.rr').dataset.r, L = rOf(id), many = L.length > 1 && 'عُدّل ' + bnd(L.length);
  if (k === 'sel') { L.forEach(o => S.rp.sel[t.checked ? 'add' : 'delete'](o.key)); return rPatch(); }
  if (!t.value.trim()) return rApply(L, rBase, many);
  if (k === 'pct') { const v = rPct(t.value); return v == null ? rPatch() : rApply(L, o => rBase(o) * (1 + v / 100), many); }
  const v = num(t.value), B = sum(L, rBase); if (v == null || (v < 0 && B >= 0)) { toast('اكتب رقمًا صحيحًا'); return rPatch(); }
  if (k === 'unit') return rApply(L, o => v * o.q); if (L.length === 1) return rApply(L, () => v);
  if (B <= 0) { toast('عدّل بنود هذه المجموعة كلًا على حدة'); return rPatch(); } rApply(L, o => rBase(o) * v / B, many);
}
// توزيع التكلفة بين المبنى والسور وما هو خارج متوسط المتر
const SECS = { fence: ['بنود تخص السور والبوابات', 'اختر أين تُحسب كل تكلفة.'], mix: ['حسابات مشتركة بين المبنى والسور', 'اختر نصيب السور التقريبي من كل حساب.'], floor: ['أدوار لم تكتمل', 'مساحتها غير داخلة في المسطح المبني.'], other: ['بنود ليست من البناء نفسه', 'قد ترفع متوسط المتر دون أن تكون من تكلفة البناء.'], add: ['بنود أضفتها', 'اختر نصيب السور أو أخرج البند من المتوسط.'] };
const AOPT = { fence: [['f', 100, 'السور كله'], ['f', 50, 'نصف ونصف'], ['b', 0, 'للمبنى كله']], mix: [['b', 0, 'للمبنى كله'], ['f', 25, 'السور 25%'], ['f', 33, 'السور 33%'], ['f', 50, 'السور 50%'], ['f', 75, 'السور 75%']], floor: [['x', 0, 'خارج المتوسط'], ['b', 0, 'داخل المتوسط']], other: [['x', 0, 'خارج المتوسط'], ['b', 0, 'داخل المتوسط']], add: [['b', 0, 'للمبنى كله'], ['f', 25, 'السور 25%'], ['f', 50, 'السور 50%'], ['f', 100, 'السور كله'], ['x', 0, 'خارج المتوسط']] };
const code = x => x.id.split(':').pop();
const adjList = () => once('adj' + S.book, () => { const d = book().data; let L = d.adj; if (!L) { L = group(paid().filter(x => !isCap(x.stage)), 'group').filter(g => /سور|بواب/.test(g.k)).map(g => ({ k: 'g:' + g.k, t: g.k, sec: /^(ال)?سور/.test(g.k) ? 'fence' : 'mix', g: g.k, rec: /^(ال)?سور/.test(g.k) ? 0 : undefined })); L.push({ k: 's:أثاث وتجهيزات', t: 'أثاث وتجهيزات', sec: 'other', st: 'أثاث وتجهيزات', rec: 0 }); } return [...L, ...(d.adjAdd || []).map(g => ({ k: 'a:' + g, t: g, sec: 'add', g }))]; });
const adjCalc = (split, val) => {
  const L = adjList(), o = { b: 0, f: 0, x: 0, sum: {} }, byE = new Map(), byG = new Map(), byS = new Map(); for (const a of L) { a.e?.forEach(c => byE.set(c, a)); if (a.g) byG.set(a.g, a); if (a.st) byS.set(a.st, a); }
  for (const x of paid()) { if (isCap(x.stage)) continue; const a = byE.get(code(x)) || byG.get(x.group) || byS.get(x.stage), c = a && split[a.k], v = val ? val(x) : x.amount; if (a) o.sum[a.k] = (o.sum[a.k] || 0) + v; if (!c || c.to === 'b') o.b += v; else if (c.to === 'x') o.x += v; else { o.f += v * c.p / 100; o.b += v * (100 - c.p) / 100; } }
  return o;
};
const alloc = () => once('al' + S.book, () => adjCalc(book()?.data.split || {}));
const deals = () => alive('deal', S.book), dues = () => alive('due', S.book);
const duePaid = d => sum(paid().filter(x => x.due === d.id), x => x.amount);
const fullTree = () => once('tree', () => { const T = structuredClone(TREE); for (const r of alive('node')) { const st = T.find(n => n.t === r.data.stage); if (!st) continue; const ps = r.data.path.split(' > '); let at = st, p = ''; for (const t of ps) { p = p ? p + ' > ' + t : t; let k = at.c.find(c => c.t === t); if (!k) at.c.push(k = { t, s: '', note: '', c: [], p, own: 1 }); at = k; } } return T; });
const used = () => once('used' + S.book, () => new Set(leaves().flatMap(x => { const p = (x.node || '').split(' > '); return p.map((_, i) => x.stage + '|' + p.slice(0, i + 1).join(' > ')); })));
const visTree = () => once('vis' + S.book + !!S.allAuth, () => { const T = structuredClone(fullTree()), b = book()?.data || {}; if (S.allAuth) return T; const f = (st, a) => a.filter(n => n.own || fits(n, b) || used().has(st + '|' + n.p)).map(n => ({ ...n, c: f(st, n.c) })); return T.map(n => ({ ...n, c: f(n.t, n.c) })); });
const nodeOpts = (st, v) => { const n = visTree().find(x => x.t === st), L = []; const w = (a, d) => a.forEach(x => { L.push([x.p, '\u00a0\u00a0\u00a0'.repeat(d) + x.t]); w(x.c, d + 1); }); if (n) w(n.c, 0); if (v && !L.some(o => o[0] === v)) L.push([v, v]); return `<option value="">بدون تحديد</option>` + L.map(([p, t]) => `<option value="${esc(p)}" ${p === v ? 'selected' : ''}>${esc(t)}</option>`).join(''); };
const openDues = () => dues().map(d => ({ ...d.data, id: d.id, r: d, left: d.data.amount - duePaid(d) })).filter(d => d.left > 0.5).sort((a, b) => a.date.localeCompare(b.date));
const autoName = d => { const q = proj(d); return (q.base === 'L' ? [d.plot ? 'قطعة ' + d.plot : d.ptype ? q.label : '', d.zone && (/^\d+$/.test(d.zone) ? (({ h: 'الحي ', m: 'الحي ', v: 'الحوض ', z: 'القطاع ' })[d.auth] || 'المنطقة ') : '') + d.zone, d.city] : [q.label + (d.unitNo ? ' ' + d.unitNo : ''), d.floor && 'الدور ' + d.floor, d.address, d.city]).filter(Boolean).join(' - ') || 'مشروع بلا اسم'; };
const subName = d => d.name && ![d.name, proj(d).label].includes(autoName(d)) ? autoName(d) : '';
const bookName = d => d.name || autoName(d);
const pj = () => proj(book()?.data), stShown = v => STAGES.filter(t => pj().stages.includes(t) || t === v || entries().some(x => x.stage === t));
const stageOpts = v => { const a = stShown(v), o = STAGES.filter(t => !a.includes(t)); return `<optgroup label="مراحل المشروع">${opt(a, v)}</optgroup>${o.length ? `<optgroup label="مراحل أخرى">${opt(o, v)}</optgroup>` : ''}`; };
const pjText = d => { const q = proj(d); return `${q.label} · ${ST.find(s => s[0] === q.state)?.[1]} ← ${GOAL[q.goal]}`; };
const limitOf = () => user && sub && sub.state !== 'owner' ? sub.limit ?? Infinity : Infinity, planOf = () => price?.plans?.find(p => p.k === (sub?.plan || 'basic'));
const roomFor = () => { if (books().length < limitOf()) return true; const n = limitOf(); sheet('اكتمل عدد المشروعات', `<p>باقتك الحالية تسمح بعدد ${n} من المشروعات، ولديك ${books().length}.</p><p class="hint">مشروعاتك الموجودة تعمل كما هي. لإضافة مشروع جديد انتقل إلى باقة أكبر، أو راسل مشكاة لطلب سماح إضافي.</p><div class="btns"><button type="button" class="btn pri" data-go="sub">عرض الباقات</button></div>`); return false; };
const uniq = k => [...new Set(entries().map(x => x[k]).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ar'));

/* ---------- الواجهة ---------- */
const NAV = [['home', 'الرئيسية'], ['list', 'المصروفات'], ['tree', 'البنود'], ['due', 'الأقساط'], ['rep', 'التقارير'], ['val', 'إعادة تسعير'], ['set', 'الإعدادات']];
function shell(body) {
  const b = book();
  $('#app').innerHTML = `<header class="top"><button class="bookbtn" data-go="books" aria-label="تغيير المشروع"><span class="mk">${MARK}</span><span class="bn"><b>${esc(b ? bookName(b.data) : APP)}</b><i id="sync"></i></span>${b ? IC.swap : ''}</button>
  ${b ? `<span class="topb"><button class="btn ptop" data-go="books">المشروعات</button><button class="btn pri addtop" data-act="add">${IC.plus}<span>تسجيل مصروف</span></button></span>` : ''}</header>
  <main>${user && sub && S.page !== 'sub' && sub.state !== 'owner' && (locked() || subDays() <= 7) ? `<button class="notice" data-go="sub">${IC.warn}<span><b>${locked() ? 'انتهت مدة الاستخدام: العرض والتصدير فقط' : `باقي ${subDays()} أيام على انتهاء المدة`}</b><i>اضغط لتفعيل الاشتراك السنوي</i></span></button>` : ''}${body}</main>
  ${b ? `<nav>${NAV.map(([k, t]) => `<button data-go="${k}" ${S.page === k || k === 'val' && /^r(eprice|view)$/.test(S.page) ? 'aria-current="page"' : ''}>${IC[k]}<span>${t}</span></button>`).join('')}</nav><button class="fab" data-act="add" aria-label="تسجيل مصروف">${IC.plus}</button>` : ''}`;
  badge();
}
const MARK = `<svg viewBox="0 0 48 48" aria-hidden="true"><path class="m1" d="M8 42V20l14-9v31z"/><path class="m2" d="M22 42V11l18 9v22z"/><path class="m3" d="M12 25h6M12 31h6M12 37h6M27 22h8M27 28h8M27 34h8"/></svg>`;
function bars(rows, o = {}) {
  const mx = Math.max(1, ...rows.map(r => Math.abs(Math.max(r.v, r.v2 || 0))));
  return `<div class="bars ${o.two ? 'two' : ''}">${rows.map(r => `<button class="bar" ${r.act || 'tabindex="-1"'} title="${esc(r.k)}: ${fmt(r.v)} ج.م${r.v2 != null ? ' ← ' + fmt(r.v2) + ' ج.م' : ''}"><span class="bk">${esc(r.k)}</span><span class="bt"><i style="width:${Math.max(.4, Math.abs(r.v) / mx * 100)}%"></i>${r.v2 != null ? `<i class="b2" style="width:${Math.max(.4, r.v2 / mx * 100)}%"></i>` : ''}</span><span class="bv">${neg(r.v2 ?? r.v)}${o.pct ? `<small>${fmt(r.v / o.pct * 100, 1)}%</small>` : r.v2 != null ? `<small>دُفع ${neg(r.v)}</small>` : ''}</span></button>`).join('')}</div>`;
}
function columns(rows) {
  const mx = Math.max(1, ...rows.map(r => r.v));
  return `<div class="cols">${rows.map(r => `<div class="col" title="${r.k}: ${fmt(r.v)} ج.م"><span>${fmt(r.v / 1000, r.v < 10000 ? 1 : 0)}</span><i style="height:${Math.max(1, r.v / mx * 130)}px"></i><b>${r.k}</b></div>`).join('')}</div>`;
}
const group = (list, k) => { const m = new Map(); for (const x of list) { const g = typeof k === 'function' ? k(x) : (x[k] || 'غير محدد'); const o = m.get(g) || { k: g, v: 0, n: 0 }; o.v += x.amount; o.n++; m.set(g, o); } return [...m.values()].sort((a, b) => b.v - a.v); };
const flagged = () => entries().filter(x => x.review).sort((a, b) => isCap(a.stage) - isCap(b.stage) || (a.date || '').localeCompare(b.date || ''));
// خيارات القرار: ما جُهز مع البيانات (fix) ثم الخيارات العامة
const decOpts = x => { const L = Array.isArray(x.fix) ? [...x.fix] : [], t = x.qty != null && x.price != null ? Math.round(x.qty * x.price * 100) / 100 : null; if (!L.length && t != null && x.amount > 0 && Math.abs(t - x.amount) > .01) L.push({ t: `تصحيح المبلغ إلى ${fmt(t, 2)}`, set: { amount: t } }); if (!L.some(o => o.keep)) L.push({ t: 'صحيحة كما هي' }); if (!L.some(o => o.del) && !isCap(x.stage)) L.push({ t: 'حذف العملية', del: 1 }); return L; };
const srcParts = s => { const i = (s || '').lastIndexOf('!'); return i < 0 ? null : { sheet: s.slice(0, i), row: +s.slice(i + 1) }; };
const srcText = s => { const p = srcParts(s); return p ? `ورقة «${p.sheet}» صف ${p.row}` : s; };
const srcRef = s => { const p = srcParts(s); return p ? `'${p.sheet.replace(/'/g, "''")}'!A${p.row}` : ''; };
const row = x => `<button class="row" data-act="edit" data-id="${esc(x.id)}"><span class="rm"><b>${esc(x.item)}${x.review ? ` <em class="flag">${IC.warn}للمراجعة</em>` : ''}${x.status === 'غير مدفوع' ? ' <em class="flag un">غير مدفوع</em>' : ''}${x.lines?.length ? ` <em class="flag det">${x.lines.length} تفاصيل</em>` : ''}</b><i>${[x.party, x.qty != null && x.price != null ? `${fmt(x.qty, 3)} ${x.unit || ''} × ${fmt(x.price, 2)}` : '', x.stage, x.node && x.node.split(' > ').pop()].filter(Boolean).map(esc).join(' · ')}</i></span><span class="ra"><b>${neg(x.amount, 2)}</b><i>${dm(x.date)}</i></span></button>`;

const P = {
  books() {
    const bs = books(), save = S.book, tot = [];
    const cards = bs.map(b => { S.book = b.id; const e = paid(), v = sum(e, x => x.amount), q = proj(b.data); tot.push(v); return `<button class="bcard" data-open="${esc(b.id)}"><span class="bh"><span class="mk">${MARK}</span><em class="pst ${q.status === 'جارٍ' ? '' : q.status === 'منتهٍ' ? 'end' : 'hold'}">${esc(q.status)}</em></span><b>${esc(bookName(b.data))}</b>${subName(b.data) ? `<i>${esc(subName(b.data))}</i>` : ''}<i>${esc(pjText(b.data))}</i><span class="bt1">${egp(v)}</span><i>${e.length} عملية${e.length ? ' · آخرها ' + dm(e[0].date) : ''}</i></button>`; }).join('');
    S.book = null;
    shell(`<div class="hd"><h1>المشروعات</h1><p>حسابات البناء والتشطيب والتجهيز: لكل أرض أو شقة أو منشأة مشروع مستقل.</p></div>
    <div class="bgrid two"><button class="bcard new pri" data-act="newbook">${IC.plus}<b>مشروع جديد</b><i>حدد النوع والحالة والعمل المطلوب</i></button><button class="bcard new" data-act="import">${IC.list}<b>استيراد من Excel</b><i>ملف منظم أو نسخة سابقة من التطبيق</i></button></div>
    ${bs.length ? `<div class="sumline"><h2>المشروعات الموجودة <small>${limitOf() < Infinity ? `${bs.length} من ${limitOf()}` : bs.length}</small></h2>${bs.length > 1 ? `<b>${egp(sum(tot))}</b>` : ''}</div><div class="bgrid">${cards}</div>` : ''}${foot()}`);
    S.book = save;
  },
  home() {
    const p = paid(), v = valuation(), b = book().data, tot = sum(p, x => x.amount), od = openDues(), rv = entries().filter(x => x.review), un = entries().filter(x => x.status === 'غير مدفوع');
    if (!entries().length) return shell(`<div class="empty">${MARK}<h1>المشروع جاهز</h1><p>${esc(pjText(b))}</p><p>سجّل أول مصروف، أو استورد مصروفاتك السابقة من ملف Excel.</p><div class="btns"><button class="btn pri" data-act="add">تسجيل مصروف</button><button class="btn" data-act="import">استيراد من Excel</button></div></div>`);
    const yrs = group(p.filter(x => x.date), x => x.date.slice(0, 4)).sort((a, c) => a.k.localeCompare(c.k));
    shell(`<section class="hero"><div><span>إجمالي ما دُفع</span><strong>${egp(tot)}</strong><i>${p.length} عملية${b.builtArea ? ` · ${pj().base === 'L' ? 'متوسط المتر المبني' : 'متوسط المتر'} ${neg(alloc().b / b.builtArea)} ج.م` : ''}</i></div>
      <dl><div><dt>${pj().base === 'L' ? 'البناء والتشطيب' : 'التشطيب والتجهيز'}</dt><dd>${egp(v.paid)}</dd></div>${alloc().f ? `<div><dt>منها السور</dt><dd>${egp(alloc().f)}</dd></div>` : ''}${v.land || pj().base === 'L' ? `<div><dt>${pj().base === 'L' ? 'الأرض' : 'شراء الوحدة أو إيجارها'}</dt><dd>${egp(v.land)}</dd></div>` : ''}</dl></section>
      ${!b.ptype && !b.plot ? `<button class="notice" data-act="editbook">${IC.warn}<span><b>أكمل تعريف المشروع</b><i>حدد نوعه وحالته والعمل المطلوب لتظهر البنود المناسبة</i></span></button>` : ''}
      ${rv.length ? `<button class="notice" data-act="review">${IC.warn}<span><b>${rv.length} عملية تحتاج مراجعتك</b><i>اضغط لاختيار القرار المناسب لكل عملية</i></span></button>` : ''}${entries().some(x => x.src && !x.ok) ? `<button class="notice calm" data-act="check">${IC.list}<span><b>طابق عملياتك مع ملف Excel</b><i>تمت مطابقة ${fmt(entries().filter(x => x.ok).length)} من ${fmt(entries().filter(x => x.src).length)}</i></span></button>` : ''}
      ${od.length || un.length ? `<section class="card"><h2>مستحقات قادمة</h2>${od.slice(0, 4).map(dueRow).join('')}${un.map(row).join('')}</section>` : ''}
      <div class="g2"><section class="card"><h2>التكلفة حسب المرحلة</h2>${bars(group(p, 'stage').map(g => ({ ...g, act: `data-filter="stage" data-v="${esc(g.k)}"` })), { pct: tot })}</section>
      <div><section class="card"><h2>الصرف السنوي <small>بالألف جنيه</small></h2>${columns(yrs)}${p.some(x => !x.date) ? `<p class="hint">لا يشمل ${neg(sum(p.filter(x => !x.date), x => x.amount))} ج.م بلا تاريخ.</p>` : ''}</section>
      <section class="card"><h2>نوع التكلفة</h2>${bars(group(leaves(), 'kind').map(g => ({ ...g, act: `data-filter="kind" data-v="${esc(g.k)}"` })), { pct: tot })}</section></div></div>
      <section class="card"><h2>آخر العمليات</h2>${entries().slice(0, 6).map(row).join('')}<button class="link" data-go="list">عرض كل المصروفات</button></section>`);
  },
  list() {
    const f = S.f, q = norm(f.q || ''); const L = entries().filter(x => (!f.stage || x.stage === f.stage) && (!f.kind || x.kind === f.kind) && (!f.party || x.party === f.party) && (!f.group || x.group === f.group) && (!f.pay || x.pay === f.pay) && (!f.node || [x.node, ...(x.lines || []).map(l => l.node)].some(n => n === f.node || (n || '').startsWith(f.node + ' > '))) && (!f.place || (x.place || 'غير محدد') === f.place) && (!f.year || (x.date || '').startsWith(f.year)) && (!f.review || x.review) && (!q || norm([x.item, x.party, x.group, x.note, x.node, ...(x.lines || []).map(l => l.item)].join(' ')).includes(q)));
    const sel = (k, t, o) => `<select data-f="${k}" aria-label="${t}"><option value="">${t}</option>${o.map(v => `<option ${f[k] === v ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
    const act = Object.keys(f).some(k => f[k]); let m = null;
    shell(`<div class="hd"><h1>المصروفات</h1></div><div class="filters"><label class="srch">${IC.search}<input id="q" type="search" placeholder="ابحث باسم البند أو المورد" value="${esc(f.q || '')}"></label>${sel('stage', 'كل المراحل', stShown(f.stage))}${sel('kind', 'كل الأنواع', KINDS)}${sel('party', 'كل الموردين والصنايعية', uniq('party'))}${sel('year', 'كل السنوات', [...new Set(entries().map(x => (x.date || '').slice(0, 4)).filter(Boolean))])}<label class="chk"><input type="checkbox" data-f="review" ${f.review ? 'checked' : ''}> للمراجعة فقط</label>${act ? '<button class="link" data-act="clear">مسح التصفية</button>' : ''}</div>
      ${f.group || f.place || f.node || f.pay ? `<p class="hint">التصفية: ${esc(f.group || f.place || f.node || f.pay)}</p>` : ''}${f.review && L.length ? '<div class="btns"><button class="btn pri" data-act="review">فتح صفحة القرارات</button></div>' : ''}<div class="sumline"><span>${fmt(L.length)} عملية</span><b>${egp(sum(L.filter(x => x.status !== 'غير مدفوع'), x => x.amount))}</b></div>
      <section class="card flush">${L.slice(0, S.n).map(x => { const k = (x.date || '').slice(0, 7), h = k !== m ? `<h3>${monthName(k)}</h3>` : ''; m = k; return h + row(x); }).join('') || '<p class="hint pad">لا توجد عمليات بهذه التصفية.</p>'}${L.length > S.n ? '<button class="link pad" data-act="more">عرض المزيد</button>' : ''}</section>`);
  },
  tree() {
    const L = leaves(), q = norm(S.tq || ''), T = visTree(), B = book().data, au = AUTH.find(a => a[0] === B.auth);
    const under = (st, p) => L.filter(x => x.stage === st && (!p || x.node === p || (x.node || '').startsWith(p + ' > ')));
    const line = (st, n, d) => { const u = under(st, n.p), v = sum(u, x => x.amount), kids = n.c.map(c => line(st, c, d + 1)).join(''); const own = !d ? group(L.filter(x => x.stage === st && !x.node && x.group), 'group').map(g => `<li class="own"><button class="tn" data-filter="group" data-v="${esc(g.k)}"><span>${esc(g.k)} <em>من مشروعك</em></span><b>${neg(g.v)}</b></button></li>`).join('') : '';
      const hit = !q || norm(n.t).includes(q); if (q && !hit && !kids) return '';
      const lab = `<span>${esc(n.t)}${n.s ? ` <em class="s">${esc(SRC[n.s] || n.s)}</em>` : ''}${n.note ? `<i>${esc(n.note)}</i>` : ''}</span><b>${u.length ? neg(v) : ''}</b>`, add = `<button class="tadd" data-act="addnode" data-id="${esc(st + '|' + n.p)}" aria-label="تسجيل في ${esc(n.t)}">${IC.plus}</button>`;
      return kids || own ? `<li><details ${q || S.topen?.has(st + '|' + n.p) ? 'open' : ''} data-k="${esc(st + '|' + n.p)}"><summary class="tn d${d}">${lab}</summary><ul>${kids}${own}<li><button class="link sm" data-act="newnode" data-id="${esc(st + '|' + n.p)}">إضافة بند فرعي</button></li></ul></details>${add}</li>` : `<li><button class="tn d${d}" ${u.length ? `data-filter="node" data-v="${esc(n.p)}"` : `data-act="addnode" data-id="${esc(st + '|' + n.p)}"`}>${lab}</button>${add}</li>`; };
    const PH = [['التملك والإجراءات', 'الأرض'], ['البناء', 'الحفر والأساسات'], ['التشطيب', 'أعمال التجديد والترميم'], ['التجهيز وأخرى', 'الموقع والسور']].map(([t, a], i, A) => [t, STAGES.indexOf(a), A[i + 1] ? STAGES.indexOf(A[i + 1][1]) : 99]), vis = S.allAuth ? STAGES : stShown();
    shell(`<div class="hd"><h1>شجرة البنود</h1><p>افتح أي فرع لترى بنوده، واضغط + لتسجيل مبلغ عليه: إجمالي على الفرع، أو تفصيل على البند.</p></div><div class="auth"><span><b>${esc(pjText(B))}</b><i>${esc([B.authName || au?.[1], pj().base === 'L' && LAND.find(l => l[0] === B.land)?.[1], `${vis.length} مرحلة`].filter(Boolean).join(' · '))}</i></span><button class="link" data-act="editbook">تعديل المشروع</button><label class="chk"><input type="checkbox" id="allauth" ${S.allAuth ? 'checked' : ''}> عرض كل البنود</label></div><div class="filters"><label class="srch">${IC.search}<input id="tq" type="search" placeholder="ابحث عن بند: رسم فحص، تنازل، عداد…" value="${esc(S.tq || '')}"></label><button class="btn" data-act="topen">فتح الكل</button><button class="btn" data-act="tclose">طي الكل</button></div>
    ${PH.map(([t, a, b]) => { const h = T.slice(a, b).filter(n => vis.includes(n.t)).map(n => line(n.t, n, 0)).join(''); return h ? `<section class="card tree"><h2>${t}</h2><ul>${h}</ul></section>` : ''; }).join('') || '<p class="hint">لا يوجد بند بهذا الاسم. يمكنك إضافته تحت أي فرع.</p>'}`);
    $$('.tree details').forEach(d => d.ontoggle = () => { S.topen ??= new Set(); d.open ? S.topen.add(d.dataset.k) : S.topen.delete(d.dataset.k); });
  },
  sub() {
    const st = { owner: ['حساب صاحب التطبيق', 'مفتوح دائمًا'], paid: ['اشتراكك سارٍ', `حتى ${new Date(subUntil()).toLocaleDateString('en-GB')} · باقي ${subDays()} يومًا`], trial: ['الفترة التجريبية', `باقي ${subDays()} يومًا، حتى ${new Date(subUntil()).toLocaleDateString('en-GB')}`], expired: ['انتهت مدة الاستخدام', 'بياناتك محفوظة، ويمكنك عرضها وتصديرها. للتسجيل والتعديل فعّل الاشتراك.'], blocked: ['الحساب موقوف', 'تواصل مع مشكاة: mishkatapps@gmail.com'] }[locked() && sub.state !== 'blocked' ? 'expired' : sub?.state] || ['الاشتراك', 'تعذّرت قراءة حالة الاشتراك. تحقق من الإنترنت.'];
    const t = today(), off = price && price.discount_percent > 0 && price.discount_from <= t && price.discount_to >= t, y = price?.year_price, net = off ? Math.round(y * (1 - price.discount_percent / 100)) : y;
    shell(`<div class="hd"><h1>الاشتراك</h1></div><section class="hero"><div><strong class="st">${st[0]}</strong><i>${esc(st[1])}</i></div>${y != null ? `<dl><div class="now"><dt>الباقة الأساسية سنويًا</dt><dd>${off ? `<s>${fmt(y)}</s> ` : ''}${fmt(net)} <small>${esc(price.currency)}</small></dd></div>${off ? `<div><dt>خصم ${fmt(price.discount_percent)}%</dt><dd>حتى ${dm(price.discount_to)}</dd></div>` : ''}</dl>` : ''}</section>
    ${price?.plans && sub?.state !== 'owner' ? `<section class="card flush"><div class="rh"><h2>الباقات</h2><p>لديك ${books().length} مشروع، والمسموح لك ${limitOf() < Infinity ? limitOf() : 'بلا حد'}.</p></div><div class="tw"><table><thead><tr><th>الباقة</th><th>المشروعات</th><th>السعر السنوي</th></tr></thead><tbody>${price.plans.map(p => { const v = p.k === 'basic' ? y : p.price, w = v != null && off ? Math.round(v * (1 - price.discount_percent / 100)) : v; return `<tr class="${sub?.plan === p.k ? 'sub' : ''}"><td>${esc(p.t)}${sub?.plan === p.k ? ' (باقتك)' : ''}</td><td>${p.n == null ? 'بلا حد' : 'حتى ' + p.n}</td><td>${w == null ? 'تواصل مع مشكاة' : `${off ? `<s>${fmt(v)}</s> ` : ''}${fmt(w)} ${esc(price.currency)}`}</td></tr>`; }).join('')}</tbody></table></div></section>` : ''}
    ${sub?.state === 'owner' || sub?.state === 'blocked' ? '' : `<div class="g2"><section class="card"><h2>1. ادفع الاشتراك</h2><p class="pre">${esc(price?.payment_info || '')}</p><p class="hint">بريد حسابك الذي ترسله مع صورة التحويل:</p><p><b dir="ltr">${esc(user?.email || '')}</b></p><div class="btns"><a class="btn" href="mailto:mishkatapps@gmail.com?subject=${encodeURIComponent('اشتراك دفتر البناء')}&body=${encodeURIComponent('بريد حسابي: ' + (user?.email || '') + '\nالباقة المطلوبة: \nأرفقت صورة التحويل.')}">إرسال رسالة بالبريد</a></div></section>
    <section class="card"><h2>2. فعّل بالكود</h2><form id="redeem"><label class="f"><span>كود التفعيل</span><input name="code" dir="ltr" autocomplete="off" placeholder="BLD-XXXX-XXXX-XXXX"></label><p class="err" role="alert"></p><button class="btn pri">تفعيل</button></form><p class="hint">يضيف الكود سنة كاملة بعد نهاية مدتك الحالية، فلا تضيع الأيام المتبقية.</p></section></div>`}`);
    const f = $('#redeem'); if (f) f.onsubmit = async e => { e.preventDefault(); const c = f.elements.code.value.trim(), b = $('button', f); if (!c) return $('.err', f).textContent = 'اكتب الكود.'; b.disabled = true; try { const { data, error } = await sb.rpc('bld_redeem', { p_code: c }); if (error) throw error; setSub(data); toast('تم التفعيل، شكرًا لك'); render(); sync(); } catch (x) { $('.err', f).textContent = navigator.onLine ? (x.message || 'تعذّر التفعيل') : 'لا يوجد اتصال بالإنترنت.'; b.disabled = false; } };
  },
  avg() {
    const b = book().data, D = S.adj ??= structuredClone(b.split || {}), o = adjCalc(D), base = o.b + o.f + o.x, A = b.builtArea, L = adjList(), dirty = JSON.stringify(D) !== JSON.stringify(b.split || {}), left = L.filter(a => o.sum[a.k] && !D[a.k]).length;
    const rowsOf = sec => L.filter(a => a.sec === sec && o.sum[a.k]).map(a => { const c = D[a.k], opts = AOPT[sec], v = o.sum[a.k], custom = c?.to === 'f' && !opts.some(q => q[0] === 'f' && q[1] === c.p), share = c?.to === 'f' ? v * c.p / 100 : 0;
      return `<div class="dr"><div class="di"><b>${esc(a.t)}</b><strong>${egp(v)}</strong>${a.n ? `<i>${esc(a.n)}</i>` : ''}<p>${!c ? 'لم تختر بعد: محسوبة كلها على المبنى' : c.to === 'x' ? 'خارج متوسط المتر' : c.to === 'b' ? 'محسوبة كلها على المبنى' : `السور ${neg(share)} · المبنى ${neg(v - share)} ج.م`}</p></div><div class="chips" role="radiogroup" aria-label="${esc(a.t)}">${opts.map((q, i) => { const on = c && c.to === q[0] && (q[0] !== 'f' || c.p === q[1]); return `<label class="${on ? 'on' : ''}"><input type="radio" name="a-${esc(a.k)}" data-adj="${esc(a.k)}" value="${i}" ${on ? 'checked' : ''}><span>${q[2]}${a.rec === i ? ' <em>مقترح</em>' : ''}</span></label>`; }).join('')}${sec === 'floor' || sec === 'other' ? '' : `<label class="cp ${custom ? 'on' : ''}"><span>نسبة أخرى للسور</span><input inputmode="decimal" data-adjp="${esc(a.k)}" value="${custom ? c.p : ''}" placeholder="%"></label>`}</div></div>`; }).join('');
    const free = uniq('group').filter(g => !L.some(a => a.g === g) && g !== 'ثمن الأرض');
    shell(`<div class="hd"><h1>ضبط متوسط المتر</h1><p>حدد ما يخص المبنى وما يخص السور وما يخرج من الحساب. إجمالي ما دفعته لا يتغير.</p></div>
    <section class="hero"><div><span>متوسط تكلفة المتر المبني</span><strong>${A ? egp(o.b / A) : '—'}</strong><i>${A ? `${neg(o.b)} ج.م ÷ ${neg(A, 1)} م²${Math.abs(base - o.b) > .5 ? ` · كان ${neg(base / A)} قبل الضبط` : ''}` : 'أدخل المساحة من بيانات المشروع'}</i></div><dl><div><dt>المبنى</dt><dd>${egp(o.b)}</dd></div><div><dt>السور والبوابات</dt><dd>${egp(o.f)}</dd></div><div><dt>خارج المتوسط</dt><dd>${egp(o.x)}</dd></div></dl></section>
    <div class="btns"><button class="btn" data-act="adjrec">اختيار المقترح للكل</button></div>
    ${Object.keys(SECS).map(k => { const h = rowsOf(k); return h ? `<section class="card flush dec"><div class="rh"><h2>${SECS[k][0]}</h2><p>${SECS[k][1]}</p></div>${h}</section>` : ''; }).join('')}
    ${free.length ? `<section class="card"><h2>بند آخر</h2><label class="f"><span>أضف حساب عمل من مشروعك إلى هذه الصفحة</span><select id="adjadd"><option value="">اختر</option>${free.map(g => `<option>${esc(g)}</option>`).join('')}</select></label></section>` : ''}
    <div class="decbar"><span><b>${A ? neg(o.b / A) + ' ج.م للمتر' : ''}</b><i>${left ? `${left} بنود دون اختيار` : 'اكتملت كل البنود'}${dirty ? ' · لم يُحفظ بعد' : ''}</i></span><button class="btn pri" data-act="adjsave" ${dirty ? '' : 'disabled'}>حفظ الضبط</button></div>`);
  },
  decide() {
    const L = flagged(), D = S.dec ??= {}, cur = sum(paid(), x => x.amount), n = L.filter(x => D[x.id] != null).length;
    if (!L.length) return shell(`<div class="empty">${MARK}<h1>انتهت المراجعة</h1><p>لا توجد عمليات تحتاج قرارًا. إجمالي ما دُفع ${egp(cur)}</p><div class="btns"><button class="btn pri" data-go="home">العودة إلى الرئيسية</button></div></div>`);
    const diff = sum(L.filter(x => D[x.id] != null && x.status !== 'غير مدفوع'), x => { const o = decOpts(x)[D[x.id]]; return o?.del ? -x.amount : (o?.set?.amount ?? x.amount) - x.amount; });
    shell(`<div class="hd"><h1>قرارات المراجعة</h1><p>اختر القرار المناسب لكل عملية، ثم اضغط «تنفيذ القرارات». لا يتغير شيء قبل التنفيذ.</p></div>
    ${L.some(x => decOpts(x).some(o => o.rec)) ? '<div class="btns"><button class="btn" data-act="decall">اختيار المقترح للكل</button></div>' : ''}
    <section class="card flush dec">${L.map(x => `<div class="dr"><div class="di"><b>${esc(x.item)}</b><strong>${egp(x.amount)}</strong><i>${esc([dm(x.date), x.party, x.qty != null && x.price != null ? `${fmt(x.qty, 3)} ${x.unit || ''} × ${fmt(x.price, 2)}` : ''].filter(Boolean).join(' · '))}</i>${x.src ? `<i>${esc(srcText(x.src))}</i>` : ''}<p>${esc(x.review)}</p></div><div class="do" role="radiogroup" aria-label="${esc(x.item)}">${decOpts(x).map((o, i) => `<label class="${D[x.id] === i ? 'on' : ''} ${o.del ? 'del' : ''}"><input type="radio" name="d-${esc(x.id)}" data-dec="${esc(x.id)}" value="${i}" ${D[x.id] === i ? 'checked' : ''}><span>${esc(o.t)}${o.rec ? ' <em>مقترح</em>' : ''}</span></label>`).join('')}<button class="link" data-act="edit" data-id="${esc(x.id)}">${isCap(x.stage) ? 'فتح العملية لتفصيلها' : 'تعديل يدوي'}</button></div></div>`).join('')}</section>
    <div class="decbar"><span><b>${n} من ${L.length}</b> قرارات<i>الإجمالي بعد التنفيذ: ${neg(cur + diff)} ج.م${diff ? ` (${diff > 0 ? 'زيادة' : 'نقص'} ${neg(Math.abs(diff))})` : ' (دون تغيير)'}</i></span><button class="btn pri" data-act="decgo" ${n ? '' : 'disabled'}>تنفيذ القرارات</button></div>`);
  },
  check() {
    const all = entries().filter(x => srcParts(x.src)), sheets = [...new Set([...all].reverse().map(x => srcParts(x.src).sheet))]; const c = S.chk ??= { m: 'open', sh: '' };
    if (!all.length) return shell('<div class="hd"><h1>المطابقة مع Excel</h1></div><section class="card"><p class="hint">لا توجد عمليات مرتبطة بملف. تظهر هنا العمليات التي تستوردها من Excel، ومع كل عملية اسم الورقة ورقم الصف.</p></section>');
    const L = all.filter(x => (!c.sh || srcParts(x.src).sheet === c.sh) && (c.m === 'all' || (c.m === 'flag' ? x.review : !x.ok))).sort((a, b) => { const p = srcParts(a.src), q = srcParts(b.src); return sheets.indexOf(p.sheet) - sheets.indexOf(q.sheet) || p.row - q.row; });
    let i = L.findIndex(x => x.id === c.id); if (i < 0) i = Math.min(c.i || 0, Math.max(0, L.length - 1)); const x = L[i]; c.i = i; c.id = x?.id; const done = all.filter(x => x.ok).length;
    const F = x && [['البند', esc(x.item)], ['الطرف', esc(x.party || '—')], ['الوحدة', esc(x.unit || '—')], ['عدد الوحدات', neg(x.qty, 4)], ['سعر الوحدة', neg(x.price, 3)], ['التاريخ', dm(x.date)], ['التكلفة', neg(x.amount, 2)]];
    shell(`<div class="hd"><h1>المطابقة مع Excel</h1><p>افتح ملفك الأصلي بجوار التطبيق، وطابق كل عملية بصفها.</p></div>
    <section class="card"><div class="dh"><b>تمت مطابقة ${fmt(done)} من ${fmt(all.length)}</b><span>${fmt(done / all.length * 100, 1)}%</span></div><div class="prog"><i style="width:${done / all.length * 100}%"></i></div>
    <div class="filters"><select data-chk="m" aria-label="ما يُعرض">${[['open', 'غير المطابقة'], ['flag', 'ذات الملاحظات أولًا'], ['all', 'كل العمليات']].map(([k, t]) => `<option value="${k}" ${c.m === k ? 'selected' : ''}>${t}</option>`).join('')}</select><select data-chk="sh" aria-label="الورقة"><option value="">كل الأوراق</option>${sheets.map(k => `<option ${c.sh === k ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select><label class="dt">انتقل إلى صف <input inputmode="numeric" id="gorow" placeholder="مثل 105"></label></div></section>
    ${x ? `<section class="card chk1"><div class="loc"><span><i>ورقة</i><b>${esc(srcParts(x.src).sheet)}</b></span><span><i>صف</i><b>${srcParts(x.src).row}</b></span><button class="btn" data-act="copyref" data-id="${esc(x.id)}">نسخ الموضع</button></div>${x.review ? `<div class="notice in">${IC.warn}<span><b>ملاحظة</b><i>${esc(x.review)}</i></span></div>` : ''}<table>${F.map(([k, v]) => `<tr><th>${k}</th><td>${v}</td></tr>`).join('')}</table><p class="hint">${esc([x.stage, x.node || x.group].filter(Boolean).join(' > '))}${x.ok ? ' · طوبقت في ' + dm(x.ok) : ''}</p><div class="btns"><button class="btn pri" data-act="chkok" data-id="${esc(x.id)}">مطابق</button><button class="btn" data-act="edit" data-id="${esc(x.id)}">تعديل</button><button class="btn" data-act="chkmv" data-id="-1" ${i < 1 ? 'disabled' : ''}>السابق</button><button class="btn" data-act="chkmv" data-id="1" ${i >= L.length - 1 ? 'disabled' : ''}>التالي</button></div><p class="hint">${fmt(i + 1)} من ${fmt(L.length)} في هذه القائمة</p></section>` : '<section class="card"><p>لا توجد عمليات متبقية في هذه القائمة.</p></section>'}
    <section class="card"><h2>الوصول السريع للصف في Excel</h2><ol class="steps"><li>اضغط «نسخ الموضع».</li><li>في Excel اضغط <bdi dir="ltr">Ctrl + G</bdi> والصق، ثم Enter. ينتقل المؤشر إلى الورقة والصف.</li><li>قارن القيم، ثم اضغط «مطابق» أو «تعديل».</li></ol></section>`);
  },
  due() {
    const D = deals(), od = openDues(), t = today();
    const cards = D.map(d => { const ds = dues().filter(x => x.data.deal === d.id), ids = new Set(ds.map(x => x.id)), pd = sum(paid().filter(x => x.deal === d.id || ids.has(x.due)), x => x.amount), tot = d.data.total || 0; return `<section class="card"><div class="dh"><div><h2>${esc(d.data.title)}</h2><i>${esc([d.data.party, d.data.stage].filter(Boolean).join(' · '))}</i></div><button class="link" data-act="deal" data-id="${d.id}">تعديل</button></div><div class="prog"><i style="width:${Math.min(100, tot ? pd / tot * 100 : 0)}%"></i></div><dl class="tri"><div><dt>الاتفاق</dt><dd>${egp(tot)}</dd></div><div><dt>المدفوع</dt><dd>${egp(pd)}</dd></div><div><dt>المتبقي</dt><dd>${egp(tot - pd)}</dd></div></dl><div class="btns"><button class="btn" data-act="paydeal" data-id="${d.id}">تسجيل دفعة</button></div>${ds.length ? `<details><summary>جدول الأقساط (${ds.length})</summary>${ds.sort((a, b) => a.data.date.localeCompare(b.data.date)).map(x => dueRow({ ...x.data, id: x.id, left: x.data.amount - duePaid(x) })).join('')}</details>` : ''}</section>`; }).join('');
    shell(`<div class="hd"><h1>الاتفاقات والأقساط</h1><p>أقساط الأرض، واتفاقات المقاولين والصنايعية: المدفوع والمتبقي والموعد القادم.</p></div><div class="btns"><button class="btn pri" data-act="deal">اتفاق جديد</button></div>
    ${od.length ? `<section class="card"><h2>المستحق <small>${fmt(od.filter(x => x.date < t).length)} متأخر</small></h2>${od.slice(0, 6).map(dueRow).join('')}</section>` : ''}${cards || '<section class="card"><p class="hint">لا توجد اتفاقات بعد. أضف «أقساط الأرض» مثلًا، وسيُنشئ التطبيق جدول المواعيد تلقائيًا.</p></section>'}`);
  },
  rep() {
    const R = { stage: 'حسب المرحلة', group: 'حسب بند العمل', kind: 'حسب نوع التكلفة', party: 'حسب المورد أو الصنايعي', year: 'حسب السنة', month: 'حسب الشهر', place: 'حسب الدور', node: 'حسب شجرة البنود', pay: 'حسب مصدر الدفع', mat: 'كميات الخامات والأسعار' };
    const L = repList(), tot = sum(L, x => x.amount);
    shell(`<div class="hd"><h1>التقارير</h1></div><div class="filters"><select id="rep" aria-label="نوع التقرير">${Object.entries(R).map(([k, t]) => `<option value="${k}" ${S.rep === k ? 'selected' : ''}>${t}</option>`).join('')}</select><label class="dt">من <input type="date" data-d="from" value="${S.from}"></label><label class="dt">إلى <input type="date" data-d="to" value="${S.to}"></label></div>
    <div class="btns"><button class="btn" data-act="print">طباعة أو حفظ PDF</button><button class="btn" data-act="xrep">تنزيل Excel</button></div>
    <section class="card flush" id="report"><div class="rh"><h2>${esc(bookName(book().data))}</h2><p>${R[S.rep]}${S.from || S.to ? ` · من ${S.from ? dm(S.from) : 'البداية'} إلى ${S.to ? dm(S.to) : 'اليوم'}` : ''} · صدر في ${dm(today())}</p></div>${repTable(tot)}</section>`);
  },
  val() {
    const keys = [...new Set(leaves().map(x => x.pkey).filter(Boolean).concat(Object.keys(prices())))], C = cpi(), N = snaps(), d = rpLoad();
    const last = k => leaves().find(x => x.pkey === k && x.date);
    shell(`<div class="hd"><h1>إعادة تسعير المشروع</h1><p>قدّر تكلفة نفس الأعمال في أي وقت حسب تغير الأسعار، واحفظ كل تسعير بتاريخه. تقدير استرشادي وليس تقييمًا عقاريًا معتمدًا.</p></div>
    ${d ? `<section class="card"><h2>تسعير لم يُحفظ</h2><p>${esc(d.name)} · المعدّل: ${bnd(Object.keys(d.R).length)}</p><div class="btns"><button class="btn pri" data-go="reprice">متابعة</button><button class="btn" data-act="rnew">بدء تسعير جديد</button></div></section>` : '<div class="btns"><button class="btn pri" data-act="rnew">إعادة تسعير</button></div>'}
    ${N.length ? `<section class="card"><h2>التسعيرات المحفوظة</h2>${N.map((s, i) => { const x = s.data, q = N[i + 1]?.data; return `<button class="row" data-act="rview" data-id="${esc(s.id)}"><span class="rm"><b>${esc(x.name || rName(x.date))}</b><i>${dm(x.date)} · ${sgn(pctOf(x.now, x.paid))} عن المدفوع${q ? ` · ${sgn(pctOf(x.now, q.now))} عن التسعير السابق` : ''}</i></span><span class="ra"><b>${neg(x.now)}</b><i>ج.م</i></span></button>`; }).join('')}</section>` : `<section class="card"><h2>كيف تعمل؟</h2><ol class="steps"><li>اضغط «إعادة تسعير» لتظهر لك كل بنود الصرف بما دُفع فيها.</li><li>ارفع الأسعار بنسبة مئوية لكل البنود، أو لمجموعة منها، أو لبند واحد. ويمكنك كتابة السعر الجديد بيدك.</li><li>احفظ التسعير باسمه وتاريخه، وكرره متى تغيرت الأسعار لتقارن.</li></ol></section>`}
    <section class="card"><details ${S.rdet ? 'open' : ''} id="rdet"><summary>أساس المقترحات: أسعار الخامات ومعدلات التضخم</summary><p class="hint">يقترح التطبيق سعرًا لكل بند من آخر سعر مسجّل للخامة، وإن لم يوجد فمن التضخم منذ تاريخ الصرف. لا يُطبَّق المقترح إلا إذا اخترته.</p><div class="g2"><div><h3>أسعار الخامات والمصنعيات</h3>${keys.map(k => { const p = prices()[k] || {}, l = last(k), [n, u] = k.split(' | '); return `<div class="pr"><div><b>${esc(n)}</b><i>${esc(u || '')}${p.date ? ` · ${dm(p.date)}` : ''}${p.source ? ' · ' + esc(p.source) : ''}</i>${l ? `<i>آخر شراء: ${neg(l.price, 2)} في ${dm(l.date)}</i>` : ''}</div><input inputmode="decimal" data-price="${esc(k)}" value="${p.price ?? ''}" aria-label="سعر ${esc(n)}"></div>`; }).join('')}<button class="link" data-act="newprice">إضافة خامة أو مصنعية</button></div>
    <div><h3>معدل التضخم السنوي %</h3><p class="hint">المصدر: مؤشر أسعار المستهلكين، ورقم 2026 هو المعدل السنوي لشهر نوفمبر.</p><div class="cpi">${Object.keys(C).filter(y => y >= 2012).map(y => `<label>${y}<input inputmode="decimal" data-cpi="${y}" value="${C[y]}"></label>`).join('')}</div></div></div></details></section>`);
    $('#rdet').ontoggle = e => { S.rdet = e.target.open; };
  },
  reprice() {
    const R = rpLoad(), b = book().data; if (!R) { S.page = 'val'; return P.val(); } const N = snaps().filter(s => s.data.lines && s.id !== R.id);
    shell(`<div class="hd"><h1>${R.id ? 'تعديل التسعير' : 'إعادة تسعير'}</h1><p>اكتب نسبة الرفع أو التكلفة الجديدة لأي مرحلة أو بند. ما لا تعدّله يبقى بتكلفته كما هي.</p></div>
    <section class="card"><div class="f2"><label class="f"><span>اسم التسعير</span><input data-rp="name" maxlength="80" value="${esc(R.name)}"></label><label class="f"><span>تاريخ التسعير</span><input type="date" data-rp="date" value="${esc(R.date)}"></label></div><div class="f2">${N.length || R.base ? `<label class="f"><span>البدء من</span><select data-rp="base"><option value="">ما دُفع فعلًا</option>${N.map(s => `<option value="${esc(s.id)}" ${s.id === R.base ? 'selected' : ''}>${esc(s.data.name)}</option>`).join('')}</select></label>` : ''}${b.landArea && pj().base === 'L' ? `<label class="f"><span>سعر متر الأرض الآن (اختياري)</span><input data-rp="land" inputmode="decimal" value="${R.land ?? ''}"></label>` : ''}</div></section>
    <section class="card"><h2>كل البنود دفعة واحدة</h2><div class="bulk"><label><span>نسبة الرفع %</span><input id="rall" inputmode="decimal" placeholder="مثل 40"></label><button class="btn pri" data-act="rall">تطبيق على الكل</button><button class="btn" data-act="rsug" data-id="*">اعتماد المقترح للكل</button><button class="btn" data-act="rreset" data-id="*">إلغاء كل التعديلات</button></div><p class="hint">${R.base ? 'النسبة تُحسب على التسعير الذي بدأت منه.' : 'النسبة تُحسب على ما دُفع.'} يمكنك بعدها تعديل أي بند وحده.</p></section>
    <div class="filters"><label class="srch">${IC.list}<input id="rq" type="search" placeholder="ابحث عن بند، مثل: حديد" value="${esc(R.q)}" aria-label="بحث في البنود"></label></div>${R.q ? '<p class="hint">التحديد والتعديل على مستوى المجموعة يشمل نتائج البحث فقط.</p>' : ''}
    <section class="card flush" id="rlist">${rList()}</section>
    <div class="decbar"><div id="rsel" class="bulk"><b id="rseln"></b><label><span>نسبة الرفع %</span><input id="rselp" inputmode="decimal" placeholder="مثل 40"></label><button class="btn" data-act="rselp">تطبيق</button><button class="btn" data-act="rsels">المقترح</button><button class="btn" data-act="rselr">إلغاء تعديلها</button><button class="link" data-act="rselx">إزالة التحديد</button></div><span id="rtot"></span><button class="btn pri" data-act="rsave">حفظ التسعير</button></div>`);
    rPatch();
  },
  rview() {
    const s = recs.get(S.rv), x = s?.data; if (!x || s.deleted || s.book !== S.book) { S.page = 'val'; return P.val(); } const L = x.lines || [], G = (A, f) => { const m = new Map(); A.forEach(l => { const o = m.get(f(l)) || { k: f(l), p: 0, n: 0, A: [] }; o.p += l.p; o.n += l.n; o.A.push(l); m.set(f(l), o); }); return [...m.values()].sort((a, c) => c.n - a.n); }, T = G(L, l => l.s);
    shell(`<div class="hd"><h1>${esc(x.name || rName(x.date))}</h1><p>${esc(bookName(book().data))}</p></div>
    <section class="hero"><div><span>${pj().base === 'L' ? 'تكلفة البناء والتشطيب' : 'تكلفة التشطيب والتجهيز'} في ${dm(x.date)}</span><strong>${egp(x.now)}</strong><i>${sgn(pctOf(x.now, x.paid))} عن المدفوع</i></div><dl><div><dt>المدفوع فعلًا</dt><dd>${egp(x.paid)}</dd></div><div><dt>الفرق</dt><dd>${egp(x.now - x.paid)}</dd></div>${x.avg ? `<div><dt>متوسط المتر</dt><dd>${egp(x.avg)}</dd></div>` : ''}${x.landNow ? `<div><dt>الأرض</dt><dd>${egp(x.landNow)}</dd></div><div class="now"><dt>المبنى والأرض</dt><dd>${egp(x.now + x.landNow)}</dd></div>` : ''}</dl></section>
    <div class="btns"><button class="btn pri" data-act="rfrom" data-id="${esc(s.id)}">إعادة تقييم جديدة منه</button><button class="btn" data-act="redit" data-id="${esc(s.id)}">تعديل</button><button class="btn" data-act="rxls" data-id="${esc(s.id)}">تصدير Excel</button><button class="btn" data-act="print">طباعة</button><button class="btn dan" data-act="rdel" data-id="${esc(s.id)}">حذف</button></div>
    <section class="card"><h2>المدفوع مقابل التسعير</h2><div class="leg"><span><i></i>المدفوع</span><span><i class="b2"></i>التسعير</span></div>${bars(T.map(o => ({ k: o.k, v: o.p, v2: o.n })), { two: 1 })}</section>
    <section class="card flush"><div class="rh"><h2>${esc(x.name || '')}</h2><p>${esc(bookName(book().data))} · تقدير استرشادي</p></div><div class="tw"><table><thead><tr><th>البند</th><th>المدفوع</th><th>التسعير</th><th>التغير</th></tr></thead><tbody>${T.map(o => `<tr class="sub"><td>${esc(o.k)}</td><td>${neg(o.p)}</td><td>${neg(o.n)}</td><td><bdi dir="ltr">${sgn(pctOf(o.n, o.p))}</bdi></td></tr>${G(o.A, l => l.g).map(g => `<tr><td>${esc(g.k)}</td><td>${neg(g.p)}</td><td>${neg(g.n)}</td><td><bdi dir="ltr">${sgn(pctOf(g.n, g.p))}</bdi></td></tr>`).join('')}`).join('')}</tbody><tfoot><tr><td>الإجمالي</td><td>${neg(x.paid)}</td><td>${neg(x.now)}</td><td><bdi dir="ltr">${sgn(pctOf(x.now, x.paid))}</bdi></td></tr></tfoot></table></div></section>`);
  },
  set() {
    shell(`<div class="hd"><h1>الإعدادات</h1></div><div class="g2"><section class="card"><h2>المشروع</h2><p><b>${esc(bookName(book().data))}</b></p>${subName(book().data) ? `<p class="hint">${esc(subName(book().data))}</p>` : ''}<p class="hint">${esc(pjText(book().data))}</p><div class="btns"><button class="btn" data-act="rename">تغيير الاسم</button><button class="btn" data-act="editbook">تعديل بيانات المشروع</button><button class="btn" data-act="avg">ضبط متوسط المتر</button><button class="btn" data-go="books">كل المشروعات</button><button class="btn dan" data-act="delbook">حذف المشروع</button></div></section>
    <section class="card"><h2>الاستيراد والتصدير</h2><p class="hint">ملف التصدير هو نفسه نسختك الاحتياطية، ويمكن استيراده في أي وقت. صور الإيصالات لا تدخل فيه.</p><div class="btns"><button class="btn pri" data-act="export">تصدير المشروع إلى Excel</button><button class="btn" data-act="import">استيراد من Excel</button><button class="btn" data-act="template">تنزيل نموذج فارغ</button></div></section>${entries().some(x => x.src) ? `<section class="card"><h2>المطابقة مع Excel</h2><p class="hint">راجع كل عملية أمام صفها في ملفك الأصلي: ${fmt(entries().filter(x => x.ok).length)} من ${fmt(entries().filter(x => x.src).length)} تمت.</p><div class="btns"><button class="btn" data-act="check">بدء المطابقة</button></div></section>` : ''}
    <section class="card"><h2>الحساب</h2>${user ? `<p>${esc(user.email)}</p><p class="hint">بياناتك محفوظة في حسابك، ولا يراها أي مستخدم آخر.</p><div class="btns"><button class="btn" data-go="sub">الاشتراك</button><button class="btn" data-act="sync">مزامنة الآن</button><button class="btn" data-act="logout">تسجيل الخروج</button></div>${syncErr && syncErr !== 'offline' ? `<p class="hint">آخر خطأ: ${esc(syncErr)}</p>` : ''}` : `<p class="hint">تعمل الآن على هذا الجهاز فقط. صدّر نسخة Excel بانتظام.</p>${CLOUD ? '<div class="btns"><button class="btn" data-act="login">الدخول بحساب Google</button></div>' : ''}`}</section></div>${foot()}`);
  }
};
const foot = () => `<footer><img src="${LOGO}" alt="مشكاة - Mishkat Apps"><span>من تطبيقات مشكاة<i>mishkatapps@gmail.com</i></span></footer>`;
const dueRow = d => { const late = d.left > .5 && d.date < today(); return `<div class="row st"><span class="rm"><b>${esc(d.title)}</b><i class="${late ? 'late' : ''}">${dm(d.date)}${d.left <= .5 ? ' · تم السداد' : late ? ' · متأخر' : ''}</i></span><span class="ra"><b>${neg(d.left > .5 ? d.left : d.amount)}</b>${d.left > .5 ? `<button class="link" data-act="paydue" data-id="${d.id}">سداد</button>` : ''}</span></div>`; };
const repList = () => (['kind', 'mat', 'node'].includes(S.rep) ? leaves() : paid()).filter(x => (!S.from || (x.date && x.date >= S.from)) && (!S.to || (x.date && x.date <= S.to)));
function repRows() {
  const L = repList(), k = S.rep;
  if (k === 'mat') { const m = {}; for (const x of L) if (x.pkey && x.qty) { const o = m[x.pkey] ??= { k: x.pkey, q: 0, v: 0, min: 1e12, max: 0 }; o.q += x.qty; o.v += x.amount; if (x.price) { o.min = Math.min(o.min, x.price); o.max = Math.max(o.max, x.price); } } return Object.values(m).sort((a, b) => b.v - a.v); }
  const g = group(L, k === 'node' ? x => x.stage + (x.node ? ' > ' + x.node : ' > ' + (x.group || 'غير مصنف')) : k === 'year' ? x => (x.date || '').slice(0, 4) || 'بلا تاريخ' : k === 'month' ? x => (x.date || '').slice(0, 7) : k); if (k === 'year' || k === 'month') g.sort((a, b) => b.k.localeCompare(a.k)); return g;
}
function repTable(tot) {
  const R = repRows(); if (!R.length) return '<p class="hint pad">لا توجد بيانات في هذه الفترة.</p>';
  if (S.rep === 'mat') return `<div class="tw"><table><thead><tr><th>الخامة أو المصنعية</th><th>الكمية</th><th>أقل سعر</th><th>أعلى سعر</th><th>سعر اليوم</th><th>المدفوع</th></tr></thead><tbody>${R.map(r => { const [n, u] = r.k.split(' | '); return `<tr><td>${esc(n)}</td><td>${neg(r.q, 2)} ${esc(u || '')}</td><td>${neg(r.min, 2)}</td><td>${neg(r.max, 2)}</td><td>${neg(prices()[r.k]?.price, 2)}</td><td>${neg(r.v)}</td></tr>`; }).join('')}</tbody></table></div>`;
  const link = { stage: 'stage', kind: 'kind', party: 'party', group: 'group', year: 'year', place: 'place', pay: 'pay' }[S.rep];
  const mx = Math.max(1, ...R.map(r => Math.abs(r.v)));
  return `<div class="tw"><table><thead><tr><th>البيان</th><th>العمليات</th><th>المبلغ (ج.م)</th><th>النسبة</th></tr></thead><tbody>${R.map(r => `<tr ${link && !/غير محدد|بلا/.test(r.k) || S.rep === 'place' ? `class="clk" data-filter="${link}" data-v="${esc(r.k)}"` : ''}><td>${esc(S.rep === 'month' ? monthName(r.k) : r.k)}<i class="mini" style="width:${Math.abs(r.v) / mx * 100}%"></i></td><td>${r.n}</td><td>${neg(r.v)}</td><td>${neg(tot ? r.v / tot * 100 : 0, 1)}%</td></tr>`).join('')}</tbody><tfoot><tr><td>الإجمالي</td><td>${sum(R, r => r.n)}</td><td>${neg(tot)}</td><td>100%</td></tr></tfoot></table></div>`;
}
let lastPage = '';
function render() { if (S.page !== 'sub' && (!S.book || !recs.get(S.book) || recs.get(S.book).deleted)) { S.book = null; S.page = 'books'; } memo = {}; const y = scrollY; P[S.page](); scrollTo(0, lastPage === S.page ? y : 0); lastPage = S.page; try { localStorage.setItem('bld', JSON.stringify({ book: S.book })); } catch (e) {} }
function go(p) { S.page = p; if (p !== 'list') S.n = 80; closeSheet(true); render(); history.pushState({ p }, ''); }

/* ---------- النوافذ ---------- */
function sheet(title, html, onSave, saveText = 'حفظ') {
  closeSheet(true); const d = document.createElement('div'); d.className = 'sheet'; const back = document.activeElement;
  d.innerHTML = `<form role="dialog" aria-modal="true" aria-label="${esc(title)}" novalidate><div class="sh"><h2>${esc(title)}</h2><button type="button" class="ico" data-x aria-label="إغلاق">${IC.x}</button></div><div class="sb">${html}</div><div class="sf"><p class="err" role="alert"></p>${onSave ? `<button class="btn pri">${saveText}</button>` : ''}<button type="button" class="btn" data-x>إلغاء</button></div></form>`;
  document.body.append(d); document.body.classList.add('lock'); d._back = back; d.onclick = e => { if (e.target === d || e.target.closest('[data-x]')) closeSheet(); };
  $('form', d).onsubmit = async e => { e.preventDefault(); const fd = Object.fromEntries(new FormData(e.target)); const er = await Promise.resolve().then(() => onSave?.(fd, e.target)).catch(x => { if (x.message === 'LOCKED') return 'LOCKED'; throw x; }); if (er === 'LOCKED') return; if (er) { $('.err', d).textContent = er; return; } closeSheet(true); render(); };
  if (matchMedia('(min-width:800px)').matches) $('input,select', $('.sb', d))?.focus(); else $('[data-x]', d).focus(); return d;
}
function closeSheet() { const d = $('.sheet'); if (!d) return; document.body.classList.remove('lock'); d.remove(); d._back?.focus?.(); }
const opt = (a, v) => a.map(o => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('');
const fld = (n, t, v = '', a = '') => `<label class="f"><span>${t}</span><input name="${n}" value="${esc(v ?? '')}" ${a}></label>`;
function entrySheet(x = {}, pre = {}) {
  const isNew = !x.id, last = entries()[0] || {}; x = { date: today(), stage: S.f.stage || last.stage || pj().stages[0], kind: 'خامات', status: 'مدفوع', ...pre, ...x }; let img = null, imgDirty = false;
  const rc = !isNew && recs.get('img:' + x.id); if (rc && !rc.deleted) img = rc.data.src;
  const pk = [...new Set([...Object.keys(prices()), ...uniq('pkey')])];
  const d = sheet(isNew ? 'تسجيل مصروف' : 'تعديل العملية', `${x.review ? `<div class="notice in">${IC.warn}<span><b>للمراجعة</b><i>${esc(x.review)}</i></span><button type="button" class="link" id="okrev">صحيحة كما هي</button></div>` : ''}
    ${fld('item', 'البند', x.item, 'list="dl1" required autocomplete="off" placeholder="مثل: أسمنت، مصنعية محارة"')}<datalist id="dl1">${uniq('item').map(i => `<option value="${esc(i)}">`).join('')}</datalist>
    <div class="f2"><label class="f"><span>المرحلة</span><select name="stage">${stageOpts(x.stage)}</select></label><label class="f"><span>البند في الشجرة</span><select name="node">${nodeOpts(x.stage, x.node)}</select></label></div>
    <div class="seg" role="group" aria-label="طريقة التسجيل"><button type="button" data-m="0">إجمالي</button><button type="button" data-m="1">تفاصيل</button></div>
    <div class="f3" id="tot">${fld('qty', 'الكمية', x.qty, 'inputmode="decimal"')}${fld('unit', 'الوحدة', x.unit, 'list="dl3"')}${fld('price', 'سعر الوحدة', x.price, 'inputmode="decimal"')}</div><datalist id="dl3">${UNITS.map(u => `<option value="${u}">`).join('')}</datalist>
    <div class="f2">${fld('amount', 'المبلغ (ج.م)', x.amount, 'inputmode="decimal" class="big" required')}${fld('date', 'التاريخ', x.date, 'type="date"')}</div>
    <div id="det"><div id="lines"></div><div class="dl"><button type="button" class="link" id="addl">إضافة سطر</button><button type="button" class="link" id="fill">إضافة بنود هذا الفرع</button><span id="rest"></span></div></div>
    <div class="f2"><label class="f"><span>مصدر الدفع</span><select name="pay"><option value="">غير محدد</option>${opt(x.pay && !PAY.includes(x.pay) ? [...PAY, x.pay] : PAY, x.pay)}</select></label><label class="f"><span>نوع التكلفة</span><select name="kind">${opt(KINDS, x.kind)}</select></label></div>
    <div class="f2">${fld('party', 'المورد أو الصنايعي', x.party, 'list="dl2" autocomplete="off"')}<label class="f"><span>الحالة</span><select name="status">${opt(['مدفوع', 'غير مدفوع'], x.status)}</select></label></div><datalist id="dl2">${uniq('party').map(i => `<option value="${esc(i)}">`).join('')}</datalist>
    <details ${x.group || x.note || x.pkey || img ? 'open' : ''}><summary>تفاصيل إضافية</summary><div class="f2">${fld('group', 'بند العمل', x.group, 'list="dl4" placeholder="مثل: سقف الأول"')}${fld('place', 'الدور', x.place, 'list="dl5"')}</div><datalist id="dl4">${uniq('group').map(i => `<option value="${esc(i)}">`).join('')}</datalist><datalist id="dl5">${[...new Set(['البدروم', 'الأرضي', 'الأول', 'الثاني', ...uniq('place')])].map(i => `<option value="${esc(i)}">`).join('')}</datalist>
    <div class="f2"><label class="f"><span>الخامة في مقترحات التسعير</span><select name="pkey"><option value="">حسب التضخم</option>${opt(pk, x.pkey)}</select></label><label class="f"><span>تابع لاتفاق</span><select name="deal"><option value="">لا</option>${deals().map(k => `<option value="${k.id}" ${k.id === x.deal ? 'selected' : ''}>${esc(k.data.title)}</option>`).join('')}</select></label></div>
    ${fld('note', 'ملاحظات', x.note)}${x.src ? `<p class="hint">في ملف Excel: ${esc(srcText(x.src))}</p>` : ''}<div class="f"><span>صورة الإيصال</span><div id="im"></div></div></details>${isNew ? '' : '<button type="button" class="link dan" id="dele">حذف العملية</button>'}`, async (fd) => {
      const amount = num(fd.amount), qty = num(fd.qty), price = num(fd.price);
      if (!fd.item.trim()) return 'اكتب اسم البند.'; if (amount == null) return 'اكتب المبلغ بالأرقام.'; if (fd.qty.trim() && qty == null || fd.price.trim() && price == null) return 'الكمية والسعر يجب أن يكونا أرقامًا.';
      const lines = det ? readL().filter(l => l.amount != null || l.bad || (l.item && !l.node)) : null;
      if (det) { if (lines.some(l => !l.item || l.amount == null || l.bad)) return 'أكمل اسم كل سطر ومبلغه بالأرقام.'; const t = sum(lines, l => l.amount); if (Math.abs(t) > Math.abs(amount) + .01) return `مجموع التفاصيل (${fmt(t, 2)}) أكبر من الإجمالي (${fmt(amount, 2)}).`; }
      if (fd.kind === 'مرتجع وإيراد' && amount > 0) { fd.amount = -amount; lines?.forEach(l => l.amount = -Math.abs(l.amount)); }
      const r = put('entry', S.book, { item: fd.item.trim(), qty: lines?.length ? null : qty, unit: lines?.length ? '' : fd.unit.trim(), price: lines?.length ? null : price, amount: num(fd.amount), node: fd.node, pay: fd.pay, lines: lines?.length ? lines : null, date: fd.date, stage: fd.stage, kind: fd.kind, party: fd.party.trim(), status: fd.status, group: fd.group.trim(), place: fd.place.trim(), pkey: lines?.length ? '' : fd.pkey, deal: fd.deal, due: x.due || '', note: fd.note.trim(), review: '', src: x.src || '', ok: x.ok || '' }, x.id);
      if (imgDirty) save({ id: 'img:' + r.id, type: 'img', book: S.book, data: { src: img }, deleted: !img }); toast('تم الحفظ');
    });
  const F = $('form', d), A = F.elements, IT = $('[name=item]', d), auto = () => { const q = num(A.qty.value), p = num(A.price.value); if (q != null && p != null) A.amount.value = Math.round(q * p * 100) / 100; };
  A.qty.oninput = A.price.oninput = auto;
  let det = !!x.lines?.length, touched = det || x.amount != null; const LB = $('#lines', d);
  const lineEl = (l = {}) => { const e = document.createElement('div'); e.className = 'ln'; e._l = l; e.innerHTML = `<input data-l="item" aria-label="اسم السطر" placeholder="البند" value="${esc(l.item || '')}"><button type="button" class="ico" aria-label="حذف السطر">${IC.x}</button><div class="f3"><input data-l="qty" inputmode="decimal" aria-label="الكمية" placeholder="الكمية" value="${l.qty ?? ''}"><input data-l="price" inputmode="decimal" aria-label="سعر الوحدة" placeholder="السعر" value="${l.price ?? ''}"><input data-l="amount" inputmode="decimal" aria-label="مبلغ السطر" placeholder="المبلغ" value="${l.amount ?? ''}"></div>`; $('button', e).onclick = () => { e.remove(); rest(); }; e.oninput = ev => { const k = ev.target.dataset.l, f = n => num($(`[data-l=${n}]`, e).value); if (k === 'qty' || k === 'price') { const q = f('qty'), p = f('price'); if (q != null && p != null) $('[data-l=amount]', e).value = Math.round(q * p * 100) / 100; } rest(); }; LB.append(e); return e; };
  const readL = () => $$('.ln', LB).map(e => { const v = n => $(`[data-l=${n}]`, e).value.trim(), a = num(v('amount')), l = e._l; return { item: v('item'), qty: num(v('qty')), price: num(v('price')), amount: a, unit: l.unit || '', node: l.node || '', pkey: l.pkey || '', kind: l.kind || A.kind.value, bad: ['qty', 'price', 'amount'].some(n => v(n) && num(v(n)) == null) || undefined }; });
  const rest = () => { const t = Math.round(sum(readL(), l => l.amount || 0) * 100) / 100; if (det && !touched) A.amount.value = t || ''; const m = Math.round(((num(A.amount.value) || 0) - t) * 100) / 100; $('#rest', d).textContent = m > 0 ? `غير مفصّل: ${fmt(m, 2)}` : m < 0 ? `زيادة عن الإجمالي: ${fmt(-m, 2)}` : t ? 'التفاصيل مطابقة للإجمالي' : ''; };
  const mode = v => { det = v; $('#tot', d).hidden = v; $('#det', d).hidden = !v; $$('.seg button', d).forEach(b => b.setAttribute('aria-pressed', String(b.dataset.m === (v ? '1' : '0')))); if (v && !LB.children.length) lineEl(); rest(); };
  A.amount.addEventListener('input', () => { touched = !!A.amount.value.trim(); rest(); });
  $$('.seg button', d).forEach(b => b.onclick = () => mode(b.dataset.m === '1')); $('#addl', d).onclick = () => $('input', lineEl()).focus();
  const branch = () => { const n = visTree().find(k => k.t === A.stage.value); let r = null; const w = a => a.forEach(k => { if (k.p === A.node.value) r = k; w(k.c); }); if (n && A.node.value) w(n.c); return r; };
  const fillB = () => { const b = branch(); $('#fill', d).hidden = !b?.c.length; }; $('#fill', d).onclick = () => { const b = branch(), have = readL().map(l => l.item); $$('.ln', LB).forEach(e => { if (!$('[data-l=item]', e).value.trim() && !$('[data-l=amount]', e).value.trim()) e.remove(); }); b.c.filter(c => !have.includes(c.t)).forEach(c => lineEl({ item: c.t, node: c.p })); rest(); };
  A.stage.onchange = () => { A.node.innerHTML = nodeOpts(A.stage.value, ''); fillB(); }; A.node.onchange = () => { if (!IT.value.trim() && A.node.value) IT.value = A.node.value.split(' > ').pop(); fillB(); };
  (x.lines || []).forEach(lineEl); fillB(); mode(det);
  IT.onchange = () => { if (!isNew) return; const m = entries().find(e => e.item === IT.value); if (m) { A.unit.value ||= m.unit || ''; if (!A.node.value) { A.stage.value = m.stage; A.node.innerHTML = nodeOpts(m.stage, m.node); fillB(); } A.kind.value = m.kind; A.pkey.value = m.pkey || ''; A.party.value ||= m.party || ''; } };
  const im = () => { $('#im', d).innerHTML = img ? `<img src="${esc(img)}" alt="الإيصال"><button type="button" class="link dan">حذف الصورة</button>` : '<input type="file" accept="image/*" aria-label="صورة الإيصال">'; const i = $('#im input', d); if (i) i.onchange = async () => { try { img = await shrink(i.files[0]); imgDirty = true; im(); } catch (e) { toast('تعذّر فتح الصورة'); } }; else $('#im button', d).onclick = () => { img = null; imgDirty = true; im(); }; }; im();
  if ($('#okrev', d)) $('#okrev', d).onclick = () => { const r = recs.get(x.id); save({ ...r, data: { ...r.data, review: '' } }); closeSheet(); render(); toast('أُزيلت علامة المراجعة'); };
  if ($('#dele', d)) $('#dele', d).onclick = () => { del(recs.get(x.id)); closeSheet(); render(); };
}
async function shrink(file) { const b = await createImageBitmap(file); let k = Math.min(1, 1200 / Math.max(b.width, b.height)), q = .7, s; do { const c = document.createElement('canvas'); c.width = b.width * k; c.height = b.height * k; c.getContext('2d').drawImage(b, 0, 0, c.width, c.height); s = c.toDataURL('image/jpeg', q); k *= .8; } while (s.length > 250000); return s; }
const PSTAT = ['جارٍ', 'متوقف', 'منتهٍ'], TEN = ['شراء', 'إيجار', 'ملك سابق'];
function bookSheet(b) {
  if (!b && !roomFor()) return;
  const x = b?.data || {}, q0 = proj(x), sel = (L, v) => L.map(o => `<option value="${o[0]}" ${o[0] === v ? 'selected' : ''}>${esc(o[1])}</option>`).join(''), G = [...new Set(PT.map(t => t[2]))], old = b && (x.ptype || x.plot);
  const d = sheet(b ? 'بيانات المشروع' : 'مشروع جديد', `${fld('name', 'اسم المشروع كما تحب', x.name, 'maxlength="80" placeholder="مثل: بيت العائلة، شقة أحمد"')}<p class="hint" id="an"></p><h3>1. ما نوع المشروع؟</h3><label class="f"><span>النوع</span><select name="ptype" required>${old ? '' : '<option value="">اختر النوع</option>'}${G.map(g => `<optgroup label="${g}">${sel(PT.filter(t => t[2] === g), old ? q0.ptype : '')}</optgroup>`).join('')}</select></label>
  <div data-s="on" class="f2">${fld('typeName', 'اكتب النوع', x.typeName)}</div><div data-s="ba"><label class="f"><span>المكان</span><select name="base">${sel([['L', 'قطعة أرض مستقلة'], ['U', 'وحدة داخل مبنى']], q0.base)}</select></label></div>
  <div data-s="all"><h3>2. ما المطلوب؟</h3><div class="f2 sg"><label class="f"><span>الحالة الآن</span><select name="state"></select></label><label class="f"><span>العمل المطلوب</span><select name="goal"></select></label></div>
  <details class="stg"><summary></summary><div class="stl"></div></details>
  <h3>3. بيانات المشروع</h3>
  <div data-s="L"><label class="f"><span>الجهة التي ترخص للبناء</span><select name="auth"><option value="">اختر الجهة</option>${sel(AUTH, x.auth)}</select></label></div>
  <div class="f2">${fld('city', 'المدينة أو القرية', x.city)}<div data-s="L">${fld('authName', 'اسم الجهة', x.authName, 'placeholder="مثل: جهاز مدينة السادات"')}</div><div data-s="U">${fld('address', 'العنوان أو الكمبوند', x.address)}</div></div>
  <div data-s="L"><label class="f"><span>مصدر الأرض</span><select name="land"></select></label><div class="f2">${fld('plot', 'رقم القطعة', x.plot)}${fld('zone', 'المنطقة', x.zone)}</div></div>
  <div data-s="U"><div class="f3">${fld('unitNo', 'رقم الوحدة', x.unitNo)}${fld('floor', 'الدور', x.floor)}<label class="f"><span>الحيازة</span><select name="tenure"><option value="">غير محدد</option>${opt(TEN, x.tenure)}</select></label></div></div>
  <div data-s="ac">${fld('activity', 'النشاط', x.activity, 'placeholder="مثل: تعبئة مواد غذائية"')}</div>
  <div class="f2"><div data-s="L">${fld('landArea', 'مساحة الأرض (م²)', x.landArea, 'inputmode="decimal"')}</div>${fld('builtArea', 'المساحة (م²)', x.builtArea, 'inputmode="decimal"')}<label class="f"><span>حالة المشروع</span><select name="status">${opt(PSTAT, q0.status)}</select></label></div></div>`, fd => {
    if (!fd.ptype) return 'اختر نوع المشروع.'; const B = base(), L = B === 'L'; for (const k of ['landArea', 'builtArea']) { if (fd[k].trim() && !(num(fd[k]) > 0)) return 'المساحات يجب أن تكون أرقامًا.'; fd[k] = num(fd[k]); }
    if (fd.ptype === 'other' && !fd.typeName.trim()) return 'اكتب نوع المشروع.'; if (L && ['land', 'house', 'bldg'].includes(fd.ptype) && !fd.auth) return 'اختر الجهة التي ترخص للبناء.'; if (!fd.name.trim() && !['plot', 'city', 'address', 'unitNo'].some(k => fd[k].trim())) return 'اكتب اسمًا للمشروع، أو أكمل بيانات مكانه.';
    const stages = $$('.stl input', d).filter(i => i.checked).map(i => i.value); if (!stages.length) return 'اختر مرحلة عمل واحدة على الأقل.';
    for (const k of ['name', 'typeName', 'authName', 'city', 'address', 'unitNo', 'floor', 'activity', 'plot', 'zone']) fd[k] = (/plot|zone|unitNo|floor/.test(k) ? lat(fd[k]) : fd[k]).trim(); fd.land ||= '';
    const r = put('book', '', { created: today(), ...x, ...fd, base: B, stages }, b?.id); if (!b) { S.book = r.id; S.page = 'home'; S.f = {}; }
  }), A = $('form', d).elements; let auto = !x.authName;
  const base = () => { const t = PT.find(k => k[0] === A.ptype.value); return !t ? 'L' : t[3] === 'LU' ? A.base.value : t[3]; };
  const cnt = () => { const n = $$('.stl input', d).filter(i => i.checked).length; $('.stg summary', d).textContent = `مراحل العمل: ${n} مرحلة (اضغط للتعديل)`; };
  const chk = L => { $('.stl', d).innerHTML = STAGES.map(t => `<label class="chk"><input type="checkbox" value="${esc(t)}" ${L.includes(t) ? 'checked' : ''}> ${esc(t)}</label>`).join(''); $$('.stl input', d).forEach(i => i.onchange = cnt); cnt(); };
  const calc = () => chk(stagesFor({ ptype: A.ptype.value, base: base(), state: A.state.value, goal: A.goal.value }));
  const goals = v => { const L = goalsFor(A.ptype.value, A.state.value); A.goal.innerHTML = sel(L.map(k => [k, GOAL[k]]), v); };
  const land = v => { const L = landFor(A.auth.value); A.land.innerHTML = '<option value="">غير محدد</option>' + sel(L, L.some(l => l[0] === v) ? v : ''); };
  const nm = () => { const a = AUTH.find(k => k[0] === A.auth.value); if (a) A.zone.previousElementSibling.textContent = a[3]; if (auto && a) A.authName.value = /[ ]$/.test(a[2]) ? (A.city.value.trim() ? a[2] + A.city.value.trim() : '') : a[2]; };
  const draw = (sv, gv) => { const t = PT.find(k => k[0] === A.ptype.value), B = base(), on = { on: t?.[0] === 'other', ba: t?.[3] === 'LU', all: !!t, L: B === 'L', U: B === 'U', ac: t?.[2] === 'منشآت' || t?.[2] === 'تجاري وإداري' }; $$('[data-s]', d).forEach(e => e.hidden = !on[e.dataset.s]); if (!t) return; A.state.innerHTML = sel(statesFor(t[0], B), statesFor(t[0], B).some(k => k[0] === (sv ?? A.state.value)) ? sv ?? A.state.value : B === 'U' ? 'brick' : 'bare'); goals(gv); A.builtArea.previousElementSibling.textContent = B === 'L' ? 'إجمالي المسطح المبني (م²)' : 'مساحة الوحدة (م²)'; };
  const an = () => { const v = k => A[k].value.trim(); $('#an', d).textContent = A.ptype.value ? 'إن تركته فارغًا يصبح الاسم: ' + autoName({ ptype: A.ptype.value, typeName: v('typeName'), base: base(), auth: A.auth.value, plot: lat(v('plot')), zone: lat(v('zone')), city: v('city'), address: v('address'), unitNo: lat(v('unitNo')), floor: lat(v('floor')) }) : 'اختياري: إن تركته فارغًا يتكوّن الاسم من بيانات المشروع.'; };
  $('form', d).addEventListener('input', an); $('form', d).addEventListener('change', an);
  draw(q0.state, q0.goal); an(); if (old) chk(q0.stages); else if (A.ptype.value) calc(); land(x.land); nm();
  A.ptype.onchange = A.base.onchange = () => { draw(); calc(); }; A.state.onchange = () => { goals(); calc(); }; A.goal.onchange = calc;
  A.auth.onchange = () => { land(A.land.value); nm(); }; A.city.oninput = nm; A.authName.oninput = () => auto = !A.authName.value.trim();
}
function dealSheet(d) {
  const x = d?.data || {};
  const s = sheet(d ? 'تعديل الاتفاق' : 'اتفاق جديد', `${fld('title', 'اسم الاتفاق', x.title, 'required placeholder="مثل: أقساط الأرض، مصنعية المحارة"')}<div class="f2">${fld('party', 'الطرف الآخر', x.party)}<label class="f"><span>المرحلة</span><select name="stage">${stageOpts(x.stage || pj().stages[0])}</select></label></div>${fld('total', 'القيمة الإجمالية (ج.م)', x.total, 'inputmode="decimal" required')}
  ${d ? '<button type="button" class="link dan" id="dd">حذف الاتفاق وجدوله</button>' : `<details open><summary>جدول أقساط (اختياري)</summary><div class="f2">${fld('down', 'المقدم', '', 'inputmode="decimal"')}${fld('n', 'عدد الأقساط', '', 'inputmode="numeric"')}</div><div class="f2">${fld('start', 'تاريخ أول قسط', today(), 'type="date"')}<label class="f"><span>كل</span><select name="every"><option value="1">شهر</option><option value="3">3 أشهر</option><option value="6">6 أشهر</option><option value="12" selected>سنة</option></select></label></div></details>`}`, fd => {
    const total = num(fd.total), n = num(fd.n || '') || 0, down = num(fd.down || '') || 0; if (!fd.title.trim() || !(total > 0)) return 'اكتب اسم الاتفاق وقيمته.'; if (n < 0 || n > 360 || n % 1 || down < 0 || down > total) return 'راجع المقدم وعدد الأقساط.'; if (n && !fd.start) return 'اختر تاريخ أول قسط.';
    const r = put('deal', S.book, { title: fd.title.trim(), party: fd.party.trim(), stage: fd.stage, total }, d?.id);
    if (!d) { const L = []; if (down) L.push({ title: fd.title.trim() + ' - المقدم', amount: down, date: today(), deal: r.id }); const each = Math.floor((total - down) / (n || 1)); for (let i = 0; i < n; i++) L.push({ title: `${fd.title.trim()} - قسط ${i + 1} من ${n}`, amount: i === n - 1 ? total - down - each * (n - 1) : each, date: addMonths(fd.start, i * +fd.every), deal: r.id }); if (L.length) save(L.map(data => ({ id: uid(), type: 'due', book: S.book, data }))); }
  });
  if (d) $('#dd', s).onclick = () => { if (!confirm('حذف الاتفاق وجدول أقساطه؟ العمليات المسجلة تبقى كما هي.')) return; save([d, ...dues().filter(k => k.data.deal === d.id)].map(r => ({ ...r, deleted: true }))); closeSheet(); render(); };
}

/* ---------- Excel ---------- */
const COLS = [['id', 'المعرّف'], ['date', 'التاريخ'], ['stage', 'المرحلة'], ['group', 'بند العمل'], ['item', 'البند'], ['kind', 'نوع التكلفة'], ['party', 'المورد أو الصنايعي'], ['unit', 'الوحدة'], ['qty', 'الكمية'], ['price', 'سعر الوحدة'], ['amount', 'المبلغ'], ['status', 'الحالة'], ['place', 'الدور'], ['pkey', 'مفتاح التسعير'], ['node', 'البند في الشجرة'], ['pay', 'مصدر الدفع'], ['deal', 'الاتفاق'], ['due', 'القسط'], ['note', 'ملاحظات'], ['review', 'للمراجعة'], ['src', 'الموضع في الملف الأصلي'], ['ok', 'تمت المطابقة']];
const SYN = { item: ['البند', 'العملية', 'البيان', 'الوصف'], party: ['المورد أو الصنايعي', 'طرف', 'الطرف', 'المورد'], qty: ['الكمية', 'عدد الوحدات'], price: ['سعر الوحدة', 'السعر'], amount: ['المبلغ', 'التكلفة', 'القيمة'], kind: ['نوع التكلفة', 'النوع'] };
const BK = [['plot', 'رقم القطعة'], ['zone', 'المنطقة'], ['city', 'المدينة'], ['auth', 'جهة الترخيص'], ['authName', 'اسم الجهة'], ['land', 'مصدر الأرض'], ['landArea', 'مساحة الأرض (م²)'], ['builtArea', 'المسطح المبني (م²)'], ['landPrice', 'سعر متر الأرض اليوم'], ['created', 'تاريخ إنشاء الدفتر'], ['name', 'اسم المشروع'], ['ptype', 'نوع المشروع'], ['typeName', 'اسم النوع'], ['base', 'المكان'], ['state', 'الحالة عند البدء'], ['goal', 'العمل المطلوب'], ['stages', 'مراحل العمل'], ['status', 'حالة المشروع'], ['address', 'العنوان'], ['unitNo', 'رقم الوحدة'], ['floor', 'الدور'], ['tenure', 'الحيازة'], ['activity', 'النشاط']];
const BL = { auth: AUTH, land: LAND, ptype: PT, base: [['L', 'قطعة أرض مستقلة'], ['U', 'وحدة داخل مبنى']], state: ST, goal: Object.entries(GOAL) };
const safeCell = v => v ?? '', RC = ['المعرّف', 'اسم التسعير', 'التاريخ', 'مبني على', 'سعر متر الأرض', 'قيمة الأرض', 'متوسط المتر', 'المرحلة', 'بند العمل', 'البند', 'الوحدة', 'الكمية', 'المدفوع', 'التسعير'];
function wbOut(sheets, name) { const wb = XLSX.utils.book_new(); wb.Workbook = { Views: [{ RTL: true }] }; for (const [n, a, w] of sheets) { const ws = XLSX.utils.aoa_to_sheet(a); ws['!cols'] = (w || a[0].map(() => 18)).map(wch => ({ wch })); ws['!autofilter'] = a.length > 1 && a[0].length > 3 ? { ref: ws['!ref'] } : undefined; if (!ws['!autofilter']) delete ws['!autofilter']; XLSX.utils.book_append_sheet(wb, ws, n); } const u = URL.createObjectURL(new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); const l = document.createElement('a'); l.href = u; l.download = name.replace(/[^\p{L}\p{M}\d ._-]/gu, '') + '.xlsx'; document.body.append(l); l.click(); l.remove(); setTimeout(() => URL.revokeObjectURL(u), 5000); }
const W = [12, 12, 20, 28, 40, 14, 22, 10, 10, 12, 14, 12, 12, 28, 34, 16, 10, 10, 30, 50, 28, 14];
function exportBook() {
  const b = book().data; wbOut([['الدفتر', [['البيان', 'القيمة'], ...BK.map(([k, t]) => [t, safeCell(BL[k] ? BL[k].find(a => a[0] === b[k])?.[1] : k === 'stages' ? b.stages?.join('، ') : b[k])])], [26, 26]], ['المصروفات', [COLS.map(c => c[1]), ...entries().map(x => COLS.map(([k]) => k === 'id' ? x.id.split(':').pop() : safeCell(x[k])))], W],
  ['التفاصيل', [['معرّف العملية', 'البند', 'الكمية', 'الوحدة', 'السعر', 'المبلغ', 'البند في الشجرة', 'مفتاح التسعير', 'نوع التكلفة'], ...entries().flatMap(x => (x.lines || []).map(l => [x.id.split(':').pop(), l.item, l.qty, l.unit, l.price, l.amount, l.node, l.pkey, l.kind].map(safeCell)))], [14, 36, 10, 10, 12, 14, 36, 28, 14]],
  ['ضبط المتوسط', [['لا تعدّل هذه الورقة'], [JSON.stringify({ split: b.split, adj: b.adj, adjAdd: b.adjAdd })]], [60]],
  ['بنود مضافة', [['المرحلة', 'المسار'], ...alive('node').map(r => [r.data.stage, r.data.path])], [24, 50]],
  ['أسعار اليوم', [['المفتاح', 'السعر', 'التاريخ', 'المصدر'], ...Object.values(prices()).map(p => [p.key, p.price, p.date, safeCell(p.source)])], [36, 12, 14, 40]], ['الاتفاقات', [['المعرّف', 'الاسم', 'الطرف', 'المرحلة', 'الإجمالي'], ...deals().map(d => [d.id, d.data.title, d.data.party, d.data.stage, d.data.total])]], ['الأقساط', [['المعرّف', 'الاتفاق', 'الاسم', 'المبلغ', 'التاريخ'], ...dues().map(d => [d.id, d.data.deal, d.data.title, d.data.amount, d.data.date])]],
  ['التسعيرات', [RC, ...snaps().filter(r => r.data.lines).flatMap(({ id, data: x }) => x.lines.map(l => [id, x.name, x.date, x.base, x.land, x.landNow, x.avg, l.s, l.g, l.i, l.u, l.q, l.p, l.n].map(safeCell)))]]], `${APP} - ${bookName(b)} - ${today()}`);
}
const template = () => wbOut([['الدفتر', [['البيان', 'القيمة'], ...BK.slice(0, 9).map(([, t]) => [t, ''])], [26, 26]], ['المصروفات', [COLS.slice(1, 13).map(c => c[1]), [today(), 'الهيكل الخرساني', 'سقف الأرضي', 'أسمنت', 'خامات', 'اسم المورد', 'طن', 2, 4200, 8400, 'مدفوع', 'الأرضي']], W.slice(1, 13)]], 'نموذج استيراد دفتر البناء');
const exDate = v => { if (v == null || v === '') return ''; if (typeof v === 'number') { const d = XLSX.SSF.parse_date_code(v); return d ? `${d.y}-${String(d.m).padStart(2, 0)}-${String(d.d).padStart(2, 0)}` : ''; } const s = lat(v).trim(); let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/); if (m) return `${m[1]}-${m[2].padStart(2, 0)}-${m[3].padStart(2, 0)}`; m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/); return m ? `${m[3]}-${m[2].padStart(2, 0)}-${m[1].padStart(2, 0)}` : ''; };
export function parseWB(buf) {
  const wb = XLSX.read(buf, { type: 'array' }), aoa = n => wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }) : [];
  const out = { org: !!wb.Sheets['المصروفات'], book: {}, rows: [], prices: [], deals: [], dues: [], skipped: 0 };
  const bk = aoa('الدفتر'); for (const r of bk) { const k = BK.find(x => x[1] === String(r[0]).trim()); if (k && r[1] !== '') out.book[k[0]] = /Area|Price/.test(k[0]) ? num(r[1]) : k[0] === 'created' ? exDate(r[1]) : BL[k[0]] ? BL[k[0]].find(a => a[1] === String(r[1]).trim())?.[0] || '' : k[0] === 'stages' ? String(r[1]).split('،').map(t => t.trim()).filter(t => STAGES.includes(t)) : /name|address|activity|Name/.test(k[0]) ? String(r[1]).trim() : lat(r[1]).trim(); }
  try { const j = JSON.parse(aoa('ضبط المتوسط')[1]?.[0] || '{}'); for (const k of ['split', 'adj', 'adjAdd']) if (j[k] && typeof j[k] === 'object') out.book[k] = j[k]; } catch (e) {}
  const names = wb.Sheets['المصروفات'] ? ['المصروفات'] : wb.SheetNames.filter(n => !['الدفتر', 'أسعار اليوم', 'الاتفاقات', 'الأقساط', 'التفاصيل', 'بنود مضافة', 'ضبط المتوسط', 'التسعيرات'].includes(n));
  for (const n of names) {
    const a = aoa(n), hi = a.findIndex(r => r.some(c => SYN.item.includes(String(c).trim())) && r.some(c => SYN.amount.includes(String(c).trim()))); if (hi < 0) continue;
    const H = {}; a[hi].forEach((c, i) => { const t = String(c).trim(); for (const [k, h] of COLS) if (H[k] === undefined && (h === t || SYN[k]?.includes(t))) H[k] = i; });
    const g = (r, k) => H[k] === undefined ? '' : r[H[k]];
    const r0 = wb.Sheets[n]['!ref'] ? XLSX.utils.decode_range(wb.Sheets[n]['!ref']).s.r + 1 : 1; for (const [ri, r] of a.entries()) { if (ri <= hi) continue;
      const item = String(g(r, 'item')).trim(), qty = num(g(r, 'qty')), price = num(g(r, 'price')); let amount = num(g(r, 'amount'));
      if (!item) continue; if (amount == null && price != null) amount = Math.round((qty ?? 1) * price * 100) / 100; if (amount == null || /^(إ|ا)جما/.test(item) || (qty == null && price == null && !['party', 'date', 'stage'].some(k => String(g(r, k)).trim()))) { out.skipped++; continue; }
      const T = k => String(g(r, k) ?? '').trim(), st0 = T('stage'), st = st0 === 'التراخيص والمرافق' ? 'التراخيص والرسوم' : st0;
      out.rows.push({ id: T('id'), item, qty, price, amount, unit: T('unit'), date: exDate(g(r, 'date')), stage: STAGES.includes(st) ? st : 'متنوعة', kind: KINDS.includes(T('kind')) ? T('kind') : 'خامات', party: T('party'), status: T('status') === 'غير مدفوع' ? 'غير مدفوع' : 'مدفوع', group: T('group') || (STAGES.includes(st) ? '' : st), place: T('place'), pkey: T('pkey'), deal: T('deal'), due: T('due'), note: T('note'), review: T('review'), node: T('node'), pay: T('pay'), src: T('src') || (T('id') ? '' : n + '!' + (ri + r0)), ok: T('ok') }); const z = out.rows.at(-1); if (st0 === 'التراخيص والمرافق') z.stage = st0; out.rows[out.rows.length - 1] = upgrade(z);
    }
  }
  const dt = {}; for (const r of aoa('التفاصيل').slice(1)) if (r[0] && num(r[5]) != null) (dt[String(r[0])] ??= []).push({ item: String(r[1]), qty: num(r[2]), unit: String(r[3]), price: num(r[4]), amount: num(r[5]), node: String(r[6]), pkey: String(r[7]), kind: String(r[8]) || 'خامات' }); out.rows.forEach(r => { if (dt[r.id]) r.lines = dt[r.id]; });
  out.nodes = aoa('بنود مضافة').slice(1).filter(r => STAGES.includes(String(r[0])) && r[1]).map(r => ({ stage: String(r[0]), path: String(r[1]) }));
  out.prices = aoa('أسعار اليوم').slice(1).filter(r => r[0] && num(r[1]) != null).map(r => ({ key: String(r[0]).trim(), price: num(r[1]), date: exDate(r[2]), source: String(r[3] ?? '') }));
  out.deals = aoa('الاتفاقات').slice(1).filter(r => r[0]).map(r => ({ id: String(r[0]), title: String(r[1]), party: String(r[2]), stage: String(r[3]), total: num(r[4]) || 0 }));
  out.dues = aoa('الأقساط').slice(1).filter(r => r[0]).map(r => ({ id: String(r[0]), deal: String(r[1]), title: String(r[2]), amount: num(r[3]) || 0, date: exDate(r[4]) || today() }));
  const sn = new Map(); for (const r of aoa('التسعيرات').slice(1)) { if (!r[0] || num(r[13]) == null) continue; const k = String(r[0]); if (!sn.has(k)) sn.set(k, { id: k, name: String(r[1]), date: exDate(r[2]), base: String(r[3]), land: num(r[4]), landNow: num(r[5]), avg: num(r[6]), paid: 0, now: 0, lines: [] }); const x = sn.get(k), l = { s: String(r[7]), g: String(r[8]), i: String(r[9]), u: String(r[10]), q: num(r[11]), p: num(r[12]) || 0, n: num(r[13]) }; x.lines.push(l); x.paid = Math.round((x.paid + l.p) * 100) / 100; x.now = Math.round((x.now + l.n) * 100) / 100; } out.snaps = [...sn.values()]; return out;
}
function importFile() {
  const i = document.createElement('input'); i.type = 'file'; i.accept = '.xlsx,.xls'; i.onchange = async () => {
    const f = i.files[0]; if (!f) return; let p; try { p = parseWB(await f.arrayBuffer()); } catch (e) { return toast('تعذّرت قراءة الملف. تأكد أنه ملف Excel سليم.'); }
    if (!p.rows.length) return toast('لم أجد جدول مصروفات. نزّل النموذج الفارغ من الإعدادات واستخدم عناوينه.');
    const nm = bookName(p.book), hasName = !!(p.book.plot || p.book.name), ex = hasName && books().find(b => bookName(b.data) === nm || (p.book.plot && autoName(b.data) === autoName(p.book))), cur = S.book && book(), pd = p.rows.filter(r => r.status === 'مدفوع');
    sheet('استيراد المصروفات', `<dl class="tri"><div><dt>العمليات</dt><dd>${fmt(p.rows.length)}</dd></div><div><dt>إجمالي المدفوع</dt><dd>${egp(sum(pd, r => r.amount))}</dd></div><div><dt>للمراجعة</dt><dd>${p.rows.filter(r => r.review).length}</dd></div></dl>${p.skipped ? `<p class="hint">تُركت ${p.skipped} صفوف إجماليات أو بلا مبلغ.</p>` : ''}${p.org ? '' : '<p class="hint">الملف ليس بترتيب التطبيق. قارن الإجمالي أعلاه بملفك قبل الاستيراد، فقد تتكرر بنود بين الأوراق.</p>'}<label class="f"><span>إلى أي مشروع؟</span><select name="to">${hasName ? `<option value="${ex ? esc(ex.id) : 'new'}">${esc(nm)}${ex ? ' (تحديث الموجود)' : ' (مشروع جديد)'}</option>` : ''}${cur && cur.id !== ex?.id ? `<option value="${esc(cur.id)}">${esc(bookName(cur.data))} (المشروع الحالي)</option>` : ''}${!hasName ? '<option value="new">مشروع جديد</option>' : ''}</select></label>${ex || cur ? `<label class="f"><span>العمليات الموجودة من قبل</span><select name="mode"><option value="keep">احتفظ بتعديلاتي وأكمل الناقص فقط</option><option value="over">استبدلها بما في الملف</option></select></label>` : ''}${hasName ? '' : `${fld('name', 'اسم المشروع الجديد')}<p class="hint">بعد الاستيراد حدد نوع المشروع والعمل المطلوب.</p>`}`, async fd => {
      let id = fd.to; const L = []; if (id === 'new') { const d = hasName ? p.book : { name: fd.name.trim() }; if (!hasName && !d.name) return 'اكتب اسم المشروع.'; if (books().length >= limitOf()) return `باقتك تسمح بعدد ${limitOf()} من المشروعات. اختر مشروعًا موجودًا أو انتقل إلى باقة أكبر.`; id = uid(); L.push({ id, type: 'book', book: '', data: { created: today(), ...d } }); }
      const own = k => { if (!k) return k; const c = recs.get(k); return !c || c.book === id ? k : id + ':' + k; };
      p.rows.forEach(({ id: rid, ...d }) => { const u = rid && recs.get(rid)?.book === id ? rid : rid ? id + ':' + rid : uid(); d.deal = own(d.deal); d.due = own(d.due); const o = recs.get(u); if (o && fd.mode === 'keep') { if (o.deleted) return; const add = Object.fromEntries(Object.entries(d).filter(([k, v]) => k !== 'review' && v !== '' && v != null && (o.data[k] === '' || o.data[k] == null) && ['src', 'node', 'pkey', 'pay', 'ok'].includes(k))); if (Object.keys(add).length) L.push({ ...o, data: { ...o.data, ...add } }); return; } L.push({ id: u, type: 'entry', book: id, data: d }); });
      const bo = recs.get(id); if (bo && ex && id === ex.id) { const miss = Object.fromEntries(Object.entries(p.book).filter(([k, v]) => v && !bo.data[k])); if (Object.keys(miss).length) L.push({ ...bo, data: { ...bo.data, ...miss } }); }
      p.deals.forEach(({ id: k, ...d }) => L.push({ id: own(k), type: 'deal', book: id, data: d })); p.dues.forEach(({ id: k, ...d }) => L.push({ id: own(k), type: 'due', book: id, data: { ...d, deal: own(d.deal) } }));
      p.snaps.forEach(({ id: k, ...d }) => { const u = own(k); if (recs.get(u) && fd.mode === 'keep') return; L.push({ id: u, type: 'snap', book: id, data: { ...d, base: own(d.base) } }); });
      p.nodes.forEach(d => L.push({ id: 'node:' + d.stage + '|' + d.path, type: 'node', book: '', data: d })); p.prices.forEach(d => { const c = prices()[d.key]; if (!c || (d.date || '') >= (c.date || '')) L.push({ id: priceId(d.key), type: 'price', book: '', data: d }); });
      await save(L); S.book = id; S.page = 'home'; S.f = {}; toast(`تم استيراد ${fmt(p.rows.length)} عملية`);
    }, 'استيراد');
  }; i.click();
}

/* ---------- الأحداث ---------- */
const ACT = {
  add: () => S.book && entrySheet(), edit: id => { const r = recs.get(id); r && entrySheet({ ...r.data, id }); }, newbook: () => bookSheet(), editbook: () => bookSheet(book()), rename: () => { const b = book(); sheet('اسم المشروع', `${fld('name', 'الاسم الذي تريده', b.data.name, `maxlength="80" placeholder="${esc(autoName(b.data))}"`)}<p class="hint">اتركه فارغًا ليظهر الاسم المستمد من البيانات: ${esc(autoName(b.data))}</p>`, f => { put('book', '', { ...b.data, name: f.name.trim() }, b.id); toast('حُفظ الاسم'); }); }, import: importFile, export: exportBook, template, sync,
  more: () => { S.n += 200; render(); }, clear: () => { S.f = {}; render(); }, review: () => { S.dec = {}; go('decide'); }, decall: () => { flagged().forEach(x => { const o = decOpts(x), i = o.findIndex(k => k.rec); if (i >= 0 && S.dec[x.id] == null) S.dec[x.id] = i; }); render(); },
  avg: () => { S.adj = null; go('avg'); }, adjrec: () => { adjList().forEach(a => { if (a.rec != null && !S.adj[a.k]) { const q = AOPT[a.sec][a.rec]; S.adj[a.k] = { to: q[0], p: q[1] }; } }); render(); },
  adjsave: () => { const r = book(), old = r; save({ ...r, data: { ...r.data, split: S.adj } }); S.adj = null; render(); toast('حُفظ ضبط المتوسط', () => { save(old); S.adj = null; render(); }); },
  decgo: () => { const L = flagged().filter(x => S.dec[x.id] != null); if (!L.length) return toast('اختر قرارًا لعملية واحدة على الأقل'); const old = L.map(x => recs.get(x.id)); save(L.map(x => { const o = decOpts(x)[S.dec[x.id]], q = recs.get(x.id), { fix, ...d } = q.data; return o.del ? { ...q, deleted: true } : { ...q, data: { ...d, ...(o.set || {}), review: '' } }; })); S.dec = {}; render(); toast(`نُفذ ${L.length} من القرارات`, () => { save(old); render(); }); }, print: () => window.print(),
  deal: id => dealSheet(id && recs.get(id)), paydeal: id => { const d = recs.get(id).data; entrySheet({}, { item: d.title + ' - دفعة', party: d.party, stage: d.stage, kind: isCap(d.stage) ? 'رسوم' : 'مصنعيات', deal: id, node: d.stage === 'الأرض' ? 'ثمن الأرض > قسط أرض' : isCap(d.stage) ? 'ثمن الوحدة > قسط وحدة' : '' }); },
  paydue: id => { const u = recs.get(id), d = recs.get(u.data.deal)?.data || {}, st = d.stage || pj().stages.find(isCap) || pj().stages[0], dn = /المقدم/.test(u.data.title); entrySheet({}, { item: u.data.title, party: d.party, stage: st, kind: isCap(st) ? 'رسوم' : 'مصنعيات', amount: u.data.amount - duePaid(u), node: st === 'الأرض' ? (dn ? 'ثمن الأرض > القسط الأول (المقدم)' : 'ثمن الأرض > قسط أرض') : isCap(st) ? (dn ? 'ثمن الوحدة > مقدم أو جدية حجز' : 'ثمن الوحدة > قسط وحدة') : '', deal: u.data.deal, due: id }); },
  addnode: id => { const [stage, node] = id.split('|'); const t = node.split(' > ').pop(); entrySheet({}, { stage, node, party: ['الأرض', 'التراخيص والرسوم'].includes(stage) && !/بائع|سمسار|محام|نقابة|الضرائب|مواصلات|إكرام|بنك|الطيران|الحماية|الآثار|صحة توقيع/.test(node) ? book().data.authName || '' : '', item: t || '', kind: ['الأرض', 'التراخيص والرسوم', 'المرافق والعدادات'].includes(stage) ? 'رسوم' : /مصنعي|أتعاب|أجرة|رسومات|حفر/.test(t) || stage === 'التصميم والتجهيز' ? 'مصنعيات' : 'خامات' }); },
  newnode: id => { const [stage, p] = id.split('|'); sheet('بند فرعي جديد', `<p class="hint">تحت: ${esc([stage, p].filter(Boolean).join(' > '))}</p>${fld('t', 'اسم البند', '', 'required')}`, f => { const t = f.t.replace(/[>|]/g, ' ').trim(); if (!t) return 'اكتب اسم البند.'; const path = p ? p + ' > ' + t : t; put('node', '', { stage, path }, 'node:' + stage + '|' + path); (S.topen ??= new Set()).add(stage + '|' + p).add(stage + '|'); }); },
  topen: () => { S.topen = new Set(); visTree().forEach(n => { const w = k => { S.topen.add(n.t + '|' + k.p); k.c.forEach(w); }; w(n); }); render(); }, tclose: () => { S.topen = new Set(); render(); },
  delrec: id => { del(recs.get(id)); render(); },
  rnew: () => { const old = rpLoad(); rpNew(); go('reprice'); if (old && Object.keys(old.R).length) toast('بدأت تسعيرًا جديدًا', () => { S.rp = old; rpStore(); render(); }); },
  rfrom: id => { rpNew({ base: id }); go('reprice'); }, rview: id => { S.rv = id; go('rview'); },
  redit: id => { const x = recs.get(id).data; if (!x.lines) return toast('هذا تقييم قديم محفوظ كإجمالي فقط'); rpNew({ id, name: x.name, date: x.date, base: recs.get(x.base) && !recs.get(x.base).deleted ? x.base : '', land: x.land || null }); const M = new Map(x.lines.map(l => [[l.s, l.g, l.i, l.u].join(J), l])); rItems().forEach(o => { const l = M.get(o.key); if (l) rSet(o, l.n + o.p - l.p); }); rpStore(); go('reprice'); },
  rdel: id => { del(recs.get(id)); go('val'); },
  rtog: id => { const o = S.rp.open; o.has(id) ? o.delete(id) : o.add(id); render(); $(`[data-act=rtog][data-id="${CSS.escape(id)}"]`)?.focus({ preventScroll: true }); },
  rsug: id => { const L = rOf(id); rApply(L, o => rSug(o).v, L.length > 1 && `طُبق المقترح على ${bnd(L.length).replace('ان', 'ين')}`); }, rreset: id => rApply(rOf(id), rBase, 'أُلغيت التعديلات'),
  rall: () => { const v = rPct($('#rall').value); if (v != null) rApply(rItems(), o => rBase(o) * (1 + v / 100), `طُبقت ${sgn(v)} على كل البنود`); },
  rselp: () => { const v = rPct($('#rselp').value), L = rItems().filter(o => S.rp.sel.has(o.key)); if (v != null) rApply(L, o => rBase(o) * (1 + v / 100), `طُبقت ${sgn(v)} على ${bnd(L.length).replace('ان', 'ين')}`); },
  rsels: () => { const L = rItems().filter(o => S.rp.sel.has(o.key)); rApply(L, o => rSug(o).v, `طُبق المقترح على ${bnd(L.length).replace('ان', 'ين')}`); }, rselr: () => rApply(rItems().filter(o => S.rp.sel.has(o.key)), rBase, 'أُلغيت التعديلات'), rselx: () => { S.rp.sel.clear(); rPatch(); },
  rsave: () => { const R = S.rp, T = rTot(); let name = R.name || rName(R.date); if (!name.includes(dm(R.date))) name += ' - ' + dm(R.date); const r = put('snap', S.book, { name, date: R.date, base: R.base, land: R.land, landNow: T.landNow && Math.round(T.landNow), avg: rAvg() && Math.round(rAvg()), paid: r2(T.paid), now: r2(T.now), lines: rItems().map(o => ({ s: o.s, g: o.g, i: o.i, u: o.u, q: o.q, p: o.p, n: rNow(o) })) }, R.id || undefined); rpDrop(); S.rv = r.id; go('rview'); toast('حُفظ التسعير'); },
  rxls: id => { const x = recs.get(id).data, L = x.lines || []; wbOut([['التسعير', [['المرحلة', 'بند العمل', 'البند', 'الوحدة', 'الكمية', 'المدفوع', 'التسعير', 'نسبة التغير %'], ...L.map(l => [l.s, l.g, l.i, l.u, safeCell(l.q), l.p, l.n, r2(pctOf(l.n, l.p))]), ['الإجمالي', '', '', '', '', x.paid, x.now, r2(pctOf(x.now, x.paid))]], [22, 30, 40, 10, 10, 14, 14, 14]]], `${x.name || rName(x.date)} - ${bookName(book().data)}`); },
  newprice: () => sheet('خامة أو مصنعية جديدة', `${fld('n', 'الاسم', '', 'placeholder="مثل: سيراميك أرضيات"')}<div class="f2">${fld('u', 'الوحدة', '', 'list="dlu"')}${fld('p', 'سعر اليوم', '', 'inputmode="decimal"')}</div><datalist id="dlu">${UNITS.map(u => `<option value="${u}">`).join('')}</datalist><p class="hint">بعد الإضافة اخترها في «الخامة في مقترحات التسعير» داخل العمليات المناسبة.</p>`, f => { const p = num(f.p); if (!f.n.trim() || !(p > 0)) return 'اكتب الاسم والسعر.'; const key = f.n.trim() + ' | ' + (f.u.trim() || 'عدد'); put('price', '', { key, price: p, date: today(), source: 'إدخال يدوي' }, priceId(key)); }),
  xrep: () => { const R = repRows(); wbOut([['التقرير', S.rep === 'mat' ? [['الخامة أو المصنعية', 'الكمية', 'أقل سعر', 'أعلى سعر', 'سعر اليوم', 'المدفوع'], ...R.map(r => [r.k, r.q, r.min, r.max, safeCell(prices()[r.k]?.price), r.v])] : [['البيان', 'العمليات', 'المبلغ'], ...R.map(r => [r.k, r.n, r.v]), ['الإجمالي', sum(R, r => r.n), sum(R, r => r.v)]], S.rep === 'mat' ? null : [36, 12, 16]]], `تقرير - ${bookName(book().data)} - ${today()}`); },
  check: () => go('check'), chkok: id => { const x = recs.get(id); save({ ...x, data: { ...x.data, ok: today(), review: '' } }); const c = S.chk; if (c.m === 'all') { c.i++; } c.id = null; render(); }, chkmv: d => { S.chk.i += +d; S.chk.id = null; render(); },
  copyref: async id => { const t = srcRef(recs.get(id).data.src); try { await navigator.clipboard.writeText(t); } catch (e) { const a = document.createElement('textarea'); a.value = t; document.body.append(a); a.select(); document.execCommand('copy'); a.remove(); } toast('نُسخ الموضع: الصقه في Ctrl+G داخل Excel'); },
  delbook: () => { const b = book(), n = entries().length; if (prompt(`سيُحذف المشروع «${bookName(b.data)}» و${n} عملية. صدّر نسخة أولًا. للتأكيد اكتب: ${b.data.plot || 'حذف'}`) !== (b.data.plot || 'حذف')) return; save([b, ...[...recs.values()].filter(r => r.book === b.id && !r.deleted)].map(r => ({ ...r, deleted: true }))); S.book = null; S.page = 'books'; render(); },
  login: () => login(), logout: async () => { await sync(); if ([...recs.values()].some(r => r.dirty) && !confirm('بعض التعديلات لم تصل إلى حسابك بعد. الخروج الآن؟ ستبقى محفوظة على هذا الجهاز.')) return; await sb.auth.signOut(); location.reload(); }
};
addEventListener('error', e => { if (/LOCKED/.test(e.message)) e.preventDefault(); });
addEventListener('unhandledrejection', e => { if (e.reason?.message === 'LOCKED') e.preventDefault(); });
document.addEventListener('click', e => {
  const t = e.target.closest('[data-go],[data-act],[data-open],[data-filter]'); if (!t) return; const d = t.dataset;
  if (d.open) { S.book = d.open; S.f = {}; go('home'); } else if (d.filter) { S.f = { [d.filter]: d.v }; go('list'); } else if (d.go) { if (d.go === 'list' && S.page !== 'list') S.f = {}; go(d.go); } else ACT[d.act]?.(d.id);
});
let qT; document.addEventListener('input', e => { if (['q', 'tq', 'rq'].includes(e.target.id)) { const id = e.target.id; clearTimeout(qT); qT = setTimeout(() => { id === 'q' ? S.f.q = e.target.value : id === 'rq' ? S.rp.q = e.target.value : S.tq = e.target.value; const p = e.target.selectionStart; render(); const q = $('#' + id); q.focus(); try { q.setSelectionRange(p, p); } catch (x) {} }, 250); } });
document.addEventListener('change', e => {
  const t = e.target, d = t.dataset;
  if (d.rp) return rpChange(t);
  if (d.adj) { const a = adjList().find(k => k.k === d.adj), q = AOPT[a.sec][+t.value]; S.adj[d.adj] = { to: q[0], p: q[1] }; render(); $(`[data-adj="${CSS.escape(d.adj)}"][value="${t.value}"]`)?.focus({ preventScroll: true }); }
  else if (d.adjp) { const p = num(t.value.replace('%', '')); if (p == null || p < 0 || p > 100) { toast('اكتب نسبة من 0 إلى 100'); return render(); } S.adj[d.adjp] = p ? { to: 'f', p } : { to: 'b', p: 0 }; render(); }
  else if (t.id === 'adjadd') { if (t.value) { const r = book(); save({ ...r, data: { ...r.data, adjAdd: [...(r.data.adjAdd || []), t.value] } }); render(); } }
  else if (d.dec) { S.dec[d.dec] = +t.value; render(); $(`[data-dec="${CSS.escape(d.dec)}"][value="${t.value}"]`)?.focus({ preventScroll: true }); } else if (d.chk) { S.chk[d.chk] = t.value; S.chk.id = null; S.chk.i = 0; render(); } else if (t.id === 'gorow') { const n = num(t.value), sh = S.chk.sh || srcParts(recs.get(S.chk.id)?.data.src)?.sheet; const m = entries().find(e => { const p = srcParts(e.src); return p && p.row === n && (!sh || p.sheet === sh); }); if (m) { S.chk.m = 'all'; S.chk.id = m.id; render(); } else toast('لا توجد عملية على هذا الصف. قد يكون صف عنوان أو إجمالي.'); } else if (t.id === 'allauth') { S.allAuth = t.checked; render(); } else if (d.f) { S.f[d.f] = t.type === 'checkbox' ? t.checked : t.value; S.n = 80; render(); } else if (d.d) { S[d.d] = t.value; render(); } else if (t.id === 'rep') { S.rep = t.value; render(); }
  else if (d.price) { const p = num(t.value); if (!(p > 0)) { toast('اكتب سعرًا صحيحًا'); return render(); } put('price', '', { key: d.price, price: p, date: today(), source: 'إدخال يدوي' }, priceId(d.price)); render(); }
  else if (d.cpi) { const p = num(t.value); if (p == null || p < -50 || p > 500) { toast('اكتب نسبة صحيحة'); return render(); } put('cpi', '', { ...(recs.get('cpi')?.data || {}), [d.cpi]: p }, 'cpi'); render(); }
});
document.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.matches('#rall,#rselp')) return ACT[e.target.id](); if (e.key === 'Enter' && e.target.dataset.rp && e.target.tagName === 'INPUT') return e.target.blur(); const d = $('.sheet'); if (!d) return; if (e.key === 'Escape') closeSheet(); if (e.key === 'Tab') { const f = $$('button,input,select,summary', d).filter(x => x.offsetParent); if (e.shiftKey && document.activeElement === f[0]) { e.preventDefault(); f.at(-1).focus(); } else if (!e.shiftKey && document.activeElement === f.at(-1)) { e.preventDefault(); f[0].focus(); } } });
addEventListener('popstate', e => { if ($('.sheet')) { closeSheet(); history.pushState({ p: S.page }, ''); return; } S.page = e.state?.p || 'home'; render(); });

/* ---------- البداية ---------- */
const login = async () => { const { error } = await sb.auth.signInWithOAuth({ provider: 'google', options: { redirectTo: location.origin + location.pathname, queryParams: { prompt: 'select_account' } } }); if (error) toast('تعذّر فتح تسجيل الدخول: ' + error.message); };
function welcome() {
  $('#app').innerHTML = `<div class="welcome"><div class="wl"><span class="mk">${MARK}</span><h1>${APP}</h1><p>حسابات البناء والتشطيب والتجهيز: كل جنيه في مشروعك، من أول يوم إلى آخر مفتاح.</p><button class="gbtn" id="g"><svg viewBox="0 0 48 48" aria-hidden="true"><path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.7 29.2 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 13 4 4 13 4 24s9 20 20 20 20-9 20-20c0-1.3-.1-2.4-.4-3.5z"/><path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.7 15.1 19 12 24 12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 16.3 4 9.7 8.3 6.3 14.7z"/><path fill="#4CAF50" d="M24 44c5.2 0 9.9-2 13.4-5.2l-6.2-5.2C29.2 35.1 26.7 36 24 36c-5.2 0-9.6-3.3-11.3-7.9l-6.5 5C9.5 39.6 16.2 44 24 44z"/><path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.2-2.2 4.2-4.1 5.6l6.2 5.2C37 39.2 44 34 44 24c0-1.3-.1-2.4-.4-3.5z"/></svg>الدخول بحساب Google</button><p class="tr">جرّبه 30 يومًا مجانًا، دون بطاقة دفع.</p></div>${foot()}</div>`;
  $('#g').onclick = login; sb.from('bld_pricing').select('trial_days,year_price,currency').maybeSingle().then(({ data: d }) => { if (d && $('.tr')) $('.tr').textContent = `جرّبه ${d.trial_days} يومًا مجانًا${d.year_price != null ? `، ثم ${fmt(d.year_price)} ${d.currency} في السنة` : ''}.`; }, () => {});
}
function begin() { let s = {}; try { s = JSON.parse(localStorage.getItem('bld') || '{}'); } catch (e) {} const bs = books(); S.book = bs.some(b => b.id === s.book) ? s.book : bs.length === 1 ? bs[0].id : null; S.page = S.book ? 'home' : 'books'; history.replaceState({ p: S.page }, ''); render(); }
(async () => {
  if (CLOUD) {
    sb = createClient(SB_URL, SB_KEY); const { data } = await sb.auth.getSession(); user = data.session?.user || null; if (location.search.includes('code=') || location.hash.includes('access_token')) history.replaceState({}, '', location.pathname);
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
    if (!user) return welcome(); const sp = loadSub(); await loadLocal('bld-' + user.id); begin(); await sp; if (!$('.sheet')) render(); await sync(); if (!S.book) begin(); setInterval(() => document.visibilityState === 'visible' && sync(), 60000); setInterval(() => document.visibilityState === 'visible' && loadSub(), 36e5); addEventListener('online', sync); document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && sync());
  } else { await loadLocal('bld-local'); begin(); }
})();
