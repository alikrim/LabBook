import { readTable, guessNameColumn, cleanNames, buildXlsx } from './xlsx.js';
import { gate } from './lock.js';
gate('دفتر المختبر', '#00695c');

/* =========================================================
   دفتر المختبر — نسخة الويب (آيفون/أندرويد/حاسوب)
   البيانات بنفس صيغة نسخة الأندرويد، محفوظة على الجهاز فقط
   ========================================================= */

const app = document.getElementById('app');
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const FINAL_EXAM = 'درجة الامتحان النهائي';

/* ---------- التخزين ---------- */
const KEY = 'labbook';
let S = { university: '', college: '', department: '', studyType: 'الدراسة الصباحية', teacher: '', template: [] };
let groups = [];

function load() {
  try {
    const root = JSON.parse(localStorage.getItem(KEY) || 'null');
    if (root) { Object.assign(S, root.settings || {}); groups = root.groups || []; }
  } catch (e) { console.error(e); }
  S.template = S.template || [];
  groups.forEach(normalize);
}
function normalize(g) {
  g.fields = g.fields || []; g.students = g.students || []; g.sessions = g.sessions || []; g.grades = g.grades || {};
  g.fields.forEach(f => { f.parts = f.parts || []; f.best = f.best || 0; f.mode = f.mode || 'direct'; });
  ['subject', 'year', 'semester', 'level', 'section', 'college', 'department'].forEach(k => g[k] = g[k] || '');
}
function save() {
  try { localStorage.setItem(KEY, JSON.stringify({ settings: { ...S, finalAdded: true }, groups })); }
  catch (e) { toast('تعذّر الحفظ! قد تكون مساحة التخزين ممتلئة'); }
}
navigator.storage?.persist?.();

/* ---------- النموذج ---------- */
const builtInFields = () => [
  { id: uid(), name: 'الحضور', max: 3, mode: 'attendance', best: 0, parts: [] },
  { id: uid(), name: 'الكوز الأول', max: 3, mode: 'direct', best: 0, parts: [] },
  { id: uid(), name: 'الكوز الثاني', max: 3, mode: 'direct', best: 0, parts: [] },
  { id: uid(), name: 'الكوز الثالث', max: 3, mode: 'direct', best: 0, parts: [] },
  { id: uid(), name: 'التقارير', max: 3, mode: 'checks', best: 0, parts: Array.from({ length: 15 }, (_, i) => ({ id: uid(), name: 'أسبوع ' + (i + 1), max: 1 })) },
  { id: uid(), name: 'النشاط', max: 3, mode: 'direct', best: 0, parts: [] },
  { id: uid(), name: FINAL_EXAM, max: 10, mode: 'direct', best: 0, parts: [] },
];
const copyField = f => ({ id: uid(), name: f.name, max: f.max, mode: f.mode, best: f.best || 0, parts: f.parts.map(p => ({ id: uid(), name: p.name, max: p.max })) });
const defaultFields = () => S.template.length ? S.template.map(copyField) : builtInFields();

const collegeName = g => g.college || S.college;
const departmentName = g => g.department || S.department;
const gTitle = g => [g.subject, g.level && 'المرحلة ' + g.level, g.section && 'شعبة ' + g.section].filter(Boolean).join(' — ');
const graded = f => !(f.mode === 'checks' && f.max <= 0);
const gr = (g, key, sid) => g.grades[key]?.[sid];
const checksCount = (g, f, sid) => f.parts.filter(p => gr(g, p.id, sid) === 1).length;

function attendanceScore(g, sid, max) {
  const counted = g.sessions.filter(s => s.att[sid] !== 'E');
  if (!counted.length) return null;
  const got = counted.reduce((a, s) => a + ({ P: 1, L: 0.5 }[s.att[sid] ?? 'P'] ?? 0), 0);
  return max * got / counted.length;
}
function fieldScore(g, f, sid) {
  switch (f.mode) {
    case 'attendance': return attendanceScore(g, sid, f.max);
    case 'checks': return !f.parts.length || f.max <= 0 ? null : f.max * checksCount(g, f, sid) / f.parts.length;
    case 'parts': {
      if (!f.parts.length || f.parts.every(p => gr(g, p.id, sid) == null)) return null;
      const all = f.parts.map(p => [gr(g, p.id, sid) ?? 0, p.max]);
      const used = f.best >= 1 && f.best < all.length ? [...all].sort((a, b) => b[0] / b[1] - a[0] / a[1]).slice(0, f.best) : all;
      return f.max * used.reduce((a, x) => a + x[0], 0) / Math.max(0.0001, used.reduce((a, x) => a + x[1], 0));
    }
    default: return gr(g, f.id, sid) ?? null;
  }
}
const total = (g, sid) => g.fields.reduce((a, f) => a + (fieldScore(g, f, sid) ?? 0), 0);
const totalMax = g => g.fields.reduce((a, f) => a + f.max, 0);
function fmt(d) { const r = Math.round(d * 100) / 100; return String(r); }
const round2 = d => d == null ? null : Math.round(d * 100) / 100;

function countedParts(g, f, sid) {
  const vals = f.parts.map(p => gr(g, p.id, sid));
  if (f.best >= 1 && f.best < f.parts.length)
    return new Set(f.parts.map((_, i) => i).sort((a, b) => (vals[b] ?? 0) / f.parts[b].max - (vals[a] ?? 0) / f.parts[a].max).slice(0, f.best));
  return new Set(f.parts.map((_, i) => i));
}

/* ---------- أدوات الواجهة ---------- */
function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style') el.style.cssText = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'html') el.innerHTML = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of kids.flat()) if (c != null && c !== false) el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  return el;
}
function toast(msg, ms = 2400) {
  const t = document.getElementById('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toast.h); toast.h = setTimeout(() => t.classList.add('hidden'), ms);
}

/** نافذة: buttons = [[نص, دالة (ترجع false لإبقاء النافذة), 'danger'?], ...] */
function dialog({ title, message, body, items, buttons = [] }) {
  const close = () => wrap.remove();
  const box = h('div', { class: 'box2' },
    title && h('h2', {}, title),
    message && h('div', { class: 'msg' }, message),
    body && h('div', { class: 'body' }, body),
    items && h('div', { class: 'items' }, items.map(([label, fn]) => h('button', { onclick: () => { close(); fn(); } }, label))),
    buttons.length && h('div', { class: 'btns' }, buttons.map(([label, fn, cls]) =>
      h('button', { class: cls || '', onclick: () => { if (fn?.() !== false) close(); } }, label))));
  const wrap = h('div', { class: 'dlg', onclick: e => { if (e.target === wrap) close(); } }, box);
  document.body.append(wrap);
  return { close, box };
}
const menu = (title, items) => dialog({ title, items, buttons: [['إلغاء']] });
const confirmDlg = (title, message, okText, fn, danger = true) =>
  dialog({ title, message, buttons: [[okText, fn, danger ? 'danger' : ''], ['إلغاء']] });
function field(label, value = '', attrs = {}) {
  const inp = h(attrs.multi ? 'textarea' : 'input', { ...attrs, multi: null, value: attrs.multi ? null : value });
  if (attrs.multi) inp.value = value;
  return { el: h('label', { class: 'fld' }, h('span', {}, label), inp), inp, get v() { return inp.value.trim(); } };
}
const numField = (label, v) => field(label, v == null ? '' : fmt(v), { inputmode: 'decimal', type: 'text' });

function longPress(el, onLong, onClick) {
  let t = null, fired = false, x = 0, y = 0;
  const start = (cx, cy) => { fired = false; x = cx; y = cy; clearTimeout(t); t = setTimeout(() => { fired = true; navigator.vibrate?.(30); onLong(); }, 500); };
  const move = (cx, cy) => { if (Math.abs(cx - x) > 10 || Math.abs(cy - y) > 10) clearTimeout(t); };
  el.addEventListener('touchstart', e => start(e.touches[0].clientX, e.touches[0].clientY), { passive: true });
  el.addEventListener('touchmove', e => move(e.touches[0].clientX, e.touches[0].clientY), { passive: true });
  el.addEventListener('touchend', () => clearTimeout(t));
  el.addEventListener('mousedown', e => start(e.clientX, e.clientY));
  el.addEventListener('mousemove', e => move(e.clientX, e.clientY));
  el.addEventListener('mouseup', () => clearTimeout(t));
  el.addEventListener('contextmenu', e => e.preventDefault());
  el.addEventListener('click', e => { if (fired) { fired = false; e.preventDefault(); return; } onClick?.(e); });
}

const arDate = d => { try { return new Date(d + 'T00:00:00').toLocaleDateString('ar-u-nu-latn', { weekday: 'long', day: 'numeric', month: 'numeric', year: 'numeric' }); } catch { return d; } };
const shortDate = d => { const p = d.split('-'); return p.length === 3 ? `${+p[2]}/${+p[1]}` : d; };
const today = () => { const n = new Date(); return `${n.getFullYear()}-${String(n.getMonth() + 1).padStart(2, '0')}-${String(n.getDate()).padStart(2, '0')}`; };

/* ---------- التنقل ---------- */
let route = { screen: 'home' };
function go(r, push = true) { route = r; if (push) history.pushState(r, ''); render(); window.scrollTo(0, 0); }
window.addEventListener('popstate', e => { route = e.state || { screen: 'home' }; render(); });
history.replaceState(route, '');
const back = () => history.back();

function render() {
  document.querySelectorAll('.dlg').forEach(d => d.remove());
  app.innerHTML = '';
  const g = groups.find(x => x.id === route.group);
  if (route.screen === 'group' && g) return renderGroup(g);
  if (route.screen === 'session' && g) return renderSession(g, g.sessions.find(s => s.id === route.session));
  if (route.screen === 'grades' && g) return renderGradeScreen(g);
  renderHome();
}

function topBar(title, buttons, extra = []) {
  return h('div', { class: 'top' },
    h('div', { class: 'bar' }, h('h1', {}, title), buttons.map(([icon, fn, label]) => h('button', { class: 'ib', 'aria-label': label || '', onclick: fn }, icon))),
    extra);
}
const fab = (text, fn) => h('button', { class: 'fab', onclick: fn }, h('b', {}, '+'), text);

/* =================== الشاشة الرئيسية =================== */
function renderHome() {
  const list = h('main');
  app.append(topBar('دفتر المختبر', [['⚙︎', settingsDlg, 'الإعدادات']]), list, fab('شعبة جديدة', () => editGroup(null)));
  if (!groups.length) { list.append(h('div', { class: 'empty' }, 'لا توجد شعب بعد.\nاضغط «شعبة جديدة» للبدء.')); return; }
  const byCollege = new Map();
  for (const g of groups) {
    const c = collegeName(g) || 'بدون كلية';
    if (!byCollege.has(c)) byCollege.set(c, new Map());
    const d = departmentName(g); const m = byCollege.get(c);
    if (!m.has(d)) m.set(d, []); m.get(d).push(g);
  }
  for (const [c, deps] of byCollege) {
    list.append(h('div', { class: 'sec' }, c));
    for (const [d, gs] of deps) {
      if (d) list.append(h('div', { class: 'sub' }, d));
      for (const g of gs) {
        const card = h('div', { class: 'card' },
          h('div', { class: 't' }, gTitle(g) || 'شعبة بلا اسم'),
          h('div', { class: 's' }, [g.students.length + ' طالب', g.year, g.semester].filter(Boolean).join(' · ')),
          h('button', { class: 'ib more', onclick: e => { e.stopPropagation(); groupMenu(g); } }, '⋮'));
        longPress(card, () => groupMenu(g), () => go({ screen: 'group', group: g.id, tab: 'students' }));
        list.append(card);
      }
    }
  }
}

function groupMenu(g) {
  menu(gTitle(g), [
    ['تعديل المعلومات', () => editGroup(g)],
    ['نسخ الشعبة (نفس الحقول، بدون طلاب)', () => {
      groups.push({ ...g, id: uid(), section: '', fields: g.fields.map(copyField), students: [], sessions: [], grades: {} });
      save(); render(); toast('نُسخت الشعبة بنفس الحقول');
    }],
    ['حذف', () => confirmDlg(`حذف «${gTitle(g)}»؟`, 'سيُحذف الطلاب وكل سجلات هذه الشعبة نهائياً.', 'حذف', () => {
      groups = groups.filter(x => x !== g); save(); render();
    })]
  ]);
}

function suggestField(label, value, options) {
  const id = 'dl' + Math.random().toString(36).slice(2);
  const f = field(label, value, { list: id });
  f.el.append(h('datalist', { id }, [...new Set(options.filter(Boolean))].map(o => h('option', { value: o }))));
  return f;
}

function editGroup(g) {
  const college = suggestField('الكلية', g ? collegeName(g) : S.college, groups.map(collegeName).concat(S.college));
  const dep = suggestField('القسم', g ? departmentName(g) : S.department, groups.map(departmentName).concat(S.department));
  const subject = field('المادة (مثل: الإلكترونيك)', g?.subject);
  const level = field('المرحلة / المستوى (مثل: الثاني)', g?.level);
  const section = field('الشعبة (مثل: A)', g?.section);
  const year = field('العام الدراسي (مثل: 2025 - 2026)', g?.year);
  const sem = field('الفصل الدراسي (مثل: الثاني)', g?.semester);
  dialog({
    title: g ? 'تعديل الشعبة' : 'شعبة جديدة',
    body: h('div', {}, college.el, dep.el, subject.el, level.el, section.el, year.el, sem.el),
    buttons: [['حفظ', () => {
      if (!g) {
        const ng = { id: uid(), subject: subject.v, year: year.v, semester: sem.v, level: level.v, section: section.v,
          college: college.v, department: dep.v, fields: defaultFields(), students: [], sessions: [], grades: {} };
        groups.push(ng); save(); go({ screen: 'group', group: ng.id, tab: 'students' });
      } else {
        Object.assign(g, { subject: subject.v, level: level.v, section: section.v, year: year.v, semester: sem.v, college: college.v, department: dep.v });
        save(); render();
      }
    }], ['إلغاء']]
  });
}

function settingsDlg() {
  const uni = field('الجامعة', S.university), col = field('الكلية', S.college), dep = field('القسم', S.department);
  const study = field('الدراسة (صباحية / مسائية)', S.studyType), teacher = field('اسم مدرس المادة', S.teacher);
  const backupBtns = h('div', {},
    h('button', { class: 'btn wide', onclick: backupExport }, '💾 حفظ نسخة احتياطية'),
    h('button', { class: 'btn wide', onclick: backupImport }, '📂 استعادة من نسخة احتياطية'),
    h('p', { class: 'hint' }, 'البيانات محفوظة داخل هذا الجهاز فقط. احفظ نسخة احتياطية بين فترة وأخرى، خصوصاً قبل تغيير الهاتف.'));
  dialog({
    title: 'الإعدادات',
    message: 'معلومات الرأس التي تظهر في ملفات Excel',
    body: h('div', {}, uni.el, col.el, dep.el, study.el, teacher.el, backupBtns),
    buttons: [['حفظ', () => {
      Object.assign(S, { university: uni.v, college: col.v, department: dep.v, studyType: study.v, teacher: teacher.v }); save(); render();
    }], ['إلغاء']]
  });
}

/* ---------- النسخ الاحتياطي ---------- */
function backupExport() {
  const name = `دفتر المختبر - نسخة ${today()}.json`;
  deliver(name, new TextEncoder().encode(JSON.stringify({ settings: S, groups })), 'application/json');
}
function backupImport() {
  pickFile('.json,application/json', async f => {
    try {
      const root = JSON.parse(await f.text());
      if (!Array.isArray(root.groups)) throw 0;
      confirmDlg('استعادة النسخة؟', `فيها ${root.groups.length} شعبة. ستحل محل كل البيانات الحالية في هذا الجهاز.`, 'استعادة', () => {
        S = { ...S, ...(root.settings || {}) }; groups = root.groups; groups.forEach(normalize); save(); go({ screen: 'home' }); toast('تمت الاستعادة');
      });
    } catch { toast('ليس ملف نسخة احتياطية صحيحاً'); }
  });
}

function pickFile(accept, fn) {
  const inp = h('input', { type: 'file', accept, style: 'display:none' });
  inp.onchange = () => { const f = inp.files[0]; inp.remove(); if (f) fn(f); };
  document.body.append(inp); inp.click();
}

/** حفظ أو مشاركة ملف (في الآيفون: مشاركة ← حفظ في الملفات) */
function deliver(name, bytes, type) {
  const file = new File([bytes], name, { type });
  const canShare = navigator.canShare && navigator.canShare({ files: [file] });
  const download = () => {
    const a = h('a', { href: URL.createObjectURL(file), download: name }); document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  };
  dialog({
    title: 'الملف جاهز ✓', message: name,
    buttons: [
      ...(canShare ? [['مشاركة / حفظ في الملفات', () => { navigator.share({ files: [file] }).catch(e => e.name !== 'AbortError' && toast('تعذّرت المشاركة، جرّب التنزيل')); }]] : []),
      ['تنزيل', download], ['إغلاق']
    ]
  });
}

/* =================== شاشة الشعبة =================== */
let selected = new Set();   // الطلاب المحددون للحذف

const fieldById = (g, id) => g.fields.find(f => f.id === id);
const movableField = (g, key) => { const f = fieldById(g, key); return f && f.mode !== 'attendance' ? f : null; };

function tabKeys(g) {
  // الحضور ثابت دائماً بعد الطلاب مباشرة
  const att = g.fields.filter(f => f.mode === 'attendance');
  if (att.length && g.fields.slice(0, att.length).some((f, i) => f !== att[i])) {
    g.fields = [...att, ...g.fields.filter(f => f.mode !== 'attendance')]; save();
  }
  const fieldKeys = [...new Set(g.fields.map(f => f.mode === 'attendance' ? 'attendance' : f.id))];
  const hasAtt = fieldKeys.includes('attendance');
  const sumKeys = [...new Set([...(hasAtt ? [] : ['attlog']),
    ...g.fields.filter(f => ['attendance', 'checks', 'parts'].includes(f.mode)).map(f => f.mode === 'attendance' ? 'attlog' : 'sum:' + f.id)])];
  return ['students', ...(hasAtt ? [] : ['attendance']), ...fieldKeys, ...sumKeys, 'summary'];
}
function tabName(g, k) {
  if (k === 'students') return 'الطلاب'; if (k === 'attendance') return 'الحضور'; if (k === 'summary') return 'الملخص';
  if (k === 'attlog') return 'ملخص الحضور';
  if (k.startsWith('sum:')) return 'ملخص ' + (fieldById(g, k.slice(4))?.name || '');
  return fieldById(g, k)?.name || '';
}

function renderGroup(g) {
  const keys = tabKeys(g);
  if (!keys.includes(route.tab)) route.tab = 'students';
  const cur = route.tab;
  const tabs = h('div', { class: 'tabs' });
  keys.forEach((k, i) => {
    const t = h('button', { class: 'tab' + (k === cur ? ' on' : ''), 'data-key': k }, tabName(g, k));
    const mf = movableField(g, k);
    if (mf) setupTabDrag(g, t, tabs, mf);
    else if (k === 'attendance') { const af = g.fields.find(f => f.mode === 'attendance'); longPress(t, () => af && fieldMenu(g, af), () => switchTab(k)); }
    else t.onclick = () => switchTab(k);
    tabs.append(t);
  });
  const info = h('div', { class: 'info' }, `${g.students.length} طالب · ${g.sessions.length} جلسة · المجموع من ${fmt(totalMax(g))}`);
  const list = h('main');
  app.append(topBar(gTitle(g) || 'الشعبة', [
    ['⬇', () => exportMenu(g), 'تصدير'], ['＋', () => editField(g, null), 'حقل جديد'], ['⇅', () => sortStudents(g), 'ترتيب'], ['→', back, 'رجوع']
  ], [info, tabs]), list);
  setTimeout(() => tabs.querySelector('.on')?.scrollIntoView({ inline: 'center', block: 'nearest' }), 0);

  const f = fieldById(g, cur);
  if (cur === 'students') renderStudents(g, list);
  else if (cur === 'attendance') renderAttendance(g, list);
  else if (cur === 'summary') renderSummary(g, list);
  else if (cur === 'attlog') renderAttLog(g, list);
  else if (cur.startsWith('sum:')) { const sf = fieldById(g, cur.slice(4)); sf && renderFieldSummary(g, sf, list); }
  else if (f) renderField(g, f, list);

  if (!cur.startsWith('sum:')) {
    const [text, fn] = cur === 'students' ? ['إضافة طلاب', () => addMenu(g)]
      : cur === 'attendance' || cur === 'attlog' ? ['جلسة جديدة', () => newSession(g)]
      : cur === 'summary' ? ['حقل جديد', () => editField(g, null)]
      : f?.mode === 'parts' ? ['امتحان جديد', () => editPart(g, f, null)]
      : f?.mode === 'checks' ? ['عدد الأسابيع', () => setWeeks(g, f)]
      : ['إدخال الدرجات', () => openGrades(g, f.id, f.name, f.max)];
    app.append(fab(text, fn));
  }
  setupSwipe(g, list, keys);
}

function switchTab(k) { route = { ...route, tab: k }; history.replaceState(route, ''); render(); }
function rerender() { const y = window.scrollY; render(); window.scrollTo(0, y); }

/** السحب يميناً/يساراً على المحتوى للانتقال بين التبويبات */
function setupSwipe(g, el, keys) {
  let sx = 0, sy = 0, st = 0, ok = false;
  el.addEventListener('touchstart', e => {
    const t = e.touches[0]; sx = t.clientX; sy = t.clientY; st = Date.now();
    ok = !e.target.closest('.hscroll,.boxes') || !canScrollX(e.target.closest('.hscroll,.boxes'));
  }, { passive: true });
  el.addEventListener('touchend', e => {
    if (!ok || document.querySelector('.dlg')) return;
    const t = e.changedTouches[0], dx = t.clientX - sx, dy = t.clientY - sy;
    if (Math.abs(dx) < 80 || Math.abs(dx) < Math.abs(dy) * 1.5 || Date.now() - st > 600) return;
    const i = keys.indexOf(route.tab) + (dx < 0 ? 1 : -1);
    if (i >= 0 && i < keys.length) switchTab(keys[i]);
  });
}
const canScrollX = el => el && el.scrollWidth > el.clientWidth + 2;

/**
 * تبويب حقل: ضغطة = فتحه، ضغط مطوّل ثم رفع = القائمة،
 * ضغط مطوّل ثم سحب = تغيير مكانه (تنزاح التبويبات الأخرى، ويتمرر الشريط عند الحافة)
 */
function setupTabDrag(g, t, bar, f) {
  let timer = null, dragging = false, fired = false, downX = 0, lastX = 0, scroll0 = 0, from = -1, target = -1;
  let tabsEls = [], centers = [], lefts = [], movable = [], edgeTimer = null;
  const keyOf = el => el.dataset.key;

  function begin() {
    dragging = true; fired = true; navigator.vibrate?.(30);
    tabsEls = [...bar.children]; from = tabsEls.indexOf(t); target = from;
    movable = tabsEls.map((el, i) => movableField(g, keyOf(el)) ? i : -1).filter(i => i >= 0);
    const r = tabsEls.map(el => el.getBoundingClientRect());
    centers = r.map(x => x.left + x.width / 2); lefts = r.map(x => x.left);
    scroll0 = bar.scrollLeft; lastX = downX;
    t.classList.add('drag'); tabsEls.forEach(el => el !== t && el.classList.add('anim'));
    edgeTimer = setInterval(() => {
      const br = bar.getBoundingClientRect(), edge = 50, step = 12;
      const d = lastX < br.left + edge ? -step : lastX > br.right - edge ? step : 0;
      if (d) { const b = bar.scrollLeft; bar.scrollLeft += d; if (bar.scrollLeft !== b) apply(); }
    }, 16);
  }
  function apply() {
    const dx = (lastX - downX) + (bar.scrollLeft - scroll0);
    t.style.transform = `translateX(${dx}px) scale(1.1)`;
    const cx = centers[from] + dx;
    target = movable.reduce((b, i) => Math.abs(centers[i] - cx) < Math.abs(centers[b] - cx) ? i : b, from);
    const w = t.offsetWidth, lo = Math.min(from, target), hi = Math.max(from, target);
    for (const i of movable) {
      if (i === from) continue;
      const shift = i >= lo && i <= hi ? (lefts[i] < lefts[from] ? w : -w) : 0;
      tabsEls[i].style.transform = shift ? `translateX(${shift}px)` : '';
    }
    return dx;
  }
  function end(cancel) {
    clearTimeout(timer); clearInterval(edgeTimer);
    if (!dragging) return;
    dragging = false;
    const dx = (lastX - downX) + (bar.scrollLeft - scroll0);
    tabsEls.forEach(el => { el.style.transform = ''; el.classList.remove('drag', 'anim'); });
    if (cancel) return;
    if (Math.abs(dx) > 24 && target !== from) {
      const tf = movableField(g, keyOf(tabsEls[target]));
      const a = g.fields.indexOf(f), b = g.fields.indexOf(tf);
      if (a >= 0 && b >= 0) { g.fields.splice(a, 1); g.fields.splice(b, 0, f); save(); toast(`نُقل «${f.name}»`); render(); }
    } else if (Math.abs(dx) <= 24) fieldMenu(g, f);
  }
  const start = x => { downX = x; fired = false; dragging = false; clearTimeout(timer); timer = setTimeout(begin, 450); };
  const move = (x, e) => {
    if (dragging) { e.preventDefault(); lastX = x; apply(); }
    else if (Math.abs(x - downX) > 10) clearTimeout(timer);
  };
  t.addEventListener('touchstart', e => start(e.touches[0].clientX), { passive: true });
  t.addEventListener('touchmove', e => move(e.touches[0].clientX, e), { passive: false });
  t.addEventListener('touchend', () => end(false));
  t.addEventListener('touchcancel', () => end(true));
  t.addEventListener('mousedown', e => {
    start(e.clientX);
    const mm = ev => move(ev.clientX, ev), mu = () => { end(false); removeEventListener('mousemove', mm); removeEventListener('mouseup', mu); };
    addEventListener('mousemove', mm); addEventListener('mouseup', mu);
  });
  t.addEventListener('contextmenu', e => e.preventDefault());
  t.addEventListener('click', e => { if (fired) { fired = false; e.preventDefault(); return; } switchTab(keyOf(t)); });
}

const empty = (list, msg) => list.append(h('div', { class: 'empty' }, msg));

/* ---------- جدول عام ---------- */
/** headers/tails: نصوص الأعمدة؛ row(st) => [خلايا [{text, color, click}], قيم الذيل] */
function table(g, list, headers, tails, row, { headerClick, headerLong } = {}) {
  const thead = h('tr', {}, h('th', { class: 'name' }, 'الطالب'),
    headers.map((t, i) => {
      const th = h('th', { class: headerClick ? 'click' : '' }, t);
      if (headerLong) longPress(th, () => headerLong(i), () => headerClick?.(i));
      else if (headerClick) th.onclick = () => headerClick(i);
      return th;
    }),
    tails.map(t => h('th', { class: 'tl' }, t)));
  const rows = g.students.map((st, r) => {
    const [cells, tailVals] = row(st);
    return h('tr', {}, h('td', { class: 'name' }, `${r + 1}. ${st.name}`),
      cells.map(c => h('td', {}, h('div', { class: 'cell', style: c.color ? `background:${c.color}` : '', onclick: c.click }, c.text))),
      tailVals.map(v => h('td', {}, v)));
  });
  list.append(h('div', { class: 'hscroll' }, h('table', { class: 't' }, thead, rows)));
}

/* ---------- الطلاب ---------- */
function renderStudents(g, list) {
  if (!g.students.length) return empty(list, 'لا يوجد طلاب بعد.\nاضغط «إضافة طلاب»: من ملف Excel أو Word، أو بلصق نص، أو بالكتابة.');
  selected = new Set([...selected].filter(id => g.students.some(s => s.id === id)));
  if (selected.size) {
    const all = selected.size === g.students.length;
    list.append(h('div', { class: 'selbar' }, h('span', { class: 'c' }, 'محدد: ' + selected.size),
      h('button', { class: 'btn', onclick: () => { all ? selected.clear() : g.students.forEach(s => selected.add(s.id)); rerender(); } }, all ? 'إلغاء الكل' : 'تحديد الكل'),
      h('button', { class: 'btn', onclick: () => { selected.clear(); rerender(); } }, 'إلغاء'),
      h('button', { class: 'btn danger', onclick: () => confirmDlg(`حذف ${selected.size} طالب؟`, 'ستُحذف أسماؤهم ودرجاتهم وحضورهم من هذه الشعبة.', 'حذف', () => {
        const n = selected.size;
        g.students = g.students.filter(s => !selected.has(s.id));
        Object.values(g.grades).forEach(m => selected.forEach(id => delete m[id]));
        g.sessions.forEach(s => selected.forEach(id => delete s.att[id]));
        selected.clear(); save(); rerender(); toast(`حُذف ${n} طالب`);
      }) }, 'حذف')));
  } else list.append(h('div', { class: 'hint' }, 'اضغط مطوّلاً على اسم لتحديد عدة طلاب وحذفهم دفعة واحدة.'));
  const box = h('div');
  g.students.forEach((s, i) => {
    const on = selected.has(s.id);
    const row = h('div', { class: 'row' + (on ? ' sel' : '') }, h('span', { class: 'n' }, on ? '✓' : i + 1), h('span', { class: 'nm' }, s.name));
    longPress(row, () => { on ? selected.delete(s.id) : selected.add(s.id); rerender(); },
      () => { if (!selected.size) studentMenu(g, s); else { on ? selected.delete(s.id) : selected.add(s.id); rerender(); } });
    box.append(row);
  });
  list.append(box);
}

function studentMenu(g, s) {
  const i = g.students.indexOf(s);
  menu(s.name, [
    ['تعديل الاسم', () => {
      const e = field('الاسم', s.name);
      dialog({ title: 'تعديل الاسم', body: e.el, buttons: [['حفظ', () => { if (e.v) { s.name = e.v; save(); rerender(); } }], ['إلغاء']] });
    }],
    ['نقل للأعلى', () => { if (i > 0) { g.students.splice(i - 1, 0, g.students.splice(i, 1)[0]); save(); rerender(); } }],
    ['نقل للأسفل', () => { if (i < g.students.length - 1) { g.students.splice(i + 1, 0, g.students.splice(i, 1)[0]); save(); rerender(); } }],
    ['حذف', () => confirmDlg(`حذف «${s.name}»؟`, null, 'حذف', () => { g.students = g.students.filter(x => x !== s); save(); rerender(); })]
  ]);
}

function sortStudents(g) {
  confirmDlg('ترتيب الطلاب أبجدياً؟', 'سيتغير تسلسل الطلاب في القائمة وفي الملفات المصدَّرة.', 'ترتيب', () => {
    const c = new Intl.Collator('ar'); g.students.sort((a, b) => c.compare(a.name, b.name)); save(); rerender();
  }, false);
}

/* ---------- إضافة الطلاب ---------- */
function addMenu(g) {
  menu('إضافة طلاب', [
    ['من ملف Excel أو Word', () => pickFile('.xlsx,.docx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.wordprocessingml.document', async f => {
      try {
        const rows = await readTable(await f.arrayBuffer());
        if (!rows.length) throw 0;
        chooseColumn(g, rows);
      } catch (e) { console.error(e); toast('تعذّر قراءة الملف. يدعم Excel (xlsx) وWord (docx) فقط'); }
    })],
    ['لصق نص من الحافظة', async () => {
      try {
        const t = await navigator.clipboard.readText();
        if (!t.trim()) { toast('الحافظة فارغة. انسخ الأسماء أولاً'); return; }
        review(g, cleanNames(t.split(/\r?\n/)));
      } catch { review(g, [], 'الصق الأسماء هنا (اضغط مطوّلاً ← لصق)'); }
    }],
    ['كتابة الأسماء يدوياً', () => review(g, [])]
  ]);
}

function chooseColumn(g, rows) {
  const cols = Math.max(...rows.map(r => r.length));
  if (cols === 1) return review(g, cleanNames(rows.map(r => r[0])));
  let chosen = guessNameColumn(rows);
  const body = h('div');
  const draw = () => {
    body.innerHTML = '';
    for (let c = 0; c < cols; c++) {
      const samples = rows.map(r => r[c]).filter(Boolean).slice(0, 3).map(s => s.slice(0, 25)).join('  |  ') || '(عمود فارغ)';
      body.append(h('button', { class: 'choice' + (c === chosen ? ' on' : ''), onclick: () => { chosen = c; draw(); } }, samples));
    }
  };
  draw();
  dialog({ title: 'أي عمود فيه الأسماء؟', body, buttons: [['التالي', () => review(g, cleanNames(rows.map(r => r[chosen] || '')))], ['إلغاء']] });
}

/** مراجعة الأسماء: مربع بارتفاع ثابت يتمرر من الداخل، فيبقى زر «إضافة» ظاهراً دائماً */
function review(g, names, placeholder = 'اكتب اسماً في كل سطر') {
  const box = field('الأسماء', names.join('\n'), { multi: true, placeholder });
  dialog({
    title: names.length ? `مراجعة الأسماء (${names.length})` : 'إضافة أسماء',
    message: 'صحّح أي خطأ، واحذف الأسطر الزائدة. كل سطر طالب.',
    body: box.el,
    buttons: [['إضافة', () => {
      const clean = cleanNames(box.inp.value.split(/\r?\n/));
      const existing = new Set(g.students.map(s => s.name));
      const fresh = clean.filter(n => !existing.has(n));
      fresh.forEach(n => g.students.push({ id: uid(), name: n }));
      save(); rerender();
      const skipped = clean.length - fresh.length;
      toast(`أُضيف ${fresh.length} طالب` + (skipped > 0 ? ` (تُرك ${skipped} مكرر)` : ''));
    }], ['إلغاء']]
  });
}

/* ---------- الحضور ---------- */
const stColor = { P: '#2e7d32', A: '#c62828', L: '#ef6c00', E: '#1565c0' };
const stShort = { P: '✓', A: 'غ', L: 'م', E: 'ج' };
const stName = { P: 'حاضر', A: 'غائب', L: 'متأخر', E: 'مجاز' };

function renderAttendance(g, list) {
  if (!g.students.length) return empty(list, 'أضف الطلاب أولاً.');
  if (!g.sessions.length) return empty(list, 'لا توجد جلسات بعد.\nاضغط «جلسة جديدة» لتسجيل حضور اليوم.');
  list.append(h('div', { class: 'hint' }, 'اضغط الجلسة لتسجيل حضورها، أو ⋮ لتعديلها. السجل الكامل والأعداد في تبويب «ملخص الحضور» قرب الأخير.'));
  [...g.sessions].sort((a, b) => b.date.localeCompare(a.date)).forEach(s => {
    const c = h('div', { class: 'card' }, h('div', { class: 't' }, arDate(s.date) + (s.title ? ' — ' + s.title : '')), h('div', { class: 's' }, 'اضغط للتسجيل'),
      h('button', { class: 'ib more', onclick: e => { e.stopPropagation(); sessionMenu(g, s); } }, '⋮'));
    longPress(c, () => sessionMenu(g, s), () => go({ screen: 'session', group: g.id, session: s.id, tab: route.tab }));
    list.append(c);
  });
}

function newSession(g) {
  if (!g.students.length) return toast('أضف الطلاب أولاً');
  const d = field('التاريخ', today(), { type: 'date' }), t = field('عنوان التجربة (اختياري)', '');
  dialog({ title: 'جلسة جديدة', body: h('div', {}, d.el, t.el), buttons: [['بدء التسجيل', () => {
    const s = { id: uid(), date: d.v || today(), title: t.v, att: {} };
    g.sessions.push(s); save(); go({ screen: 'session', group: g.id, session: s.id, tab: route.tab });
  }], ['إلغاء']] });
}

function sessionMenu(g, s) {
  menu(arDate(s.date), [
    ['تعديل العنوان والتاريخ', () => {
      const d = field('التاريخ', s.date, { type: 'date' }), t = field('عنوان التجربة', s.title);
      dialog({ body: h('div', {}, d.el, t.el), buttons: [['حفظ', () => { s.title = t.v; if (d.v) s.date = d.v; save(); rerender(); }], ['إلغاء']] });
    }],
    ['حذف الجلسة', () => confirmDlg(`حذف جلسة ${arDate(s.date)}؟`, null, 'حذف', () => { g.sessions = g.sessions.filter(x => x !== s); save(); rerender(); })]
  ]);
}

function renderSession(g, s) {
  if (!s) return renderHome();
  g.students.forEach(st => { if (!s.att[st.id]) s.att[st.id] = 'P'; }); save();
  const counts = h('div', { class: 'counts' });
  const list = h('main');
  app.append(topBar(arDate(s.date) + (s.title ? ' — ' + s.title : ''), [['→', back, 'رجوع']],
    [counts, h('div', { class: 'selbar', style: 'padding:0 12px 8px' },
      h('button', { class: 'btn', onclick: () => { g.students.forEach(st => s.att[st.id] = 'P'); save(); draw(); } }, 'الكل حاضر'),
      h('span', { class: 'hint' }, 'الزر الثاني: غائب ← متأخر ← مجاز'))]), list);
  function draw() {
    counts.textContent = ['P', 'A', 'L', 'E'].map(k => `${stName[k]}: ${g.students.filter(st => s.att[st.id] === k).length}`).join('   ');
    list.innerHTML = '';
    g.students.forEach((st, i) => {
      const state = s.att[st.id] || 'P';
      const p1 = h('button', { class: 'pill', style: state === 'P' ? `background:${stColor.P}` : '', onclick: e => { e.stopPropagation(); s.att[st.id] = 'P'; save(); draw(); } }, 'حاضر');
      const other = state === 'P' ? null : state;
      const p2 = h('button', { class: 'pill', style: other ? `background:${stColor[other]}` : '', onclick: e => {
        e.stopPropagation(); s.att[st.id] = { A: 'L', L: 'E' }[state] || 'A'; save(); draw();
      } }, other ? stName[other] : 'غائب');
      const row = h('div', { class: 'row', style: 'padding:8px' }, h('span', { class: 'n' }, i + 1), h('span', { class: 'nm' }, st.name), p1, p2);
      longPress(row, () => menu(st.name, ['P', 'A', 'L', 'E'].map(k => [stName[k], () => { s.att[st.id] = k; save(); draw(); }])));
      list.append(row);
    });
  }
  draw();
}

/** ملخص الحضور: لا يتغير بالضغط إلا بعد تأكيد */
function renderAttLog(g, list) {
  if (!g.students.length) return empty(list, 'أضف الطلاب أولاً.');
  if (!g.sessions.length) return empty(list, 'لا توجد جلسات بعد.\nاضغط «جلسة جديدة» لتسجيل حضور اليوم.');
  list.append(h('div', { class: 'hint' }, '✓ حاضر · غ غائب · م متأخر · ج مجاز. للعرض والمراجعة؛ تغيير أي خانة يطلب تأكيداً.'));
  const ss = [...g.sessions].sort((a, b) => a.date.localeCompare(b.date));
  const af = g.fields.find(f => f.mode === 'attendance');
  table(g, list, ss.map(s => shortDate(s.date)), ['حضور', 'غياب', ...(af ? [`الدرجة\n/${fmt(af.max)}`] : [])], st => {
    const cells = ss.map(s => {
      const v = s.att[st.id] || 'P';
      return { text: stShort[v], color: stColor[v], click: () => dialog({
        title: `تغيير حضور ${st.name}؟\n${arDate(s.date)} — الآن: ${stName[v]}`,
        items: ['P', 'A', 'L', 'E'].map(k => [stName[k], () => { s.att[st.id] = k; save(); rerender(); }]), buttons: [['إلغاء']]
      }) };
    });
    const present = ss.filter(s => ['P', 'L'].includes(s.att[st.id] || 'P')).length, absent = ss.filter(s => s.att[st.id] === 'A').length;
    return [cells, [`${present}/${ss.length}`, absent, ...(af ? [fmt(fieldScore(g, af, st.id) ?? 0)] : [])]];
  }, { headerClick: i => go({ screen: 'session', group: g.id, session: ss[i].id, tab: route.tab }), headerLong: i => sessionMenu(g, ss[i]) });
}

/* ---------- تبويب حقل ---------- */
function renderField(g, f, list) {
  const sub = f.mode === 'checks' ? (graded(f) ? `تسليم ✓: اضغط المربع عند التسليم. تسليم كل الأسابيع = ${fmt(f.max)}` : 'تسليم ✓ فقط (بدون درجة): اضغط المربع عند التسليم')
    : f.mode === 'parts' ? 'امتحانات تُدخل يدوياً' + (f.best >= 1 && f.best < f.parts.length ? `، يُحتسب أعلى ${f.best}` : '') + '. اضغط عنوان الامتحان لإدخال درجاته'
    : 'اضغط مربع الرقم لوضع الدرجة مباشرة، أو اضغط خانة الدرجة للكتابة';
  const c = h('div', { class: 'card', style: 'margin-bottom:8px' }, h('div', { class: 't' }, graded(f) ? `${f.name} — من ${fmt(f.max)}` : f.name), h('div', { class: 's' }, sub),
    h('button', { class: 'ib more', onclick: e => { e.stopPropagation(); fieldMenu(g, f); } }, '⋮'));
  c.onclick = () => fieldMenu(g, f);
  list.append(c);
  if (!g.students.length) return empty(list, 'أضف الطلاب أولاً.');
  if (f.mode === 'checks') {
    if (!f.parts.length) return empty(list, 'اضغط «عدد الأسابيع» لتحديد عدد التقارير.');
    table(g, list, f.parts.map((_, i) => String(i + 1)), ['سلّم', ...(graded(f) ? ['الدرجة'] : [])], st => {
      const cells = f.parts.map((p, pi) => {
        const on = gr(g, p.id, st.id) === 1;
        return { text: on ? '✓' : '', color: on ? stColor.P : null, click: () => {
          const m = g.grades[p.id] ??= {};
          if (!on) { m[st.id] = 1; save(); rerender(); }
          else confirmDlg(`إلغاء تسليم ${f.name} ${pi + 1}؟`, 'الطالب: ' + st.name, 'إلغاء التسليم', () => { delete m[st.id]; save(); rerender(); });
        } };
      });
      return [cells, [`${checksCount(g, f, st.id)}/${f.parts.length}`, ...(graded(f) ? [fmt(fieldScore(g, f, st.id) ?? 0)] : [])]];
    });
  } else if (f.mode === 'parts') {
    if (!f.parts.length) return empty(list, 'اضغط «امتحان جديد» لإضافة أول امتحان.');
    table(g, list, f.parts.map(p => `${p.name}\n/${fmt(p.max)}`), ['الدرجة'], st => {
      const counted = countedParts(g, f, st.id);
      const cells = f.parts.map((p, i) => {
        const v = gr(g, p.id, st.id);
        return { text: v != null ? fmt(v) : '—', color: v != null && counted.has(i) ? '#1e5a8c' : null, click: () => editOne(g, p.id, st, p.max) };
      });
      const sc = fieldScore(g, f, st.id);
      return [cells, [sc != null ? fmt(sc) : '—']];
    }, { headerClick: i => openGrades(g, f.parts[i].id, `${f.name}: ${f.parts[i].name}`, f.parts[i].max), headerLong: i => partMenu(g, f, f.parts[i]) });
  } else renderDirect(g, f, list);
}

/** مربعات الأرقام 0..القصوى (إذا كانت 20 أو أقل) */
const quickNums = max => max >= 1 && max <= 20 ? Array.from({ length: Math.floor(max) + 1 }, (_, i) => i) : [];

/** درجة مباشرة: الاسم ثابت، ثم خانة الدرجة، ثم مربعات الأرقام (هي فقط تتحرك أفقياً) */
function renderDirect(g, f, list) {
  const q = quickNums(f.max), m = g.grades[f.id] ??= {};
  const wrap = h('div');
  g.students.forEach((st, r) => {
    const val = h('div', { class: 'box val', onclick: () => editOne(g, f.id, st, f.max) });
    const boxes = q.map(n => h('div', { class: 'box', onclick: () => {
      const cur = m[st.id];
      if (cur == null) set(n);
      else if (cur !== n) confirmDlg(`تغيير درجة ${st.name}؟`, `من ${fmt(cur)} إلى ${n}`, 'تغيير', () => set(n), false);
    } }, n));
    const refresh = () => { const v = m[st.id]; val.textContent = v != null ? fmt(v) : '—'; boxes.forEach((b, i) => b.classList.toggle('on', v === q[i])); };
    const set = n => { m[st.id] = n; save(); refresh(); };
    refresh();
    wrap.append(h('div', { class: 'grow' }, h('div', { class: 'nm' }, `${r + 1}. ${st.name}`), val, q.length ? h('div', { class: 'boxes' }, boxes) : null));
  });
  list.append(wrap);
}

/** تعديل درجة طالب واحد: كتابة أو ضغطة على رقم */
function editOne(g, key, st, max) {
  const cur = gr(g, key, st.id);
  const e = numField(`من 0 إلى ${fmt(max)} (فارغ = حذف)`, cur);
  const q = quickNums(max);
  let d;
  const boxes = q.length ? h('div', { class: 'boxes', style: 'margin-top:6px' }, q.map(n => h('div', { class: 'box' + (cur === n ? ' on' : ''), onclick: () => {
    (g.grades[key] ??= {})[st.id] = n; save(); d.close(); rerender();
  } }, n))) : null;
  d = dialog({ title: st.name, body: h('div', {}, e.el, boxes), buttons: [['حفظ', () => {
    const m = g.grades[key] ??= {};
    const v = parseFloat(e.v.replace(',', '.'));
    if (!e.v) delete m[st.id];
    else if (!isNaN(v) && v >= 0 && v <= max) m[st.id] = v;
    else { toast(`الدرجة من 0 إلى ${fmt(max)}`); return false; }
    save(); rerender();
  }], ['إلغاء']] });
}

/* ---------- ملخص حقل (للعرض) ---------- */
function renderFieldSummary(g, f, list) {
  if (!g.students.length) return empty(list, 'أضف الطلاب أولاً.');
  list.append(h('div', { class: 'hint', onclick: () => switchTab(f.id) }, `ملخص ${f.name} للعرض. للتعديل اضغط هنا للانتقال إلى تبويبه.`));
  if (f.mode === 'checks') table(g, list, [], [`سلّم\nمن ${f.parts.length}`, 'لم يسلّم', ...(graded(f) ? [`الدرجة\n/${fmt(f.max)}`] : [])], st => {
    const n = checksCount(g, f, st.id);
    return [[], [n, f.parts.length - n, ...(graded(f) ? [fmt(fieldScore(g, f, st.id) ?? 0)] : [])]];
  });
  else if (f.mode === 'parts') table(g, list, f.parts.map(p => `${p.name}\n/${fmt(p.max)}`), [`الدرجة\n/${fmt(f.max)}`], st => {
    const counted = countedParts(g, f, st.id);
    const sc = fieldScore(g, f, st.id);
    return [f.parts.map((p, i) => { const v = gr(g, p.id, st.id); return { text: v != null ? fmt(v) : '—', color: v != null && counted.has(i) ? '#1e5a8c' : null }; }),
      [sc != null ? fmt(sc) : '—']];
  });
}

/* ---------- الملخص الكلي ---------- */
function renderSummary(g, list) {
  if (!g.students.length) return empty(list, 'أضف الطلاب أولاً.');
  list.append(h('div', { class: 'hint' }, 'ملخص الدرجات كما في نموذج التقييم التكويني. اضغط عنوان الحقل للانتقال إلى تبويبه.'));
  table(g, list, g.fields.map(f => graded(f) ? `${f.name}\n/${fmt(f.max)}` : `${f.name}\n✓`), [`المجموع\n/${fmt(totalMax(g))}`], st => [
    g.fields.map(f => ({ text: graded(f) ? (fieldScore(g, f, st.id) != null ? fmt(fieldScore(g, f, st.id)) : '—') : `${checksCount(g, f, st.id)}/${f.parts.length}` })),
    [fmt(total(g, st.id))]
  ], { headerClick: i => switchTab(g.fields[i].mode === 'attendance' ? 'attendance' : g.fields[i].id) });
  // القالب
  list.append(h('button', { class: 'btn wide', onclick: () => confirmDlg('حفظ الحقول كقالب؟',
    'كل شعبة جديدة ستبدأ بهذه الحقول بنفس ترتيبها ودرجاتها:\n' + g.fields.map(f => f.name).join('، ') + '\n\n(بدون الطلاب والدرجات)', 'حفظ',
    () => { S.template = g.fields.map(copyField); save(); toast('حُفظ القالب'); rerender(); }, false) }, 'حفظ حقول هذه الشعبة كقالب للشعب الجديدة'));
  if (S.template.length) list.append(h('button', { class: 'btn wide text', onclick: () => confirmDlg('إلغاء القالب المحفوظ؟',
    'الشعب الجديدة ستبدأ بالحقول الافتراضية. الشعب الموجودة لا تتغير.', 'إلغاء القالب', () => { S.template = []; save(); rerender(); }) }, 'إلغاء القالب والرجوع للحقول الافتراضية'));
}

/* ---------- الحقول ---------- */
const modeNames = ['درجة مباشرة', 'عدة امتحانات (كوزات…)', 'تسليم ✓ (تقارير…)', 'من الحضور'];
const modeKeys = ['direct', 'parts', 'checks', 'attendance'];

function editField(g, f) {
  const name = field('اسم الحقل (مثل: الكوزات)', f?.name || '');
  const max = numField('الدرجة القصوى للحقل', f?.max > 0 ? f.max : null);
  const best = field('احتساب أعلى… (للامتحانات، اتركه فارغاً للكل)', f?.best > 0 ? String(f.best) : '', { inputmode: 'numeric' });
  let mode = f?.mode || 'direct';
  const gradedChk = h('input', { type: 'checkbox' }); gradedChk.checked = !!(f && f.mode === 'checks' && f.max > 0);
  const gradedRow = h('label', { class: 'radio' }, gradedChk, 'تحويل التسليم إلى درجة ضمن المجموع');
  const radios = h('div', {}, modeNames.map((n, i) => {
    const r = h('input', { type: 'radio', name: 'fmode' }); r.checked = modeKeys[i] === mode;
    r.onchange = () => { mode = modeKeys[i]; refresh(); };
    return h('label', { class: 'radio' }, r, n);
  }));
  function refresh() {
    gradedRow.classList.toggle('hidden', mode !== 'checks');
    max.el.classList.toggle('hidden', mode === 'checks' && !gradedChk.checked);
    best.el.classList.toggle('hidden', mode !== 'parts');
  }
  gradedChk.onchange = refresh; refresh();
  dialog({
    title: f ? 'تعديل الحقل' : 'حقل جديد',
    body: h('div', {}, name.el, h('div', { class: 'hint' }, 'نوع الحقل'), radios, gradedRow, max.el, best.el),
    buttons: [['حفظ', () => {
      const noGrade = mode === 'checks' && !gradedChk.checked;
      const m = noGrade ? 0 : parseFloat(max.v.replace(',', '.'));
      if (!name.v) { toast('اكتب اسم الحقل'); return false; }
      if (!noGrade && !(m > 0)) { toast('اكتب الدرجة القصوى'); return false; }
      const target = f || { id: uid(), name: name.v, max: m, mode, best: 0, parts: [] };
      if (!f) g.fields.push(target);
      if (target.mode !== mode && target.parts.length) { target.parts.forEach(p => delete g.grades[p.id]); target.parts = []; }
      Object.assign(target, { name: name.v, max: m, mode, best: parseInt(best.v) || 0 });
      save(); rerender();
      if (mode === 'checks' && !target.parts.length) setWeeks(g, target);
    }], ['إلغاء']]
  });
}

function setWeeks(g, f) {
  const n = field('عدد الأسابيع / التقارير', String(f.parts.length || 15), { inputmode: 'numeric' });
  dialog({ title: `${f.name}: كم أسبوعاً؟`, message: graded(f) ? `تسليم كل الأسابيع = ${fmt(f.max)}` : 'مربعات تسليم فقط', body: n.el, buttons: [['حفظ', () => {
    const c = Math.min(60, Math.max(1, parseInt(n.v) || 0)); if (!parseInt(n.v)) return false;
    while (f.parts.length < c) f.parts.push({ id: uid(), name: 'أسبوع ' + (f.parts.length + 1), max: 1 });
    while (f.parts.length > c) delete g.grades[f.parts.pop().id];
    save(); rerender();
  }], ['إلغاء']] });
}

function fieldMenu(g, f) {
  const items = [];
  if (f.mode === 'parts') items.push(['إضافة امتحان', () => editPart(g, f, null)]);
  if (f.mode === 'checks') items.push(['تغيير عدد الأسابيع', () => setWeeks(g, f)]);
  items.push(['تعديل الحقل (الاسم، الدرجة، النوع)', () => editField(g, f)]);
  if (f.mode !== 'attendance') {
    const first = g.fields.filter(x => x.mode === 'attendance').length;
    const move = d => { const i = g.fields.indexOf(f), j = i + d; if (j < first || j >= g.fields.length) return; g.fields.splice(i, 1); g.fields.splice(j, 0, f); save(); rerender(); };
    items.push(['نقل لليمين (قبل الحقل السابق)', () => move(-1)], ['نقل لليسار (بعد الحقل التالي)', () => move(1)]);
  }
  items.push(['حذف الحقل', () => confirmDlg(`حذف «${f.name}» ودرجاته؟`, null, 'حذف', () => {
    g.fields = g.fields.filter(x => x !== f); delete g.grades[f.id]; f.parts.forEach(p => delete g.grades[p.id]); save(); rerender();
  })]);
  menu(f.name, items);
}

function editPart(g, f, p) {
  const name = field('اسم الامتحان', p?.name || `${f.name.replace(/^ال/, '')} ${f.parts.length + 1}`);
  const max = numField('الدرجة القصوى للامتحان', p?.max ?? f.parts.at(-1)?.max ?? 10);
  dialog({ title: p ? 'تعديل الامتحان' : `امتحان جديد في ${f.name}`, body: h('div', {}, name.el, max.el), buttons: [['حفظ', () => {
    const m = parseFloat(max.v.replace(',', '.'));
    if (!name.v || !(m > 0)) { toast('اكتب الاسم والدرجة القصوى'); return false; }
    if (!p) { const np = { id: uid(), name: name.v, max: m }; f.parts.push(np); save(); openGrades(g, np.id, `${f.name}: ${name.v}`, m); }
    else { p.name = name.v; p.max = m; save(); rerender(); }
  }], ['إلغاء']] });
}

function partMenu(g, f, p) {
  menu(p.name, [['تعديل', () => editPart(g, f, p)],
    ['حذف', () => confirmDlg(`حذف «${p.name}» ودرجاته؟`, null, 'حذف', () => { f.parts = f.parts.filter(x => x !== p); delete g.grades[p.id]; save(); rerender(); })]]);
}

/* ---------- شاشة إدخال الدرجات ---------- */
function openGrades(g, key, title, max) {
  if (!g.students.length) return toast('أضف الطلاب أولاً');
  go({ screen: 'grades', group: g.id, key, title, max, tab: route.tab });
}

function renderGradeScreen(g) {
  const { key, title, max } = route;
  const m = g.grades[key] ??= {};
  const q = quickNums(max);
  const inputs = [];
  const list = h('main');
  app.append(topBar(`${title} (من ${fmt(max)})`, [['→', back, 'رجوع']], [h('div', { class: 'selbar', style: 'padding:0 12px 8px' },
    h('button', { class: 'btn', onclick: () => {
      const v = numField('الدرجة', max);
      dialog({ title: 'تعبئة الخانات الفارغة بدرجة واحدة', body: v.el, buttons: [['تعبئة', () => {
        const d = parseFloat(v.v); if (isNaN(d) || d < 0 || d > max) { toast(`من 0 إلى ${fmt(max)}`); return false; }
        inputs.forEach(fn => fn.fillIfEmpty(d));
      }], ['إلغاء']] });
    } }, 'تعبئة الفارغ…'),
    h('span', { class: 'hint' }, q.length ? 'اضغط مربع الرقم أو اكتب الدرجة. الحفظ تلقائي' : 'الحفظ تلقائي'))]), list);
  g.students.forEach((st, i) => {
    const inp = h('input', { inputmode: 'decimal', placeholder: '—', enterkeyhint: i === g.students.length - 1 ? 'done' : 'next' });
    const boxes = q.map(n => h('div', { class: 'box', onclick: () => {
      const cur = m[st.id];
      if (cur == null) setVal(n);
      else if (cur !== n) confirmDlg(`تغيير درجة ${st.name}؟`, `من ${fmt(cur)} إلى ${n}`, 'تغيير', () => setVal(n), false);
    } }, n));
    const mark = () => boxes.forEach((b, k) => b.classList.toggle('on', m[st.id] === q[k]));
    const setVal = n => { inp.value = fmt(n); m[st.id] = n; inp.classList.remove('err'); save(); mark(); };
    inp.value = m[st.id] != null ? fmt(m[st.id]) : '';
    inp.oninput = () => {
      const t = inp.value.trim().replace(',', '.'), v = parseFloat(t);
      if (!t) { delete m[st.id]; inp.classList.remove('err'); save(); }
      else if (isNaN(v) || v < 0 || v > max) inp.classList.add('err');
      else { m[st.id] = v; inp.classList.remove('err'); save(); }
      mark();
    };
    inp.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); inputs[i + 1]?.inp.focus(); if (!inputs[i + 1]) inp.blur(); } };
    mark();
    inputs.push({ inp, fillIfEmpty: d => { if (!inp.value.trim()) setVal(d); } });
    list.append(h('div', { class: 'grow' }, h('div', { class: 'nm' }, `${i + 1}. ${st.name}`), inp, q.length ? h('div', { class: 'boxes' }, boxes) : null));
  });
}

/* ---------- التصدير إلى Excel ---------- */
function attendanceSheet(g, from, to) {
  const ss = g.sessions.filter(s => (!from || s.date >= from) && (!to || s.date <= to)).sort((a, b) => a.date.localeCompare(b.date));
  const af = g.fields.find(f => f.mode === 'attendance');
  const head = ['ت', 'الاسم', ...ss.map(s => shortDate(s.date)), 'الحضور', 'الغياب', 'متأخر', 'مجاز', ...(af ? [`الدرجة من ${fmt(af.max)}`] : [])];
  const rows = g.students.map((st, i) => {
    const v = ss.map(s => s.att[st.id] || 'P');
    return [i + 1, st.name, ...v.map(x => stShort[x]), v.filter(x => x === 'P' || x === 'L').length, v.filter(x => x === 'A').length,
      v.filter(x => x === 'L').length, v.filter(x => x === 'E').length, ...(af ? [round2(fieldScore(g, af, st.id))] : [])];
  });
  const period = from || to ? ` (${from || 'البداية'} إلى ${to || 'الآن'})` : '';
  return { name: 'الحضور', title: 'سجل الحضور' + period, table: [head, ...rows] };
}
function fieldSheet(g, f) {
  let head, rows;
  if (f.mode === 'checks') {
    head = ['ت', 'الاسم', ...f.parts.map((_, i) => String(i + 1)), 'عدد التسليم', ...(graded(f) ? [`الدرجة من ${fmt(f.max)}`] : [])];
    rows = g.students.map((st, i) => { const on = f.parts.map(p => gr(g, p.id, st.id) === 1);
      return [i + 1, st.name, ...on.map(x => x ? '✓' : ''), on.filter(Boolean).length, ...(graded(f) ? [round2(fieldScore(g, f, st.id))] : [])]; });
  } else if (f.mode === 'parts') {
    head = ['ت', 'الاسم', ...f.parts.map(p => `${p.name} /${fmt(p.max)}`), `الدرجة من ${fmt(f.max)}`];
    rows = g.students.map((st, i) => [i + 1, st.name, ...f.parts.map(p => gr(g, p.id, st.id) ?? null), round2(fieldScore(g, f, st.id))]);
  } else {
    head = ['ت', 'الاسم', `الدرجة من ${fmt(f.max)}`];
    rows = g.students.map((st, i) => [i + 1, st.name, round2(fieldScore(g, f, st.id))]);
  }
  const note = f.mode === 'parts' && f.best >= 1 && f.best < f.parts.length ? ` (يُحتسب أعلى ${f.best})` : '';
  return { name: f.name, title: `درجات ${f.name}${note}`, table: [head, ...rows] };
}
function summarySheet(g) {
  const head = ['ت', 'الاسم', ...g.fields.map(f => graded(f) ? `${f.name} من ${fmt(f.max)}` : `${f.name} (تسليم)`), `المجموع من ${fmt(totalMax(g))}`];
  const rows = g.students.map((st, i) => [i + 1, st.name,
    ...g.fields.map(f => graded(f) ? round2(fieldScore(g, f, st.id)) : `${checksCount(g, f, st.id)}/${f.parts.length}`), round2(total(g, st.id))]);
  return { name: 'التقييم التكويني', title: 'درجات عملي التقييم التكويني', table: [head, ...rows] };
}

function exportMenu(g) {
  if (!g.students.length) return toast('لا يوجد طلاب للتصدير');
  if (!S.university || !collegeName(g)) {
    // أول تصدير: الجامعة والكلية تظهران في رأس الملف
    const uni = field('الجامعة', S.university), col = field('الكلية', collegeName(g)), dep = field('القسم (اختياري)', departmentName(g));
    return dialog({ title: 'بيانات رأس الملف', message: 'تظهر في أعلى ملفات Excel. تكتبها مرة واحدة، ويمكن تغييرها من الإعدادات ⚙︎.',
      body: h('div', {}, uni.el, col.el, dep.el), buttons: [['متابعة', () => {
        S.university = uni.v; if (!S.college) S.college = col.v; else if (!g.college && col.v !== S.college) g.college = col.v;
        if (!departmentName(g)) g.department = dep.v; save();
        if (!S.university || !collegeName(g)) toast('سيُصدَّر الملف بدون اسم الجامعة/الكلية');
        setTimeout(() => exportChoices(g), 0);
      }], ['إلغاء']] });
  }
  exportChoices(g);
}

function exportChoices(g) {
  const gradeFields = g.fields.filter(f => f.mode !== 'attendance');
  menu('تصدير إلى Excel', [
    ['الحضور', () => askPeriod((a, b) => doExport(g, 'الحضور', [attendanceSheet(g, a, b)]))],
    ...gradeFields.map(f => [`درجات ${f.name}`, () => doExport(g, f.name, [fieldSheet(g, f)])]),
    ['الملخص (التقييم التكويني)', () => doExport(g, 'التقييم التكويني', [summarySheet(g)])],
    ['الكل في ملف واحد (ورقة لكل جزء)', () => doExport(g, 'كامل', [summarySheet(g), attendanceSheet(g, null, null), ...gradeFields.map(f => fieldSheet(g, f))])]
  ]);
}

function askPeriod(done) {
  menu('أي فترة؟', [['كل الجلسات', () => done(null, null)], ['فترة محددة…', () => {
    const a = field('من تاريخ', '', { type: 'date' }), b = field('إلى تاريخ', today(), { type: 'date' });
    dialog({ title: 'الفترة', body: h('div', {}, a.el, b.el), buttons: [['تصدير', () => done(a.v || null, b.v || null)], ['إلغاء']] });
  }]]);
}

function doExport(g, what, sheets) {
  const headFor = sh => [
    S.university,
    [collegeName(g), departmentName(g), S.studyType].filter(Boolean).join(' – '),
    sh.title + (g.year ? ` للعام الدراسي ${g.year}` : '') + (g.semester ? ` الفصل الدراسي ${g.semester}` : ''),
    [`المادة: ${g.subject}`, `المستوى: ${g.level}`, `الشعبة: ${g.section}`].join('      ')
  ];
  const bytes = buildXlsx(headFor, sheets, S.teacher);
  const name = [g.subject, g.level, g.section, what].filter(Boolean).join(' - ').replace(/[\\/:*?"<>|]/g, ' ') + '.xlsx';
  deliver(name, bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

/* ---------- البدء ---------- */
load();
render();
if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
window.__lab = { groups: () => groups, S: () => S, save, render };
