'use strict';

// ---------- Hằng số ----------
const TYPE_SECTION = { PS: 'Q', CR: 'V', RC: 'V', DS: 'DI', TPA: 'DI', TA: 'DI', GI: 'DI', MSR: 'DI' };
const SECTION_NAMES = { Q: 'Quantitative', V: 'Verbal', DI: 'Data Insights', ALL: 'Tất cả' };
const SECTION_DEFAULTS = { Q: [21, 45], V: [23, 45], DI: [20, 45], ALL: [20, 45] };
const SHUFFLE_OPTION_TYPES = new Set(['CR', 'RC']); // PS, MSR giữ thứ tự (đáp án số xếp tăng dần), DS cố định
const OPT_COLS = ['a', 'b', 'c', 'd', 'e', 'f'];
const LETTERS = 'ABCDEF';
const DS_OPTIONS = [
  'Statement (1) ALONE is sufficient, but statement (2) alone is not sufficient.',
  'Statement (2) ALONE is sufficient, but statement (1) alone is not sufficient.',
  'BOTH statements TOGETHER are sufficient, but NEITHER statement ALONE is sufficient.',
  'EACH statement ALONE is sufficient.',
  'Statements (1) and (2) TOGETHER are NOT sufficient.',
];
const STORE_KEY = 'gmat-practice-v1';

// ---------- Trạng thái ----------
const bank = { questions: [], byId: new Map(), errors: [] };
let quiz = null;

const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];

// ---------- Lưu trữ (localStorage) ----------
function loadStore() {
  try { return JSON.parse(localStorage.getItem(STORE_KEY)) || { sessions: [] }; }
  catch { return { sessions: [] }; }
}
function saveStore(s) { localStorage.setItem(STORE_KEY, JSON.stringify(s)); }

// Kết quả lần làm gần nhất của mỗi câu: id -> true/false
function lastResults() {
  const m = new Map();
  for (const s of loadStore().sessions) for (const it of s.items) m.set(it.id, it.ok);
  return m;
}

// ---------- Đọc đề từ Excel ----------
const split = (s, sep) => String(s ?? '').split(sep).map(x => x.trim()).filter(Boolean);

async function loadBank() {
  let files = [];
  try {
    const r = await fetch('data/manifest.json', { cache: 'no-cache' });
    files = await r.json();
  } catch (e) {
    bank.errors.push(`Không đọc được data/manifest.json (${e.message})`);
  }
  for (const f of files) {
    try {
      const r = await fetch('data/' + f, { cache: 'no-cache' });
      if (!r.ok) throw new Error('HTTP ' + r.status);
      parseWorkbook(XLSX.read(await r.arrayBuffer()), f);
    } catch (e) {
      bank.errors.push(`${f}: không tải được (${e.message})`);
    }
  }
}

function parseWorkbook(wb, file) {
  const ctx = { file, tables: {}, stimuli: {} };
  const qSheets = [];
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false, blankrows: false });
    if (!rows.length) continue;
    const head = rows[0].map(h => String(h).trim().toLowerCase());
    const toObj = row => Object.fromEntries(head.map((h, i) => [h, String(row[i] ?? '').trim()]));
    if (head.includes('id') && head.includes('type')) {
      qSheets.push({ name, rows: rows.slice(1).map(toObj) });
    } else if (name.trim().toLowerCase() === 'stimuli') {
      for (const r of rows.slice(1).map(toObj)) {
        if (!r.group) continue;
        (ctx.stimuli[r.group.toLowerCase()] ??= []).push({ title: r.title || 'Tab', content: r.content });
      }
    } else {
      ctx.tables[name.trim().toLowerCase()] = rows.map(r => r.map(c => String(c).trim()));
    }
  }
  for (const sh of qSheets) {
    sh.rows.forEach((r, i) => {
      if (!r.id && !r.question) return;
      const where = `${file} › ${sh.name} › dòng ${i + 2}${r.id ? ' (' + r.id + ')' : ''}`;
      try {
        const q = buildQuestion(r, ctx);
        if (bank.byId.has(q.id)) throw new Error(`id "${q.id}" bị trùng`);
        bank.questions.push(q);
        bank.byId.set(q.id, q);
      } catch (e) {
        bank.errors.push(`${where}: ${e.message}`);
      }
    });
  }
}

function buildQuestion(r, ctx) {
  const type = r.type.toUpperCase();
  if (!r.id) throw new Error('thiếu id');
  if (!TYPE_SECTION[type]) throw new Error(`type "${r.type}" không hợp lệ (dùng ${Object.keys(TYPE_SECTION).join(', ')})`);
  if (!r.question) throw new Error('thiếu nội dung câu hỏi');
  const q = {
    id: r.id, type, section: TYPE_SECTION[type], difficulty: r.difficulty || '',
    tags: split(r.tags, ',').map(t => t.toLowerCase()), group: (r.group || '').toLowerCase(),
    text: r.question, explanation: r.explanation || '', ctx,
  };
  const opts = OPT_COLS.map(c => r[c] || '').filter(Boolean);
  const parts = split(r.parts, '|');
  const ans = split(r.answer, '|');
  const letterIdx = (a, n) => {
    const k = LETTERS.indexOf(a.toUpperCase());
    if (a.length !== 1 || k < 0 || k >= n) throw new Error(`đáp án "${a}" không hợp lệ (phải là A–${LETTERS[n - 1]})`);
    return k;
  };
  const labelIdx = (a, labels) => {
    const k = labels.findIndex(l => l.toLowerCase() === a.toLowerCase());
    if (k < 0) throw new Error(`đáp án "${a}" không khớp lựa chọn nào (${labels.join(' / ')})`);
    return k;
  };

  if (type === 'TPA') {
    q.format = 'tpa';
    q.options = opts;
    q.cols = parts;
    if (opts.length < 2) throw new Error('TPA cần ít nhất 2 lựa chọn ở cột A–F');
    if (parts.length !== 2) throw new Error('TPA cần cột parts dạng "Tên cột 1|Tên cột 2"');
    if (ans.length !== 2) throw new Error('TPA cần answer dạng "B|D"');
    q.answer = ans.map(a => letterIdx(a, opts.length));
  } else if (type === 'TA' || (type === 'MSR' && parts.length)) {
    q.format = 'yesno';
    q.statements = opts;
    q.labels = parts;
    if (!opts.length) throw new Error('cần các mệnh đề ở cột A–F');
    if (parts.length !== 2) throw new Error('cần cột parts dạng "Yes|No" hoặc "True|False"');
    if (ans.length !== opts.length) throw new Error(`answer cần ${opts.length} giá trị (mỗi mệnh đề một), cách nhau bởi |`);
    q.answer = ans.map(a => labelIdx(a, parts));
  } else if (type === 'GI') {
    q.format = 'gi';
    q.blanks = opts.map(o => split(o, '|'));
    const n = (r.question.match(/\[\[\d+\]\]/g) || []).length;
    if (!n) throw new Error('GI cần chỗ trống [[1]], [[2]]... trong câu hỏi');
    if (q.blanks.length !== n) throw new Error(`có ${n} chỗ trống nhưng ${q.blanks.length} cột lựa chọn (A, B...)`);
    if (ans.length !== n) throw new Error(`answer cần ${n} giá trị, cách nhau bởi |`);
    q.answer = ans.map((a, i) => labelIdx(a, q.blanks[i]));
  } else {
    q.format = 'mcq';
    q.options = type === 'DS' ? DS_OPTIONS : opts;
    if (q.options.length < 2) throw new Error('cần ít nhất 2 đáp án ở cột A–E');
    if (ans.length !== 1) throw new Error('answer cần đúng 1 chữ cái');
    q.answer = [letterIdx(ans[0], q.options.length)];
  }

  // Kiểm tra tham chiếu bảng / bài đọc
  const texts = [r.question, ...opts];
  if (q.group && ctx.stimuli[q.group]) texts.push(...ctx.stimuli[q.group].map(s => s.content));
  for (const t of texts) for (const m of t.matchAll(/\[table:([^\]]+)\]/g)) {
    if (!ctx.tables[m[1].trim().toLowerCase()]) throw new Error(`không có sheet bảng tên "${m[1]}"`);
  }
  if ((type === 'RC' || type === 'MSR') && !ctx.stimuli[q.group]) {
    throw new Error(`${type} cần cột group trỏ tới một group trong sheet stimuli`);
  }
  return q;
}

// ---------- Hiển thị nội dung ----------
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function rich(text, ctx, blank) {
  let h = esc(text)
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')
    .replace(/\[img:([^\]]+)\]/g, (_, p) => `<img src="${/^https?:/.test(p) ? p : 'images/' + p.trim()}" alt="">`)
    .replace(/\[table:([^\]]+)\]/g, (_, n) => tableHtml(ctx.tables[n.trim().toLowerCase()]));
  if (blank) h = h.replace(/\[\[(\d+)\]\]/g, (_, n) => blank(+n - 1));
  return h.replace(/\n/g, '<br>');
}

function tableHtml(rows) {
  if (!rows) return '';
  const [head, ...body] = rows;
  const cell = c => esc(c).replace(/\n/g, '<br>');
  return '<div class="table-wrap"><table class="data sortable"><thead><tr>' +
    head.map((h, i) => `<th data-col="${i}" title="Bấm để sắp xếp">${cell(h)}</th>`).join('') +
    '</tr></thead><tbody>' +
    body.map(r => '<tr>' + head.map((_, i) => `<td>${cell(r[i] ?? '')}</td>`).join('') + '</tr>').join('') +
    '</tbody></table></div>';
}

function renderMath(el) {
  if (window.renderMathInElement) {
    renderMathInElement(el, {
      delimiters: [
        { left: '$$', right: '$$', display: true },
        { left: '\\[', right: '\\]', display: true },
        { left: '\\(', right: '\\)', display: false },
      ],
      throwOnError: false,
    });
  }
}

// Sắp xếp bảng khi bấm tiêu đề cột
document.addEventListener('click', e => {
  const th = e.target.closest('table.sortable th');
  if (!th) return;
  const table = th.closest('table');
  const col = +th.dataset.col;
  const asc = th.dataset.dir !== 'asc';
  $$('th', table).forEach(t => delete t.dataset.dir);
  th.dataset.dir = asc ? 'asc' : 'desc';
  const num = s => {
    const v = parseFloat(String(s).replace(/[$,%\s]/g, ''));
    return isNaN(v) ? null : v;
  };
  const tbody = $('tbody', table);
  const rows = [...tbody.rows].sort((a, b) => {
    const x = a.cells[col].textContent, y = b.cells[col].textContent;
    const nx = num(x), ny = num(y);
    const c = nx !== null && ny !== null ? nx - ny : x.localeCompare(y);
    return asc ? c : -c;
  });
  rows.forEach(r => tbody.appendChild(r));
});

// Phần bài đọc / tab MSR (bên trái)
function stimulusHtml(q) {
  const tabs = q.group && q.ctx.stimuli[q.group];
  if (!tabs) return '';
  const btns = tabs.length > 1
    ? '<div class="tabs">' + tabs.map((t, i) => `<button class="tab${i ? '' : ' active'}" data-tab="${i}">${esc(t.title)}</button>`).join('') + '</div>'
    : '';
  return '<div class="stimulus">' + btns +
    tabs.map((t, i) => `<div class="tab-body" data-tab="${i}"${i ? ' hidden' : ''}>${rich(t.content, q.ctx)}</div>`).join('') +
    '</div>';
}

// Phần câu hỏi. mode: 'quiz' | 'review'. resp: mảng chỉ số đã chọn. order: thứ tự hiển thị đáp án (mcq).
function questionHtml(q, resp, mode, order, name) {
  const dis = mode === 'review' ? ' disabled' : '';
  const mark = (i, k) => mode !== 'review' ? '' :
    (q.answer[i] === k ? ' is-correct' : resp?.[i] === k ? ' is-wrong' : '');
  const chk = (i, k) => resp?.[i] === k ? ' checked' : '';
  let body = '';

  if (q.format === 'mcq') {
    body = '<div class="options">' + order.map((k, pos) =>
      `<label class="opt${mark(0, k)}"><input type="radio" name="${name}-0" data-part="0" value="${k}"${chk(0, k)}${dis}>` +
      `<span class="letter">${LETTERS[pos]}</span><span>${rich(q.options[k], q.ctx)}</span></label>`).join('') + '</div>';
  } else if (q.format === 'tpa') {
    body = '<table class="grid"><thead><tr>' + q.cols.map(c => `<th>${esc(c)}</th>`).join('') + '<th></th></tr></thead><tbody>' +
      q.options.map((o, k) => '<tr>' + [0, 1].map(i =>
        `<td class="pick${mark(i, k)}"><input type="radio" name="${name}-${i}" data-part="${i}" value="${k}"${chk(i, k)}${dis}></td>`).join('') +
        `<td class="txt">${rich(o, q.ctx)}</td></tr>`).join('') + '</tbody></table>';
  } else if (q.format === 'yesno') {
    body = '<table class="grid"><thead><tr>' + q.labels.map(l => `<th>${esc(l)}</th>`).join('') + '<th></th></tr></thead><tbody>' +
      q.statements.map((s, i) => '<tr>' + [0, 1].map(k =>
        `<td class="pick${mark(i, k)}"><input type="radio" name="${name}-${i}" data-part="${i}" value="${k}"${chk(i, k)}${dis}></td>`).join('') +
        `<td class="txt">${rich(s, q.ctx)}</td></tr>`).join('') + '</tbody></table>';
  }

  const blank = q.format !== 'gi' ? null : i =>
    `<select data-part="${i}" class="${mark(i, resp?.[i])}"${dis}><option value="">— chọn —</option>` +
    q.blanks[i].map((o, k) => `<option value="${k}"${resp?.[i] === k ? ' selected' : ''}>${esc(o)}</option>`).join('') +
    '</select>' + (mode === 'review' && resp?.[i] !== q.answer[i] ? ` <span class="is-correct inline">✓ ${esc(q.blanks[i][q.answer[i]])}</span>` : '');

  return `<div class="question"><div class="qtext">${rich(q.text, q.ctx, blank)}</div>${body}</div>`;
}

function fullQuestionHtml(q, resp, mode, order, name) {
  const stim = stimulusHtml(q);
  const qh = questionHtml(q, resp, mode, order, name);
  return stim ? `<div class="split">${stim}${qh}</div>` : qh;
}

// Chuyển tab MSR
document.addEventListener('click', e => {
  const b = e.target.closest('.tabs .tab');
  if (!b) return;
  const st = b.closest('.stimulus');
  $$('.tab', st).forEach(t => t.classList.toggle('active', t === b));
  $$('.tab-body', st).forEach(t => t.hidden = t.dataset.tab !== b.dataset.tab);
});

const isAnswered = (q, resp) => !!resp && q.answer.every((_, i) => resp[i] !== undefined && resp[i] !== null);
const isCorrect = (q, resp) => !!resp && q.answer.every((a, i) => resp[i] === a);

// ---------- Màn hình ----------
function show(id) {
  $$('.screen').forEach(s => s.hidden = s.id !== id);
  const inQuiz = id === 'quiz';
  $('#nav').hidden = inQuiz;
  $('#quizbar').hidden = !inQuiz;
  window.scrollTo(0, 0);
  if (id === 'history') renderHistory();
  if (id === 'setup') updatePoolCount();
}
$$('#nav [data-go]').forEach(b => b.onclick = () => show(b.dataset.go));

// ---------- Thiết lập ----------
const form = $('#setup-form');

function renderBankInfo() {
  const cnt = {};
  for (const q of bank.questions) cnt[q.type] = (cnt[q.type] || 0) + 1;
  const parts = Object.entries(cnt).map(([t, n]) => `${t}: ${n}`).join(' · ');
  $('#bank-info').innerHTML = `<b>Ngân hàng đề:</b> ${bank.questions.length} câu` + (parts ? ` <span class="muted">(${parts})</span>` : '');
  const err = $('#bank-errors');
  err.hidden = !bank.errors.length;
  err.innerHTML = `<b>${bank.errors.length} lỗi khi đọc đề (các dòng này bị bỏ qua):</b><ul>` +
    bank.errors.map(e => `<li>${esc(e)}</li>`).join('') + '</ul>';
}

function renderFilters() {
  const sec = form.section.value;
  const inSec = bank.questions.filter(q => sec === 'ALL' || q.section === sec);
  const types = Object.keys(TYPE_SECTION).filter(t => sec === 'ALL' || TYPE_SECTION[t] === sec);
  $('#type-filter').innerHTML = types.map(t => {
    const n = inSec.filter(q => q.type === t).length;
    return `<label><input type="checkbox" name="type" value="${t}"${n ? ' checked' : ''}> ${t} <span class="muted">(${n})</span></label>`;
  }).join('');
  const diffs = [...new Set(inSec.map(q => q.difficulty).filter(Boolean))].sort();
  $('#diff-filter').innerHTML = diffs.length
    ? diffs.map(d => `<label><input type="checkbox" name="diff" value="${esc(d)}" checked> ${esc(d)}</label>`).join('')
    : '<span class="muted">(chưa có câu nào ghi độ khó)</span>';
  const [c, m] = SECTION_DEFAULTS[sec];
  form.count.value = c;
  form.minutes.value = m;
  updatePoolCount();
}

function readSettings() {
  return {
    section: form.section.value,
    types: new Set($$('input[name=type]:checked', form).map(i => i.value)),
    diffs: new Set($$('input[name=diff]:checked', form).map(i => i.value)),
    hasDiffFilter: $$('input[name=diff]', form).length > 0,
    tags: split(form.tags.value, ',').map(t => t.toLowerCase()),
    count: Math.max(1, +form.count.value || 1),
    minutes: Math.max(0, +form.minutes.value || 0),
    pool: form.pool.value,
  };
}

function filterPool(s) {
  const last = lastResults();
  return bank.questions.filter(q =>
    (s.section === 'ALL' || q.section === s.section) &&
    s.types.has(q.type) &&
    (!s.hasDiffFilter || !q.difficulty || s.diffs.has(q.difficulty)) &&
    (!s.tags.length || s.tags.some(t => q.tags.includes(t))) &&
    (s.pool !== 'wrong' || last.get(q.id) === false));
}

function updatePoolCount() {
  if (!bank.questions.length) return;
  $('#pool-count').textContent = `Có ${filterPool(readSettings()).length} câu phù hợp bộ lọc.`;
}

function shuffle(a) {
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

// Chọn câu: câu cùng group (bài đọc RC, bộ MSR) luôn đi liền nhau
function pickQuestions(s) {
  const last = lastResults();
  const units = new Map();
  for (const q of filterPool(s)) {
    const key = q.group ? q.ctx.file + '::' + q.group : 'id::' + q.id;
    (units.get(key) ?? units.set(key, []).get(key)).push(q);
  }
  let list = shuffle([...units.values()]);
  if (s.pool === 'fresh') {
    const rank = u => u.some(q => !last.has(q.id)) ? 0 : u.some(q => last.get(q.id) === false) ? 1 : 2;
    list = list.map(u => [rank(u), u]).sort((a, b) => a[0] - b[0]).map(x => x[1]);
  }
  const out = [];
  for (const u of list) {
    if (out.length >= s.count) break;
    if (out.length + u.length <= s.count) out.push(...u);
  }
  return out;
}

form.section.onchange = renderFilters;
form.addEventListener('change', e => { if (e.target.name !== 'section') updatePoolCount(); });
form.tags.oninput = updatePoolCount;
form.onsubmit = e => {
  e.preventDefault();
  const s = readSettings();
  const qs = pickQuestions(s);
  if (!qs.length) return alert('Không có câu nào phù hợp bộ lọc.');
  startQuiz(qs, s);
};

// ---------- Làm bài ----------
function startQuiz(qs, s) {
  quiz = {
    settings: { section: s.section, minutes: s.minutes },
    items: qs.map(q => ({
      q,
      order: q.format === 'mcq' && SHUFFLE_OPTION_TYPES.has(q.type) ? shuffle(q.options.map((_, i) => i)) : q.options?.map((_, i) => i),
      resp: [],
      flag: false,
      time: 0,
    })),
    idx: 0,
    start: Date.now(),
    lastSwitch: Date.now(),
  };
  quiz.deadline = s.minutes ? quiz.start + s.minutes * 60000 : null;
  quiz.timerId = setInterval(tick, 1000);
  show('quiz');
  tick();
  renderCurrent();
}

const fmt = ms => {
  const t = Math.max(0, Math.round(ms / 1000));
  return `${Math.floor(t / 60)}:${String(t % 60).padStart(2, '0')}`;
};

function tick() {
  const now = Date.now();
  if (quiz.deadline) {
    const left = quiz.deadline - now;
    $('#timer').textContent = '⏱ ' + fmt(left);
    $('#timer').classList.toggle('low', left < 5 * 60000);
    if (left <= 0) { alert('Hết giờ!'); finishQuiz(); }
  } else {
    $('#timer').textContent = '⏱ ' + fmt(now - quiz.start);
  }
}

function switchTo(i) {
  const now = Date.now();
  quiz.items[quiz.idx].time += now - quiz.lastSwitch;
  quiz.lastSwitch = now;
  quiz.idx = i;
  renderCurrent();
}

function renderCurrent() {
  const it = quiz.items[quiz.idx];
  const area = $('#q-area');
  area.innerHTML = `<div class="qmeta">Câu ${quiz.idx + 1} · ${it.q.type}</div>` +
    fullQuestionHtml(it.q, it.resp, 'quiz', it.order, 'q');
  renderMath(area);
  $('#progress').textContent = `Câu ${quiz.idx + 1}/${quiz.items.length}`;
  $('#btn-prev').disabled = quiz.idx === 0;
  $('#btn-next').disabled = quiz.idx === quiz.items.length - 1;
  $('#btn-flag').classList.toggle('on', it.flag);
  renderPalette();
}

function renderPalette() {
  $('#palette').innerHTML = quiz.items.map((it, i) =>
    `<button data-i="${i}" class="${i === quiz.idx ? 'cur ' : ''}${isAnswered(it.q, it.resp) ? 'done ' : ''}${it.flag ? 'flag' : ''}">${i + 1}</button>`).join('');
}

$('#q-area').addEventListener('change', e => {
  const el = e.target;
  if (el.dataset.part === undefined) return;
  const it = quiz.items[quiz.idx];
  it.resp[+el.dataset.part] = el.value === '' ? undefined : +el.value;
  renderPalette();
});
$('#palette').onclick = e => { const b = e.target.closest('button'); if (b) switchTo(+b.dataset.i); };
$('#btn-prev').onclick = () => switchTo(quiz.idx - 1);
$('#btn-next').onclick = () => switchTo(quiz.idx + 1);
$('#btn-flag').onclick = () => { const it = quiz.items[quiz.idx]; it.flag = !it.flag; renderCurrent(); };
$('#btn-submit').onclick = () => {
  const left = quiz.items.filter(it => !isAnswered(it.q, it.resp)).length;
  if (confirm(left ? `Còn ${left} câu chưa trả lời đủ. Nộp bài?` : 'Nộp bài?')) finishQuiz();
};
window.addEventListener('beforeunload', e => { if (quiz) e.preventDefault(); });

function finishQuiz() {
  clearInterval(quiz.timerId);
  quiz.items[quiz.idx].time += Date.now() - quiz.lastSwitch;
  const items = quiz.items.map(it => ({
    id: it.q.id, type: it.q.type, resp: it.resp, order: it.order,
    ok: isCorrect(it.q, it.resp), time: it.time,
  }));
  const session = {
    date: new Date().toISOString(),
    section: quiz.settings.section,
    minutes: quiz.settings.minutes,
    elapsed: Date.now() - quiz.start,
    total: items.length,
    correct: items.filter(i => i.ok).length,
    items,
  };
  const store = loadStore();
  store.sessions.push(session);
  saveStore(store);
  quiz = null;
  renderResults(session);
  show('results');
}

// ---------- Kết quả ----------
function renderResults(s) {
  const byType = {};
  for (const it of s.items) {
    const b = byType[it.type] ??= { n: 0, ok: 0, time: 0 };
    b.n++; b.ok += it.ok; b.time += it.time;
  }
  const el = $('#results');
  el.innerHTML = `
    <div class="card">
      <h2>Kết quả · ${SECTION_NAMES[s.section]} · ${new Date(s.date).toLocaleString('vi-VN')}</h2>
      <p class="score">${s.correct}/${s.total} <span class="muted">(${Math.round(100 * s.correct / s.total)}%)</span></p>
      <p>Thời gian: ${fmt(s.elapsed)} · Trung bình ${fmt(s.elapsed / s.total)}/câu</p>
      <table class="data"><thead><tr><th>Dạng</th><th>Đúng</th><th>TB thời gian</th></tr></thead><tbody>
        ${Object.entries(byType).map(([t, b]) => `<tr><td>${t}</td><td>${b.ok}/${b.n}</td><td>${fmt(b.time / b.n)}</td></tr>`).join('')}
      </tbody></table>
    </div>
    <div class="card">
      <h2>Chi tiết từng câu</h2>
      <p class="muted">Bấm vào một câu để xem lại đề, đáp án và lời giải.</p>
      ${s.items.map((it, i) => `
        <details data-i="${i}">
          <summary class="${it.ok ? 'ok' : 'bad'}">${it.ok ? '✓' : '✗'} Câu ${i + 1} · ${esc(it.id)} · ${it.type} · ${fmt(it.time)}</summary>
          <div class="detail"></div>
        </details>`).join('')}
    </div>
    <button class="primary" onclick="show('setup')">Làm bài mới</button>`;
  $$('details', el).forEach(d => d.addEventListener('toggle', () => {
    const box = $('.detail', d);
    if (!d.open || box.innerHTML) return;
    const it = s.items[+d.dataset.i];
    const q = bank.byId.get(it.id);
    if (!q) { box.textContent = 'Câu này không còn trong ngân hàng đề.'; return; }
    const order = it.order || q.options?.map((_, k) => k);
    box.innerHTML = fullQuestionHtml(q, it.resp, 'review', order, 'r' + d.dataset.i) +
      (q.explanation ? `<div class="explain"><b>Lời giải:</b><br>${rich(q.explanation, q.ctx)}</div>` : '');
    renderMath(box);
  }));
}

// ---------- Lịch sử ----------
function renderHistory() {
  const { sessions } = loadStore();
  $('#history-list').innerHTML = sessions.length ? `
    <table class="data clickable"><thead><tr><th>Ngày</th><th>Section</th><th>Điểm</th><th>Thời gian</th></tr></thead><tbody>
    ${sessions.map((s, i) => [s, i]).reverse().map(([s, i]) => `
      <tr data-i="${i}"><td>${new Date(s.date).toLocaleString('vi-VN')}</td><td>${SECTION_NAMES[s.section]}</td>
      <td>${s.correct}/${s.total} (${Math.round(100 * s.correct / s.total)}%)</td><td>${fmt(s.elapsed)}</td></tr>`).join('')}
    </tbody></table><p class="muted">Bấm vào một dòng để xem lại bài.</p>` : '<p class="muted">Chưa có bài nào.</p>';

  const agg = {};
  for (const s of sessions) for (const it of s.items) {
    const a = agg[it.type] ??= { n: 0, ok: 0, time: 0 };
    a.n++; a.ok += it.ok; a.time += it.time;
  }
  $('#history-stats').innerHTML = Object.keys(agg).length ? `
    <table class="data"><thead><tr><th>Dạng</th><th>Số lượt</th><th>Đúng</th><th>TB thời gian</th></tr></thead><tbody>
    ${Object.entries(agg).map(([t, a]) => `<tr><td>${t}</td><td>${a.n}</td><td>${Math.round(100 * a.ok / a.n)}%</td><td>${fmt(a.time / a.n)}</td></tr>`).join('')}
    </tbody></table>` : '<p class="muted">Chưa có dữ liệu.</p>';
}

$('#history-list').onclick = e => {
  const tr = e.target.closest('tr[data-i]');
  if (!tr) return;
  renderResults(loadStore().sessions[+tr.dataset.i]);
  show('results');
};
$('#btn-export').onclick = () => {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(loadStore(), null, 1)], { type: 'application/json' }));
  a.download = `gmat-history-${new Date().toISOString().slice(0, 10)}.json`;
  a.click();
};
$('#file-import').onchange = async e => {
  const f = e.target.files[0];
  e.target.value = '';
  if (!f) return;
  try {
    const incoming = JSON.parse(await f.text());
    const store = loadStore();
    const seen = new Set(store.sessions.map(s => s.date));
    const add = (incoming.sessions || []).filter(s => !seen.has(s.date));
    store.sessions.push(...add);
    store.sessions.sort((a, b) => a.date.localeCompare(b.date));
    saveStore(store);
    alert(`Đã nhập ${add.length} bài làm.`);
    renderHistory();
  } catch (err) {
    alert('File không hợp lệ: ' + err.message);
  }
};
$('#btn-clear').onclick = () => {
  if (confirm('Xoá toàn bộ lịch sử làm bài? (nên Xuất JSON trước)')) { saveStore({ sessions: [] }); renderHistory(); }
};

// ---------- Khởi động ----------
(async () => {
  $('#bank-info').textContent = 'Đang tải đề...';
  await loadBank();
  renderBankInfo();
  renderFilters();
  show('setup');
})();
