'use strict';

// ---------- Hằng số ----------
const TYPES = ['PS', 'DS', 'CR', 'RC', 'TPA', 'TA', 'GI', 'MSR'];
const SECTIONS = [
  { n: 1, subject: 'Quantitative', minutes: 45 },
  { n: 2, subject: 'Data Insights & Verbal', minutes: 45 },
];
const TYPE_NAMES = {
  PS: 'Problem Solving', DS: 'Data Sufficiency', CR: 'Critical Reasoning', RC: 'Reading Comprehension',
  TPA: 'Two-Part Analysis', TA: 'Table Analysis', GI: 'Graphics Interpretation', MSR: 'Multi-Source Reasoning',
};
const OPT_COLS = ['a', 'b', 'c', 'd', 'e', 'f'];
const LETTERS = 'ABCDEF';
const DS_OPTIONS = [
  'Statement (1) ALONE is sufficient, but statement (2) alone is not sufficient.',
  'Statement (2) ALONE is sufficient, but statement (1) alone is not sufficient.',
  'BOTH statements TOGETHER are sufficient, but NEITHER statement ALONE is sufficient.',
  'EACH statement ALONE is sufficient.',
  'Statements (1) and (2) TOGETHER are NOT sufficient.',
];
const STORE_KEY = 'gmat-za-v1';

// ---------- Trạng thái ----------
const bank = { exams: [], byId: new Map(), errors: [] };
let run = null; // bài đang làm

const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];

// ---------- Lưu trữ (localStorage) ----------
function loadStore() {
  try { return JSON.parse(localStorage.getItem(STORE_KEY)) || { sessions: [] }; }
  catch { return { sessions: [] }; }
}
function saveStore(s) { localStorage.setItem(STORE_KEY, JSON.stringify(s)); }

// ---------- Đọc đề từ Excel ----------
// Mỗi sheet (không bắt đầu bằng "_", có cột type + question) là một đề.
// Sheet "stimuli" chứa bài đọc RC / tab MSR; các sheet còn lại là bảng số liệu cho [table:tên].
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
  const examSheets = [];
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false, blankrows: false });
    if (!rows.length) continue;
    const head = rows[0].map(h => String(h).trim().toLowerCase());
    const toObj = row => Object.fromEntries(head.map((h, i) => [h, String(row[i] ?? '').trim()]));
    if (name.trim().toLowerCase() === 'stimuli') {
      for (const r of rows.slice(1).map(toObj)) {
        if (!r.group) continue;
        (ctx.stimuli[r.group.toLowerCase()] ??= []).push({ title: r.title || 'Tab', content: r.content });
      }
    } else if (!name.startsWith('_') && head.includes('type') && head.includes('question')) {
      examSheets.push({ name, rows: rows.slice(1).map(toObj) });
    } else {
      ctx.tables[name.trim().toLowerCase()] = rows.map(r => r.map(c => String(c).trim()));
    }
  }
  for (const sh of examSheets) {
    const exam = { id: file + '/' + sh.name, name: sh.name, file, questions: [] };
    const seen = new Set();
    sh.rows.forEach((r, i) => {
      if (!r.question) return; // dòng chưa soạn
      try {
        const q = buildQuestion(r, ctx);
        q.no = r.no || String(i + 1);
        if (seen.has(q.no)) throw new Error(`no "${q.no}" bị trùng trong đề`);
        seen.add(q.no);
        exam.questions.push(q);
      } catch (e) {
        bank.errors.push(`${file} › ${sh.name} › dòng ${i + 2}: ${e.message}`);
      }
    });
    if (exam.questions.length) {
      bank.exams.push(exam);
      bank.byId.set(exam.id, exam);
    }
  }
}

function buildQuestion(r, ctx) {
  const type = r.type.toUpperCase();
  if (!TYPES.includes(type)) throw new Error(`type "${r.type}" không hợp lệ (dùng ${TYPES.join(', ')})`);
  const section = +r.section;
  if (!SECTIONS.some(s => s.n === section)) throw new Error(`section "${r.section}" không hợp lệ (dùng ${SECTIONS.map(s => s.n).join(' hoặc ')})`);
  const q = { type, section, group: (r.group || '').toLowerCase(), text: r.question, explanation: r.explanation || '', ctx };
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

// Phần câu hỏi. mode: 'exam' | 'review'. resp: mảng chỉ số đã chọn.
// Lựa chọn hiển thị dạng ô tròn như phiếu tô trắc nghiệm.
function questionHtml(q, resp, mode, name) {
  const review = mode === 'review';
  // Trạng thái ô tròn khi xem lại: right = chọn đúng, wrong = chọn sai, missed = đáp án đúng mà không chọn
  const state = (i, k) => q.answer[i] === k ? (resp?.[i] === k ? 'right' : 'missed') : (resp?.[i] === k ? 'wrong' : '');
  const bubble = (i, k, label, aria) => review
    ? `<span class="bubble ${state(i, k)}">${label}</span>`
    : `<input class="sr" type="radio" name="${name}-${i}" data-part="${i}" value="${k}"${resp?.[i] === k ? ' checked' : ''}${aria ? ` aria-label="${esc(aria)}"` : ''}><span class="bubble">${label}</span>`;
  const optCls = k => !review ? '' : q.answer[0] === k ? ' is-right' : resp?.[0] === k ? ' is-wrong' : '';
  let body = '';

  if (q.format === 'mcq') {
    body = '<div class="options">' + q.options.map((o, k) =>
      `<label class="opt${optCls(k)}">${bubble(0, k, LETTERS[k])}<span>${rich(o, q.ctx)}</span></label>`).join('') + '</div>';
  } else if (q.format === 'tpa') {
    body = '<table class="grid"><thead><tr>' + q.cols.map(c => `<th>${esc(c)}</th>`).join('') + '<th></th></tr></thead><tbody>' +
      q.options.map((o, k) => '<tr>' + [0, 1].map(i =>
        `<td class="pick"><label>${bubble(i, k, '', `${q.cols[i]}: ${o}`)}</label></td>`).join('') +
        `<td>${rich(o, q.ctx)}</td></tr>`).join('') + '</tbody></table>';
  } else if (q.format === 'yesno') {
    body = '<table class="grid"><thead><tr>' + q.labels.map(l => `<th>${esc(l)}</th>`).join('') + '<th></th></tr></thead><tbody>' +
      q.statements.map((s, i) => '<tr>' + [0, 1].map(k =>
        `<td class="pick"><label>${bubble(i, k, '', `${q.labels[k]}: ${s}`)}</label></td>`).join('') +
        `<td>${rich(s, q.ctx)}</td></tr>`).join('') + '</tbody></table>';
  }

  const blank = q.format !== 'gi' ? null : i => {
    const cls = !review ? '' : resp?.[i] === q.answer[i] ? 'right' : 'wrong';
    return `<select data-part="${i}" class="${cls}"${review ? ' disabled' : ''}><option value="">chọn</option>` +
      q.blanks[i].map((o, k) => `<option value="${k}"${resp?.[i] === k ? ' selected' : ''}>${esc(o)}</option>`).join('') +
      '</select>' + (review && resp?.[i] !== q.answer[i] ? ` <span class="fix">${esc(q.blanks[i][q.answer[i]])}</span>` : '');
  };

  return `<div class="question${review ? ' review' : ''}"><span class="qtype">${TYPE_NAMES[q.type]}</span>` +
    `<div class="qtext">${rich(q.text, q.ctx, blank)}</div>${body}</div>`;
}

function fullQuestionHtml(q, resp, mode, name) {
  const stim = stimulusHtml(q);
  const qh = questionHtml(q, resp, mode, name);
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
const pct = (a, b) => b ? Math.round(100 * a / b) : 0;
const fmt = ms => {
  const t = Math.max(0, Math.round(ms / 1000));
  return `${Math.floor(t / 60)}:${String(t % 60).padStart(2, '0')}`;
};

// ---------- Hộp thoại (thay alert/confirm) ----------
// dialog('...') → thông báo; dialog('...', { ok, cancel }) → hỏi xác nhận, trả về true/false.
function dialog(msg, { ok = 'OK', cancel = null } = {}) {
  const d = $('#dlg');
  if (d.open) d.close();
  $('#dlg-msg').textContent = msg;
  $('#dlg-ok').textContent = ok;
  $('#dlg-cancel').hidden = !cancel;
  if (cancel) $('#dlg-cancel').textContent = cancel;
  d.showModal();
  $('#dlg-ok').focus();
  return new Promise(resolve => {
    const done = v => { d.close(); resolve(v); };
    $('#dlg-ok').onclick = () => done(true);
    $('#dlg-cancel').onclick = () => done(false);
    d.oncancel = e => { e.preventDefault(); done(!cancel); };
  });
}

// ---------- Màn hình ----------
function show(id) {
  $$('.screen').forEach(s => s.hidden = s.id !== id);
  const inRun = id === 'exam' || id === 'break';
  document.body.classList.toggle('in-exam', id === 'exam');
  $('#nav').hidden = inRun;
  $('#brand').hidden = id === 'exam';
  $('#quizbar').hidden = id !== 'exam';
  $$('#nav [data-go]').forEach(b => b.toggleAttribute('aria-current', false));
  $(`#nav [data-go="${id === 'results' ? 'history' : id}"]`)?.setAttribute('aria-current', 'page');
  window.scrollTo(0, 0);
  if (id === 'home') renderHome();
  if (id === 'history') renderHistory();
}
$$('#nav [data-go]').forEach(b => b.onclick = () => show(b.dataset.go));

// ---------- Danh sách đề ----------
function lastSessionByExam() {
  const m = new Map();
  for (const s of loadStore().sessions) m.set(s.examId, s);
  return m;
}

function renderHome() {
  const err = $('#bank-errors');
  err.hidden = !bank.errors.length;
  err.innerHTML = `<h2>${bank.errors.length} dòng soạn sai, đã bị bỏ qua</h2><ul>` +
    bank.errors.map(e => `<li>${esc(e)}</li>`).join('') + '</ul>';

  $('#btn-random').hidden = !bank.exams.length;
  if (!bank.exams.length) {
    $('#random-note').textContent = '';
    $('#exam-list').innerHTML = '<p class="muted">Chưa có đề nào. Thêm file Excel vào thư mục data/ và khai báo trong data/manifest.json.</p>';
    return;
  }
  const last = lastSessionByExam();
  const fresh = bank.exams.filter(e => !last.has(e.id)).length;
  $('#random-note').textContent = fresh ? `Còn ${fresh}/${bank.exams.length} đề chưa làm` : 'Đã làm hết các đề';
  const count = (e, n) => e.questions.filter(q => q.section === n).length;
  $('#exam-list').innerHTML = `
    <table class="data register full"><thead><tr><th>Đề</th>${SECTIONS.map(s => `<th>Section ${s.n}</th>`).join('')}<th>Lần gần nhất</th><th></th></tr></thead><tbody>
    ${bank.exams.map(e => {
      const s = last.get(e.id);
      return `<tr><td><div class="exam-name">${esc(e.name)}</div><div class="muted small">${esc(e.file)}</div></td>
        ${SECTIONS.map(sec => `<td class="num">${count(e, sec.n)} câu</td>`).join('')}
        <td class="num">${s ? `${s.correct}/${s.total} đúng <span class="muted small">${new Date(s.date).toLocaleDateString('vi-VN')}</span>` : '<span class="muted">Chưa làm</span>'}</td>
        <td><button data-exam="${esc(e.id)}">Làm đề</button></td></tr>`;
    }).join('')}
    </tbody></table>`;
}

$('#exam-list').onclick = e => {
  const b = e.target.closest('button[data-exam]');
  if (b) startExam(bank.byId.get(b.dataset.exam));
};
$('#btn-random').onclick = () => {
  const last = lastSessionByExam();
  const fresh = bank.exams.filter(e => !last.has(e.id));
  const pool = fresh.length ? fresh : bank.exams;
  startExam(pool[Math.floor(Math.random() * pool.length)]);
};

// ---------- Làm bài ----------
const secLabel = s => `Section ${s.n}: ${s.subject}`;

function startExam(exam) {
  const secs = SECTIONS.map(s => ({
    ...s,
    items: exam.questions.filter(q => q.section === s.n).map(q => ({ q, resp: [], flag: false, time: 0 })),
  })).filter(s => s.items.length);
  run = { exam, secs, si: 0, idx: 0, date: new Date().toISOString() };
  startSection();
}

const curSec = () => run.secs[run.si];
const curItem = () => curSec().items[run.idx];

function startSection() {
  const sec = curSec();
  sec.start = Date.now();
  run.idx = 0;
  run.lastSwitch = sec.start;
  run.deadline = sec.start + sec.minutes * 60000;
  run.timerId = setInterval(tick, 1000);
  $('#btn-end').textContent = run.si === run.secs.length - 1 ? 'Nộp bài' : 'Kết thúc section';
  $('#bar-exam').textContent = run.exam.name;
  $('#bar-sec').textContent = secLabel(sec);
  show('exam');
  tick();
  renderCurrent();
}

function tick() {
  const left = run.deadline - Date.now();
  $('#timer').textContent = fmt(left);
  $('#timer').classList.toggle('low', left < 5 * 60000);
  if (left <= 0) {
    clearInterval(run.timerId);
    const name = secLabel(curSec());
    endSection();
    dialog(`Hết giờ ${name}.`);
  }
}

function switchTo(i) {
  const now = Date.now();
  curItem().time += now - run.lastSwitch;
  run.lastSwitch = now;
  run.idx = i;
  renderCurrent();
}

function renderCurrent() {
  const sec = curSec(), it = curItem();
  const area = $('#q-area');
  area.innerHTML = fullQuestionHtml(it.q, it.resp, 'exam', 'q');
  renderMath(area);
  $('#progress').textContent = `Câu ${run.idx + 1}/${sec.items.length}`;
  $('#btn-prev').disabled = run.idx === 0;
  $('#btn-next').disabled = run.idx === sec.items.length - 1;
  $('#btn-flag').setAttribute('aria-pressed', it.flag);
  renderPalette();
}

function renderPalette() {
  $('#palette').innerHTML = curSec().items.map((it, i) => {
    const done = isAnswered(it.q, it.resp);
    const label = `Câu ${i + 1}${done ? ', đã trả lời' : ''}${it.flag ? ', đã đánh dấu' : ''}`;
    return `<button data-i="${i}" class="${i === run.idx ? 'cur ' : ''}${it.flag ? 'flag' : ''}" aria-label="${label}"${i === run.idx ? ' aria-current="step"' : ''}>` +
      `<span class="bubble${done ? ' filled' : ''}">${i + 1}</span></button>`;
  }).join('');
  const items = curSec().items;
  const done = items.filter(it => isAnswered(it.q, it.resp)).length;
  const flagged = items.filter(it => it.flag).length;
  $('#palette-stats').textContent = `Đã trả lời ${done}/${items.length}` + (flagged ? `, đánh dấu ${flagged}` : '');
}

$('#q-area').addEventListener('change', e => {
  const el = e.target;
  if (el.dataset.part === undefined) return;
  curItem().resp[+el.dataset.part] = el.value === '' ? undefined : +el.value;
  renderPalette();
});
$('#palette').onclick = e => { const b = e.target.closest('button'); if (b) switchTo(+b.dataset.i); };
$('#btn-prev').onclick = () => switchTo(run.idx - 1);
$('#btn-next').onclick = () => switchTo(run.idx + 1);
$('#btn-flag').onclick = () => { const it = curItem(); it.flag = !it.flag; $('#btn-flag').setAttribute('aria-pressed', it.flag); renderPalette(); };
$('#btn-end').onclick = async () => {
  const left = curSec().items.filter(it => !isAnswered(it.q, it.resp)).length;
  const last = run.si === run.secs.length - 1;
  const msg = (left ? `Còn ${left} câu chưa trả lời. ` : '') +
    (last ? 'Nộp bài và xem kết quả?' : 'Kết thúc section này? Sau đó sẽ không quay lại được.');
  if (await dialog(msg, { ok: last ? 'Nộp bài' : 'Kết thúc section', cancel: 'Làm tiếp' })) {
    clearInterval(run.timerId);
    endSection();
  }
};
window.addEventListener('beforeunload', e => { if (run) e.preventDefault(); });

function endSection() {
  const sec = curSec();
  const now = Date.now();
  curItem().time += now - run.lastSwitch;
  sec.elapsed = Math.min(now - sec.start, sec.minutes * 60000);
  if (run.si === run.secs.length - 1) return finishExam();
  run.si++;
  const next = curSec();
  $('#break-title').textContent = `Xong Section ${sec.n}`;
  $('#break-text').textContent = `Tiếp theo là ${secLabel(next)}: ${next.items.length} câu trong ${next.minutes} phút. Đồng hồ bắt đầu chạy khi bấm nút bên dưới.`;
  $('#btn-next-section').textContent = `Bắt đầu Section ${next.n}`;
  show('break');
}
$('#btn-next-section').onclick = startSection;

function finishExam() {
  const sections = run.secs.map(s => ({
    n: s.n, name: secLabel(s), elapsed: s.elapsed,
    items: s.items.map(it => ({ no: it.q.no, type: it.q.type, resp: it.resp, ok: isCorrect(it.q, it.resp), time: it.time })),
  }));
  const all = sections.flatMap(s => s.items);
  const session = {
    date: run.date, examId: run.exam.id, examName: run.exam.name, sections,
    total: all.length, correct: all.filter(i => i.ok).length,
    elapsed: sections.reduce((a, s) => a + s.elapsed, 0),
  };
  const store = loadStore();
  store.sessions.push(session);
  saveStore(store);
  run = null;
  renderResults(session);
  show('results');
}

// ---------- Kết quả ----------
const touched = it => (it.resp || []).some(v => v !== undefined && v !== null);

function renderResults(s) {
  const exam = bank.byId.get(s.examId);
  const all = s.sections.flatMap(sec => sec.items);
  const byType = {};
  for (const it of all) {
    const b = byType[it.type] ??= { n: 0, ok: 0, time: 0 };
    b.n++; b.ok += it.ok; b.time += it.time;
  }
  const mark = it => it.ok ? 'right' : touched(it) ? 'wrong' : 'skipped';
  const el = $('#results');
  el.innerHTML = `
    <div class="page-head">
      <div class="grow">
        <h1>${esc(s.examName)}</h1>
        <p class="score-line num">${s.correct}/${s.total} câu đúng (${pct(s.correct, s.total)}%)</p>
        <p class="muted small">Làm ngày ${new Date(s.date).toLocaleString('vi-VN')}, tổng thời gian ${fmt(s.elapsed)}</p>
      </div>
      <button class="primary" data-home>Về danh sách đề</button>
    </div>
    <div class="panel">
      <div class="sheet-strip">
        ${s.sections.map((sec, si) => {
          const ok = sec.items.filter(i => i.ok).length;
          return `<div class="strip-row">
            <h3>${esc(sec.name)}<span class="num">${ok}/${sec.items.length} đúng trong ${fmt(sec.elapsed)}</span></h3>
            <div class="strip">${sec.items.map((it, i) =>
              `<button data-jump="${si}-${i}" aria-label="Xem lại câu ${i + 1}"><span class="bubble ${mark(it)}">${i + 1}</span></button>`).join('')}</div>
          </div>`;
        }).join('')}
        <div class="legend">
          <span><span class="bubble right"></span>Đúng</span>
          <span><span class="bubble wrong"></span>Sai</span>
          <span><span class="bubble skipped"></span>Bỏ trống</span>
        </div>
      </div>
    </div>
    <div>
      <h2>Theo dạng câu</h2>
      <table class="data"><thead><tr><th>Dạng</th><th>Đúng</th><th>Thời gian TB</th></tr></thead><tbody>
        ${Object.entries(byType).map(([t, b]) => `<tr><td>${TYPE_NAMES[t]}</td><td>${b.ok}/${b.n}</td><td>${fmt(b.time / b.n)}</td></tr>`).join('')}
      </tbody></table>
    </div>
    ${s.sections.map((sec, si) => `
    <div>
      <h2>${esc(sec.name)}</h2>
      <p class="muted small">Mở từng câu để xem lại đề, đáp án và lời giải.</p>
      ${sec.items.map((it, i) => `
        <details class="review-item" id="rv-${si}-${i}" data-s="${si}" data-i="${i}">
          <summary><span class="bubble ${mark(it)}">${i + 1}</span><span>${TYPE_NAMES[it.type]}</span><span class="time">${fmt(it.time)}</span></summary>
          <div class="detail"></div>
        </details>`).join('')}
    </div>`).join('')}`;
  $('[data-home]', el).onclick = () => show('home');
  $$('[data-jump]', el).forEach(b => b.onclick = () => {
    const d = $('#rv-' + b.dataset.jump);
    d.open = true;
    d.scrollIntoView({ block: 'start' });
  });
  $$('details', el).forEach(d => d.addEventListener('toggle', () => {
    const box = $('.detail', d);
    if (!d.open || box.innerHTML) return;
    const it = s.sections[+d.dataset.s].items[+d.dataset.i];
    const q = exam?.questions.find(x => x.no === it.no);
    if (!q) { box.innerHTML = '<p class="muted">Câu này không còn trong đề hiện tại.</p>'; return; }
    box.innerHTML = fullQuestionHtml(q, it.resp, 'review', `r${d.dataset.s}-${d.dataset.i}`) +
      (q.explanation ? `<div class="explain"><h3>Lời giải</h3>${rich(q.explanation, q.ctx)}</div>` : '');
    renderMath(box);
  }));
}

// ---------- Lịch sử ----------
function renderHistory() {
  const { sessions } = loadStore();
  const secScore = (s, n) => {
    const sec = s.sections.find(x => x.n === n);
    return sec ? `${sec.items.filter(i => i.ok).length}/${sec.items.length}` : '—';
  };
  $('#history-list').innerHTML = sessions.length ? `
    <table class="data full clickable"><thead><tr><th>Ngày</th><th>Đề</th><th>Tổng</th>${SECTIONS.map(s => `<th>Section ${s.n}</th>`).join('')}<th>Thời gian</th></tr></thead><tbody>
    ${sessions.map((s, i) => [s, i]).reverse().map(([s, i]) => `
      <tr data-i="${i}"><td>${new Date(s.date).toLocaleString('vi-VN')}</td><td>${esc(s.examName)}</td>
      <td>${s.correct}/${s.total} (${pct(s.correct, s.total)}%)</td>${SECTIONS.map(sec => `<td>${secScore(s, sec.n)}</td>`).join('')}
      <td>${fmt(s.elapsed)}</td></tr>`).join('')}
    </tbody></table><p class="muted small">Bấm vào một dòng để xem lại bài.</p>` : '<p class="muted">Chưa có bài nào. Làm xong một đề, kết quả sẽ hiện ở đây.</p>';

  const agg = {};
  for (const s of sessions) for (const sec of s.sections) for (const it of sec.items) {
    const a = agg[it.type] ??= { n: 0, ok: 0, time: 0 };
    a.n++; a.ok += it.ok; a.time += it.time;
  }
  $('#history-stats').innerHTML = Object.keys(agg).length ? `
    <table class="data"><thead><tr><th>Dạng</th><th>Số câu đã làm</th><th>Đúng</th><th>Thời gian TB</th></tr></thead><tbody>
    ${Object.entries(agg).map(([t, a]) => `<tr><td>${TYPE_NAMES[t]}</td><td>${a.n}</td><td>${pct(a.ok, a.n)}%</td><td>${fmt(a.time / a.n)}</td></tr>`).join('')}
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
    const key = s => s.date + '|' + s.examId;
    const seen = new Set(store.sessions.map(key));
    const add = (incoming.sessions || []).filter(s => s.sections && !seen.has(key(s)));
    store.sessions.push(...add);
    store.sessions.sort((a, b) => a.date.localeCompare(b.date));
    saveStore(store);
    dialog(`Đã nhập ${add.length} bài làm.`);
    renderHistory();
  } catch (err) {
    dialog('Không đọc được file này: ' + err.message);
  }
};
$('#btn-clear').onclick = async () => {
  if (await dialog('Xoá toàn bộ lịch sử làm bài? Nên xuất JSON để sao lưu trước.', { ok: 'Xoá lịch sử', cancel: 'Huỷ' })) {
    saveStore({ sessions: [] });
    renderHistory();
  }
};

// ---------- Khởi động ----------
(async () => {
  await loadBank();
  show('home');
})();
