(function () {
'use strict';
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
const REPO = 'https://github.com/fmsabisai/JEDS-Excel-Skills-Camp';

/* ---------- progress, kept in this browser only ---------- */
const KEY = 'jeds-excel-camp'; let done = {};
try { done = JSON.parse(localStorage.getItem(KEY)) || {}; } catch (e) { /* private mode: progress lasts for this visit */ }
const mark = id => { done[id] = 1; try { localStorage.setItem(KEY, JSON.stringify(done)); } catch (e) { } };
const tasksOf = l => [...l.blocks.filter(b => b.pid).map(b => b.pid), ...l.blocks.filter(b => b.lab).flatMap(b => b.lab.targets.map(t => `${b.lab.id}:${t.cell}`)), ...l.quiz.map((q, i) => `${l.id}q${i}`)];
const pct = l => { const t = tasksOf(l); return Math.round(100 * t.filter(x => done[x]).length / t.length); };

/* ---------- shared page frame ---------- */
const page = document.body.dataset.page;
const nav = [['index.html#start', 'Start here', ''], ['index.html#lessons', 'Lessons', ''], ['index.html#workbooks', 'Workbooks', ''], ['books.html', 'Books and PDFs', 'books'], ['reference.html', 'Function finder', 'reference']];
$('header').innerHTML = `<div class="wrap"><a class="site" href="index.html">JEDS Excel<br>Skills Camp</a><nav aria-label="Main">${nav.map(n => `<a href="${n[0]}"${n[2] === page ? ' aria-current="page"' : ''}>${n[1]}</a>`).join('')}</nav><img class="logo" src="assets/img/unam-logo.png" width="466" height="155" alt="UNAM, University of Namibia"></div>`;
$('footer').innerHTML = `<div class="wrap"><div><p class="pal">Eng. José Eduardo dos Santos Campus, Ongwediva</p><p>Practice material for engineering students. It supports your modules and does not replace your lecturer, your prescribed books or a design code.</p></div><div><p><a href="${REPO}">Source on GitHub</a></p><p><a href="index.html#sources">Sources and credits</a></p></div></div>`;

/* ---------- spreadsheet lab ---------- */
function show(v, f) {
  if (v === null || v === undefined) return '';
  if (XL.isErr(v)) return v.c; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (typeof v === 'string') return v;
  if (f === 'e') return v.toExponential(2).replace('e', 'E');
  if (typeof f === 'number') { const s = v.toLocaleString('en-US', { minimumFractionDigits: f, maximumFractionDigits: f }); return /^-0(\.0*)?$/.test(s) ? s.slice(1) : s; }
  const a = Math.abs(v); if (a && (a < 1e-4 || a >= 1e9)) return v.toExponential(3).replace('e', 'E');
  return (+v.toPrecision(6)).toLocaleString('en-US', { maximumFractionDigits: 8 });
}
const WHY = {
  empty: () => 'Type a formula first.',
  syntax: r => `Excel could not read this formula. ${r.msg}.`,
  wrong: () => 'Not yet. Check the units, the brackets and which cells you used.',
  copy: r => `The first cell is right, but ${r.at} is wrong after copying. Which reference needs a $?`,
  fragile: () => 'Right for the numbers shown, but wrong when the inputs change. Use cell references instead of typed values.'
};
let uid = 0;
function mountLab(el, lab, demo) {
  const id = 'lab' + (++uid), cells = Object.assign({}, lab.cells), ans = {}, shown = {};
  const zone = {}; lab.targets.forEach(t => XL.expand(t.spill || t.fill || t.cell).forEach(a => zone[a] = t));
  const all = [...Object.keys(cells), ...Object.keys(zone)].map(XL.parseAddr), R = Math.max(...all.map(p => p.r)), C = Math.max(...all.map(p => p.c));
  let sel = null, last = null, drag = null;
  el.className = 'lab';
  el.innerHTML = `<div class="hd"><h3>${esc(lab.title)}</h3><p>${esc(lab.task)}</p></div>
  <div class="fbar"><output aria-live="off"></output><input id="${id}" aria-label="Formula bar" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false"><button type="button" title="Add or change $ (F4)" aria-label="Add or change dollar signs">$</button></div>
  <div class="gridbox"><table class="sheet"><thead><tr><th></th>${Array.from({ length: C }, (_, c) => `<th scope="col">${XL.colName(c + 1)}</th>`).join('')}</tr></thead><tbody>${Array.from({ length: R }, (_, r) => `<tr><th scope="row">${r + 1}</th>${Array.from({ length: C }, (_, c) => { const a = XL.addr(r + 1, c + 1), t = zone[a], n = typeof cells[a] === 'number'; return `<td data-a="${a}" class="${t ? (t.cell === a ? 'tg' : 'fz') : n ? 'in' : ''}"${(t && t.cell === a) || n ? ' tabindex="0"' : ''}></td>`; }).join('')}</tr>`).join('')}</tbody></table></div>
  ${demo ? '<div class="pic"></div>' : `<ul class="tasks">${lab.targets.map(t => `<li data-t="${t.cell}"><span class="s">○</span><span><b>${esc(t.fill || t.spill || t.cell)}</b> ${esc(t.ask)}</span><p class="m" role="status"></p></li>`).join('')}</ul><div class="ft"><button type="button" class="btn" data-do="check">Check</button><button type="button" class="btn alt" data-do="hint">Hint</button><button type="button" class="btn alt" data-do="answer">Show answer</button><button type="button" class="btn alt" data-do="reset">Reset</button></div>`}`;
  const bar = $('input', el), name = $('output', el), td = {}; $$('td', el).forEach(d => td[d.dataset.a] = d);
  const target = a => zone[a] && lab.targets.find(t => t === zone[a]);
  const fmt = a => lab.fmt && (a in lab.fmt ? lab.fmt[a] : typeof cells[a] === 'number' ? undefined : lab.fmt['*']);
  function calc() {
    const c = Object.assign({}, cells);
    for (const t of lab.targets) if (ans[t.cell]) { const v = ans[t.cell], n = v[0] !== '=' && v.trim() !== '' && !isNaN(v) ? +v : v; XL.fillCells(c, t, n); }
    const S = new XL.Sheet(c);
    for (const a in td) { const v = S.get(a); td[a].textContent = show(v, fmt(a)); td[a].classList.toggle('num', typeof v === 'number'); td[a].classList.toggle('er', XL.isErr(v)); }
    if (demo) demo($('.pic', el), S);
  }
  function select(a, focus) {
    if (sel) td[sel].classList.remove('sel'); const t = target(a); if (t) a = t.cell;
    sel = a; last = null; td[a].classList.add('sel'); name.textContent = a;
    bar.value = t ? ans[a] || '' : cells[a] === undefined ? '' : cells[a]; bar.readOnly = !t && typeof cells[a] !== 'number';
    bar.placeholder = t ? 'Type your formula, starting with =' : ''; if (focus) bar.focus({ preventScroll: true });
  }
  function commit() {
    const t = target(sel);
    if (t) { if (bar.value.trim()) ans[sel] = bar.value.trim(); else delete ans[sel]; }
    else if (typeof cells[sel] === 'number') { const v = parseFloat(bar.value.replace(',', '.')); if (!isNaN(v)) cells[sel] = v; }
    calc();
  }
  function say(t, cls, msg) { const li = $(`[data-t="${t.cell}"]`, el); $('.s', li).textContent = cls === 'ok' ? '✔' : cls === 'no' ? '✘' : '○'; $('.s', li).className = 's ' + cls; const m = $('.m', li); m.className = 'm ' + cls; m.textContent = msg; }
  function check(t) {
    const v = ans[t.cell], r = XL.grade(lab, t, v && v[0] !== '=' && !isNaN(v) ? +v : v);
    if (r.ok) { say(t, 'ok', shown[t.cell] ? 'Correct. Now try it again without the answer.' : 'Correct, also with other inputs.'); if (!shown[t.cell]) { mark(`${lab.id}:${t.cell}`); document.dispatchEvent(new Event('progress')); } }
    else say(t, 'no', WHY[r.why](r)); return r.ok;
  }
  function insert(txt, replace) { const s = replace ? last.s : bar.selectionStart, e = replace ? last.e : bar.selectionEnd; bar.setRangeText(txt, s, e, 'end'); last = { s, e: s + txt.length }; commit(); }
  function dollar() {
    const v = bar.value, pos = bar.selectionStart; let m; const re = /\$?[A-Za-z]{1,3}\$?\d+/g;
    while ((m = re.exec(v))) if (pos >= m.index && pos <= m.index + m[0].length) {
      const p = /(\$?)([A-Za-z]+)(\$?)(\d+)/.exec(m[0]), k = (p[1] ? 2 : 0) + (p[3] ? 1 : 0), n = { 0: ['$', '$'], 3: ['', '$'], 1: ['$', ''], 2: ['', ''] }[k], x = n[0] + p[2].toUpperCase() + n[1] + p[4];
      bar.setRangeText(x, m.index, m.index + m[0].length, 'end'); last = null; commit(); bar.focus(); return;
    }
    bar.focus();
  }
  el.addEventListener('pointerdown', e => {
    const d = e.target.closest('td'); if (!d) return; const a = d.dataset.a;
    if (document.activeElement === bar && bar.value[0] === '=' && a !== sel && target(sel)) {
      const before = bar.value.slice(0, bar.selectionStart), again = last && last.e === bar.selectionStart && !target(a);
      if (again || /[=(,;+\-*/^&<>:{]\s*$/.test(before)) { e.preventDefault(); insert(a, again); drag = a; return; }
    }
    if (zone[a] || typeof cells[a] === 'number') { e.preventDefault(); select(a, true); }
  });
  el.addEventListener('pointerover', e => { const d = e.target.closest('td'); if (drag && d && e.buttons && d.dataset.a !== drag) insert(`${drag}:${d.dataset.a}`, true); });
  addEventListener('pointerup', () => drag = null);
  bar.addEventListener('input', () => { last = null; commit(); });
  bar.addEventListener('keydown', e => {
    if (e.key === 'F4') { e.preventDefault(); dollar(); }
    if (e.key === 'Enter') { e.preventDefault(); commit(); const t = target(sel); if (t && !demo && check(t)) { const n = lab.targets.find(x => !ans[x.cell]); if (n) select(n.cell, true); } }
  });
  el.addEventListener('keydown', e => { const d = e.target.closest('td'); if (d && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); select(d.dataset.a, true); } });
  $('.fbar button', el).addEventListener('pointerdown', e => { e.preventDefault(); dollar(); });
  $('.fbar button', el).addEventListener('click', e => { if (!e.detail) dollar(); });
  if (!demo) {
    $('.tasks', el).addEventListener('click', e => { const li = e.target.closest('li'); if (li) select(li.dataset.t, true); });
    $('.ft', el).addEventListener('click', e => {
      const k = e.target.dataset.do; if (!k) return; let t = target(sel) || lab.targets[0];
      if (k === 'check') { const tried = lab.targets.filter(x => ans[x.cell]); (tried.length ? tried : [t]).forEach(check); }
      if (k === 'hint') { select(t.cell); say(t, '', t.hint); }
      if (k === 'answer') { shown[t.cell] = 1; ans[t.cell] = t.f; select(t.cell); calc(); say(t, '', `One way to write it: ${t.f}`); }
      if (k === 'reset') { Object.assign(cells, lab.cells); for (const x in ans) delete ans[x]; for (const x in shown) delete shown[x]; lab.targets.forEach(x => say(x, '', '')); select(lab.targets[0].cell); calc(); }
    });
    lab.targets.forEach(t => { if (done[`${lab.id}:${t.cell}`]) say(t, 'ok', 'Solved earlier.'); });
    select(lab.targets[0].cell);
  } else { lab.targets.forEach(t => ans[t.cell] = t.f); select('B7'); }
  calc();
}

/* ---------- home ---------- */
function beam(el, S) {
  const d = S.get('B7'), lim = S.get('B8'), L = S.get('B2'), ok = typeof d === 'number' && typeof lim === 'number', bad = !ok || d > lim;
  const sag = ok ? Math.min(64, 26 * d / lim) : 0, y = 52, col = bad ? '#da291c' : '#6d6f71';
  const curve = o => { let p = ''; for (let i = 0; i <= 40; i++) { const x = i / 40, s = 3.2 * (x - 2 * x ** 3 + x ** 4); p += `${i ? 'L' : 'M'}${50 + 500 * x} ${y + o + sag * s}`; } return p; };
  const arrows = Array.from({ length: 11 }, (_, i) => { const x = 50 + 50 * i, t = i / 10, s = 3.2 * (t - 2 * t ** 3 + t ** 4); return `<path d="M${x} 14V${y + sag * s - 11}" stroke="#373737" stroke-width="2"/><path d="M${x - 5} ${y + sag * s - 15}l5 8 5-8z" fill="#373737"/>`; }).join('');
  el.innerHTML = `<svg viewBox="0 0 600 190" role="img" aria-label="Beam under a uniform load, sagging as the inputs change" style="display:block;width:100%"><path d="M50 14H550" stroke="#373737" stroke-width="3"/>${arrows}<path d="${curve(0)}" fill="none" stroke="${col}" stroke-width="14"/><path d="${curve(-5)}" fill="none" stroke="#fff" stroke-opacity=".35" stroke-width="3"/><path d="M50 62l-17 28h34zM550 62l-17 28h34z" fill="#f0b323"/><path d="M24 92H76M524 92H576" stroke="#373737" stroke-width="4"/><path d="M50 142H550M50 134v16M550 134v16" stroke="#6d6f71" stroke-width="2"/><text x="300" y="168" text-anchor="middle" font-size="18" fill="#373737" font-family="Arial">Span ${esc(show(L))} m. ${ok ? (bad ? 'Too much sag: choose a stiffer section.' : 'Deflection is within the limit.') : 'Check the formula.'}</text></svg>`;
}
if (page === 'home') {
  mountLab($('#hero'), { title: 'Change the span and watch the beam', task: 'Click a grey cell, type a new value, and the sheet recalculates.', cells: { A1: 'Steel beam, uniform load', B1: 'Value', C1: 'Unit', A2: 'Span, L', B2: 6, C2: 'm', A3: 'Load, w', B3: 12, C3: 'kN/m', A4: 'Stiffness, E', B4: 200, C4: 'GPa', A5: 'Second moment, I', B5: 8000, C5: 'cm⁴', A6: 'Moment, wL²/8', C6: 'kN·m', A7: 'Deflection', C7: 'mm', A8: 'Limit, L/360', C8: 'mm' }, targets: [{ cell: 'B6', f: '=B3*B2^2/8' }, { cell: 'B7', f: '=5*B3*B2^4/(384*B4*B5*0.01)*1000' }, { cell: 'B8', f: '=B2*1000/360' }], fmt: { B6: 1, B7: 1, B8: 1 } }, beam);
  const row = (l, n) => { const p = pct(l); return `<a href="lesson.html?n=${l.id}"><span class="n">${n}</span><span><span class="t">${esc(l.title)}</span><br><small>${l.mins} min</small></span><span class="ring" style="--p:${p}" aria-label="${p}% done"><span>${p === 100 ? '✔' : p}</span></span></a>`; };
  $('#first').innerHTML = [['The computer', 0, 3], ['The Excel window', 3, 5], ['Your first results', 5, 8]].map(g => `<div><h3>${g[0]}</h3>${START.slice(g[1], g[2]).map((l, i) => row(l, g[1] + i + 1)).join('')}</div>`).join('');
  const groups = [...new Set(LESSONS.map(l => l.level))];
  $('#path').innerHTML = groups.map(g => `<div><h3>${g}</h3>${LESSONS.filter(l => l.level === g).map(l => row(l, l.id)).join('')}</div>`).join('');
  $('#books').innerHTML = '<tr><td>First steps</td><td><a href="workbooks/00-first-steps.xlsx" download>Practice file</a></td><td><a href="workbooks/solutions/00-first-steps-solutions.xlsx" download>Solutions</a></td></tr>' + LESSONS.map(l => `<tr><td>${l.id}. ${esc(l.title)}</td><td><a href="workbooks/${l.book}.xlsx" download>Practice file</a></td><td><a href="workbooks/solutions/${l.book}-solutions.xlsx" download>Solutions</a></td></tr>`).join('');
  $('#capin').textContent = CAPSTONE.intro;
  $('#briefs').innerHTML = CAPSTONE.briefs.map(b => `<div><h3>${b.t}</h3><strong>${b.h}</strong><p>${b.d}</p><ul>${b.need.map(n => `<li>${n}</li>`).join('')}</ul></div>`).join('');
  $('#rubric').innerHTML = CAPSTONE.rubric.map(r => `<div class="bar"><span>${r[0]}</span><i style="width:${r[1] / .3}%"></i><b>${r[1]}</b></div>`).join('');
  const seen = new Set(); $('#srclist').innerHTML = LESSONS.flatMap(l => l.reading).filter(r => !seen.has(r[1]) && seen.add(r[1])).map(r => `<li><a href="${r[1]}">${esc(r[0])}</a></li>`).join('');
}

/* ---------- lesson ---------- */
if (page === 'lesson') {
  const n = new URLSearchParams(location.search).get('n') || '1', every = [...START, ...LESSONS], l = every.find(x => String(x.id) === n) || LESSONS[0];
  const begin = START.includes(l), no = begin ? START.indexOf(l) + 1 : l.id;
  document.title = `${l.title} | JEDS Excel Skills Camp`;
  $('#top').innerHTML = `<div><p class="meta">${begin ? `First steps, ${no} of ${START.length}` : `Lesson ${no} of ${LESSONS.length}, ${l.level}`}, about ${l.mins} minutes</p><h1>${esc(l.title)}</h1><p class="lead">${esc(l.lead)}</p></div><ul aria-label="What you will be able to do">${l.outcomes.map(o => `<li>${esc(o)}</li>`).join('')}</ul>`;
  const main = $('#main'), toc = [], labs = [], prac = [];
  main.innerHTML = l.blocks.map((b, i) => {
    if (b.lab) { labs.push([i, b.lab]); toc.push([`b${i}`, 'Lab: ' + b.lab.title]); return `<div id="b${i}"></div>`; }
    if (b.pid) { prac.push([i, b]); return `<div id="b${i}"></div>`; }
    if (b.shot) return `<figure class="shot"><a href="assets/img/${b.shot}.png"><img src="assets/img/${b.shot}.png" width="1404" height="810" alt="${esc(b.alt)}" loading="lazy"></a><figcaption>${b.cap}</figcaption></figure>`;
    if (b.steps) return `<ol class="steps">${b.steps.map(s => `<li><span>${s}</span></li>`).join('')}</ol>`;
    if (b.tip) return `<div class="note"><b>Tip</b>${b.tip}</div>`; if (b.warn) return `<div class="note warn"><b>Watch out</b>${b.warn}</div>`;
    if (b.fig) return `<figure><img src="assets/img/${b.fig}.png" alt="${esc(b.cap)}" loading="lazy"><figcaption>${b.cap}</figcaption></figure>`;
    if (b.h) toc.push([`b${i}`, b.h]); return `${b.h ? `<h2 id="b${i}">${b.h}</h2>` : ''}${b.html.replace(/<table>/g, '<div class="scroll"><table>').replace(/<\/table>/g, '</table></div>')}`;
  }).join('') + `<h2 id="quiz">Check your understanding</h2><form class="quiz">${l.quiz.map((q, i) => `<fieldset data-q="${i}"><legend>${esc(q.q)}</legend>${q.o.map((o, j) => `<label><input type="radio" name="q${i}" value="${j}"><span>${esc(o)}</span></label>`).join('')}<p class="why" role="status"></p></fieldset>`).join('')}</form>${l.book ? `
  <h2 id="book">Now do it in Excel</h2><p>${begin ? 'This workbook has a shopping list, test marks and a monthly budget. A check beside every task tells you whether your answer is right.' : 'The workbook has the labs above as solved examples, then new problems with a check next to every task.'}</p><div class="btns"><a class="btn" href="workbooks/${l.book}.xlsx" download>Download practice file</a><a class="btn alt" href="workbooks/solutions/${l.book}-solutions.xlsx" download>Download solutions</a></div>` : ''}
  ${begin ? `<h2>Take it with you</h2><p>All eight steps are in the <a href="pdf/beginner-guide.pdf">beginner guide (PDF)</a>. You can print it or read it without internet.</p>${l.credit ? `<p class="credit"><b>Credits.</b> ${l.credit}</p>` : ''}` : `<h2>Read more</h2><ul>${(CHAPTERS[l.id] || []).map(c => `<li><a href="books/beginning-excel-2019.pdf#page=${c[1]}">Beginning Excel 2019, section ${c[0]} (PDF, page ${c[1]})</a></li>`).join('')}${l.reading.map(r => `<li><a href="${r[1]}">${esc(r[0])}</a></li>`).join('')}</ul>`}`;
  prac.forEach(([i, b]) => { const el = $('#b' + i), ok = () => { mark(b.pid); prog(); }; if (b.mouse) Beginner.mouse(el, b.mouse, ok); else if (b.keys) Beginner.keys(el, b.keys, ok); else Beginner.sim(el, b.sim, ok); });
  labs.forEach(([i, lab]) => mountLab($('#b' + i), lab));
  $('.quiz').addEventListener('change', e => { const f = e.target.closest('fieldset'), q = l.quiz[f.dataset.q], v = +e.target.value; $$('label', f).forEach((x, j) => { x.className = j === q.a && v === q.a ? 'r' : j === v && v !== q.a ? 'w' : ''; }); $('.why', f).textContent = v === q.a ? 'Correct. ' + q.why : 'Not this one. Try again.'; if (v === q.a) { mark(`${l.id}q${f.dataset.q}`); prog(); } });
  toc.push(['quiz', 'Quiz']); if (l.book) toc.push(['book', 'Excel workbook']);
  $('#side').innerHTML = `<div class="stick"><p><b id="prog"></b></p>${l.modules.length ? `<p>Supports: ${l.modules.map(esc).join('; ')}</p>` : ''}<div class="toc">${toc.map(t => `<a class="i" href="#${t[0]}">${t[1]}</a>`).join('')}</div></div>`;
  const prog = () => $('#prog').textContent = `${pct(l)}% of this ${begin ? 'step' : 'lesson'} done`; prog(); document.addEventListener('progress', prog);
  const at = every.indexOf(l), p = every[at - 1], nx = every[at + 1];
  $('#pn').innerHTML = (p ? `<a class="btn alt" href="lesson.html?n=${p.id}">Back</a>` : '<span></span>') + (nx ? `<a class="btn" href="lesson.html?n=${nx.id}">Next: ${esc(nx.title)}</a>` : '<a class="btn" href="index.html#capstone">Start the capstone</a>');
  if (location.hash) { const h = document.getElementById(location.hash.slice(1)); if (h) h.scrollIntoView(); }
}

/* ---------- books and PDFs ---------- */
if (page === 'books') $('#shelf').innerHTML = BOOKS.map(b => `<article><img src="assets/img/cover-${b.file}.jpg" alt="Cover of ${esc(b.t)}" loading="lazy"><div><h3>${esc(b.t)}</h3><p>${esc(b.d)}</p>${b.parts.length ? `<p>Open at: ${b.parts.map(p => `<a href="books/${b.file}.pdf#page=${p[1]}">${p[0]}</a>`).join(', ')}</p>` : ''}<p><a class="btn" href="books/${b.file}.pdf" download>Download PDF, ${b.mb}</a></p><p class="credit">By ${esc(b.by)}. ${b.pages} pages. Licence: ${esc(b.lic)}. <a href="${b.url}">Original source</a></p></div></article>`).join('');

/* ---------- reference ---------- */
if (page === 'reference') {
  const cats = [...new Set(FUNCTIONS.map(f => f[1]))], q = $('#q'), c = $('#cat');
  c.innerHTML = '<option value="">All categories</option>' + cats.map(x => `<option>${x}</option>`).join('');
  const draw = () => { const w = q.value.trim().toLowerCase(), r = FUNCTIONS.filter(f => (!c.value || f[1] === c.value) && f.join(' ').toLowerCase().includes(w)); $('#fn').innerHTML = r.map(f => `<tr><td><b>${f[0]}</b></td><td><code>${esc(f[2])}</code></td><td>${esc(f[3])}${f[4] ? ` <small>(${f[4] === '365' ? 'Microsoft 365 only' : 'Excel ' + f[4]})</small>` : ''}</td></tr>`).join('') || '<tr><td colspan="3">No function matches. Try a shorter word, such as “round” or “loan”.</td></tr>'; };
  q.addEventListener('input', draw); c.addEventListener('change', draw); draw();
  $('#keys').innerHTML = SHORTCUTS.map(s => `<tr><td><kbd>${esc(s[0])}</kbd></td><td>${s[1]}</td></tr>`).join('');
  $('#errs').innerHTML = ERRORS.map(e => `<tr><td><b>${e[0]}</b></td><td>${e[1]} ${e[2]}</td></tr>`).join('');
}
})();
