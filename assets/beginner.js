/* Practice tools for beginners: a small Excel-like window, mouse practice and keyboard practice.
   window.Beginner.sim / mouse / keys mount into an element; `done` is called when a practice is finished. */
(function () {
'use strict';
const $ = (s, r) => r.querySelector(s), $$ = (s, r) => [...r.querySelectorAll(s)];
const esc = s => String(s).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
const ic = d => `<svg viewBox="0 0 20 20" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true">${d}</svg>`;
const I = { save: ic('<path d="M3 3h11l3 3v11H3zM6 3v5h7V3M6 17v-6h8v6"/>'), undo: ic('<path d="M7 4L3 8l4 4M3 8h9a4 4 0 010 8H8"/>'), paste: ic('<path d="M5 4h10v13H5zM8 2h4v4H8z"/>'), copy: ic('<path d="M3 3h9v11H3zM8 7h9v10H8z"/>'), l: ic('<path d="M3 5h14M3 10h8M3 15h12"/>'), c: ic('<path d="M3 5h14M6 10h8M4 15h12"/>'), r: ic('<path d="M3 5h14M9 10h8M5 15h12"/>'), bd: ic('<path d="M3 3h14v14H3zM10 3v14M3 10h14"/>') };
const TABS = ['File', 'Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Help'];
const LISTS = [['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'], ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']];

function sim(el, o, done) {
  const R = o.rows || 12, C = o.cols || 7, base = o.cells || {};
  let raw, st, w, sel, edit, undo, clip, step, log, drag = null, tourAt = -1, tabNow = 'Home';
  const btn = (cmd, label, inner, part) => `<button type="button" tabindex="-1" data-cmd="${cmd}" title="${label}" aria-label="${label}"${part ? ` data-part="${part}"` : ''}>${inner}</button>`;
  el.className = 'simbox';
  el.innerHTML = `<div class="coach"></div><div class="simscroll"><div class="sim" role="application" aria-label="Practice Excel window">
  <div class="tbar"><span class="qat" data-part="qat"><b class="xl">X</b>${btn('save', 'Save', I.save)}${btn('undo', 'Undo', I.undo)}</span><span class="ttl" data-part="title">${esc(o.file || 'Book1')} - Excel</span><span class="wbt" data-part="window"><i>&#8211;</i><i>&#9633;</i><i>&#10005;</i></span></div>
  <div class="tabs" data-part="tabs">${TABS.map(t => `<button type="button" tabindex="-1" data-tab="${t}">${t}</button>`).join('')}</div>
  <div class="ribbon" data-part="ribbon"><div class="home">
    <div class="g"><span>${btn('paste', 'Paste', I.paste)}${btn('copy', 'Copy', I.copy)}</span><small>Clipboard</small></div>
    <div class="g"><span>${btn('b', 'Bold', '<b>B</b>')}${btn('i', 'Italic', '<i>I</i>')}${btn('u', 'Underline', '<u>U</u>')}${btn('bd', 'All borders', I.bd)}${btn('fill', 'Fill colour', '<em class="fc"></em>')}</span><small>Font</small></div>
    <div class="g"><span>${btn('l', 'Align left', I.l)}${btn('c', 'Centre', I.c)}${btn('r', 'Align right', I.r)}</span><small>Alignment</small></div>
    <div class="g"><span>${btn('cur', 'Currency', 'N$')}${btn('pct', 'Percent', '%')}${btn('inc', 'More decimals', '.00&rarr;')}${btn('dec', 'Fewer decimals', '&larr;.0')}</span><small>Number</small></div>
    <div class="g"><span>${btn('sum', 'AutoSum', '&Sigma; <span>AutoSum</span>')}</span><small>Editing</small></div>
  </div><p class="other" hidden></p></div>
  <div class="fb"><output data-part="namebox">A1</output><span class="fx" aria-hidden="true">fx</span><input data-part="fbar" aria-label="Formula bar" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false"></div>
  <div class="gwrap"><table><colgroup><col style="width:38px">${Array.from({ length: C }, () => '<col>').join('')}</colgroup><thead><tr data-part="columns"><th></th>${Array.from({ length: C }, (_, i) => `<th>${XL.colName(i + 1)}<i class="rz" data-c="${i + 1}"></i></th>`).join('')}</tr></thead><tbody>${Array.from({ length: R }, (_, r) => `<tr><th data-part="rows">${r + 1}</th>${Array.from({ length: C }, (_, c) => `<td data-a="${XL.addr(r + 1, c + 1)}" data-part="cells"></td>`).join('')}</tr>`).join('')}</tbody></table>
  <div class="box" hidden><i class="fh" data-part="fillhandle"></i></div><input class="ed" aria-label="Cell editor" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false"></div>
  <div class="sbar"><span class="shs" data-part="sheets"><b>Sheet1</b> +</span></div>
  <div class="stat"><span data-part="status">Ready</span><span class="agg" data-part="aggregate"></span><span data-part="zoom">&#8211; &#9472;&#9472;&#9646;&#9472;&#9472; + 100%</span></div></div></div>`;
  const S = $('.sim', el), ed = $('.ed', el), fb = $('.fb input', el), nm = $('output', el), box = $('.box', el), coach = $('.coach', el), wrap = $('.gwrap', el), td = {};
  $$('td', S).forEach(d => td[d.dataset.a] = d);
  const P = XL.parseAddr, A = XL.addr, clampR = r => Math.max(1, Math.min(R, r)), clampC = c => Math.max(1, Math.min(C, c));
  const rect = () => { const a = P(sel.a), b = P(sel.b); return { r1: Math.min(a.r, b.r), r2: Math.max(a.r, b.r), c1: Math.min(a.c, b.c), c2: Math.max(a.c, b.c) }; };
  const list = () => { const q = rect(), out = []; for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) out.push(A(r, c)); return out; };
  const rng = () => { const q = rect(); return q.r1 === q.r2 && q.c1 === q.c2 ? A(q.r1, q.c1) : `${A(q.r1, q.c1)}:${A(q.r2, q.c2)}`; };
  let sheet;
  function reset() { raw = Object.assign({}, base); st = JSON.parse(JSON.stringify(o.styles || {})); w = Array.from({ length: C + 1 }, (_, i) => (o.widths || {})[i] || 88); sel = { a: 'A1', b: 'A1' }; edit = null; undo = []; clip = null; step = 0; log = {}; tabNow = 'Home'; draw(); showCoach(); }
  const snap = () => { undo.push(JSON.stringify([raw, st, w])); if (undo.length > 60) undo.shift(); };
  function text(a) {
    const v = sheet.get(a), s = st[a] || {}; if (v === null) return ''; if (XL.isErr(v)) return v.c; if (typeof v !== 'number') return v === true ? 'TRUE' : v === false ? 'FALSE' : v;
    const d = s.d; let t; if (s.f === 'cur') t = 'N$ ' + v.toLocaleString('en-US', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 }); else if (s.f === 'pct') t = (v * 100).toLocaleString('en-US', { minimumFractionDigits: d ?? 0, maximumFractionDigits: d ?? 0 }) + '%'; else t = d === undefined ? String(+v.toPrecision(9)) : v.toFixed(d);
    return t.length * 8.2 + 8 > w[P(a).c] ? '#'.repeat(Math.max(2, Math.floor(w[P(a).c] / 10))) : t;
  }
  function place() {
    const q = rect(), a = td[A(q.r1, q.c1)], z = td[A(q.r2, q.c2)]; box.hidden = false;
    Object.assign(box.style, { left: a.offsetLeft - 1 + 'px', top: a.offsetTop - 1 + 'px', width: z.offsetLeft + z.offsetWidth - a.offsetLeft + 1 + 'px', height: z.offsetTop + z.offsetHeight - a.offsetTop + 1 + 'px' });
    const t = td[sel.a]; Object.assign(ed.style, { left: t.offsetLeft + 'px', top: t.offsetTop + 'px', width: Math.max(t.offsetWidth, edit ? edit.t.length * 9 + 16 : 0) + 'px', height: t.offsetHeight + 'px' }); ed.classList.toggle('on', !!edit);
  }
  function draw() {
    sheet = new XL.Sheet(raw); $$('col', S).forEach((c, i) => { if (i) c.style.width = w[i] + 'px'; }); $('table', S).style.width = 38 + w.slice(1).reduce((x, y) => x + y, 0) + 'px';
    for (const a in td) { const s = st[a] || {}, v = sheet.get(a), d = td[a]; d.textContent = text(a); d.className = [s.b && 'b', s.i && 'i', s.u && 'u', s.bd && 'bd', s.fill && 'fill', 'al' + (s.al || (typeof v === 'number' ? 'r' : 'l'))].filter(Boolean).join(' '); }
    const q = rect(), many = q.r1 !== q.r2 || q.c1 !== q.c2; list().forEach(a => { if (a !== sel.a) td[a].classList.add('insel'); });
    $$('thead th', S).forEach((h, i) => h.classList.toggle('hot', i >= q.c1 && i <= q.c2)); $$('tbody th', S).forEach((h, i) => h.classList.toggle('hot', i + 1 >= q.r1 && i + 1 <= q.r2));
    nm.textContent = sel.a; fb.value = edit ? edit.t : raw[sel.a] ?? '';
    const ns = list().map(a => sheet.get(a)).filter(v => typeof v === 'number'), cnt = list().filter(a => sheet.get(a) !== null).length, sm = ns.reduce((x, y) => x + y, 0);
    $('.agg', S).textContent = many && cnt > 1 ? (ns.length ? `Average: ${+(sm / ns.length).toPrecision(6)}   ` : '') + `Count: ${cnt}` + (ns.length ? `   Sum: ${+sm.toPrecision(9)}` : '') : '';
    $('[data-part="status"]', S).textContent = edit ? (edit.f2 ? 'Edit' : 'Enter') : 'Ready';
    $$('[data-tab]', S).forEach(t => t.classList.toggle('on', t.dataset.tab === tabNow)); $('.home', S).hidden = tabNow !== 'Home'; const ot = $('.other', S); ot.hidden = tabNow === 'Home'; ot.textContent = (o.tabText || window.TABTEXT || {})[tabNow] || '';
    place(); test();
  }
  const view = () => ({ v: a => sheet.get(a), raw: a => raw[a], s: a => st[a] || {}, sel: rng(), at: sel.a, w, log, editing: !!edit, tab: tabNow });
  function test() { if (tourAt < 0 && o.missions && step < o.missions.length && !edit) { let n = 0; while (step < o.missions.length && o.missions[step].ok(view())) { step++; n++; log = {}; if (n) break; } if (n) showCoach(true); } }
  function showCoach(good) {
    if (o.tour) return tour();
    if (!o.missions) { coach.innerHTML = '<p><b>Free practice.</b> Try anything. You cannot break it.</p>'; return; }
    const m = o.missions[step];
    coach.innerHTML = m ? `<p class="cnt">${good ? '<span class="yes">&#10004; Well done.</span> ' : ''}Step ${step + 1} of ${o.missions.length}</p><p class="say" role="status">${m.say}</p><div class="btns"><button type="button" class="btn alt sm" data-c="help">Help me</button><button type="button" class="btn alt sm" data-c="again">Start again</button></div><p class="hp" role="status"></p>`
      : `<p class="say" role="status"><span class="yes">&#10004;</span> ${o.end || 'You finished this practice.'}</p><div class="btns"><button type="button" class="btn alt sm" data-c="again">Do it again</button></div>`;
    if (!m && done) done();
  }
  coach.addEventListener('click', e => { const c = e.target.dataset.c; if (c === 'again') reset(); if (c === 'help') { const m = o.missions[step]; $('.hp', coach).innerHTML = m.help || 'Read the step again slowly, then try.'; if (m.part) flash(m.part); } if (c === 'find') { tourAt = 0; tour(); } if (c === 'look') { tourAt = -1; tour(); } if (e.target.closest('[data-look]')) { const p = e.target.closest('[data-look]').dataset.look; showPart(p); } });
  function flash(p) { $$('.flash', S).forEach(x => x.classList.remove('flash')); const t = $$(`[data-part="${p}"]`, S); (p === 'cells' ? [td[sel.a]] : t).forEach(x => x && x.classList.add('flash')); const f = p === 'cells' ? td[sel.a] : t[0]; if (f) { const sc = $('.simscroll', el), r = f.getBoundingClientRect(), b = sc.getBoundingClientRect(); if (r.right > b.right || r.left < b.left) sc.scrollLeft += r.left - b.left - 30; } }
  /* ----- tour: first look, then find the parts yourself ----- */
  function tour() {
    const T = o.tour;
    if (tourAt < 0) { coach.innerHTML = `<p class="say">Click a name to see where it is, or click any part of the window below.</p><div class="names">${T.map((t, i) => `<button type="button" data-look="${t.part}"><b>${i + 1}</b> ${t.name}</button>`).join('')}</div><p class="hp" role="status"></p><div class="btns"><button type="button" class="btn sm" data-c="find">Test me: find the parts</button></div>`; return; }
    if (tourAt >= T.length) { coach.innerHTML = '<p class="say" role="status"><span class="yes">&#10004;</span> You found every part of the Excel window.</p><div class="btns"><button type="button" class="btn alt sm" data-c="look">Look again</button></div>'; tourAt = -1; if (done) done(); return; }
    coach.innerHTML = `<p class="cnt">Part ${tourAt + 1} of ${T.length}</p><p class="say" role="status">Click the <b>${T[tourAt].name}</b>.</p><p class="hp" role="status"></p><div class="btns"><button type="button" class="btn alt sm" data-c="look">Back to the names</button></div>`;
  }
  function showPart(p) { const t = o.tour.find(x => x.part === p); if (!t) return; flash(p); $$('[data-look]', coach).forEach(b => b.classList.toggle('on', b.dataset.look === p)); $('.hp', coach).innerHTML = `<b>${t.name}:</b> ${t.what}`; }
  if (o.tour) S.addEventListener('pointerdown', e => {
    let p = e.target.closest('[data-part]'); if (!p) return; let k = p.dataset.part; if (!o.tour.some(t => t.part === k)) { p = p.parentElement.closest('[data-part]'); k = p ? p.dataset.part : ''; }
    if (tourAt < 0) { showPart(k); return; }
    e.stopPropagation(); e.preventDefault(); const want = o.tour[tourAt];
    if (k === want.part) { flash(k); tourAt++; tour(); const h = $('.hp', coach); if (h) h.innerHTML = `<span class="yes">&#10004; Yes, that was the ${want.name}.</span>`; } else { const t = o.tour.find(x => x.part === k); $('.hp', coach).innerHTML = (t ? `You clicked this part: ${t.name}. ` : 'Not there. ') + 'Look for this: ' + want.what; }
  }, true);
  /* ----- editing ----- */
  function put(a, t) { t = t.trim(); if (t === '') delete raw[a]; else if (t[0] === '=') raw[a] = t; else { const n = t.replace(/^N?\$\s?/, '').replace(/,(?=\d{3}\b)/g, ''); if (/^-?\d*\.?\d+%$/.test(n)) { raw[a] = parseFloat(n) / 100; (st[a] = st[a] || {}).f = 'pct'; } else raw[a] = n !== '' && !isNaN(n) ? +n : t; } }
  function commit(dr, dc) { if (edit) { snap(); let t = edit.t; if (t[0] === '=') { const op = (t.match(/\(/g) || []).length - (t.match(/\)/g) || []).length; if (op > 0) t += ')'.repeat(op); } put(sel.a, t); log.typed = 1; edit = null; } ed.value = ''; if (dr || dc) { const p = P(sel.a); go(A(clampR(p.r + dr), clampC(p.c + dc))); } else draw(); }
  function go(a, ext) { sel = ext ? { a: sel.a, b: a } : { a, b: a }; draw(); }
  function begin(t, f2) { edit = { t, f2, pt: null }; ed.value = t; draw(); }
  const focus = () => ed.focus({ preventScroll: true });
  ed.addEventListener('input', () => { if (!edit) edit = { t: '', pt: null }; edit.t = ed.value; edit.pt = null; draw(); });
  fb.addEventListener('focus', () => { if (!edit) edit = { t: String(raw[sel.a] ?? ''), f2: 1, pt: null }; ed.value = edit.t; });
  fb.addEventListener('input', () => { const p = fb.selectionStart; if (!edit) edit = { t: '', f2: 1 }; edit.t = fb.value; edit.pt = null; ed.value = edit.t; draw(); fb.setSelectionRange(p, p); });
  function keys(e) {
    const k = e.key, ctl = e.ctrlKey || e.metaKey, p = P(sel.a);
    if (k === 'Enter') { e.preventDefault(); log.enter = 1; commit(e.shiftKey ? -1 : 1, 0); focus(); } else if (k === 'Tab') { if (!edit && !log.used) return; e.preventDefault(); log.tab = 1; commit(0, e.shiftKey ? -1 : 1); focus(); }
    else if (k === 'Escape') { if (edit) { e.preventDefault(); edit = null; ed.value = ''; log.esc = 1; draw(); focus(); } }
    else if (ctl && 'zcvb'.includes(k.toLowerCase()) && !(edit && 'cv'.includes(k.toLowerCase()))) { e.preventDefault(); cmd({ z: 'undo', c: 'copy', v: 'paste', b: 'b' }[k.toLowerCase()]); }
    else if (ctl && k.toLowerCase() === 's') { e.preventDefault(); cmd('save'); }
    else if (e.target === fb) return;
    else if (k === 'F2') { e.preventDefault(); begin(String(raw[sel.a] ?? ''), 1); log.f2 = 1; }
    else if ((k === 'Delete' || k === 'Backspace') && !edit) { e.preventDefault(); snap(); list().forEach(a => delete raw[a]); log.del = 1; draw(); }
    else if (/^Arrow/.test(k) && !(edit && edit.f2)) { e.preventDefault(); const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k]; if (edit) return commit(...d); log.arrow = 1; if (e.shiftKey) { const b = P(sel.b); go(A(clampR(b.r + d[0]), clampC(b.c + d[1])), true); } else go(A(clampR(p.r + d[0]), clampC(p.c + d[1]))); }
  }
  ed.addEventListener('keydown', keys); fb.addEventListener('keydown', keys);
  /* ----- mouse on the grid ----- */
  const cellAt = e => { const t = document.elementFromPoint(e.clientX, e.clientY); if (!t) return null; if (t.closest('.box,.ed') && wrap.contains(t)) { const b = wrap.getBoundingClientRect(), x = e.clientX - b.left + wrap.scrollLeft, y = e.clientY - b.top + wrap.scrollTop; return Object.keys(td).find(a => { const d = td[a]; return x >= d.offsetLeft && x < d.offsetLeft + d.offsetWidth && y >= d.offsetTop && y < d.offsetTop + d.offsetHeight; }); } const d = t.closest('td'); return d && S.contains(d) ? d.dataset.a : null; };
  function point(a, b) { const r = a === b ? a : (() => { const p = P(a), q = P(b); return A(Math.min(p.r, q.r), Math.min(p.c, q.c)) + ':' + A(Math.max(p.r, q.r), Math.max(p.c, q.c)); })(); edit.t = edit.t.slice(0, edit.pt.s) + r; ed.value = edit.t; draw(); }
  wrap.addEventListener('pointerdown', e => {
    if (e.target.classList.contains('rz')) { e.preventDefault(); drag = { k: 'w', c: +e.target.dataset.c, x: e.clientX, w0: w[+e.target.dataset.c] }; return; }
    if (e.target.classList.contains('fh')) { e.preventDefault(); drag = { k: 'fill', from: rect(), to: sel.b }; return; }
    if (e.target === ed && edit) return; const a = cellAt(e); if (!a) return; e.preventDefault(); log.used = 1;
    if (edit && edit.t[0] === '=' && a !== sel.a && (edit.pt || /[=(,;+\-*/^<>&:]\s*$/.test(edit.t))) { if (!edit.pt) edit.pt = { s: edit.t.length }; drag = { k: 'pt', a }; point(a, a); focus(); return; }
    if (edit) commit(0, 0); if (e.shiftKey) go(a, true); else go(a); log.click = 1; drag = { k: 'sel' }; focus();
  });
  wrap.addEventListener('dblclick', e => { if (e.target.classList.contains('rz')) { const c = +e.target.dataset.c; snap(); w[c] = Math.max(40, ...Object.keys(raw).filter(a => P(a).c === c).map(a => { const k = w[c]; w[c] = 9999; const t = text(a); w[c] = k; return String(t).length * 8.6 + 18; })); log.fit = 1; draw(); return; } const a = cellAt(e); if (a && !edit) { begin(String(raw[a] ?? ''), 1); log.dbl = 1; focus(); } });
  addEventListener('pointermove', e => {
    if (!drag) return; if (!e.buttons) { drag = null; return; }
    if (drag.k === 'w') { if (!drag.on) { if (e.clientX === drag.x) return; snap(); drag.on = 1; } w[drag.c] = Math.max(24, drag.w0 + e.clientX - drag.x); draw(); return; }
    const a = cellAt(e); if (!a) return;
    if (drag.k === 'sel' && a !== sel.b) go(a, true); if (drag.k === 'pt' && edit) point(drag.a, a);
    if (drag.k === 'fill') { const p = P(a), f = drag.from, down = Math.max(p.r - f.r2, 0) >= Math.max(p.c - f.c2, 0); sel = { a: A(f.r1, f.c1), b: down ? A(Math.max(p.r, f.r2), f.c2) : A(f.r2, Math.max(p.c, f.c2)) }; draw(); }
  });
  addEventListener('pointerup', () => { if (drag && drag.k === 'fill') fill(drag.from); if (drag && drag.k === 'w') log.width = 1; drag = null; });
  function fill(f) {
    const t = rect(); if (t.r2 === f.r2 && t.c2 === f.c2) return; snap(); const down = t.r2 > f.r2, n = down ? f.r2 - f.r1 + 1 : f.c2 - f.c1 + 1;
    const lines = down ? f.c2 - f.c1 + 1 : f.r2 - f.r1 + 1, end = down ? t.r2 - f.r1 + 1 : t.c2 - f.c1 + 1;
    for (let q = 0; q < lines; q++) { const at = i => down ? A(f.r1 + i, f.c1 + q) : A(f.r1 + q, f.c1 + i), src = Array.from({ length: n }, (_, i) => raw[at(i)]);
      const step2 = n > 1 && src.every(v => typeof v === 'number') ? src[1] - src[0] : null, li = typeof src[0] === 'string' && LISTS.find(L => L.some(x => x.toLowerCase() === src[0].toLowerCase()));
      for (let i = n; i < end; i++) { const s = src[i % n]; let v; if (step2 !== null) v = src[0] + step2 * i; else if (li) { const k = li.findIndex(x => x.toLowerCase() === src[n - 1].toLowerCase()); v = li[(k + i - n + 1) % li.length]; } else if (typeof s === 'string' && s[0] === '=') { const d = i - i % n; v = XL.translate(s, down ? d : 0, down ? 0 : d); } else v = s; if (v === undefined) delete raw[at(i)]; else raw[at(i)] = v; if (st[at(i % n)]) st[at(i)] = Object.assign({}, st[at(i % n)]); } }
    log.fill = 1; draw(); focus();
  }
  function cmd(c) {
    if (c === 'undo') { if (edit) { edit = null; ed.value = ''; } else { const u = undo.pop(); if (u) [raw, st, w] = JSON.parse(u); log.undo = 1; } return draw(); }
    if (edit && c !== 'sum') commit(0, 0);
    if (c === 'save') { log.save = 1; $('[data-part="status"]', S).textContent = 'Saved'; test(); return; }
    if (c === 'copy') { const q = rect(); clip = { q, c: list().map(a => [a, raw[a], st[a]]) }; log.copy = 1; $('[data-part="status"]', S).textContent = 'Copied. Click another cell, then Paste.'; test(); return; }
    if (c === 'paste') { if (!clip) return; snap(); const p = P(sel.a), dr = p.r - clip.q.r1, dc = p.c - clip.q.c1; clip.c.forEach(([a, v, s]) => { const x = P(a), n = A(x.r + dr, x.c + dc); if (!td[n]) return; if (v === undefined) delete raw[n]; else raw[n] = typeof v === 'string' && v[0] === '=' ? XL.translate(v, dr, dc) : v; if (s) st[n] = Object.assign({}, s); }); log.paste = 1; return draw(); }
    if (c === 'sum') { if (edit) return; const p = P(sel.a); let r = p.r - 1; const num = a => typeof sheet.get(a) === 'number'; while (r > 1 && sheet.get(A(r, p.c)) === null) r--; if (!num(A(r, p.c))) r = p.r - 1; while (r > 0 && num(A(r, p.c))) r--; let c1 = p.c - 1; while (c1 > 0 && num(A(p.r, c1))) c1--; const f = r < p.r - 1 ? `=SUM(${A(r + 1, p.c)}:${A(p.r - 1, p.c)})` : c1 < p.c - 1 ? `=SUM(${A(p.r, c1 + 1)}:${A(p.r, p.c - 1)})` : '=SUM('; log.autosum = 1; begin(f, 1); focus(); return; }
    snap(); const L = list(), first = st[sel.a] || {}; L.forEach(a => { const s = st[a] = Object.assign({}, st[a]); if ('biu'.includes(c) || c === 'bd' || c === 'fill') s[c] = !first[c]; else if ('lcr'.includes(c)) s.al = c; else if (c === 'cur' || c === 'pct') { s.f = c; delete s.d; } else { const now = s.d ?? (s.f === 'cur' ? 2 : s.f === 'pct' ? 0 : (String(+Number(sheet.get(a) || 0).toPrecision(9)).split('.')[1] || '').length); s.d = Math.max(0, Math.min(8, now + (c === 'inc' ? 1 : -1))); } }); draw();
  }
  S.addEventListener('mousedown', e => { if (e.target.closest('button')) e.preventDefault(); });
  S.addEventListener('click', e => { const b = e.target.closest('button'); if (!b || (o.tour && tourAt >= 0)) return; log.used = 1; if (b.dataset.tab) { tabNow = b.dataset.tab; draw(); } else { cmd(b.dataset.cmd); focus(); } });
  S.addEventListener('contextmenu', e => e.preventDefault());
  reset(); if (typeof ResizeObserver !== 'undefined') { const ro = new ResizeObserver(place); ro.observe(wrap); }
}

/* ---------- mouse practice ---------- */
function mouse(el, o, done) {
  const T = [['Move the pointer onto the yellow square and press the <b>left</b> button once. This is a <b>click</b>.', 'click'], ['Press the left button <b>twice, quickly</b>. Keep the mouse still. This is a <b>double-click</b>.', 'dbl'], ['Press the <b>right</b> button once. This is a <b>right-click</b>. It opens a menu of choices.', 'right'], ['Press the left button on the square and <b>hold it down</b>. Move the square into the grey box, then let go. This is <b>dragging</b>.', 'drag']];
  let i = 0; el.className = 'trainer'; el.innerHTML = '<p class="cnt"></p><p class="say" role="status"></p><div class="field"><div class="drop"></div><div class="tile" tabindex="0" role="button" aria-label="Practice square"></div></div><p class="hp" role="status"></p>';
  const tile = $('.tile', el), drop = $('.drop', el), field = $('.field', el), hp = $('.hp', el); let g = null;
  const spots = [[12, 25], [62, 45], [36, 12], [10, 40]];
  function show(msg) { hp.innerHTML = msg || ''; if (i >= T.length) { $('.cnt', el).textContent = ''; $('.say', el).innerHTML = '<span class="yes">&#10004;</span> You can now use every mouse action that Excel needs.'; field.innerHTML = '<button type="button" class="btn alt sm">Practise again</button>'; $('button', field).onclick = () => mouse(el, o, done); if (done) done(); return; } $('.cnt', el).textContent = `Exercise ${i + 1} of ${T.length}`; $('.say', el).innerHTML = T[i][0]; tile.style.left = spots[i][0] + '%'; tile.style.top = spots[i][1] + '%'; tile.style.transform = ''; drop.style.display = T[i][1] === 'drag' ? 'block' : 'none'; }
  const win = k => { if (T[i] && T[i][1] === k) { i++; show(i < T.length ? '<span class="yes">&#10004; Well done.</span>' : ''); return true; } };
  tile.addEventListener('click', () => { if (!win('click') && T[i] && T[i][1] === 'dbl') hp.textContent = 'That was one click. Try two, a little faster.'; else if (T[i] && T[i][1] === 'right') hp.textContent = hp.textContent || ''; });
  tile.addEventListener('dblclick', () => win('dbl')); field.addEventListener('contextmenu', e => { e.preventDefault(); if (e.target === tile && !win('right')) hp.textContent = 'That was the right button. Use the left one here.'; });
  tile.addEventListener('keydown', e => { if (e.key === 'Enter') { i++; show('Skipped with the keyboard.'); } });
  tile.addEventListener('pointerdown', e => { if (T[i] && T[i][1] === 'drag' && e.button === 0) { g = { x: e.clientX, y: e.clientY }; tile.setPointerCapture(e.pointerId); e.preventDefault(); } });
  tile.addEventListener('pointermove', e => { if (g) tile.style.transform = `translate(${e.clientX - g.x}px,${e.clientY - g.y}px)`; });
  tile.addEventListener('pointerup', e => { if (!g) return; g = null; const d = drop.getBoundingClientRect(); if (e.clientX > d.left && e.clientX < d.right && e.clientY > d.top && e.clientY < d.bottom) win('drag'); else { tile.style.transform = ''; hp.textContent = 'Almost. Hold the button down until the square is inside the box.'; } });
  show();
}

/* ---------- keyboard practice ---------- */
const KB = [['Esc:Escape', 'F1', 'F2', 'F3', 'F4', 'F5', 'F6', 'F7', 'F8', 'F9', 'F10', 'F11', 'F12', 'Del:Delete'], ['`', '1', '2', '3', '4', '5', '6', '7', '8', '9', '0', '-', '=', 'Backspace:Backspace:2'], ['Tab:Tab:1.5', 'Q', 'W', 'E', 'R', 'T', 'Y', 'U', 'I', 'O', 'P', '[', ']', '\\::1.5'], ['Caps Lock:CapsLock:1.8', 'A', 'S', 'D', 'F', 'G', 'H', 'J', 'K', 'L', ';', "'", 'Enter:Enter:2.2'], ['Shift:Shift:2.3', 'Z', 'X', 'C', 'V', 'B', 'N', 'M', ',', '.', '/', 'Shift:Shift:2.7'], ['Ctrl:Control:1.6', 'Alt:Alt:1.4', 'Space: :6', '←:ArrowLeft', '↑:ArrowUp', '↓:ArrowDown', '→:ArrowRight']];
const ABOUT = { Enter: 'Finish typing. In Excel it also moves you one cell down.', Tab: 'Moves to the next place. In Excel, one cell to the right.', Backspace: 'Removes the character to the left of the cursor.', Delete: 'Empties the selected cell in Excel.', Escape: 'Cancel. In Excel it throws away what you are typing.', Shift: 'Hold it for a capital letter or for the upper sign on a key.', CapsLock: 'Turns capitals on and off. If everything comes out in CAPITALS, press it once.', Control: 'Hold it and press another key for a shortcut. Ctrl + Z means undo.', Alt: 'Used with other keys for shortcuts.', ' ': 'Makes a space between words.', ArrowLeft: 'Moves left.', ArrowRight: 'Moves right.', ArrowUp: 'Moves up.', ArrowDown: 'Moves down.', F2: 'In Excel: change what is in the cell.', F1: 'Opens Help.', '=': 'Every calculation in Excel starts with this sign.', '-': 'Minus.', '/': 'Divide.', '8': 'With Shift, on most keyboards, this gives * for multiply.' };
function keys(el, o, done) {
  const L = o.lines; let i = 0; el.className = 'trainer';
  el.innerHTML = `<p class="cnt"></p><p class="say">Type this line, then press <kbd>Enter</kbd>:</p><p class="target"></p><input class="typein" aria-label="Type here" placeholder="Click here and type" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false"><p class="hp" role="status"></p><div class="kbs"><div class="kb">${KB.map(r => `<div>${r.map(k => { const [t, c, w] = k === ';' ? [';'] : k.split(':'); const code = c || t; return `<button type="button" tabindex="-1" data-k="${esc(code.length === 1 ? code.toLowerCase() : code)}" class="${ABOUT[code] ? 'imp' : ''}" style="flex:${w || 1}">${esc(t)}</button>`; }).join('')}</div>`).join('')}</div></div><p class="about" role="status">Press a key, or click one above, to read what it does. The yellow keys matter most in Excel.</p>`;
  const inp = $('.typein', el), tg = $('.target', el), hp = $('.hp', el), ab = $('.about', el);
  const paint = () => { const v = inp.value, t = L[i] || ''; tg.innerHTML = [...t].map((c, j) => `<span class="${j < v.length ? (v[j] === c ? 'g' : 'x') : j === v.length ? 'n' : ''}">${c === ' ' ? '&nbsp;' : esc(c)}</span>`).join(''); };
  const show = () => { if (i >= L.length) { $('.cnt', el).textContent = ''; tg.textContent = ''; $('.say', el).innerHTML = '<span class="yes">&#10004;</span> You typed every line, including the signs for formulas.'; inp.hidden = true; if (done) done(); return; } $('.cnt', el).textContent = `Line ${i + 1} of ${L.length}`; inp.value = ''; paint(); };
  inp.addEventListener('input', () => { paint(); const v = inp.value, t = L[i]; hp.textContent = t.startsWith(v) ? (v === t ? 'Correct. Now press Enter.' : '') : 'There is a mistake at the red letter. Press Backspace to remove it.'; });
  const tell = k => { const kk = k.length === 1 ? k.toLowerCase() : k; $$('.kb button', el).forEach(b => b.classList.toggle('dn', b.dataset.k === kk)); const t = ABOUT[k] || ABOUT[kk]; if (t) ab.innerHTML = `<b>${esc(k === ' ' ? 'Space bar' : { Control: 'Ctrl', Escape: 'Esc', CapsLock: 'Caps Lock' }[k] || k.replace('Arrow', 'Arrow '))}:</b> ${t}`; };
  inp.addEventListener('keydown', e => { tell(e.key); if (/^F\d/.test(e.key) || e.key === 'Tab' && !e.shiftKey && inp.value) e.preventDefault(); if (e.key === 'Enter') { e.preventDefault(); if (inp.value.trimEnd() === L[i]) { i++; hp.innerHTML = '<span class="yes">&#10004; Well done.</span>'; show(); } else hp.textContent = 'Not the same yet. Compare it with the line above.'; } });
  inp.addEventListener('keyup', () => setTimeout(() => $$('.dn', el).forEach(b => b.classList.remove('dn')), 250));
  $('.kb', el).addEventListener('click', e => { const b = e.target.closest('button'); if (b) { tell(b.dataset.k); } });
  show();
}
window.Beginner = { sim, mouse, keys };
})();
