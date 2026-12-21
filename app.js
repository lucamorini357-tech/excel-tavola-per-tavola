{
const { T, PIV, TAR, REG } = window.COURSE;
const X = window.XL;
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const DL = { 1: 'Base', 2: 'Allenamento', 3: 'Sfida' };
const DUR = ['60–75 min', '60 min', '75 min', '75 min', '75–90 min', '60–75 min', '60 min', '60–75 min', '45–60 min', '75–90 min', '90–120 min'];
const TITLES = [['Le basi', 'Celle, formule, $ e F4'], ['Somme e conteggi', 'SOMMA, MEDIA, CONTA'], ['Con condizioni', 'SOMMA.SE, CONTA.PIÙ.SE'], ['Logica', 'SE, PIÙ.SE, E/O, SE.ERRORE'], ['Cercare dati', 'CERCA.VERT, CERCA.X, INDICE'], ['Formattazione', 'Formati, regole, convalida'], ['Tabelle', 'Ctrl+T, filtri, totali'], ['Tabelle pivot', 'Righe, colonne, valori'], ['Grafici', 'Quale, come, pulizia'], ['Più fogli', 'Riferimenti tra fogli, ripasso SE e SOMMA.PIÙ.SE'], ['Progetto finale', 'La dashboard dello studio']];

/* ---------- state ---------- */
const KEY = 'excel-corso:' + (window.__UID || 'locale');
let S = { done: {}, inp: {}, misc: {} };
try { const o = JSON.parse(localStorage.getItem(KEY) || 'null'); if (o) S = Object.assign(S, o); } catch (e) {}
const save = () => { S.t = Date.now(); try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) {} if (window.__cloudSave) window.__cloudSave(S); };

/* ---------- index ---------- */
const EXI = {};
T.forEach((t, n) => t.ex.forEach((ex, i) => { EXI[ex.id] = { n, ex, i }; }));
const items = n => [...T[n].ex.map(e => e.id), ...T[n].quiz.map((_, i) => `q${n}-${i}`)];
const expand = r => { if (!r) return []; const [a, b] = r.split(':').map(X.splitRef); const o = []; for (let i = a.r; i <= b.r; i++) for (let c = a.c; c <= b.c; c++) o.push(X.colName(c) + i); return o; };
const baseCells = sh => { const c = {}; sh.rows.forEach((r, i) => r.forEach((v, j) => { if (v !== undefined) c[X.colName(j) + (i + 1)] = v; })); return Object.assign(c, sh.extra || {}); };
const SHEETS = {}; // celle degli altri fogli di ogni tavola: { n: { 'Registro': {A1:…}, … } }
T.forEach((t, n) => { SHEETS[n] = {}; ((t.sheet && t.sheet.others) || []).forEach(o => { SHEETS[n][o.name] = baseCells(o); }); });
const OTHER = (n, name) => ((T[n].sheet && T[n].sheet.others) || []).find(o => o.name === name);
const SNAP = {};
T.forEach(t => {
  if (!t.sheet) return;
  const cells = baseCells(t.sheet);
  for (const ex of t.ex) {
    if (ex.type && ex.type !== 'cf') continue;
    SNAP[ex.id] = { ...cells };
    if (ex.type === 'cf') continue;
    const t0 = X.splitRef(ex.target);
    for (const c of [ex.target, ...expand(ex.copy)]) { const o = X.splitRef(c); const r = X.run(X.shift(ex.sol, o.r - t0.r, o.c - t0.c), { cells, row: o.r, tables: t.sheet.tables, sheets: SHEETS[T.indexOf(t)] }); cells[c] = r.e ? '#' + r.e.code.replace('#', '') : r.v; }
  }
});

/* ---------- progress, nav, rooms ---------- */
function progress() {
  let all = 0, d = 0;
  T.forEach((t, n) => { const it = items(n); all += it.length; d += it.filter(k => S.done[k]).length; });
  $('progTxt').textContent = `${d} / ${all}`;
  $('progBar').style.width = (100 * d / all) + '%';
  $('rooms').innerHTML = TITLES.map(([t, s], n) => {
    const it = items(n), dn = it.filter(k => S.done[k]).length, pc = dn / it.length;
    const st = pc === 1 ? 'completata' : dn ? `${dn} di ${it.length}` : 'da iniziare';
    return `<a class="room r${n} ${pc === 1 ? 'done' : ''}" href="#tavola-${n}"><span class="fill" style="height:${pc * 100}%"></span><span class="n">Tavola ${n}</span><span class="t">${t}</span><span class="s">${s}</span><span class="st">${st}</span></a>`;
  }).join('');
  document.querySelectorAll('#nav a[data-n]').forEach(a => { const n = +a.dataset.n; a.classList.toggle('dn', items(n).every(k => S.done[k])); });
  const next = T.findIndex((_, n) => !items(n).every(k => S.done[k]));
  const go = $('goBtn'); if (next > 0) { go.href = '#tavola-' + next; go.textContent = 'Continua dalla Tavola ' + next; } else if (next < 0) { go.href = '#prontuario'; go.textContent = 'Corso completato: apri il prontuario'; }
}
$('nav').insertAdjacentHTML('beforeend', T.map((_, n) => `<a href="#tavola-${n}" data-n="${n}" title="Tavola ${n}: ${TITLES[n][0]}">${n}</a>`).join('') + '<a href="#prontuario" data-v="prontuario">Prontuario</a>');
function route() {
  const h = (location.hash || '#pianta').slice(1);
  const v = document.getElementById('v-' + h) ? h : 'pianta';
  document.querySelectorAll('.view').forEach(el => el.classList.toggle('on', el.id === 'v-' + v));
  document.querySelectorAll('#nav a').forEach(a => a.classList.toggle('cur', a.getAttribute('href') === '#' + v));
  window.scrollTo(0, 0);
}
window.addEventListener('hashchange', route);

/* ---------- shared bits ---------- */
const head = ex => `<div class="exh"><b><span class="dif d${ex.d}"><i></i><i></i><i></i>${DL[ex.d]}</span>${esc(ex.title)}</b><span class="tag" id="tag-${ex.id}"></span></div><p class="exq">${esc(ex.q)}</p>`;
const tag = id => { const el = $('tag-' + id); if (!el) return; el.textContent = S.done[id] ? '✓ risolto' : 'da fare'; $('ex-' + id).classList.toggle('ok', !!S.done[id]); };
const done = id => { if (!S.done[id]) { S.done[id] = 1; save(); } tag(id); progress(); };
const say = (id, cls, msg) => { const b = $('fb-' + id); if (!b) return; b.className = 'fb show ' + cls; b.textContent = msg; };
const actions = (id, extra = '') => `<div class="exa"><button class="btn p" data-a="v" data-id="${id}">Verifica</button><button class="btn" data-a="h" data-id="${id}">Suggerimento</button>${extra}</div><div class="fb" id="fb-${id}"></div>`;
const parseAns = s => { const t = String(s).trim().replace(/[%€\s]/g, '').replace(/\./g, '').replace(',', '.'); const n = parseFloat(t); return isNaN(n) || !/^-?[\d.]+$/.test(t) ? null : n; };
const ansOk = (given, want) => typeof want === 'number' ? (parseAns(given) !== null && Math.abs(parseAns(given) - want) < 0.5) : String(given).trim().toLowerCase() === String(want).toLowerCase();
const isPct = (sh, a) => (sh.pct || []).includes(a) || (sh.pct || []).includes(a.replace(/\d+/, '')) && +a.replace(/\D+/, '') > 1;
const show = (sh, a, v) => {
  if (typeof v === 'number') return isPct(sh, a) ? (v * 100).toLocaleString('it-IT', { maximumFractionDigits: 1 }) + '%' : X.fmt(v);
  return X.fmt(v);
};

/* ---------- formula + cf exercises ---------- */
const HDRC = new Map(); const HDR = sh => { if (!HDRC.has(sh)) HDRC.set(sh, new Set((sh.hdr || []).flatMap(expand))); return HDRC.get(sh); };
const VIEW = {}; // foglio mostrato per ogni esercizio (null = il foglio dell'esercizio)
const sheetRef = name => /^[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9._]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
function otherHTML(ex, o) {
  const cells = SHEETS[EXI[ex.id].n][o.name]; const f = (S.inp[ex.id] || '').trim(); const rc = refColors(f, o.name, cells);
  let nr = 1; for (const k of Object.keys(cells)) nr = Math.max(nr, X.splitRef(k).r);
  let h = '<thead><tr><th></th>' + Array.from({ length: o.cols }, (_, j) => `<th data-col="${X.colName(j)}">${X.colName(j)}</th>`).join('') + '</tr></thead><tbody>';
  for (let r = 1; r <= nr; r++) {
    h += `<tr><th>${r}</th>`;
    for (let j = 0; j < o.cols; j++) { const a = X.colName(j) + r, v = cells[a]; const cl = []; if (r === 1 && typeof v === 'string' && v) cl.push('hd'); if (typeof v === 'number') cl.push('num'); if (a in rc) cl.push('rf rf' + rc[a]); h += `<td data-a="${a}" class="${cl.join(' ')}">${esc(v === undefined ? '' : X.fmt(v))}</td>`; }
    h += '</tr>';
  }
  return h + '</tbody>';
}
const tabsHTML = ex => { const sh = T[EXI[ex.id].n].sheet; if (!sh.others) return ''; const cur = VIEW[ex.id] || sh.name; return [sh.name, ...sh.others.map(o => o.name)].map(nm => `<button class="tab${nm === cur ? ' on' : ''}" data-tab="${ex.id}" data-s="${esc(nm)}">${esc(nm)}</button>`).join(''); };
function gridHTML(ex) {
  const { n } = EXI[ex.id]; const sh = T[n].sheet;
  if (VIEW[ex.id] && OTHER(n, VIEW[ex.id])) return otherHTML(ex, OTHER(n, VIEW[ex.id]));
  const cells = { ...SNAP[ex.id] };
  const f = (S.inp[ex.id] || '').trim(); const vals = {}, hl = {};
  if (ex.type === 'cf') {
    const cr = expand(ex.range), t0 = X.splitRef(ex.range.split(':')[0]);
    for (const c of cr) { hl[c] = 'cr'; if (f.startsWith('=')) { const o = X.splitRef(c); const r = X.run(X.shift(f, o.r - t0.r, o.c - t0.c), { cells, row: o.r }); if (!r.e && r.v === true) hl[c] = 'cr hl'; } }
  } else {
    const t0 = X.splitRef(ex.target);
    for (const c of [ex.target, ...expand(ex.copy)]) { delete cells[c]; }
    if (f.startsWith('=')) for (const c of [ex.target, ...expand(ex.copy)]) { const o = X.splitRef(c); const r = X.run(X.shift(f, o.r - t0.r, o.c - t0.c), { cells, row: o.r, tables: sh.tables, sheets: SHEETS[n] }); vals[c] = r; if (!r.e) cells[c] = r.v; }
  }
  const tg = ex.type === 'cf' ? [] : [ex.target, ...expand(ex.copy)];
  let nr = 1; for (const k of Object.keys(cells).concat(tg)) nr = Math.max(nr, X.splitRef(k).r);
  const tb = (sh.tables || [])[0];
  const rc = refColors(f, null, cells);
  let h = '<thead><tr><th></th>' + Array.from({ length: sh.cols }, (_, j) => `<th data-col="${X.colName(j)}">${X.colName(j)}</th>`).join('') + '</tr></thead><tbody>';
  for (let r = 1; r <= nr; r++) {
    h += `<tr><th>${r}</th>`;
    for (let j = 0; j < sh.cols; j++) {
      const a = X.colName(j) + r; let v = cells[a]; const cl = [];
      if (vals[a]) { if (vals[a].e) { v = vals[a].e.code; cl.push('er'); } else v = vals[a].v; }
      if (a === ex.target) cl.push('tg'); else if (tg.includes(a)) cl.push('cp');
      if (hl[a]) cl.push(hl[a]);
      if (tb && r === tb.r0 && j >= tb.c0 && j < tb.c0 + tb.cols.length) cl.push('tb');
      else if ((r === 1 || HDR(sh).has(a)) && typeof v === 'string' && v) cl.push('hd');
      if (typeof v === 'string' && v.startsWith('#') && v.length < 9) cl.push('er');
      if (typeof v === 'number') cl.push('num');
      if (a in rc) cl.push('rf rf' + rc[a]);
      h += `<td data-a="${a}" class="${cl.join(' ')}">${esc(v === undefined ? '' : show(sh, a, v))}</td>`;
    }
    h += '</tr>';
  }
  return h + '</tbody>';
}
function checkF(ex, f) {
  f = f.trim(); const { n } = EXI[ex.id]; const sh = T[n].sheet;
  if (!f) return { no: 'Scrivi una formula nella barra fx.' };
  if (!f.startsWith('=')) return { no: 'Una formula comincia sempre con il segno =. Senza, Excel la tratta come testo.' };
  const U = f.toUpperCase();
  if (!/[A-Z@\[]/.test(U.slice(1))) return { no: 'Hai scritto solo numeri. Usa gli indirizzi delle celle, così il risultato si aggiorna se cambiano i dati.' };
  for (const w of ex.not || []) if (U.includes(w)) return { no: `In questo esercizio non puoi usare ${w.replace('(', '')}.` };
  const base = { ...SNAP[ex.id] };
  if (ex.type === 'cf') {
    const t0 = X.splitRef(ex.range.split(':')[0]);
    for (const c of expand(ex.range)) {
      const o = X.splitRef(c); const u = X.run(X.shift(f, o.r - t0.r, o.c - t0.c), { cells: base, row: o.r }); const r = X.run(X.shift(ex.sol, o.r - t0.r, o.c - t0.c), { cells: base, row: o.r });
      if (u.e) return { no: `${c}: ${u.e.code} — ${u.e.msg}` };
      if (typeof u.v !== 'boolean') return { no: 'La formula di una regola deve dare VERO o FALSO: usa un confronto come =D2<=7.' };
      if (u.v !== r.v) return { no: `La cella ${c} ${r.v ? 'dovrebbe' : 'non dovrebbe'} essere colorata. ` + (ex.why || 'Controlla la condizione.') };
    }
  } else {
    const t0 = X.splitRef(ex.target); const cells = { ...base }, ref = { ...base };
    for (const c of [ex.target, ...expand(ex.copy)]) { delete cells[c]; delete ref[c]; }
    for (const c of [ex.target, ...expand(ex.copy)]) {
      const o = X.splitRef(c), ctx = { row: o.r, tables: sh.tables, sheets: SHEETS[n] };
      const u = X.run(X.shift(f, o.r - t0.r, o.c - t0.c), { ...ctx, cells }); const r = X.run(X.shift(ex.sol, o.r - t0.r, o.c - t0.c), { ...ctx, cells: ref });
      if (!u.e) cells[c] = u.v; if (!r.e) ref[c] = r.v;
      if (!X.same(u, r)) {
        for (const [w, msg] of ex.miss || []) if (!U.includes(w)) return { no: msg };
        if (u.e && !r.e) return { no: `${c}: ${u.e.code} — ${u.e.msg}` };
        const got = u.e ? u.e.code : show(sh, c, u.v), want = r.e ? r.e.code : show(sh, c, r.v);
        return { no: c === ex.target ? `In ${c} esce ${got === '' ? 'una cella vuota' : got}, ma dovrebbe uscire ${want === '' ? 'una cella vuota' : want}. Controlla celle e condizioni.` : `In ${c} esce ${got} invece di ${want}. ` + (ex.why || 'Cosa succede alla formula quando scende di riga?') };
      }
    }
  }
  for (const w of ex.must || []) if (!U.includes(w)) return { no: `Il risultato è giusto, ma qui l'obiettivo è usare ${w.replace(/\($|\[$/, '')}.` };
  return { ok: true };
}
function renderF(ex) {
  const sh = T[EXI[ex.id].n].sheet; const tb = (sh.tables || [])[0];
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}
  <div class="fx"><span class="nm">${ex.type === 'cf' ? 'Regola su ' + ex.range : ex.target}</span><span class="fi">fx</span><input id="in-${ex.id}" data-f="${ex.id}" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="=" aria-label="Formula"></div>
  <div class="pthint">Come in Excel: dopo =, ( o ; clicca una cella o trascina per un intervallo. F4 mette i $.</div>
  ${tb ? `<div class="tname">Tabella: <b>${tb.name}</b> (intestazioni in blu)</div>` : ''}
  <div class="grid scroll${sh.others ? ' tall' : ''}"><table class="xl" id="g-${ex.id}"></table></div>${sh.others ? `<div class="tabs" id="tabs-${ex.id}" role="tablist" aria-label="Fogli"></div>` : ''}
  ${actions(ex.id, `<button class="btn" data-a="s" data-id="${ex.id}">Mostra soluzione</button>`)}</div>`;
}
const paintF = id => { const g = $('g-' + id); if (g) g.innerHTML = gridHTML(EXI[id].ex); const tb = $('tabs-' + id); if (tb) tb.innerHTML = tabsHTML(EXI[id].ex); };

/* ---------- puntamento celle (come in Excel: clic o trascina mentre scrivi la formula) ---------- */
const REFRX = /("[^"]*")|(\[[^\]]*\])|(?:(?:'((?:[^']|'')+)'|([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9._]*))!)?(?<![A-Za-zÀ-ÿ._$])(\$?[A-Za-z]{1,3}(?:\$?\d+)?)(?::(\$?[A-Za-z]{1,3}(?:\$?\d+)?))?(?![A-Za-z0-9(\[_!])/g;
// riferimenti nella formula: [foglio (null = questo), da, a, colonna intera?]
const refsIn = f => {
  const o = []; if (!f.startsWith('=')) return o; let m; REFRX.lastIndex = 0;
  while ((m = REFRX.exec(f))) {
    if (!m[5]) continue; const a = m[5].replace(/\$/g, '').toUpperCase(), b = (m[6] || m[5]).replace(/\$/g, '').toUpperCase();
    const sh = m[3] ? m[3].replace(/''/g, "'") : m[4] || null; const da = /\d/.test(a), db = /\d/.test(b);
    if (da && db) o.push([sh, a, b, false]); else if (!da && !db && m[6]) o.push([sh, a, b, true]);
  }
  return o;
};
function refColors(f, sheet, cells) { // celle da colorare nel foglio mostrato
  const rc = {}; let nr = 1; for (const k of Object.keys(cells)) nr = Math.max(nr, X.splitRef(k).r);
  refsIn(f).forEach(([sh, a, b, col], k) => {
    if ((sh || null) !== sheet && !(sh && sheet && sh.toLowerCase() === sheet.toLowerCase())) return;
    try { for (const c of col ? rangeCells(a + '1', b + nr) : rangeCells(a, b)) if (!(c in rc)) rc[c] = k % 4; } catch (e) {}
  });
  return rc;
}
const rangeCells = (a, b) => { const p = X.splitRef(a), q = X.splitRef(b); const o = []; for (let r = Math.min(p.r, q.r); r <= Math.max(p.r, q.r); r++) for (let c = Math.min(p.c, q.c); c <= Math.max(p.c, q.c); c++) o.push(X.colName(c) + r); return o; };
let PT = null; // { id, s, e, a, b, val } = riferimento inserito col mouse, ancora sostituibile
const canPoint = (inp, id) => {
  const v = inp.value; if (!v.startsWith('=')) return false;
  if (PT && PT.id === id && PT.val === v && inp.selectionStart === PT.e) return true;
  return /[=(;,+\-*/^&<>]$/.test(v.slice(0, inp.selectionStart).trimEnd());
};
function pointTo(id, a, b, col) {
  const inp = $('in-' + id); let ref;
  if (col) { const p = X.colIdx(a), q = X.colIdx(b); ref = X.colName(Math.min(p, q)) + ':' + X.colName(Math.max(p, q)); }
  else ref = a === b ? a : (() => { const p = X.splitRef(a), q = X.splitRef(b); return X.colName(Math.min(p.c, q.c)) + Math.min(p.r, q.r) + ':' + X.colName(Math.max(p.c, q.c)) + Math.max(p.r, q.r); })();
  if (VIEW[id] && VIEW[id] !== T[EXI[id].n].sheet.name) ref = sheetRef(VIEW[id]) + '!' + ref;
  let s, e;
  if (PT && PT.id === id && PT.val === inp.value) { s = PT.s; e = PT.e; } else { s = inp.selectionStart; e = inp.selectionEnd; }
  inp.value = inp.value.slice(0, s) + ref + inp.value.slice(e);
  PT = { id, s, e: s + ref.length, a, b, val: inp.value };
  inp.focus(); inp.setSelectionRange(PT.e, PT.e);
  S.inp[id] = inp.value; save(); paintF(id);
}
let DRAG = null;
const cellAt = (x, y, col) => { const td = document.elementFromPoint(x, y)?.closest(col ? 'th[data-col]' : 'td[data-a]'); return td && td.closest('table[id^="g-"]') ? td : null; };
document.addEventListener('pointerdown', e => {
  const tab = e.target.closest && e.target.closest('[data-tab]');
  if (tab) { const inp = $('in-' + tab.dataset.tab); if (document.activeElement === inp) e.preventDefault(); return; } // cambiare foglio non chiude la formula
  const td = e.target.closest && e.target.closest('td[data-a], th[data-col]'); if (!td) return;
  const g = td.closest('table[id^="g-"]'); if (!g) return; const id = g.id.slice(2); const inp = $('in-' + id);
  if (document.activeElement !== inp || !canPoint(inp, id)) return;
  e.preventDefault(); // la barra fx resta attiva, come in Excel
  const col = td.tagName === 'TH', k = col ? td.dataset.col : td.dataset.a;
  pointTo(id, k, k, col);
  if (e.pointerType === 'mouse') DRAG = { id, a: k, b: k, col };
});
document.addEventListener('pointermove', e => {
  if (!DRAG) return; const td = cellAt(e.clientX, e.clientY, DRAG.col); if (!td || td.closest('table').id !== 'g-' + DRAG.id) return;
  const k = DRAG.col ? td.dataset.col : td.dataset.a;
  if (k !== DRAG.b) { DRAG.b = k; pointTo(DRAG.id, DRAG.a, DRAG.b, DRAG.col); }
});
document.addEventListener('pointerup', () => { DRAG = null; });
document.addEventListener('keydown', e => { // F4 sul riferimento vicino al cursore: A1 → $A$1 → A$1 → $A1 → A1
  const t = e.target; if (e.key !== 'F4' || !t.dataset || !t.dataset.f) return; e.preventDefault();
  const v = t.value, c = t.selectionStart; const rx = /(?<![A-Za-zÀ-ÿ._$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![A-Za-z0-9(\[_])/g; let m, hit = null;
  while ((m = rx.exec(v))) { if (c >= m.index && c <= m.index + m[0].length) { hit = m; break; } }
  if (!hit) return; const st = [!!hit[1], !!hit[3]]; const nx = !st[0] && !st[1] ? '$$' : st[0] && st[1] ? '.$' : !st[0] && st[1] ? '$.' : '..';
  const one = (col, row) => (nx[0] === '$' ? '$' : '') + col.toUpperCase() + (nx[1] === '$' ? '$' : '') + row;
  const rep = one(hit[2], hit[4]) + (hit[5] ? ':' + one(hit[5], hit[6]) : '');
  t.value = v.slice(0, hit.index) + rep + v.slice(hit.index + hit[0].length); const ne = hit.index + rep.length; t.setSelectionRange(ne, ne);
  PT = null; S.inp[t.dataset.f] = t.value; save(); paintF(t.dataset.f);
});

/* ---------- F4 lab ---------- */
const ST = [['', ''], ['$', '$'], ['', '$'], ['$', '']]; const st = [0, 0];
const refTxt = (base, s) => { const m = /([A-Z])(\d)/.exec(base); return ST[s][0] + m[1] + ST[s][1] + m[2]; };
const LEN = [3, 4, 5, 6], WID = [2.5, 3, 3.5, 4];
function renderLab(ex) {
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="refs">=<button id="r1" data-lab="0">A2</button>*<button id="r2" data-lab="1">B1</button></div>
  <p class="exq" style="font-size:14px;color:var(--mut)">Ogni clic fa come F4: relativo → assoluto → blocca riga → blocca colonna. Le celle rosse sono sbagliate: leggi la formula piccola e guarda quale indirizzo è «scivolato».</p>
  <div class="grid scroll"><table class="xl" id="tabF4"></table></div><div style="height:14px"></div><div class="fb" id="fb-${ex.id}"></div></div>`;
}
function lab() {
  if (!$('tabF4')) return;
  const f = `=${refTxt('A2', st[0])}*${refTxt('B1', st[1])}`;
  $('r1').textContent = refTxt('A2', st[0]); $('r2').textContent = refTxt('B1', st[1]);
  const cells = {}; LEN.forEach((v, j) => cells[X.colName(j + 1) + '1'] = v); WID.forEach((v, i) => cells['A' + (i + 2)] = v);
  let ok = true; let h = '<thead><tr><th></th>' + ['A', 'B', 'C', 'D', 'E'].map(c => `<th>${c}</th>`).join('') + '</tr></thead><tbody><tr><th>1</th><td class="hd">larg. × lung.</td>' + LEN.map(v => `<td class="num hd">${X.fmt(v)}</td>`).join('') + '</tr>';
  WID.forEach((w, i) => { h += `<tr><th>${i + 2}</th><td class="num hd">${X.fmt(w)}</td>`; LEN.forEach((l, j) => { const g = X.shift(f, i, j); const r = X.run(g, { cells }); const good = !r.e && Math.abs(r.v - w * l) < 1e-9; if (!good) ok = false; h += `<td class="num ${good ? 'good' : 'bad'}"><small>${esc(g)}</small>${r.e ? r.e.code : X.fmt(r.v)}</td>`; }); h += '</tr>'; });
  $('tabF4').innerHTML = h + '</tbody>';
  if (ok) { say('e0l', 'ok', 'Perfetto: =$A2*B$1. La colonna A è bloccata perché le larghezze stanno sempre lì, la riga 1 perché le lunghezze stanno sempre lì. È il riferimento misto.'); done('e0l'); }
  else say('e0l', 'hint', 'Non ancora: guarda una cella rossa e leggi la formula piccola. Da dove dovrebbe prendere la larghezza, e da dove la lunghezza?');
}

/* ---------- data validation ---------- */
const ALLOW = ['Qualsiasi valore', 'Numero intero', 'Decimale', 'Elenco', 'Data', 'Lunghezza testo', 'Personalizzato'];
const OPS = ['tra', 'non compreso tra', 'uguale a', 'diverso da', 'maggiore di', 'minore di', 'maggiore o uguale a', 'minore o uguale a'];
const DV5 = () => ({ ...SNAP.e5a });
function renderDV(ex) {
  const c = S.misc[ex.id] || (S.misc[ex.id] = { allow: 'Qualsiasi valore', op: 'tra', min: '', max: '', src: '', fx: '', msg: '' });
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="split"><div class="dlg" id="dlg-${ex.id}"></div><div id="dvt-${ex.id}"></div></div>${actions(ex.id)}</div>`;
}
function paintDV(id) {
  const c = S.misc[id]; const el = $('dlg-' + id);
  let h = `<div class="tt">Convalida dati · Impostazioni</div><label>Consenti<select data-dv="${id}" data-k="allow">${ALLOW.map(a => `<option${a === c.allow ? ' selected' : ''}>${a}</option>`).join('')}</select></label>`;
  if (['Numero intero', 'Decimale', 'Data', 'Lunghezza testo'].includes(c.allow)) {
    h += `<label>Dati<select data-dv="${id}" data-k="op">${OPS.map(a => `<option${a === c.op ? ' selected' : ''}>${a}</option>`).join('')}</select></label>`;
    h += /tra/.test(c.op) ? `<div class="row2"><label>Minimo<input data-dv="${id}" data-k="min" value="${esc(c.min)}" inputmode="decimal"></label><label>Massimo<input data-dv="${id}" data-k="max" value="${esc(c.max)}" inputmode="decimal"></label></div>` : `<label>Valore<input data-dv="${id}" data-k="min" value="${esc(c.min)}" inputmode="decimal"></label>`;
  }
  if (c.allow === 'Elenco') h += `<label>Origine<input data-dv="${id}" data-k="src" value="${esc(c.src)}" placeholder="=$J$2:$J$6" autocapitalize="off"></label>`;
  if (c.allow === 'Personalizzato') h += `<label>Formula<input data-dv="${id}" data-k="fx" value="${esc(c.fx)}" placeholder="=" autocapitalize="off" spellcheck="false" style="font-family:'JetBrains Mono',monospace"></label>`;
  h += `<label>Messaggio di errore<input data-dv="${id}" data-k="msg" value="${esc(c.msg)}" placeholder="Es. Inserisci un numero intero tra 1 e 500"></label>`;
  el.innerHTML = h; paintDVTest(id);
}
function dvRule(id) {
  const c = S.misc[id];
  return v => {
    if (v === '') return true;
    if (c.allow === 'Qualsiasi valore') return true;
    if (c.allow === 'Elenco') { const list = /;/.test(c.src) ? c.src.split(';').map(s => s.trim()) : /J\$?2:\$?J\$?6/i.test(c.src) ? ['Rilievo', 'Concept', 'Definitivo', 'Esecutivo', 'Direzione lavori'] : []; return list.some(x => x.toLowerCase() === v.toLowerCase()); }
    if (c.allow === 'Personalizzato') { const cells = DV5(); cells.A9 = v; const r = X.run(X.shift(c.fx || '=VERO', 7, 0), { cells, row: 9 }); return !r.e && r.v === true; }
    const n = parseAns(v); if (n === null) return false; if (c.allow === 'Numero intero' && !Number.isInteger(n)) return false;
    const a = parseAns(c.min), b = parseAns(c.max);
    return { 'tra': n >= a && n <= b, 'non compreso tra': n < a || n > b, 'uguale a': n === a, 'diverso da': n !== a, 'maggiore di': n > a, 'minore di': n < a, 'maggiore o uguale a': n >= a, 'minore o uguale a': n <= a }[c.op];
  };
}
function paintDVTest(id) {
  const el = $('dvt-' + id); const c = S.misc[id]; const ex = EXI[id].ex;
  if (ex.want.allow === 'Elenco' && c.allow === 'Elenco') {
    const ok = dvRule(id); const opts = ['Rilievo', 'Concept', 'Definitivo', 'Esecutivo', 'Direzione lavori'].filter(ok);
    el.innerHTML = `<p style="font-size:14px;color:var(--mut);margin:0 0 8px">Prova: con la tua regola, ecco come appare la colonna Fase.</p><table class="xl"><thead><tr><th></th><th>A</th><th>B</th></tr></thead><tbody><tr><th>1</th><td class="hd">Progetto</td><td class="hd">Fase</td></tr>${['Villa Lago', 'Scuola Parma', 'Casa Corte'].map((p, i) => `<tr><th>${i + 2}</th><td>${p}</td><td style="padding:2px">${opts.length ? `<select class="fsel" aria-label="Fase">${opts.map(o => `<option>${o}</option>`).join('')}</select>` : '<span style="color:var(--mut)">nessuna voce</span>'}</td></tr>`).join('')}</tbody></table>`;
    return;
  }
  const where = ex.want.allow === 'Personalizzato' ? 'A9 (al posto di Cantina Colli)' : 'E2';
  el.innerHTML = `<p style="font-size:14px;color:var(--mut);margin:0 0 8px">Prova la tua regola: scrivi un valore in ${where} e premi Invio.</p><div class="fx" style="margin:0"><span class="nm">${ex.want.allow === 'Personalizzato' ? 'A9' : 'E2'}</span><input id="dvi-${id}" data-dvt="${id}" autocomplete="off" placeholder="${ex.want.allow === 'Personalizzato' ? 'Villa Lago' : '650'}"></div><div class="fb" id="dvr-${id}" style="margin:10px 0 0"></div>`;
}
function checkDV(ex) {
  const c = S.misc[ex.id], w = ex.want; const norm = s => String(s).replace(/\s/g, '').toUpperCase();
  if (c.allow !== w.allow) return { no: `In «Consenti» serve ${w.allow}.` };
  if (w.allow === 'Elenco') { if (!w.source.map(norm).includes(norm(c.src))) return { no: 'L\'origine non è giusta: seleziona le fasi in J2:J6 (=$J$2:$J$6), oppure scrivile separate da punto e virgola.' }; }
  if (w.allow === 'Numero intero') { if (c.op !== w.op) return { no: 'In «Dati» serve «tra».' }; if (parseAns(c.min) !== w.min || parseAns(c.max) !== w.max) return { no: 'Controlla minimo e massimo: 1 e 500.' }; if (!c.msg.trim()) return { no: 'Le impostazioni sono giuste. Manca il messaggio di errore: scrivi cosa deve leggere chi sbaglia.' }; }
  if (w.allow === 'Personalizzato') {
    const f = (c.fx || '').trim(); if (!f.startsWith('=')) return { no: 'La formula deve iniziare con =.' };
    for (const variant of [{}, { A5: 'Villa Lago' }]) { const cells = Object.assign(DV5(), variant); for (let r = 2; r <= 9; r++) { const u = X.run(X.shift(f, r - 2, 0), { cells, row: r }), s = X.run(X.shift(w.formula, r - 2, 0), { cells, row: r }); if (u.e) return { no: `${u.e.code} — ${u.e.msg}` }; if (u.v !== s.v) return { no: variant.A5 ? 'Con un nome ripetuto la regola non si comporta bene. Hai bloccato l\'intervallo con $A$2:$A$9?' : 'La regola rifiuta anche nomi che compaiono una volta sola. Controlla la condizione =1.' }; } }
  }
  return { ok: true };
}

/* ---------- filter simulator ---------- */
const FCOLS = ['Progetto', 'Persona', 'Fase', 'Mese', 'Ore', 'Tariffa', 'Costo'];
const FDATA = REG.map(r => [r[0], r[1], r[2], r[3], r[4], TAR[r[1]], r[4] * TAR[r[1]]]);
const MORD = { Gen: 1, Feb: 2, Mar: 3 };
const FS = {};
function renderFlt(ex) {
  FS[ex.id] = { f: {}, sort: null, open: null };
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="tname">Tabella: <b>Registro</b> · clicca sulle frecce delle intestazioni</div><div class="grid scroll" style="min-height:300px"><table class="xl" id="ft-${ex.id}"></table></div>
  <div class="ans"><span>Risposta:</span><input id="fa-${ex.id}" data-fa="${ex.id}" autocomplete="off"><button class="btn p" data-a="v" data-id="${ex.id}">Verifica</button><button class="btn" data-a="h" data-id="${ex.id}">Suggerimento</button><button class="btn" data-fr="${ex.id}">Togli i filtri</button></div><div style="height:14px"></div><div class="fb" id="fb-${ex.id}"></div></div>`;
}
function paintFlt(id) {
  const s = FS[id]; let rows = FDATA.filter(r => FCOLS.every((c, i) => !s.f[c] || s.f[c].includes(String(r[i]))));
  if (s.sort) { const i = FCOLS.indexOf(s.sort.c); rows = [...rows].sort((a, b) => { const x = a[i], y = b[i]; const c = typeof x === 'number' ? x - y : s.sort.c === 'Mese' ? MORD[x] - MORD[y] : x.localeCompare(y, 'it'); return s.sort.d * c; }); }
  let h = '<thead><tr>' + FCOLS.map((c, i) => {
    const vals = [...new Set(FDATA.map(r => String(r[i])))].sort((a, b) => i >= 4 ? a - b : c === 'Mese' ? MORD[a] - MORD[b] : a.localeCompare(b, 'it'));
    const num = i >= 4; const on = s.f[c] || (s.sort && s.sort.c === c);
    const pop = s.open === c ? `<div class="pop"><button class="s" data-fs="${id}" data-c="${c}" data-d="1">${num ? 'Dal più piccolo al più grande' : 'Ordina dalla A alla Z'}</button><button class="s" data-fs="${id}" data-c="${c}" data-d="-1">${num ? 'Dal più grande al più piccolo' : 'Ordina dalla Z alla A'}</button><label><input type="checkbox" data-fall="${id}" data-c="${c}" ${!s.f[c] ? 'checked' : ''}>(Seleziona tutto)</label>${vals.map(v => `<label><input type="checkbox" data-fv="${id}" data-c="${c}" value="${esc(v)}" ${!s.f[c] || s.f[c].includes(v) ? 'checked' : ''}>${esc(num ? X.fmt(+v) : v)}</label>`).join('')}<button class="s" data-fx="${id}">Chiudi</button></div>` : '';
    return `<td class="tb fh">${c}<button class="arr${on ? ' on' : ''}" data-fo="${id}" data-c="${c}" aria-label="Filtro ${c}">▾</button>${pop}</td>`;
  }).join('') + '</tr></thead><tbody>';
  h += rows.map(r => '<tr>' + r.map(v => `<td class="${typeof v === 'number' ? 'num' : ''}">${esc(X.fmt(v))}</td>`).join('') + '</tr>').join('');
  const sum = i => rows.reduce((t, r) => t + r[i], 0);
  h += `<tr class="tot"><td>Totale</td><td></td><td></td><td></td><td class="num">${X.fmt(sum(4))}</td><td></td><td class="num">${X.fmt(sum(6))}</td></tr></tbody>`;
  $('ft-' + id).innerHTML = h;
}

/* ---------- pivot simulator ---------- */
const PF = ['Progetto', 'Persona', 'Fase', 'Mese', 'Ore', 'Costo'];
const AREAS = ['—', 'Filtri', 'Righe', 'Colonne', 'Valori'];
const AGG = ['Somma', 'Conteggio', 'Media', 'Max', 'Min'];
const keySort = (f, a, b) => f === 'Mese' ? MORD[a] - MORD[b] : String(a).localeCompare(String(b), 'it');
function renderPv(ex) {
  if (!S.misc[ex.id]) S.misc[ex.id] = { a: {}, agg: 'Somma', fval: '(Tutti)', pct: false };
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="pv"><div class="fields" id="pf-${ex.id}"></div><div class="scroll"><table class="xl" id="pt-${ex.id}"></table></div></div>
  <div class="ans"><span>${esc(ex.ask.q)}</span><input id="pa-${ex.id}" data-pa="${ex.id}" autocomplete="off" style="max-width:200px"></div>${actions(ex.id)}</div>`;
}
function paintPv(id) {
  const s = S.misc[id]; const areaOf = f => s.a[f] || '—';
  const filt = PF.find(f => s.a[f] === 'Filtri'), rowsF = PF.find(f => s.a[f] === 'Righe'), colsF = PF.find(f => s.a[f] === 'Colonne'), valF = PF.find(f => s.a[f] === 'Valori');
  let h = '<div style="font:700 14px Archivo,Inter,sans-serif;margin-bottom:4px">Campi tabella pivot</div>' + PF.map(f => `<div class="f"><span>${f}</span><select data-pv="${id}" data-f="${f}" aria-label="Area per ${f}">${AREAS.map(a => `<option${a === areaOf(f) ? ' selected' : ''}>${a}</option>`).join('')}</select></div>`).join('');
  h += '<div class="opt">';
  if (valF) h += `<label style="display:grid;gap:4px">Calcolo su ${valF}<select data-pvk="${id}" data-k="agg">${AGG.map(a => `<option${a === s.agg ? ' selected' : ''}>${a}</option>`).join('')}</select></label><label><input type="checkbox" data-pvk="${id}" data-k="pct" ${s.pct ? 'checked' : ''}> Mostra valori come % del totale complessivo</label>`;
  if (filt) { const vals = ['(Tutti)', ...[...new Set(PIV.map(r => r[filt]))].sort((a, b) => keySort(filt, a, b))]; h += `<label style="display:grid;gap:4px">Filtro su ${filt}<select data-pvk="${id}" data-k="fval">${vals.map(v => `<option${v === s.fval ? ' selected' : ''}>${esc(v)}</option>`).join('')}</select></label>`; }
  h += '</div>'; $('pf-' + id).innerHTML = h;
  const tbl = $('pt-' + id);
  if (!valF || !rowsF) { tbl.innerHTML = `<tbody><tr><td style="white-space:normal;color:var(--mut);padding:18px;max-width:320px">Metti almeno un campo in <b>Righe</b> e uno in <b>Valori</b>: la pivot comparirà qui.</td></tr></tbody>`; return; }
  const data = PIV.filter(r => !filt || s.fval === '(Tutti)' || r[filt] === s.fval);
  const ag = arr => { if (!arr.length) return null; const v = arr.map(r => r[valF]); if (s.agg === 'Conteggio') return v.length; if (typeof v[0] !== 'number') return null; if (s.agg === 'Somma') return v.reduce((a, b) => a + b, 0); if (s.agg === 'Media') return v.reduce((a, b) => a + b, 0) / v.length; if (s.agg === 'Max') return Math.max(...v); return Math.min(...v); };
  const rk = [...new Set(data.map(r => r[rowsF]))].sort((a, b) => keySort(rowsF, a, b));
  const ck = colsF ? [...new Set(data.map(r => r[colsF]))].sort((a, b) => keySort(colsF, a, b)) : [];
  const grand = ag(data);
  const fm = v => v === null ? (s.agg !== 'Conteggio' && typeof PIV[0][valF] !== 'number' ? '#DIV/0!' : '') : s.pct ? (100 * v / grand).toLocaleString('it-IT', { maximumFractionDigits: 1 }) + '%' : v.toLocaleString('it-IT', { maximumFractionDigits: 2 });
  const label = `${s.agg} di ${valF}`;
  let h2 = `<thead><tr><td class="tb">${esc(label)}</td>${colsF ? ck.map(c => `<td class="tb">${esc(c)}</td>`).join('') : ''}<td class="tb">Totale</td></tr></thead><tbody>`;
  h2 += `<tr><td class="hd">${esc(rowsF)}</td>${ck.map(() => '<td class="hd"></td>').join('')}<td class="hd"></td></tr>`;
  for (const r of rk) { const sub = data.filter(x => x[rowsF] === r); h2 += `<tr><td>${esc(r)}</td>${ck.map(c => `<td class="num">${fm(ag(sub.filter(x => x[colsF] === c)))}</td>`).join('')}<td class="num">${fm(ag(sub))}</td></tr>`; }
  h2 += `<tr class="tot"><td>Totale complessivo</td>${ck.map(c => `<td class="num">${fm(ag(data.filter(x => x[colsF] === c)))}</td>`).join('')}<td class="num">${fm(grand)}</td></tr></tbody>`;
  tbl.innerHTML = h2;
}
function checkPv(ex) {
  const s = S.misc[ex.id], w = ex.want; const pick = a => PF.find(f => s.a[f] === a) || '';
  if (pick('Righe') !== w.rows) return { no: `In Righe serve il campo ${w.rows}.` };
  if (pick('Colonne') !== (w.cols || '')) return { no: w.cols ? `In Colonne serve ${w.cols}.` : 'L\'area Colonne deve restare vuota.' };
  if (!pick('Valori') || (w.val !== '*' && pick('Valori') !== w.val)) return { no: `In Valori serve ${w.val === '*' ? 'un campo' : w.val}.` };
  if (s.agg !== w.agg) return { no: `Il calcolo deve essere ${w.agg}, non ${s.agg}.` };
  if (w.filter) { if (pick('Filtri') !== w.filter || s.fval !== w.fval) return { no: `Usa l'area Filtri con ${w.filter} = ${w.fval}.` }; }
  else if (pick('Filtri') && s.fval !== '(Tutti)') return { no: 'Qui non serve nessun filtro.' };
  if (!!s.pct !== !!w.pct) return { no: w.pct ? 'Manca «Mostra valori come % del totale complessivo».' : 'Togli la spunta sulla percentuale.' };
  const g = $('pa-' + ex.id).value; if (!g.trim()) return { no: 'La pivot è giusta! Ora leggila e rispondi alla domanda.' };
  if (!ansOk(g, ex.ask.a)) return { no: 'La pivot è giusta, ma la risposta no. Rileggi la tabella.' };
  return { ok: true };
}

/* ---------- charts ---------- */
const CT = [['colonne', 'Istogramma'], ['barre', 'Barre'], ['linee', 'Linee'], ['torta', 'Torta'], ['dispersione', 'Dispersione']];
const CWHY = { colonne: 'Le colonne confrontano categorie. Per il tempo funzionano, ma la linea mostra meglio la tendenza.', barre: 'Le barre confrontano categorie. Non sono la scelta migliore per questa domanda.', linee: 'La linea collega punti in sequenza: ha senso solo se l\'asse orizzontale è il tempo o un ordine naturale.', torta: 'La torta mostra parti di un intero: qui le voci non sommano a un totale significativo, o sono troppe.', dispersione: 'La dispersione serve per due misure numeriche per ogni elemento.' };
const svgEl = (W, H, inner) => inner;
const tx = (x, y, s, a = 'start', cl = '') => `<text x="${x}" y="${y}" text-anchor="${a}"${cl ? ` class="${cl}"` : ''}>${esc(s)}</text>`;
const nice = m => { const p = 10 ** Math.floor(Math.log10(m || 1)); const k = m / p; return (k <= 1 ? 1 : k <= 2 ? 2 : k <= 5 ? 5 : 10) * p; };
function drawChart(svg, sp) {
  const W = svg.clientWidth, H = svg.clientHeight; if (!W || !H) return; const small = W < 520;
  const o = sp.opts || {}; const blue = 'var(--blue)', s2 = 'var(--mut)';
  const RB = ['#e8443a', '#f2a900', '#2bb673', '#8a4fff', '#00a3e0'];
  let g = '';
  if (o.bg) g += `<rect x="0" y="0" width="${W}" height="${H}" style="fill:color-mix(in srgb,var(--mut) 22%,var(--cell))"/>`;
  const title = sp.title; let top = 18; if (title) { g += `<text x="16" y="28" style="font:700 15px Archivo,sans-serif">${esc(title)}</text>`; top = 44; }
  if (sp.type === 'dispersione' && !sp.points) { svg.innerHTML = tx(W / 2, H / 2, 'La dispersione ha bisogno di due misure numeriche per ogni elemento.', 'middle', 'm'); return; }
  if (sp.type !== 'dispersione' && sp.points) { svg.innerHTML = tx(W / 2, H / 2 - 10, 'Questo tipo non sa mostrare due misure per ogni progetto:', 'middle', 'm') + tx(W / 2, H / 2 + 12, 'si perde il legame tra superficie e costo.', 'middle', 'm'); return; }
  if (sp.type === 'dispersione') {
    const P = sp.points, L = 56, B = 40, R = 16; const mx = nice(Math.max(...P.map(p => p[0]))), my = nice(Math.max(...P.map(p => p[1])));
    const sx = x => L + x / mx * (W - L - R), sy = y => H - B - y / my * (H - B - top);
    for (let i = 0; i <= 4; i++) { const y = my * i / 4; g += `<line x1="${L}" x2="${W - R}" y1="${sy(y)}" y2="${sy(y)}" style="stroke:var(--line)"/>` + tx(L - 8, sy(y) + 4, X.fmt(y), 'end', 'm'); const x = mx * i / 4; g += tx(sx(x), H - B + 18, X.fmt(x), 'middle', 'm'); }
    g += tx(W - R, H - 6, sp.xl, 'end', 'm') + tx(L, top - 4, sp.yl, 'start', 'm');
    g += P.map(p => `<circle cx="${sx(p[0])}" cy="${sy(p[1])}" r="6" style="fill:${blue};fill-opacity:.8"/>`).join('');
    svg.innerHTML = g; return;
  }
  let labels = [...sp.labels], series = sp.series.map(s => ({ ...s, values: [...s.values] }));
  if (sp.type === 'torta') {
    const v = series[0].values, tot = v.reduce((a, b) => a + b, 0); const cx = small ? W / 2 : W * 0.36, cy = (H + top) / 2, r = Math.min(small ? W / 2 - 20 : W * 0.3, (H - top) / 2 - 16);
    let a0 = -Math.PI / 2; const tints = [100, 75, 55, 38, 24, 14];
    v.forEach((x, i) => { const a1 = a0 + x / tot * 2 * Math.PI; const big = a1 - a0 > Math.PI ? 1 : 0; g += `<path d="M${cx},${cy} L${cx + r * Math.cos(a0)},${cy + r * Math.sin(a0)} A${r},${r} 0 ${big} 1 ${cx + r * Math.cos(a1)},${cy + r * Math.sin(a1)} Z" style="fill:color-mix(in srgb,var(--blue) ${tints[i % 6]}%,var(--cell));stroke:var(--cell);stroke-width:2"/>`; a0 = a1; });
    if (!small) labels.forEach((l, i) => { const y = top + 20 + i * 24; g += `<rect x="${W * 0.7}" y="${y - 11}" width="14" height="14" style="fill:color-mix(in srgb,var(--blue) ${tints[i % 6]}%,var(--cell))"/>` + tx(W * 0.7 + 22, y + 1, `${l} · ${Math.round(100 * v[i] / tot)}%`); });
    if (series.length > 1) g += tx(16, H - 10, 'La torta mostra solo la prima serie: la seconda è sparita.', 'start', 'm');
    svg.innerHTML = g; return;
  }
  if (o.sort) { const idx = labels.map((_, i) => i).sort((a, b) => series[0].values[b] - series[0].values[a]); labels = idx.map(i => labels[i]); series.forEach(s => s.values = idx.map(i => s.values[i])); }
  const max = nice(Math.max(...series.flatMap(s => s.values)));
  const legendH = series.length > 1 || o.legend ? 26 : 0;
  const col = (si, i) => series.length > 1 ? (si ? s2 : blue) : o.rainbow ? RB[i % RB.length] : (o.hi && i > 0 ? 'color-mix(in srgb,var(--blue) 35%,var(--cell))' : blue);
  if (legendH) { const items = series.length > 1 ? series.map(s => s.name) : ['Serie1']; let x = 16; items.forEach((nm, si) => { g += `<rect x="${x}" y="${H - 18}" width="12" height="12" style="fill:${si ? s2 : blue}"/>` + tx(x + 18, H - 8, nm); x += 30 + nm.length * 8; }); }
  if (sp.type === 'barre') {
    const L = small ? 92 : 130, R = 56, B = 16 + legendH; const bh = (H - top - B) / labels.length; const sx = v => v / max * (W - L - R);
    if (!o.clean) for (let i = 0; i <= 4; i++) { const x = L + sx(max * i / 4); g += `<line x1="${x}" x2="${x}" y1="${top}" y2="${H - B}" style="stroke:var(--line)"/>` + tx(x, H - B + 14, X.fmt(max * i / 4), 'middle', 'm'); }
    labels.forEach((l, i) => { const y = top + i * bh; g += tx(L - 8, y + bh / 2 + 4, small && l.length > 12 ? l.slice(0, 11) + '…' : l, 'end');
      series.forEach((s, si) => { const h = (bh * 0.7) / series.length, yy = y + bh * 0.15 + si * h, w = sx(s.values[i]);
        if (o.d3) g += `<path d="M${L},${yy} l8,-6 h${w} v${h} l-8,6 Z" style="fill:color-mix(in srgb,${col(si, i)} 55%,#000)"/>`;
        g += `<rect x="${L}" y="${yy}" width="${w}" height="${h - 2}" style="fill:${col(si, i)}"/>`;
        if (o.labels || sp.opts === undefined) g += tx(L + w + 6, yy + h / 2 + 3, X.fmt(s.values[i]) + (sp.unit ? ' ' + sp.unit : ''), 'start', 'm'); }); });
    svg.innerHTML = g; return;
  }
  const L = 52, R = 16, B = 30 + legendH; const n = labels.length, bw = (W - L - R) / n; const sy = v => H - B - v / max * (H - B - top);
  for (let i = 0; i <= 4; i++) { const v = max * i / 4; g += `<line x1="${L}" x2="${W - R}" y1="${sy(v)}" y2="${sy(v)}" style="stroke:var(--line)"/>` + tx(L - 8, sy(v) + 4, X.fmt(v), 'end', 'm'); }
  labels.forEach((l, i) => { if (!small || i % (n > 4 ? 2 : 1) === 0 || n <= 6) g += tx(L + bw * (i + 0.5), H - B + 18, small && l.length > 8 ? l.slice(0, 7) + '…' : l, 'middle', 'm'); });
  if (sp.type === 'colonne') series.forEach((s, si) => s.values.forEach((v, i) => { const w = bw * 0.7 / series.length, x = L + bw * i + bw * 0.15 + si * w; g += `<rect x="${x}" y="${sy(v)}" width="${w - 2}" height="${sy(0) - sy(v)}" style="fill:${col(si, i)}"/>`; }));
  if (sp.type === 'linee') series.forEach((s, si) => { const pts = s.values.map((v, i) => [L + bw * (i + 0.5), sy(v)]); g += `<polyline points="${pts.map(p => p.join(',')).join(' ')}" style="fill:none;stroke:${si ? s2 : blue};stroke-width:3"/>` + pts.map((p, i) => `<circle cx="${p[0]}" cy="${p[1]}" r="4.5" style="fill:${si ? s2 : blue}"/>` + (si === 0 && i === pts.length - 1 ? tx(p[0] - 6, p[1] - 10, X.fmt(s.values[i]), 'end') : '')).join(''); });
  svg.innerHTML = g;
}
const FIGS = [];
function fig(id) { return `<div class="fig"><svg id="sv-${id}" role="img" aria-label="Grafico"></svg></div>`; }
function renderCh(ex) {
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="ctypes">${CT.map(([k, l]) => `<button data-ct="${ex.id}" data-k="${k}"${S.misc[ex.id] === k ? ' class="on"' : ''}>${l}</button>`).join('')}</div>${fig(ex.id)}<div style="height:14px"></div><div class="fb" id="fb-${ex.id}"></div></div>`;
}
const chSpec = ex => ({ type: S.misc[ex.id] || 'colonne', labels: ex.data.labels, series: ex.data.series, points: ex.data.points, unit: ex.unit, xl: ex.xl, yl: ex.yl });
const FIX = [['title', 'Titolo che dice il messaggio', 1], ['sort', 'Ordina dalla barra più lunga', 1], ['labels', 'Etichette dati sulle barre', 1], ['hi', 'Un colore solo, la prima barra evidenziata', 1], ['clean', 'Togli griglia e asse dei valori', 1], ['d3', 'Effetto 3D', 0], ['legend', 'Legenda', 0], ['bg', 'Sfondo grigio', 0]];
function renderFix(ex) {
  if (!S.misc[ex.id]) S.misc[ex.id] = { d3: 1, legend: 1, bg: 1 };
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="togs">${FIX.map(([k, l]) => `<label><input type="checkbox" data-fix="${ex.id}" data-k="${k}" ${S.misc[ex.id][k] ? 'checked' : ''}>${l}</label>`).join('')}</div>${fig(ex.id)}<div style="height:14px"></div><div class="fb" id="fb-${ex.id}"></div></div>`;
}
const fixSpec = ex => { const o = S.misc[ex.id]; return { type: 'barre', title: o.title ? 'La Villa Lago assorbe un terzo delle ore' : 'Grafico 1', labels: ['Uffici Nord', 'Villa Lago', 'Scuola Parma', 'Casa Corte'], series: [{ name: 'Ore', values: [38, 73, 48, 58] }], opts: { sort: o.sort, labels: o.labels, hi: o.hi, rainbow: !o.hi, clean: o.clean, d3: o.d3, legend: o.legend, bg: o.bg } }; };
function checkFix(id) { const o = S.misc[id]; const left = FIX.filter(([k, , good]) => !!o[k] !== !!good).length; if (!left) { say(id, 'ok', 'Ecco un grafico da tavola: un messaggio, un colore, niente decorazioni. È lo stesso lavoro che fai in Excel con il pulsante + e il pannello Formato.'); done(id); } else say(id, 'hint', `Ancora ${left} ${left === 1 ? 'intervento' : 'interventi'} da sistemare.`); }
function drawAll() { for (const [id, f] of FIGS) { const s = $('sv-' + id); if (s) drawChart(s, f()); } }

/* ---------- todo ---------- */
function renderTodo(ex) {
  const m = S.misc[ex.id] || (S.misc[ex.id] = {});
  return `<div class="ex" id="ex-${ex.id}">${head(ex)}<div class="todo">${ex.steps.map((s, i) => `<label class="${m[i] ? 'dn' : ''}"><input type="checkbox" data-td="${ex.id}" data-i="${i}" ${m[i] ? 'checked' : ''}>${esc(s)}</label>`).join('')}</div></div>`;
}

/* ---------- render all ---------- */
function renderEx(ex) {
  switch (ex.type) { case 'lab': return renderLab(ex); case 'dv': return renderDV(ex); case 'flt': return renderFlt(ex); case 'pv': return renderPv(ex); case 'ch': return renderCh(ex); case 'chfix': return renderFix(ex); case 'todo': return renderTodo(ex); default: return renderF(ex); }
}
const placed = new Set([...document.querySelectorAll('[data-ex]')].map(e => e.dataset.ex));
document.querySelectorAll('[data-ex]').forEach(el => { el.outerHTML = renderEx(EXI[el.dataset.ex].ex); });
document.querySelectorAll('[data-block]').forEach(el => {
  const n = +el.dataset.block; const t = T[n]; let h = '';
  const d1 = t.ex.filter(e => e.d === 1 && !placed.has(e.id)), d2 = t.ex.filter(e => e.d === 2 && !placed.has(e.id)), d3 = t.ex.filter(e => e.d === 3 && !placed.has(e.id));
  if (d1.length) h += `<div class="blk"><h3>Esercizi base</h3><span>Ti dico quale funzione usare.</span></div>` + d1.map(renderEx).join('');
  if (d2.length) h += `<div class="blk"><h3>Allenamento</h3><span>Ti dico cosa calcolare: la funzione e gli intervalli li scegli tu.</span></div>` + d2.map(renderEx).join('');
  if (d3.length) h += `<div class="blk"><h3>Sfide del capo</h3><span>Richieste vere, senza indicazioni. Usa anche quello che hai visto nelle tavole prima.</span></div>` + d3.map(renderEx).join('');
  h += `<div class="blk"><h3>Collaudo della Tavola ${n}</h3><span>Cinque domande per chiudere la tavola.</span></div><div class="quiz">` + t.quiz.map((q, i) => `<div class="qq"><p>${i + 1}. ${esc(q.q)}</p><div class="opts">${q.o.map((o, j) => `<button data-q="${n}" data-i="${i}" data-j="${j}">${esc(o)}</button>`).join('')}</div><div class="why" id="w-${n}-${i}">${esc(q.w)}</div></div>`).join('') + '</div>';
  h += `<div class="pn">${n > 0 ? `<a href="#tavola-${n - 1}">← Tavola ${n - 1}</a>` : '<a href="#pianta">← Pianta del corso</a>'}${n < T.length - 1 ? `<a class="nx" href="#tavola-${n + 1}">Tavola ${n + 1}: ${TITLES[n + 1][0]} →</a>` : '<a class="nx" href="#prontuario">Prontuario →</a>'}</div>`;
  el.outerHTML = h;
});
document.querySelectorAll('[data-meta]').forEach(el => { const n = +el.dataset.meta; el.closest('.cart').insertAdjacentHTML('afterend', `<div class="xdl"><div><b>Fai questa tavola anche in Excel</b><span>Un foglio per ogni esercizio, celle gialle da compilare e verifica automatica. Le soluzioni sono nell'ultimo foglio.</span></div><a class="btn p" href="excel/tavola-${n}.xlsx?v=20261221" download="Tavola ${n} - ${TITLES[n][0]}.xlsx">Scarica il file Excel</a></div>`); const c = d => T[n].ex.filter(e => e.d === d).length; el.innerHTML = `<span>Durata <b>${DUR[n]}</b></span><span>Base <b>${c(1)}</b> · Allenamento <b>${c(2)}</b></span><span>Sfide <b>${c(3)}</b> · Collaudo <b>${T[n].quiz.length}</b></span>`; });
$('fEx').textContent = Object.keys(EXI).length; $('fQ').textContent = T.reduce((a, t) => a + t.quiz.length, 0);

for (const id of Object.keys(EXI)) {
  const ex = EXI[id].ex; tag(id);
  if (!ex.type || ex.type === 'cf') { const inp = $('in-' + id); inp.value = S.inp[id] || ''; paintF(id); }
  if (ex.type === 'dv') paintDV(id);
  if (ex.type === 'flt') paintFlt(id);
  if (ex.type === 'pv') paintPv(id);
  if (ex.type === 'ch') FIGS.push([id, () => chSpec(ex)]);
  if (ex.type === 'chfix') FIGS.push([id, () => fixSpec(ex)]);
}
lab();
const ro = new ResizeObserver(() => drawAll());
document.querySelectorAll('.fig').forEach(f => ro.observe(f));

/* ---------- events ---------- */
const verify = id => {
  const ex = EXI[id].ex; let r;
  if (!ex.type || ex.type === 'cf') r = checkF(ex, $('in-' + id).value);
  else if (ex.type === 'dv') r = checkDV(ex);
  else if (ex.type === 'pv') r = checkPv(ex);
  else if (ex.type === 'flt') r = ansOk($('fa-' + id).value, ex.answer) ? { ok: true } : { no: 'Non ancora. Controlla i filtri e rileggi la tabella.' };
  if (r.ok) { say(id, 'ok', ex.type === 'cf' ? 'Esatto: la regola colora le celle giuste in tutto l\'intervallo.' : ex.copy ? 'Esatto, e funziona anche in tutte le celle copiate.' : 'Esatto. Ottimo lavoro.'); done(id); } else say(id, 'no', r.no);
  VIEW[id] = null; if (!ex.type || ex.type === 'cf') paintF(id);
};
document.addEventListener('input', e => {
  const t = e.target;
  if (t.dataset.f) { S.inp[t.dataset.f] = t.value; save(); paintF(t.dataset.f); }
  if (t.dataset.dv && t.tagName === 'INPUT') { S.misc[t.dataset.dv][t.dataset.k] = t.value; save(); if (t.dataset.k === 'src') paintDVTest(t.dataset.dv); }
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.dataset.dv && t.tagName === 'SELECT') { S.misc[t.dataset.dv][t.dataset.k] = t.value; save(); paintDV(t.dataset.dv); }
  if (t.dataset.pv) { const s = S.misc[t.dataset.pv]; if (t.value !== '—') for (const f of PF) if (s.a[f] === t.value) s.a[f] = '—'; s.a[t.dataset.f] = t.value; if (t.value === 'Filtri') s.fval = '(Tutti)'; save(); paintPv(t.dataset.pv); }
  if (t.dataset.pvk) { const s = S.misc[t.dataset.pvk]; s[t.dataset.k] = t.type === 'checkbox' ? t.checked : t.value; save(); paintPv(t.dataset.pvk); }
  if (t.dataset.fix) { S.misc[t.dataset.fix][t.dataset.k] = t.checked ? 1 : 0; save(); drawAll(); checkFix(t.dataset.fix); }
  if (t.dataset.td) { const m = S.misc[t.dataset.td]; m[t.dataset.i] = t.checked ? 1 : 0; save(); t.closest('label').classList.toggle('dn', t.checked); const ex = EXI[t.dataset.td].ex; if (ex.steps.every((_, i) => m[i])) done(ex.id); }
  if (t.dataset.fv || t.dataset.fall) { const id = t.dataset.fv || t.dataset.fall, c = t.dataset.c, s = FS[id]; const i = FCOLS.indexOf(c); const all = [...new Set(FDATA.map(r => String(r[i])))];
    if (t.dataset.fall) s.f[c] = t.checked ? null : [];
    else { let cur = s.f[c] ? [...s.f[c]] : [...all]; cur = t.checked ? [...cur, t.value] : cur.filter(v => v !== t.value); s.f[c] = cur.length === all.length ? null : cur; }
    paintFlt(id); }
});
document.addEventListener('keydown', e => {
  const t = e.target; if (e.key !== 'Enter') return;
  if (t.dataset.f || t.dataset.fa || t.dataset.pa) { e.preventDefault(); verify(t.dataset.f || t.dataset.fa || t.dataset.pa); }
  if (t.dataset.dvt) { e.preventDefault(); const id = t.dataset.dvt; const ok = dvRule(id)(t.value.trim()); const b = $('dvr-' + id); b.className = 'fb show ' + (ok ? 'ok' : 'no'); b.textContent = ok ? `Accettato: «${t.value}» entra nella cella.` : (S.misc[id].msg || 'Il valore immesso non è valido.') + ' (valore rifiutato)'; }
});
document.addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
  if (d.a) { const id = d.id, ex = EXI[id].ex;
    if (d.a === 'v') verify(id);
    if (d.a === 'h') say(id, 'hint', ex.hint);
    if (d.a === 's') { const inp = $('in-' + id); inp.value = ex.sol; S.inp[id] = ex.sol; save(); paintF(id); say(id, 'hint', 'Soluzione: ' + ex.sol + '  Ora prova a riscriverla da sola, poi rifalla in Excel senza guardare.'); } }
  if (d.tab) { VIEW[d.tab] = d.s === T[EXI[d.tab].n].sheet.name ? null : d.s; if (PT && PT.id === d.tab) PT = null; paintF(d.tab); }
  if (d.lab) { st[+d.lab] = (st[+d.lab] + 1) % 4; lab(); }
  if (d.q !== undefined && d.i !== undefined && d.j !== undefined) { const n = +d.q, i = +d.i, j = +d.j; markQ(n, i, j); if (j === T[n].quiz[i].a) done(`q${n}-${i}`); }
  if (d.ct) { S.misc[d.ct] = d.k; save(); b.parentElement.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b)); drawAll(); const ex = EXI[d.ct].ex; if (ex.ok.includes(d.k)) { say(d.ct, 'ok', (d.k === ex.ok[0] ? 'Ottima scelta. ' : 'Va bene. ') + ex.why); done(d.ct); } else say(d.ct, 'no', CWHY[d.k] + ' Prova un altro tipo.'); }
  if (d.fo) { const s = FS[d.fo]; s.open = s.open === d.c ? null : d.c; paintFlt(d.fo); }
  if (d.fx) { FS[d.fx].open = null; paintFlt(d.fx); }
  if (d.fs) { const s = FS[d.fs]; s.sort = { c: d.c, d: +d.d }; s.open = null; paintFlt(d.fs); }
  if (d.fr) { FS[d.fr].f = {}; FS[d.fr].sort = null; FS[d.fr].open = null; paintFlt(d.fr); }
});
const markQ = (n, i, j) => { const q = T[n].quiz[i]; document.querySelectorAll(`[data-q="${n}"][data-i="${i}"]`).forEach(b => { b.classList.remove('r', 'w'); if (+b.dataset.j === q.a && j === q.a) b.classList.add('r'); if (+b.dataset.j === j && j !== q.a) b.classList.add('w'); }); $(`w-${n}-${i}`).classList.add('show'); };
T.forEach((t, n) => t.quiz.forEach((q, i) => { if (S.done[`q${n}-${i}`]) markQ(n, i, q.a); }));

/* ---------- format playground ---------- */
const FMTS = [
  ['Generale', 'Nessun formato: Excel mostra il numero così com\'è.', v => X.fmt(v)],
  ['Numero, 2 decimali', 'Codice: #.##0,00', v => v.toLocaleString('it-IT', { minimumFractionDigits: 2, maximumFractionDigits: 2 })],
  ['Valuta €', 'Codice: #.##0,00 €', v => v.toLocaleString('it-IT', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €'],
  ['Percentuale, 1 decimale', 'Codice: 0,0%', v => (v * 100).toLocaleString('it-IT', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + '%'],
  ['Superficie', 'Codice personalizzato: #.##0 "m²"', v => Math.round(v).toLocaleString('it-IT') + ' m²'],
  ['Ore', 'Codice personalizzato: 0,0 "h"', v => v.toLocaleString('it-IT', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' h'],
  ['Negativi in rosso', 'Codice: #.##0;[Rosso]-#.##0', v => v < 0 ? `<span class="red">${Math.round(v).toLocaleString('it-IT')}</span>` : Math.round(v).toLocaleString('it-IT')],
  ['Data', 'Codice: gg/mm/aaaa (le date sono numeri: 46402 è un giorno preciso)', v => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5); return d.toLocaleDateString('it-IT', { timeZone: 'UTC' }); }]
];
const SAMPLES = [1234.5, 0.85, -320, 46402];
$('fmtSel').innerHTML = FMTS.map((f, i) => `<option value="${i}">${f[0]}</option>`).join('');
const fmtPaint = () => { const f = FMTS[+$('fmtSel').value]; $('fmtCode').textContent = f[1]; $('fmtOut').innerHTML = SAMPLES.map(v => `<tr><td class="num">${X.fmt(v)}</td><td class="num">${f[0] === 'Negativi in rosso' ? f[2](v) : esc(f[2](v))}</td></tr>`).join(''); };
$('fmtSel').addEventListener('change', fmtPaint); fmtPaint();

/* ---------- prontuario ---------- */
const PR = [['SOMMA', 'SUM', 'Somma numeri e intervalli', '=SOMMA(D2:D11)', 1], ['MEDIA', 'AVERAGE', 'Media, ignora vuote e testo', '=MEDIA(D2:D11)', 1], ['MIN / MAX', 'MIN / MAX', 'Valore più piccolo / più grande', '=MAX(D2:D11)', 1], ['CONTA.NUMERI', 'COUNT', 'Conta le celle con numeri', '=CONTA.NUMERI(D2:D11)', 1], ['CONTA.VALORI', 'COUNTA', 'Conta le celle non vuote', '=CONTA.VALORI(A2:A11)', 1], ['CONTA.VUOTE', 'COUNTBLANK', 'Conta le celle vuote', '=CONTA.VUOTE(C2:C11)', 1], ['ARROTONDA', 'ROUND', 'Arrotonda a n decimali', '=ARROTONDA(MEDIA(D2:D11);1)', 1],
  ['CONTA.SE', 'COUNTIF', 'Conta con un criterio', '=CONTA.SE(B2:B17;"Lia")', 2], ['SOMMA.SE', 'SUMIF', 'Somma con un criterio', '=SOMMA.SE(A2:A17;"Villa Lago";E2:E17)', 2], ['MEDIA.SE', 'AVERAGEIF', 'Media con un criterio', '=MEDIA.SE(B2:B17;"Giulia";E2:E17)', 2], ['CONTA.PIÙ.SE', 'COUNTIFS', 'Conta con più criteri', '=CONTA.PIÙ.SE(D2:D17;"Mar";C2:C17;"Esecutivo")', 2], ['SOMMA.PIÙ.SE', 'SUMIFS', 'Somma con più criteri (somma per prima)', '=SOMMA.PIÙ.SE(E2:E17;B2:B17;"Lia";D2:D17;"<>Gen")', 2], ['MEDIA.PIÙ.SE', 'AVERAGEIFS', 'Media con più criteri', '=MEDIA.PIÙ.SE(D2:D9;E2:E9;"In budget")', 3],
  ['SE', 'IF', 'Un risultato se vero, un altro se falso', '=SE(C2>B2;"Sforato";"In budget")', 3], ['E / O / NON', 'AND / OR / NOT', 'Combinano condizioni', '=SE(E(D2<0,5;C2>B2*0,4);"Verifica";"")', 3], ['PIÙ.SE', 'IFS', 'Tanti esiti senza nidificare', '=PIÙ.SE(A1>10;"Alto";A1>5;"Medio";VERO;"Basso")', 3], ['SE.ERRORE', 'IFERROR', 'Alternativa se c\'è un errore', '=SE.ERRORE(C2/B2;"n.d.")', 3],
  ['CERCA.VERT', 'VLOOKUP', 'Cerca nella prima colonna, restituisce a destra', '=CERCA.VERT(A12;$A$2:$E$9;2;FALSO)', 4], ['CERCA.X', 'XLOOKUP', 'Ricerca in qualsiasi direzione', '=CERCA.X(A12;A2:A9;C2:C9;"Non trovato")', 4], ['INDICE', 'INDEX', 'Valore in una posizione', '=INDICE(A2:A9;3)', 4], ['CONFRONTA', 'MATCH', 'Posizione di un valore', '=CONFRONTA("GRS60";A2:A9;0)', 4],
  ['RIGHE', 'ROWS', 'Numero di righe di un intervallo o tabella', '=RIGHE(Registro)', 6], ['Tabella[Colonna]', 'Table[Column]', 'Colonna intera di una tabella', '=SOMMA(Registro[Ore])', 6], ['[@Colonna]', '[@Column]', 'Cella della stessa riga in tabella', '=[@Ore]*[@Tariffa]', 6], ['SUBTOTALE', 'SUBTOTAL', 'Calcola solo le righe visibili (riga totali)', '=SUBTOTALE(109;Registro[Ore])', 6],
  ['Foglio!Cella', 'Sheet!Cell', 'Cella di un altro foglio (tra apici se il nome ha spazi)', "=Commesse!C2   ='Ore marzo'!B2", 10], ['Foglio!A:A', 'Sheet!A:A', 'Colonna intera di un altro foglio', '=SOMMA.SE(Registro!A:A;A6;Registro!E:E)', 10]];
$('pront').innerHTML = PR.map(r => `<tr><td data-l="Funzione"><code>${esc(r[0])}</code></td><td data-l="Inglese">${esc(r[1])}</td><td data-l="Cosa fa">${esc(r[2])}</td><td data-l="Esempio"><code>${esc(r[3])}</code></td><td data-l="Tavola">${r[4]}</td></tr>`).join('');
const KEYS = [['Alt + =', 'Somma automatica'], ['F4', 'Cicla i $ nei riferimenti'], ['F2', 'Modifica la cella'], ['Ctrl + Shift + ↓', 'Seleziona fino in fondo ai dati'], ['Ctrl + →', 'Salta all\'ultima cella piena'], ['Ctrl + Home', 'Torna in A1'], ['Ctrl + 1', 'Formato celle'], ['Ctrl + T', 'Crea tabella'], ['Ctrl + Shift + L', 'Attiva o disattiva i filtri'], ['Ctrl + D', 'Copia in basso'], ['Alt + F5', 'Aggiorna la pivot'], ['Alt + F1', 'Grafico immediato'], ['Ctrl + Z / Y', 'Annulla / ripeti']];
$('keys').innerHTML = KEYS.map(k => `<tr><td data-l="Tasti"><code>${esc(k[0])}</code></td><td data-l="Cosa fa">${esc(k[1])}</td></tr>`).join('');
$('reset').addEventListener('click', async () => { S = { done: {}, inp: {}, misc: {} }; save(); try { if (window.__cloudFlush) await window.__cloudFlush(); } catch (e) {} location.hash = '#pianta'; location.reload(); });

route(); progress();
}
