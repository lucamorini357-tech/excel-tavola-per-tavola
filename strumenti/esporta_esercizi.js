// Esporta fogli, esercizi e risultati attesi (calcolati con il motore del sito) in JSON.
// Uso: node strumenti/esporta_esercizi.js > esercizi.json
const fs = require('fs'); const path = require('path');
const src = path.join(__dirname, '..', 'sito-excel') + path.sep; const window = {};
new Function('window', fs.readFileSync(src + 'engine.js', 'utf8') + fs.readFileSync(src + 'data.js', 'utf8'))(window);
const X = window.XL, C = window.COURSE;
const expand = r => { if (!r) return []; const [a, b] = r.split(':').map(X.splitRef); const o = []; for (let i = a.r; i <= b.r; i++) for (let c = a.c; c <= b.c; c++) o.push(X.colName(c) + i); return o; };
const out = C.T.map((t, n) => {
  const T = { n, sheet: null, ex: [], others: [] }; const cells = {}; const sheets = {};
  const cellsOf = sh => { const c = {}; sh.rows.forEach((r, i) => r.forEach((v, j) => { if (v !== undefined && v !== null && v !== '') c[X.colName(j) + (i + 1)] = v; })); return c; };
  for (const o of (t.sheet && t.sheet.others) || []) { sheets[o.name] = cellsOf(o); T.others.push({ name: o.name, cols: o.cols, cells: sheets[o.name] }); }
  if (t.sheet) {
    t.sheet.rows.forEach((r, i) => r.forEach((v, j) => { if (v !== undefined && v !== null && v !== '') cells[X.colName(j) + (i + 1)] = v; }));
    Object.assign(cells, t.sheet.extra || {});
    T.sheet = { name: t.sheet.name, cols: t.sheet.cols, cells: { ...cells }, pct: t.sheet.pct || [], hdr: (t.sheet.hdr || []).flatMap(expand), tables: t.sheet.tables || [] };
  }
  for (const ex of t.ex) {
    const e = { ...ex, snap: { ...cells } }; // il foglio dell'esercizio parte dai risultati dei precedenti, come sul sito
    if (!ex.type) { // stessi passaggi del sito: ogni esercizio parte dai risultati dei precedenti
      const t0 = X.splitRef(ex.target); e.exp = {};
      for (const c of [ex.target, ...expand(ex.copy)]) { const o = X.splitRef(c); const r = X.run(X.shift(ex.sol, o.r - t0.r, o.c - t0.c), { cells, row: o.r, tables: t.sheet.tables, sheets }); e.exp[c] = r.e ? { err: r.e.code } : r.v; if (!r.e) cells[c] = r.v; }
    }
    T.ex.push(e);
  }
  return T;
});
process.stdout.write(JSON.stringify({ T: out, PIV: C.PIV }));
