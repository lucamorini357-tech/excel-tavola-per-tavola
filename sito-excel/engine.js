/* Mini motore di formule in stile Excel italiano (Microsoft 365) */
(function (G) {
  const colIdx = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const colName = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const splitRef = r => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(r.toUpperCase()); return { c: colIdx(m[1]), r: +m[2] }; };
  class XE { constructor(code, msg) { this.code = code; this.msg = msg; } }
  const EN = { SUM: 'SOMMA', AVERAGE: 'MEDIA', COUNT: 'CONTA.NUMERI', COUNTA: 'CONTA.VALORI', COUNTBLANK: 'CONTA.VUOTE', IF: 'SE', IFS: 'PIÙ.SE', IFERROR: 'SE.ERRORE', IFNA: 'SE.NON.DISP', VLOOKUP: 'CERCA.VERT', XLOOKUP: 'CERCA.X', SUMIF: 'SOMMA.SE', SUMIFS: 'SOMMA.PIÙ.SE', COUNTIF: 'CONTA.SE', COUNTIFS: 'CONTA.PIÙ.SE', AVERAGEIF: 'MEDIA.SE', AVERAGEIFS: 'MEDIA.PIÙ.SE', ROUND: 'ARROTONDA', AND: 'E', OR: 'O', NOT: 'NON', INDEX: 'INDICE', MATCH: 'CONFRONTA', ROWS: 'RIGHE', TRUE: 'VERO', FALSE: 'FALSO', CERCA: 'CERCA.VERT o CERCA.X' };
  const ALIAS = { 'PIU.SE': 'PIÙ.SE', 'SOMMA.PIU.SE': 'SOMMA.PIÙ.SE', 'CONTA.PIU.SE': 'CONTA.PIÙ.SE', 'MEDIA.PIU.SE': 'MEDIA.PIÙ.SE' };

  function readBracket(src, i) {
    let d = 0, j = i;
    for (; j < src.length; j++) { if (src[j] === '[') d++; else if (src[j] === ']') { d--; if (d === 0) break; } }
    if (d !== 0) throw new XE('#ERRORE', 'Manca una parentesi quadra di chiusura.');
    return [src.slice(i + 1, j), j + 1];
  }
  function spec(content) {
    let at = false, c = content.trim();
    if (c.startsWith('@')) { at = true; c = c.slice(1); }
    c = c.replace(/^\[|\]$/g, '').trim();
    if (/#/.test(c)) throw new XE('#ERRORE', 'Gli specificatori con # non sono usati negli esercizi: scrivi Tabella[Colonna] o [@Colonna].');
    return { at, col: c };
  }
  function tokenize(src) {
    const t = []; let i = 0;
    while (i < src.length) {
      const c = src[i], rest = src.slice(i); let m;
      if (/\s/.test(c)) { i++; continue; }
      if (c === '"') { const j = src.indexOf('"', i + 1); if (j < 0) throw new XE('#ERRORE', 'Manca la virgoletta di chiusura.'); t.push({ k: 'str', v: src.slice(i + 1, j) }); i = j + 1; continue; }
      if (c === '[') { const [ct, j] = readBracket(src, i); t.push({ k: 'sref', table: null, ...spec(ct) }); i = j; continue; }
      let sheet = null;
      if (c === "'") { const j = src.indexOf("'", i + 1); if (j < 0 || src[j + 1] !== '!') throw new XE('#ERRORE', 'Il nome di un foglio tra apici va scritto così: \'Nome foglio\'!A1'); sheet = src.slice(i + 1, j); i = j + 2; }
      else if ((m = /^([A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9._]*)!/.exec(rest))) { sheet = m[1]; i += m[0].length; }
      const rest2 = src.slice(i);
      if ((m = /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?/.exec(rest2)) && !/[A-Za-z0-9.(\[_!]/.test(src[i + m[0].length] || '')) { t.push({ k: 'ref', v: m[0].toUpperCase(), sheet }); i += m[0].length; continue; }
      if ((m = /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9.(\[_])/.exec(rest2))) { t.push({ k: 'col', v: m[0].toUpperCase(), sheet }); i += m[0].length; continue; }
      if (sheet !== null) throw new XE('#RIF!', 'Dopo il nome del foglio e il punto esclamativo serve una cella (Foglio!A1), un intervallo (Foglio!A1:B5) o una colonna intera (Foglio!A:A).');
      if ((m = /^[A-Za-zÀ-ÿ_][A-Za-zÀ-ÿ0-9._]*/.exec(rest))) {
        i += m[0].length;
        if (src[i] === '[') { const [ct, j] = readBracket(src, i); t.push({ k: 'sref', table: m[0], ...spec(ct) }); i = j; continue; }
        t.push({ k: 'name', v: m[0].toUpperCase(), raw: m[0] }); continue;
      }
      if ((m = /^\d+(,\d+)?/.exec(rest))) { t.push({ k: 'num', v: parseFloat(m[0].replace(',', '.')) }); i += m[0].length; continue; }
      if (c === ',') throw new XE('#ERRORE', 'Nell\'Excel italiano gli argomenti si separano con il punto e virgola ( ; ), non con la virgola.');
      if (c === '.') throw new XE('#ERRORE', 'I decimali si scrivono con la virgola: 16,5 e non 16.5.');
      if (rest.startsWith('<=') || rest.startsWith('>=') || rest.startsWith('<>')) { t.push({ k: 'op', v: rest.slice(0, 2) }); i += 2; continue; }
      if ('+-*/^();%&<>=:'.includes(c)) { t.push({ k: 'op', v: c }); i++; continue; }
      throw new XE('#ERRORE', 'Carattere non previsto: ' + c);
    }
    return t;
  }
  function parse(src) {
    const t = tokenize(src); let p = 0;
    const eat = v => { if (t[p] && t[p].k === 'op' && t[p].v === v) { p++; return true; } return false; };
    const prim = () => {
      const k = t[p]; if (!k) throw new XE('#ERRORE', 'La formula è incompleta.');
      if (k.k === 'num') { p++; return { t: 'v', v: k.v }; }
      if (k.k === 'str') { p++; return { t: 'v', v: k.v }; }
      if (k.k === 'sref') { p++; return { t: 'sref', table: k.table, col: k.col, at: k.at }; }
      if (k.k === 'ref') { p++; return k.v.includes(':') ? { t: 'rng', a: k.v.split(':')[0], b: k.v.split(':')[1], sh: k.sheet } : { t: 'ref', a: k.v, sh: k.sheet }; }
      if (k.k === 'col') { p++; const [a, b] = k.v.replace(/\$/g, '').split(':'); return { t: 'rng', a: a + '1', b: b + '0', col: true, sh: k.sheet }; }
      if (k.k === 'name') {
        p++; let name = ALIAS[k.v] || k.v;
        if (!eat('(')) {
          if (name === 'VERO') return { t: 'v', v: true };
          if (name === 'FALSO') return { t: 'v', v: false };
          return { t: 'tname', name: k.raw };
        }
        const args = [];
        if (!eat(')')) {
          do {
            if (t[p] && t[p].k === 'op' && (t[p].v === ';' || t[p].v === ')')) args.push({ t: 'omit' });
            else args.push(cmp());
          } while (eat(';'));
          if (!eat(')')) throw new XE('#ERRORE', 'Manca una parentesi di chiusura.');
        }
        return { t: 'fn', name, args };
      }
      if (eat('(')) { const v = cmp(); if (!eat(')')) throw new XE('#ERRORE', 'Manca una parentesi di chiusura.'); return v; }
      throw new XE('#ERRORE', 'C\'è un simbolo fuori posto: ' + k.v);
    };
    const un = () => { if (eat('-')) return { t: 'neg', x: un() }; if (eat('+')) return un(); return post(); };
    const post = () => { let v = prim(); while (eat('%')) v = { t: 'op', o: '/', l: v, r: { t: 'v', v: 100 } }; return v; };
    const pow = () => { let v = un(); while (eat('^')) v = { t: 'op', o: '^', l: v, r: un() }; return v; };
    const mul = () => { let v = pow(); for (;;) { if (eat('*')) v = { t: 'op', o: '*', l: v, r: pow() }; else if (eat('/')) v = { t: 'op', o: '/', l: v, r: pow() }; else return v; } };
    const add = () => { let v = mul(); for (;;) { if (eat('+')) v = { t: 'op', o: '+', l: v, r: mul() }; else if (eat('-')) v = { t: 'op', o: '-', l: v, r: mul() }; else return v; } };
    const cat = () => { let v = add(); while (eat('&')) v = { t: 'op', o: '&', l: v, r: add() }; return v; };
    const cmp = () => { let v = cat(); for (;;) { const o = t[p]; if (o && o.k === 'op' && ['=', '<', '>', '<=', '>=', '<>'].includes(o.v)) { p++; v = { t: 'op', o: o.v, l: v, r: cat() }; } else return v; } };
    const v = cmp();
    if (p < t.length) throw new XE('#ERRORE', 'C\'è qualcosa in più alla fine della formula, o manca un operatore o un punto e virgola.');
    return v;
  }

  /* ---------- valori ---------- */
  const isR = v => v && v.R;
  const R = (rows) => ({ R: true, rows });
  const flat = v => isR(v) ? v.rows.flat() : [v];
  const empty = v => v === '' || v === undefined || v === null;
  const numText = s => { const m = /^\s*-?\d+(,\d+)?\s*$/.exec(s); return m ? parseFloat(s.replace(',', '.')) : null; };
  const toNum = v => {
    if (isR(v)) { if (v.rows.length === 1 && v.rows[0].length === 1) return toNum(v.rows[0][0]); throw new XE('#VALORE!', 'Un intervallo non si può usare direttamente in un calcolo: serve una funzione come SOMMA.'); }
    if (typeof v === 'number') return v; if (typeof v === 'boolean') return v ? 1 : 0; if (empty(v)) return 0;
    const n = numText(String(v)); if (n !== null) return n;
    throw new XE('#VALORE!', 'Stai facendo un calcolo con un testo («' + v + '»).');
  };
  const toBool = v => {
    if (isR(v)) { if (v.rows.length === 1 && v.rows[0].length === 1) return toBool(v.rows[0][0]); throw new XE('#VALORE!', 'Una condizione deve dare un solo VERO o FALSO, non un intervallo.'); }
    if (typeof v === 'boolean') return v; if (typeof v === 'number') return v !== 0; if (empty(v)) return false;
    const s = String(v).toUpperCase(); if (s === 'VERO') return true; if (s === 'FALSO') return false;
    throw new XE('#VALORE!', 'La condizione è un testo, non VERO/FALSO.');
  };
  const rank = v => typeof v === 'number' || empty(v) ? 0 : typeof v === 'string' ? 1 : 2;
  const compare = (a, b) => {
    if (empty(a) && typeof b === 'string') a = ''; if (empty(b) && typeof a === 'string') b = '';
    if (empty(a) && typeof b !== 'string') a = typeof b === 'boolean' ? false : 0; if (empty(b) && typeof a !== 'string') b = typeof a === 'boolean' ? false : 0;
    const ra = rank(a), rb = rank(b); if (ra !== rb) return ra < rb ? -1 : 1;
    if (typeof a === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    const x = +a, y = +b; return x < y ? -1 : x > y ? 1 : 0;
  };
  const wild = s => new RegExp('^' + s.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
  function crit(c) {
    if (isR(c)) c = flat(c)[0];
    if (typeof c === 'number') return v => typeof v === 'number' ? v === c : (typeof v === 'string' && numText(v) === c);
    if (typeof c === 'boolean') return v => v === c;
    if (empty(c)) return v => empty(v);
    const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(String(c)); const op = m[1] || '=', rhs = m[2];
    const n = numText(rhs);
    if (n !== null) {
      return v => {
        if (typeof v !== 'number') return op === '<>';
        return { '=': v === n, '<>': v !== n, '<': v < n, '>': v > n, '<=': v <= n, '>=': v >= n }[op];
      };
    }
    if (rhs === '') return op === '<>' ? v => !empty(v) : v => empty(v);
    if (op === '=' || op === '<>') { const re = wild(rhs); return v => { const ok = typeof v === 'string' && re.test(v); return op === '=' ? ok : !ok; }; }
    return v => { if (typeof v !== 'string') return false; const r = compare(v, rhs); return { '<': r < 0, '>': r > 0, '<=': r <= 0, '>=': r >= 0 }[op]; };
  }
  const sameShape = (a, b, fn) => { if (!isR(a) || !isR(b) || a.rows.length !== b.rows.length || a.rows[0].length !== b.rows[0].length) throw new XE('#VALORE!', 'Gli intervalli di ' + fn + ' devono avere la stessa dimensione.'); };
  const nums = args => { const o = []; for (const x of args) { if (isR(x)) { for (const v of flat(x)) if (typeof v === 'number') o.push(v); } else if (typeof x === 'boolean') o.push(x ? 1 : 0); else if (!empty(x)) o.push(toNum(x)); } return o; };
  const vec = v => { if (!isR(v)) return [v]; if (v.rows.length === 1) return v.rows[0]; if (v.rows[0].length === 1) return v.rows.map(r => r[0]); throw new XE('#VALORE!', 'Serve una sola riga o una sola colonna.'); };
  const fmtN = v => typeof v === 'number' ? String(+v.toFixed(10)).replace('.', ',') : typeof v === 'boolean' ? (v ? 'VERO' : 'FALSO') : String(v ?? '');
  const eqLook = (v, x) => (typeof v === 'string' && typeof x === 'string') ? wild(v).test(x) : compare(v, x) === 0 && rank(v) === rank(x);
  const need = (a, n, name) => { if (a.length < n) throw new XE('#ERRORE', name + ' ha bisogno di almeno ' + n + ' argomenti.'); };

  const LAZY = {
    'SE': (a, ev) => { need(a, 2, 'SE'); return toBool(ev(a[0])) ? ev(a[1]) : (a[2] ? ev(a[2]) : false); },
    'PIÙ.SE': (a, ev) => { if (a.length % 2) throw new XE('#ERRORE', 'PIÙ.SE vuole coppie condizione;valore.'); for (let i = 0; i < a.length; i += 2) if (toBool(ev(a[i]))) return ev(a[i + 1]); throw new XE('#N/D', 'Nessuna condizione di PIÙ.SE è vera: aggiungi VERO;"…" come ultima coppia.'); },
    'SE.ERRORE': (a, ev) => { need(a, 2, 'SE.ERRORE'); try { const v = ev(a[0]); return v; } catch (e) { if (e instanceof XE && e.code !== '#ERRORE' && e.code !== '#NOME?') return ev(a[1]); throw e; } },
    'SE.NON.DISP': (a, ev) => { need(a, 2, 'SE.NON.DISP'); try { return ev(a[0]); } catch (e) { if (e instanceof XE && e.code === '#N/D') return ev(a[1]); throw e; } },
    'VAL.ERRORE': (a, ev) => { try { ev(a[0]); return false; } catch (e) { if (e instanceof XE && e.code !== '#ERRORE' && e.code !== '#NOME?') return true; throw e; } }
  };
  const FN = {
    'SOMMA': a => nums(a).reduce((x, y) => x + y, 0),
    'MEDIA': a => { const n = nums(a); if (!n.length) throw new XE('#DIV/0!', 'Non ci sono numeri da mediare.'); return n.reduce((x, y) => x + y, 0) / n.length; },
    'MIN': a => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
    'MAX': a => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
    'CONTA.NUMERI': a => a.flatMap(flat).filter(v => typeof v === 'number').length,
    'CONTA.VALORI': a => a.flatMap(flat).filter(v => !empty(v)).length,
    'CONTA.VUOTE': a => a.flatMap(flat).filter(v => empty(v)).length,
    'ARROTONDA': a => { need(a, 2, 'ARROTONDA'); const x = toNum(a[0]), d = toNum(a[1]), k = 10 ** d; return Math.sign(x) * Math.round(Math.abs(x) * k + 1e-9) / k; },
    'ASS': a => Math.abs(toNum(a[0])),
    'CONTA.SE': a => { need(a, 2, 'CONTA.SE'); const f = crit(a[1]); return flat(a[0]).filter(f).length; },
    'CONTA.PIÙ.SE': a => { if (a.length < 2 || a.length % 2) throw new XE('#ERRORE', 'CONTA.PIÙ.SE vuole coppie intervallo;criterio.'); const base = flat(a[0]); for (let i = 2; i < a.length; i += 2) sameShape(a[0], a[i], 'CONTA.PIÙ.SE'); return base.filter((_, k) => { for (let i = 0; i < a.length; i += 2) if (!crit(a[i + 1])(flat(a[i])[k])) return false; return true; }).length; },
    'SOMMA.SE': a => { need(a, 2, 'SOMMA.SE'); const f = crit(a[1]); const s = a[2] !== undefined ? a[2] : a[0]; sameShape(a[0], s, 'SOMMA.SE'); const sv = flat(s); return flat(a[0]).reduce((t, v, k) => t + (f(v) && typeof sv[k] === 'number' ? sv[k] : 0), 0); },
    'SOMMA.PIÙ.SE': a => { if (a.length < 3 || a.length % 2 === 0) throw new XE('#ERRORE', 'SOMMA.PIÙ.SE vuole: intervallo da sommare; poi coppie intervallo;criterio.'); const sv = flat(a[0]); for (let i = 1; i < a.length; i += 2) sameShape(a[0], a[i], 'SOMMA.PIÙ.SE'); return sv.reduce((t, v, k) => { for (let i = 1; i < a.length; i += 2) if (!crit(a[i + 1])(flat(a[i])[k])) return t; return t + (typeof v === 'number' ? v : 0); }, 0); },
    'MEDIA.SE': a => { need(a, 2, 'MEDIA.SE'); const f = crit(a[1]); const s = a[2] !== undefined ? a[2] : a[0]; sameShape(a[0], s, 'MEDIA.SE'); const sv = flat(s); const o = flat(a[0]).map((v, k) => f(v) && typeof sv[k] === 'number' ? sv[k] : null).filter(x => x !== null); if (!o.length) throw new XE('#DIV/0!', 'Nessuna riga rispetta il criterio.'); return o.reduce((x, y) => x + y, 0) / o.length; },
    'MEDIA.PIÙ.SE': a => { if (a.length < 3 || a.length % 2 === 0) throw new XE('#ERRORE', 'MEDIA.PIÙ.SE vuole: intervallo della media; poi coppie intervallo;criterio.'); const sv = flat(a[0]); for (let i = 1; i < a.length; i += 2) sameShape(a[0], a[i], 'MEDIA.PIÙ.SE'); const o = sv.filter((v, k) => { if (typeof v !== 'number') return false; for (let i = 1; i < a.length; i += 2) if (!crit(a[i + 1])(flat(a[i])[k])) return false; return true; }); if (!o.length) throw new XE('#DIV/0!', 'Nessuna riga rispetta tutti i criteri.'); return o.reduce((x, y) => x + y, 0) / o.length; },
    'E': a => { if (!a.length) throw new XE('#ERRORE', 'E ha bisogno di almeno una condizione.'); return a.flatMap(flat).every(toBool); },
    'O': a => { if (!a.length) throw new XE('#ERRORE', 'O ha bisogno di almeno una condizione.'); return a.flatMap(flat).some(toBool); },
    'NON': a => !toBool(a[0]),
    'CERCA.VERT': a => {
      need(a, 3, 'CERCA.VERT'); const v = isR(a[0]) ? flat(a[0])[0] : a[0], tab = a[1]; if (!isR(tab)) throw new XE('#VALORE!', 'Il secondo argomento deve essere la tabella in cui cercare.');
      const col = toNum(a[2]); if (col < 1) throw new XE('#VALORE!', 'Il numero di colonna parte da 1.'); if (col > tab.rows[0].length) throw new XE('#RIF!', 'La tabella non ha così tante colonne: conta le colonne partendo dalla prima della tabella.');
      const approx = a[3] === undefined ? true : toBool(a[3]);
      if (!approx) { const r = tab.rows.find(r => eqLook(v, r[0])); if (!r) throw new XE('#N/D', 'Il valore cercato non c\'è nella prima colonna della tabella.'); return r[col - 1]; }
      let best = null; for (const r of tab.rows) { if (empty(r[0])) continue; if (compare(r[0], v) <= 0 && rank(r[0]) === rank(v)) best = r; else if (compare(r[0], v) > 0) break; }
      if (!best) throw new XE('#N/D', 'Il valore è più piccolo del primo scaglione.'); return best[col - 1];
    },
    'CERCA.X': a => {
      need(a, 3, 'CERCA.X'); const v = isR(a[0]) ? flat(a[0])[0] : a[0], lk = vec(a[1]);
      const ret = a[2]; const rr = isR(ret) ? ret.rows : [[ret]];
      const vert = isR(a[1]) && a[1].rows.length > 1; const mm = a[4] === undefined ? 0 : toNum(a[4]); const sm = a[5] === undefined ? 1 : toNum(a[5]);
      const idx = [...lk.keys()]; if (sm < 0) idx.reverse();
      let hit = -1;
      for (const i of idx) { if (mm === 2 ? (typeof v === 'string' && typeof lk[i] === 'string' && wild(v).test(lk[i])) : (compare(v, lk[i]) === 0 && rank(v) === rank(lk[i]))) { hit = i; break; } }
      if (hit < 0 && (mm === -1 || mm === 1)) { let bv = null; for (const i of idx) { const x = lk[i]; if (rank(x) !== rank(v) || empty(x)) continue; const c = compare(x, v); if (mm === -1 && c < 0 && (bv === null || compare(x, bv) > 0)) { bv = x; hit = i; } if (mm === 1 && c > 0 && (bv === null || compare(x, bv) < 0)) { bv = x; hit = i; } } }
      if (hit < 0) { if (a[3] !== undefined && a[3] !== null && !(a[3] && a[3].omit)) return a[3]; throw new XE('#N/D', 'Il valore cercato non c\'è. Puoi usare il quarto argomento di CERCA.X per un messaggio.'); }
      if (vert) { const row = rr[hit]; if (!row) throw new XE('#VALORE!', 'Le matrici di ricerca e di restituzione devono avere la stessa altezza.'); return row.length === 1 ? row[0] : R([row]); }
      const col = rr.map(r => r[hit]); return col.length === 1 ? col[0] : R(col.map(x => [x]));
    },
    'INDICE': a => { need(a, 2, 'INDICE'); const m = isR(a[0]) ? a[0].rows : [[a[0]]]; let r = toNum(a[1]), c = a[2] === undefined ? 0 : toNum(a[2]); if (c === 0 && m.length === 1) { c = r; r = 1; } if (c === 0) c = 1; const row = m[r - 1]; if (!row || row[c - 1] === undefined) throw new XE('#RIF!', 'La riga o la colonna richiesta è fuori dall\'intervallo.'); return row[c - 1]; },
    'CONFRONTA': a => { need(a, 2, 'CONFRONTA'); const v = isR(a[0]) ? flat(a[0])[0] : a[0], lk = vec(a[1]); const ty = a[2] === undefined ? 1 : toNum(a[2]);
      if (ty === 0) { const i = lk.findIndex(x => eqLook(v, x)); if (i < 0) throw new XE('#N/D', 'Il valore non c\'è nell\'intervallo.'); return i + 1; }
      let hit = -1; for (let i = 0; i < lk.length; i++) { if (empty(lk[i])) continue; const c = compare(lk[i], v); if (ty > 0 ? c <= 0 : c >= 0) hit = i; else break; } if (hit < 0) throw new XE('#N/D', 'Nessun valore adatto.'); return hit + 1; },
    'RIGHE': a => isR(a[0]) ? a[0].rows.length : 1,
    'COLONNE': a => isR(a[0]) ? a[0].rows[0].length : 1,
    'CONCAT': a => a.flatMap(flat).map(fmtN).join(''),
    'MAIUSC': a => fmtN(a[0]).toUpperCase(),
    'VERO': () => true, 'FALSO': () => false
  };

  // altri fogli: ctx.sheets = { 'Nome foglio': celle }. Le colonne intere (A:A) arrivano fino all'ultima riga usata in tutto il file.
  function sheetCells(ctx, sh) {
    if (sh === null || sh === undefined) return ctx.cells;
    const all = ctx.sheets || {}; const k = Object.keys(all).find(x => x.toLowerCase() === sh.toLowerCase());
    if (k === undefined) throw new XE('#RIF!', `Non esiste un foglio chiamato «${sh}». Se il nome ha spazi va tra apici: '${sh}'!A1.`);
    return all[k];
  }
  function maxRow(ctx) {
    let m = 1; for (const cells of [ctx.cells, ...Object.values(ctx.sheets || {})]) for (const k in cells) { const r = +k.replace(/^[A-Z]+/, ''); if (r > m) m = r; }
    return m;
  }
  function evalNode(n, ctx) {
    const ev = x => evalNode(x, ctx);
    switch (n.t) {
      case 'v': return n.v;
      case 'omit': return { omit: true };
      case 'ref': { const v = sheetCells(ctx, n.sh)[n.a.replace(/\$/g, '')]; return v === undefined ? '' : v; }
      case 'rng': { const cells = sheetCells(ctx, n.sh); const a = splitRef(n.a), b = n.col ? { c: splitRef(n.b.replace(/0$/, '1')).c, r: maxRow(ctx) } : splitRef(n.b); const rows = []; for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) { const row = []; for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) { const v = cells[colName(c) + r]; row.push(v === undefined ? '' : v); } rows.push(row); } return R(rows); }
      case 'tname': case 'sref': {
        const tabs = ctx.tables || [];
        const name = n.t === 'tname' ? n.name : n.table;
        let tb = name ? tabs.find(x => x.name.toLowerCase() === name.toLowerCase()) : tabs.find(x => ctx.row > x.r0 && ctx.row <= x.r1);
        if (!tb) { if (n.t === 'tname') throw new XE('#NOME?', EN[name.toUpperCase()] ? `${name} è il nome inglese: in italiano si scrive ${EN[name.toUpperCase()]}.` : `Excel non conosce «${name}». Manca una parentesi, o il nome della tabella è scritto male?`); throw new XE('#NOME?', name ? `Non esiste una tabella chiamata «${name}».` : 'Il riferimento [@…] funziona solo dentro una tabella.'); }
        let c0 = tb.c0, c1 = tb.c0 + tb.cols.length - 1;
        if (n.t === 'sref' && n.col) { const ci = tb.cols.findIndex(x => x.toLowerCase() === n.col.toLowerCase()); if (ci < 0) throw new XE('#RIF!', `La tabella ${tb.name} non ha una colonna «${n.col}». Colonne: ${tb.cols.join(', ')}.`); c0 = c1 = tb.c0 + ci; }
        if (n.at) { if (!(ctx.row > tb.r0 && ctx.row <= tb.r1)) throw new XE('#VALORE!', '[@…] prende il valore della stessa riga: va usato in una riga della tabella.'); const v = ctx.cells[colName(c0) + ctx.row]; return v === undefined ? '' : v; }
        const rows = []; for (let r = tb.r0 + 1; r <= tb.r1; r++) { const row = []; for (let c = c0; c <= c1; c++) { const v = ctx.cells[colName(c) + r]; row.push(v === undefined ? '' : v); } rows.push(row); } return R(rows);
      }
      case 'neg': return -toNum(ev(n.x));
      case 'op': {
        if (n.o === '&') return fmtN(single(ev(n.l))) + fmtN(single(ev(n.r)));
        const l = ev(n.l), r = ev(n.r);
        if (['=', '<', '>', '<=', '>=', '<>'].includes(n.o)) { const c = compare(single(l), single(r)); return { '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 }[n.o]; }
        const x = toNum(l), y = toNum(r);
        if (n.o === '+') return x + y; if (n.o === '-') return x - y; if (n.o === '*') return x * y; if (n.o === '^') return x ** y;
        if (y === 0) throw new XE('#DIV/0!', 'Stai dividendo per zero o per una cella vuota.'); return x / y;
      }
      case 'fn': {
        if (LAZY[n.name]) return LAZY[n.name](n.args.map(a => a.t === 'omit' ? { t: 'v', v: '' } : a), ev);
        const f = FN[n.name];
        if (!f) throw new XE('#NOME?', EN[n.name] ? `${n.name} è il nome inglese: nell'Excel italiano si scrive ${EN[n.name]}.` : `Excel non conosce la funzione «${n.name}». Controlla come è scritta.`);
        const args = n.args.map(a => a.t === 'omit' ? undefined : ev(a));
        return f(args);
      }
    }
  }
  const single = v => { if (isR(v)) { if (v.rows.length === 1 && v.rows[0].length === 1) return v.rows[0][0]; throw new XE('#VALORE!', 'Qui serve un solo valore, non un intervallo.'); } return v; };

  function run(formula, ctx) {
    const f = String(formula).trim();
    if (!f.startsWith('=')) { const n = numText(f); return { v: n !== null ? n : f }; }
    try { const v = single(evalNode(parse(f.slice(1)), ctx)); return { v: v && v.omit ? '' : v }; }
    catch (e) { return { e: e instanceof XE ? e : new XE('#ERRORE', 'Formula non valida.') }; }
  }
  const shift = (f, dr, dc) => f.replace(/("[^"]*")|(\[[^\]]*\])|(?<![A-Za-zÀ-ÿ._])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9(\[_])/g, (m, s, b, a, col, d, row) => s || b ? m : a + (a ? col.toUpperCase() : colName(colIdx(col.toUpperCase()) + dc)) + d + (d ? row : (+row + dr)));
  const same = (a, b) => {
    if (a && a.e) return b && b.e && a.e.code === b.e.code;
    if (b && b.e) return false;
    const x = a.v, y = b.v;
    if (typeof y === 'number') return typeof x === 'number' && Math.abs(x - y) <= 1e-6 * Math.max(1, Math.abs(y));
    if (typeof y === 'boolean') return x === y;
    return typeof x === 'string' && x.trim().toLowerCase() === String(y).trim().toLowerCase();
  };
  const fmt = v => typeof v === 'number' ? v.toLocaleString('it-IT', { maximumFractionDigits: 2 }) : typeof v === 'boolean' ? (v ? 'VERO' : 'FALSO') : String(v ?? '');
  G.XL = { run, shift, same, fmt, colName, colIdx, splitRef };
})(typeof window !== 'undefined' ? window : globalThis);
