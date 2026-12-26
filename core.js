/* Plumbline core: formula parsing, evaluation, checks and workbook comparison.
   No Excel or browser dependency, so all of it can be tested in Node. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const MAXR = 1048576, MAXC = 16384;

  /* ---------- addresses ---------- */
  function colName(c) { let s = ""; for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; }
  function colIndex(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  function addr(r, c) { return colName(c) + (r + 1); }
  function quoteSheet(s) { return /^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) && !/^R\d*C\d*$/i.test(s) ? s : "'" + s.replace(/'/g, "''") + "'"; }
  function rangeAddr(n) {
    if (n.kind === "cols") return colName(n.c1) + ":" + colName(n.c2);
    if (n.kind === "rows") return (n.r1 + 1) + ":" + (n.r2 + 1);
    const a = addr(n.r1, n.c1);
    return n.r1 === n.r2 && n.c1 === n.c2 ? a : a + ":" + addr(n.r2, n.c2);
  }

  /* ---------- tokenizer ---------- */
  const SHEET = /^(?:'((?:[^']|'')+)'|([\w.\u00C0-\uFFFF\[\]]+(?::[\w.\u00C0-\uFFFF]+)?))!/;
  const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(.\u00C0-\uFFFF])/;
  const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(.!\u00C0-\uFFFF])/;
  const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(.!])/;
  const IDENT = /^[A-Za-z_\\\u00C0-\uFFFF][\w.\\?\u00C0-\uFFFF]*/;
  const ERR = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)/i;

  function tryRef(s) {
    let m, len;
    const cellOk = (x) => x && colIndex(x[2]) < MAXC && +x[4] >= 1 && +x[4] <= MAXR;
    if ((m = CELL.exec(s)) && cellOk(m)) {
      len = m[0].length;
      const t = { t: "ref", kind: "cell", r1: +m[4] - 1, c1: colIndex(m[2]), abs: [!!m[3], !!m[1], !!m[3], !!m[1]] };
      t.r2 = t.r1; t.c2 = t.c1;
      if (s[len] === ":") {
        const m2 = CELL.exec(s.slice(len + 1));
        if (cellOk(m2)) {
          t.kind = "range"; t.r2 = +m2[4] - 1; t.c2 = colIndex(m2[2]); t.abs[2] = !!m2[3]; t.abs[3] = !!m2[1];
          len += 1 + m2[0].length;
          if (t.r2 < t.r1) { [t.r1, t.r2] = [t.r2, t.r1]; [t.abs[0], t.abs[2]] = [t.abs[2], t.abs[0]]; }
          if (t.c2 < t.c1) { [t.c1, t.c2] = [t.c2, t.c1]; [t.abs[1], t.abs[3]] = [t.abs[3], t.abs[1]]; }
        }
      }
      if (s[len] === "#") { t.spill = true; len++; }
      return { t, len };
    }
    if ((m = COLS.exec(s)) && colIndex(m[2]) < MAXC && colIndex(m[4]) < MAXC) {
      const a = colIndex(m[2]), b = colIndex(m[4]);
      return { len: m[0].length, t: { t: "ref", kind: "cols", r1: 0, r2: MAXR - 1, c1: Math.min(a, b), c2: Math.max(a, b), abs: [true, !!m[1], true, !!m[3]] } };
    }
    if ((m = ROWS.exec(s)) && +m[2] >= 1 && +m[4] >= 1) {
      const a = +m[2] - 1, b = +m[4] - 1;
      return { len: m[0].length, t: { t: "ref", kind: "rows", r1: Math.min(a, b), r2: Math.max(a, b), c1: 0, c2: MAXC - 1, abs: [!!m[1], true, !!m[3], true] } };
    }
    return null;
  }

  function tokenize(f) {
    let i = f[0] === "=" ? 1 : 0;
    const out = [];
    const endsOperand = () => { const p = out[out.length - 1]; return !!p && (["num", "str", "bool", "err", "ref", "name", "arr"].includes(p.t) || p.v === ")"); };
    const push = (t, len) => { t.s = i; t.e = i + len; t.text = f.slice(i, i + len); out.push(t); i += len; };
    while (i < f.length) {
      const s = f.slice(i), ch = f[i];
      let m;
      if (/\s/.test(ch)) {
        const len = /^\s+/.exec(s)[0].length;
        const next = f[i + len];
        if (endsOperand() && next && /[A-Za-z_$'(\\\d]/.test(next)) push({ t: "op", v: " " }, len); else i += len;
        continue;
      }
      if (ch === '"') { m = /^"((?:[^"]|"")*)"/.exec(s); if (!m) throw new Error("Text is missing its closing quote"); push({ t: "str", v: m[1].replace(/""/g, '"') }, m[0].length); continue; }
      if (ch === "{") {
        m = /^\{(?:"(?:[^"]|"")*"|[^}"])*\}/.exec(s); if (!m) throw new Error("Unclosed {");
        const rows = [[]]; const re = /"((?:[^"]|"")*)"|([,;])|([^,;"\s]+)/g; let k;
        const body = m[0].slice(1, -1);
        while ((k = re.exec(body))) {
          if (k[2] === ";") rows.push([]);
          else if (k[1] !== undefined) rows[rows.length - 1].push(k[1].replace(/""/g, '"'));
          else if (k[3]) { const x = k[3]; rows[rows.length - 1].push(/^true$/i.test(x) ? true : /^false$/i.test(x) ? false : x[0] === "#" ? { err: x } : +x); }
        }
        push({ t: "arr", v: rows }, m[0].length); continue;
      }
      if ((m = ERR.exec(s))) { push({ t: "err", v: m[0].toUpperCase() }, m[0].length); continue; }
      if ((m = SHEET.exec(s))) {
        const raw = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
        const rest = s.slice(m[0].length);
        const meta = { sheet: raw };
        if (/\[/.test(raw)) meta.ext = true;
        else if (raw.includes(":")) meta.multi = true;
        const r = tryRef(rest);
        if (r) { push(Object.assign(r.t, meta), m[0].length + r.len); continue; }
        const e = ERR.exec(rest);
        if (e) { push({ t: "err", v: e[0].toUpperCase() }, m[0].length + e[0].length); continue; }
        const n = IDENT.exec(rest);
        if (n) { push(Object.assign({ t: "name", v: n[0] }, meta), m[0].length + n[0].length); continue; }
      }
      const r = tryRef(s);
      if (r) { push(r.t, r.len); continue; }
      if ((m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(s))) { push({ t: "num", v: +m[0] }, m[0].length); continue; }
      if ((m = IDENT.exec(s))) {
        const id = m[0];
        if (s[id.length] === "(") { push({ t: "func", v: id.replace(/^(_xlfn\.|_xlws\.|_xlpm\.)+/i, "").toUpperCase() }, id.length + 1); continue; }
        if (/^(true|false)$/i.test(id)) { push({ t: "bool", v: /^true$/i.test(id) }, id.length); continue; }
        let len = id.length;
        if (s[len] === "[") { let d = 0; do { if (s[len] === "[") d++; else if (s[len] === "]") d--; len++; } while (d > 0 && len < s.length); push({ t: "name", v: s.slice(0, len), table: true }, len); continue; }
        push({ t: "name", v: id }, len); continue;
      }
      if (ch === "[") { let d = 0, len = 0; do { if (s[len] === "[") d++; else if (s[len] === "]") d--; len++; } while (d > 0 && len < s.length); push({ t: "name", v: s.slice(0, len), table: true }, len); continue; }
      if ((m = /^(<=|>=|<>|[-+*\/^&=<>%,():@#])/.exec(s))) { push({ t: "op", v: m[0] }, m[0].length); continue; }
      throw new Error("Can't read '" + ch + "' in this formula");
    }
    return out;
  }

  /* ---------- parser ---------- */
  const BIN = { "=": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "<>": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5, " ": 8, ":": 9 };
  function parse(f) {
    const k = tokenize(f); let p = 0;
    const is = (v) => k[p] && k[p].t === "op" && k[p].v === v;
    const span = (n, s, e) => { n.s = s; n.e = e; n.text = f.slice(s, e).trim(); return n; };
    function expr(min) {
      let left = unary();
      for (;;) {
        const t = k[p];
        if (!t || t.t !== "op") break;
        if (t.v === "%") { p++; left = span({ t: "pct", args: [left] }, left.s, t.e); continue; }
        const b = BIN[t.v];
        if (!b || b < min) break;
        p++;
        const right = expr(b + 1);
        left = span({ t: "bin", op: t.v, args: [left, right] }, left.s, right.e);
      }
      return left;
    }
    function unary() {
      const t = k[p];
      if (!t) throw new Error("Formula ends unexpectedly");
      if (t.t === "op" && (t.v === "-" || t.v === "+" || t.v === "@")) { p++; const a = expr(6); return span({ t: "un", op: t.v, args: [a] }, t.s, a.e); }
      p++;
      if (t.t === "func") {
        const args = [];
        if (is(")")) { p++; return span({ t: "func", v: t.v, args }, t.s, k[p - 1].e); }
        for (;;) {
          if (is(",") || is(")")) args.push({ t: "empty", s: k[p].s, e: k[p].s, text: "" }); else args.push(expr(1));
          if (is(",")) { p++; continue; }
          if (is(")")) { p++; break; }
          throw new Error("Missing ) after " + t.v);
        }
        return span({ t: "func", v: t.v, args }, t.s, k[p - 1].e);
      }
      if (t.t === "op" && t.v === "(") {
        const a = expr(1);
        if (is(",")) { const args = [a]; while (is(",")) { p++; args.push(expr(1)); } if (!is(")")) throw new Error("Missing )"); p++; return span({ t: "union", args }, t.s, k[p - 1].e); }
        if (!is(")")) throw new Error("Missing )");
        p++;
        return span({ t: "paren", args: [a] }, t.s, k[p - 1].e);
      }
      if (t.t === "op") throw new Error("Unexpected '" + t.v + "'");
      return Object.assign({}, t);
    }
    const n = expr(1);
    if (p < k.length) throw new Error("Unexpected '" + k[p].text + "'");
    return n;
  }
  function walk(n, fn, parent, idx) { fn(n, parent, idx); (n.args || []).forEach((a, i) => walk(a, fn, n, i)); }

  /* ---------- evaluator ----------
     Values: number, string, boolean, null (blank), {err}, 2-D arrays. undefined = could not be calculated. */
  const E = (e) => ({ err: e });
  const isErr = (v) => !!v && typeof v === "object" && !Array.isArray(v) && "err" in v;
  const isArr = Array.isArray;
  class Unknown extends Error {}
  class XlErr extends Error { constructor(e) { super(e); this.e = e; } }
  const bad = (e) => { throw new XlErr(e); };
  function scalar(v) { if (isArr(v)) { if (v.length === 1 && v[0].length === 1) return v[0][0]; throw new Unknown(); } return v; }
  function num(v) {
    v = scalar(v);
    if (isErr(v)) bad(v.err);
    if (v === null || v === "" && false) return 0;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (typeof v === "string" && v.trim() !== "" && isFinite(+v)) return +v;
    bad("#VALUE!");
  }
  function str(v) { v = scalar(v); if (isErr(v)) bad(v.err); if (v === null) return ""; if (typeof v === "boolean") return v ? "TRUE" : "FALSE"; return typeof v === "number" ? String(+v.toPrecision(15)) : v; }
  function bool(v) { v = scalar(v); if (isErr(v)) bad(v.err); if (v === null) return false; if (typeof v === "string") { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; bad("#VALUE!"); } return !!v; }
  const grid = (v) => (isArr(v) ? v : [[v]]);
  const flat = (v) => (isArr(v) ? [].concat(...v) : [v]);
  /* numbers the way SUM sees them: text and booleans inside ranges are ignored */
  function nums(args) {
    const o = [];
    for (const a of args) {
      if (isArr(a)) { for (const r of a) for (const x of r) { if (isErr(x)) bad(x.err); if (typeof x === "number") o.push(x); } }
      else if (a !== null) o.push(num(a));
    }
    return o;
  }
  function rank(v) { return typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2; }
  function cmp(a, b) {
    if (isErr(a)) bad(a.err); if (isErr(b)) bad(b.err);
    if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
    if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
    if (rank(a) !== rank(b)) return rank(a) - rank(b);
    if (typeof a === "string") { a = a.toLowerCase(); b = b.toLowerCase(); }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  const OPS = {
    "+": (a, b) => num(a) + num(b), "-": (a, b) => num(a) - num(b), "*": (a, b) => num(a) * num(b),
    "/": (a, b) => { const x = num(a), d = num(b); if (d === 0) bad("#DIV/0!"); return x / d; },
    "^": (a, b) => { const r = Math.pow(num(a), num(b)); if (!isFinite(r) || isNaN(r)) bad("#NUM!"); return r; },
    "&": (a, b) => str(a) + str(b),
    "=": (a, b) => cmp(a, b) === 0, "<>": (a, b) => cmp(a, b) !== 0, "<": (a, b) => cmp(a, b) < 0, ">": (a, b) => cmp(a, b) > 0, "<=": (a, b) => cmp(a, b) <= 0, ">=": (a, b) => cmp(a, b) >= 0,
  };
  function safe(fn) { try { return fn(); } catch (e) { if (e instanceof XlErr) return E(e.e); throw e; } }
  function map2(a, b, fn) {
    if (!isArr(a) && !isArr(b)) return safe(() => fn(a, b));
    const A = grid(a), B = grid(b), R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
    if (R * C > 200000) throw new Unknown();
    const pick = (G, r, c) => { const rr = G.length === 1 ? 0 : r; const row = G[rr]; if (!row) return E("#N/A"); const cc = row.length === 1 ? 0 : c; return cc < row.length ? row[cc] : E("#N/A"); };
    const o = [];
    for (let r = 0; r < R; r++) { const row = []; for (let c = 0; c < C; c++) row.push(safe(() => fn(pick(A, r, c), pick(B, r, c)))); o.push(row); }
    return o;
  }
  const map1 = (a, fn) => (isArr(a) ? a.map((r) => r.map((x) => safe(() => fn(x)))) : safe(() => fn(a)));

  function criterion(c) {
    c = scalar(c);
    if (isErr(c)) return (x) => isErr(x) && x.err === c.err;
    let op = "=", v = c;
    if (typeof c === "string") { const m = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/.exec(c); op = m[1] || "="; v = m[2]; if (v.trim() !== "" && isFinite(+v)) v = +v; else if (/^(true|false)$/i.test(v)) v = /^true$/i.test(v); }
    if (typeof v === "string" && (op === "=" || op === "<>")) {
      if (v === "") return (x) => { const blank = x === null || (x === "" && !(typeof c === "string" && c === "=")); return op === "=" ? blank : !blank; };
      const re = new RegExp("^" + v.replace(/~([*?~])|([*?])|([.+^${}()|[\]\\\/])/g, (m, esc, wild, lit) => (esc ? "\\" + esc : wild ? (wild === "*" ? "[\\s\\S]*" : "[\\s\\S]") : "\\" + lit)) + "$", "i");
      return (x) => { const hit = typeof x === "string" && re.test(x); return op === "=" ? hit : !hit; };
    }
    return (x) => {
      if (isErr(x)) return op === "<>";
      if (x === null || rank(x) !== rank(v)) return op === "<>";
      const k = cmp(x, v);
      return { "=": k === 0, "<>": k !== 0, "<": k < 0, ">": k > 0, "<=": k <= 0, ">=": k >= 0 }[op];
    };
  }
  function matchIfs(pairs) {
    const tests = []; let R = 0, C = 0;
    for (let i = 0; i < pairs.length; i += 2) { const g = grid(pairs[i]); tests.push([g, criterion(pairs[i + 1])]); R = Math.max(R, g.length); C = Math.max(C, g[0].length); }
    return { R, C, hit: (r, c) => tests.every(([g, t]) => t(g[r] && g[r][c] !== undefined ? g[r][c] : null)) };
  }
  function collectIfs(target, pairs) {
    const m = matchIfs(pairs), g = target && grid(target), o = [];
    for (let r = 0; r < m.R; r++) for (let c = 0; c < m.C; c++) if (m.hit(r, c)) { if (!g) o.push(1); else { const x = g[r] && g[r][c]; if (isErr(x)) bad(x.err); if (typeof x === "number") o.push(x); } }
    return o;
  }
  function find(needle, list, mode) {
    needle = scalar(needle); if (isErr(needle)) bad(needle.err);
    if (needle === null) needle = 0;
    if (mode === 0) { const wild = typeof needle === "string" && /[*?~]/.test(needle) ? criterion(needle) : null; const i = list.findIndex((x) => x !== null && !isErr(x) && (wild ? wild(x) : rank(x) === rank(needle) && cmp(x, needle) === 0)); if (i < 0) bad("#N/A"); return i; }
    let best = -1;
    for (let i = 0; i < list.length; i++) { const x = list[i]; if (x === null || isErr(x) || rank(x) !== rank(needle)) continue; const k = cmp(x, needle); if (mode > 0 ? k <= 0 : k >= 0) best = i; else break; }
    if (best < 0) bad("#N/A");
    return best;
  }
  function xfind(needle, list, mode) {
    needle = scalar(needle); if (isErr(needle)) bad(needle.err);
    if (needle === null) throw new Unknown();
    if (mode === 2) return find(needle, list, 0);
    let best = -1;
    for (let i = 0; i < list.length; i++) { const x = list[i]; if (x === null || isErr(x) || rank(x) !== rank(needle)) continue; const k = cmp(x, needle); if (k === 0) return i; if (mode === -1 && k < 0 && (best < 0 || cmp(x, list[best]) > 0)) best = i; if (mode === 1 && k > 0 && (best < 0 || cmp(x, list[best]) < 0)) best = i; }
    if (best < 0) bad("#N/A");
    return best;
  }
  /* Excel's date numbers, 1900 system, valid from 1 March 1900 */
  const DAY = 86400000, EPOCH = Date.UTC(1899, 11, 30);
  const toDate = (n) => { n = num(n); if (n < 61) throw new Unknown(); return new Date(EPOCH + Math.floor(n) * DAY); };
  const serial = (y, m, d) => Math.round((Date.UTC(y, m, d) - EPOCH) / DAY);
  function addMonths(n, k, end) { const d = toDate(n), y = d.getUTCFullYear(), m = d.getUTCMonth() + Math.trunc(num(k)); const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); return serial(y, m, end ? last : Math.min(d.getUTCDate(), last)); }
  function roundTo(x, d, how) {
    x = num(x); d = Math.trunc(num(d)); const p = Math.pow(10, Math.abs(d)); const s = Math.sign(x);
    let y = d >= 0 ? Math.abs(x) * p : Math.abs(x) / p; y = +y.toPrecision(15);
    y = how === "up" ? Math.ceil(y) : how === "down" ? Math.floor(y) : Math.floor(y + 0.5);
    return s * (d >= 0 ? y / p : y * p) || 0;
  }
  const sum = (a) => a.reduce((x, y) => x + y, 0);
  const opt = (a, i, d) => (i < a.length && a[i] !== null ? a[i] : d);
  const F = {
    SUM: (...a) => sum(nums(a)), MIN: (...a) => { const n = nums(a); return n.length ? n.reduce((x, y) => Math.min(x, y)) : 0; }, MAX: (...a) => { const n = nums(a); return n.length ? n.reduce((x, y) => Math.max(x, y)) : 0; },
    AVERAGE: (...a) => { const n = nums(a); if (!n.length) bad("#DIV/0!"); return sum(n) / n.length; },
    COUNT: (...a) => { let n = 0; for (const x of a) n += isArr(x) ? flat(x).filter((v) => typeof v === "number").length : typeof x === "number" ? 1 : 0; return n; },
    COUNTA: (...a) => { let n = 0; for (const x of a) n += flat(x).filter((v) => v !== null).length; return n; },
    COUNTBLANK: (a) => flat(a).filter((v) => v === null || v === "").length,
    PRODUCT: (...a) => nums(a).reduce((x, y) => x * y, 1),
    SUMPRODUCT: (...a) => { let g = a.map(grid); const R = g[0].length, C = g[0][0].length; if (g.some((x) => x.length !== R || x[0].length !== C)) bad("#VALUE!"); let s = 0; for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) { let p = 1; for (const x of g) { const v = x[r][c]; if (isErr(v)) bad(v.err); p *= typeof v === "number" ? v : 0; } s += p; } return s; },
    SUMIF: (rng, c, s) => sum(collectIfs(s === undefined ? rng : s, [rng, c])), SUMIFS: (s, ...p) => sum(collectIfs(s, p)),
    COUNTIF: (r, c) => collectIfs(null, [r, c]).length, COUNTIFS: (...p) => collectIfs(null, p).length,
    AVERAGEIF: (rng, c, s) => { const n = collectIfs(s === undefined ? rng : s, [rng, c]); if (!n.length) bad("#DIV/0!"); return sum(n) / n.length; },
    AVERAGEIFS: (s, ...p) => { const n = collectIfs(s, p); if (!n.length) bad("#DIV/0!"); return sum(n) / n.length; },
    MAXIFS: (s, ...p) => { const n = collectIfs(s, p); return n.length ? n.reduce((x, y) => Math.max(x, y)) : 0; }, MINIFS: (s, ...p) => { const n = collectIfs(s, p); return n.length ? n.reduce((x, y) => Math.min(x, y)) : 0; },
    AND: (...a) => logic(a).every(Boolean), OR: (...a) => logic(a).some(Boolean), NOT: (a) => map1(a, (x) => !bool(x)), XOR: (...a) => logic(a).filter(Boolean).length % 2 === 1, TRUE: () => true, FALSE: () => false,
    INDEX: (g, r, c) => {
      g = grid(g); r = Math.trunc(num(r)); let cc = c === undefined ? undefined : Math.trunc(num(c));
      if (cc === undefined) { if (g.length === 1) { cc = r; r = 1; } else cc = g[0].length === 1 ? 1 : 0; }
      if (r < 0 || cc < 0) bad("#VALUE!"); if (r > g.length || cc > g[0].length) bad("#REF!");
      if (r && cc) return g[r - 1][cc - 1]; if (r) return [g[r - 1]]; if (cc) return g.map((x) => [x[cc - 1]]); return g;
    },
    MATCH: (v, l, m) => find(v, flat(l), m === undefined ? 1 : Math.sign(num(m))) + 1,
    XMATCH: (v, l, m, s) => { if (s !== undefined && num(s) !== 1) throw new Unknown(); return xfind(v, flat(l), m === undefined ? 0 : num(m)) + 1; },
    VLOOKUP: (v, g, c, a) => { g = grid(g); c = Math.trunc(num(c)); if (c < 1) bad("#VALUE!"); if (c > g[0].length) bad("#REF!"); return g[find(v, g.map((r) => r[0]), a === undefined || bool(a) ? 1 : 0)][c - 1]; },
    HLOOKUP: (v, g, r, a) => { g = grid(g); r = Math.trunc(num(r)); if (r < 1) bad("#VALUE!"); if (r > g.length) bad("#REF!"); return g[r - 1][find(v, g[0], a === undefined || bool(a) ? 1 : 0)]; },
    XLOOKUP: (v, l, ret, nf, m, s) => {
      if (s !== undefined && num(s) !== 1) throw new Unknown();
      l = grid(l); ret = grid(ret); const vertical = l[0].length === 1; let i;
      try { i = xfind(v, flat(l), m === undefined || m === null ? 0 : num(m)); } catch (e) { if (e instanceof XlErr && e.e === "#N/A" && nf !== undefined && nf !== null) return nf; throw e; }
      const o = vertical ? [ret[i]] : ret.map((r) => [r[i]]); return o.length === 1 && o[0].length === 1 ? o[0][0] : o;
    },
    ROUND: (x, d) => map1(x, (v) => roundTo(v, d)), ROUNDUP: (x, d) => map1(x, (v) => roundTo(v, d, "up")), ROUNDDOWN: (x, d) => map1(x, (v) => roundTo(v, d, "down")), TRUNC: (x, d) => map1(x, (v) => roundTo(v, d === undefined ? 0 : d, "down")),
    ABS: (x) => map1(x, (v) => Math.abs(num(v))), INT: (x) => map1(x, (v) => Math.floor(num(v))), SIGN: (x) => map1(x, (v) => Math.sign(num(v))),
    MOD: (a, b) => map2(a, b, (x, y) => { x = num(x); y = num(y); if (!y) bad("#DIV/0!"); return x - y * Math.floor(x / y); }),
    SQRT: (x) => { x = num(x); if (x < 0) bad("#NUM!"); return Math.sqrt(x); }, POWER: (a, b) => map2(a, b, OPS["^"]), EXP: (x) => Math.exp(num(x)), LN: (x) => { x = num(x); if (x <= 0) bad("#NUM!"); return Math.log(x); }, LOG10: (x) => { x = num(x); if (x <= 0) bad("#NUM!"); return Math.log10(x); }, PI: () => Math.PI,
    LARGE: (a, k) => nth(a, k, (x, y) => y - x), SMALL: (a, k) => nth(a, k, (x, y) => x - y), MEDIAN: (...a) => { const n = nums(a).sort((x, y) => x - y); if (!n.length) bad("#NUM!"); const h = n.length >> 1; return n.length % 2 ? n[h] : (n[h - 1] + n[h]) / 2; },
    DATE: (y, m, d) => { y = Math.trunc(num(y)); if (y < 1900) y += 1900; return serial(y, Math.trunc(num(m)) - 1, Math.trunc(num(d))); },
    YEAR: (x) => map1(x, (v) => toDate(v).getUTCFullYear()), MONTH: (x) => map1(x, (v) => toDate(v).getUTCMonth() + 1), DAY: (x) => map1(x, (v) => toDate(v).getUTCDate()),
    EDATE: (x, k) => addMonths(x, k, false), EOMONTH: (x, k) => addMonths(x, k, true), DAYS: (a, b) => Math.trunc(num(a)) - Math.trunc(num(b)),
    ISERROR: (x) => map1(x, isErr), ISERR: (x) => map1(x, (v) => isErr(v) && v.err !== "#N/A"), ISNA: (x) => map1(x, (v) => isErr(v) && v.err === "#N/A"),
    ISNUMBER: (x) => map1(x, (v) => typeof v === "number"), ISTEXT: (x) => map1(x, (v) => typeof v === "string"), ISBLANK: (x) => map1(x, (v) => v === null), ISLOGICAL: (x) => map1(x, (v) => typeof v === "boolean"),
    NA: () => bad("#N/A"), N: (x) => { x = scalar(x); if (isErr(x)) bad(x.err); return typeof x === "number" ? x : x === true ? 1 : 0; },
    NPV: (r, ...a) => { r = num(r); return nums(a).reduce((s, x, i) => s + x / Math.pow(1 + r, i + 1), 0); },
    PMT: (r, n, pv, fv, ty) => { r = num(r); n = num(n); pv = num(pv); fv = num(fv === undefined ? 0 : fv); ty = num(ty === undefined ? 0 : ty); if (r === 0) return -(pv + fv) / n; const q = Math.pow(1 + r, n); return (-r * (pv * q + fv)) / ((1 + r * ty) * (q - 1)); },
    CONCATENATE: (...a) => a.map(str).join(""), CONCAT: (...a) => a.map((x) => flat(x).map(str).join("")).join(""), TEXTJOIN: (d, skip, ...a) => { const l = [].concat(...a.map(flat)).map(str); return (bool(skip) ? l.filter((x) => x !== "") : l).join(str(d)); },
    LEFT: (s, n) => str(s).slice(0, n === undefined ? 1 : num(n)), RIGHT: (s, n) => { n = n === undefined ? 1 : num(n); return n ? str(s).slice(-n) : ""; }, MID: (s, a, n) => str(s).substr(num(a) - 1, num(n)), LEN: (s) => str(s).length, UPPER: (s) => str(s).toUpperCase(), LOWER: (s) => str(s).toLowerCase(), TRIM: (s) => str(s).replace(/ +/g, " ").replace(/^ | $/g, ""),
    TRANSPOSE: (g) => { g = grid(g); return g[0].map((_, c) => g.map((r) => r[c])); },
  };
  function logic(a) { const o = []; for (const x of a) { if (isArr(x)) flat(x).forEach((v) => { if (isErr(v)) bad(v.err); if (typeof v === "number" || typeof v === "boolean") o.push(!!v); }); else o.push(bool(x)); } if (!o.length) bad("#VALUE!"); return o; }
  function nth(a, k, by) { const n = nums([a]).sort(by); k = Math.ceil(num(k)); if (k < 1 || k > n.length) bad("#NUM!"); return n[k - 1]; }

  /* Fills node.value for every node, and node.idle where Excel would not use that branch. */
  function evaluate(n, ctx, idle) {
    n.idle = !!idle;
    let v;
    try { v = calc(n, ctx, idle); } catch (e) { if (e instanceof XlErr) v = E(e.e); else if (e instanceof Unknown) v = undefined; else throw e; }
    n.value = v;
    return v;
  }
  function calc(n, ctx, idle) {
    const ev = (a, off) => { const v = evaluate(a, ctx, idle || off); return v; };
    const need = (v) => { if (v === undefined) throw new Unknown(); return v; };
    switch (n.t) {
      case "num": case "str": case "bool": return n.v;
      case "err": return E(n.v);
      case "arr": return n.v;
      case "empty": return null;
      case "ref": return n.ext || n.multi || n.spill ? undefined : ctx.ref(n);
      case "name": return n.table || n.ext ? undefined : ctx.name(n);
      case "paren": return ev(n.args[0]);
      case "pct": return map1(need(ev(n.args[0])), (x) => num(x) / 100);
      case "un": { const a = ev(n.args[0]); need(a); if (n.op === "@") return scalar(a); return n.op === "-" ? map1(a, (x) => -num(x) || 0) : a; }
      case "union": n.args.forEach((a) => ev(a)); return undefined;
      case "bin": { const a = ev(n.args[0]), b = ev(n.args[1]); if (n.op === ":" || n.op === " ") return undefined; return map2(need(a), need(b), OPS[n.op]); }
      case "func": return callFn(n, ev, need, ctx, idle);
    }
  }
  function callFn(n, ev, need, ctx, idle) {
    const a = n.args, f = n.v;
    if (f === "LET" || f === "LAMBDA") { return undefined; }
    if (f === "IF") {
      const c = ev(a[0]);
      if (c === undefined || (isArr(c) && flat(c).length > 1)) { a.slice(1).forEach((x) => ev(x)); return undefined; }
      if (isErr(scalar(c))) { a.slice(1).forEach((x) => ev(x, true)); return scalar(c); }
      const t = bool(c), yes = a[1] ? ev(a[1], !t) : true, no = a[2] ? ev(a[2], t) : false;
      const r = t ? yes : no; return r === null ? 0 : r;
    }
    if (f === "IFERROR" || f === "IFNA") { const v = ev(a[0]); if (v === undefined || isArr(v)) { ev(a[1]); return undefined; } const hit = isErr(v) && (f === "IFERROR" || v.err === "#N/A"); const alt = ev(a[1], !hit); return hit ? (alt === null ? 0 : alt) : v; }
    if (f === "CHOOSE") { const k = ev(a[0]); const i = k === undefined ? 0 : Math.trunc(num(k)); const vs = a.slice(1).map((x, j) => ev(x, !!i && j + 1 !== i)); need(k); if (i < 1 || i > vs.length) bad("#VALUE!"); return vs[i - 1]; }
    if (f === "IFS") { let done = false, out, unknown = false; for (let i = 0; i + 1 < a.length; i += 2) { const c = ev(a[i], done); const v = ev(a[i + 1], done || (c !== undefined && !isErr(c) && !bool(c))); if (done) continue; if (c === undefined) { unknown = true; done = true; } else if (bool(c)) { out = v; done = true; } } if (unknown) return undefined; if (!done) bad("#N/A"); return out; }
    const vals = a.map((x) => ev(x));
    const ISX = /^IS/.test(f);
    vals.forEach(need);
    if (!Object.prototype.hasOwnProperty.call(F, f)) return undefined;
    if (!ISX) for (const v of vals) if (isErr(v) && f !== "COUNT" && f !== "COUNTA") return v;
    const r = F[f](...vals);
    if (typeof r === "number" && !isFinite(r)) return E("#NUM!");
    return r;
  }
  /* Same result as Excel's own cell value? */
  function agrees(a, b) {
    if (isArr(a)) a = a[0][0];
    if (a === null) a = 0; if (b === null || b === "") b = b === "" ? "" : 0;
    if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.err === b.err;
    if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
    return a === b;
  }

  /* ---------- checks ---------- */
  /* argument positions that are settings rather than assumptions, e.g. the 0 in MATCH(x, y, 0) */
  const SETTING_ARGS = { ROUND: [1], ROUNDUP: [1], ROUNDDOWN: [1], TRUNC: [1], INDEX: [1, 2, 3], MATCH: [2], XMATCH: [2, 3], VLOOKUP: [2, 3], HLOOKUP: [2, 3], XLOOKUP: [4, 5], OFFSET: [1, 2, 3, 4], LEFT: [1], RIGHT: [1], MID: [1, 2], DATE: [0, 1, 2], EDATE: [1], EOMONTH: [1], SUBTOTAL: [0], AGGREGATE: [0, 1], LARGE: [1], SMALL: [1], CHOOSE: [0], WEEKDAY: [1], YEARFRAC: [2], CEILING: [1], FLOOR: [1], MROUND: [1] };
  function hardcodes(ast, ignore) {
    const out = [];
    (function go(n, setting) {
      if (n.t === "num") { if (!setting && !ignore.has(n.v)) out.push(n.text); return; }
      (n.args || []).forEach((a, i) => go(a, n.t === "func" && (SETTING_ARGS[n.v] || []).includes(i) ? true : n.t === "func" ? false : setting));
    })(ast, false);
    return out;
  }
  const isF = (x) => typeof x === "string" && x[0] === "=";
  /* block: {sheet, r0, c0, formulas, r1c1, values, errors} with 2-D arrays of equal size */
  function check(block, opts) {
    const ignore = new Set((opts && opts.ignore) || [0, 1, 12, 100, 365, 1000]);
    const issues = [], cache = new Map();
    const span = (r, a, b) => { const x = addr(block.r0 + r, block.c0 + a); return a === b ? x : x + ":" + addr(block.r0 + r, block.c0 + b); };
    const add = (type, level, r, a, b, note, formula) => issues.push({ type, level, sheet: block.sheet, at: span(r, a, b), cells: b - a + 1, note, formula: formula || "", row: block.r0 + r, col: block.c0 + a });
    let formulas = 0;
    for (let r = 0; r < block.formulas.length; r++) {
      const fr = block.formulas[r], rr = block.r1c1[r], vr = block.values[r], er = block.errors[r], W = fr.length;
      /* errors, joined where neighbours share the same one */
      for (let c = 0; c < W; c++) if (er[c]) { let e = c; while (e + 1 < W && er[e + 1] && vr[e + 1] === vr[c]) e++; add("error", "high", r, c, e, "Shows " + vr[c], isF(fr[c]) ? fr[c] : ""); c = e; }
      /* hardcoded numbers, joined where the same formula is copied across */
      for (let c = 0; c < W; c++) {
        if (!isF(fr[c])) continue;
        let e = c; while (e + 1 < W && isF(fr[e + 1]) && rr[e + 1] === rr[c]) e++;
        formulas += e - c + 1;
        let h = cache.get(rr[c]);
        if (h === undefined) { try { h = hardcodes(parse(fr[c]), ignore); } catch (_) { h = []; } cache.set(rr[c], h); }
        if (h.length) add("hardcode", "medium", r, c, e, "Typed number" + (h.length > 1 ? "s" : "") + " in the formula: " + [...new Set(h)].join(", "), fr[c]);
        c = e;
      }
      /* row pattern */
      for (let c = 0; c < W; c++) {
        const filled = (x) => isF(fr[x]) || typeof vr[x] === "number";
        if (!filled(c)) continue;
        let e = c; while (e + 1 < W && filled(e + 1)) e++;
        const count = new Map(); let n = 0;
        for (let x = c; x <= e; x++) if (isF(fr[x])) { n++; count.set(rr[x], (count.get(rr[x]) || 0) + 1); }
        if (n >= 3) {
          const [main, k] = [...count].sort((a, b) => b[1] - a[1])[0];
          if (k >= 2 && k / n >= 0.6) {
            let first = -1, last = -1; for (let x = c; x <= e; x++) if (isF(fr[x]) && rr[x] === main) { if (first < 0) first = x; last = x; }
            for (let x = c; x <= e; x++) {
              if (isF(fr[x]) && rr[x] === main) continue;
              const inside = x > first && x < last;
              if (!isF(fr[x])) { if (inside) add("pattern", "high", r, x, x, "Typed number " + vr[x] + " inside a row of formulas", ""); }
              else add("pattern", inside ? "high" : "low", r, x, x, inside ? "Formula differs from the rest of the row" : "Formula differs at the edge of the row (often intended)", fr[x]);
            }
          }
        }
        c = e;
      }
    }
    return { issues, formulas };
  }

  /* ---------- .xlsx reading ---------- */
  const ENT = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
  const un = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => (e[0] === "#" ? String.fromCodePoint(/^#x/i.test(e) ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e] || m)).replace(/_x([0-9A-F]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
  const attr = (s, n) => { const m = new RegExp("(?:^|\\s)" + n + "=(?:\"([^\"]*)\"|'([^']*)')").exec(s); return m ? un(m[1] !== undefined ? m[1] : m[2]) : null; };
  const texts = (s) => { let o = "", m; const re = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g; s = s.replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, ""); while ((m = re.exec(s))) o += un(m[1]); return o; };
  function rewrite(f, fn) { let out = "", p = 0; for (const k of tokenize(f)) if (k.t === "ref") { const n = fn(k); if (n !== null) { out += f.slice(p, k.s) + n; p = k.e; } } return out + f.slice(p); }
  function refText(k, r1, c1, r2, c2) {
    const pre = k.sheet !== undefined ? /^('(?:[^']|'')+'|[^!]+)!/.exec(k.text)[0] : "", d = (b) => (b ? "$" : "");
    if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0) return pre + "#REF!";
    if (k.kind === "cols") return pre + d(k.abs[1]) + colName(c1) + ":" + d(k.abs[3]) + colName(c2);
    if (k.kind === "rows") return pre + d(k.abs[0]) + (r1 + 1) + ":" + d(k.abs[2]) + (r2 + 1);
    const a = d(k.abs[1]) + colName(c1) + d(k.abs[0]) + (r1 + 1);
    return pre + (k.kind === "cell" ? a : a + ":" + d(k.abs[3]) + colName(c2) + d(k.abs[2]) + (r2 + 1)) + (k.spill ? "#" : "");
  }
  const shift = (f, dr, dc) => rewrite(f, (k) => refText(k, k.kind === "cols" || k.abs[0] ? k.r1 : k.r1 + dr, k.kind === "rows" || k.abs[1] ? k.c1 : k.c1 + dc, k.kind === "cols" || k.abs[2] ? k.r2 : k.r2 + dr, k.kind === "rows" || k.abs[3] ? k.c2 : k.c2 + dc));

  function parseSheet(xml, shared) {
    const cells = new Map(), masters = new Map(); let maxR = -1, row = -1, col = -1, m;
    const re = /<(?:\w+:)?row\b([^>]*)>|<(?:\w+:)?c\b((?:[^>"']|"[^"]*"|'[^']*')*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
    while ((m = re.exec(xml))) {
      if (m[1] !== undefined) { const r = attr(m[1], "r"); row = r ? +r - 1 : row + 1; col = -1; continue; }
      const ref = attr(m[2], "r");
      if (ref) { const x = /^([A-Z]+)(\d+)$/.exec(ref); col = colIndex(x[1]); row = +x[2] - 1; } else col++;
      const body = m[3]; if (!body) continue;
      const t = attr(m[2], "t"), vm = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body), fm = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(body);
      let v = null, f = null;
      if (t === "inlineStr") v = texts(body);
      else if (vm) { const raw = un(vm[1]); v = t === "s" ? shared[+raw] : t === "str" || t === "e" || t === "d" ? raw : t === "b" ? raw === "1" : +raw; }
      if (fm) {
        const ft = attr(fm[1], "t"), si = attr(fm[1], "si"), src = fm[2] ? un(fm[2]) : "";
        if (ft === "shared" && !src) { const k = masters.get(si); if (k) { try { f = shift(k.f, row - k.r, col - k.c); } catch (_) { f = k.f; } } }
        else if (ft === "dataTable") f = "(data table)";
        else { f = src; if (ft === "shared") masters.set(si, { f, r: row, c: col }); }
        if (f) f = "=" + f.replace(/_xlfn\.|_xlws\.|_xlpm\./g, "");
      }
      if (v === null && !f) continue;
      cells.set(row * MAXC + col, { f, v, e: t === "e" });
      if (row > maxR) maxR = row;
    }
    return { cells, rows: maxR + 1 };
  }
  /* files: async (path) => string | null */
  async function readWorkbook(files) {
    const wb = await files("xl/workbook.xml");
    if (!wb) throw new Error("This isn't an .xlsx or .xlsm workbook. Save .xls and .xlsb files as .xlsx first.");
    const rels = (await files("xl/_rels/workbook.xml.rels")) || "", target = {}; let m, re = /<(?:\w+:)?Relationship\b([^>]*)>/g;
    while ((m = re.exec(rels))) { const t = attr(m[1], "Target"); target[attr(m[1], "Id")] = t[0] === "/" ? t.slice(1) : "xl/" + t; }
    const ss = (await files("xl/sharedStrings.xml")) || "", shared = []; re = /<(?:\w+:)?si\s*(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g;
    while ((m = re.exec(ss))) shared.push(m[1] ? texts(m[1]) : "");
    const sheets = []; re = /<(?:\w+:)?sheet\b([^>]*)>/g;
    while ((m = re.exec(wb))) { const id = /(?:^|\s)\w+:id="([^"]*)"/.exec(m[1]), path = id && target[id[1]]; if (!path || !/worksheets\//.test(path)) continue; const xml = await files(path); if (xml) sheets.push(Object.assign({ name: attr(m[1], "name") }, parseSheet(xml, shared))); }
    return { sheets };
  }

  /* ---------- comparison ---------- */
  function rowsOf(s) { const rows = Array.from({ length: s.rows }, () => []); for (const [k, x] of s.cells) rows[Math.floor(k / MAXC)].push([k % MAXC, x]); rows.forEach((r) => r.sort((a, b) => a[0] - b[0])); return rows; }
  function shape(f) { try { return rewrite(f, () => "#"); } catch (_) { return f; } }
  function signature(row, memo) { return row.map(([c, x]) => { if (x.f) { let s = memo.get(x.f); if (s === undefined) memo.set(x.f, (s = shape(x.f))); return c + "f" + s; } return c + (typeof x.v === "string" ? "s" + x.v : "n"); }).join("\u0001"); }
  const label = (row) => { const x = row.find(([, k]) => !k.f && typeof k.v === "string" && k.v.trim()); return x ? x[1].v.trim() : ""; };
  /* Myers shortest edit script; returns old->new row map (-1 = removed) */
  function align(a, b, la, lb) {
    const N = a.length, M = b.length, map = new Int32Array(N).fill(-1); let lo = 0, ea = N, eb = M;
    while (lo < ea && lo < eb && a[lo] === b[lo]) { map[lo] = lo; lo++; }
    while (ea > lo && eb > lo && a[ea - 1] === b[eb - 1]) { ea--; eb--; map[ea] = eb; }
    const n = ea - lo, k = eb - lo, limit = Math.min(n + k, 3000);
    if (n && k) {
      let V = new Map([[1, 0]]), trace = [], done = false;
      outer: for (let d = 0; d <= limit; d++) {
        trace.push(new Map(V)); 
        for (let q = -d; q <= d; q += 2) {
          let x = q === -d || (q !== d && (V.get(q - 1) ?? -1) < (V.get(q + 1) ?? -1)) ? V.get(q + 1) ?? 0 : (V.get(q - 1) ?? 0) + 1, y = x - q;
          while (x < n && y < k && a[lo + x] === b[lo + y]) { x++; y++; }
          V.set(q, x);
          if (x >= n && y >= k) { done = true; break outer; }
        }
        if (d > 1500) break;
      }
      if (done) {
        let x = n, y = k;
        for (let d = trace.length - 1; d >= 0; d--) {
          const W = trace[d], q = x - y, pq = q === -d || (q !== d && (W.get(q - 1) ?? -1) < (W.get(q + 1) ?? -1)) ? q + 1 : q - 1, px = d ? W.get(pq) : 0, py = d ? px - pq : 0;
          while (x > px && y > py && x > 0 && y > 0 && a[lo + x - 1] === b[lo + y - 1]) { x--; y--; map[lo + x] = lo + y; }
          x = px; y = py;
        }
      } else for (let i = 0; i < Math.min(n, k); i++) map[lo + i] = lo + i;
    }
    /* rows that were edited rather than moved: pair what is left between two matched rows */
    let i = 0, prev = -1;
    while (i < N) {
      if (map[i] >= 0) { prev = map[i]; i++; continue; }
      let j = i; while (j < N && map[j] < 0) j++;
      const end = j < N ? map[j] : M, olds = [], news = [];
      for (let x = i; x < j; x++) olds.push(x); for (let y = prev + 1; y < end; y++) news.push(y);
      let y0 = 0;
      for (const x of olds) { if (!la[x]) continue; const y = news.findIndex((z, q) => q >= y0 && lb[z] === la[x]); if (y >= 0) { map[x] = news[y]; y0 = y + 1; } }
      if (olds.length === news.length && olds.every((x) => map[x] < 0)) olds.forEach((x, q) => { map[x] = news[q]; });
      i = j; 
    }
    return map;
  }
  function relative(f, r, c) { try { return rewrite(f, (k) => (k.sheet !== undefined ? k.sheet + "!" : "") + "R" + (k.abs[0] ? k.r1 : "[" + (k.r1 - r) + "]") + "C" + (k.abs[1] ? k.c1 : "[" + (k.c1 - c) + "]") + ":R" + (k.abs[2] ? k.r2 : "[" + (k.r2 - r) + "]") + "C" + (k.abs[3] ? k.c2 : "[" + (k.c2 - c) + "]")); } catch (_) { return f; } }
  const same = (a, b) => a === b || (typeof a === "number" && typeof b === "number" && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)));

  function compare(oldWb, newWb) {
    const changes = [], memo = new Map(), pairs = []; let results = 0;
    const byName = new Map(newWb.sheets.map((s) => [s.name.toLowerCase(), s]));
    for (const o of oldWb.sheets) { const n = byName.get(o.name.toLowerCase()); if (!n) { changes.push({ kind: "sheet removed", sheet: o.name, at: "", cells: 1, old: o.name, new: "" }); continue; } byName.delete(o.name.toLowerCase()); const ro = rowsOf(o), rn = rowsOf(n); pairs.push({ o, n, ro, rn, map: align(ro.map((r) => signature(r, memo)), rn.map((r) => signature(r, memo)), ro.map(label), rn.map(label)) }); }
    for (const s of byName.values()) changes.push({ kind: "sheet added", sheet: s.name, at: "A1", cells: 1, old: "", new: s.name });
    const maps = new Map(pairs.map((p) => [p.o.name.toLowerCase(), p]));
    const mapRow = (p, r, dir) => { const m = p.map; if (r >= m.length) { const d = m.length ? p.rn.length - p.ro.length : 0; return r === MAXR - 1 ? r : r + d; } if (!dir) return m[r]; while (r >= 0 && r < m.length && m[r] < 0) r += dir; return r < 0 || r >= m.length ? -1 : m[r]; };
    /* old formula, rewritten to where its references sit in the new version */
    const moved = (f, own) => { try { return rewrite(f, (k) => { if (k.ext || k.multi || k.kind === "cols") return null; const p = k.sheet === undefined ? own : maps.get(k.sheet.toLowerCase()); if (!p) return null; const cell = k.r1 === k.r2; const a = mapRow(p, k.r1, cell ? 0 : 1), b = cell ? a : mapRow(p, k.r2, -1); return refText(k, a, k.c1, b, k.c2); }); } catch (_) { return f; } };
    const show = (x) => (!x ? "" : x.f ? x.f : x.v === null ? "" : String(x.v));
    for (const p of pairs) {
      const back = new Set(p.map);
      p.ro.forEach((row, r) => { if (p.map[r] < 0 && row.length) changes.push({ kind: "row removed", sheet: p.n.name, at: "", was: "row " + (r + 1), cells: row.length, old: label(row) || show(row[0][1]), new: "" }); });
      p.rn.forEach((row, r) => {
        if (back.has(r)) return;
        if (row.length) changes.push({ kind: "row added", sheet: p.n.name, at: addr(r, row[0][0]), row: r, cells: row.length, old: "", new: label(row) || show(row[0][1]) });
      });
      for (let r = 0; r < p.ro.length; r++) {
        const nr = p.map[r]; if (nr < 0) continue;
        const A = new Map(p.ro[r]), B = new Map(p.rn[nr]); let last = null;
        for (const c of [...new Set([...A.keys(), ...B.keys()])].sort((x, y) => x - y)) {
          const a = A.get(c), b = B.get(c); let kind = null;
          if (!a) kind = "added"; else if (!b) kind = "removed";
          else if (a.f && b.f) { if (a.f !== b.f && moved(a.f, p) !== b.f) kind = "formula"; else if (!same(a.v, b.v)) results++; }
          else if (a.f || b.f) kind = b.f ? "value → formula" : "formula → value";
          else if (!same(a.v, b.v)) kind = typeof a.v === "string" || typeof b.v === "string" ? "text" : "input";
          if (!kind) { last = null; continue; }
          const key = kind + "|" + (a && a.f ? relative(a.f, r, c) : show(a)) + "|" + (b && b.f ? relative(b.f, nr, c) : show(b));
          if (last && last.key === key && last.end === c - 1) { last.end = c; last.x.cells++; last.x.at = addr(nr, last.c) + ":" + addr(nr, c); continue; }
          const x = { kind, sheet: p.n.name, at: addr(nr, c), row: nr, was: nr !== r ? addr(r, c) : "", cells: 1, old: show(a), new: show(b), label: label(p.rn[nr]) };
          changes.push(x); last = { key, c, end: c, x };
        }
      }
    }
    return { changes, results };
  }

  return { colName, colIndex, addr, quoteSheet, rangeAddr, tokenize, parse, walk, evaluate, agrees, isErr, check, hardcodes, readWorkbook, parseSheet, shift, compare, MAXR, MAXC };
});
