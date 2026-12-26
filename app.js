(function () {
  "use strict";
  const $ = (id) => document.getElementById(id), H = () => window.Host;
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; };
  let busy = 0, live = false;
  const say = (t) => { $("status").textContent = t || ""; $("status").hidden = !t; };
  async function run(what, fn) {
    if (!live) { say("Open Plumbline from Excel's Formulas tab to use it."); return; }
    if (busy) return; busy++; say(what);
    try { await fn(); say(""); } catch (e) { console.error(e); say(e.code === "InvalidOperationInCellEditMode" ? "Finish editing the cell first, then try again." : e.message || String(e)); } finally { busy--; }
  }
  const fmt = new Intl.NumberFormat("en-GB", { maximumFractionDigits: 6 });
  function show(v) {
    if (v === undefined) return ["not calculated", "na"]; if (v === null) return ["blank", "na"];
    if (Core.isErr(v)) return [v.err, "err"];
    if (Array.isArray(v)) { const n = v.length * v[0].length; if (n === 1) return show(v[0][0]); return [v.length + " × " + v[0].length + " cells", "na"]; }
    if (typeof v === "boolean") return [v ? "TRUE" : "FALSE", ""];
    if (typeof v === "number") return [Math.abs(v) >= 1e15 || (v && Math.abs(v) < 1e-6) ? v.toExponential(4) : fmt.format(v), ""];
    return ["“" + v + "”", ""];
  }

  /* ---------- trace ---------- */
  let cur = null, history = [], rows = [], sel = 0, roots = [], token = 0;
  const ARG = { IF: ["test", "if true", "if false"], IFERROR: ["value", "if error"], IFNA: ["value", "if #N/A"], INDEX: ["range", "row", "column"], MATCH: ["find", "in", "type"], VLOOKUP: ["find", "table", "column", "approx."], HLOOKUP: ["find", "table", "row", "approx."], XLOOKUP: ["find", "in", "return", "if missing"], OFFSET: ["from", "rows", "columns", "height", "width"], SUMIF: ["range", "criterion", "sum"], PMT: ["rate", "periods", "present value"], NPV: ["rate"], ROUND: ["value", "digits"], EOMONTH: ["date", "months"], EDATE: ["date", "months"] };
  const target = (n, own) => (n.t === "ref" && !n.ext && !n.multi ? { sheet: n.sheet || own, address: Core.rangeAddr(n), r: n.r1, c: n.c1 } : null);
  function split(a) { const i = a.lastIndexOf("!"); return { sheet: a.slice(0, i).replace(/^'|'$/g, "").replace(/''/g, "'"), address: a.slice(i + 1).replace(/\$/g, "") }; }
  function fromAddress(sheet, address) { const n = Core.parse("=" + address); return { sheet, address, r: n.r1, c: n.c1, n }; }

  function item(n, own, role) {
    while (n.t === "paren") n = Object.assign({}, n.args[0], { idle: n.idle });
    const it = { text: n.text, value: n.value, idle: n.idle, role, node: n, to: target(n, own), open: false, kids: null, kind: n.t };
    if (n.to) it.to = n.to;
    if (n.t === "func" || n.t === "bin" || n.t === "un" || n.t === "pct" || n.t === "union") {
      let args = n.args;
      if (n.t === "bin" && /^[+&*]$/.test(n.op)) { args = []; (function flat(x) { if (x.t === "bin" && x.op === n.op) { flat(x.args[0]); flat(x.args[1]); } else args.push(x); })(n); }
      const names = n.t === "func" ? ARG[n.v] || (/^(SUM|COUNT|AVERAGE|MIN|MAX)IFS$/.test(n.v) ? n.args.map((_, i) => (n.v === "COUNTIFS" ? (i % 2 ? "criterion" : "range") : i === 0 ? "result" : i % 2 ? "range" : "criterion")) : []) : [];
      if (args.length) it.kids = () => args.filter((a) => a.t !== "empty").map((a) => item(a, own, names[n.args.indexOf(a)]));
    } else if (it.to && Array.isArray(n.value)) {
      it.kids = () => { const o = []; n.value.forEach((row, i) => row.forEach((v, j) => { if (v !== null && o.length < 200) { const r = it.to.r + i, c = it.to.c + j; o.push({ text: Core.addr(r, c), value: v, to: { sheet: it.to.sheet, address: Core.addr(r, c), r, c }, kind: "ref" }); } })); return o; };
    }
    return it;
  }

  async function load(p) {
    const my = ++token, x = await H().cell(p);
    let ast = null, warn = "";
    if (x.formula) {
      try { ast = Core.parse(x.formula); } catch (e) { warn = e.message + ". Plumbline can't split this formula."; }
      if (ast) {
        const refs = new Map(), names = new Map(); let dyn = false;
        Core.walk(ast, (n) => {
          if (n.t === "ref" && !n.ext && !n.multi && !n.spill) { const s = n.sheet || p.sheet, key = (s + "!" + Core.rangeAddr(n)).toLowerCase(); n.key = key; refs.set(key, { key, sheet: s, node: n }); }
          if (n.t === "name" && !n.table && !n.ext) names.set(n.v, { name: n.v, sheet: n.sheet });
          if (n.t === "func" && (n.v === "OFFSET" || n.v === "INDIRECT")) dyn = true;
        });
        const [vals, nm] = await Promise.all([H().values([...refs.values()]), H().names([...names.values()], p.sheet).catch(() => new Map())]);
        if (my !== token) return;
        Core.walk(ast, (n) => { const q = n.t === "name" && nm.get(n.v); if (q && q.address) { const s = split(q.address); try { n.to = fromAddress(s.sheet, s.address); } catch (_) {} } });
        const mine = Core.evaluate(ast, { ref: (n) => vals.get(n.key), name: (n) => { const q = nm.get(n.v); return q ? q.value : undefined; } });
        if (mine !== undefined && !Core.agrees(mine, x.value)) warn = "Plumbline gets " + show(mine)[0] + " here, Excel shows " + show(x.value)[0] + ". Trust Excel, and treat the part values below with care.";
        else if (dyn) warn = "OFFSET and INDIRECT pick their cells while calculating, so those links can't be followed.";
        ast.value = x.value;
      }
    }
    if (my !== token) return;
    cur = Object.assign({ formula: x.formula, value: x.value, text: x.text }, p);
    $("head").hidden = false; $("cell").textContent = p.sheet + " " + Core.addr(p.r, p.c); $("total").textContent = x.text || show(x.value)[0]; $("warn").textContent = warn; $("warn").hidden = !warn;
    roots = [];
    if (ast) { const top = item(ast, p.sheet); if (top.kids) { roots = top.kids(); if (roots.length === 1 && roots[0].kids && !roots[0].to) roots[0].open = true; } else roots = [top]; }
    sel = 0; const users = { text: "Used by", section: true, note: "Looking…" }; roots.push(users); $("back").disabled = $("home").disabled = !history.length; paint();
    let dep; try { dep = await H().dependents(p); } catch (e) { dep = null; }
    if (my !== token) return;
    roots = roots.filter((r) => r !== users);
    if (!dep) roots.push({ section: true, text: "Used by", note: "Excel couldn't list these." });
    else {
      const list = []; for (const a of dep) for (const piece of a.split(/,(?=(?:[^']*'[^']*')*[^']*$)/)) { try { const s = split(piece); const sheet = s.sheet || p.sheet; list.push(fromAddress(sheet, s.address)); } catch (_) {} }
      roots.push({ section: true, text: "Used by", note: list.length ? "" : "No other cell uses this one directly." });
      for (const t of list) roots.push({ text: (t.sheet === p.sheet ? "" : t.sheet + "!") + t.address, to: t, kind: "ref", dep: true });
    }
    paint();
  }
  function paint() {
    rows = []; const box = $("tree"); box.replaceChildren();
    if (!cur) return;
    if (!cur.formula) box.append(el("p", "empty", cur.value === null ? "This cell is blank." : "This cell holds a typed value, not a formula."));
    (function add(list, depth) {
      for (const it of list) {
        if (it.section) { box.append(el("div", "sec", it.text)); if (it.note) { const p = el("p", "empty", it.note); p.style.paddingTop = "0"; box.append(p); } continue; }
        const i = rows.length, d = el("div", "row" + (it.to ? " ref" : "") + (it.idle ? " idle" : "")), l = el("div", "l"), [v, c] = it.dep ? ["", ""] : show(it.value);
        d.setAttribute("role", "treeitem"); d.setAttribute("aria-level", depth + 1); d.id = "r" + i; if (it.kids) d.setAttribute("aria-expanded", it.open);
        for (let k = 0; k < depth; k++) l.append(el("span", "ind"));
        l.append(el("span", "tw", it.kids ? (it.open ? "▼" : "▶") : "")); if (it.role) l.append(el("span", "role", it.role)); const x = el("span", "x", it.text); x.title = it.text; l.append(x);
        const val = el("span", "v " + c, it.idle ? "not used" : v); val.title = v; d.append(l, val);
        d.onclick = (e) => { pick(i); if (it.kids && e.target.className === "tw") toggle(it); else if (it.to) peek(it); };
        d.ondblclick = () => dive(it);
        box.append(d); rows.push({ it, d, depth });
        if (it.open && it.kids) add((it.list = it.list || it.kids()), depth + 1);
      }
    })(roots, 0);
    pick(Math.min(sel, rows.length - 1), true);
  }
  function pick(i, quiet) {
    if (rows[sel]) rows[sel].d.setAttribute("aria-selected", "false");
    sel = Math.max(0, i); const r = rows[sel];
    if (r) { r.d.setAttribute("aria-selected", "true"); $("tree").setAttribute("aria-activedescendant", r.d.id); if (!quiet) r.d.scrollIntoView({ block: "nearest" }); }
    const f = $("formula"), F = cur && cur.formula; f.replaceChildren(); if (!F) return;
    const n = r && r.it.node; if (n && n.s !== undefined && !r.it.dep) f.append(F.slice(0, n.s), el("mark", "", F.slice(n.s, n.e)), F.slice(n.e)); else f.append(F);
  }
  function toggle(it, open) { if (!it.kids) return; it.open = open === undefined ? !it.open : open; paint(); $("tree").focus(); }
  let quietUntil = 0;
  async function peek(it) { if (!it.to) return; await run("", async () => { quietUntil = Date.now() + 1200; await H().select(it.to.sheet, it.to.address); }); $("tree").focus(); }
  async function dive(it) { if (!it.to) { toggle(it); return; } await go({ sheet: it.to.sheet, r: it.to.r, c: it.to.c }, true); }
  async function go(p, remember) {
    await run("", async () => { const from = cur && { sheet: cur.sheet, r: cur.r, c: cur.c, sel }; quietUntil = Date.now() + 1200; await H().select(p.sheet, Core.addr(p.r, p.c)); if (remember && from) history.push(from); await load(p); if (p.sel) pick(p.sel); });
    $("tree").focus();
  }
  async function trace() { tab("trace"); await run("Reading the formula…", async () => { const p = await H().selected(); if (cur && (cur.sheet !== p.sheet || cur.r !== p.r || cur.c !== p.c)) history.push({ sheet: cur.sheet, r: cur.r, c: cur.c, sel }); await load(p); }); $("tree").focus(); }
  const back = () => { const p = history.pop(); if (p) return go(p, false); };
  const home = () => { const p = history[0]; if (p) { history = []; return go(p, false); } };
  $("go").onclick = trace; $("back").onclick = back; $("home").onclick = home;
  $("tree").onkeydown = (e) => {
    const r = rows[sel], k = e.key;
    if (e.metaKey || e.ctrlKey || e.altKey) return;
    const act = { ArrowDown: () => pick(Math.min(sel + 1, rows.length - 1)), ArrowUp: () => pick(sel - 1), End: () => pick(rows.length - 1), Home: () => pick(0), Backspace: back,
      ArrowRight: () => r && (r.it.kids && !r.it.open ? toggle(r.it, true) : pick(Math.min(sel + 1, rows.length - 1))),
      ArrowLeft: () => { if (!r) return; if (r.it.open) return toggle(r.it, false); for (let i = sel - 1; i >= 0; i--) if (rows[i].depth < r.depth) return pick(i); },
      Enter: () => r && dive(r.it), " ": () => r && (r.it.to ? peek(r.it) : toggle(r.it)) }[k];
    if (act) { e.preventDefault(); act(); }
  };
  let timer; const followed = () => { if (!$("follow").checked || $("trace").hidden || Date.now() < quietUntil) return; clearTimeout(timer); timer = setTimeout(trace, 250); };

  /* ---------- result lists ---------- */
  function results(box, chips, items, kindOf, draw, summary) {
    const off = new Set(), LIMIT = 500;
    function paintList() {
      box.replaceChildren(); const shown = items.filter((x) => !off.has(kindOf(x)));
      const bar = el("div", "bar"), p = el("p", "empty", summary); p.style.flex = "1"; p.style.padding = "4px"; bar.append(p);
      if (items.length) { const b = el("button", "", "Copy list"); b.onclick = async () => { const t = [["Type", "Sheet", "Cell", "Detail", "Before", "After"].join("\t")].concat(shown.map((x) => [kindOf(x), x.sheet, x.at || x.was || "", x.note || x.label || "", x.old || x.formula || "", x.new || ""].map((s) => { s = String(s).replace(/[\t\r\n]+/g, " "); return /^[=+@-]/.test(s) ? "'" + s : s; }).join("\t"))).join("\n"); const a = el("textarea"); a.value = t; document.body.append(a); a.select(); const ok = document.execCommand("copy"); a.remove(); b.textContent = ok ? "Copied" : "Couldn't copy"; }; bar.append(b); }
      box.append(bar);
      for (const x of shown.slice(0, LIMIT)) { const b = el("button", "item " + (x.level || "")); draw(b, x); if (x.at) b.onclick = () => run("", () => H().select(x.sheet, x.at)); box.append(b); }
      if (shown.length > LIMIT) box.append(el("p", "empty", "Showing the first " + LIMIT + " of " + shown.length + ". Copy list includes all of them."));
    }
    chips.replaceChildren();
    const count = new Map(); items.forEach((x) => count.set(kindOf(x), (count.get(kindOf(x)) || 0) + 1));
    if (count.size > 1) for (const [k, n] of count) { const b = el("button", "", k + " " + n); b.setAttribute("aria-pressed", "true"); b.onclick = () => { const on = off.has(k); on ? off.delete(k) : off.add(k); b.setAttribute("aria-pressed", String(on)); paintList(); }; chips.append(b); }
    paintList();
  }
  const top = (b, x, right) => { const t = el("div", "t"); t.append(el("div", "", x.sheet + (x.at || x.was ? " " + (x.at || x.was) : "")), el("span", "", right)); b.append(t); };

  /* ---------- check ---------- */
  const TYPE = { error: "Error", hardcode: "Typed number", pattern: "Row pattern" }, LEVEL = { high: "look first", medium: "review", low: "minor" };
  const checkRun = (all) => run("Checking…", async () => {
    const ignore = $("ignore").value.split(/[,;\s]+/).filter(Boolean).map(Number).filter((n) => !isNaN(n)); let issues = [], formulas = 0, n = 0;
    for (const name of await H().sheetNames(all)) { say("Checking " + name + "…"); const b = await H().readSheet(name); if (!b) continue; const r = Core.check(b, { ignore }); issues = issues.concat(r.issues); formulas += r.formulas; n++; }
    const w = { high: 0, medium: 1, low: 2 }; issues.sort((a, b) => w[a.level] - w[b.level]);
    results($("check-out"), $("check-filters"), issues, (x) => TYPE[x.type], (b, x) => { top(b, x, LEVEL[x.level]); b.append(el("div", "n", x.note)); if (x.formula) b.append(el("code", "", x.formula)); }, (issues.length ? issues.length + " findings" : "Nothing found") + " in " + formulas.toLocaleString("en-GB") + " formulas on " + n + (n === 1 ? " sheet." : " sheets."));
  });
  $("check-sheet").onclick = () => checkRun(false); $("check-all").onclick = () => checkRun(true);

  /* ---------- compare ---------- */
  async function book(blob) { let z; try { z = await JSZip.loadAsync(blob); } catch (_) { throw new Error("That file can't be opened. It may be password-protected, or not an .xlsx or .xlsm file."); } return Core.readWorkbook((p) => { const f = z.file(p); return f ? f.async("string") : Promise.resolve(null); }); }
  $("newer").onchange = () => { $("new-wrap").hidden = $("newer").value !== "file"; };
  $("run").onclick = () => run("Comparing…", async () => {
    const a = $("old").files[0], other = $("newer").value === "file"; if (!a) throw new Error("Choose the older version first."); if (other && !$("new").files[0]) throw new Error("Choose the newer file first.");
    const before = await book(a), after = await book(other ? $("new").files[0] : await H().openFile()); await new Promise((r) => setTimeout(r, 20));
    const d = Core.compare(before, after);
    results($("cmp-out"), $("cmp-filters"), d.changes, (x) => x.kind, (b, x) => { top(b, x, x.kind + (x.cells > 1 ? ", " + x.cells + " cells" : "")); if (x.label) b.append(el("div", "n", x.label)); if (x.old) { const c = el("code"); c.append(el("del", "", x.old)); b.append(c); } if (x.new) { const c = el("code"); c.append(el("ins", "", x.new)); b.append(c); } },
      (d.changes.length ? d.changes.length + " changes." : "No changes to formulas, inputs or text.") + (d.results ? " " + d.results.toLocaleString("en-GB") + " formula results also moved." : ""));
  });

  /* ---------- tabs and start ---------- */
  const TABS = ["trace", "check", "compare"];
  function tab(id) { for (const t of TABS) { $(t).hidden = t !== id; $("tab-" + t).setAttribute("aria-selected", String(t === id)); $("tab-" + t).tabIndex = t === id ? 0 : -1; } }
  TABS.forEach((t, i) => { $("tab-" + t).onclick = () => tab(t); $("tab-" + t).onkeydown = (e) => { const d = { ArrowRight: 1, ArrowLeft: -1 }[e.key]; if (d) { const n = TABS[(i + d + 3) % 3]; tab(n); $("tab-" + n).focus(); } }; });
  H().ready({ PlumbTrace: trace, PlumbBack: back }).then((ok) => { live = ok; if (!ok) say("Open Plumbline from Excel's Formulas tab to use it."); else H().onSelection(followed).catch(() => { $("follow").disabled = true; }); });
})();
