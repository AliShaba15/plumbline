/* Everything that talks to Excel lives here. Plumbline only reads the workbook and moves the selection. */
(function () {
  "use strict";
  const MAX_CELLS = 100000, BLOCK = 20000;
  const cellValue = (v, t) => (t === "Empty" ? null : t === "Error" ? { err: String(v) } : v);

  async function selected() {
    return Excel.run(async (cx) => {
      const c = cx.workbook.getActiveCell(); c.load("rowIndex,columnIndex"); c.worksheet.load("name"); await cx.sync();
      return { sheet: c.worksheet.name, r: c.rowIndex, c: c.columnIndex };
    });
  }
  async function cell(p) {
    return Excel.run(async (cx) => {
      const x = cx.workbook.worksheets.getItem(p.sheet).getCell(p.r, p.c); x.load("formulas,values,valueTypes,text"); await cx.sync();
      const f = x.formulas[0][0];
      return { formula: typeof f === "string" && f[0] === "=" && x.valueTypes[0][0] !== undefined ? f : null, value: cellValue(x.values[0][0], x.valueTypes[0][0]), text: x.text[0][0] };
    });
  }
  /* refs: [{key, sheet, node}] -> Map key -> value or 2-D array. Missing key = not available. */
  async function values(refs) {
    const out = new Map(); if (!refs.length) return out;
    return Excel.run(async (cx) => {
      const sheets = new Map();
      for (const x of refs) { const id = x.sheet.toLowerCase(); if (!sheets.has(id)) { const s = cx.workbook.worksheets.getItemOrNullObject(x.sheet); const u = s.getUsedRangeOrNullObject(true); s.load("isNullObject"); u.load("isNullObject,rowIndex,columnIndex,rowCount,columnCount"); sheets.set(id, { s, u }); } }
      await cx.sync();
      const jobs = [];
      for (const x of refs) {
        const { s, u } = sheets.get(x.sheet.toLowerCase()); if (s.isNullObject) continue;
        const n = x.node, lastR = u.isNullObject ? 0 : u.rowIndex + u.rowCount - 1, lastC = u.isNullObject ? 0 : u.columnIndex + u.columnCount - 1;
        const r2 = n.kind === "cols" ? Math.max(n.r1, lastR) : n.r2, c2 = n.kind === "rows" ? Math.max(n.c1, lastC) : n.c2;
        const h = r2 - n.r1 + 1, w = c2 - n.c1 + 1; if (h * w > MAX_CELLS) continue;
        const g = s.getRangeByIndexes(n.r1, n.c1, h, w); g.load("values,valueTypes"); jobs.push([x.key, g, n.kind === "cell"]);
      }
      await cx.sync();
      for (const [key, g, one] of jobs) { const v = g.values.map((row, i) => row.map((q, j) => cellValue(q, g.valueTypes[i][j]))); out.set(key, one ? v[0][0] : v); }
      return out;
    });
  }
  /* Named ranges and constants: name -> {sheet, address, value} */
  async function names(list, sheet) {
    const out = new Map(); if (!list.length) return out;
    return Excel.run(async (cx) => {
      const found = list.map((n) => { const local = cx.workbook.worksheets.getItem(n.sheet || sheet).names.getItemOrNullObject(n.name), global = cx.workbook.names.getItemOrNullObject(n.name); local.load("isNullObject,type,value"); global.load("isNullObject,type,value"); return { n, local, global }; });
      await cx.sync();
      const jobs = [];
      for (const { n, local, global } of found) { const it = local.isNullObject ? global : local; if (it.isNullObject) continue; if (it.type === "Range") { const g = it.getRangeOrNullObject(); g.load("isNullObject,address,cellCount"); jobs.push([n.name, g]); } else if (["String", "Integer", "Double", "Boolean"].includes(it.type)) out.set(n.name, { value: it.value }); }
      await cx.sync();
      const ready = jobs.filter(([, g]) => !g.isNullObject);
      ready.forEach(([, g]) => { if (g.cellCount > 0 && g.cellCount <= MAX_CELLS) g.load("values,valueTypes"); });
      await cx.sync();
      for (const [name, g] of ready) { const ok = g.cellCount > 0 && g.cellCount <= MAX_CELLS; const v = ok ? g.values.map((row, i) => row.map((q, j) => cellValue(q, g.valueTypes[i][j]))) : undefined; out.set(name, { address: g.address, value: v && v.length === 1 && v[0].length === 1 ? v[0][0] : v }); }
      return out;
    });
  }
  /* Addresses of cells whose formulas use this cell directly */
  async function dependents(p) {
    return Excel.run(async (cx) => {
      const d = cx.workbook.worksheets.getItem(p.sheet).getCell(p.r, p.c).getDirectDependents(); d.load("addresses");
      try { await cx.sync(); } catch (e) { if (e.code === "ItemNotFound") return []; throw e; }
      return d.addresses;
    });
  }
  async function select(sheet, address) {
    return Excel.run(async (cx) => { const s = cx.workbook.worksheets.getItemOrNullObject(sheet); s.load("isNullObject,visibility"); await cx.sync(); if (s.isNullObject) throw new Error("There's no sheet called " + sheet + " in the open workbook."); if (s.visibility !== "Visible") throw new Error(sheet + " is hidden. Unhide it to go there."); s.activate(); s.getRange(address).select(); await cx.sync(); });
  }
  async function sheetNames(all) {
    return Excel.run(async (cx) => { if (!all) { const s = cx.workbook.worksheets.getActiveWorksheet(); s.load("name"); await cx.sync(); return [s.name]; } const w = cx.workbook.worksheets; w.load("items/name"); await cx.sync(); return w.items.map((s) => s.name); });
  }
  /* Reads a sheet's used range in blocks of whole rows */
  async function readSheet(name) {
    return Excel.run(async (cx) => {
      const s = cx.workbook.worksheets.getItem(name), u = s.getUsedRangeOrNullObject(true); u.load("isNullObject,rowIndex,columnIndex,rowCount,columnCount"); await cx.sync();
      if (u.isNullObject) return null;
      const b = { sheet: name, r0: u.rowIndex, c0: u.columnIndex, formulas: [], r1c1: [], values: [], errors: [] }, step = Math.max(1, Math.floor(BLOCK / u.columnCount));
      for (let r = 0; r < u.rowCount; r += step) {
        const g = s.getRangeByIndexes(u.rowIndex + r, u.columnIndex, Math.min(step, u.rowCount - r), u.columnCount); g.load("formulas,formulasR1C1,values,valueTypes"); await cx.sync();
        b.formulas.push(...g.formulas); b.r1c1.push(...g.formulasR1C1); b.values.push(...g.values); b.errors.push(...g.valueTypes.map((x) => x.map((t) => t === "Error"))); g.untrack();
      }
      return b;
    });
  }
  /* The open workbook, including unsaved changes, as .xlsx bytes */
  function openFile() {
    return new Promise((resolve, reject) => {
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 1048576 }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error("Excel didn't hand over the open workbook (" + res.error.message + "). Save it and choose it under Another file."));
        const file = res.value, parts = []; let i = 0;
        (function next() {
          if (i === file.sliceCount) { file.closeAsync(); return resolve(new Blob(parts)); }
          file.getSliceAsync(i++, (s) => { if (s.status !== Office.AsyncResultStatus.Succeeded) { file.closeAsync(); return reject(new Error(s.error.message)); } parts.push(new Uint8Array(s.value.data)); next(); });
        })();
      });
    });
  }
  async function onSelection(fn) { return Excel.run(async (cx) => { cx.workbook.onSelectionChanged.add(async () => { fn(); }); await cx.sync(); }); }
  function ready(actions) {
    return new Promise((resolve) => {
      if (typeof Office === "undefined") return resolve(false);
      Office.onReady((info) => {
        if (info.host !== Office.HostType.Excel) return resolve(false);
        for (const [id, fn] of Object.entries(actions)) try { Office.actions.associate(id, async () => { try { await Office.addin.showAsTaskpane(); } catch (_) {} await fn(); }); } catch (_) {}
        resolve(true);
      });
    });
  }
  window.Host = { selected, cell, values, names, dependents, select, sheetNames, readSheet, openFile, onSelection, ready };
})();
