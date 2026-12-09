/* Fincure Assistant – "Show source": filter the sheets behind one Cash Flow amount. */
"use strict";
(function () {
  const IN_ROWS = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17], OUT_ROWS = [20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35];
  const FS_KIND = {7: ["EMI_R"], 8: ["EMI_D"], 9: ["PLAN"], 10: ["PART", "CHG"], 20: ["DISB"]};
  const PERSONAL = [33, 34, 35];
  const el = id => document.getElementById(id);
  const money = n => Number(n || 0).toLocaleString("en-US", {minimumFractionDigits: 2, maximumFractionDigits: 2});
  const dstr = s => { const t = new Date(Date.UTC(1899, 11, 30) + s * 86400000); return t.toLocaleDateString("en-GB", {timeZone: "UTC", day: "2-digit", month: "short", year: "2-digit", weekday: "short"}); };
  const wd = s => ((s - 1) % 7 + 7) % 7;                 // 0 = Sunday … 6 = Saturday (Excel serial)
  const isWeekend = s => wd(s) === 0 || wd(s) === 6;
  const nextWorkday = s => { let n = s + 1; while (isWeekend(n)) n++; return n; };
  let SOURCES = [];

  function ui() {
    const box = document.createElement("section");
    box.id = "srcBox"; box.className = "card";
    box.innerHTML = `<div class="cardTitle">What makes up a Cash Flow amount?</div>
      <div style="font-size:12px;color:#4b5563">Click an amount on the <b>Cash Flow</b> sheet, then press Show source. The sheet it comes from opens, filtered to just those rows.</div>
      <div class="row"><button id="srcGo" class="primary" style="margin-left:0">Show source</button><button id="srcClear" class="ghost small">Clear filters</button></div>
      <div id="srcOut" style="margin-top:8px;font-size:12px"></div>`;
    const anchor = el("inputBox"); anchor.parentNode.insertBefore(box, anchor);
    el("srcGo").onclick = () => run().catch(e => out(`<span style="color:#b91c1c">${e.message}</span>`));
    el("srcClear").onclick = () => clearAll().catch(e => out(e.message));
  }
  const out = h => { el("srcOut").innerHTML = h; };

  async function run() {
    await Excel.run(async ctx => {
      const cell = ctx.workbook.getActiveCell(); cell.load("rowIndex,columnIndex"); cell.worksheet.load("name");
      const bt = ctx.workbook.names.getItem("BankTo").getRange(); bt.load("values");
      await ctx.sync();
      if (cell.worksheet.name !== "Cash Flow") return out("Click an amount on the <b>Cash Flow</b> sheet first.");
      const r = cell.rowIndex + 1, c = cell.columnIndex + 1;
      if (c < 3) return out("Click an amount (a date column), not the line name.");
      const cf = ctx.workbook.worksheets.getItem("Cash Flow");
      const lab = cf.getCell(r - 1, 0); lab.load("values");
      const dt = cf.getCell(2, c - 1); dt.load("values");
      const amt = cf.getCell(r - 1, c - 1); amt.load("values");
      await ctx.sync();
      const line = String(lab.values[0][0] || "").trim(), d = dt.values[0][0], bankTo = bt.values[0][0], value = amt.values[0][0];
      if (![...IN_ROWS, ...OUT_ROWS].includes(r)) return out("Pick one line (EMIs, salaries, rent…). Totals and balances are made of the lines above them.");
      SOURCES = await findSources(ctx, r, d, bankTo);
      const head = `<b>${line}</b> · ${dstr(d)} · Cash Flow shows <b>${money(value)}</b>` + (d <= bankTo ? " (actual – bank)" : " (forecast)");
      if (!SOURCES.length) return out(head + "<br>Nothing makes up this amount.");
      const tot = SOURCES.reduce((s, x) => s + x.total, 0);
      out(head + `<ul style="padding-left:16px;margin:6px 0">` + SOURCES.map((s, i) =>
        `<li style="margin:3px 0">${s.label}: ${s.count} row(s), ${money(s.total)} <button class="ghost small" data-i="${i}">Show</button></li>`).join("") +
        `</ul>Listed total ${money(tot)}` + (Math.abs(tot - (+value || 0)) > 0.05 ? ` <span style="color:#b45309">(differs from the cell by ${money((+value || 0) - tot)})</span>` : " ✓"));
      el("srcOut").querySelectorAll("button[data-i]").forEach(b => b.onclick = () => show(SOURCES[+b.dataset.i]).catch(e => out(e.message)));
      if (SOURCES.length === 1) await show(SOURCES[0]);
    });
  }

  async function readCols(ctx, sheet, first, last, cols) {
    const ws = ctx.workbook.worksheets.getItem(sheet); const res = {};
    for (const k of cols) { res[k] = ws.getRange(`${k}${first}:${k}${last}`); res[k].load("values"); }
    await ctx.sync();
    const n = last - first + 1, rows = [];
    for (let i = 0; i < n; i++) { const o = {}; for (const k of cols) o[k] = res[k].values[i][0]; rows.push(o); }
    return rows;
  }

  async function findSources(ctx, r, d, bankTo) {
    const S = [];
    const num = v => (typeof v === "number" ? v : NaN);
    if (d <= bankTo) {                                     // actual day: the bank statement
      const isIn = IN_ROWS.includes(r), rc = isIn ? "S" : "T", ac = isIn ? "F" : "G";
      const rows = await readCols(ctx, "Bank Ledger", 6, 5000, ["B", ac, rc]);
      const hit = rows.filter(x => num(x.B) === d && Number(x[rc]) === r && (+x[ac] || 0) !== 0);
      if (hit.length) S.push({label: "Bank Ledger", sheet: "Bank Ledger", range: "A5:T5000", total: hit.reduce((s, x) => s + (+x[ac] || 0), 0), count: hit.length,
        crit: [{col: 1, from: d, to: d}, {col: isIn ? 18 : 19, values: [String(r)]}]});
      return S;
    }
    const today = (() => { const t = new Date(); return Math.round((Date.UTC(t.getFullYear(), t.getMonth(), t.getDate()) - Date.UTC(1899, 11, 30)) / 86400000); })();
    // Financing Schedule feed
    if (FS_KIND[r]) {
      let from = d, to = d, skip = false;
      if (r === 7 || r === 8) { if (wd(d) === 0) skip = true; if (wd(d) === 1) from = d - 1; }
      if ((r === 8 || r === 9) && d < today) skip = true;
      if (!skip) {
        const tbl = ctx.workbook.worksheets.getItem("FS Feed").tables.getItemAt(0); const body = tbl.getDataBodyRange(); body.load("values"); await ctx.sync();
        const hit = body.values.filter(v => FS_KIND[r].includes(v[0]) && num(v[1]) >= from && num(v[1]) <= to);
        if (hit.length) S.push({label: "Financing Schedule feed (FS Feed)", sheet: "FS Feed", table: true, total: hit.reduce((s, v) => s + (+v[2] || 0), 0), count: hit.length,
          kinds: FS_KIND[r], from, to});
      }
    }
    // windowed personal bills (Aakash) – rows 33-35, and the transfer line 22
    const personalRows = r === 22 ? PERSONAL : PERSONAL.includes(r) ? [r] : [];
    let wFrom = null, wTo = null;
    if (personalRows.length && !isWeekend(d)) { wFrom = d + 1; wTo = nextWorkday(d); }
    const plain = PERSONAL.includes(r) ? [] : [r];
    const spec = [
      {sheet: "Payments", first: 5, last: 2000, date: "A", amt: "F", row: "M", hdr: "A4:M2000", out: true},
      {sheet: "Receipts", first: 5, last: 2000, date: "A", amt: "F", row: "M", hdr: "A4:M2000", out: false},
      {sheet: "Recurring Dates", first: 2, last: 2401, date: "A", amt: "G", row: "J", hdr: "A1:K2401", out: null},
      {sheet: "Quick Entry", first: 5, last: 304, date: "D", amt: "G", row: "M", hdr: "A4:M304", out: null}
    ];
    for (const sp of spec) {
      if (sp.out === true && !OUT_ROWS.includes(r)) continue;
      if (sp.out === false && !IN_ROWS.includes(r)) continue;
      const rows = await readCols(ctx, sp.sheet, sp.first, sp.last, [sp.date, sp.amt, sp.row]);
      const colIdx = k => k.charCodeAt(0) - 65;
      if (plain.length) {
        const hit = rows.filter(x => num(x[sp.date]) === d && plain.includes(Number(x[sp.row])) && (+x[sp.amt] || 0) !== 0);
        if (hit.length) S.push({label: sp.sheet, sheet: sp.sheet, range: sp.hdr, total: hit.reduce((s, x) => s + (+x[sp.amt] || 0), 0), count: hit.length,
          crit: [{col: colIdx(sp.date), from: d, to: d}, {col: colIdx(sp.row), values: plain.map(String)}]});
      }
      if (wFrom !== null && sp.out !== false) {
        const hit = rows.filter(x => num(x[sp.date]) >= wFrom && num(x[sp.date]) <= wTo && personalRows.includes(Number(x[sp.row])) && (+x[sp.amt] || 0) !== 0);
        if (hit.length) S.push({label: `${sp.sheet} – Aakash's bills due ${dstr(wFrom)}${wTo > wFrom ? " to " + dstr(wTo) : ""}`, sheet: sp.sheet, range: sp.hdr,
          total: hit.reduce((s, x) => s + (+x[sp.amt] || 0), 0), count: hit.length,
          crit: [{col: colIdx(sp.date), from: wFrom, to: wTo}, {col: colIdx(sp.row), values: personalRows.map(String)}]});
      }
    }
    // loans
    if (r === 15 || r === 32) {
      const rows = await readCols(ctx, "Loans", 5, 2000, ["A", "H", "N"]);
      const hit = rows.filter(x => num(x.A) === d && Number(x.N) === r);
      if (hit.length) S.push({label: "Loans", sheet: "Loans", range: "A4:N2000", total: hit.reduce((s, x) => s + (+x.H || 0), 0), count: hit.length,
        crit: [{col: 0, from: d, to: d}, {col: 13, values: [String(r)]}]});
    }
    return S;
  }

  async function show(src) {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(src.sheet);
      if (src.table) {
        const t = ws.tables.getItemAt(0); t.clearFilters();
        t.columns.getItem("Kind").filter.applyValuesFilter(src.kinds);
        t.columns.getItem("Date").filter.applyCustomFilter(">=" + src.from, "<=" + src.to, "And");
      } else {
        ws.autoFilter.remove(); await ctx.sync();
        const rg = ws.getRange(src.range);
        for (const c of src.crit) {
          const crit = c.values ? {filterOn: Excel.FilterOn.values, values: c.values}
                                : {filterOn: Excel.FilterOn.custom, criterion1: ">=" + c.from, criterion2: "<=" + c.to, operator: Excel.FilterOperator.and};
          ws.autoFilter.apply(rg, c.col, crit);
        }
      }
      ws.activate();
      await ctx.sync();
    });
  }

  async function clearAll() {
    await Excel.run(async ctx => {
      for (const s of ["Bank Ledger", "Payments", "Receipts", "Recurring Dates", "Quick Entry", "Loans"]) {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(s); await ctx.sync();
        if (!ws.isNullObject) { ws.autoFilter.load("enabled"); await ctx.sync(); if (ws.autoFilter.enabled) ws.autoFilter.clearCriteria(); }
      }
      const fs = ctx.workbook.worksheets.getItemOrNullObject("FS Feed"); await ctx.sync();
      if (!fs.isNullObject) fs.tables.getItemAt(0).clearFilters();
      ctx.workbook.worksheets.getItem("Cash Flow").activate();
      await ctx.sync();
    });
    out("Filters cleared.");
  }

  if (typeof Office !== "undefined") Office.onReady(async info => {
    if (info.host !== Office.HostType.Excel) return;
    try {
      const isCF = await Excel.run(async ctx => { const w = ctx.workbook.worksheets.getItemOrNullObject("Cash Flow"); await ctx.sync(); return !w.isNullObject; });
      if (isCF) ui();
    } catch (e) { /* not the cash flow file */ }
  });
})();
