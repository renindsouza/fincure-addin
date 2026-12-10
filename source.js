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
    box.innerHTML = `<div class="cardTitle">Source of a Cash Flow amount</div>
      <div class="row"><button id="srcGo" class="primary" style="margin-left:0">Show source</button><button id="srcBack" class="ghost small">Back to Cash Flow</button></div>
      <div id="srcOut" style="margin-top:8px;font-size:12px"></div>`;
    const rec = document.createElement("section");
    rec.className = "card"; rec.id = "recBox";
    rec.innerHTML = `<div class="cardTitle">Recurring payment / receipt</div>
      <div style="font-size:12px;color:#4b5563">Writes one row per date on <b>Payments</b> or <b>Receipts</b>. Change or tick any of them there like a normal row.</div>
      <div class="rg"><label>Category<select id="rCat"></select></label><label>Entity<select id="rEnt"></select></label></div>
      <div class="rg"><label>Payee / payer<input id="rPayee"></label><label>Amount<input id="rAmt" inputmode="decimal"></label></div>
      <label>Details<input id="rDet" placeholder="e.g. CFO fee 5,000 + VAT"></label>
      <div class="rg"><label>Every<select id="rFreq"><option>Monthly</option><option>Quarterly</option><option>Half-yearly</option><option>Yearly</option><option>Weekly</option><option>Fortnightly</option></select></label>
        <label>Mode<select id="rMode"></select></label></div>
      <div class="rg"><label>First date<input id="rStart" type="date"></label><label>Last date<input id="rEnd" type="date"></label></div>
      <div id="rPrev" style="font-size:12px;color:#4b5563;margin-top:4px"></div>
      <div class="row"><button id="recAdd" class="primary" style="margin-left:0">Add rows</button></div>
      <div id="recOut" style="margin-top:6px;font-size:12px"></div>
      <details style="margin-top:8px"><summary style="cursor:pointer;font-size:12px;font-weight:600">Change or stop an existing one</summary>
        <label>Item<select id="rSer"></select></label>
        <div class="rg"><label>From date<input id="rFrom" type="date"></label><label>New amount<input id="rNew" inputmode="decimal"></label></div>
        <div class="row"><button id="rChg" class="ghost small">Change amount from that date</button><button id="rStop" class="ghost small">Stop from that date</button><button id="rRef" class="ghost small">↻</button></div>
        <div id="rSerOut" style="margin-top:6px;font-size:12px"></div></details>`;
    const st = document.createElement("style");
    st.textContent = `#recBox label{display:block;font-size:12px;margin-top:6px}#recBox input,#recBox select{width:100%;box-sizing:border-box;padding:4px;font:inherit;font-size:12px}#recBox .rg{display:grid;grid-template-columns:1fr 1fr;gap:8px}`;
    document.head.appendChild(st);
    const anchor = el("inputBox"); anchor.parentNode.insertBefore(box, anchor); anchor.parentNode.insertBefore(rec, anchor);
    el("srcGo").onclick = () => run(false).catch(e => out(`<span style="color:#b91c1c">${e.message}</span>`));
    el("srcBack").onclick = () => clearAll().catch(e => out(e.message));
    recInit().catch(e => { el("recOut").innerHTML = `<span style="color:#b91c1c">${e.message}</span>`; });
  }
  const out = h => { el("srcOut").innerHTML = h; };

  let LAST_CELL = null;
  async function run(fromClick) {
    await Excel.run(async ctx => {
      const cell = ctx.workbook.getActiveCell(); cell.load("rowIndex,columnIndex,address"); cell.worksheet.load("name");
      const bt = ctx.workbook.names.getItem("BankTo").getRange(); bt.load("values");
      await ctx.sync();
      if (cell.worksheet.name !== "Cash Flow") return out("Click an amount on the <b>Cash Flow</b> sheet first.");
      const r = cell.rowIndex + 1, c = cell.columnIndex + 1;
      if (fromClick && (c < 3 || r < 6 || r > 35 || r === 18 || r === 19)) return;
      if (c < 3) return out("Click an amount (a date column), not the line name.");
      LAST_CELL = cell.address;
      const cf = ctx.workbook.worksheets.getItem("Cash Flow");
      const lab = cf.getCell(r - 1, 0); lab.load("values");
      const dt = cf.getCell(2, c - 1); dt.load("values");
      const amt = cf.getCell(r - 1, c - 1); amt.load("values");
      await ctx.sync();
      const line = String(lab.values[0][0] || "").trim(), d = dt.values[0][0], bankTo = bt.values[0][0], value = amt.values[0][0];
      if (r === 6) return out(`<b>${line}</b> · ${dstr(d)} · Cash Flow shows <b>${money(value)}</b><br>EMIs and part payments marked received in the Financing Schedule on or before the bank statement date (up to 10 days back) that have no matched bank line yet. They drop out once their bank line is imported and matched. <b>Double-click the amount</b> to list them on the Drill sheet.`);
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
  function hookClick() {
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.10")) { el("srcClick").parentNode.style.display = "none"; return; }
    Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem("Cash Flow");
      ws.onSingleClicked.add(async () => { if (el("srcClick").checked) { try { await run(true); } catch (e) { out(e.message); } } });
      await ctx.sync();
    }).catch(() => { el("srcClick").parentNode.style.display = "none"; });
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
    // Aakash: line 33 shows his bills on the real date; the transfer (line 22) a working day earlier
    const personalRows = (r === 22 || r === 34) ? PERSONAL : [];      // transfer = his bills due next working day
    let wFrom = null, wTo = null;
    if (personalRows.length && !isWeekend(d)) { wFrom = d + 1; wTo = nextWorkday(d); if (d === nextWorkday(bankTo)) wFrom = bankTo + 1; }   // first forecast day also covers bills since the bank date
    const plain = (r === 34 || r === 35) ? [] : [r];                  // row 33 = personal payments on their real date
    const spec = [
      {sheet: "Payments", first: 5, last: 1996, date: "N", amt: "F", row: "M", hdr: "A4:O1996", out: true},
      {sheet: "Personal Payments", first: 5, last: 1996, date: "N", amt: "F", row: "M", hdr: "A4:O1996", out: true},
      {sheet: "Receipts", first: 5, last: 2000, date: "N", amt: "F", row: "M", hdr: "A4:O2000", out: false}
    ];
    for (const sp of spec) {
      if (sp.out === true && !OUT_ROWS.includes(r)) continue;
      if (sp.out === false && !IN_ROWS.includes(r)) continue;
      const rows = (await readCols(ctx, sp.sheet, sp.first, sp.last, [sp.date, sp.amt, sp.row, "G"])).filter(x => String(x.G) !== "Not expected");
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
      for (const s of ["Bank Ledger", "Payments", "Personal Payments", "Receipts", "Loans"]) {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(s); await ctx.sync();
        if (!ws.isNullObject) { ws.autoFilter.load("enabled"); await ctx.sync(); if (ws.autoFilter.enabled) ws.autoFilter.clearCriteria(); }
      }
      const fs = ctx.workbook.worksheets.getItemOrNullObject("FS Feed"); await ctx.sync();
      if (!fs.isNullObject) fs.tables.getItemAt(0).clearFilters();
      const cf = ctx.workbook.worksheets.getItem("Cash Flow"); cf.activate();
      if (LAST_CELL) { try { cf.getRange(LAST_CELL.split("!").pop()).select(); } catch (e) {} }
      await ctx.sync();
    });
    out("Back on the Cash Flow – filters cleared.");
  }

  /* ---------- recurring items: written straight onto Payments / Receipts ---------- */
  const EPOCH = Date.UTC(1899, 11, 30);
  const isoToSerial = s => { if (!s) return null; const [y, m, d] = s.split("-").map(Number); return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000); };
  const serialToIso = n => new Date(EPOCH + n * 86400000).toISOString().slice(0, 10);
  const parts = n => { const t = new Date(EPOCH + n * 86400000); return [t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()]; };
  const ymd = n => { const [y, m, d] = parts(n); return `${y}${String(m).padStart(2, "0")}${String(d).padStart(2, "0")}`; };
  const numIn = v => +String(v || "").replace(/[, ]/g, "");
  let CATS = [];   // [category, entity, In/Out]
  let SERIES = {};

  function recDates(start, end, freq) {
    const out = [];
    if (start == null || end == null || end < start) return out;
    const step = {Monthly: 1, Quarterly: 3, "Half-yearly": 6, Yearly: 12}[freq];
    if (step) {
      const [y0, m0, d0] = parts(start);
      for (let k = 0; k < 600; k++) {
        const mm = m0 - 1 + k * step, y = y0 + Math.floor(mm / 12), m = mm % 12;
        const dim = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
        const s = Math.round((Date.UTC(y, m, Math.min(d0, dim)) - EPOCH) / 86400000);
        if (s > end) break; out.push(s);
      }
    } else {
      const k = freq === "Weekly" ? 7 : 14;
      for (let s = start; s <= end && out.length < 600; s += k) out.push(s);
    }
    return out;
  }
  const catSheet = cat => { const c = CATS.find(x => x[0] === cat); return c && c[2] === "In" ? "Receipts" : "Payments"; };

  function preview() {
    const ds = recDates(isoToSerial(el("rStart").value), isoToSerial(el("rEnd").value), el("rFreq").value);
    const amt = numIn(el("rAmt").value);
    el("rPrev").innerHTML = ds.length
      ? `${ds.length} date(s), ${dstr(ds[0])} → ${dstr(ds[ds.length - 1])} · goes to <b>${catSheet(el("rCat").value)}</b>` + (amt ? ` · total ${money(amt * ds.length)}` : "")
      : "Pick the first and last date.";
  }

  async function recInit() {
    await Excel.run(async ctx => {
      const L = ctx.workbook.worksheets.getItem("Lists");
      const c = L.getRange("A5:C64"), e = L.getRange("J5:J12"), m = L.getRange("K5:K20"), bt = ctx.workbook.names.getItem("BankTo").getRange();
      [c, e, m, bt].forEach(r => r.load("values")); await ctx.sync();
      CATS = c.values.filter(v => v[0] !== "");
      const opt = (sel, arr) => { el(sel).innerHTML = arr.map(x => `<option>${String(x).replace(/</g, "&lt;")}</option>`).join(""); };
      el("rCat").innerHTML = ["Out", "In"].map(io => `<optgroup label="${io === "In" ? "Receipts" : "Payments"}">` +
        CATS.filter(x => x[2] === io).map(x => `<option>${x[0]}</option>`).join("") + "</optgroup>").join("");
      opt("rEnt", e.values.map(v => v[0]).filter(Boolean)); opt("rMode", m.values.map(v => v[0]).filter(Boolean));
      const b = bt.values[0][0];
      el("rStart").value = serialToIso(b + 1); el("rEnd").value = "2027-12-31"; el("rFrom").value = serialToIso(b + 1);
    });
    el("rCat").onchange = () => { const c = CATS.find(x => x[0] === el("rCat").value); if (c) el("rEnt").value = c[1]; preview(); };
    ["rStart", "rEnd", "rFreq", "rAmt"].forEach(id => el(id).addEventListener("input", preview));
    el("rCat").onchange();
    el("recAdd").onclick = () => addRecurring().catch(e => { el("recOut").innerHTML = `<span style="color:#b91c1c">${e.message}</span>`; });
    el("rRef").onclick = () => loadSeries().catch(e => { el("rSerOut").textContent = e.message; });
    el("rChg").onclick = () => editSeries("change").catch(e => { el("rSerOut").textContent = e.message; });
    el("rStop").onclick = () => editSeries("stop").catch(e => { el("rSerOut").textContent = e.message; });
    await loadSeries();
  }

  async function lastRow(ctx, ws) {
    const a = ws.getRange("A5:A1996"), f = ws.getRange("F5:F1996"); a.load("values"); f.load("values"); await ctx.sync();
    let last = 0; for (let i = 0; i < a.values.length; i++) if (a.values[i][0] !== "" || f.values[i][0] !== "") last = i + 1;
    return 4 + last;
  }

  async function addRecurring() {
    const cat = el("rCat").value, amt = numIn(el("rAmt").value), payee = el("rPayee").value.trim();
    const ds = recDates(isoToSerial(el("rStart").value), isoToSerial(el("rEnd").value), el("rFreq").value);
    if (!cat || !(amt > 0)) throw new Error("Enter a category and an amount above 0.");
    if (!payee) throw new Error("Enter the payee / payer.");
    if (!ds.length) throw new Error("No dates between the first and last date.");
    const sheet = catSheet(cat), id = "R" + Date.now().toString(36).toUpperCase();
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(sheet);
      const last = await lastRow(ctx, ws), first = last + 1, end = first + ds.length - 1;
      if (end > 1996) throw new Error(`${sheet} has room for only ${1996 - last} more rows.`);
      const det = el("rDet").value.trim() || `${el("rFreq").value} – ${cat}`;
      ws.getRange(`A${first}:G${end}`).values = ds.map(s => [s, el("rEnt").value, cat, payee, det, amt, el("rMode").value]);
      ws.getRange(`A${first}:A${end}`).numberFormat = ds.map(() => ["dd-mmm-yy"]);
      ws.getRange(`L${first}:L${end}`).values = ds.map(s => [`REC:${id}:${ymd(s)}`]);
      await ctx.sync();
      ws.getRange(`A5:M${end}`).sort.apply([{key: 0, ascending: true}], false, false);
      await ctx.sync();
    });
    el("recOut").innerHTML = `Added <b>${ds.length}</b> row(s) to <b>${sheet}</b> (${payee}, ${money(amt)}, ${el("rFreq").value.toLowerCase()}). The Cash Flow picks them up straight away.`;
    el("rAmt").value = ""; el("rPayee").value = ""; el("rDet").value = ""; preview();
    await loadSeries();
  }

  async function readSheetRows(ctx, sheet) {
    const ws = ctx.workbook.worksheets.getItem(sheet), r = ws.getRange("A5:L1996"); r.load("values"); await ctx.sync();
    return r.values.map((v, i) => ({row: 5 + i, date: v[0], cat: v[2], payee: v[3], amt: v[5], done: v[10], key: String(v[11] || "")}));
  }

  async function loadSeries() {
    SERIES = {};
    await Excel.run(async ctx => {
      for (const sheet of ["Payments", "Receipts"]) {
        for (const x of await readSheetRows(ctx, sheet)) {
          const m = /^REC:([^:]+):\d{8}$/.exec(x.key); if (!m || typeof x.date !== "number") continue;
          const k = sheet + "|" + m[1];
          (SERIES[k] = SERIES[k] || {sheet, tag: m[1], rows: []}).rows.push(x);
        }
      }
    });
    const keys = Object.keys(SERIES).sort((a, b) => String(SERIES[a].rows[0].payee).localeCompare(String(SERIES[b].rows[0].payee)));
    el("rSer").innerHTML = keys.map(k => {
      const s = SERIES[k], last = s.rows[s.rows.length - 1];
      return `<option value="${k}">${last.payee || last.cat} – ${money(last.amt)} (${s.sheet}, ${s.rows.length} date(s) to ${dstr(Math.max(...s.rows.map(r => r.date)))})</option>`;
    }).join("") || "<option value=''>No recurring rows yet</option>";
  }

  async function editSeries(mode) {
    const s = SERIES[el("rSer").value]; if (!s) throw new Error("Pick an item.");
    const from = isoToSerial(el("rFrom").value); if (from == null) throw new Error("Pick the from date.");
    const amt = numIn(el("rNew").value);
    if (mode === "change" && !(amt > 0)) throw new Error("Enter the new amount.");
    let n = 0;
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(s.sheet);
      const rows = (await readSheetRows(ctx, s.sheet)).filter(x => x.key.startsWith(`REC:${s.tag}:`) && typeof x.date === "number" && x.date >= from && !x.done);
      for (const x of rows) {
        if (mode === "change") ws.getRange(`F${x.row}`).values = [[amt]];
        else { ws.getRange(`A${x.row}:I${x.row}`).clear("Contents"); ws.getRange(`K${x.row}:L${x.row}`).clear("Contents"); }
        n++;
      }
      await ctx.sync();
      if (mode === "stop" && n) { ws.getRange("A5:M1996").sort.apply([{key: 0, ascending: true}], false, false); await ctx.sync(); }
    });
    el("rSerOut").innerHTML = n ? (mode === "change" ? `Changed <b>${n}</b> row(s) to ${money(amt)} from ${dstr(from)}.` : `Removed <b>${n}</b> row(s) from ${dstr(from)} on.`)
                                : "No open rows on or after that date.";
    await loadSeries();
  }

  if (typeof Office !== "undefined") Office.onReady(async info => {
    if (info.host !== Office.HostType.Excel) return;
    try {
      const isCF = await Excel.run(async ctx => { const w = ctx.workbook.worksheets.getItemOrNullObject("Cash Flow"); await ctx.sync(); return !w.isNullObject; });
      if (isCF) ui();
    } catch (e) { /* not the cash flow file */ }
  });
})();
