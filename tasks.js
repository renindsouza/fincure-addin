/* Fincure pane – Cash Flow "tasks" view: Overdue / Today / Tomorrow / Next 7 days from Payments, Personal Payments and Receipts,
   plus the automatic "Transfer to Aakash" for his bills (Cash Flow row 34), whose amount can be set for a day (a Payments row,
   key AAK:…, that replaces the bills amount for that day only).
   Loaded last; lays the Cash Flow pane out as tabs (Tasks · Add · Source). */
"use strict";
(function () {
  const SHEETS = [["Receipts", 2000, "in"], ["Payments", 1996, "out"], ["Personal Payments", 1996, "pers"]];
  const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
  const wd = s => ((s - 1) % 7 + 7) % 7;                       // 0 Sun … 6 Sat (Excel serial)
  const isWknd = s => wd(s) === 0 || wd(s) === 6;
  const nextWork = s => { let n = s + 1; while (isWknd(n)) n++; return n; };
  const prevWork = s => { let n = s - 1; while (isWknd(n)) n--; return n; };
  const dlab = s => fromSerial(s).toLocaleDateString("en-GB", {weekday: "short", day: "2-digit", month: "short"});
  const tS = () => serial(todayD());
  const LSKEY = "fincureCF.changes";
  const AAK = "Transfers to Aakash";
  const colL = n => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const numIn = v => +String(v || "").replace(/[, ]/g, "");
  let ITEMS = [], BANKTO = null, BUSY = false, toastT = null, AK = null;

  /* ---------- read ---------- */
  async function loadTasks() {
    const t = tS(), until = t + 7;
    await Excel.run(async ctx => {
      const rs = [];
      for (const [s, last] of SHEETS) {
        const w = ctx.workbook.worksheets.getItemOrNullObject(s); await ctx.sync();
        if (w.isNullObject) { rs.push(null); continue; }
        const r = w.getRange(`A5:O${last}`); r.load("values"); rs.push(r);
      }
      const bt = ctx.workbook.names.getItemOrNullObject("BankTo");
      const cw = ctx.workbook.worksheets.getItemOrNullObject("Cash Flow"); await ctx.sync();
      let btr = null; if (!bt.isNullObject) { btr = bt.getRange(); btr.load("values"); }
      let cfD = null, cfB = null;
      if (!cw.isNullObject) { cfD = cw.getRange("C3:EV3"); cfB = cw.getRange("C34:EV34"); cfD.load("values"); cfB.load("values"); }
      await ctx.sync();
      BANKTO = btr && typeof btr.values[0][0] === "number" ? btr.values[0][0] : null;
      ITEMS = [];
      SHEETS.forEach(([s, , kind], k) => { if (rs[k]) rs[k].values.forEach((v, i) => {
        const a = v[0], aak = kind === "out" && String(v[2]) === AAK && String(v[11] || "").startsWith("AAK:");
        if (typeof a !== "number" || !(+v[5] > 0 || (aak && v[5] !== "" && +v[5] === 0))) return;   // a 0 set for Aakash still shows
        if (String(v[10]).trim() !== "" || String(v[14]) === "In bank") return;      // ticked or already in the bank
        if (a > until) return;
        if (kind === "pers" && a < t) return;                                         // personal bills: not carried as overdue
        if (kind === "out" && String(v[1]) === "Personal" && a < t) return;
        ITEMS.push({sheet: s, row: 5 + i, kind, date: a, ent: String(v[1] || ""), cat: String(v[2] || ""), payee: String(v[3] || ""),
          det: String(v[4] || ""), amt: +v[5], mode: String(v[6] || ""), bank: String(v[8] || ""), key: String(v[11] || ""), aak});
      }); });
      // automatic transfer to Aakash for his bills (Cash Flow row 34 is 0 on a day that already has an amount set)
      if (cfD && cfB) cfD.values[0].forEach((d, j) => {
        const b = +cfB.values[0][j] || 0;
        if (typeof d !== "number" || d < t || d > until || b <= 0.005 || (BANKTO != null && d <= BANKTO)) return;
        ITEMS.push({sheet: "Cash Flow", auto: true, col: j, row: 22, kind: "out", date: d, ent: "Company", cat: AAK, payee: "Transfer to Aakash",
          det: `his bills due by ${dlab(nextWork(d))}`, amt: b, mode: "", bank: "", key: ""});
      });
    });
    ITEMS.sort((x, y) => x.date - y.date || (x.kind === "in" ? -1 : 1) - (y.kind === "in" ? -1 : 1) || y.amt - x.amt);
    render();
  }

  /* ---------- draw ---------- */
  function card(it, i) {
    const t = tS(), sign = it.kind === "in" ? "+" : "−";
    if (it.auto) return `<div class="task out aak" data-i="${i}">
      <div class="tt" data-a="goto" title="Show it on the Cash Flow">Transfer to Aakash</div>
      <div class="amt out">−${money(it.amt)}</div>
      <div class="ts">Automatic – ${esc(it.det)} (Personal Payments). If he'll take a different amount, set it here: it replaces this for ${esc(dlab(it.date))} only.</div>
      <div class="acts"><span class="hint">He'll take</span><input class="num aSet" inputmode="decimal" placeholder="${money(it.amt)}">
        <button class="btn done-main" data-a="aset">Set</button><button class="btn post" data-a="anone" title="He takes nothing this day">Nothing</button></div></div>`;
    const late = it.date < t ? `<span class="late">${t - it.date} day${t - it.date > 1 ? "s" : ""} late</span>` : "";
    const pers = (it.aak ? `<span class="tag">Set for Aakash · replaces his bills</span>` : "") + (it.kind === "pers" ? `<span class="tag">Personal</span>` : "") + (it.mode === "Not expected" ? `<span class="tag" style="background:var(--bg);color:var(--muted)">Unpaid · not in forecast</span>` : "");
    const sub = [it.cat, it.det].filter(Boolean).join(" – ");
    const where = `${it.sheet} row ${it.row}${it.mode ? " · " + it.mode : ""}${it.bank ? " · " + it.bank : ""}`;
    const y = prevWork(t);
    return `<div class="task ${it.kind}" data-i="${i}">
      <div class="tt" data-a="goto" title="Show the row">${esc(it.payee || it.cat)}</div>
      <div class="amt ${it.kind}">${sign}${money(it.amt)}</div>
      <div class="ts">${esc(sub).slice(0, 110)}${sub ? "<br>" : ""}${esc(where)}</div>
      <div class="acts">
        <button class="btn done-main" data-a="done">✓ ${it.kind === "in" ? "Received" : "Paid"} today</button>
        <button class="btn post" data-a="tom" title="Move to the next working day">→ ${esc(dlab(nextWork(Math.max(t, it.date))))}</button>
        ${late}${pers}
        <details class="more"><summary title="More">⋯</summary><div class="menu">
          <div class="mr"><button class="btn" data-a="yest">Done ${esc(dlab(y))}</button></div>
          <div class="mr">Done on <input type="date" class="dOn" value="${iso(todayD())}"><button class="btn" data-a="on">Done</button></div>
          <div class="mr">Actual amount <input class="num aAmt" inputmode="decimal" placeholder="${money(it.amt)}"><span class="hint">(used with any Done)</span></div>
          <div class="mr">Move <input class="days nDays" type="number" min="1" max="365" value="2"> days <button class="btn post" data-a="plus">Move</button></div>
          <div class="mr">Move to <input type="date" class="dTo"><button class="btn post" data-a="to">Move</button></div>
          <div class="mr">New amount <input class="num cAmt" inputmode="decimal" placeholder="${money(it.amt)}"><button class="btn" data-a="chg">Change</button><span class="hint">(still to be paid)</span></div>
          ${it.aak ? `<div class="mr"><button class="btn post" data-a="arm">Back to his bills</button><span class="hint">removes this amount</span></div>` : ""}
        </div></details>
      </div></div>`;
  }
  function ghost(u) {
    const k = u.task, moved = !k.done;
    const badge = moved ? `Moved → ${dlab(k.nd)}` : `Done ${dlab(k.nd)}`;
    return `<div class="task ${k.kind} done${moved ? " moved" : ""}" data-u="${UNDO.indexOf(u)}">
      <div class="tt">${esc(k.payee || k.cat)}</div><div class="amt ${k.kind}">${k.kind === "in" ? "+" : "−"}${money(k.amtNew || k.amt)}</div>
      <div class="acts"><span class="badge">${badge}</span><button class="btn" data-a="undo">↶ Undo</button></div></div>`;
  }
  function render() {
    const box = $("tkList"); if (!box) return;
    const t = tS(), tom = nextWork(t);
    const ghosts = UNDO.filter(u => u.task && u.task.day === iso(todayD()));
    const secOf = d => d < t ? "over" : d === t ? "today" : d <= tom ? "tom" : "week";
    const S = {over: [], today: [], tom: [], week: []}, G = {over: [], today: [], tom: [], week: []};
    ITEMS.forEach((it, i) => S[secOf(it.date)].push([it, i]));
    ghosts.forEach(u => G[secOf(u.task.date)].push(u));
    const byDay = (arr, heads) => { let h = "", last = null; arr.forEach(([it, i]) => { if (heads && it.date !== last) { h += `<div class="day">${dlab(it.date)}</div>`; last = it.date; } h += card(it, i); }); return h; };
    const sect = (key, title, open, empty) => {
      const n = S[key].length, body = (G[key].map(ghost).join("") + byDay(S[key], key === "over" || key === "week")) || `<div class="empty">${empty}</div>`;
      if (open) return `<div class="sect"><h3>${title}<span class="n">${n || ""}</span></h3>${body}</div>`;
      return `<details class="fold"><summary>${title}<span class="n">${n || ""}</span></summary>${body}</details>`;
    };
    const wasOpen = [...box.querySelectorAll("details.fold")].map(d => d.open);
    box.innerHTML =
      (S.over.length || G.over.length ? sect("over", "Overdue", true, "") : "") +
      sect("today", "Today · " + dlab(t), true, "Nothing else due today.") +
      sect("tom", (tom === t + 1 ? "Tomorrow · " : "Next working day · ") + dlab(tom), false, "Nothing due.") +
      sect("week", "Next 7 days", false, "Nothing due.");
    box.querySelectorAll("details.fold").forEach((d, k) => { if (wasOpen[k]) d.open = true; });
    // summary line
    const due = [...S.over, ...S.today].map(x => x[0]).filter(x => x.mode !== "Not expected");
    const inn = due.filter(x => x.kind === "in").reduce((a, x) => a + x.amt, 0), out = due.filter(x => x.kind !== "in").reduce((a, x) => a + x.amt, 0);
    $("tkSum").innerHTML = `<span>Today: <b>${S.today.length}</b> to do</span>` + (S.over.length ? `<span class="bad">${S.over.length} overdue</span>` : "") +
      `<span>In <span class="in">+${money(inn)}</span></span><span>Out <span class="out">−${money(out)}</span></span>`;
    $("mode").textContent = `${dlab(t)} · bank statement to ${BANKTO ? dlab(BANKTO) : "–"}`;
    box.querySelectorAll(".task[data-i]").forEach(div => div.addEventListener("click", ev => {
      const b = ev.target.closest("[data-a]"); if (!b || b.tagName === "SUMMARY") return;
      const it = ITEMS[+div.dataset.i], a = b.dataset.a;
      if (a === "goto") return gotoRow(it).catch(e => toast(e.message, true));
      const fail = e => { toast(e.message, true); loadTasks().catch(() => {}); };
      const busy = () => { div.classList.add("saving"); div.querySelectorAll("button").forEach(x => x.disabled = true); };
      if (a === "aset" || a === "anone") {
        let n = 0;
        if (a === "aset") { const v = (div.querySelector(".aSet") || {}).value || ""; n = numIn(v); if (String(v).trim() === "" || !(n >= 0)) return toast("Type the amount Aakash will take.", true); }
        busy(); return setAakash(it, n).catch(fail);
      }
      if (a === "chg") {
        const v = (div.querySelector(".cAmt") || {}).value || "", n = numIn(v);
        if (String(v).trim() === "" || !(n >= 0) || (n === 0 && !it.aak)) return toast("Type the new amount.", true);
        if (Math.abs(n - it.amt) < 0.005) return toast("That is the same amount.", true);
        busy(); return changeAmt(it, n).catch(fail);
      }
      if (a === "arm") { busy(); return removeRow(it).catch(fail); }
      const amtTxt = (div.querySelector(".aAmt") || {}).value || "", amtNew = +String(amtTxt).replace(/[, ]/g, "");
      let nd = null, done = false;
      if (a === "done") { nd = t; done = true; }
      else if (a === "yest") { nd = prevWork(t); done = true; }
      else if (a === "on") { const v = div.querySelector(".dOn").value; if (!v) return toast("Pick the date it was done.", true); nd = serial(new Date(v + "T00:00:00")); done = true; }
      else if (a === "tom") nd = nextWork(Math.max(t, it.date));
      else if (a === "plus") { nd = Math.max(t, it.date) + Math.max(1, Math.round(+div.querySelector(".nDays").value || 1)); if (isWknd(nd)) nd = nextWork(nd); }
      else if (a === "to") { const v = div.querySelector(".dTo").value; if (!v) return toast("Pick the new date.", true); nd = serial(new Date(v + "T00:00:00")); }
      if (nd == null) return;
      if (done && nd > t) return toast("A done date can't be in the future.", true);
      div.classList.add("saving"); div.querySelectorAll("button").forEach(x => x.disabled = true);
      apply(it, nd, done, done && amtNew > 0 && Math.abs(amtNew - it.amt) > 0.005 ? amtNew : null)
        .catch(e => { toast(e.message, true); loadTasks().catch(() => {}); });
    }));
    box.querySelectorAll(".task[data-u] [data-a=undo]").forEach(b => b.onclick = () => {
      const u = UNDO[+b.closest(".task").dataset.u]; b.disabled = true; undoEntry(u).catch(e => { toast(e.message, true); b.disabled = false; });
    });
  }

  /* ---------- write ---------- */
  async function findRow(ctx, it) {
    const ws = ctx.workbook.worksheets.getItem(it.sheet), last = it.sheet === "Receipts" ? 2000 : 1996;
    const rg = ws.getRange(`A5:L${last}`); rg.load("values"); await ctx.sync();
    const ok = v => v[0] === it.date && String(v[3] || "") === it.payee && Math.abs((+v[5] || 0) - it.amt) < 0.005 && String(v[11] || "") === it.key && String(v[10]).trim() === "";
    const i = ok(rg.values[it.row - 5] || []) ? it.row - 5 : rg.values.findIndex(ok);
    if (i < 0) throw new Error("That row was changed on the sheet – the list has been refreshed, try again.");
    return {ws, r: 5 + i};
  }
  async function apply(it, nd, done, amtNew) {
    if (BUSY) return; BUSY = true;
    try {
      let label = "", where = "";
      const t = tS();
      await Excel.run(async ctx => {
        const {ws, r} = await findRow(ctx, it);
        const snap = await snapR1C1(ctx, it.sheet, `A${r}:L${r}`);
        let note = done ? ` · done ${fmt(fromSerial(nd))}` + (nd !== it.date ? ` (due ${fmt(fromSerial(it.date))})` : "") : ` · moved from ${fmt(fromSerial(it.date))}`;
        if (amtNew != null) note += ` · planned ${money(it.amt)}`;
        const det = (it.det + note).trim(), amt = amtNew != null ? amtNew : it.amt;
        if (nd !== it.date) { ws.getRange(`A${r}`).values = [[nd]]; ws.getRange(`A${r}`).numberFormat = [["dd-mmm-yy"]]; }
        ws.getRange(`E${r}`).values = [[det]];
        if (amtNew != null) ws.getRange(`F${r}`).values = [[amtNew]];
        if (done) ws.getRange(`K${r}`).values = [["✔"]];
        if (done && it.mode === "Not expected") ws.getRange(`G${r}`).values = [["Bank Transfer"]];   // it came after all: back into the Cash Flow
        await ctx.sync();
        label = `${it.payee || it.cat} ${money(amt)} – ${done ? (it.kind === "in" ? "received " : "paid ") : "moved to "}${dlab(nd)}`;
        where = `${it.sheet} row ${r}`;
        UNDO.push({label, where, at: Date.now(), writes: [snap], cf: [{snap, sig: {date: nd, payee: it.payee, key: it.key, det, amt}}],
          task: {day: iso(todayD()), kind: it.kind, payee: it.payee, cat: it.cat, amt: it.amt, amtNew, date: it.date, nd, done}});
      });
      if ($("undo")) $("undo").disabled = false;
      save(); renderLog();
      toast((done ? "✓ " : "→ ") + label, false, UNDO[UNDO.length - 1]);
      await loadTasks();
      try { if (typeof loadRows === "function") await loadRows(); } catch (e) {}
    } finally { BUSY = false; }
  }
  async function undoEntry(u) {
    if (!u || !u.cf) return;
    await Excel.run(async ctx => {
      const bySheet = {};
      for (const c of u.cf) {
        const sh = c.snap.sheet;
        if (!bySheet[sh]) { const rg = ctx.workbook.worksheets.getItem(sh).getRange(`A5:L${sh === "Receipts" ? 2000 : 1996}`); rg.load("values"); await ctx.sync(); bySheet[sh] = {vals: rg.values, used: new Set()}; }
        const B = bySheet[sh], g = c.sig;
        const i = B.vals.findIndex((v, k) => !B.used.has(k) && v[0] === g.date && String(v[3]) === g.payee && String(v[11]) === g.key && String(v[4]) === g.det && Math.abs((+v[5] || 0) - g.amt) < 0.005);
        if (i < 0) throw new Error(`Can't undo – the ${g.payee || ""} row was changed by hand since. Fix it on ${sh}.`);
        B.used.add(i);
        const rg = ctx.workbook.worksheets.getItem(sh).getRange(`A${5 + i}:L${5 + i}`); rg.formulasR1C1 = c.snap.r1c1; rg.numberFormat = c.snap.formats;
      }
      await ctx.sync();
    });
    const k = UNDO.indexOf(u); if (k >= 0) UNDO.splice(k, 1);
    if ($("undo")) $("undo").disabled = !UNDO.length;
    save(); renderLog(); toast("↶ Undone: " + u.label);
    await loadTasks();
    try { await aakLoad(); } catch (e) {}
    try { if (typeof loadRows === "function") await loadRows(); } catch (e) {}
  }
  async function afterWrite(u) {
    if ($("undo")) $("undo").disabled = false;
    save(); renderLog(); toast("✓ " + u.label, false, u);
    await loadTasks();
    try { await aakLoad(); } catch (e) {}
    try { if (typeof loadRows === "function") await loadRows(); } catch (e) {}
  }
  async function setAakash(it, n) {                       // new Payments row that replaces his bills for that day
    if (BUSY) return; BUSY = true;
    try {
      let u;
      await Excel.run(async ctx => {
        const row = await firstEmpty(ctx, "Payments", 5, 1996, ["A", "F"]);
        if (!row) throw new Error("Payments is full.");
        const snap = await snapR1C1(ctx, "Payments", `A${row}:L${row}`);
        const ws = ctx.workbook.worksheets.getItem("Payments");
        const det = `Set from pane – his bills ${money(it.amt)} due by ${fmt(fromSerial(nextWork(it.date)))}`;
        const key = "AAK:" + iso(fromSerial(it.date)).replace(/-/g, "") + ":" + Date.now().toString(36).toUpperCase();
        ws.getRange(`A${row}:G${row}`).values = [[it.date, "Company", AAK, "Aakash", det, n, "Bank Transfer"]];
        ws.getRange(`A${row}`).numberFormat = [["dd-mmm-yy"]];
        ws.getRange(`K${row}:L${row}`).values = [["", key]];
        await ctx.sync();
        u = {label: `Aakash ${dlab(it.date)}: ${money(n)} instead of ${money(it.amt)}`, where: `Payments row ${row}`, at: Date.now(),
          writes: [snap], cf: [{snap, sig: {date: it.date, payee: "Aakash", key, det, amt: n}}]};
        UNDO.push(u);
      });
      await afterWrite(u);
    } finally { BUSY = false; }
  }
  async function changeAmt(it, n) {                       // new planned amount, row stays open
    if (BUSY) return; BUSY = true;
    try {
      let u;
      await Excel.run(async ctx => {
        const {ws, r} = await findRow(ctx, it);
        const snap = await snapR1C1(ctx, it.sheet, `A${r}:L${r}`);
        const det = (it.det + ` · was ${money(it.amt)}`).trim();
        ws.getRange(`E${r}:F${r}`).values = [[det, n]];
        await ctx.sync();
        u = {label: `${it.payee || it.cat} ${dlab(it.date)}: ${money(n)} (was ${money(it.amt)})`, where: `${it.sheet} row ${r}`, at: Date.now(),
          writes: [snap], cf: [{snap, sig: {date: it.date, payee: it.payee, key: it.key, det, amt: n}}]};
        UNDO.push(u);
      });
      await afterWrite(u);
    } finally { BUSY = false; }
  }
  async function removeRow(it) {                          // Aakash amount removed: the day goes back to his bills
    if (BUSY) return; BUSY = true;
    try {
      let u;
      await Excel.run(async ctx => {
        const {ws, r} = await findRow(ctx, it);
        const snap = await snapR1C1(ctx, it.sheet, `A${r}:L${r}`);
        ws.getRange(`A${r}:I${r}`).clear("Contents"); ws.getRange(`K${r}:L${r}`).clear("Contents");   // J is the State formula – keep it
        await ctx.sync();
        u = {label: `Aakash ${dlab(it.date)}: back to his bills (removed ${money(it.amt)})`, where: `${it.sheet} row ${r}`, at: Date.now(),
          writes: [snap], cf: [{snap, sig: {date: "", payee: "", key: "", det: "", amt: 0}}]};
        UNDO.push(u);
      });
      await afterWrite(u);
    } finally { BUSY = false; }
  }
  /* ---------- Transfer to Aakash on any date ---------- */
  async function aakLoad() {
    const info = $("akInfo"); if (!info || !$("akDate").value) return;
    const d = serial(new Date($("akDate").value + "T00:00:00"));
    await Excel.run(async ctx => {
      const cw = ctx.workbook.worksheets.getItem("Cash Flow");
      const D = cw.getRange("C3:EV3"), R = cw.getRange("C22:EV22"), B = cw.getRange("C34:EV34"), P = ctx.workbook.worksheets.getItem("Payments").getRange("A5:L1996");
      [D, R, B, P].forEach(x => x.load("values")); await ctx.sync();
      const j = D.values[0].indexOf(d), rows = [];
      P.values.forEach((p, i) => { if (p[0] === d && String(p[2]) === AAK && String(p[11] || "").startsWith("AAK:") && String(p[10]).trim() === "")
        rows.push({sheet: "Payments", row: 5 + i, kind: "out", date: d, ent: "Company", cat: AAK, payee: String(p[3] || ""), det: String(p[4] || ""), amt: +p[5] || 0, mode: String(p[6] || ""), bank: "", key: String(p[11] || ""), aak: true}); });
      AK = {d, inCF: j >= 0, cf: j >= 0 ? +R.values[0][j] || 0 : 0, bills: j >= 0 ? +B.values[0][j] || 0 : 0, rows};
    });
    const past = BANKTO != null && d <= BANKTO;
    if (past) info.innerHTML = `On or before the bank statement (${esc(dlab(BANKTO))}) the Cash Flow shows the bank: <b>${money(AK.cf)}</b>.`;
    else if (!AK.inCF) info.textContent = "That date is outside the Cash Flow.";
    else if (AK.rows.length) info.innerHTML = `Set by you: <b>${money(AK.rows.reduce((a, r) => a + r.amt, 0))}</b> (replaces his bills this day)`;
    else info.innerHTML = AK.bills > 0 ? `Automatic – his bills due by ${esc(dlab(nextWork(d)))}: <b>${money(AK.bills)}</b>` : `Nothing planned for him this day.`;
    $("akSet").disabled = past || !AK.inCF; $("akBack").hidden = !AK.rows.length || past;
    $("akAmt").placeholder = money(AK.rows.length ? AK.rows[0].amt : AK.bills);
  }
  async function aakSet() {
    if (!AK) await aakLoad();
    const v = $("akAmt").value, n = numIn(v);
    if (String(v).trim() === "" || !(n >= 0)) return toast("Type the amount Aakash will take (0 if nothing).", true);
    if (AK.rows.length) {
      if (Math.abs(n - AK.rows[0].amt) < 0.005) return toast("That is already the amount.", true);
      await changeAmt(AK.rows[0], n);
    } else await setAakash({date: AK.d, amt: AK.bills}, n);
    $("akAmt").value = "";
  }
  async function gotoRow(it) {
    if (it.auto) return Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem("Cash Flow"); ws.activate(); ws.getRange(`${colL(3 + it.col)}22`).select(); await ctx.sync();
    });
    await Excel.run(async ctx => {
      const {ws, r} = await findRow(ctx, it);
      ws.activate(); ws.getRange(`A${r}:L${r}`).select(); await ctx.sync();
    });
  }

  /* ---------- change log (kept for the day, survives closing the pane) ---------- */
  function save() {
    try { localStorage.setItem(LSKEY, JSON.stringify({day: iso(todayD()), items: UNDO.filter(u => u.cf)})); } catch (e) {}
  }
  function restore() {
    try {
      const s = JSON.parse(localStorage.getItem(LSKEY) || "null");
      if (s && s.day === iso(todayD()) && Array.isArray(s.items) && !UNDO.length) s.items.forEach(u => UNDO.push(u));
    } catch (e) {}
    if ($("undo")) $("undo").disabled = !UNDO.length;
  }
  function renderLog() {
    const L = $("tkLog"); if (!L) return;
    const list = UNDO.filter(u => u.cf).slice().reverse();
    L.innerHTML = list.length ? list.map(u => `<div class="logi"><span>${esc(u.label)}<br><span class="w">${esc(u.where || "")}${u.at ? " · " + new Date(u.at).toLocaleTimeString("en-GB", {hour: "2-digit", minute: "2-digit"}) : ""}</span></span><button class="btn" data-k="${UNDO.indexOf(u)}">↶ Undo</button></div>`).join("")
      : `<div class="empty">Nothing changed from this pane today.</div>`;
    L.querySelectorAll("button[data-k]").forEach(b => b.onclick = () => { b.disabled = true; undoEntry(UNDO[+b.dataset.k]).catch(e => { toast(e.message, true); b.disabled = false; }); });
    $("tkUndoBar").hidden = !list.length;
    if (list.length) $("tkUndoWhat").textContent = list[0].label;
  }
  function toast(text, err, u) {
    const T = $("toast"); clearTimeout(toastT);
    T.className = err ? "err" : ""; T.innerHTML = `<span>${esc(text)}</span>` + (u ? `<button>Undo</button>` : "");
    T.hidden = false;
    if (u) T.querySelector("button").onclick = () => { T.hidden = true; undoEntry(u).catch(e => toast(e.message, true)); };
    toastT = setTimeout(() => { T.hidden = true; }, err ? 8000 : 6000);
  }

  /* ---------- layout ---------- */
  function tab(name) {
    ["tasks", "add", "src"].forEach(n => { $("v-" + n).hidden = n !== name; $("t-" + n).setAttribute("aria-selected", n === name); });
    if (name === "tasks") loadTasks().then(() => aakLoad()).catch(e => toast(e.message, true));
  }
  function build() {
    if ($("v-tasks")) return;
    document.body.classList.add("cfmode");
    document.querySelector(".title").textContent = "Cash flow tasks";
    const header = document.querySelector("header");
    const tabs = document.createElement("div"); tabs.className = "tabs"; tabs.setAttribute("role", "tablist");
    tabs.innerHTML = `<button class="tab" id="t-tasks" aria-selected="true">Tasks</button><button class="tab" id="t-add" aria-selected="false">+ Add</button><button class="tab" id="t-src" aria-selected="false">Source</button><button class="tab" id="t-ref" title="Read the workbook again">↻ Refresh</button>`;
    header.after(tabs);
    const msgEl = $("msg"); tabs.after(msgEl); msgEl.style.position = "sticky"; msgEl.style.top = "0"; msgEl.style.zIndex = "5";
    const mk = (id, hidden) => { const v = document.createElement("div"); v.id = id; v.className = "view"; v.hidden = hidden; msgEl.after(v); return v; };
    const vSrc = mk("v-src", true), vAdd = mk("v-add", true), vT = mk("v-tasks", false);
    vT.innerHTML = `<div class="row" id="tkUndoBar" hidden style="margin:0"><button class="btn post" id="tkUndoLast">↶ Undo last change</button><span class="hint" id="tkUndoWhat" style="flex:1"></span></div>
      <div class="box" id="akBox"><div class="cardTitle">Transfer to Aakash</div>
        <div class="akrow">Date <input type="date" id="akDate"><span class="hint" id="akInfo"></span></div>
        <div class="akrow">He'll take <input id="akAmt" inputmode="decimal"><button class="btn done-main" id="akSet">Set</button><button class="btn post" id="akBack" hidden>Back to his bills</button></div>
        <p class="hint" style="margin:4px 0 0">Pick any date. The amount replaces his bills for that day only.</p></div>
      <div class="sumline" id="tkSum">Loading…</div><div id="tkList"></div>
      <div class="box"><div class="cardTitle" style="margin-bottom:6px">Changes made from this pane today</div><div class="log" id="tkLog"></div>
      <p class="hint" style="margin:6px 0 0">Undo puts the row back exactly as it was. Financing Schedule items are not listed here. Click a name to jump to its row.</p></div>`;
    // Add tab: typed sentence, preview, add form, recurring form
    const inputBox = $("inputBox"), prev = $("preview");
    vAdd.append(inputBox, prev);
    if ($("addBox")) vAdd.append($("addBox"));
    if ($("recBox")) { const d = document.createElement("details"); d.className = "box"; d.innerHTML = `<summary>Recurring payment / receipt</summary>`; const rb = $("recBox"); rb.style.border = "0"; rb.style.padding = "0"; rb.querySelector(".cardTitle").hidden = true; d.append(rb); vAdd.append(d); }
    // Source tab
    if ($("srcBox")) vSrc.append($("srcBox"));
    const foot = document.querySelector("footer");
    if (foot) { foot.querySelector("details").innerHTML = `<summary>How it works</summary>
      <p><b>Tasks</b> lists Payments, Personal Payments and Receipts rows that are not ticked and not yet matched to the bank: anything overdue, today, the next working day and the next 7 days.</p>
      <p><b>✓ Paid / Received today</b> ticks the row and keeps today's date. <b>⋯</b> has Done on another day, the actual amount, and Move by days or to a date. Moving changes the row's date, so the Cash Flow moves with it.</p>
      <p><b>Transfer to Aakash</b> shows his bills due the next working day. If he'll take more or less, type the amount and press <b>Set</b> (or <b>Nothing</b>): it replaces his bills for that day only. For any other date use the <b>Transfer to Aakash</b> box at the top: pick the date, type the amount, <b>Set</b>. To change it later use <b>⋯ › New amount</b>, or <b>Back to his bills</b>.</p>
      <p><b>+ Add</b>: type what happened – a planned row that matches is moved; otherwise the form below is filled in for you.</p>
      <p><b>Source</b>: click an amount on the Cash Flow sheet, then Show source (or double-click the amount).</p>`; vSrc.append(foot); }
    // old pieces not needed in this layout
    const oldLog = $("log") && $("log").closest("section"); if (oldLog) oldLog.hidden = true;
    if ($("todayBox")) $("todayBox").hidden = true;
    const T = document.createElement("div"); T.id = "toast"; T.hidden = true; document.body.append(T);
    $("t-tasks").onclick = () => tab("tasks"); $("t-add").onclick = () => tab("add"); $("t-src").onclick = () => tab("src");
    $("t-ref").onclick = () => { loadTasks().then(() => aakLoad()).then(() => toast("Read the workbook again.")).catch(e => toast(e.message, true)); try { if (typeof loadRows === "function") loadRows(); } catch (e) {} };
    $("tkUndoLast").onclick = () => { const u = UNDO.filter(x => x.cf).pop(); if (u) undoEntry(u).catch(e => toast(e.message, true)); };
    restore(); renderLog();
    $("akDate").value = iso(todayD());
    $("akDate").onchange = () => aakLoad().catch(e => toast(e.message, true));
    const akBusy = (f) => { if (BUSY) return; ["akSet", "akBack"].forEach(i => $(i).disabled = true); f().catch(e => toast(e.message, true)).finally(() => aakLoad().catch(() => {})); };
    $("akSet").onclick = () => akBusy(aakSet);
    $("akBack").onclick = () => akBusy(async () => { if (AK && AK.rows.length) await removeRow(AK.rows[0]); });
    loadTasks().then(() => aakLoad()).catch(e => { $("tkSum").textContent = e.message; });
  }

  /* ---------- hooks: other parts of the pane call these ---------- */
  loadToday = async function () { if ($("v-tasks")) await loadTasks(); };
  todayCard = function () {};
  const _log = logLine;
  logLine = function (a, b) {
    const u = UNDO[UNDO.length - 1]; if (u && !u.where) { u.where = b; u.at = u.at || Date.now(); }
    if (MODE === "CF" && $("tkLog")) { save(); renderLog(); toast(a, false, u && u.cf ? u : null); return; }
    return _log(a, b);
  };
  const _undo = undoLast;
  undoLast = async function () {
    if (MODE !== "CF") return _undo();
    const u = UNDO.filter(x => x.cf).pop(); if (u) await undoEntry(u);
  };
  const whenReady = n => {
    if (MODE === "CF" && $("addBox") && $("srcBox")) return build();
    if (MODE === "CF" && n > 24) return build();                     // build anyway after ~12 s
    if (MODE === "FS" || (!MODE && n > 60)) return;
    setTimeout(() => whenReady(n + 1), 500);
  };
  if (typeof Office !== "undefined") Office.onReady(() => setTimeout(() => whenReady(0), 1000));
})();
