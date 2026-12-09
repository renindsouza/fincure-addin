/* Fincure Assistant - Cash Flow: 'Abhifit paid this month fee today' finds the planned row on Payments / Receipts and moves it. Loaded after taskpane.js. */
"use strict";
/* ---------- Cash Flow: "X paid this month's fee today" -> move the planned row ---------- */
let ROWS = [];                 // open planned rows on Payments / Receipts
let KW = [];                   // [pattern, category] from Lists Z:AA
let BANKTO = 0;
const PAID_OUT = /\b(paid|pay|sent|transferred|transfer|cleared|settled)\b/;
const GOT_IN = /\b(received|receive|got|came|credited|collected|deposited)\b/;
const PART = /\b(part|partial|partly|balance|remaining|rest)\b/;

async function loadRows() {
  await Excel.run(async ctx => {
    const p = ctx.workbook.worksheets.getItem("Payments").getRange("A5:L1996"), r = ctx.workbook.worksheets.getItem("Receipts").getRange("A5:L2000");
    const pp = ctx.workbook.worksheets.getItem("Personal Payments").getRange("A5:L1996"); pp.load("values");
    const k = ctx.workbook.worksheets.getItem("Lists").getRange("Z5:AA154"), b = ctx.workbook.names.getItem("BankTo").getRange();
    [p, r, k, b].forEach(x => x.load("values")); await ctx.sync();
    BANKTO = +b.values[0][0] || 0;
    KW = k.values.filter(v => v[0] && v[1] && !String(v[1]).startsWith("(")).map(v => [String(v[0]).toLowerCase().trim(), String(v[1])]);
    ROWS = [];
    for (const [sheet, rg] of [["Payments", p], ["Personal Payments", pp], ["Receipts", r]]) rg.values.forEach((v, i) => {
      if (typeof v[0] !== "number" || !(+v[5] > 0) || !v[6] || String(v[10]).trim()) return;   // needs date, amount, mode; not Done
      ROWS.push({sheet, row: 5 + i, date: v[0], ent: v[1], cat: String(v[2] || ""), payee: String(v[3] || ""), det: String(v[4] || ""), amt: +v[5], mode: String(v[6] || ""), key: String(v[11] || "")});
    });
  });
}
function lev1(a, b) {                       // edit distance <= 1 ?
  if (Math.abs(a.length - b.length) > 1) return false;
  let i = 0, j = 0, e = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) { i++; j++; continue; }
    if (++e > 1) return false;
    if (a.length > b.length) i++; else if (b.length > a.length) j++; else { i++; j++; }
  }
  return e + (a.length - i) + (b.length - j) <= 1;
}
function kwCats(text) {                     // categories named by the Lists keywords
  const lo = " " + text.toLowerCase().replace(/[^a-z0-9 ]/g, " ") + " "; const out = new Set();
  for (const [pat, cat] of KW) {
    const re = pat.endsWith("*") ? new RegExp("\\b" + pat.slice(0, -1).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")) : new RegExp("\\b" + pat.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\b");
    if (re.test(lo)) out.add(cat);
  }
  return out;
}
function rowScore(row, words, nIn, cats) {
  let s = 0;
  const pk = normKey(row.payee.replace(/\b(l\.?l\.?c|fzc|fze|co\.?)\b/ig, ""));
  for (let L = Math.min(pk.length, 24); L >= 4; L--) if (nIn.includes(pk.slice(0, L))) { s = L + 10; break; }
  for (const w of clientWords(row.payee)) {
    if (words.has(w) || nIn.includes(w)) s = Math.max(s, w.length + 10);
    else if (w.length >= 5) for (const t of words) if (t.length >= 5 && lev1(t, w)) s = Math.max(s, w.length + 9);
  }
  const toks = row.payee.toLowerCase().replace(/[.,&]/g, " ").split(/\s+/).filter(Boolean);
  let ac = ""; for (const t of toks) { if (t.length === 1) ac += t; else break; }                    // "R F Technologies" -> rf
  const sig = toks.filter(t => t.length > 1 && !STOP.has(t));
  if (ac.length < 2 && sig.length >= 3) ac = sig.map(t => t[0]).join("");                          // three-word names -> initials
  if (ac.length >= 2 && words.has(ac)) s = Math.max(s, 12);
  if (!s && cats.has(row.cat)) s = 5;                                   // "salary", "dewa", "rent" …
  if (!s) for (const w of clientWords(row.det)) if (w.length >= 5 && words.has(w)) s = Math.max(s, 3);
  return s;
}
function monthHint(text, base) {
  const lo = text.toLowerCase(), b = new Date(base.getFullYear(), base.getMonth(), 1);
  if (/\b(this|current)\s+month/.test(lo)) return b;
  if (/\b(last|previous|prev)\s+month/.test(lo)) return new Date(b.getFullYear(), b.getMonth() - 1, 1);
  if (/\bnext\s+month/.test(lo)) return new Date(b.getFullYear(), b.getMonth() + 1, 1);
  const t = tokenize(text);
  for (let i = 0; i < t.length; i++) {
    const m = MONTHS[t[i].replace(/'s$/, "")]; if (!m) continue;
    if (/^\d{1,2}(st|nd|rd|th)?$/.test(t[i - 1] || "") || /^\d{1,2}(st|nd|rd|th)?$/.test(t[i + 1] || "")) continue;   // part of a date
    const d = nearYear(m, 1); return d;
  }
  return null;
}
function proposeCF(text) {
  const p = parseText(text), lo = text.toLowerCase();
  const promise = PROMISE.test(lo) || p.date > todayD();
  const prop = {text, action: "qe", date: p.date, promise, amount: p.amounts.length ? Math.max(...p.amounts) : null, cands: [], picks: [], keepBal: PART.test(lo)};
  const words = new Set(lo.replace(/[^a-z0-9 ]/g, " ").split(/\s+/).filter(Boolean)), nIn = normKey(text), cats = kwCats(text);
  let best = 0, pool = [];
  for (const r of ROWS) { const s = rowScore(r, words, nIn, cats); if (s > best) { best = s; pool = [r]; } else if (s === best && s > 0) pool.push(r); }
  if (best < 5) return prop;
  // money in or out?  "paid DEWA" -> Payments, "Abhifit paid" / "received from" -> Receipts
  if (new Set(pool.map(r => r.sheet)).size > 1) {
    const firstHit = Math.min(...pool.map(r => { const w = clientWords(r.payee)[0]; const i = w ? lo.indexOf(w) : -1; return i < 0 ? 999 : i; }));
    const pv = lo.search(PAID_OUT);
    const inward = GOT_IN.test(lo) || /\bfrom\b/.test(lo) || (pv >= 0 && firstHit < pv);
    const want = inward ? "Receipts" : (pv >= 0 ? "Payments" : null);
    const isIn = r => r.sheet === "Receipts";
    if (want && pool.some(r => isIn(r) === (want === "Receipts"))) pool = pool.filter(r => isIn(r) === (want === "Receipts"));
  }
  pool.sort((a, b) => a.date - b.date);
  // which date?  month words, "1st / 2nd half", amount, else oldest open around the date
  const mh = monthHint(text, p.date);
  let sel = pool;
  if (mh) { const s = serial(mh), e = serial(new Date(mh.getFullYear(), mh.getMonth() + 1, 0)); sel = pool.filter(r => r.date >= s && r.date <= e); }
  const half = /\b(1st|first)\s+half\b/.test(lo) ? 1 : /\b(2nd|second)\s+half\b/.test(lo) ? 2 : 0;
  if (half) { const h = sel.filter(r => (half === 1 ? /1st half/i : /2nd half/i).test(r.det) || (half === 1 ? fromSerial(r.date).getDate() <= 15 : fromSerial(r.date).getDate() > 15)); if (h.length) sel = h; }
  if (!mh) sel = sel.filter(r => r.date <= serial(p.date) + 45);         // overdue + the next ~6 weeks
  if (!sel.length) sel = pool.filter(r => r.date <= serial(p.date) + 45);
  if (!sel.length) sel = pool.slice(0, 1);
  let picks = null;
  if (prop.amount) {
    picks = (sel.find(r => Math.abs(r.amt - prop.amount) < 0.05) && [sel.find(r => Math.abs(r.amt - prop.amount) < 0.05)]) || null;
    if (!picks) for (let k = 2; k <= Math.min(6, sel.length) && !picks; k++) { const pre = sel.slice(0, k); if (Math.abs(pre.reduce((s, r) => s + r.amt, 0) - prop.amount) < 0.05) picks = pre; }
    if (!picks) { const ss = subsetSum(sel.slice(0, 10), prop.amount); if (ss) picks = ss; }
  }
  if (!picks) picks = sel.slice(0, 1);
  prop.picks = picks;
  prop.cands = [...new Set([...picks, ...pool.filter(r => r.date <= serial(p.date) + 120)])].sort((a, b) => a.date - b.date).slice(0, 12);
  if (!prop.amount) prop.amount = picks.reduce((s, r) => s + r.amt, 0);
  prop.action = "move";
  return prop;
}
function renderMoves() {
  const box = $("emiList");
  if (MODE !== "CF" || $("action").value !== "move") { show("fKeep", false); return; }
  const chosen = new Set(CUR.picks.map(r => r.sheet + r.row));
  box.innerHTML = CUR.cands.length ? "<div><b>Planned row(s) this is:</b></div>" + CUR.cands.map(r =>
    `<label><input type="checkbox" data-k="${r.sheet + r.row}"${chosen.has(r.sheet + r.row) ? " checked" : ""}> ${fmt(fromSerial(r.date))} · ${r.payee || r.cat} · ${money(r.amt)} <span class="st">(${r.sheet} ${r.row}${r.date <= BANKTO ? ", overdue" : ""})</span></label>`).join("")
    : "<i>No open planned row matches – choose New payment / receipt.</i>";
  box.querySelectorAll("input").forEach(cb => cb.addEventListener("change", () => {
    CUR.picks = CUR.cands.filter(r => box.querySelector(`input[data-k="${r.sheet + r.row}"]`).checked);
    $("amount").value = CUR.picks.reduce((s, r) => s + r.amt, 0) || ""; explain();
  }));
}
function explainMove() {
  const d = $("date").value ? new Date($("date").value + "T00:00:00") : null, amt = +$("amount").value || 0, rows = CUR.picks;
  if (!rows.length) return "Tick the planned row(s), or choose New payment / receipt.";
  const planned = rows.reduce((s, r) => s + r.amt, 0), promise = d && d > todayD() || CUR.promise;
  let t = `Move <b>${rows.length}</b> row(s) (${rows.map(r => fmt(fromSerial(r.date))).join(", ")}) to <b>${fmt(d)}</b>` + (promise ? " – still expected." : " and tick <b>Done</b>.");
  const one = rows.length === 1, diff = amt - planned;
  show("fKeep", one && diff < -0.05);
  if (one && diff < -0.05) { $("keepLbl").textContent = `Keep the balance ${money(-diff)} on ${fmt(fromSerial(rows[0].date))}`; t += ` Amount ${money(amt)} instead of ${money(planned)}.`; }
  else if (one && diff > 0.05) t += ` <span style="color:#b45309">Amount changes ${money(planned)} → ${money(amt)}.</span>`;
  else if (!one && Math.abs(diff) > 0.05) t += ` <span style="color:#b45309">The rows add up to ${money(planned)}, not ${money(amt)} – the row amounts are kept.</span>`;
  if (d && serial(d) <= BANKTO) t += `<br><span class="st">That date is covered by the bank statement, so the Cash Flow shows the bank figure for it.</span>`;
  return t;
}
async function snapR1C1(ctx, sheet, addr) {     // row-relative copy, so it can go back to whichever row the entry sorted to
  const r = ctx.workbook.worksheets.getItem(sheet).getRange(addr); r.load("formulas,formulasR1C1,numberFormat"); await ctx.sync();
  return {sheet, addr, formulas: r.formulas, r1c1: r.formulasR1C1, formats: r.numberFormat};
}
async function addCFMove() {
  const d = $("date").value ? new Date($("date").value + "T00:00:00") : null, amt = +$("amount").value || 0, rows = CUR.picks;
  if (!d) return msg("Type the date.", "warn");
  if (!rows.length) return msg("Tick the planned row(s), or choose New payment / receipt.", "warn");
  const promise = d > todayD() || CUR.promise, one = rows.length === 1, keep = one && $("keep").checked && amt < rows[0].amt - 0.05;
  await Excel.run(async ctx => {
    const writes = [], cf = [];          // cf: where each row went, so Undo still finds it after the sheet is re-sorted
    for (const r of rows) {
      const snap = await snapR1C1(ctx, r.sheet, `A${r.row}:L${r.row}`); writes.push(snap);
      const sh = ctx.workbook.worksheets.getItem(r.sheet);
      const moved = serial(d) !== r.date ? ` · moved from ${fmt(fromSerial(r.date))}` : "";
      cf.push({snap, sig: {date: serial(d), payee: r.payee, key: r.key, det: moved ? (r.det + moved + (promise ? " (promised)" : "")).trim() : r.det,
                           amt: one && amt > 0 && Math.abs(amt - r.amt) > 0.05 ? amt : r.amt}});
      sh.getRange(`A${r.row}`).values = [[serial(d)]]; sh.getRange(`A${r.row}`).numberFormat = [["dd-mmm-yy"]];
      if (moved) sh.getRange(`E${r.row}`).values = [[(r.det + moved + (promise ? " (promised)" : "")).trim()]];
      if (!promise) sh.getRange(`K${r.row}`).values = [["✔"]];
      if (!promise && r.mode === "Not expected") sh.getRange(`G${r.row}`).values = [["Bank Transfer"]];   // it came after all: back into the Cash Flow
      if (one && amt > 0 && Math.abs(amt - r.amt) > 0.05) sh.getRange(`F${r.row}`).values = [[amt]];
    }
    let balRow = null;
    if (keep) {
      const r = rows[0];
      balRow = await firstEmpty(ctx, r.sheet, 5, r.sheet === "Receipts" ? 2000 : 1996, ["A", "F"]);
      if (balRow) {
        const snap = await snapR1C1(ctx, r.sheet, `A${balRow}:L${balRow}`); writes.push(snap);
        cf.push({snap, sig: {date: r.date, payee: r.payee, key: r.key, det: `${r.det} – balance after ${money(amt)} paid ${fmt(d)}`, amt: Math.round((r.amt - amt) * 100) / 100}});
        const sh = ctx.workbook.worksheets.getItem(r.sheet);
        sh.getRange(`A${balRow}:G${balRow}`).values = [[r.date, r.ent, r.cat, r.payee, `${r.det} – balance after ${money(amt)} paid ${fmt(d)}`, Math.round((r.amt - amt) * 100) / 100, null]];
        const g = ctx.workbook.worksheets.getItem(r.sheet).getRange(`G${r.row}`); g.load("values"); await ctx.sync();
        sh.getRange(`G${balRow}`).values = g.values; sh.getRange(`A${balRow}`).numberFormat = [["dd-mmm-yy"]];
        sh.getRange(`L${balRow}`).values = [[r.key]];
      }
    }
    await ctx.sync();
    const what = `${rows[0].payee || rows[0].cat}: ${rows.length} row(s) → ${fmt(d)}${promise ? " (expected)" : " ✔"}` + (balRow ? `, balance ${money(rows[0].amt - amt)} kept` : "");
    UNDO.push({label: what, writes, cf}); logLine(CUR.text, `${rows[0].sheet} row(s) ${rows.map(r => r.row).join(", ")}${balRow ? " + balance row " + balRow : ""} – ${what}`);
    msg(`Done – ${what}. The Cash Flow has moved with it.`, "ok");
  });
  await loadRows();
  $("undo").disabled = !UNDO.length; show("preview", false); $("say").value = "";
}

/* ---------- Today: other payments & receipts due today (and anything overdue) ---------- */
const TODAY_SHEETS = [["Receipts", 2000, "In"], ["Payments", 1996, "Out"], ["Personal Payments", 1996, "Personal"]];
let TODAY_ITEMS = [];
const todaySerial = () => serial(todayD());
async function loadToday() {
  const t = todaySerial(); TODAY_ITEMS = [];
  await Excel.run(async ctx => {
    const rs = [];
    for (const [s, last] of TODAY_SHEETS) {
      const w = ctx.workbook.worksheets.getItemOrNullObject(s); await ctx.sync();
      if (w.isNullObject) { rs.push(null); continue; }
      const r = w.getRange(`A5:O${last}`); r.load("values"); rs.push(r);
    }
    await ctx.sync();
    TODAY_SHEETS.forEach(([s, last, kind], k) => { if (rs[k]) rs[k].values.forEach((v, i) => {
      const a = v[0]; if (typeof a !== "number" || !(+v[5] > 0)) return;
      if (String(v[10]).trim() !== "" || String(v[14]) === "In bank") return;     // done / already in the bank
      if (kind === "Personal" ? a !== t : a > t) return;                         // personal bills: today only
      TODAY_ITEMS.push({sheet: s, row: 5 + i, kind, date: a, cat: String(v[2] || ""), payee: String(v[3] || ""), det: String(v[4] || ""), amt: +v[5], key: String(v[11] || "")});
    }); });
  });
  TODAY_ITEMS.sort((x, y) => x.date - y.date || x.kind.localeCompare(y.kind));
  renderToday();
}
function renderToday() {
  const t = todaySerial(), box = $("todayList");
  if (!TODAY_ITEMS.length) { box.innerHTML = `<div class="st">Nothing due today${""} – all clear.</div>`; return; }
  box.innerHTML = TODAY_ITEMS.map((it, i) => {
    const tag = it.kind === "In" ? '<span style="color:#15803d">in</span>' : it.kind === "Out" ? '<span style="color:#b91c1c">out</span>' : '<span style="color:#7c3aed">personal</span>';
    const late = it.date < t ? ` <span style="color:#b45309">· due ${fmt(fromSerial(it.date))}</span>` : "";
    return `<div class="tItem" data-i="${i}"><div><b>${(it.payee || it.cat).replace(/</g, "&lt;")}</b> · ${money(it.amt)} ${tag}${late}</div>
      <div class="st" style="margin:1px 0 3px">${(it.cat + (it.det ? " – " + it.det : "")).replace(/</g, "&lt;").slice(0, 90)}</div>
      <div class="tBtns"><button class="ghost small" data-a="today">Done today</button><button class="ghost small" data-a="yest">Done yesterday</button><button class="ghost small" data-a="tom">Tomorrow</button><span class="tPlus">+<input type="number" min="1" max="365" value="2"><button class="ghost small" data-a="plus">days</button></span></div></div>`;
  }).join("");
  box.querySelectorAll(".tItem").forEach(div => div.querySelectorAll("button").forEach(b => b.onclick = () => {
    const it = TODAY_ITEMS[+div.dataset.i], n = Math.max(1, Math.round(+div.querySelector("input").value || 1));
    div.querySelectorAll("button").forEach(x => x.disabled = true);
    applyToday(it, b.dataset.a, n).catch(e => { $("todayOut").innerHTML = `<span style="color:#b91c1c">${e.message}</span>`; loadToday().catch(() => {}); });
  }));
}
async function applyToday(it, act, n) {
  const t = todaySerial();
  const nd = act === "today" ? t : act === "yest" ? t - 1 : act === "tom" ? t + 1 : t + n;
  const done = act === "today" || act === "yest";
  let label = "";
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItem(it.sheet), last = it.sheet === "Receipts" ? 2000 : 1996;
    const rg = ws.getRange(`A5:L${last}`); rg.load("values"); await ctx.sync();
    const i = rg.values.findIndex(v => v[0] === it.date && String(v[3] || "") === it.payee && Math.abs((+v[5] || 0) - it.amt) < 0.005 && String(v[11] || "") === it.key && String(v[10]).trim() === "");
    if (i < 0) throw new Error("That row has changed on the sheet – the list is refreshed, try again.");
    const r = 5 + i;
    const snap = await snapR1C1(ctx, it.sheet, `A${r}:L${r}`);
    const note = done ? ` · done ${fmt(fromSerial(nd))}` + (nd !== it.date ? ` (due ${fmt(fromSerial(it.date))})` : "") : ` · moved from ${fmt(fromSerial(it.date))}`;
    const det = (it.det + note).trim();
    ws.getRange(`A${r}`).values = [[nd]]; ws.getRange(`A${r}`).numberFormat = [["dd-mmm-yy"]];
    ws.getRange(`E${r}`).values = [[det]];
    if (done) ws.getRange(`K${r}`).values = [["✔"]];
    await ctx.sync();
    label = `${it.payee || it.cat} ${money(it.amt)}: ${done ? "done " : "moved to "}${fmt(fromSerial(nd))}`;
    UNDO.push({label, writes: [snap], cf: [{snap, sig: {date: nd, payee: it.payee, key: it.key, det, amt: it.amt}}]});
    logLine(label, `${it.sheet} row ${r}`);
  });
  $("undo").disabled = !UNDO.length;
  $("todayOut").innerHTML = label + ". Undo last takes it back.";
  await loadToday();
}
function todayCard() {
  if ($("todayBox")) return;
  const c = document.createElement("section"); c.className = "card"; c.id = "todayBox";
  c.innerHTML = `<div class="row between"><div class="cardTitle">Today – payments &amp; receipts</div><button id="todayRef" class="ghost small" title="Refresh">↻</button></div>
    <div class="st" style="font-size:12px">Due today, plus anything overdue. Financing Schedule items are not listed here.</div>
    <div id="todayList" style="margin-top:6px;font-size:12px">Loading…</div><div id="todayOut" style="margin-top:6px;font-size:12px"></div>`;
  const st = document.createElement("style");
  st.textContent = `#todayBox .tItem{border-top:1px solid #e5e7eb;padding:6px 0}#todayBox .tItem:first-child{border-top:0}#todayBox .tBtns{display:flex;flex-wrap:wrap;gap:4px;align-items:center}#todayBox .tPlus{display:inline-flex;gap:2px;align-items:center}#todayBox .tPlus input{width:42px;padding:2px;font-size:12px}`;
  document.head.appendChild(st);
  const h = document.querySelector("header"); h.parentNode.insertBefore(c, h.nextSibling);
  $("todayRef").onclick = () => loadToday().catch(e => { $("todayList").textContent = e.message; });
  loadToday().catch(e => { $("todayList").textContent = e.message; });
}


/* ---------- hook into the main pane (taskpane.js) ---------- */
(function () {
  const _open = openPreview, _render = renderEmis, _explain = explain, _addCF = addCF;
  const isMove = () => MODE === "CF" && $("action").value === "move";
  openPreview = function (prop) {
    if (MODE !== "CF" || prop._cf) return _open(prop);
    (async () => {
      try { await loadRows(); } catch (e) { ROWS = []; }
      const p = proposeCF(prop.text); p._cf = true; _open(p);
      if (p.action !== "move") return;
      $("action").innerHTML = `<option value="move" selected>${p.promise ? "Promised" : "Paid / received"} – move the planned row</option><option value="qe">New payment / receipt (form)</option>`;
      $("amount").value = p.amount != null ? p.amount : ""; $("keep").checked = !!p.keepBal;
      show("fAmt", true); show("fCat", false); renderEmis(); explain();
    })().catch(e => msg(e.message, "err"));
  };
  renderEmis = function () { if (isMove()) return renderMoves(); show("fKeep", false); return _render(); };
  explain = function () { if (isMove()) { $("explain").innerHTML = explainMove(); return; } return _explain(); };
  addCF = function () { return isMove() ? addCFMove() : _addCF(); };
  // Undo for moved rows: find each row by its contents (Payments / Receipts re-sort themselves by date)
  const _undo = undoLast;
  undoLast = async function () {
    const u = UNDO[UNDO.length - 1];
    if (!u || !u.cf) return _undo();
    await Excel.run(async ctx => {
      const bySheet = {};
      for (const c of u.cf) {
        const sh = c.snap.sheet;
        if (!bySheet[sh]) { const rg = ctx.workbook.worksheets.getItem(sh).getRange(`A5:L${sh === "Receipts" ? 2000 : 1996}`); rg.load("values"); await ctx.sync(); bySheet[sh] = {vals: rg.values, used: new Set()}; }
        const B = bySheet[sh], g = c.sig;
        const i = B.vals.findIndex((v, k) => !B.used.has(k) && v[0] === g.date && String(v[3]) === g.payee && String(v[11]) === g.key && String(v[4]) === g.det && Math.abs((+v[5] || 0) - g.amt) < 0.005);
        if (i < 0) throw new Error(`Could not find the ${g.payee || "moved"} row any more – it was changed by hand. Fix it on ${sh}.`);
        B.used.add(i);
        const rg = ctx.workbook.worksheets.getItem(sh).getRange(`A${5 + i}:L${5 + i}`); rg.formulasR1C1 = c.snap.r1c1; rg.numberFormat = c.snap.formats;
      }
      await ctx.sync();
    });
    UNDO.pop(); const li = $("log").firstChild; if (li) li.remove();
    $("undo").disabled = !UNDO.length; msg("Undone: " + u.label, "ok");
    try { await loadRows(); } catch (e) {}
    try { if ($("todayBox")) await loadToday(); } catch (e) {}
  };
  $("action").addEventListener("change", () => { if (MODE === "CF") { show("fAmt", isMove()); show("fCat", !isMove()); renderEmis(); explain(); } });
  $("keep").addEventListener("change", () => explain());
  const whenCF = tries => {
    if (MODE === "CF") {
    if (MODE === "CF") { todayCard(); $("mode").textContent = "Fincure Cash Flow";
      $("say").placeholder = "e.g. Abhifit paid this month's fee today · RF will pay on 20th · paid DEWA 1,240 · visa renewal 3,400 tomorrow"; }
  } else if (!MODE && tries < 40) setTimeout(() => whenCF(tries + 1), 500);
  };
  if (typeof Office !== "undefined") Office.onReady(() => setTimeout(() => whenCF(0), 800));
})();
