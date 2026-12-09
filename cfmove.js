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
    const k = ctx.workbook.worksheets.getItem("Lists").getRange("Z5:AA154"), b = ctx.workbook.names.getItem("BankTo").getRange();
    [p, r, k, b].forEach(x => x.load("values")); await ctx.sync();
    BANKTO = +b.values[0][0] || 0;
    KW = k.values.filter(v => v[0] && v[1] && !String(v[1]).startsWith("(")).map(v => [String(v[0]).toLowerCase().trim(), String(v[1])]);
    ROWS = [];
    for (const [sheet, rg] of [["Payments", p], ["Receipts", r]]) rg.values.forEach((v, i) => {
      if (typeof v[0] !== "number" || !(+v[5] > 0) || !v[6] || String(v[10]).trim()) return;   // needs date, amount, mode; not Done
      ROWS.push({sheet, row: 5 + i, date: v[0], ent: v[1], cat: String(v[2] || ""), payee: String(v[3] || ""), det: String(v[4] || ""), amt: +v[5], key: String(v[11] || "")});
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
    if (want && pool.some(r => r.sheet === want)) pool = pool.filter(r => r.sheet === want);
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
    : "<i>No open planned row matches – use Quick Entry.</i>";
  box.querySelectorAll("input").forEach(cb => cb.addEventListener("change", () => {
    CUR.picks = CUR.cands.filter(r => box.querySelector(`input[data-k="${r.sheet + r.row}"]`).checked);
    $("amount").value = CUR.picks.reduce((s, r) => s + r.amt, 0) || ""; explain();
  }));
}
function explainMove() {
  const d = $("date").value ? new Date($("date").value + "T00:00:00") : null, amt = +$("amount").value || 0, rows = CUR.picks;
  if (!rows.length) return "Tick the planned row(s), or choose Quick Entry.";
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
async function addCFMove() {
  const d = $("date").value ? new Date($("date").value + "T00:00:00") : null, amt = +$("amount").value || 0, rows = CUR.picks;
  if (!d) return msg("Type the date.", "warn");
  if (!rows.length) return msg("Tick the planned row(s), or choose Quick Entry.", "warn");
  const promise = d > todayD() || CUR.promise, one = rows.length === 1, keep = one && $("keep").checked && amt < rows[0].amt - 0.05;
  await Excel.run(async ctx => {
    const writes = [];
    for (const r of rows) {
      writes.push(await snapshot(ctx, r.sheet, `A${r.row}:L${r.row}`));
      const sh = ctx.workbook.worksheets.getItem(r.sheet);
      const moved = serial(d) !== r.date ? ` · moved from ${fmt(fromSerial(r.date))}` : "";
      sh.getRange(`A${r.row}`).values = [[serial(d)]]; sh.getRange(`A${r.row}`).numberFormat = [["dd-mmm-yy"]];
      if (moved) sh.getRange(`E${r.row}`).values = [[(r.det + moved + (promise ? " (promised)" : "")).trim()]];
      if (!promise) sh.getRange(`K${r.row}`).values = [["✔"]];
      if (one && amt > 0 && Math.abs(amt - r.amt) > 0.05) sh.getRange(`F${r.row}`).values = [[amt]];
    }
    let balRow = null;
    if (keep) {
      const r = rows[0];
      balRow = await firstEmpty(ctx, r.sheet, 5, r.sheet === "Payments" ? 1996 : 2000, ["A", "F"]);
      if (balRow) {
        writes.push(await snapshot(ctx, r.sheet, `A${balRow}:L${balRow}`));
        const sh = ctx.workbook.worksheets.getItem(r.sheet);
        sh.getRange(`A${balRow}:G${balRow}`).values = [[r.date, r.ent, r.cat, r.payee, `${r.det} – balance after ${money(amt)} paid ${fmt(d)}`, Math.round((r.amt - amt) * 100) / 100, null]];
        const g = ctx.workbook.worksheets.getItem(r.sheet).getRange(`G${r.row}`); g.load("values"); await ctx.sync();
        sh.getRange(`G${balRow}`).values = g.values; sh.getRange(`A${balRow}`).numberFormat = [["dd-mmm-yy"]];
        sh.getRange(`L${balRow}`).values = [[r.key]];
      }
    }
    await ctx.sync();
    const what = `${rows[0].payee || rows[0].cat}: ${rows.length} row(s) → ${fmt(d)}${promise ? " (expected)" : " ✔"}` + (balRow ? `, balance ${money(rows[0].amt - amt)} kept` : "");
    UNDO.push({label: what, writes}); logLine(CUR.text, `${rows[0].sheet} row(s) ${rows.map(r => r.row).join(", ")}${balRow ? " + balance row " + balRow : ""} – ${what}`);
    msg(`Done – ${what}. The Cash Flow has moved with it.`, "ok");
  });
  await loadRows();
  $("undo").disabled = !UNDO.length; show("preview", false); $("say").value = "";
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
      $("action").innerHTML = `<option value="move" selected>${p.promise ? "Promised" : "Paid / received"} – move the planned row</option><option value="qe">New line → Quick Entry</option>`;
      $("amount").value = p.amount != null ? p.amount : ""; $("keep").checked = !!p.keepBal;
      show("fAmt", true); show("fCat", false); renderEmis(); explain();
    })().catch(e => msg(e.message, "err"));
  };
  renderEmis = function () { if (isMove()) return renderMoves(); show("fKeep", false); return _render(); };
  explain = function () { if (isMove()) { $("explain").innerHTML = explainMove(); return; } return _explain(); };
  addCF = function () { return isMove() ? addCFMove() : _addCF(); };
  $("action").addEventListener("change", () => { if (MODE === "CF") { show("fAmt", isMove()); show("fCat", !isMove()); renderEmis(); explain(); } });
  $("keep").addEventListener("change", () => explain());
  if (typeof Office !== "undefined") Office.onReady(() => setTimeout(() => {
    if (MODE === "CF") { $("mode").textContent = "Fincure Cash Flow · planned rows move, new items go to Quick Entry";
      $("say").placeholder = "e.g. Abhifit paid this month's fee today · RF will pay on 20th · paid DEWA 1,240 · visa renewal 3,400 tomorrow"; }
  }, 1500));
})();
