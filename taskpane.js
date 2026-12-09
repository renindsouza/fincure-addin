/* Fincure Assistant – Excel task pane (no macros).
   Financing Schedule: on-time whole EMIs -> Repay Tracker Paid = Yes; everything else -> Collections.
   Cash Flow file: the line goes onto the Quick Entry sheet. */
"use strict";
let MODE = null;               // "FS" | "CF"
let CLIENTS = [];              // [{name, key, words}]
let EMIS = [];                 // [{row, txn, client, amt, part, due, paid, bal, no}]
let CATS = [];                 // cash flow categories
let CUR = null;                // current parsed proposal
const UNDO = [];               // [{label, writes:[{sheet, addr, formulas, formats}]}]
const $ = id => document.getElementById(id);

const MONTHS = {jan:1,january:1,feb:2,february:2,mar:3,march:3,apr:4,april:4,may:5,jun:6,june:6,jul:7,july:7,aug:8,august:8,sep:9,sept:9,september:9,oct:10,october:10,nov:11,november:11,dec:12,december:12};
const STOP = new Set(["al","the","and","llc","l.l.c","fzc","fze","fz","co","co.","company","trading","general","services","service","spc","s.p.c","l.l.c-fz","llc-fz","est","group","international","industries","industry","restaurant","rest","technologies","goods","wholesalers","for","of","&","-"]);
const PROMISE = /\b(will|promise|promised|promising|expect|expected|expecting|going to|next|plans? to)\b/;
const ROUND = /\bround\s*-?\s*off\b/;
const FORCE_COLL = /\b(part|partial|lump|lumpsum|lump-sum|collections?|advance)\b/;

/* ---------- dates ---------- */
function todayD() { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function serial(d) { return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000); }
function fromSerial(n) { const t = new Date(Date.UTC(1899, 11, 30) + n * 86400000); return new Date(t.getUTCFullYear(), t.getUTCMonth(), t.getUTCDate()); }
function iso(d) { return d ? `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}` : ""; }
function fmt(d) { return d ? d.toLocaleDateString("en-GB", {day:"2-digit", month:"short", year:"2-digit"}).replace(/ /g,"-") : ""; }
function money(n) { return Number(n || 0).toLocaleString("en-US", {minimumFractionDigits:2, maximumFractionDigits:2}); }
function nearYear(m, d) {            // pick the year that puts the date closest to today
  const t = todayD(); let best = null;
  for (const y of [t.getFullYear()-1, t.getFullYear(), t.getFullYear()+1]) {
    const c = new Date(y, m-1, d); if (c.getMonth() !== m-1) continue;
    if (!best || Math.abs(c - t) < Math.abs(best - t)) best = c;
  }
  return best;
}

/* ---------- text parsing ---------- */
function tokenize(text) {
  let s = (" " + text.toLowerCase() + " ")
    .replace(/(\d),(?=\d{3}\b)/g, "$1")
    .replace(/\b(aed|dhs|dirhams?)\s*/g, " ")
    .replace(/[;:()!?]/g, " ").replace(/,\s*/g, " ").replace(/\.\s+/g, " ").replace(/\.$/, " ");
  return s.split(/\s+/).filter(Boolean);
}
function parseText(text) {
  const t = tokenize(text);
  const out = {amounts: [], date: null, rel: 0};
  const isNum = w => /^\d+(\.\d+)?k?$/.test(w);
  const numVal = w => w.endsWith("k") ? parseFloat(w) * 1000 : parseFloat(w);
  const used = new Set();
  // dd-mm(-yy) or dd/mm(/yy) or dd-mon(-yy)
  t.forEach((w, i) => {
    const m = w.match(/^(\d{1,2})[-\/]([a-z]{3,9}|\d{1,2})(?:[-\/](\d{2,4}))?$/);
    if (m && !out.date) {
      const d = +m[1]; const mo = /\d/.test(m[2]) ? +m[2] : MONTHS[m[2]];
      if (mo && d >= 1 && d <= 31) {
        let y = m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : null;
        out.date = y ? new Date(y, mo-1, d) : nearYear(mo, d); used.add(i);
      }
    }
  });
  // "15 dec", "dec 15", "15th dec", "on the 15th", optional year
  t.forEach((w, i) => {
    if (out.date) return;
    const ord = w.match(/^(\d{1,2})(st|nd|rd|th)$/);
    const n = ord ? +ord[1] : (/^\d{1,2}$/.test(w) ? +w : null);
    if (n === null || n < 1 || n > 31) return;
    const next = t[i+1], prev = t[i-1];
    let mo = MONTHS[next] || MONTHS[prev] || null;
    if (!mo && !ord && !["on","by","the"].includes(prev)) return;
    let yIdx = MONTHS[next] ? i+2 : i+1; let y = /^20\d\d$/.test(t[yIdx] || "") ? +t[yIdx] : null;
    if (!mo) { const td = todayD(); mo = td.getMonth()+1; y = y || td.getFullYear(); }
    out.date = y ? new Date(y, mo-1, n) : nearYear(mo, n);
    used.add(i); if (MONTHS[next]) used.add(i+1); if (MONTHS[prev]) used.add(i-1); if (y && t[yIdx] === String(y)) used.add(yIdx);
  });
  const lt = text.toLowerCase();
  if (/\byesterday\b/.test(lt)) out.rel = -1;
  else if (/\bday after tomorrow\b/.test(lt)) out.rel = 2;
  else if (/\btomorrow\b/.test(lt)) out.rel = 1;
  else if (/\bnext week\b/.test(lt)) out.rel = 7;
  else if (/\bin (\d{1,2}) days?\b/.test(lt)) out.rel = +lt.match(/\bin (\d{1,2}) days?\b/)[1];
  if (!out.date) { const d = todayD(); d.setDate(d.getDate() + out.rel); out.date = d; }
  t.forEach((w, i) => { if (!used.has(i) && isNum(w)) { const v = numVal(w); if (v > 0) out.amounts.push(v); } });
  // deal hint like SP008 / AAR 4 / full id
  const dm = text.match(/\b(sp|aar)\s*-?\s*0*(\d{1,3})\b/i);
  if (dm) out.deal = (dm[1].toUpperCase() + String(+dm[2]).padStart(3, "0"));
  const full = text.match(/FIN\/\d{4}\/[\w\-\/]+/i); if (full) out.dealFull = full[0].toUpperCase();
  // the amount list should not contain the deal number
  if (dm) out.amounts = out.amounts.filter(a => a !== +dm[2]);
  return out;
}
function normKey(s) { return s.toLowerCase().replace(/[^a-z0-9]/g, ""); }
function clientWords(name) {
  return name.toLowerCase().replace(/[.,]/g, " ").split(/\s+/).filter(w => w.length >= 4 && !STOP.has(w));
}
function matchClient(text) {
  const nIn = normKey(text); const words = new Set(text.toLowerCase().replace(/[^a-z0-9 ]/g, " ").split(/\s+/));
  let best = [], bestScore = 0;
  for (const c of CLIENTS) {
    let score = 0;
    for (let L = Math.min(c.key.length, 24); L >= 4; L--) { if (nIn.includes(c.key.slice(0, L))) { score = L; break; } }
    for (const w of c.words) if (words.has(w) || nIn.includes(w)) score = Math.max(score, w.length);
    if (score > bestScore) { bestScore = score; best = [c]; } else if (score === bestScore && score > 0) best.push(c);
  }
  return bestScore >= 4 ? best : [];
}
function subsetSum(items, target) {          // items: [{amt}], small n
  const n = Math.min(items.length, 14); let found = null;
  for (let mask = 1; mask < (1 << n) && !found; mask++) {
    let s = 0; const pick = [];
    for (let i = 0; i < n; i++) if (mask & (1 << i)) { s += items[i].amt; pick.push(items[i]); }
    if (Math.abs(s - target) < 0.05) found = pick;
  }
  return found;
}

/* ---------- workbook ---------- */
async function detectMode() {
  return Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets; ws.load("items/name"); await ctx.sync();
    const names = ws.items.map(w => w.name);
    if (names.includes("Collections") && names.includes("Repay Tracker")) return "FS";
    if (names.includes("Quick Entry") && names.includes("Cash Flow")) return "CF";
    return null;
  });
}
async function loadFS() {
  await Excel.run(async ctx => {
    const tr = ctx.workbook.worksheets.getItem("Repay Tracker");
    const used = tr.getUsedRange(true); used.load("rowCount"); await ctx.sync();
    const last = Math.min(Math.max(used.rowCount, 2), 5000);
    const cols = {B:null, F:null, G:null, H:null, J:null, O:null, Y:null, Z:null};
    for (const k of Object.keys(cols)) { cols[k] = tr.getRange(`${k}2:${k}${last}`); cols[k].load("values"); }
    const fs = ctx.workbook.worksheets.getItem("Financing Schedule").getRange("B2:B1000"); fs.load("values");
    await ctx.sync();
    EMIS = [];
    for (let i = 0; i < last - 1; i++) {
      const txn = String(cols.B.values[i][0] || "").trim(); if (!txn) continue;
      EMIS.push({row: i + 2, txn, client: String(cols.Y.values[i][0] || "").trim(), amt: +cols.F.values[i][0] || 0,
        part: +cols.G.values[i][0] || 0, due: typeof cols.H.values[i][0] === "number" ? fromSerial(cols.H.values[i][0]) : null,
        paid: String(cols.J.values[i][0]).trim().toLowerCase() === "yes", bal: +cols.Z.values[i][0] || 0, no: String(cols.O.values[i][0] || "")});
    }
    const byKey = new Map();
    EMIS.forEach(e => { if (e.client) byKey.set(e.client.toLowerCase(), e.client); });        // names used on the tracker win
    fs.values.forEach(r => { const n = String(r[0] || "").trim(); if (n && !byKey.has(n.toLowerCase())) byKey.set(n.toLowerCase(), n); });
    CLIENTS = [...byKey.values()].sort().map(n => ({name: n, key: normKey(n.replace(/\b(l\.?l\.?c|fzc|fze|co\.?)\b/ig, "")), words: clientWords(n)}));
  });
}
async function loadCF() {
  await Excel.run(async ctx => {
    const r = ctx.workbook.worksheets.getItem("Lists").getRange("A5:A64"); r.load("values"); await ctx.sync();
    CATS = r.values.map(v => String(v[0] || "").trim()).filter(Boolean);
  });
}
async function firstEmpty(ctx, sheet, from, to, cols) {
  const r = ctx.workbook.worksheets.getItem(sheet).getRange(`${cols[0]}${from}:${cols[1]}${to}`); r.load("values"); await ctx.sync();
  for (let i = 0; i < r.values.length; i++) if (r.values[i].every(v => v === "" || v === null)) return from + i;
  return null;
}

/* ---------- proposal ---------- */
function openEmis(client, dealTxn) {
  const k = (client || "").toLowerCase();
  return EMIS.filter(e => e.client.toLowerCase() === k && !e.paid && e.bal > 0.005 && (!dealTxn || e.txn === dealTxn))
             .sort((a, b) => (a.due || 0) - (b.due || 0));
}
function dealsOf(client) {
  const m = new Map();
  const k = (client || "").toLowerCase();
  EMIS.filter(e => e.client.toLowerCase() === k && !e.paid && e.bal > 0.005).forEach(e => m.set(e.txn, (m.get(e.txn) || 0) + e.bal));
  return [...m.entries()].sort((a, b) => a[0].localeCompare(b[0]));
}
function proposeFS(text) {
  const p = parseText(text); const lo = text.toLowerCase();
  const cands = matchClient(text);
  const prop = {text, client: cands[0] ? cands[0].name : "", ambiguous: cands.length > 1, date: p.date,
                amount: p.amounts.length ? Math.max(...p.amounts) : null, amounts: p.amounts, deal: "", emis: []};
  if (prop.client) {
    const ds = dealsOf(prop.client).map(d => d[0]);
    if (p.dealFull) prop.deal = ds.find(d => d.toUpperCase() === p.dealFull) || "";
    if (!prop.deal && p.deal) prop.deal = ds.find(d => d.toUpperCase().endsWith(p.deal)) || "";
  }
  if (ROUND.test(lo)) prop.action = "round";
  else if (PROMISE.test(lo) || p.date > todayD()) prop.action = "promise";
  else prop.action = "received";
  if (prop.action === "received" && prop.client && !FORCE_COLL.test(lo)) {
    const pay = prop.date; const lowW = new Date(pay); lowW.setDate(lowW.getDate() - 2);
    const highW = new Date(pay); highW.setDate(highW.getDate() + 31);
    const pool = openEmis(prop.client, prop.deal).filter(e => e.part < 0.005 && e.due && e.due >= lowW && e.due <= highW);
    let pick = null;
    if (prop.amount) pick = subsetSum(pool, prop.amount);
    else if (prop.deal && pool.length) pick = [pool[0]];
    if (pick && pick.length) { prop.action = "emi"; prop.emis = pick; if (!prop.amount) prop.amount = pick.reduce((s, e) => s + e.amt, 0); }
  }
  return prop;
}

/* ---------- UI ---------- */
function show(id, on) { $(id).classList.toggle("hidden", !on); }
function msg(text, kind) { const m = $("msg"); m.className = "msg " + (kind || "ok"); m.innerHTML = text; show("msg", !!text); }
function fillClientSelect(sel) {
  $("client").innerHTML = '<option value="">– pick the client –</option>' + CLIENTS.map(c => `<option${c.name === sel ? " selected" : ""}>${c.name}</option>`).join("");
}
function fillDealSelect(client, sel) {
  const ds = client ? dealsOf(client) : [];
  $("deal").innerHTML = '<option value="">Any – oldest unpaid EMIs first</option>' +
    ds.map(([t, b]) => `<option value="${t}"${t === sel ? " selected" : ""}>${t} (due ${money(b)})</option>`).join("");
}
function renderEmis() {
  const box = $("emiList");
  if (MODE !== "FS" || $("action").value !== "emi") { box.innerHTML = ""; return; }
  const client = $("client").value; const deal = $("deal").value;
  const pool = openEmis(client, deal).slice(0, 25);
  const chosen = new Set((CUR.emis || []).map(e => e.row));
  box.innerHTML = pool.length ? "<div><b>Tick the EMI(s) this pays:</b></div>" + pool.map(e =>
    `<label><input type="checkbox" data-row="${e.row}"${chosen.has(e.row) ? " checked" : ""}> ${e.no || e.txn} · due ${fmt(e.due)} · ${money(e.amt)}${e.part > 0 ? " (part paid " + money(e.part) + ")" : ""}</label>`).join("")
    : "<i>No unpaid EMIs for this client.</i>";
  box.querySelectorAll("input").forEach(cb => cb.addEventListener("change", explain));
}
function explain() {
  const a = $("action").value; const amt = +$("amount").value || 0; const d = $("date").value;
  let t = "";
  if (MODE === "CF") t = "Goes onto the <b>Quick Entry</b> sheet. After Add, the sheet's reading (category, amount, date, status) shows below.";
  else if (a === "emi") {
    const rows = [...$("emiList").querySelectorAll("input:checked")].map(cb => +cb.dataset.row);
    const sum = EMIS.filter(e => rows.includes(e.row)).reduce((s, e) => s + e.amt, 0);
    t = `Repay Tracker: mark <b>${rows.length}</b> EMI(s) <b>Paid = Yes</b>, receipt date ${d}. Total ${money(sum)}` +
        (amt && Math.abs(sum - amt) > 0.05 ? ` <span style="color:#b45309">– does not equal the amount ${money(amt)}; use Collections instead</span>` : "");
  } else if (a === "received") t = "Collections: <b>received</b> – it is set against the oldest unpaid EMIs" + ($("deal").value ? " of this deal" : " of this client") + " and the late-pay note appears on the Repay Tracker.";
  else if (a === "promise") t = "Collections: <b>promise</b> – shows in the cash flow as expected money on that date.";
  else if (a === "round") t = "Collections: <b>round off</b> (not cash) – clears that small balance.";
  $("explain").innerHTML = t;
}
function openPreview(prop) {
  CUR = prop;
  const acts = MODE === "FS"
    ? [["emi", "EMI(s) paid on time → Repay Tracker"], ["received", "Received late / part / lump → Collections"], ["promise", "Promised → Collections"], ["round", "Round off → Collections"]]
    : [["qe", "Cash flow line → Quick Entry"]];
  $("action").innerHTML = acts.map(([v, l]) => `<option value="${v}"${v === prop.action ? " selected" : ""}>${l}</option>`).join("");
  show("fClient", MODE === "FS"); show("fDeal", MODE === "FS"); show("fCat", MODE === "CF"); show("fAmt", MODE === "FS");
  if (MODE === "FS") { fillClientSelect(prop.client); fillDealSelect(prop.client, prop.deal); }
  else $("cat").innerHTML = '<option value="">Auto (from the words)</option>' + CATS.map(c => `<option>${c}</option>`).join("");
  $("date").value = iso(prop.date); $("amount").value = prop.amount != null ? prop.amount : "";
  renderEmis(); explain(); show("preview", true);
  const warn = [];
  if (MODE === "FS" && !prop.client) warn.push("I couldn't tell which client – pick one.");
  if (MODE === "FS" && prop.ambiguous) warn.push("More than one client matched – check the client.");
  if (MODE === "FS" && prop.amounts && prop.amounts.length > 1) warn.push("More than one number – check the amount.");
  msg(warn.join("<br>"), warn.length ? "warn" : "ok"); if (!warn.length) show("msg", false);
}

/* ---------- write ---------- */
async function doAdd() {
  const btn = $("add"); btn.disabled = true;
  try {
    if (MODE === "CF") await addCF(); else await addFS();
  } catch (e) { msg("Could not write: " + (e.message || e), "err"); }
  btn.disabled = false;
}
async function snapshot(ctx, sheet, addr) {
  const r = ctx.workbook.worksheets.getItem(sheet).getRange(addr); r.load("formulas,numberFormat"); await ctx.sync();
  return {sheet, addr, formulas: r.formulas, formats: r.numberFormat};
}
async function addFS() {
  const a = $("action").value, client = $("client").value, deal = $("deal").value;
  const d = $("date").value ? new Date($("date").value + "T00:00:00") : null; const amt = +$("amount").value || 0;
  if (!client) return msg("Pick the client first.", "warn");
  if (!d) return msg("Type the date.", "warn");
  const label = `${client.split(" ").slice(0, 3).join(" ")} – `;
  await Excel.run(async ctx => {
    const writes = [];
    if (a === "emi") {
      const rows = [...$("emiList").querySelectorAll("input:checked")].map(cb => +cb.dataset.row);
      if (!rows.length) { msg("Tick at least one EMI, or choose Collections.", "warn"); return; }
      const sh = ctx.workbook.worksheets.getItem("Repay Tracker");
      for (const r of rows) {
        writes.push(await snapshot(ctx, "Repay Tracker", `I${r}:J${r}`));
        const rg = sh.getRange(`I${r}:J${r}`); rg.values = [[serial(d), "Yes"]]; rg.getCell(0, 0).numberFormat = [["dd-mmm-yy"]];
      }
      await ctx.sync();
      rows.forEach(r => { const e = EMIS.find(x => x.row === r); if (e) e.paid = true; });
      const sum = EMIS.filter(e => rows.includes(e.row)).reduce((s, e) => s + e.amt, 0);
      UNDO.push({label: label + `${rows.length} EMI(s) paid ${money(sum)} on ${fmt(d)}`, writes}); logLine(UNDO[UNDO.length-1].label, "Repay Tracker – Paid = Yes");
      msg(`Done – ${rows.length} EMI(s) marked Paid on the Repay Tracker.`, "ok");
    } else {
      if ((a === "received" || a === "promise" || a === "round") && !amt) { msg("Type the amount.", "warn"); return; }
      const row = await firstEmpty(ctx, "Collections", 2, 2000, ["A", "B"]);
      if (!row) { msg("Collections sheet is full (row 2000).", "err"); return; }
      writes.push(await snapshot(ctx, "Collections", `A${row}:I${row}`));
      const sh = ctx.workbook.worksheets.getItem("Collections");
      const vals = [client, deal, "", "", CUR.text + "  (Fincure pane)", "", "", null, ""];
      if (a === "promise") { vals[2] = serial(d); vals[3] = amt; }
      if (a === "received") { vals[5] = serial(d); vals[6] = amt; }
      if (a === "round") { vals[5] = serial(d); vals[8] = amt; }
      const put = (col, v) => { if (v !== "" && v !== null) sh.getRange(`${col}${row}`).values = [[v]]; };
      put("A", vals[0]); put("B", vals[1]); put("C", vals[2]); put("D", vals[3]); put("E", vals[4]); put("F", vals[5]); put("G", vals[6]); put("I", vals[8]);
      if (vals[2] !== "") sh.getRange(`C${row}`).numberFormat = [["dd-mmm-yy"]];
      if (vals[5] !== "") sh.getRange(`F${row}`).numberFormat = [["dd-mmm-yy"]];
      await ctx.sync();
      const st = sh.getRange(`H${row}`); st.load("values"); await ctx.sync();
      const kind = a === "promise" ? "promised" : a === "round" ? "round off" : "received";
      UNDO.push({label: label + `${kind} ${money(amt)} on ${fmt(d)}`, writes});
      logLine(UNDO[UNDO.length-1].label, `Collections row ${row} – ${st.values[0][0]}`);
      msg(`Added on Collections row ${row}. Status: <b>${st.values[0][0]}</b>`, String(st.values[0][0]).includes("check") ? "warn" : "ok");
    }
  });
  $("undo").disabled = !UNDO.length; show("preview", false); $("say").value = "";
}
async function addCF() {
  const cat = $("cat").value; const d = todayD();
  await Excel.run(async ctx => {
    const row = await firstEmpty(ctx, "Quick Entry", 5, 304, ["A", "B"]);
    if (!row) { msg("Quick Entry is full (row 304) – clear old lines first.", "err"); return; }
    const writes = [await snapshot(ctx, "Quick Entry", `A${row}:C${row}`)];
    const sh = ctx.workbook.worksheets.getItem("Quick Entry");
    sh.getRange(`A${row}`).values = [[serial(d)]]; sh.getRange(`A${row}`).numberFormat = [["dd-mmm-yy"]];
    sh.getRange(`B${row}`).values = [[CUR.text]];
    if (cat) sh.getRange(`C${row}`).values = [[cat]];
    await ctx.sync();
    const res = sh.getRange(`D${row}:I${row}`); res.load("values"); await ctx.sync();
    const [dt, io, c, amt, ent, st] = res.values[0];
    const read = `${io || "?"} · ${c || "no category"} · ${amt ? money(amt) : "no amount"} · ${typeof dt === "number" ? fmt(fromSerial(dt)) : "no date"}`;
    UNDO.push({label: CUR.text, writes}); logLine(CUR.text, `Quick Entry row ${row} – ${read} – ${st}`);
    msg(`Quick Entry row ${row}: ${read}<br>Status: <b>${st}</b>`, st === "OK" ? "ok" : "warn");
  });
  $("undo").disabled = !UNDO.length; show("preview", false); $("say").value = "";
}
async function undoLast() {
  const u = UNDO.pop(); if (!u) return;
  await Excel.run(async ctx => {
    for (const w of u.writes.reverse()) {
      const r = ctx.workbook.worksheets.getItem(w.sheet).getRange(w.addr);
      r.formulas = w.formulas; r.numberFormat = w.formats;
    }
    await ctx.sync();
  });
  if (MODE === "FS") await loadFS();
  const li = $("log").firstChild; if (li) li.remove();
  $("undo").disabled = !UNDO.length; msg("Undone: " + u.label, "ok");
}
function logLine(a, b) { const li = document.createElement("li"); li.innerHTML = `${a}<br><span class="st">${b}</span>`; $("log").prepend(li); }

/* ---------- speech (if the browser supports it) ---------- */
function setupMic() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) { $("mic").style.display = "none"; $("micHint").textContent = "To speak: click in the box and press Windows key + H"; return; }
  const rec = new SR(); rec.lang = "en-GB"; rec.interimResults = false;
  rec.onresult = ev => { $("say").value = ($("say").value + " " + ev.results[0][0].transcript).trim(); };
  rec.onerror = () => { $("micHint").textContent = "Mic not available here – press Windows key + H instead"; };
  $("mic").onclick = () => { try { rec.start(); $("micHint").textContent = "Listening…"; } catch (e) {} };
  rec.onend = () => { $("micHint").textContent = "or press Windows key + H"; };
}

/* ---------- start ---------- */
async function start() {
  MODE = await detectMode();
  if (!MODE) { $("mode").textContent = "Open the Financing Schedule or the Fincure Cash Flow file."; $("read").disabled = true; return; }
  if (MODE === "FS") { await loadFS(); $("mode").textContent = `Financing Schedule · ${CLIENTS.length} clients`; }
  else { await loadCF(); $("mode").textContent = "Fincure Cash Flow · lines go to Quick Entry";
         $("say").placeholder = "e.g. paid DEWA 1,240 · Aakash took 20,000 · visa renewal 3,400 tomorrow"; }
  $("read").onclick = () => {
    const text = $("say").value.trim(); if (!text) return;
    openPreview(MODE === "FS" ? proposeFS(text) : {text, action: "qe", date: todayD()});
  };
  $("say").addEventListener("keydown", e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); $("read").click(); } });
  $("action").onchange = () => { if ($("action").value === "emi" && CUR && !CUR.emis.length) CUR.emis = []; renderEmis(); explain(); };
  $("client").onchange = () => { fillDealSelect($("client").value, ""); CUR.emis = []; renderEmis(); explain(); };
  $("deal").onchange = () => { renderEmis(); explain(); };
  $("amount").oninput = explain; $("date").onchange = explain;
  $("cancel").onclick = () => { show("preview", false); show("msg", false); };
  $("add").onclick = doAdd; $("undo").onclick = undoLast;
  $("reload").onclick = async () => { if (MODE === "FS") await loadFS(); else await loadCF(); msg("Reloaded.", "ok"); };
  setupMic();
}
if (typeof Office !== "undefined") Office.onReady(info => { if (info.host === Office.HostType.Excel) start().catch(e => { $("mode").textContent = "Error: " + e.message; }); });
