/* Fincure Assistant - Cash Flow: add one payment or receipt straight onto Payments / Personal Payments / Receipts. Loaded after cfmove.js. */
"use strict";
(function () {
  let ACATS = [];   // [category, entity, In/Out]
  const KINDS = {rec: ["Receipts", "In", null], co: ["Payments", "Out", "Company"], pe: ["Personal Payments", "Out", "Personal"]};
  const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

  function fillCats() {
    const [, io, ent] = KINDS[$("aKind").value];
    let list = ACATS.filter(c => c[2] === io && (!ent || c[1] === ent));
    if (!list.length) list = ACATS.filter(c => c[2] === io);
    $("aCat").innerHTML = list.map(c => `<option>${esc(c[0])}</option>`).join("");
  }
  async function init() {
    await Excel.run(async ctx => {
      const L = ctx.workbook.worksheets.getItem("Lists");
      const c = L.getRange("A5:C64"), m = L.getRange("K5:K20"); c.load("values"); m.load("values"); await ctx.sync();
      ACATS = c.values.filter(v => v[0] !== "");
      $("aMode").innerHTML = m.values.map(v => v[0]).filter(Boolean).map(x => `<option>${esc(x)}</option>`).join("");
    });
    $("aDate").value = iso(todayD());
    fillCats();
  }
  async function add() {
    const [sheet, , entFix] = KINDS[$("aKind").value];
    const d = $("aDate").value ? new Date($("aDate").value + "T00:00:00") : null, amt = +String($("aAmt").value).replace(/[, ]/g, "");
    const payee = $("aPayee").value.trim(), cat = $("aCat").value;
    if (!d) throw new Error("Pick the date.");
    if (!(amt > 0)) throw new Error("Type the amount.");
    if (!payee) throw new Error("Type who it is from / to.");
    const c = ACATS.find(x => x[0] === cat), ent = entFix || (c ? c[1] : "Company");
    const det = $("aDet").value.trim(), paid = $("aPaid").checked, key = "PANE:" + Date.now().toString(36).toUpperCase();
    let label = "";
    await Excel.run(async ctx => {
      const last = sheet === "Receipts" ? 2000 : 1996;
      const row = await firstEmpty(ctx, sheet, 5, last, ["A", "F"]);
      if (!row) throw new Error(`${sheet} is full.`);
      const snap = await snapR1C1(ctx, sheet, `A${row}:L${row}`);
      const ws = ctx.workbook.worksheets.getItem(sheet);
      ws.getRange(`A${row}:G${row}`).values = [[serial(d), ent, cat, payee, det, amt, $("aMode").value]];
      ws.getRange(`A${row}`).numberFormat = [["dd-mmm-yy"]];
      ws.getRange(`K${row}:L${row}`).values = [[paid ? "✔" : "", key]];
      await ctx.sync();
      label = `${sheet === "Receipts" ? "Receipt" : "Payment"}: ${payee} ${money(amt)} on ${fmt(d)}${paid ? " ✔" : ""}`;
      UNDO.push({label, writes: [snap], cf: [{snap, sig: {date: serial(d), payee, key, det, amt}}]});
      logLine(label, `${sheet} row ${row}`);
    });
    $("undo").disabled = !UNDO.length;
    $("aOut").innerHTML = `Added – ${esc(label)}. The Cash Flow picks it up straight away.`;
    $("aAmt").value = ""; $("aPayee").value = ""; $("aDet").value = ""; $("aPaid").checked = false;
    try { if (typeof loadRows === "function") await loadRows(); } catch (e) {}
    try { if ($("todayBox")) await loadToday(); } catch (e) {}
  }
  function card() {
    if ($("addBox")) return;
    const c = document.createElement("section"); c.className = "card"; c.id = "addBox";
    c.innerHTML = `<div class="cardTitle">Add a payment / receipt</div>
      <div class="ag"><label>Type<select id="aKind"><option value="rec">Receipt (money in)</option><option value="co">Company payment</option><option value="pe">Personal payment (Aakash)</option></select></label>
        <label>Date<input id="aDate" type="date"></label></div>
      <div class="ag"><label>From / to<input id="aPayee"></label><label>Amount<input id="aAmt" inputmode="decimal"></label></div>
      <div class="ag"><label>Category<select id="aCat"></select></label><label>Mode<select id="aMode"></select></label></div>
      <label>Details<input id="aDet" placeholder="optional"></label>
      <label style="display:flex;gap:6px;align-items:center;font-weight:400"><input type="checkbox" id="aPaid" style="width:auto"> Already paid / received</label>
      <div class="row"><button id="aAdd" class="primary" style="margin-left:0">Add</button></div>
      <div id="aOut" style="margin-top:6px;font-size:12px"></div>`;
    const st = document.createElement("style");
    st.textContent = `#addBox label{display:block;font-size:12px;margin-top:6px}#addBox input,#addBox select{width:100%;box-sizing:border-box;padding:4px;font:inherit;font-size:12px}#addBox .ag{display:grid;grid-template-columns:1fr 1fr;gap:8px}`;
    document.head.appendChild(st);
    const after = $("todayBox") || document.querySelector("header");
    after.parentNode.insertBefore(c, after.nextSibling);
    $("aKind").onchange = fillCats;
    $("aAdd").onclick = () => { $("aAdd").disabled = true; add().catch(e => { $("aOut").innerHTML = `<span style="color:#b91c1c">${esc(e.message)}</span>`; }).finally(() => { $("aAdd").disabled = false; }); };
    init().catch(e => { $("aOut").textContent = e.message; });
  }

  /* Quick Entry sheet is gone: detect the Cash Flow file by its Payments / Receipts sheets, and send typed lines
     that match no planned row into this form instead. */
  detectMode = async function () {
    return Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets; ws.load("items/name"); await ctx.sync();
      const n = ws.items.map(w => w.name);
      if (n.includes("Collections") && n.includes("Repay Tracker")) return "FS";
      if (n.includes("Cash Flow") && (n.includes("Payments") || n.includes("Receipts"))) return "CF";
      return null;
    });
  };
  function prefill(text) {
    if (!$("addBox")) return;
    const p = parseText(text), lo = text.toLowerCase();
    const cats = typeof kwCats === "function" ? kwCats(text) : new Set();
    const perso = ACATS.filter(c => c[1] === "Personal" && c[2] === "Out").map(c => c[0]);
    const inward = /\b(received|receive|got|came|credited|collected|deposited|from)\b/.test(lo) || /\b\w+ (paid|pays|transferred)\b/.test(lo) && !/^\s*(paid|pay)\b/.test(lo);
    let kind = inward ? "rec" : "co";
    if (!inward && [...cats].some(c => perso.includes(c))) kind = "pe";
    $("aKind").value = kind; fillCats();
    const hit = [...cats].find(c => [...$("aCat").options].some(o => o.value === c));
    if (hit) $("aCat").value = hit;
    if (p.amounts.length) $("aAmt").value = Math.max(...p.amounts);
    $("aDate").value = iso(p.date || todayD());
    $("aDet").value = text; $("aPayee").value = "";
    $("aOut").innerHTML = "No planned row matched – check the details, type who it is from / to, and press Add.";
    $("addBox").scrollIntoView({behavior: "smooth"}); $("aPayee").focus();
  }
  const prevOpen = openPreview, prevAdd = addCF;
  openPreview = function (prop) {
    if (MODE !== "CF" || prop._cf) return prevOpen(prop);
    (async () => {
      try { await loadRows(); } catch (e) {}
      const p = proposeCF(prop.text);
      if (p.action === "move") {
        prevOpen(prop);
        setTimeout(() => { [...$("action").options].forEach(o => { if (o.value === "qe") o.textContent = "New payment / receipt (form below)"; }); }, 1500);
        return;
      }
      show("preview", false); prefill(prop.text);
    })().catch(e => msg(e.message, "err"));
  };
  addCF = function () {
    if ($("action").value === "move") return prevAdd();
    const t = CUR && CUR.text || ""; show("preview", false); prefill(t); return Promise.resolve();
  };
  const when = tries => { if (MODE === "CF") setTimeout(() => { card(); $("mode").textContent = "Fincure Cash Flow"; $("say").placeholder = "e.g. Abhifit paid this month's fee today · RF will pay on 20th · paid DEWA 1,240"; }, 1700); else if (!MODE && tries < 40) setTimeout(() => when(tries + 1), 500); };
  if (typeof Office !== "undefined") Office.onReady(() => setTimeout(() => when(0), 900));
})();
