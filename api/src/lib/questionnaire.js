// The taxpayer's Excel questionnaire: built from the return's organizer (same D / Q numbers as the listing), filled in by
// the client and uploaded to "Client uploads"; Power Tax reads it back into the organizer and the return.
// Used by the server (require("exceljs")) and by the page (ExcelJS from cdnjs) — so no require() here; ExcelJS is passed in.
const PTQ = (() => {
  const MARK = "POWER-TAX-QUESTIONNAIRE", VERSION = 3; // 2: Yes / No / N/A check boxes; 3: title block, personal info keyed by hidden columns
  const OFF = "☐", ON = "☑";
  const ANS = ["Yes", "No", "N/A"], DOC = ["Uploaded", "Will send later", "Don't have / N/A"], ACCT = ["Checking", "Savings"];
  // Personal information: [field key, label, kind, spouse key]
  const INFO = [
    ["tp_dob", "Date of birth", "date", "sp_dob"],
    ["tp_dl_num", "Driver's license or state ID number", "text", "sp_dl_num"],
    ["tp_dl_state", "Issuing state", "text", "sp_dl_state"],
    ["tp_dl_issue", "ID issue date", "date", "sp_dl_issue"],
    ["tp_dl_exp", "ID expiration date", "date", "sp_dl_exp"],
    ["phone", "Phone", "text", null],
    ["email", "Email", "text", null],
    ["addr", "Street address", "text", null],
    ["city", "City", "text", null], ["state", "State", "text", null], ["zip", "ZIP", "text", null],
    ["dd_routing", "Bank routing number (9 digits)", "text", null],
    ["dd_account", "Bank account number", "text", null],
    ["dd_type", "Account type", "acct", null],
  ];
  const GROUPS = [["Identification", ["tp_dob", "tp_dl_num", "tp_dl_state", "tp_dl_issue", "tp_dl_exp"]], ["Contact – only if it changed", ["phone", "email", "addr", "city", "state", "zip"]],
    ["Refund by direct deposit", ["dd_routing", "dd_account", "dd_type"]]];
  // ---------- look ----------
  const NAVY = "FF0F2A44", INK = "FF1F2937", MUTED = "FF6B7280", LINE = "FFD9DEE5", BAND = "FFF7F9FC", INPUT = "FFFFFFFF", INBORDER = "FFB8C4D3", NA_FILL = "FFF1F3F6", GOLD = "FFC8A24A", OKFILL = "FFE3F2E7", OKINK = "FF1E6B34";
  const FONT = "Calibri";
  const thin = (argb) => ({ style: "thin", color: { argb } });
  const box = (argb) => ({ top: thin(argb), bottom: thin(argb), left: thin(argb), right: thin(argb) });
  const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
  const qDone = (m, a) => !!a && (m.type === "text" ? !!(a.d || "").trim() : !!a.a && (!(m.type === "text" || m.req === "always" || (m.req === "yes" && a.a === "Yes")) || !!(a.d || "").trim()));
  function sheet(wb, name, widths, land, d, subtitle) {
    const ws = wb.addWorksheet(name, { views: [{ showGridLines: false }], properties: { defaultRowHeight: 18 } });
    ws.columns = widths.map((w) => ({ width: w }));
    const span = widths.length;
    // title block: firm · questionnaire · client / year
    ws.mergeCells(1, 1, 1, span); const t = ws.getCell(1, 1); t.value = (d.firm || "Your tax preparer").toUpperCase(); t.font = { name: FONT, size: 9, bold: true, color: { argb: GOLD } }; ws.getRow(1).height = 16;
    ws.mergeCells(2, 1, 2, span); const h = ws.getCell(2, 1); h.value = `${d.year} Tax Questionnaire`; h.font = { name: FONT, size: 18, bold: true, color: { argb: NAVY } }; ws.getRow(2).height = 28;
    ws.mergeCells(3, 1, 3, span); const s = ws.getCell(3, 1); s.value = `${d.client}${d.form ? "  ·  Form " + d.form : ""}${subtitle ? "  ·  " + subtitle : ""}`; s.font = { name: FONT, size: 10, color: { argb: MUTED } };
    for (let k = 1; k <= span; k++) ws.getCell(3, k).border = { bottom: { style: "medium", color: { argb: NAVY } } };
    ws.getRow(4).height = 8;
    ws.pageSetup = { orientation: land ? "landscape" : "portrait", paperSize: 1, fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } };
    ws.headerFooter = { oddFooter: `&L&8&K6B7280${(d.firm || "").replace(/&/g, "&&")}  ·  Confidential&R&8&K6B7280Page &P of &N` };
    return ws;
  }
  function header(ws, cols, center = []) {
    const r = ws.addRow(cols); r.height = 22;
    r.eachCell({ includeEmpty: true }, (c, k) => { c.font = { name: FONT, bold: true, size: 10, color: { argb: "FFFFFFFF" } }; c.fill = fill(NAVY); c.alignment = { vertical: "middle", horizontal: center.includes(k) ? "center" : "left", indent: center.includes(k) ? 0 : 1 }; });
    ws.pageSetup.printTitlesRow = `${r.number}:${r.number}`; ws.views = [{ showGridLines: false, state: "frozen", ySplit: r.number }];
    return r;
  }
  function body(r, band, cells) { // cells: column numbers that are plain text
    cells.forEach((k) => { const c = r.getCell(k); c.font = { name: FONT, size: 10, color: { argb: INK } }; c.alignment = { wrapText: true, vertical: "middle", indent: 1 }; if (band) c.fill = fill(BAND); c.border = { bottom: thin(LINE) }; });
  }
  function input(c, list, center) {
    c.protection = { locked: false }; c.fill = fill(INPUT); c.border = box(INBORDER); c.font = { name: FONT, size: 10, color: { argb: INK } };
    c.alignment = { wrapText: true, vertical: "middle", horizontal: center ? "center" : "left", indent: center ? 0 : 1 };
    if (list) c.dataValidation = { type: "list", allowBlank: true, formulae: ['"' + list.join(",") + '"'], showErrorMessage: true, errorTitle: "Choose from the list", error: "Pick one of: " + list.join(", ") };
  }
  function note(ws, text, span) { const r = ws.addRow([text]); ws.mergeCells(r.number, 1, r.number, span); const c = r.getCell(1); c.font = { name: FONT, size: 9, italic: true, color: { argb: MUTED } }; c.alignment = { wrapText: true, vertical: "top" }; r.height = 28; return r; }
  const lock = (ws) => ws.protect("", { selectLockedCells: true, selectUnlockedCells: true, formatColumns: true, formatRows: true });

  // d = {returnId, year, form, client, firm, married, list[], qlist[], items{}, q{}, info{field key: value already known}}
  async function build(ExcelJS, d) {
    const wb = new ExcelJS.Workbook(); wb.creator = d.firm || "Power Tax"; wb.created = new Date(); wb.title = `${d.year} Tax Questionnaire – ${d.client}`;
    const married = !!d.married; const qs = d.qlist || [], list = d.list || [];
    const openQ = qs.filter((m, i) => !qDone(m, d.q?.[i])).length, openD = list.filter((_, i) => !["received", "na"].includes(d.items?.[i]?.s)).length;

    // ---- Start here ----
    const s0 = sheet(wb, "Start here", [3, 30, 70], false, d, "Instructions");
    s0.properties.tabColor = { argb: NAVY };
    const row = (a, b, opt = {}) => { const r = s0.addRow(["", a, b]); r.getCell(2).font = { name: FONT, size: 10, bold: true, color: { argb: opt.ink || NAVY } }; r.getCell(3).font = { name: FONT, size: 10, color: { argb: INK } };
      r.getCell(2).alignment = { vertical: "top", wrapText: true }; r.getCell(3).alignment = { vertical: "top", wrapText: true }; r.height = opt.h || 30; return r; };
    const sec = (t) => { const r = s0.addRow(["", t]); s0.mergeCells(r.number, 2, r.number, 3); r.getCell(2).font = { name: FONT, size: 12, bold: true, color: { argb: NAVY } }; r.getCell(2).border = { bottom: thin(LINE) }; r.height = 24; };
    sec("At a glance");
    row("Prepared for", d.client, { h: 20 }); row("Tax year", `${d.year}${d.form ? "  (Form " + d.form + ")" : ""}`, { h: 20 });
    row("Still open", `${openQ} question${openQ === 1 ? "" : "s"}  ·  ${openD} document${openD === 1 ? "" : "s"}`, { h: 20 });
    s0.addRow([]);
    sec("How to complete it");
    row("1  Questions", "For each question tick one box – Yes, No or N/A – by clicking the box and choosing ☑ (or type X). Explain where the question asks.");
    row("2  Documents", "Tell us about each document we asked for: Uploaded, Will send later, or Don't have / N/A.");
    row("3  Personal info", "Check birth dates, driver's license or state ID, contact details and bank details for a direct-deposit refund. What we already have is filled in – correct anything that changed.", { h: 44 });
    row("4  Send it back", `Save the file and upload it, with all your tax documents, to your Teams channel:  Files › Power Tax › ${d.year} › Client uploads.`, { h: 36 });
    s0.addRow([]);
    sec("Good to know");
    row("Only white boxes change", "Everything else is protected so the layout stays intact. We read your answers automatically and check them off in your organizer.", { h: 36 });
    row("Your privacy", "Your ID and bank details are used only to verify your identity with the tax authorities and to deposit your refund. Your channel is private to you and our firm.", { h: 36 });
    row("Questions?", "Reply in your Teams channel and we'll get back to you.", { h: 20 });
    await lock(s0);

    // ---- Questions ----
    const s1 = sheet(wb, "Questions", [7, 60, 7, 7, 7, 52], true, d, `${qs.length} question${qs.length === 1 ? "" : "s"}`);
    header(s1, ["No.", "Question", "Yes", "No", "N/A", "Explanation"], [3, 4, 5]);
    const first = s1.rowCount + 1;
    qs.forEach((m, i) => {
      const a = d.q?.[i] || {}; const band = i % 2 === 1;
      const need = m.type === "text" ? "Please explain." : m.req === "always" ? "Please explain your answer." : m.req === "never" ? "" : "If Yes, please explain.";
      const r = s1.addRow([`Q${i + 1}`, "", "", "", "", a.d || ""]);
      r.getCell(2).value = { richText: [{ text: m.q, font: { name: FONT, size: 10, color: { argb: INK } } }, ...(need ? [{ text: "\n" + need, font: { name: FONT, size: 9, italic: true, color: { argb: MUTED } } }] : [])] };
      body(r, band, [1, 2]); r.getCell(1).font = { name: FONT, size: 10, bold: true, color: { argb: NAVY } }; r.getCell(1).alignment = { vertical: "middle", horizontal: "center" };
      r.height = Math.max(36, 15 * (Math.ceil(m.q.length / 70) + (need ? 1 : 0)) + 8);
      ANS.forEach((v, k) => { const c = r.getCell(3 + k);
        if (m.type === "text") { c.fill = fill(NA_FILL); c.border = { bottom: thin(LINE) }; return; }
        c.value = a.a === v ? ON : OFF; input(c, [OFF, ON], true); c.font = { name: "Segoe UI Symbol", size: 14, color: { argb: NAVY } };
        c.dataValidation.prompt = "Choose ☑ to tick this box (or type X)."; c.dataValidation.showInputMessage = true; });
      input(r.getCell(6)); if (qDone(m, a)) r.getCell(1).note = "Already answered – change it if something is different.";
    });
    if (qs.length) s1.addConditionalFormatting({ ref: `C${first}:E${first + qs.length - 1}`, rules: [{ type: "containsText", operator: "containsText", text: ON, style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: OKFILL } }, font: { color: { argb: OKINK }, bold: true } } }] });
    s1.addRow([]); note(s1, "Tick exactly one box per question. Grey rows need a written answer only.", 6);
    await lock(s1);

    // ---- Documents ----
    const s2 = sheet(wb, "Documents", [7, 62, 22, 48], true, d, `${openD} of ${list.length} still needed`);
    header(s2, ["No.", "Document", "Status", "Notes"]);
    list.forEach((t2, i) => {
      const x = d.items?.[i] || {}; const st = x.s === "received" ? "✓ Received" : x.s === "na" ? "Not needed" : "";
      const r = s2.addRow([`D${i + 1}`, t2, st, ""]); body(r, i % 2 === 1, [1, 2]); r.height = Math.max(24, 15 * Math.ceil(t2.length / 72) + 8);
      r.getCell(1).font = { name: FONT, size: 10, bold: true, color: { argb: NAVY } }; r.getCell(1).alignment = { vertical: "middle", horizontal: "center" };
      if (!st) { input(r.getCell(3), DOC); input(r.getCell(4)); }
      else { [3, 4].forEach((k) => { const c = r.getCell(k); c.border = { bottom: thin(LINE) }; if (i % 2 === 1) c.fill = fill(BAND); });
        r.getCell(3).font = { name: FONT, size: 10, bold: true, color: { argb: x.s === "received" ? OKINK : MUTED } }; r.getCell(3).alignment = { vertical: "middle", indent: 1 };
        [1, 2].forEach((k) => { r.getCell(k).font = { ...r.getCell(k).font, color: { argb: MUTED } }; }); }
    });
    s2.addRow([]); note(s2, `Upload documents to Files › Power Tax › ${d.year} › Client uploads in your Teams channel. Rows already received are shown in grey.`, 4);
    await lock(s2);

    // ---- Personal info ----
    const s3 = sheet(wb, "Personal info", [44, 30, 30, 2, 2], false, d, "Identification, contact and refund details");
    const known = d.info || {};
    const show = (k2, kind) => { const v = known[k2]; if (v === undefined || v === "") return "";
      if (kind === "date") { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : v; } return kind === "acct" ? (/sav/i.test(v) ? "Savings" : "Checking") : String(v); };
    let n = 0;
    for (const [title, keys] of GROUPS) {
      const hr = header(s3, [title, keys.some((k) => INFO.find((x) => x[0] === k)[3]) ? "Taxpayer" : "", keys.some((k) => INFO.find((x) => x[0] === k)[3]) && married ? "Spouse" : ""]);
      s3.pageSetup.printTitlesRow = undefined; s3.views = [{ showGridLines: false }]; hr.height = 22;
      for (const k of keys) { const [key, label, kind, sk] = INFO.find((x) => x[0] === k);
        const r = s3.addRow([label, show(key, kind), sk && married ? show(sk, kind) : "", key, sk || ""]); body(r, n++ % 2 === 1, [1]); r.height = 22;
        const c = r.getCell(2); input(c, kind === "acct" ? ACCT : null); if (kind === "date") { c.numFmt = "mm/dd/yyyy"; c.note = "Date, e.g. 04/15/1980"; } else if (kind === "text") c.numFmt = "@";
        if (sk && married) { const c2 = r.getCell(3); input(c2); if (kind === "date") c2.numFmt = "mm/dd/yyyy"; else c2.numFmt = "@"; }
        else { const c3 = r.getCell(3); if (n % 2 === 0) c3.fill = fill(BAND); c3.border = { bottom: thin(LINE) }; } }
      s3.addRow([]);
    }
    s3.getColumn(4).hidden = true; s3.getColumn(5).hidden = true; // field keys, for reading it back
    note(s3, "Bank details are used only for a direct-deposit refund (or a balance due you ask us to debit). Double-check the routing and account numbers against a check or your bank's letter.", 3);
    await lock(s3);

    // marker (hidden)
    const sh = wb.addWorksheet("_pt", { state: "veryHidden" });
    sh.addRow([MARK, VERSION, d.returnId, d.year, d.form || "", new Date().toISOString()]);
    return wb.xlsx.writeBuffer();
  }

  const txt = (c) => { const v = c?.value; if (v == null) return ""; if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (typeof v === "object") { if (v.richText) return v.richText.map((x) => x.text).join(""); if (v.result !== undefined) return String(v.result); if (v.text) return String(v.text); }
    return String(v).trim(); };
  const isoDate = (s) => { s = String(s || "").trim(); if (!s) return ""; let m;
    if ((m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s))) return `${m[1]}-${m[2]}-${m[3]}`;
    if ((m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(s))) { const y = m[3].length === 2 ? (Number(m[3]) > 30 ? "19" : "20") + m[3] : m[3]; return `${y}-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}`; }
    if (/^\d{5}$/.test(s)) { const dt = new Date(Date.UTC(1899, 11, 30) + Number(s) * 864e5); return dt.toISOString().slice(0, 10); }
    return s; };
  // -> null if it isn't a Power Tax questionnaire; otherwise {returnId, year, answers[{n,a,d}], docs[{n,status,note}], info{key:value}}
  async function read(ExcelJS, buf) {
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
    const sh = wb.getWorksheet("_pt"); if (!sh || txt(sh.getCell("A1")) !== MARK) return null;
    const ver = Number(txt(sh.getCell("B1"))) || 1; const checked = (v) => /[☑✔✓✅xX]|^(yes|true|1)$/i.test(String(v).trim()) && !/^☐$/.test(String(v).trim());
    const out = { returnId: txt(sh.getCell("C1")), year: Number(txt(sh.getCell("D1"))) || null, answers: [], docs: [], info: {} };
    const s1 = wb.getWorksheet("Questions");
    s1?.eachRow((r, i) => { if (i === 1) return; const n = Number(String(txt(r.getCell(1))).replace(/^Q/i, "")); if (!n) return;
      let a = "", d = "";
      if (ver >= 2) { const on = ANS.filter((v, k) => checked(txt(r.getCell(3 + k)))); a = on.length === 1 ? on[0] : on.length > 1 ? on[0] : ""; d = txt(r.getCell(6)); if (on.length > 1) d = (d ? d + " " : "") + `(more than one box checked: ${on.join(", ")})`; }
      else { a = txt(r.getCell(3)); a = /^y/i.test(a) ? "Yes" : /^n\/?a$|^not/i.test(a) ? "N/A" : /^n/i.test(a) ? "No" : ""; d = txt(r.getCell(4)); }
      if (a || d) out.answers.push({ n, a, d }); });
    const s2 = wb.getWorksheet("Documents");
    s2?.eachRow((r, i) => { if (i === 1) return; const n = Number(String(txt(r.getCell(1))).replace(/^D/i, "")); if (!n) return;
      const s = txt(r.getCell(3)); const note = txt(r.getCell(4)); if (/^received|^not needed/i.test(s)) return;
      const status = /^upload/i.test(s) ? "received" : /don'?t have|n\/a/i.test(s) ? "na" : /later/i.test(s) ? "later" : note ? "note" : "";
      if (status) out.docs.push({ n, status, note }); });
    const s3 = wb.getWorksheet("Personal info");
    const rowsOf = () => { if (ver >= 3) { const m = []; s3.eachRow((r) => { const k = txt(r.getCell(4)); const f = INFO.find((x) => x[0] === k); if (f) m.push([f, r]); }); return m; } return INFO.map((f, i) => [f, s3.getRow(i + 2)]); };
    if (s3) rowsOf().forEach(([[k, , kind, sk], r]) => {
      const fix = (v) => (kind === "date" ? isoDate(v) : kind === "acct" ? (/sav/i.test(v) ? "savings" : /check/i.test(v) ? "checking" : "") : v.replace(/\s+/g, " ").trim());
      const v = fix(txt(r.getCell(2))); if (v) out.info[k] = v;
      if (sk) { const v2 = fix(txt(r.getCell(3))); if (v2) out.info[sk] = v2; } });
    return out;
  }
  const looksLike = (name) => /questionnaire.*\.xlsx$|\.xlsx$/i.test(String(name || ""));
  return { build, read, looksLike, INFO, MARK };
})();
if (typeof module !== "undefined" && module.exports) module.exports = PTQ;
