// Nightly work on every client's shared folder (after midnight, US Central) and the organizer listings. The folder is in Microsoft Teams,
// or – when the firm chose it (Administrator › Firm › Client connection) – Dropbox, Google Drive or Zoho WorkDrive (lib/drives.js);
// for those, listings are emailed from the firm's mailbox (lib/mail.js) and a "Still needed" file is kept in the client's folder.
//  1. New files the client put in "Power Tax › <year> › Client uploads" (or anywhere else in the channel's Files (the channel root, the Power Tax folder, a year folder, or
//     a section folder) are read by Claude, moved into the right "Power Tax › <year> › <section>" folder, added to the
//     return's documents (Power Tax then places the amounts on the return when the return is opened), and checked off
//     against the organizer's document requests with a date stamp. "00 Permanent information" is never touched.
//  2. Every 4 days an updated listing (only what is still outstanding) is posted to the client's channel – or emailed, with upload
//     instructions, for Dropbox / Google / Zoho clients – until an administrator turns it off or the tax year is locked.
//     POST /api/listing/{returnId} sends one now.
//  3. Every hour, the client's replies to the listing in Teams are read: answers to the numbered questions (Q1, Q2 …) and
//     responses to the numbered document requests (D1, D2 …) update the organizer and are checked off with a date stamp;
//     files attached to a reply are filed (step 1) and linked to the request they answer. A short thank-you is posted.
//     Needs the Graph application permission ChannelMessage.Read.All (scripts/setup-teams.sh). Email replies to the listing are read the
//     same way (Mail.Read), their attachments saved to Client uploads, and a thank-you is sent as a reply.
// Locked tax years are skipped. Firm switches (Administrator › Firm): scanNightly, orgRemind.
//   POST /api/lock {returnId, lock}  locks / unlocks the year's Teams files (retention label, see lockLabel below)
//   POST /api/nightly                runs the nightly work now (administrators)
const { app } = require("@azure/functions");
const store = require("../lib/store");
const graph = require("../lib/graph");
const usage = require("../lib/usage");
const replies = require("../lib/replies");
const drives = require("../lib/drives");
const mail = require("../lib/mail");
const PT_IN = "Client uploads", PT_PERM = "00 Permanent information";
const PERM_DOC = /driver|licen[cs]e|state id|\bid card|passport|birth cert|social security card|ss card|voided|void check|bank letter|direct deposit/i;
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const enc = encodeURIComponent;
const PERM = /^00 permanent information$/i, OUT = /^10 from your preparer$/i;
const OFFICE = /\.(docx?|xlsx?|pptx?|rtf|odt|ods|odp)$/i, TEXT = /\.(txt|csv|tsv|json|md|xml|html?)$/i, IMG = /\.(png|jpe?g|gif|webp)$/i;
const MAX_READ = 15 * 1024 * 1024;
const stamp = () => Date.now();
const WORKFLOW_HOST = /(^|\.)(logic\.azure\.com|powerplatform\.com|powerautomate\.com|azure-apihub\.net)$/i;

// the client's shared folder: Teams / SharePoint, Dropbox, Google Drive or Zoho WorkDrive (lib/drives.js)
const driveOf = (c) => drives.forDrive(c.pt.driveId);
const platformOf = (c) => (drives.OTHER.has(c?.pt?.driveId || c?.folder?.platform) ? (c.pt?.driveId || c.folder.platform) : "teams");
const uri = (d, id) => drives.uriOf(d, id);
const idOf = (u) => String(u || "").split("/").pop();

// ---------- read a file for Claude ----------
async function contentOf(drv, it) {
  if ((it.size || 0) > MAX_READ) return { note: "too large to read" };
  const gdoc = /^application\/vnd\.google-apps\.(document|presentation|drawing)/.test(it.mime || ""), gsheet = /^application\/vnd\.google-apps\.spreadsheet/.test(it.mime || "");
  const office = OFFICE.test(it.name) || gdoc || gsheet;
  if (office && !drv.canPdf && !gdoc) { // outside Microsoft 365 there is no Office-to-PDF conversion: spreadsheets are read as text, other Office files by name
    if (!/\.xlsx$/i.test(it.name) && !gsheet) return { note: "Word and PowerPoint files are read by name only outside Microsoft 365" };
    try { const ExcelJS = require("exceljs"); const wb = new ExcelJS.Workbook(); await wb.xlsx.load(await drv.content(it.id)); const out = [];
      wb.eachSheet((ws) => { out.push("Sheet: " + ws.name); ws.eachRow((r) => out.push((r.values || []).slice(1).map((v) => (v && typeof v === "object" ? v.text || v.result || (v.richText ? v.richText.map((x) => x.text).join("") : "") : v ?? "")).join("\t"))); });
      return { text: out.join("\n").slice(0, 60000) }; } catch { return { note: "spreadsheet couldn't be read" }; } }
  const buf = await drv.content(it.id, { pdf: office });
  if (office || /\.pdf$/i.test(it.name) || it.mime === "application/pdf") return { pdfs: [buf.toString("base64")] };
  if (IMG.test(it.name)) return { images: [{ type: /^image\//.test(it.mime || "") ? it.mime : /\.png$/i.test(it.name) ? "image/png" : /\.gif$/i.test(it.name) ? "image/gif" : /\.webp$/i.test(it.name) ? "image/webp" : "image/jpeg", data: buf.toString("base64") }] };
  if (TEXT.test(it.name) || String(it.mime || "").startsWith("text/")) return { text: buf.toString("utf8").slice(0, 60000) };
  return { note: "file type not readable" };
}
async function classify(r, it, sections, requests, read) {
  const { callClaude } = require("./ai");
  const prompt = `A client of a CPA firm put this file in their shared folder for their ${r.year} ${r.form} tax return. File name: "${it.name}".
${read.text ? "File text:\n" + read.text + "\n" : read.note ? "(The file's content couldn't be read: " + read.note + ". Decide from the name.)\n" : "The file is attached.\n"}
Choose the folder it belongs in, from exactly this list${sections.includes(PT_PERM) ? ` (use "${PT_PERM}" for identity and banking records: driver's license, state ID, passport, birth certificate, Social Security card, voided check, bank letter with routing and account numbers)` : ""}:
${sections.map((s, i) => `${i + 1}. ${s}`).join("\n")}
Then say which of the client's outstanding document requests (if any) it satisfies:
${requests.length ? requests.map(([i, t]) => `#${i}: ${t}`).join("\n") : "(none outstanding)"}
Return JSON only: {"folder": <number from the folder list>, "docType": "short type such as W-2, 1099-INT, 1098, K-1, bank statement", "taxYear": 2025 or null, "summary": "one sentence", "request": <request # it satisfies, or null>}`;
  const msg = await callClaude({ prompt, images: read.images, pdfs: read.pdfs }, 5 * 60000);
  const t = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("");
  const m = t.match(/\{[\s\S]*\}/); if (!m) throw new Error("Claude didn't return a classification.");
  return JSON.parse(m[0]);
}
// identity and bank records: birth dates and ID details from licenses / IDs, routing and account numbers from checks
async function readPersonal(r, it, read) {
  const { callClaude } = require("./ai"); const dd = r.data || {};
  const prompt = `This file is from a CPA firm's client for their ${r.year} ${r.form} tax return: "${it.name}". It is an identity or banking record (driver's license, state ID, passport, birth certificate, voided check, or bank letter).
Taxpayer: ${[dd.tp_first, dd.tp_last].filter(Boolean).join(" ") || "unknown"}. Spouse: ${[dd.sp_first, dd.sp_last].filter(Boolean).join(" ") || "none"}.
${read.text ? "File text:\n" + read.text + "\n" : read.note ? "(The content couldn't be read: " + read.note + ")\n" : "The file is attached.\n"}
Read only what is printed on it. Decide whose it is (taxpayer or spouse) from the name. For a check or bank letter, the routing number is the 9 digits between the ⑆ symbols at the bottom left, the account number follows it (not the check number).
Return JSON only, leaving out anything not shown: {"docType":"driver's license|state ID|passport|birth certificate|voided check|bank letter|other","person":"taxpayer"|"spouse"|"",
"dob":"YYYY-MM-DD","idNumber":"","idState":"two-letter state","idIssue":"YYYY-MM-DD","idExpires":"YYYY-MM-DD","routing":"9 digits","account":"digits","accountType":"checking"|"savings"|""}`;
  const msg = await callClaude({ prompt, images: read.images, pdfs: read.pdfs }, 3 * 60000);
  const t = msg.content.filter((b) => b.type === "text").map((b) => b.text).join(""); const m = t.match(/\{[\s\S]*\}/); if (!m) return { docType: "", info: {} };
  const j = JSON.parse(m[0]); const p = j.person === "spouse" ? "sp" : "tp"; const info = {};
  const date = (v) => (/^\d{4}-\d{2}-\d{2}$/.test(String(v || "")) ? v : "");
  if (date(j.dob)) info[p + "_dob"] = j.dob;
  if (j.idNumber && /license|state id|passport/i.test(j.docType || "")) { info[p + "_dl_num"] = String(j.idNumber).trim(); if (/^[A-Z]{2}$/.test(j.idState || "")) info[p + "_dl_state"] = j.idState;
    if (date(j.idIssue)) info[p + "_dl_issue"] = j.idIssue; if (date(j.idExpires)) info[p + "_dl_exp"] = j.idExpires; }
  const rt = String(j.routing || "").replace(/\D/g, ""), ac = String(j.account || "").replace(/\D/g, "");
  if (/^\d{9}$/.test(rt) && ac.length >= 4) { info.dd_routing = rt; info.dd_account = ac; if (/^(checking|savings)$/.test(j.accountType || "")) info.dd_type = j.accountType; else if (/check/i.test(j.docType || "")) info.dd_type = "checking"; }
  return { docType: j.docType || "", info };
}
// keyword fallback when AI isn't available
function guessSection(sections, name) {
  const t = name.toLowerCase(); const pick = (re) => sections.find((s) => re.test(s.toLowerCase()));
  return (/1095-?a/.test(t) && pick(/health/)) || (/1099-?(da|b)|crypto|brokerage/.test(t) && pick(/investment/)) || (/w-?2|1099|k-?1|ssa/.test(t) && pick(/income/)) ||
    (/1098|property tax|charit|donat|medical/.test(t) && pick(/deduction/)) || (/bank|statement/.test(t) && pick(/bank/)) || (/estimat|1040-?es/.test(t) && pick(/estimated/)) ||
    (/notice|letter|irs|cp\d/.test(t) && pick(/letters/)) || sections[sections.length - 1];
}

// ---------- 1. scan one client ----------
async function scanClient(c, rets, firm, log, hints = {}) {
  const pt = c.pt; if (!pt?.driveId || !pt.root?.itemId) return;
  const drv = driveOf(c); const d = drv.drive; const kids = (_d, id) => drv.children(id);
  const open = rets.filter((r) => !r.locked && pt.years?.[String(r.year)]).sort((a, b) => b.year - a.year);
  if (!open.length) return;
  const known = new Set(); rets.forEach((r) => (r.docs || []).forEach((x) => x.remoteUri && known.add(x.remoteUri)));
  // loose files: channel root, Power Tax folder, and each open year's folder (not yet in a section)
  const loose = [];
  const chanId = c.folder?.itemId || idOf(c.folder?.uri);
  if (chanId) for (const it of await kids(d, chanId).catch(() => [])) if (!it.folder) loose.push({ it, r: open[0] });
  for (const it of await kids(d, pt.root.itemId).catch(() => [])) if (!it.folder) loose.push({ it, r: open[0] });
  for (const r of open) { const yr = pt.years[String(r.year)]; for (const it of await kids(d, yr.itemId).catch(() => [])) if (!it.folder) loose.push({ it, r }); }
  // each open year's "Client uploads" folder (created here if the year was set up before it existed)
  let saveClient = false;
  for (const r of open) { const yr = pt.years[String(r.year)];
    if (!yr.inbox?.itemId) { try { const ex = await drv.mkdir(yr.itemId, PT_IN);
      yr.inbox = { itemId: ex.id, uri: uri(d, ex.id), webUrl: ex.webUrl || "", name: PT_IN }; saveClient = true; } catch (e) { log.push(`${c.name} ${r.year}: couldn't create ${PT_IN} (${e.message})`); continue; } }
    for (const it of await kids(d, yr.inbox.itemId).catch(() => [])) if (!it.folder) loose.push({ it, r }); }
  if (saveClient) { const { id, ...data } = c; await store.put("clients", id, { ...data, id }); }
  // files already in section folders that Power Tax hasn't seen
  const placed = [];
  for (const r of open) { const yr = pt.years[String(r.year)];
    for (const [sec, f] of Object.entries(yr.secs || {})) for (const it of await kids(d, f.itemId).catch(() => [])) if (!it.folder && !known.has(uri(d, it.id))) placed.push({ it, r, sec }); }
  const changed = new Set();
  const ai = !!process.env.ANTHROPIC_API_KEY && firm.ptAutoAI !== false && await usage.requireCredits().then(() => true, () => false);
  for (const job of [...loose.map((x) => ({ ...x, move: true })), ...placed]) {
    const h = hints[String(job.it.name).toLowerCase()]; if (h && job.move) { const hr = open.find((x) => x.id === h.retId); if (hr) job.r = hr; } // a file attached to a reply belongs to that reply's year
    const { it, r } = job; const yr = pt.years[String(r.year)]; const sections = Object.keys(yr.secs || {}); if (!sections.length) continue;
    const list = r.organizer?.list || []; const items = r.organizer?.items || {};
    const requests = list.map((t, i) => [i, t]).filter(([i]) => !["received", "na"].includes(items[i]?.s));
    // the taxpayer's completed Excel questionnaire
    if (job.move && /\.xlsx$/i.test(it.name) && (it.size || 0) < MAX_READ) {
      let q = null; try { q = await require("./questionnaire").readBuffer(await drv.content(it.id)); } catch {}
      if (q) { const qr = open.find((x) => x.id === q.returnId) || open.find((x) => x.year === q.year) || r; const qyr = pt.years[String(qr.year)]; const qsecs = Object.keys(qyr.secs || {}); const last = qsecs[qsecs.length - 1];
        const done = replies.apply(qr, q, "Client (questionnaire)", [], stamp()); const inf = replies.applyInfo(qr, q.info, "The questionnaire");
        try { await drv.move(it.id, qyr.secs[last].itemId); } catch (e) { log.push(`${c.name}: couldn't move ${it.name} (${e.message})`); }
        qr.docs = [...(qr.docs || []), { id: "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6), name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", platform: d, ptSection: last, addedAt: stamp(), scannedAt: stamp(), questionnaire: true, ai: { docType: "Tax questionnaire", summary: `${done.length} organizer items, ${inf.filled.length} personal details`, at: stamp() } }];
        const rx = (qr.organizer.replies || []).slice(-49); rx.push({ at: stamp(), who: "Client (questionnaire)", text: `Excel questionnaire: ${it.name}`, files: [it.name], done: [...done, ...(inf.filled.length ? [`filled ${inf.filled.join(", ")}`] : [])] }); qr.organizer.replies = rx;
        known.add(uri(d, it.id)); changed.add(qr); log.push(`${c.name} ${qr.year}: questionnaire ${it.name} read – ${done.length} organizer items${inf.filled.length ? `, ${inf.filled.length} personal details` : ""}${inf.diff.length ? `, ${inf.diff.length} to check` : ""} → ${last}`); continue; }
    }
    // the "Still needed" list, marked up by the client and uploaded back (D3 attached, Q2 Yes – …)
    if (job.move && /still needed/i.test(it.name) && /\.(txt|md)$/i.test(it.name) && (it.size || 0) < 512 * 1024) {
      let text = ""; try { text = (await drv.content(it.id)).toString("utf8"); } catch {}
      const parsed = replies.parse(parseStillNeeded(text), false);
      const fy = Number(it.name.match(/\b(20\d\d)\b/)?.[1]) || r.year; const qr = open.find((x) => x.year === fy) || r; const qyr = pt.years[String(qr.year)]; const qsecs = Object.keys(qyr.secs || {}); const last = qsecs[qsecs.length - 1];
      if (parsed.answers.length || parsed.docs.length) {
        const done = replies.apply(qr, parsed, "Client (still-needed list)", [], stamp());
        try { await drv.move(it.id, qyr.secs[last].itemId); } catch {}
        const rx = (qr.organizer.replies || []).slice(-49); rx.push({ at: stamp(), who: "Client (still-needed list)", text: `Marked-up list: ${it.name}`, files: [it.name], done }); qr.organizer.replies = rx;
        qr.docs = [...(qr.docs || []), { id: "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6), name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", platform: d, ptSection: last, addedAt: stamp(), scannedAt: stamp(), stillNeeded: true, ai: { docType: "Still-needed list (client's answers)", summary: done.join(", "), at: stamp() } }];
        known.add(uri(d, it.id)); changed.add(qr); log.push(`${c.name} ${qr.year}: still-needed list ${it.name} read – ${done.join(", ") || "nothing new"}`); continue; }
    }
    let cls = { folder: null, docType: "", summary: "", request: null };
    const options = job.move && pt.perm?.itemId ? [...sections, PT_PERM] : sections; // identity and bank records go to Permanent information
    if (ai) { try { cls = await classify(r, it, options, requests, await contentOf(drv, it)); } catch (e) { log.push(`${c.name}: couldn't read ${it.name} (${e.message})`); } }
    let sec = job.sec || options[(Number(cls.folder) || 0) - 1] || (job.move && pt.perm?.itemId && PERM_DOC.test(`${it.name} ${cls.docType || ""}`) ? PT_PERM : guessSection(sections, it.name));
    if (job.move) {
      try { await drv.move(it.id, sec === PT_PERM ? pt.perm.itemId : yr.secs[sec].itemId); }
      catch (e) { log.push(`${c.name}: couldn't move ${it.name} (${e.message})`); continue; }
    }
    let personal = null; const docId = "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6);
    if (sec === PT_PERM && ai) { try { personal = await readPersonal(r, it, await contentOf(drv, it)); const inf = replies.stageInfo(r, personal.info, docId, it.name);
        personal.filled = inf.staged; if (inf.staged.length) log.push(`${c.name} ${r.year}: from ${it.name} – ${inf.staged.length} detail${inf.staged.length === 1 ? "" : "s"} waiting for review (${inf.staged.join(", ")})`); }
      catch (e) { log.push(`${c.name}: couldn't read ${it.name} (${e.message})`); } }
    const doc = { id: docId, name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", platform: d, ptSection: sec,
      addedAt: stamp(), pendingAI: !personal, scannedAt: stamp(), ...(personal ? { ai: { docType: personal.docType || cls.docType || "ID / bank record", summary: personal.filled?.length ? "To review: " + personal.filled.join(", ") : "", at: stamp() } } : cls.docType ? { ai: { docType: cls.docType, summary: cls.summary || "", taxYear: cls.taxYear || null, at: stamp() } } : {}) };
    r.docs = [...(r.docs || []), doc]; known.add(doc.remoteUri);
    const ri = h && h.retId === r.id && h.item !== null ? h.item : cls.request === null || cls.request === undefined ? -1 : Number(cls.request);
    const fromReply = items[ri]?.src === "teams" && items[ri]?.s === "received" && !items[ri]?.docId; // checked off by the client's reply: link the file
    if (ri >= 0 && list[ri] && (!["received", "na"].includes(items[ri]?.s) || fromReply)) {
      r.organizer = { ...(r.organizer || {}), items: { ...items, [ri]: { ...(items[ri] || {}), s: "received", ...(fromReply ? {} : { at: stamp(), by: d === "teams" || !drives.OTHER.has(d) ? "Client (Teams)" : `Client (${drives.PLATFORMS[d]})` }), src: "teams", docId: doc.id, docName: doc.name } } }; doc.orgItem = ri;
    }
    changed.add(r); log.push(`${c.name} ${r.year}: ${it.name} → ${sec}${doc.orgItem !== undefined ? ` (checked off “${list[doc.orgItem]}”)` : ""}`);
  }
  for (const r of open) if (r.organizer?.infoChanged) changed.add(r); // also details approved in Power Tax since the last run
  for (const r of changed) if (r.organizer?.infoChanged && r.organizer?.xlsx?.itemId && !(r.docs || []).some((x) => x.questionnaire)) {
    try { r.organizer.xlsx = await require("./questionnaire").placeInTeams(r, c, firm); delete r.organizer.infoChanged; log.push(`${c.name} ${r.year}: questionnaire updated with the new details`); } catch {} }
  for (const r of changed) { r.lastScan = stamp(); const { id, ...data } = r; await store.put("returns", id, { ...data, id }); }
}

// ---------- 2. the 4-day listing ----------
const esc = (v) => String(v ?? "").replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
const VALID_EMAIL = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
// every address the client gives us (client record, and the taxpayer / spouse email on their returns)
const emailsOf = (c, rets = []) => [...new Set([c.email, ...(c.emails || []), ...rets.flatMap((r) => [r.data?.email, r.data?.sp_email])].flatMap((x) => String(x || "").split(/[,;\s]+/)).map((x) => x.trim().toLowerCase()).filter((x) => VALID_EMAIL.test(x)))];
const STILL = (y) => `${y} Still needed.txt`;
// where the client uploads, as a link they can open (Dropbox shows a shared folder at the top of the client's own Dropbox)
function clientLinks(c, r) {
  const plat = platformOf(c); const yr = c.pt?.years?.[String(r.year)] || {};
  if (plat === "dropbox") { const base = "https://www.dropbox.com/home/" + [c.folder?.name || "", "Power Tax", String(r.year)].map(encodeURIComponent).join("/");
    return { folder: "https://www.dropbox.com/home/" + encodeURIComponent(c.folder?.name || ""), inbox: base + "/" + encodeURIComponent(PT_IN), out: base + "/" + encodeURIComponent("10 From your preparer") }; }
  return { folder: c.folder?.webUrl || "", inbox: yr.inbox?.webUrl || "", out: yr.out?.webUrl || "" };
}
function outstanding(r) {
  const o = r.organizer || {}; const list = o.list || []; const qs = o.qlist || [];
  const need = list.map((t, i) => [t, i]).filter(([, i]) => !["received", "na"].includes(o.items?.[i]?.s));
  const openQ = qs.map((m, i) => [m, i]).filter(([m, i]) => !replies.qDone(m, o.q?.[i]));
  return { o, need, openQ };
}
const qHint = (m) => (m.type === "text" ? "(please explain)" : m.req === "always" ? "(Yes / No / N/A, and please explain)" : m.req === "never" ? "(Yes / No / N/A)" : "(Yes / No / N/A – explain if Yes)");
function listingText(r, c, firm) { // only what is still outstanding
  const { o, need, openQ } = outstanding(r); const plat = platformOf(c); const P = drives.PLATFORMS[plat];
  const day = (t) => new Date(t || Date.now()).toLocaleDateString("en-US", { timeZone: "America/Chicago" });
  const lines = [`${r.year} tax documents – still needed from ${c.name}`, `${need.length} document${need.length === 1 ? "" : "s"} and ${openQ.length} question${openQ.length === 1 ? "" : "s"} outstanding · as of ${day()}`, ""];
  if (need.length) { lines.push(`Documents still needed (${need.length}):`); need.forEach(([t, i]) => lines.push(`D${i + 1}. ${t}${o.items?.[i]?.note ? `  (${o.items[i].note})` : ""}`)); lines.push(""); }
  if (openQ.length) { lines.push(`Questions to answer (${openQ.length}):`); openQ.forEach(([m, i]) => { const a = o.q?.[i]; lines.push(`Q${i + 1}. ${m.q} ${qHint(m)}${a?.a ? `  – you said ${a.a}; please add details` : ""}`); }); lines.push(""); }
  if (need.length || openQ.length) lines.push(
    plat === "teams" ? `How to send them: upload your documents and your completed questionnaire to the Files tab of this channel › Power Tax › ${r.year} › ${PT_IN}.`
      : `How to send them: upload your documents and your completed questionnaire to your shared ${P} folder › Power Tax › ${r.year} › ${PT_IN}${clientLinks(c, r).inbox ? ": " + clientLinks(c, r).inbox : "."}`,
    `Your Excel questionnaire is in Power Tax › ${r.year} › 10 From your preparer › ${r.year} Tax Questionnaire.xlsx – it also asks for birth dates, driver's license or state ID, and bank details for a direct-deposit refund.`,
    plat === "teams" ? "Or reply to this post: attach documents and type the numbers, one per line, for example:" : "Or reply to our email: attach documents and type the numbers, one per line, for example:",
    ...replies.examples(need.map(([, i]) => i + 1), openQ.map(([, i]) => i + 1)).map((x) => "   " + x),
    "Your organizer is updated within the hour.", "");
  lines.push(firm.name || "");
  return { subject: `${r.year} tax documents – still needed`, text: lines.join("\n"), outstanding: need.length + openQ.length };
}
// the list as a file in the client's folder: they type after "Your answer:" and upload it to Client uploads
function stillNeededFile(r, c, firm) {
  const { o, need, openQ } = outstanding(r); const P = drives.PLATFORMS[platformOf(c)];
  const L = [`${firm.name || "Your tax preparer"} – ${r.year} tax documents still needed`, `${c.name} · as of ${new Date().toLocaleDateString("en-US", { timeZone: "America/Chicago" })}`, "",
    "HOW TO USE THIS LIST", `1. Upload each document to your ${P} folder › Power Tax › ${r.year} › ${PT_IN}.`,
    "2. Type your answer after \"Your answer:\" – for documents: uploaded, will send later, or don't have; for questions: Yes, No or N/A and any explanation.",
    `3. Save this file and upload it to ${PT_IN} too. We check the folder every night and tick off what you've sent.`, ""];
  if (need.length) { L.push("DOCUMENTS STILL NEEDED", ""); need.forEach(([t, i]) => L.push(`D${i + 1}. ${t}${o.items?.[i]?.note ? `  (${o.items[i].note})` : ""}`, "    Your answer: ", "")); }
  if (openQ.length) { L.push("QUESTIONS", ""); openQ.forEach(([m, i]) => L.push(`Q${i + 1}. ${m.q} ${qHint(m)}`, "    Your answer: ", "")); }
  return Buffer.from(L.join("\r\n"), "utf8");
}
// what the client typed in a returned "Still needed" file, as reply lines ("D3 uploaded", "Q1 Yes – …")
function parseStillNeeded(text) {
  const out = []; const re = /^\s*([DQ])(\d{1,3})\.[^\n]*\n\s*Your answer:[ \t]*([^\n]*)/gim; let m;
  while ((m = re.exec(String(text).replace(/\r/g, "")))) { const a = m[3].trim(); if (a) out.push(`${m[1]}${m[2]} ${/^(uploaded|attached|sent)$/i.test(a) && m[1].toUpperCase() === "D" ? "uploaded" : a}`); }
  return out.join("\n");
}
const STEPS = {
  dropbox: ["Open your folder with the button below (or from the Dropbox invitation we sent you) and sign in to Dropbox with this email address. A free Dropbox Basic account is all you need.",
    "Open <b>Power Tax › {Y} › Client uploads</b>.", "Click <b>Upload › Files</b>, or drag your files onto the page.",
    "On a phone: open the Dropbox app, go to the same folder, tap <b>+</b> and choose <b>Upload files</b> or <b>Scan document</b>."],
  google: ["Open your folder with the button below and sign in with this email address. In Google Drive it is also under <b>Shared with me</b>.",
    "Open <b>Power Tax › {Y} › Client uploads</b>.", "Click <b>+ New › File upload</b>, or drag your files into the window.",
    "On a phone: open the Google Drive app, tap <b>Shared</b>, open the same folder, tap <b>+</b> and choose <b>Upload</b> or <b>Scan</b>."],
  zoho: ["Open your folder with the button below (or from the Zoho WorkDrive invitation we sent you) and sign in with this email address.",
    "Open <b>Power Tax › {Y} › Client uploads</b>.", "Click <b>Upload › Files</b>, or drag your files into the window.",
    "On a phone: open the Zoho WorkDrive app, go to the same folder, tap <b>+</b> and choose <b>Upload</b>."],
  teams: ["Open your Microsoft Teams channel with us and choose the <b>Files</b> tab.", "Open <b>Power Tax › {Y} › Client uploads</b>.", "Click <b>Upload › Files</b>, or drag your files in."],
};
function listingEmail(r, c, firm) {
  const { o, need, openQ } = outstanding(r); const plat = platformOf(c); const P = drives.PLATFORMS[plat]; const links = clientLinks(c, r);
  const NAVY = "#0F2A44", GOLD = "#B8892B", MUTED = "#6B7785", LINE = "#E3E7EC";
  const row = (n, t, sub) => `<tr><td style="padding:8px 10px;border-bottom:1px solid ${LINE};width:44px;font-weight:600;color:${NAVY};vertical-align:top">${n}</td><td style="padding:8px 10px;border-bottom:1px solid ${LINE};vertical-align:top">${esc(t)}${sub ? `<div style="color:${MUTED};font-size:12px;margin-top:2px">${esc(sub)}</div>` : ""}</td></tr>`;
  const table = (title, rows) => rows.length ? `<h3 style="font-size:15px;color:${NAVY};margin:22px 0 6px">${title}</h3><table role="presentation" cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;font-size:14px;border-top:2px solid ${NAVY}">${rows.join("")}</table>` : "";
  const docs = need.map(([t, i]) => row(`D${i + 1}`, t, o.items?.[i]?.note || ""));
  const qs = openQ.map(([m, i]) => { const a = o.q?.[i]; return row(`Q${i + 1}`, m.q, `${qHint(m).replace(/[()]/g, "")}${a?.a ? ` · you said ${a.a}; please add details` : ""}`); });
  const ex = replies.examples(need.map(([, i]) => i + 1), openQ.map(([, i]) => i + 1));
  const btn = (href, label, primary) => href ? `<a href="${esc(href)}" style="display:inline-block;padding:11px 18px;border-radius:6px;text-decoration:none;font-weight:600;font-size:14px;margin:4px 8px 4px 0;${primary ? `background:${NAVY};color:#fff` : `border:1px solid ${NAVY};color:${NAVY}`}">${label}</a>` : "";
  const steps = (STEPS[plat] || STEPS.teams).map((s) => `<li style="margin:0 0 6px">${s.replace("{Y}", r.year)}</li>`).join("");
  const html = `<!doctype html><html><body style="margin:0;background:#F4F6F8"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#F4F6F8"><tr><td align="center" style="padding:24px 12px">
<table role="presentation" cellspacing="0" cellpadding="0" style="max-width:640px;width:100%;background:#fff;border:1px solid ${LINE};border-radius:8px;font-family:Segoe UI,Calibri,Arial,sans-serif;color:#1F2933">
<tr><td style="padding:22px 28px 14px;border-bottom:3px solid ${NAVY}"><div style="font-size:11px;letter-spacing:1.5px;font-weight:700;color:${GOLD};text-transform:uppercase">${esc(firm.name || "")}</div>
<div style="font-size:22px;font-weight:700;color:${NAVY};margin-top:4px">${r.year} tax documents – still needed</div><div style="color:${MUTED};font-size:13px;margin-top:4px">${esc(c.name)} · ${need.length} document${need.length === 1 ? "" : "s"} and ${openQ.length} question${openQ.length === 1 ? "" : "s"} outstanding</div></td></tr>
<tr><td style="padding:6px 28px 24px;font-size:14px;line-height:1.5">
<p style="margin:16px 0 0">Thank you for working with us on your ${r.year} return. Here is what we still need from you.</p>
${table("Documents still needed", docs)}${table("Questions to answer", qs)}
<div style="margin:24px 0 0;padding:16px 18px;background:#F7F9FB;border:1px solid ${LINE};border-left:4px solid ${GOLD};border-radius:6px">
<div style="font-weight:700;color:${NAVY};font-size:15px;margin-bottom:8px">How to upload your documents to your ${esc(P)} folder</div>
<ol style="margin:0 0 10px 18px;padding:0">${steps}</ol>
${btn(links.inbox, "Open your upload folder", true)}${btn(links.out, "Your questionnaire and our files")}
<div style="color:${MUTED};font-size:12px;margin-top:8px">Photos or scans are fine – please make sure every page is readable. For your security, put IDs and bank documents in the folder rather than attaching them to an email.</div></div>
<h3 style="font-size:15px;color:${NAVY};margin:22px 0 6px">Your questionnaire</h3>
<p style="margin:0">The attached <b>${r.year} Tax Questionnaire.xlsx</b> has tick boxes for each question and a checklist of the documents above. A copy with the details we already have (birth dates, ID and direct-deposit details) is in your folder under <b>Power Tax › ${r.year} › 10 From your preparer</b>. Fill it in and upload it to <b>Client uploads</b> with your documents.</p>
<h3 style="font-size:15px;color:${NAVY};margin:22px 0 6px">Prefer to reply?</h3>
<p style="margin:0 0 6px">Reply to this email – attach documents and type the numbers, one per line, for example:</p>
<div style="font-family:Consolas,Menlo,monospace;font-size:13px;background:#F7F9FB;border:1px solid ${LINE};border-radius:6px;padding:10px 12px">${ex.map(esc).join("<br>")}</div>
<p style="margin:16px 0 0">Your organizer is updated within the hour, and we'll only ask for what is still open next time.</p>
<p style="margin:16px 0 0">Thank you,<br><b>${esc(firm.name || "")}</b></p></td></tr>
<tr><td style="padding:12px 28px;border-top:1px solid ${LINE};color:${MUTED};font-size:11px">This message was sent by Power Tax for ${esc(firm.name || "your tax preparer")}. It is confidential and meant only for ${esc(c.name)}.</td></tr>
</table></td></tr></table></body></html>`;
  return { subject: `${r.year} tax documents – still needed`, html };
}
async function postWorkflow(url, subject, text) {
  let host = ""; try { const u = new URL(url); if (u.protocol === "https:") host = u.hostname; } catch {}
  if (!host || !WORKFLOW_HOST.test(host)) throw new Error("no valid Teams Workflow link for this channel");
  const card = { type: "message", attachments: [{ contentType: "application/vnd.microsoft.card.adaptive", content: { $schema: "http://adaptivecards.io/schemas/adaptive-card.json", type: "AdaptiveCard", version: "1.4",
    body: [{ type: "TextBlock", text: subject, weight: "Bolder", size: "Medium", wrap: true }, { type: "TextBlock", text: text.slice(0, 20000), wrap: true }] } }] };
  const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(card), signal: AbortSignal.timeout(30000) });
  if (!res.ok) throw new Error(`the Teams Workflow didn't accept the message (${res.status})`);
}
// send one return's listing the way the firm's platform works: a Teams post, or (Dropbox / Google / Zoho) an email plus a
// "Still needed" file in the client's folder. Returns what was done; throws if nothing could be sent.
async function sendListing(r, c, firm, log, rets = [r], now = Date.now()) {
  const o = r.organizer || {}; const plat = platformOf(c); const L = listingText(r, c, firm); if (!L.outstanding) return { nothing: true };
  const yr = c.pt?.years?.[String(r.year)]; const done = [];
  if (!o.xlsx?.itemId && yr?.out?.itemId) { try { o.xlsx = await require("./questionnaire").placeInTeams(r, c, firm); r.organizer = o; log.push(`${c.name} ${r.year}: questionnaire put in 10 From your preparer`); } catch (e) { log.push(`${c.name} ${r.year}: questionnaire not placed (${e.message})`); } }
  if (plat === "teams") { if (!c.team?.workflowUrl) throw new Error("no Teams Workflow link for this channel"); await postWorkflow(c.team.workflowUrl, L.subject, L.text); done.push("posted in Teams"); }
  else {
    if (yr?.out?.itemId) { try { const f = await driveOf(c).upload(yr.out.itemId, STILL(r.year), stillNeededFile(r, c, firm), { replace: true }); o.still = { itemId: f.id, webUrl: f.webUrl || "", at: now }; done.push(`"${STILL(r.year)}" updated`); } catch (e) { log.push(`${c.name} ${r.year}: still-needed file not saved (${e.message})`); } }
    const to = emailsOf(c, rets);
    if (!(await mail.configured())) log.push(`${c.name} ${r.year}: listing not emailed (no mailbox set – Administrator › Firm › Client connection)`);
    else if (!to.length) log.push(`${c.name} ${r.year}: listing not emailed (no email address for the client)`);
    else { const E = listingEmail(r, c, firm); const xlsx = await require("./questionnaire").buildFor(r, c, firm, false); // no personal details in email
      const sent = await mail.send({ to, subject: E.subject, html: E.html, attachments: [{ name: `${r.year} Tax Questionnaire.xlsx`, type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buf: xlsx }] });
      done.push("emailed to " + sent.to.join(", ")); }
    if (!done.length) throw new Error("nothing could be sent");
  }
  const rm = o.remind || {}; r.organizer = { ...o, remind: { ...rm, every: rm.every || 4, last: now, count: (rm.count || 0) + 1, via: done.join("; ") } };
  const { id, ...data } = r; await store.put("returns", id, { ...data, id });
  log.push(`${c.name} ${r.year}: listing ${done.join(", ")}`); return { done };
}
async function listings(clients, returns, firm, log, now = Date.now()) {
  if (firm.orgRemind === false) return;
  for (const r of returns) {
    const o = r.organizer || {}; const rm = o.remind || {}; const c = clients.find((x) => x.id === r.clientId);
    if (!c || r.locked || rm.off || !(o.list || []).length) continue;
    if (platformOf(c) === "teams" && !c.team?.workflowUrl) continue;
    const every = (Number(rm.every) || 4) * 864e5; if (rm.last && now - rm.last < every - 3600e3) continue;
    try { await sendListing(r, c, firm, log, returns.filter((x) => x.clientId === c.id), now); }
    catch (e) { log.push(`${c.name} ${r.year}: listing not sent (${e.message})`); }
  }
}
app.http("listingSend", { methods: ["POST"], authLevel: "anonymous", route: "listing/{returnId}", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("teams.post")) throw new HttpError(403, "Your role can't send listings to clients.");
  const r = c.returns.find((x) => x.id === req.params.returnId); if (!r || !c.canSeeReturn(r)) throw new HttpError(404, "Return not found.");
  if (r.locked) throw new HttpError(403, "This tax year is locked.");
  const cl = c.clientById[r.clientId]; if (!cl) throw new HttpError(404, "Client not found.");
  const firm = (await store.get("settings", "firm"))?.data || {}; const log = [];
  const full = (await store.get("returns", r.id))?.data || r; // the stored copy, with every organizer detail
  try { const out = await sendListing({ ...full, id: r.id }, cl, firm, log, c.returns.filter((x) => x.clientId === cl.id)); if (out.nothing) throw new HttpError(400, "Nothing is outstanding – there's nothing to send.");
    return json(200, { ok: true, done: out.done, log, organizer: (await store.get("returns", r.id))?.data?.organizer }); }
  catch (e) { if (e instanceof HttpError) throw e; throw new HttpError(502, `The listing wasn't sent: ${e.message}`); }
}) });

// ---------- 3. the client's replies (Teams posts and emails) ----------
const LISTING = /(\d{4}) tax documents – (?:updated list|still needed)/;
// record one reply against the right return; returns the return, or null if it wasn't about the organizer
async function recordReply({ c, open, text, att, who, at, url, year, top, firm, log }) {
  let parsed = replies.parse(text, att.length);
  if (top && !parsed.answers.length && !parsed.docs.length && !att.length) return null; // ordinary conversation
  const ty = year || Number(text.match(/\b(20\d\d)\b/)?.[1]) || 0;
  const r = open.find((x) => x.year === ty) || (year ? null : open[0]); if (!r) return null;
  if (!parsed.answers.length && !parsed.docs.length && text.length > 2) {
    const o = r.organizer || {};
    const openQs = (o.qlist || []).map((q, i) => [i + 1, q]).filter(([n, q]) => !replies.qDone(q, o.q?.[n - 1]));
    const openDs = (o.list || []).map((d, i) => [i + 1, d]).filter(([n]) => !["received", "na"].includes(o.items?.[n - 1]?.s));
    const ai = !!process.env.ANTHROPIC_API_KEY && firm.ptAutoAI !== false && await usage.requireCredits().then(() => true, () => false);
    if (ai && (openQs.length || openDs.length)) { try { parsed = await replies.readWithAI(r, text, att, openQs, openDs); } catch (e) { log.push(`${c.name} ${r.year}: couldn't read a reply (${e.message})`); } }
  }
  const done = replies.apply(r, parsed, who, att, at);
  const rx = (r.organizer.replies || []).slice(-49); rx.push({ at, who, text: text.slice(0, 2000), files: att, done, url: url || "" }); r.organizer.replies = rx;
  const recv = parsed.docs.filter((d) => d.status === "received" && (r.organizer.list || [])[d.n - 1]);
  log.push(`${c.name} ${r.year}: reply from ${who}${done.length ? " – " + done.join(", ") : att.length ? ` – ${att.length} file${att.length === 1 ? "" : "s"}` : " – nothing to record"}`);
  return { r, done, item: recv.length === 1 ? recv[0].n - 1 : null };
}
function thanks(r, names, done) {
  const o = r.organizer;
  const needD = (o.list || []).filter((_, i) => !["received", "na"].includes(o.items?.[i]?.s)).length, needQ = (o.qlist || []).filter((q, i) => !replies.qDone(q, o.q?.[i])).length;
  const first = names.length > 1 ? names.slice(0, -1).join(", ") + " and " + names.at(-1) : names[0] || "";
  return [`Thank you${first ? ", " + first : ""}! Recorded for ${r.year}: ${[...new Set(done)].join(", ")}.`, needD || needQ ? `Still open: ${needD} document${needD === 1 ? "" : "s"} and ${needQ} question${needQ === 1 ? "" : "s"} – see the latest list.` : "Everything we asked for is in – thank you!"];
}
async function readReplies(c, rets, firm, log, now = Date.now()) {
  const t = c.team; if (!t?.teamId || !t?.channelId) return { hints: {}, files: 0 };
  const open = rets.filter((r) => !r.locked && (r.organizer?.list || r.organizer?.qlist || []).length).sort((a, b) => b.year - a.year);
  if (!open.length) return { hints: {}, files: 0 };
  const key = "teams-" + c.id; const seenRec = (await store.get("system", key))?.data || {};
  const since = seenRec.since || now - 7 * 864e5; const seen = new Set(seenRec.seen || []);
  let page;
  try { page = await graph.call(`/teams/${enc(t.teamId)}/channels/${enc(t.channelId)}/messages?$top=50&$expand=replies`); }
  catch (e) { log.push(`${c.name}: couldn't read Teams replies (${/403|forbidden|permission/i.test(e.message) ? "add the ChannelMessage.Read.All permission: run scripts/setup-teams.sh again" : e.message})`); return { hints: {}, files: 0 }; }
  const todo = [];
  for (const m of page.value || []) {
    const yr = (JSON.stringify(m.attachments || []) + (m.body?.content || "")).match(LISTING)?.[1];
    if (yr) { for (const rp of m.replies || []) todo.push({ m: rp, year: Number(yr) }); continue; }
    if (m.from?.user && Date.parse(m.createdDateTime) > since) todo.push({ m, year: null, top: true });
  }
  const hints = {}; const byRet = new Map(); let files = 0;
  for (const { m, year, top } of todo.sort((a, b) => Date.parse(a.m.createdDateTime) - Date.parse(b.m.createdDateTime))) {
    if (seen.has(m.id) || !m.from?.user || m.deletedDateTime || Date.parse(m.createdDateTime) <= since - 864e5 * (top ? 0 : 30)) continue;
    seen.add(m.id);
    const text = replies.strip(m.body?.content || ""); const att = (m.attachments || []).filter((x) => x.contentType === "reference" && x.name).map((x) => x.name);
    const got = await recordReply({ c, open, text, att, who: `${m.from.user.displayName || "Client"} (Teams)`, at: Date.parse(m.createdDateTime) || now, url: m.webUrl, year, top: top && !att.length, firm, log });
    if (!got) continue;
    for (const f of att) { hints[f.toLowerCase()] = { retId: got.r.id, item: got.item }; files++; }
    const e = byRet.get(got.r) || { who: new Set(), done: [] }; if (got.done.length) e.who.add(String(m.from.user.displayName || "").split(/[\s,]+/)[0]); e.done.push(...got.done); byRet.set(got.r, e);
  }
  for (const [r, e] of byRet) {
    const { id, ...data } = r; await store.put("returns", id, { ...data, id });
    if (e.done.length && firm.teamsAck !== false && t.workflowUrl) {
      try { await postWorkflow(t.workflowUrl, `${r.year} organizer updated`, thanks(r, [...e.who].filter(Boolean), e.done).join("\n")); } catch (err) { log.push(`${c.name} ${r.year}: thank-you not posted (${err.message})`); }
    }
  }
  await store.put("system", key, { since: Math.max(since, now - 864e5), seen: [...seen].slice(-1000), at: now });
  return { hints, files };
}
// email replies to the listing (and emails from a client that use the D / Q numbers or attach documents)
async function readMail(clients, returns, firm, log, now = Date.now()) {
  const hintsBy = {}; if (!(await mail.configured())) return hintsBy;
  const rec = (await store.get("system", "mailreplies"))?.data || {}; const since = rec.since || now - 3 * 864e5; const seen = new Set(rec.seen || []);
  let msgs; try { msgs = await mail.inbox(since - 3600e3); }
  catch (e) { log.push(`Couldn't read the client mailbox (${/403|refused|denied|forbidden/i.test(e.message) ? "add the Mail.Read permission: run scripts/setup-teams.sh again" : e.message})`); return hintsBy; }
  const me = (await mail.mailbox()).toLowerCase(); const byRet = new Map();
  for (const m of msgs) {
    if (seen.has(m.id)) continue; seen.add(m.id);
    const from = String(m.from?.emailAddress?.address || "").toLowerCase(); if (!from || from === me) continue;
    const c = clients.find((x) => emailsOf(x, returns.filter((r) => r.clientId === x.id)).includes(from)); if (!c) continue;
    const open = returns.filter((r) => r.clientId === c.id && !r.locked && (r.organizer?.list || r.organizer?.qlist || []).length).sort((a, b) => b.year - a.year); if (!open.length) continue;
    const year = Number(String(m.subject || "").match(LISTING)?.[1]) || null;
    const text = mail.replyText(m.body?.content || ""); let files = [];
    if (m.hasAttachments) { try { files = await mail.attachments(m.id); } catch (e) { log.push(`${c.name}: couldn't read the attachments of an email (${e.message})`); } }
    const got = await recordReply({ c, open, text, att: files.map((f) => f.name), who: `${m.from?.emailAddress?.name || from} (email)`, at: Date.parse(m.receivedDateTime) || now, url: m.webLink, year, top: !year, firm, log });
    if (!got) continue;
    // attachments go into the year's Client uploads folder, where the scan files them
    const yr = c.pt?.years?.[String(got.r.year)];
    if (files.length && yr?.itemId) { try { const drv = driveOf(c); if (!yr.inbox?.itemId) { const f = await drv.mkdir(yr.itemId, PT_IN); yr.inbox = { itemId: f.id, uri: uri(drv.drive, f.id), webUrl: f.webUrl || "", name: PT_IN }; const { id, ...data } = c; await store.put("clients", id, { ...data, id }); }
        for (const f of files) { const up = await drv.upload(yr.inbox.itemId, f.name, f.buf, { replace: false }); (hintsBy[c.id] = hintsBy[c.id] || {})[String(up.name || f.name).toLowerCase()] = { retId: got.r.id, item: got.item }; } }
      catch (e) { log.push(`${c.name} ${got.r.year}: email attachments not saved to ${PT_IN} (${e.message})`); } }
    const e = byRet.get(got.r) || { names: new Set(), done: [], last: null }; if (got.done.length) e.names.add(String(m.from?.emailAddress?.name || "").split(/[\s,]+/)[0]); e.done.push(...got.done); e.last = m.id; byRet.set(got.r, e);
  }
  for (const [r, e] of byRet) {
    const { id, ...data } = r; await store.put("returns", id, { ...data, id });
    if (e.done.length && firm.teamsAck !== false && e.last) { try { await mail.reply(e.last, thanks(r, [...e.names].filter(Boolean), e.done).map(esc).join("<br>")); } catch (err) { log.push(`${(clients.find((x) => x.id === r.clientId) || {}).name} ${r.year}: thank-you email not sent (${err.message})`); } }
  }
  await store.put("system", "mailreplies", { since: Math.max(since, now - 864e5), seen: [...seen].slice(-2000), at: now });
  return hintsBy;
}
async function runReplies(trigger) {
  const [clients, returns, settings] = await Promise.all([store.all("clients"), store.all("returns"), store.all("settings")]);
  const firm = settings.find((s) => s.id === "firm") || {}; const log = [];
  if (firm.teamsReplies === false || !graph.configured()) return { trigger, at: Date.now(), log: [firm.teamsReplies === false ? "Reading client replies is turned off (Administrator › Firm)." : "Microsoft 365 isn't set up on this server (scripts/setup-teams.sh)."] };
  const rescan = new Map();
  for (const c of clients) { if (!c.team?.channelId) continue; const rets = returns.filter((r) => r.clientId === c.id);
    try { const { hints, files } = await readReplies(c, rets, firm, log); if (files) rescan.set(c.id, hints); }
    catch (e) { log.push(`${c.name}: replies failed (${e.message})`); } }
  try { const byMail = await readMail(clients, await store.all("returns"), firm, log); for (const [id, h] of Object.entries(byMail)) rescan.set(id, { ...(rescan.get(id) || {}), ...h }); }
  catch (e) { log.push(`Email replies failed (${e.message})`); }
  if (firm.scanNightly !== false) for (const [id, hints] of rescan) { const c = (await store.all("clients")).find((x) => x.id === id); if (!c?.pt) continue;
    try { await scanClient(c, (await store.all("returns")).filter((r) => r.clientId === c.id), firm, log, hints); } catch (e) { log.push(`${c.name}: filing reply attachments failed (${e.message})`); } }
  const out = { trigger, at: Date.now(), log: log.slice(-200) }; if (log.length) await store.put("system", "teamsreplies", out); return out;
}
app.timer("teamsReplies", { schedule: process.env.REPLIES_SCHEDULE || "0 20 * * * *", handler: async (t, ctx) => { try { await runReplies("hourly"); } catch (e) { ctx.error?.(e); } } });
app.http("teamsRepliesRun", { methods: ["GET", "POST"], authLevel: "anonymous", route: "teams-replies", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("admin.firm") && !c.can("teams.use")) throw new HttpError(403, "Your role can't read client replies.");
  if (req.method === "POST") return json(200, await runReplies("manual"));
  return json(200, (await store.get("system", "teamsreplies"))?.data || { log: [] });
}) });

async function runNightly(trigger) {
  const [clients, returns, settings] = await Promise.all([store.all("clients"), store.all("returns"), store.all("settings")]);
  const firm = settings.find((s) => s.id === "firm") || {}; const log = [];
  if (firm.scanNightly !== false) {
    for (const c of clients) { if (!c.pt) continue; try {
      let hints = {}; if (firm.teamsReplies !== false && c.team?.channelId && graph.configured()) hints = (await readReplies(c, returns.filter((r) => r.clientId === c.id), firm, log)).hints;
      await scanClient(c, (await store.all("returns")).filter((r) => r.clientId === c.id), firm, log, hints); } catch (e) { log.push(`${c.name}: scan failed (${e.message})`); } }
  } else log.push("Nightly scan is turned off (Administrator › Firm).");
  await listings(clients, await store.all("returns"), firm, log);
  const out = { trigger, at: Date.now(), log: log.slice(-200) }; await store.put("system", "nightly", out); return out;
}
app.timer("nightlyScan", { schedule: process.env.NIGHTLY_SCHEDULE || "0 5 6 * * *", handler: async (t, ctx) => { try { const r = await runNightly("nightly"); ctx.log?.(`nightly: ${r.log.length} entries`); } catch (e) { ctx.error?.(e); } } });
app.http("nightlyRun", { methods: ["GET", "POST"], authLevel: "anonymous", route: "nightly", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can run the nightly scan.");
  if (req.method === "POST") return json(200, await runNightly("manual"));
  return json(200, (await store.get("system", "nightly"))?.data || { log: [] });
}) });

// ---------- 4. lock / unlock a tax year's client files (Teams retention label, Dropbox file locks, Google read-only restriction) ----------
// Read-only is applied with a Microsoft 365 retention label that marks items as a locked record. Create and publish the label
// once in Microsoft Purview (see README); its name goes in LOCK_RETENTION_LABEL or Administrator › Firm (lockLabel).
async function labelAll(driveId, folderId, label, lock, out) {
  for (const it of await drives.forDrive(driveId).children(folderId)) {
    if (it.folder) { await labelAll(driveId, it.id, label, lock, out); continue; }
    try {
      if (lock) await graph.call(`/drives/${enc(driveId)}/items/${enc(it.id)}/retentionLabel`, { method: "PATCH", body: { name: label } });
      else await graph.call(`/drives/${enc(driveId)}/items/${enc(it.id)}/retentionLabel`, { method: "DELETE" });
      out.done++;
    } catch (e) { out.failed++; out.error = out.error || e.message; }
  }
}
app.http("lockYear", { methods: ["POST"], authLevel: "anonymous", route: "lock", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); const b = await req.json().catch(() => ({}));
  const r = c.returns.find((x) => x.id === b.returnId); if (!r || !c.canSeeReturn(r)) throw new HttpError(404, "Return not found.");
  if (!c.can("returns.finalize")) throw new HttpError(403, "Your role can't lock or unlock tax years.");
  const lock = !!b.lock; const cl = c.clientById[r.clientId] || {};
  const next = { ...r }; if (lock) next.locked = r.locked || { at: Date.now(), by: c.me?.name || c.email }; else delete next.locked;
  { const { id, ...data } = next; await store.put("returns", id, { ...data, id }); }
  const yr = cl.pt?.years?.[String(r.year)]; const plat = platformOf(cl); const P = drives.PLATFORMS[plat];
  if (!yr) return json(200, { ok: true, message: "This return has no Power Tax folder for the client yet, so only Power Tax was locked." });
  let drv; try { drv = drives.forDrive(cl.pt.driveId); } catch { return json(200, { ok: true, message: `${P} isn't set up on this server, so the client's files weren't changed.` }); }
  const firm = (await store.all("settings")).find((s) => s.id === "firm") || {};
  const label = firm.lockLabel || process.env.LOCK_RETENTION_LABEL || "Power Tax Locked";
  let out = { done: 0, failed: 0 };
  if (plat === "teams") await labelAll(cl.pt.driveId, yr.itemId, label, lock, out);
  else if (drv.lock) out = await drv.lock(yr.itemId, lock);
  else return json(200, { ok: true, message: `${P} has no file locking, so the files in the client's folder weren't changed – the year is locked in Power Tax.` });
  const message = out.failed ? `${out.done} file${out.done === 1 ? "" : "s"} ${lock ? "locked" : "unlocked"}; ${out.failed} couldn't be (${out.error}). ${plat === "teams" && /label|retention|not found|invalid/i.test(out.error || "") ? `Check that the retention label “${label}” exists and is published to SharePoint (README › Locking Teams files).` : plat === "dropbox" ? "File locking needs a Dropbox plan that includes it." : ""}`
    : `${out.done} ${P} file${out.done === 1 ? "" : "s"} ${lock ? "set to read only" : "editable again"}.`;
  return json(200, { ok: !out.failed, message, ...out });
}) });
module.exports = { runNightly, listingText, listingEmail, stillNeededFile, parseStillNeeded, sendListing, emailsOf, clientLinks };
