// Nightly work on every client's Teams channel (after midnight, US Central) and the organizer listings:
//  1. New files the client put in "Power Tax › <year> › Client uploads" (or anywhere else in the channel's Files (the channel root, the Power Tax folder, a year folder, or
//     a section folder) are read by Claude, moved into the right "Power Tax › <year> › <section>" folder, added to the
//     return's documents (Power Tax then places the amounts on the return when the return is opened), and checked off
//     against the organizer's document requests with a date stamp. "00 Permanent information" is never touched.
//  2. Every 4 days an updated listing (documents still needed, questions to answer, files received) is posted to the
//     client's channel, until an administrator turns it off or the tax year is locked.
//  3. Every hour, the client's replies to the listing in Teams are read: answers to the numbered questions (Q1, Q2 …) and
//     responses to the numbered document requests (D1, D2 …) update the organizer and are checked off with a date stamp;
//     files attached to a reply are filed (step 1) and linked to the request they answer. A short thank-you is posted.
//     Needs the Graph application permission ChannelMessage.Read.All (scripts/setup-teams.sh).
// Locked tax years are skipped. Firm switches (Administrator › Firm): scanNightly, orgRemind.
//   POST /api/lock {returnId, lock}  locks / unlocks the year's Teams files (retention label, see lockLabel below)
//   POST /api/nightly                runs the nightly work now (administrators)
const { app } = require("@azure/functions");
const store = require("../lib/store");
const graph = require("../lib/graph");
const usage = require("../lib/usage");
const replies = require("../lib/replies");
const PT_IN = "Client uploads", PT_PERM = "00 Permanent information";
const PERM_DOC = /driver|licen[cs]e|state id|\bid card|passport|birth cert|social security card|ss card|voided|void check|bank letter|direct deposit/i;
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const enc = encodeURIComponent;
const PERM = /^00 permanent information$/i, OUT = /^10 from your preparer$/i;
const OFFICE = /\.(docx?|xlsx?|pptx?|rtf|odt|ods|odp)$/i, TEXT = /\.(txt|csv|tsv|json|md|xml|html?)$/i, IMG = /\.(png|jpe?g|gif|webp)$/i;
const MAX_READ = 15 * 1024 * 1024;
const stamp = () => Date.now();
const WORKFLOW_HOST = /(^|\.)(logic\.azure\.com|powerplatform\.com|powerautomate\.com|azure-apihub\.net)$/i;

const kids = (driveId, itemId) => graph.all(`/drives/${enc(driveId)}/items/${enc(itemId)}/children?$select=id,name,size,folder,file,webUrl,createdDateTime&$top=200`);
const uri = (d, id) => `file:///${d}/${id}`;
const idOf = (u) => String(u || "").split("/").pop();

// ---------- read a file for Claude ----------
async function contentOf(driveId, it) {
  if ((it.size || 0) > MAX_READ) return { note: "too large to read" };
  const office = OFFICE.test(it.name);
  const r = await graph.call(`/drives/${enc(driveId)}/items/${enc(it.id)}/content${office ? "?format=pdf" : ""}`, { raw: true });
  const buf = Buffer.from(await r.arrayBuffer());
  if (office || /\.pdf$/i.test(it.name) || it.file?.mimeType === "application/pdf") return { pdfs: [buf.toString("base64")] };
  if (IMG.test(it.name)) return { images: [{ type: it.file?.mimeType || "image/jpeg", data: buf.toString("base64") }] };
  if (TEXT.test(it.name) || String(it.file?.mimeType || "").startsWith("text/")) return { text: buf.toString("utf8").slice(0, 60000) };
  return { note: "file type not readable" };
}
async function classify(r, it, sections, requests, read) {
  const { callClaude } = require("./ai");
  const prompt = `A client of a CPA firm put this file in their Teams channel for their ${r.year} ${r.form} tax return. File name: "${it.name}".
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
  const d = pt.driveId;
  const open = rets.filter((r) => !r.locked && pt.years?.[String(r.year)]).sort((a, b) => b.year - a.year);
  if (!open.length) return;
  const known = new Set(); rets.forEach((r) => (r.docs || []).forEach((x) => x.remoteUri && known.add(x.remoteUri)));
  // loose files: channel root, Power Tax folder, and each open year's folder (not yet in a section)
  const loose = [];
  const chanId = c.folder?.itemId || idOf(c.folder?.uri);
  if (chanId) for (const it of await kids(d, chanId).catch(() => [])) if (it.file) loose.push({ it, r: open[0] });
  for (const it of await kids(d, pt.root.itemId).catch(() => [])) if (it.file) loose.push({ it, r: open[0] });
  for (const r of open) { const yr = pt.years[String(r.year)]; for (const it of await kids(d, yr.itemId).catch(() => [])) if (it.file) loose.push({ it, r }); }
  // each open year's "Client uploads" folder (created here if the year was set up before it existed)
  let saveClient = false;
  for (const r of open) { const yr = pt.years[String(r.year)];
    if (!yr.inbox?.itemId) { try { const ex = (await kids(d, yr.itemId)).find((x) => x.folder && x.name.toLowerCase() === PT_IN.toLowerCase())
        || await graph.call(`/drives/${enc(d)}/items/${enc(yr.itemId)}/children`, { method: "POST", body: { name: PT_IN, folder: {}, "@microsoft.graph.conflictBehavior": "fail" } });
      yr.inbox = { itemId: ex.id, uri: uri(d, ex.id), webUrl: ex.webUrl || "", name: PT_IN }; saveClient = true; } catch (e) { log.push(`${c.name} ${r.year}: couldn't create ${PT_IN} (${e.message})`); continue; } }
    for (const it of await kids(d, yr.inbox.itemId).catch(() => [])) if (it.file) loose.push({ it, r }); }
  if (saveClient) { const { id, ...data } = c; await store.put("clients", id, { ...data, id }); }
  // files already in section folders that Power Tax hasn't seen
  const placed = [];
  for (const r of open) { const yr = pt.years[String(r.year)];
    for (const [sec, f] of Object.entries(yr.secs || {})) for (const it of await kids(d, f.itemId).catch(() => [])) if (it.file && !known.has(uri(d, it.id))) placed.push({ it, r, sec }); }
  const changed = new Set();
  const ai = !!process.env.ANTHROPIC_API_KEY && firm.ptAutoAI !== false && await usage.requireCredits().then(() => true, () => false);
  for (const job of [...loose.map((x) => ({ ...x, move: true })), ...placed]) {
    const h = hints[String(job.it.name).toLowerCase()]; if (h && job.move) { const hr = open.find((x) => x.id === h.retId); if (hr) job.r = hr; } // a file attached to a reply belongs to that reply's year
    const { it, r } = job; const yr = pt.years[String(r.year)]; const sections = Object.keys(yr.secs || {}); if (!sections.length) continue;
    const list = r.organizer?.list || []; const items = r.organizer?.items || {};
    const requests = list.map((t, i) => [i, t]).filter(([i]) => !["received", "na"].includes(items[i]?.s));
    // the taxpayer's completed Excel questionnaire
    if (job.move && /\.xlsx$/i.test(it.name) && (it.size || 0) < MAX_READ) {
      let q = null; try { const res = await graph.call(`/drives/${enc(d)}/items/${enc(it.id)}/content`, { raw: true }); q = await require("./questionnaire").readBuffer(Buffer.from(await res.arrayBuffer())); } catch {}
      if (q) { const qr = open.find((x) => x.id === q.returnId) || open.find((x) => x.year === q.year) || r; const qyr = pt.years[String(qr.year)]; const qsecs = Object.keys(qyr.secs || {}); const last = qsecs[qsecs.length - 1];
        const done = replies.apply(qr, q, "Client (questionnaire)", [], stamp()); const inf = replies.applyInfo(qr, q.info, "The questionnaire");
        try { await graph.call(`/drives/${enc(d)}/items/${enc(it.id)}?@microsoft.graph.conflictBehavior=rename`, { method: "PATCH", body: { parentReference: { id: qyr.secs[last].itemId } } }); } catch (e) { log.push(`${c.name}: couldn't move ${it.name} (${e.message})`); }
        qr.docs = [...(qr.docs || []), { id: "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6), name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", ptSection: last, addedAt: stamp(), scannedAt: stamp(), questionnaire: true, ai: { docType: "Tax questionnaire", summary: `${done.length} organizer items, ${inf.filled.length} personal details`, at: stamp() } }];
        const rx = (qr.organizer.replies || []).slice(-49); rx.push({ at: stamp(), who: "Client (questionnaire)", text: `Excel questionnaire: ${it.name}`, files: [it.name], done: [...done, ...(inf.filled.length ? [`filled ${inf.filled.join(", ")}`] : [])] }); qr.organizer.replies = rx;
        known.add(uri(d, it.id)); changed.add(qr); log.push(`${c.name} ${qr.year}: questionnaire ${it.name} read – ${done.length} organizer items${inf.filled.length ? `, ${inf.filled.length} personal details` : ""}${inf.diff.length ? `, ${inf.diff.length} to check` : ""} → ${last}`); continue; }
    }
    let cls = { folder: null, docType: "", summary: "", request: null };
    const options = job.move && pt.perm?.itemId ? [...sections, PT_PERM] : sections; // identity and bank records go to Permanent information
    if (ai) { try { cls = await classify(r, it, options, requests, await contentOf(d, it)); } catch (e) { log.push(`${c.name}: couldn't read ${it.name} (${e.message})`); } }
    let sec = job.sec || options[(Number(cls.folder) || 0) - 1] || (job.move && pt.perm?.itemId && PERM_DOC.test(`${it.name} ${cls.docType || ""}`) ? PT_PERM : guessSection(sections, it.name));
    if (job.move) {
      try { await graph.call(`/drives/${enc(d)}/items/${enc(it.id)}?@microsoft.graph.conflictBehavior=rename`, { method: "PATCH", body: { parentReference: { id: sec === PT_PERM ? pt.perm.itemId : yr.secs[sec].itemId } } }); }
      catch (e) { log.push(`${c.name}: couldn't move ${it.name} (${e.message})`); continue; }
    }
    let personal = null;
    if (sec === PT_PERM && ai) { try { personal = await readPersonal(r, it, await contentOf(d, it)); const inf = replies.applyInfo(r, personal.info, it.name);
        personal.filled = inf.filled; if (inf.filled.length) { r.organizer = { ...(r.organizer || {}), infoChanged: stamp() }; log.push(`${c.name} ${r.year}: from ${it.name} – ${inf.filled.join(", ")}${inf.diff.length ? ` (${inf.diff.length} to check)` : ""}`); } }
      catch (e) { log.push(`${c.name}: couldn't read ${it.name} (${e.message})`); } }
    const doc = { id: "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6), name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", ptSection: sec,
      addedAt: stamp(), pendingAI: !personal, scannedAt: stamp(), ...(personal ? { ai: { docType: personal.docType || cls.docType || "ID / bank record", summary: personal.filled?.length ? "Filled: " + personal.filled.join(", ") : "", at: stamp() } } : cls.docType ? { ai: { docType: cls.docType, summary: cls.summary || "", taxYear: cls.taxYear || null, at: stamp() } } : {}) };
    r.docs = [...(r.docs || []), doc]; known.add(doc.remoteUri);
    const ri = h && h.retId === r.id && h.item !== null ? h.item : cls.request === null || cls.request === undefined ? -1 : Number(cls.request);
    const fromReply = items[ri]?.src === "teams" && items[ri]?.s === "received" && !items[ri]?.docId; // checked off by the client's reply: link the file
    if (ri >= 0 && list[ri] && (!["received", "na"].includes(items[ri]?.s) || fromReply)) {
      r.organizer = { ...(r.organizer || {}), items: { ...items, [ri]: { ...(items[ri] || {}), s: "received", ...(fromReply ? {} : { at: stamp(), by: "Client (Teams)" }), src: "teams", docId: doc.id, docName: doc.name } } }; doc.orgItem = ri;
    }
    changed.add(r); log.push(`${c.name} ${r.year}: ${it.name} → ${sec}${doc.orgItem !== undefined ? ` (checked off “${list[doc.orgItem]}”)` : ""}`);
  }
  for (const r of changed) if (r.organizer?.infoChanged && r.organizer?.xlsx?.itemId && !(r.docs || []).some((x) => x.questionnaire)) {
    try { r.organizer.xlsx = await require("./questionnaire").placeInTeams(r, c, firm); delete r.organizer.infoChanged; log.push(`${c.name} ${r.year}: questionnaire updated with the new details`); } catch {} }
  for (const r of changed) { r.lastScan = stamp(); const { id, ...data } = r; await store.put("returns", id, { ...data, id }); }
}

// ---------- 2. the 4-day listing ----------
const esc = (v) => String(v ?? "").replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
function listingText(r, c, firm) { // only what is still outstanding
  const o = r.organizer || {}; const list = o.list || []; const qs = o.qlist || [];
  const st = (i) => o.items?.[i]?.s;
  const need = list.map((t, i) => [t, i]).filter(([, i]) => !["received", "na"].includes(st(i)));
  const openQ = qs.map((m, i) => [m, i]).filter(([m, i]) => !replies.qDone(m, o.q?.[i]));
  const day = (t) => new Date(t || Date.now()).toLocaleDateString("en-US", { timeZone: "America/Chicago" });
  const lines = [`${r.year} tax documents – still needed from ${c.name}`, `${need.length} document${need.length === 1 ? "" : "s"} and ${openQ.length} question${openQ.length === 1 ? "" : "s"} outstanding · as of ${day()}`, ""];
  if (need.length) { lines.push(`Documents still needed (${need.length}):`); need.forEach(([t, i]) => lines.push(`D${i + 1}. ${t}${o.items?.[i]?.note ? `  (${o.items[i].note})` : ""}`)); lines.push(""); }
  if (openQ.length) { lines.push(`Questions to answer (${openQ.length}):`); openQ.forEach(([m, i]) => { const a = o.q?.[i]; lines.push(`Q${i + 1}. ${m.q} ${m.type === "text" ? "(please explain)" : m.req === "always" ? "(Yes / No / N/A, and please explain)" : m.req === "never" ? "(Yes / No / N/A)" : "(Yes / No / N/A – explain if Yes)"}${a?.a ? `  – you said ${a.a}; please add details` : ""}`); }); lines.push(""); }
  if (need.length || openQ.length) lines.push(
    `How to send them: upload your documents and your completed questionnaire to the Files tab of this channel › Power Tax › ${r.year} › ${PT_IN}.`,
    `Your Excel questionnaire is in Power Tax › ${r.year} › 10 From your preparer › ${r.year} Tax Questionnaire.xlsx – it also asks for birth dates, driver's license or state ID, and bank details for a direct-deposit refund.`,
    "Or reply to this post: attach documents and type the numbers, one per line, for example:",
    ...replies.examples(need.map(([, i]) => i + 1), openQ.map(([, i]) => i + 1)).map((x) => "   " + x),
    "Your organizer is updated within the hour.", "");
  lines.push(firm.name || "");
  return { subject: `${r.year} tax documents – still needed`, text: lines.join("\n"), outstanding: need.length + openQ.length };
}
async function postWorkflow(url, subject, text) {
  let host = ""; try { const u = new URL(url); if (u.protocol === "https:") host = u.hostname; } catch {}
  if (!host || !WORKFLOW_HOST.test(host)) throw new Error("no valid Teams Workflow link for this channel");
  const card = { type: "message", attachments: [{ contentType: "application/vnd.microsoft.card.adaptive", content: { $schema: "http://adaptivecards.io/schemas/adaptive-card.json", type: "AdaptiveCard", version: "1.4",
    body: [{ type: "TextBlock", text: subject, weight: "Bolder", size: "Medium", wrap: true }, { type: "TextBlock", text: text.slice(0, 20000), wrap: true }] } }] };
  const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(card), signal: AbortSignal.timeout(30000) });
  if (!res.ok) throw new Error(`the Teams Workflow didn't accept the message (${res.status})`);
}
async function listings(clients, returns, firm, log, now = Date.now()) {
  if (firm.orgRemind === false) return;
  for (const r of returns) {
    const o = r.organizer || {}; const rm = o.remind || {}; const c = clients.find((x) => x.id === r.clientId);
    if (!c || r.locked || rm.off || !(o.list || []).length || !c.team?.workflowUrl) continue;
    const every = (Number(rm.every) || 4) * 864e5; if (rm.last && now - rm.last < every - 3600e3) continue;
    const L = listingText(r, c, firm); if (!L.outstanding) continue; // nothing left to ask for
    if (!o.xlsx?.itemId && c.pt?.years?.[String(r.year)]?.out?.itemId) { try { o.xlsx = await require("./questionnaire").placeInTeams(r, c, firm); log.push(`${c.name} ${r.year}: questionnaire put in 10 From your preparer`); } catch (e) { log.push(`${c.name} ${r.year}: questionnaire not placed (${e.message})`); } }
    try { await postWorkflow(c.team.workflowUrl, L.subject, L.text);
      const next = { ...r, organizer: { ...o, remind: { ...rm, every: rm.every || 4, last: now, count: (rm.count || 0) + 1 } } }; const { id, ...data } = next; await store.put("returns", id, { ...data, id });
      log.push(`${c.name} ${r.year}: listing posted`); }
    catch (e) { log.push(`${c.name} ${r.year}: listing not posted (${e.message})`); }
  }
}

// ---------- 3. the client's replies in Teams ----------
const LISTING = /(\d{4}) tax documents – (?:updated list|still needed)/;
async function readReplies(c, rets, firm, log, now = Date.now()) {
  const t = c.team; if (!t?.teamId || !t?.channelId) return { hints: {}, files: 0 };
  const open = rets.filter((r) => !r.locked && (r.organizer?.list || r.organizer?.qlist || []).length).sort((a, b) => b.year - a.year);
  if (!open.length) return { hints: {}, files: 0 };
  const key = "teams-" + c.id; const seenRec = (await store.get("system", key))?.data || {};
  const since = seenRec.since || now - 7 * 864e5; const seen = new Set(seenRec.seen || []);
  let page;
  try { page = await graph.call(`/teams/${enc(t.teamId)}/channels/${enc(t.channelId)}/messages?$top=50&$expand=replies`); }
  catch (e) { log.push(`${c.name}: couldn't read Teams replies (${/403|forbidden|permission/i.test(e.message) ? "add the ChannelMessage.Read.All permission: run scripts/setup-teams.sh again" : e.message})`); return { hints: {}, files: 0 }; }
  // replies to a listing post, and new top-level messages that use the D / Q numbers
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
    let parsed = replies.parse(text, att.length);
    if (top && !parsed.answers.length && !parsed.docs.length) continue; // ordinary channel conversation
    const ty = year || Number(text.match(/\b(20\d\d)\b/)?.[1]) || 0;
    const r = open.find((x) => x.year === ty) || (year ? null : open[0]); if (!r) continue;
    const who = `${m.from.user.displayName || "Client"} (Teams)`;
    if (!parsed.answers.length && !parsed.docs.length && text.length > 2) {
      const o = r.organizer || {};
      const openQs = (o.qlist || []).map((q, i) => [i + 1, q]).filter(([n, q]) => !replies.qDone(q, o.q?.[n - 1]));
      const openDs = (o.list || []).map((d, i) => [i + 1, d]).filter(([n]) => !["received", "na"].includes(o.items?.[n - 1]?.s));
      const ai = !!process.env.ANTHROPIC_API_KEY && firm.ptAutoAI !== false && await usage.requireCredits().then(() => true, () => false);
      if (ai && (openQs.length || openDs.length)) { try { parsed = await replies.readWithAI(r, text, att, openQs, openDs); } catch (e) { log.push(`${c.name} ${r.year}: couldn't read a reply (${e.message})`); } }
    }
    const done = replies.apply(r, parsed, who, att, Date.parse(m.createdDateTime) || now);
    const rx = (r.organizer.replies || []).slice(-49); rx.push({ at: Date.parse(m.createdDateTime) || now, who, text: text.slice(0, 2000), files: att, done, url: m.webUrl || "" }); r.organizer.replies = rx;
    const recv = parsed.docs.filter((d) => d.status === "received" && (r.organizer.list || [])[d.n - 1]);
    for (const f of att) { hints[f.toLowerCase()] = { retId: r.id, item: recv.length === 1 ? recv[0].n - 1 : null }; files++; }
    const e = byRet.get(r) || { who: new Set(), done: [] }; if (done.length) e.who.add(String(m.from.user.displayName || "").split(/[\s,]+/)[0]); e.done.push(...done); byRet.set(r, e);
    log.push(`${c.name} ${r.year}: reply from ${who}${done.length ? " – " + done.join(", ") : att.length ? ` – ${att.length} file${att.length === 1 ? "" : "s"}` : " – nothing to record"}`);
  }
  for (const [r, e] of byRet) {
    const { id, ...data } = r; await store.put("returns", id, { ...data, id });
    if (e.done.length && firm.teamsAck !== false && t.workflowUrl) {
      const o = r.organizer;
      const needD = (o.list || []).filter((_, i) => !["received", "na"].includes(o.items?.[i]?.s)).length, needQ = (o.qlist || []).filter((q, i) => !replies.qDone(q, o.q?.[i])).length;
      const names = [...e.who].filter(Boolean); const first = names.length > 1 ? names.slice(0, -1).join(", ") + " and " + names.at(-1) : names[0] || "";
      const text = [`Thank you${first ? ", " + first : ""}! Recorded for ${r.year}: ${[...new Set(e.done)].join(", ")}.`, needD || needQ ? `Still open: ${needD} document${needD === 1 ? "" : "s"} and ${needQ} question${needQ === 1 ? "" : "s"} – see the latest list.` : "Everything we asked for is in – thank you!"].join("\n");
      try { await postWorkflow(t.workflowUrl, `${r.year} organizer updated`, text); } catch (err) { log.push(`${c.name} ${r.year}: thank-you not posted (${err.message})`); }
    }
  }
  await store.put("system", key, { since: Math.max(since, now - 864e5), seen: [...seen].slice(-1000), at: now });
  return { hints, files };
}
async function runReplies(trigger) {
  const [clients, returns, settings] = await Promise.all([store.all("clients"), store.all("returns"), store.all("settings")]);
  const firm = settings.find((s) => s.id === "firm") || {}; const log = [];
  if (firm.teamsReplies === false || !graph.configured()) return { trigger, at: Date.now(), log: [firm.teamsReplies === false ? "Reading Teams replies is turned off (Administrator › Firm)." : "Teams sync isn't set up on this server."] };
  for (const c of clients) { if (!c.team?.channelId) continue; const rets = returns.filter((r) => r.clientId === c.id);
    try { const { hints, files } = await readReplies(c, rets, firm, log);
      if (files && c.pt && firm.scanNightly !== false) await scanClient(c, (await store.all("returns")).filter((r) => r.clientId === c.id), firm, log, hints); }
    catch (e) { log.push(`${c.name}: replies failed (${e.message})`); } }
  const out = { trigger, at: Date.now(), log: log.slice(-200) }; if (log.length) await store.put("system", "teamsreplies", out); return out;
}
app.timer("teamsReplies", { schedule: process.env.REPLIES_SCHEDULE || "0 20 * * * *", handler: async (t, ctx) => { try { await runReplies("hourly"); } catch (e) { ctx.error?.(e); } } });
app.http("teamsRepliesRun", { methods: ["GET", "POST"], authLevel: "anonymous", route: "teams-replies", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("admin.firm") && !c.can("teams.use")) throw new HttpError(403, "Your role can't read Teams replies.");
  if (req.method === "POST") return json(200, await runReplies("manual"));
  return json(200, (await store.get("system", "teamsreplies"))?.data || { log: [] });
}) });

async function runNightly(trigger) {
  const [clients, returns, settings] = await Promise.all([store.all("clients"), store.all("returns"), store.all("settings")]);
  const firm = settings.find((s) => s.id === "firm") || {}; const log = [];
  if (firm.scanNightly !== false && graph.configured()) {
    for (const c of clients) { if (!c.pt) continue; try {
      let hints = {}; if (firm.teamsReplies !== false && c.team?.channelId) hints = (await readReplies(c, returns.filter((r) => r.clientId === c.id), firm, log)).hints;
      await scanClient(c, (await store.all("returns")).filter((r) => r.clientId === c.id), firm, log, hints); } catch (e) { log.push(`${c.name}: scan failed (${e.message})`); } }
  } else log.push(firm.scanNightly === false ? "Nightly scan is turned off (Administrator › Firm)." : "Teams sync isn't set up on this server.");
  await listings(clients, await store.all("returns"), firm, log);
  const out = { trigger, at: Date.now(), log: log.slice(-200) }; await store.put("system", "nightly", out); return out;
}
app.timer("nightlyScan", { schedule: process.env.NIGHTLY_SCHEDULE || "0 5 6 * * *", handler: async (t, ctx) => { try { const r = await runNightly("nightly"); ctx.log?.(`nightly: ${r.log.length} entries`); } catch (e) { ctx.error?.(e); } } });
app.http("nightlyRun", { methods: ["GET", "POST"], authLevel: "anonymous", route: "nightly", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can run the nightly scan.");
  if (req.method === "POST") return json(200, await runNightly("manual"));
  return json(200, (await store.get("system", "nightly"))?.data || { log: [] });
}) });

// ---------- 3. lock / unlock a tax year's Teams files ----------
// Read-only is applied with a Microsoft 365 retention label that marks items as a locked record. Create and publish the label
// once in Microsoft Purview (see README); its name goes in LOCK_RETENTION_LABEL or Administrator › Firm (lockLabel).
async function labelAll(driveId, folderId, label, lock, out) {
  for (const it of await kids(driveId, folderId)) {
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
  const yr = cl.pt?.years?.[String(r.year)];
  if (!yr || !graph.configured()) return json(200, { ok: true, message: yr ? "Teams sync isn't set up on this server, so the Teams files weren't changed." : "This return has no Power Tax folder in Teams." });
  const firm = (await store.all("settings")).find((s) => s.id === "firm") || {};
  const label = firm.lockLabel || process.env.LOCK_RETENTION_LABEL || "Power Tax Locked";
  const out = { done: 0, failed: 0 }; await labelAll(cl.pt.driveId, yr.itemId, label, lock, out);
  const message = out.failed ? `${out.done} Teams file${out.done === 1 ? "" : "s"} ${lock ? "locked" : "unlocked"}; ${out.failed} couldn't be (${out.error}). ${/label|retention|not found|invalid/i.test(out.error || "") ? `Check that the retention label “${label}” exists and is published to SharePoint (README › Locking Teams files).` : ""}`
    : `${out.done} Teams file${out.done === 1 ? "" : "s"} ${lock ? "set to read only" : "editable again"}.`;
  return json(200, { ok: !out.failed, message, ...out });
}) });
module.exports = { runNightly, listingText };
