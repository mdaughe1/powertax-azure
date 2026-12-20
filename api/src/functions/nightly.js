// Nightly work on every client's Teams channel (after midnight, US Central) and the organizer listings:
//  1. New files the client put anywhere in the channel's Files (the channel root, the Power Tax folder, a year folder, or
//     a section folder) are read by Claude, moved into the right "Power Tax › <year> › <section>" folder, added to the
//     return's documents (Power Tax then places the amounts on the return when the return is opened), and checked off
//     against the organizer's document requests with a date stamp. "00 Permanent information" is never touched.
//  2. Every 4 days an updated listing (documents still needed, questions to answer, files received) is posted to the
//     client's channel, until an administrator turns it off or the tax year is locked.
// Locked tax years are skipped. Firm switches (Administrator › Firm): scanNightly, orgRemind.
//   POST /api/lock {returnId, lock}  locks / unlocks the year's Teams files (retention label, see lockLabel below)
//   POST /api/nightly                runs the nightly work now (administrators)
const { app } = require("@azure/functions");
const store = require("../lib/store");
const graph = require("../lib/graph");
const usage = require("../lib/usage");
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
Choose the folder it belongs in, from exactly this list:
${sections.map((s, i) => `${i + 1}. ${s}`).join("\n")}
Then say which of the client's outstanding document requests (if any) it satisfies:
${requests.length ? requests.map(([i, t]) => `#${i}: ${t}`).join("\n") : "(none outstanding)"}
Return JSON only: {"folder": <number from the folder list>, "docType": "short type such as W-2, 1099-INT, 1098, K-1, bank statement", "taxYear": 2025 or null, "summary": "one sentence", "request": <request # it satisfies, or null>}`;
  const msg = await callClaude({ prompt, images: read.images, pdfs: read.pdfs }, 5 * 60000);
  const t = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("");
  const m = t.match(/\{[\s\S]*\}/); if (!m) throw new Error("Claude didn't return a classification.");
  return JSON.parse(m[0]);
}
// keyword fallback when AI isn't available
function guessSection(sections, name) {
  const t = name.toLowerCase(); const pick = (re) => sections.find((s) => re.test(s.toLowerCase()));
  return (/1095-?a/.test(t) && pick(/health/)) || (/1099-?(da|b)|crypto|brokerage/.test(t) && pick(/investment/)) || (/w-?2|1099|k-?1|ssa/.test(t) && pick(/income/)) ||
    (/1098|property tax|charit|donat|medical/.test(t) && pick(/deduction/)) || (/bank|statement/.test(t) && pick(/bank/)) || (/estimat|1040-?es/.test(t) && pick(/estimated/)) ||
    (/notice|letter|irs|cp\d/.test(t) && pick(/letters/)) || sections[sections.length - 1];
}

// ---------- 1. scan one client ----------
async function scanClient(c, rets, firm, log) {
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
  // files already in section folders that Power Tax hasn't seen
  const placed = [];
  for (const r of open) { const yr = pt.years[String(r.year)];
    for (const [sec, f] of Object.entries(yr.secs || {})) for (const it of await kids(d, f.itemId).catch(() => [])) if (it.file && !known.has(uri(d, it.id))) placed.push({ it, r, sec }); }
  const changed = new Set();
  const ai = !!process.env.ANTHROPIC_API_KEY && firm.ptAutoAI !== false && await usage.requireCredits().then(() => true, () => false);
  for (const job of [...loose.map((x) => ({ ...x, move: true })), ...placed]) {
    const { it, r } = job; const yr = pt.years[String(r.year)]; const sections = Object.keys(yr.secs || {}); if (!sections.length) continue;
    const list = r.organizer?.list || []; const items = r.organizer?.items || {};
    const requests = list.map((t, i) => [i, t]).filter(([i]) => !["received", "na"].includes(items[i]?.s));
    let cls = { folder: null, docType: "", summary: "", request: null };
    if (ai) { try { cls = await classify(r, it, sections, requests, await contentOf(d, it)); } catch (e) { log.push(`${c.name}: couldn't read ${it.name} (${e.message})`); } }
    let sec = job.sec || sections[(Number(cls.folder) || 0) - 1] || guessSection(sections, it.name);
    if (job.move) {
      try { await graph.call(`/drives/${enc(d)}/items/${enc(it.id)}?@microsoft.graph.conflictBehavior=rename`, { method: "PATCH", body: { parentReference: { id: yr.secs[sec].itemId } } }); }
      catch (e) { log.push(`${c.name}: couldn't move ${it.name} (${e.message})`); continue; }
    }
    const doc = { id: "d" + stamp().toString(36) + Math.random().toString(36).slice(2, 6), name: it.name, size: it.size || 0, remoteUri: uri(d, it.id), remoteWebUrl: it.webUrl || "", source: "teams", ptSection: sec,
      addedAt: stamp(), pendingAI: true, scannedAt: stamp(), ...(cls.docType ? { ai: { docType: cls.docType, summary: cls.summary || "", taxYear: cls.taxYear || null, at: stamp() } } : {}) };
    r.docs = [...(r.docs || []), doc]; known.add(doc.remoteUri);
    const ri = cls.request === null || cls.request === undefined ? -1 : Number(cls.request);
    if (ri >= 0 && list[ri] && !["received", "na"].includes(items[ri]?.s)) {
      r.organizer = { ...(r.organizer || {}), items: { ...items, [ri]: { ...(items[ri] || {}), s: "received", at: stamp(), by: "Client (Teams)", src: "teams", docId: doc.id, docName: doc.name } } }; doc.orgItem = ri;
    }
    changed.add(r); log.push(`${c.name} ${r.year}: ${it.name} → ${sec}${doc.orgItem !== undefined ? ` (checked off “${list[doc.orgItem]}”)` : ""}`);
  }
  for (const r of changed) { r.lastScan = stamp(); const { id, ...data } = r; await store.put("returns", id, { ...data, id }); }
}

// ---------- 2. the 4-day listing ----------
const esc = (v) => String(v ?? "").replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
function listingText(r, c, firm) {
  const o = r.organizer || {}; const list = o.list || []; const qs = o.qlist || [];
  const st = (i) => o.items?.[i]?.s;
  const need = list.filter((_, i) => !["received", "na"].includes(st(i)));
  const got = list.map((t, i) => [t, o.items?.[i]]).filter(([, x]) => x?.s === "received");
  const qdone = (m, a) => !!a && (m.type === "text" ? !!(a.d || "").trim() : !!a.a && (!(m.type === "text" || m.req === "always" || (m.req === "yes" && a.a === "Yes")) || !!(a.d || "").trim()));
  const openQ = qs.filter((m, i) => !qdone(m, o.q?.[i]));
  const teams = (r.docs || []).filter((x) => x.source === "teams" && !x.missing).slice(-25);
  const day = (t) => new Date(t || Date.now()).toLocaleDateString("en-US", { timeZone: "America/Chicago" });
  const lines = [`${r.year} tax documents – updated list for ${c.name}`, `${list.length - need.length} of ${list.length} documents received · ${qs.length - openQ.length} of ${qs.length} questions answered · as of ${day()}`, ""];
  if (need.length) { lines.push(`Still needed (${need.length}):`); need.forEach((t) => lines.push(`• ${t}`)); lines.push(""); } else lines.push("All requested documents are in – thank you!", "");
  if (openQ.length) { lines.push(`Questions to answer (${openQ.length}):`); openQ.forEach((m) => lines.push(`• ${m.q}`)); lines.push(""); }
  if (got.length) { lines.push("Received:"); got.forEach(([t, x]) => lines.push(`✓ ${t} – ${day(x.at)}`)); lines.push(""); }
  if (teams.length) { lines.push("Files received in Teams:"); teams.forEach((x) => lines.push(`• ${x.name}${x.ptSection ? " → " + x.ptSection : ""} (${day(x.addedAt)})`)); lines.push(""); }
  lines.push(`Please upload documents to the Files tab of this channel (Power Tax › ${r.year}). ${firm.name || ""}`);
  return { subject: `${r.year} tax documents – updated list`, text: lines.join("\n"), outstanding: need.length + openQ.length };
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
    try { await postWorkflow(c.team.workflowUrl, L.subject, L.text);
      const next = { ...r, organizer: { ...o, remind: { ...rm, every: rm.every || 4, last: now, count: (rm.count || 0) + 1 } } }; const { id, ...data } = next; await store.put("returns", id, { ...data, id });
      log.push(`${c.name} ${r.year}: listing posted`); }
    catch (e) { log.push(`${c.name} ${r.year}: listing not posted (${e.message})`); }
  }
}

async function runNightly(trigger) {
  const [clients, returns, settings] = await Promise.all([store.all("clients"), store.all("returns"), store.all("settings")]);
  const firm = settings.find((s) => s.id === "firm") || {}; const log = [];
  if (firm.scanNightly !== false && graph.configured()) {
    for (const c of clients) { if (!c.pt) continue; try { await scanClient(c, returns.filter((r) => r.clientId === c.id), firm, log); } catch (e) { log.push(`${c.name}: scan failed (${e.message})`); } }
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
