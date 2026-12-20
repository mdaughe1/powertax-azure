// The taxpayer's Excel questionnaire.
//   GET  /api/questionnaire/{returnId}        -> the .xlsx (built from the return's organizer, same D / Q numbers as the listing)
//   POST /api/questionnaire/{returnId}/teams  -> puts it in the client's shared folder (Teams, Dropbox, Google Drive or Zoho WorkDrive): Power Tax › <year> › 10 From your preparer
//   POST /api/questionnaire-read {uri}        -> reads a completed questionnaire from that folder: {returnId, year, answers, docs, info} or {notQuestionnaire:true}
const { app } = require("@azure/functions");
const ExcelJS = require("exceljs");
const PTQ = require("../lib/questionnaire");
const drives = require("../lib/drives");
const store = require("../lib/store");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const enc = encodeURIComponent;

const fileName = (r) => `${r.year} Tax Questionnaire.xlsx`;
async function buildFor(r, client, firm, withPersonal = true) {
  const o = r.organizer || {};
  return Buffer.from(await PTQ.build(ExcelJS, { returnId: r.id, year: r.year, form: r.form, client: client?.name || "", firm: firm?.name || "",
    married: /^(MFJ|MFS|QSS)$/.test(String(r.data?.filing_status || "")), list: o.list || [], qlist: o.qlist || [], items: o.items || {}, q: o.q || {},
    info: !withPersonal ? {} : Object.fromEntries(PTQ.INFO.flatMap(([k, , , sk]) => [k, sk]).filter(Boolean).map((k) => [k, r.data?.[k]]).filter(([, v]) => v !== undefined && v !== "")) }));
}
// upload into the year's "10 From your preparer" folder (replacing an older copy); returns {itemId, webUrl}
async function placeInTeams(r, client, firm, withPersonal = true) {
  const yr = client?.pt?.years?.[String(r.year)]; if (!yr?.out?.itemId || !client.pt.driveId) throw new HttpError(400, "Set up the client's Power Tax folders first (Documents & AI › Client folder).");
  const it = await drives.forDrive(client.pt.driveId).upload(yr.out.itemId, fileName(r), await buildFor(r, client, firm, withPersonal), { replace: true });
  return { itemId: it.id, webUrl: it.webUrl || "", at: Date.now() };
}
async function readBuffer(buf) { try { return await PTQ.read(ExcelJS, buf); } catch { return null; } }

const firmOf = async () => (await store.get("settings", "firm"))?.data || {};
const retFor = (c, id) => { const r = c.returns.find((x) => x.id === id); if (!r || !c.canSeeReturn(r)) throw new HttpError(403, "This return isn't shared with you."); return r; };

app.http("questionnaireGet", { methods: ["GET"], authLevel: "anonymous", route: "questionnaire/{returnId}", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); const r = retFor(c, req.params.returnId);
  const buf = await buildFor(r, c.clientById[r.clientId], await firmOf(), c.can("clients.pii")); // personal details only for people allowed to see them
  return { status: 200, body: buf, headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Content-Disposition": `attachment; filename="${enc(fileName(r))}"`, "Cache-Control": "no-store" } };
}) });
app.http("questionnaireTeams", { methods: ["POST"], authLevel: "anonymous", route: "questionnaire/{returnId}/teams", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("teams.use")) throw new HttpError(403, "Your role can't put files in client folders.");
  const r = retFor(c, req.params.returnId); if (r.locked) throw new HttpError(403, "This tax year is locked.");
  const placed = await placeInTeams(r, c.clientById[r.clientId], await firmOf(), c.can("clients.pii"));
  const rec = await store.get("returns", r.id); if (rec?.data) { const d = rec.data; d.organizer = { ...(d.organizer || {}), xlsx: placed }; await store.put("returns", r.id, d); }
  return json(200, placed);
}) });
app.http("questionnaireRead", { methods: ["POST"], authLevel: "anonymous", route: "questionnaire-read", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); if (!c.can("teams.use") && !c.can("ai.use")) throw new HttpError(403, "Your role can't read client files.");
  const b = await req.json().catch(() => ({})); const p = drives.parse(b.uri); if (!p) throw new HttpError(400, "That isn't a client file.");
  // only files inside a client folder this person can see
  const drv = drives.forDrive(p.drive); let ok = c.full;
  for (const cl of c.clients) { if (ok) break; if (cl.pt?.driveId !== p.drive || !(c.canSeeClient(cl) || c.returns.some((r) => r.clientId === cl.id && c.canSeeReturn(r)))) continue;
    const top = cl.folder?.itemId || cl.pt.root?.itemId; if (top && await drv.inside(p.id, top).catch(() => false)) ok = true; }
  if (!ok) throw new HttpError(403, "That folder isn't linked to a client you can see.");
  const q = await readBuffer(await drv.content(p.id));
  if (!q) return json(200, { notQuestionnaire: true });
  if (q.returnId && !c.returns.some((r) => r.id === q.returnId && c.canSeeReturn(r))) throw new HttpError(403, "That questionnaire belongs to a return that isn't shared with you.");
  return json(200, q);
}) });
module.exports = { buildFor, placeInTeams, readBuffer, fileName };
