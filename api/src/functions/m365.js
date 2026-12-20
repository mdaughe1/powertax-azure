const { app } = require("@azure/functions");
const graph = require("../lib/graph");
const drives = require("../lib/drives");
const store = require("../lib/store");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");

// POST /api/m365/{tool}: the same Microsoft 365 operations the page uses in claude.ai, served from Azure with Microsoft Graph.
// The file operations (read_resource, sharepoint_upload_file / create_folder / move_item) also work on client folders in Dropbox,
// Google Drive and Zoho WorkDrive (file:///dropbox/…, file:///google/…, file:///zoho/… – lib/drives.js), and client_folder makes and
// shares a client's folder there, so the page works the same whichever platform the firm chose.
const enc = encodeURIComponent;
const uriOf = (driveId, id) => `file:///${driveId}/${id}`;
const parseUri = (u) => { const m = /^file:\/\/\/([^/]+)\/([^/]+)$/.exec(String(u || "")); if (!m) throw new HttpError(400, "That isn't a client file link."); return { driveId: m[1], itemId: m[2] }; };
const isOther = (d) => drives.OTHER.has(d);
const need = (c, ...perms) => { if (!perms.some((p) => c.can(p))) throw new HttpError(403, "Your role can't use Teams for this."); };
const TEXT_EXT = /\.(txt|csv|tsv|json|md|xml|html?|log)$/i;
const OFFICE_EXT = /\.(docx?|xlsx?|pptx?|rtf|odt|ods|odp)$/i;
const MAX_READ = 25 * 1024 * 1024, MAX_UP = 4 * 1024 * 1024;
const WORKFLOW_HOST = /(^|\.)(logic\.azure\.com|powerplatform\.com|powerautomate\.com|azure-apihub\.net)$/i;

// Non-owners may only touch files inside client folders linked to clients or returns they can see.
async function assertAllowed(c, driveId, itemId) {
  if (c.full) return;
  const links = [];
  for (const cl of c.clients) if (cl.folder?.uri && (c.canSeeClient(cl) || c.returns.some((r) => r.clientId === cl.id && c.canSeeReturn(r)))) links.push(parseUri(cl.folder.uri));
  for (const r of c.returns) if (r.folder?.uri && c.canSeeReturn(r)) links.push(parseUri(r.folder.uri));
  const mine = links.filter((l) => l.driveId === driveId);
  if (mine.some((l) => l.itemId === itemId)) return;
  const drv = drives.forDrive(driveId);
  for (const l of mine) if (await drv.inside(itemId, l.itemId).catch(() => false)) return;
  throw new HttpError(403, "That folder isn't linked to a client you can see.");
}
function htmlToText(h) {
  return String(h || "").replace(/<li[^>]*>/gi, "\n• ").replace(/<\/(p|h\d|div|tr)>/gi, "\n").replace(/<br\s*\/?>/gi, "\n").replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/\n{3,}/g, "\n\n").trim();
}

const TOOLS = {
  async teams_list_teams(c) { need(c, "clients.edit", "admin.clients");
    return (await graph.all("/teams?$select=id,displayName,description&$top=999")).map((t) => ({ id: t.id, displayName: t.displayName, description: t.description || "" })); },
  async teams_list_channels(c, i) { need(c, "clients.edit", "admin.clients");
    return (await graph.all(`/teams/${enc(i.teamId)}/channels?$select=id,displayName,description,membershipType,webUrl`)).map((x) => ({ id: x.id, displayName: x.displayName, description: x.description || "", membershipType: x.membershipType, webUrl: x.webUrl })); },
  async channel_files_folder(c, i) { need(c, "clients.edit", "admin.clients");
    const f = await graph.call(`/teams/${enc(i.teamId)}/channels/${enc(i.channelId)}/filesFolder`);
    const driveId = f.parentReference?.driveId; return [{ uri: uriOf(driveId, f.id), driveId, id: f.id, name: f.name, webUrl: f.webUrl }]; },
  async sharepoint_folder_search(c, i) { need(c, "clients.edit", "admin.clients");
    const drives = new Set(String(process.env.SHAREPOINT_DRIVE_IDS || "").split(/[,;\s]+/).filter(Boolean));
    if (i.teamId) { try { drives.add((await graph.call(`/groups/${enc(i.teamId)}/drive?$select=id`)).id); } catch {} }
    if (!drives.size) throw new HttpError(400, "Pick the client's Teams channel first – its files folder is linked automatically.");
    const q = String(i.name || "").replace(/'/g, "''").slice(0, 120); const out = [];
    for (const d of drives) { const r = await graph.call(`/drives/${enc(d)}/root/search(q='${enc(q)}')?$select=id,name,webUrl,folder,parentReference&$top=50`);
      for (const x of r.value || []) if (x.folder) out.push({ uri: uriOf(d, x.id), driveId: d, id: x.id, name: x.name, webUrl: x.webUrl }); }
    return out.slice(0, Math.min(50, Number(i.limit) || 25)); },
  async read_resource(c, i) { need(c, "teams.use", "ai.use");
    const { driveId, itemId } = parseUri(i.uri); await assertAllowed(c, driveId, itemId);
    const drv = drives.forDrive(driveId); const it = await drv.item(itemId);
    if (it.folder) {
      const kids = await drv.children(itemId);
      return { content: [{ type: "text", text: kids.map((k) => `${k.name} (${k.folder ? "folder" : "file"}, ${k.folder ? 0 : k.size || 0} bytes) ${uriOf(driveId, k.id)}`).join("\n") }] };
    }
    if ((it.size || 0) > MAX_READ) throw new HttpError(413, "That file is over 25 MB. Split it before analyzing.");
    const gdoc = /^application\/vnd\.google-apps\.(document|presentation|drawing)/.test(it.mime || "");
    const office = (OFFICE_EXT.test(it.name) && drv.canPdf) || gdoc;
    if (OFFICE_EXT.test(it.name) && !drv.canPdf && !/\.xlsx?$/i.test(it.name)) throw new HttpError(415, `Power Tax can read Word and PowerPoint files only from Microsoft 365. Save ${it.name} as a PDF first.`);
    const buf = await drv.content(itemId, { pdf: office });
    const mime = it.mime || (/\.png$/i.test(it.name) ? "image/png" : /\.jpe?g$/i.test(it.name) ? "image/jpeg" : /\.gif$/i.test(it.name) ? "image/gif" : /\.webp$/i.test(it.name) ? "image/webp" : /\.pdf$/i.test(it.name) ? "application/pdf" : "");
    if (mime.startsWith("image/")) return { content: [{ type: "image", mimeType: mime, data: buf.toString("base64") }] };
    if (office || mime === "application/pdf" || /\.pdf$/i.test(it.name)) return { content: [{ type: "document", mimeType: "application/pdf", name: it.name, data: buf.toString("base64") }] };
    if (/\.xlsx?$/i.test(it.name)) return { content: [{ type: "document", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", name: it.name, data: buf.toString("base64") }] };
    if (TEXT_EXT.test(it.name) || mime.startsWith("text/")) return { content: [{ type: "text", text: buf.toString("utf8").slice(0, 60000) }] };
    throw new HttpError(415, `Power Tax can't read ${it.name} (unsupported file type).`); },
  async sharepoint_upload_file(c, i) { need(c, "teams.use");
    const parent = i.parentItemId || "root"; if (parent !== "root") await assertAllowed(c, i.driveId, parent); else if (!c.full || isOther(i.driveId)) throw new HttpError(403, "Upload into a linked client folder.");
    const buf = i.contentBase64 ? Buffer.from(i.contentBase64, "base64") : Buffer.from(String(i.content ?? ""), "utf8");
    if (!buf.length) throw new HttpError(400, "Empty file."); if (buf.length > MAX_UP) throw new HttpError(413, "Files over 4 MB must be uploaded directly to the client's folder.");
    const name = String(i.filename || "file").replace(/[\\/:*?"<>|#%]/g, "-").slice(0, 200);
    if (isOther(i.driveId)) { const it = await drives.forDrive(i.driveId).upload(parent, name, buf, { replace: i.conflictBehavior === "replace" }); return [{ id: it.id, webUrl: it.webUrl, uri: uriOf(i.driveId, it.id) }]; }
    const cb = ["fail", "replace", "rename"].includes(i.conflictBehavior) ? i.conflictBehavior : "rename";
    const it = await graph.call(`/drives/${enc(i.driveId)}/items/${enc(parent)}:/${enc(name)}:/content?@microsoft.graph.conflictBehavior=${cb}`, { method: "PUT", body: buf, headers: { "Content-Type": "application/octet-stream" } });
    return [{ id: it.id, webUrl: it.webUrl, uri: uriOf(i.driveId, it.id) }]; },
  async sharepoint_create_folder(c, i) { need(c, "teams.use");
    await assertAllowed(c, i.driveId, i.parentItemId);
    if (isOther(i.driveId)) { const it = await drives.forDrive(i.driveId).mkdir(i.parentItemId, String(i.name || "Folder").slice(0, 200)); return [{ id: it.id, webUrl: it.webUrl, uri: uriOf(i.driveId, it.id) }]; }
    const it = await graph.call(`/drives/${enc(i.driveId)}/items/${enc(i.parentItemId)}/children`, { method: "POST", body: { name: String(i.name || "Folder").slice(0, 200), folder: {}, "@microsoft.graph.conflictBehavior": i.conflictBehavior === "fail" ? "fail" : "rename" } });
    return [{ id: it.id, webUrl: it.webUrl, uri: uriOf(i.driveId, it.id) }]; },
  async sharepoint_move_item(c, i) { need(c, "teams.use");
    await assertAllowed(c, i.driveId, i.itemId); await assertAllowed(c, i.driveId, i.destinationParentItemId);
    const it = await drives.forDrive(i.driveId).move(i.itemId, i.destinationParentItemId, i.newName || "");
    return [{ id: it.id, name: it.name, webUrl: it.webUrl, uri: uriOf(i.driveId, it.id) }]; },
  // Dropbox / Google Drive / Zoho WorkDrive: make (or find) the client's folder under the firm's client-folder root and share it with the client
  async client_folder(c, i) { need(c, "clients.edit", "admin.clients");
    const w = await drives.workspace(); const plat = w.platform; if (!isOther(plat)) throw new HttpError(400, "The firm uses Microsoft Teams – link the client's Teams channel instead.");
    const cl = c.clients.find((x) => x.id === i.clientId); if (!cl || !(c.canSeeClient(cl) || c.full)) throw new HttpError(404, "Client not found.");
    const rec = (await store.get("clients", cl.id))?.data || cl;
    const drv = drives.forDrive(plat); let folder = rec.folder?.platform === plat && rec.folder?.itemId ? await drv.item(rec.folder.itemId).catch(() => null) : null;
    if (!folder) { const root = await drives.firmRoot(plat); folder = await drv.mkdir(root.id, drives.safeName(rec.name || "Client " + cl.id).replace(/-+/g, "-")); }
    const wanted = [...new Set(String(i.email || "").split(/[,;\s]+/).concat(i.email ? [] : [rec.email || ""]).map((x) => x.trim().toLowerCase()).filter((x) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)))];
    const shared = new Set(rec.folder?.platform === plat ? rec.folder.sharedWith || [] : []); const problems = [];
    if (i.share !== false && drv.share) for (const e of wanted) { if (shared.has(e)) continue;
      try { await drv.share(folder.id, e, i.message || `Your tax folder with ${(await store.get("settings", "firm"))?.data?.name || "us"}. Upload your tax documents to Power Tax › <year> › Client uploads.`); shared.add(e); } catch (err) { problems.push(`${e}: ${err.message}`); } }
    const next = { uri: uriOf(plat, folder.id), driveId: plat, itemId: folder.id, webUrl: folder.webUrl || "", name: folder.name, platform: plat, label: `${drives.PLATFORMS[plat]} › ${folder.name}`, sharedWith: [...shared], at: Date.now() };
    await store.put("clients", cl.id, { ...rec, folder: next, id: cl.id });
    return [{ ...next, problems }]; },
  async teams_send_channel_message(c, i) { need(c, "teams.post");
    const cl = c.clients.find((x) => x.team?.channelId === i.channelId && (c.canSeeClient(x) || c.returns.some((r) => r.clientId === x.id && c.canSeeReturn(r))));
    if (!cl) throw new HttpError(403, "That channel isn't linked to a client you can see.");
    const url = cl.team.workflowUrl; let host = "";
    try { const u = new URL(url); if (u.protocol === "https:") host = u.hostname; } catch {}
    if (!host || !WORKFLOW_HOST.test(host)) throw new HttpError(400, "Add this channel's Teams Workflow link in the Organizer (Teams channel panel) to post from Azure.");
    const card = { type: "message", attachments: [{ contentType: "application/vnd.microsoft.card.adaptive", content: { $schema: "http://adaptivecards.io/schemas/adaptive-card.json", type: "AdaptiveCard", version: "1.4",
      body: [{ type: "TextBlock", text: String(i.subject || "Power Tax"), weight: "Bolder", size: "Medium", wrap: true }, { type: "TextBlock", text: htmlToText(i.body).slice(0, 20000), wrap: true }] } }] };
    const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(card) });
    if (!r.ok) throw new HttpError(502, `The Teams Workflow didn't accept the message (${r.status}). Check the link in the Organizer.`);
    return [{ id: "workflow", posted: true }]; },
};

app.http("m365", { methods: ["POST"], authLevel: "anonymous", route: "m365/{tool}", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c);
  const fn = TOOLS[req.params.tool]; if (!fn) throw new HttpError(404, "Unknown Microsoft 365 action.");
  const input = await req.json().catch(() => ({}));
  const other = req.params.tool === "client_folder" || isOther(input.driveId) || isOther((/^file:\/\/\/([^/]+)\//.exec(String(input.uri || "")) || [])[1]);
  if (!other && !graph.configured()) throw new HttpError(503, "Teams sync isn't set up on this server yet. An administrator needs to run scripts/setup-teams.sh.");
  const out = await fn(c, input || {});
  if (out && out.content) return json(200, out);
  return json(200, { content: [{ type: "text", text: JSON.stringify(out) }], payload: out });
}) });
