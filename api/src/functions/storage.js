// Where client documents are kept: Azure (default) or the firm's own Dropbox. Google Drive and Zoho WorkDrive are listed for later.
//   GET  /api/storage                      -> {provider, root, dropbox:{configured, connected, email, at}, redirect}   (administrators)
//   POST /api/storage {provider, root}     -> choose where new documents go
//   GET  /api/storage/dropbox/start        -> sends the administrator to Dropbox to allow access
//   GET  /api/storage/dropbox/callback     -> Dropbox sends them back here; the connection is saved (encrypted)
//   POST /api/storage/dropbox/disconnect   -> forget the connection; new documents go to Azure again
//   POST /api/storage/move                 -> copy documents already in Azure into Dropbox (a batch at a time)
const crypto = require("crypto");
const { app } = require("@azure/functions");
const store = require("../lib/store");
const blobs = require("../lib/blobs");
const dropbox = require("../lib/dropbox");
const portal = require("../lib/portal");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");

const PROVIDERS = ["azure", "dropbox"]; // google, zoho: later
const origin = (req) => process.env.SITE_URL?.replace(/\/+$/, "") || "https://" + (req.headers.get("x-forwarded-host") || req.headers.get("host") || "").split(",")[0].trim();
const redirectUri = (req) => origin(req) + "/api/storage/dropbox/callback";
const admin = async (req) => { const c = await context(req); needTerms(c); if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can change file storage."); return c; };
const audit = (c, action, detail) => store.put("audit", "s" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), { at: Date.now(), by: c.principal.userId, byName: c.me?.name || c.email, action, detail });
const back = (msg) => ({ status: 302, headers: { Location: "/?storage=" + encodeURIComponent(msg), "Cache-Control": "no-store" } });

async function status(req) {
  const p = await blobs.provider(); const d = await dropbox.connection();
  return { provider: p.provider, root: p.root, asked: !!p.at, providers: PROVIDERS, redirect: redirectUri(req),
    dropbox: { configured: dropbox.configured(), connected: !!d, email: d?.email || "", name: d?.name || "", at: d?.at || 0 },
    counts: (await blobs.list()).reduce((a, b) => (/^(ai-jobs|irs-forms)\//.test(b.key) ? a : { ...a, [b.where]: (a[b.where] || 0) + 1 }), {}) };
}

app.http("storageGet", { methods: ["GET", "POST"], authLevel: "anonymous", route: "storage", handler: wrap(async (req) => {
  const c = await admin(req);
  if (req.method === "POST") {
    const b = await req.json().catch(() => ({}));
    if (b.later) { const p = await blobs.provider(); const rec = { ...p, at: Date.now(), by: c.email }; await store.put("system", "storage", rec); blobs.setProvider(rec); return json(200, await status(req)); }
    const provider = String(b.provider || "azure");
    if (!PROVIDERS.includes(provider)) throw new HttpError(400, "That storage isn't available yet.");
    if (provider === "dropbox" && !(await dropbox.connection())) throw new HttpError(400, "Connect Dropbox first.");
    let root = String(b.root || "/Power Tax").trim().replace(/\\/g, "/").replace(/\/+$/, ""); if (!root.startsWith("/")) root = "/" + root;
    if (root.length < 2 || root.length > 200 || /[:*?"<>|]|(^|\/)\.\.?(\/|$)/.test(root)) throw new HttpError(400, "Choose a simple folder such as /Power Tax.");
    const old = await blobs.provider(); const rec = { provider, root, at: Date.now(), by: c.email };
    await store.put("system", "storage", rec); blobs.setProvider(rec);
    if (old.provider !== provider || old.root !== root) await audit(c, "Changed file storage", `${old.provider} → ${provider}${provider === "dropbox" ? " (" + root + ")" : ""}`);
  }
  return json(200, await status(req));
}) });

app.http("storageDropboxStart", { methods: ["GET"], authLevel: "anonymous", route: "storage/dropbox/start", handler: wrap(async (req) => {
  const c = await admin(req);
  if (!dropbox.configured()) return back("Dropbox isn't set up on this site yet: run scripts/connect-dropbox.sh first.");
  const state = portal.sign({ u: c.principal.userId, n: crypto.randomBytes(8).toString("hex") }, 0.25); // 15 minutes
  return { status: 302, headers: { Location: dropbox.authorizeUrl(redirectUri(req), state), "Cache-Control": "no-store" } };
}) });

app.http("storageDropboxCallback", { methods: ["GET"], authLevel: "anonymous", route: "storage/dropbox/callback", handler: wrap(async (req) => {
  const c = await admin(req);
  if (req.query.get("error")) return back("Dropbox wasn't connected: " + (req.query.get("error_description") || req.query.get("error")));
  const st = portal.verify(req.query.get("state") || ""); if (!st || st.u !== c.principal.userId) return back("That Dropbox sign-in expired. Try Connect Dropbox again.");
  try {
    const { refresh, who } = await dropbox.exchange(String(req.query.get("code") || ""), redirectUri(req));
    await dropbox.saveConnection(refresh, who, c.email);
    await audit(c, "Connected Dropbox", who.email || who.account_id);
    return back("dropbox-connected");
  } catch (e) { return back(e.message); }
}) });

app.http("storageDropboxDisconnect", { methods: ["POST"], authLevel: "anonymous", route: "storage/dropbox/disconnect", handler: wrap(async (req) => {
  const c = await admin(req);
  const counts = (await status(req)).counts;
  if ((counts.dropbox || 0) > 0 && !(await req.json().catch(() => ({}))).confirm) throw new HttpError(409, `${counts.dropbox} document${counts.dropbox === 1 ? " is" : "s are"} in Dropbox. They won't open in Power Tax after you disconnect (they stay in your Dropbox).`);
  await dropbox.forget(); const rec = { ...(await blobs.provider()), provider: "azure", at: Date.now(), by: c.email };
  await store.put("system", "storage", rec); blobs.setProvider(rec);
  await audit(c, "Disconnected Dropbox", "new documents go to Azure"); return json(200, await status(req));
}) });

app.http("storageMove", { methods: ["POST"], authLevel: "anonymous", route: "storage/move", handler: wrap(async (req) => {
  const c = await admin(req);
  if ((await blobs.provider()).provider !== "dropbox") throw new HttpError(400, "Choose Dropbox first.");
  const folderOf = async (key) => { const r = c.returns.find((x) => x.id === key.split("/")[0]); const cl = r && c.clientById[r.clientId]; return r ? `${cl?.name || "Client " + r.clientId}/${r.year || ""} ${r.form || ""}`.trim() : "Unfiled"; };
  const out = await blobs.moveToDropbox(folderOf);
  await audit(c, "Moved documents to Dropbox", `${out.moved} moved${out.left ? `, ${out.left} left` : ""}${out.failed.length ? `, ${out.failed.length} failed` : ""}`);
  return json(200, { ...out, ...(await status(req)) });
}) });
