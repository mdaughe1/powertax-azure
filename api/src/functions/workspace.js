// The firm's client connection: where client folders live and how clients are reached.
//   GET  /api/workspace                         -> {platform, label, ...}; administrators also get each platform's set-up and connection
//   POST /api/workspace {platform, root, rootId, mailFrom}   choose Teams, Dropbox, Google Drive or Zoho WorkDrive (administrators)
//   GET  /api/workspace/{p}/start               -> sends the administrator to Google or Zoho to allow access (Dropbox: /api/storage/dropbox/start)
//   GET  /api/workspace/{p}/callback            -> back from Google / Zoho; the connection is saved (encrypted)
//   POST /api/workspace/{p}/disconnect
//   POST /api/workspace/test-email {to}         -> sends a test email from the client mailbox
const crypto = require("crypto");
const { app } = require("@azure/functions");
const store = require("../lib/store");
const drives = require("../lib/drives");
const mail = require("../lib/mail");
const graph = require("../lib/graph");
const portal = require("../lib/portal");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");

const origin = (req) => process.env.SITE_URL?.replace(/\/+$/, "") || "https://" + (req.headers.get("x-forwarded-host") || req.headers.get("host") || "").split(",")[0].trim();
const redirectUri = (req, p) => origin(req) + (p === "dropbox" ? "/api/storage/dropbox/callback" : `/api/workspace/${p}/callback`);
const admin = async (req) => { const c = await context(req); needTerms(c); if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can change the client connection."); return c; };
const audit = (c, action, detail) => store.put("audit", "w" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), { at: Date.now(), by: c.principal.userId, byName: c.me?.name || c.email, action, detail });
const back = (msg) => ({ status: 302, headers: { Location: "/?workspace=" + encodeURIComponent(msg), "Cache-Control": "no-store" } });
const EMAIL = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;

async function status(req, full) {
  const w = await drives.workspace();
  const out = { platform: w.platform, label: drives.PLATFORMS[w.platform], root: w.root, mail: { configured: await mail.configured() } };
  if (!full) return out;
  const plats = {};
  for (const p of Object.keys(drives.PLATFORMS)) { const cn = await drives.connection(p).catch(() => null);
    plats[p] = { label: drives.PLATFORMS[p], configured: drives.configured(p), connected: !!cn, email: cn?.email || "", name: cn?.name || "", at: cn?.at || 0, redirect: p === "teams" ? "" : redirectUri(req, p) }; }
  return { ...out, platforms: plats, rootId: w.rootPlatform === w.platform ? w.rootId || "" : "", mailFrom: w.mailFrom || process.env.MAIL_FROM || "", mailFromEnv: !w.mailFrom && !!process.env.MAIL_FROM, graph: graph.configured(), at: w.at || 0, by: w.by || "" };
}

app.http("workspace", { methods: ["GET", "POST"], authLevel: "anonymous", route: "workspace", handler: wrap(async (req) => {
  if (req.method === "GET") { const c = await context(req); needTerms(c); return json(200, await status(req, c.can("admin.firm"))); }
  const c = await admin(req); const b = await req.json().catch(() => ({})); const w = await drives.workspace(); const next = { ...w };
  if (b.platform !== undefined) { const p = String(b.platform);
    if (!drives.PLATFORMS[p]) throw new HttpError(400, "Choose Teams, Dropbox, Google Drive or Zoho WorkDrive.");
    if (!(await drives.connection(p))) throw new HttpError(400, p === "teams" ? "Microsoft 365 isn't set up on this server yet (scripts/setup-teams.sh)." : `Connect ${drives.PLATFORMS[p]} first.`);
    next.platform = p; }
  if (b.root !== undefined) { const root = String(b.root || "").trim().replace(/^\/+|\/+$/g, "");
    if (!root || root.length > 120 || /[\\:*?"<>|]|(^|\/)\.\.?(\/|$)/.test(root)) throw new HttpError(400, "Choose a simple folder name, such as Power Tax Clients.");
    if (root !== w.root) { next.root = root; delete next.rootId; } }
  if (b.rootId !== undefined) { const id = String(b.rootId || "").trim(); if (id && !/^[\w-]{6,200}$/.test(id)) throw new HttpError(400, "That doesn't look like a folder ID."); if (id) { next.rootId = id; next.rootPlatform = next.platform; } else delete next.rootId; }
  if (b.mailFrom !== undefined) { const m = String(b.mailFrom || "").trim().toLowerCase(); if (m && !EMAIL.test(m)) throw new HttpError(400, "Enter the mailbox address, e.g. tax@yourfirm.com."); next.mailFrom = m; }
  next.at = Date.now(); next.by = c.email;
  await store.put("system", "workspace", next); drives.setWorkspace(next);
  const changed = ["platform", "root", "rootId", "mailFrom"].filter((k) => (w[k] || "") !== (next[k] || ""));
  if (changed.length) await audit(c, "Changed client connection", changed.map((k) => `${k}: ${k === "platform" ? drives.PLATFORMS[next[k]] : next[k] || "(none)"}`).join(", "));
  return json(200, await status(req, true));
}) });

app.http("workspaceStart", { methods: ["GET"], authLevel: "anonymous", route: "workspace/{p}/start", handler: wrap(async (req) => {
  const c = await admin(req); const p = req.params.p;
  if (p === "dropbox") return { status: 302, headers: { Location: "/api/storage/dropbox/start", "Cache-Control": "no-store" } };
  if (!["google", "zoho"].includes(p)) throw new HttpError(404, "Unknown platform.");
  if (!drives.configured(p)) return back(`${drives.PLATFORMS[p]} isn't set up on this site yet: run scripts/connect-${p}.sh first.`);
  const state = portal.sign({ u: c.principal.userId, p, n: crypto.randomBytes(8).toString("hex") }, 0.25); // 15 minutes
  return { status: 302, headers: { Location: drives.authorizeUrl(p, redirectUri(req, p), state), "Cache-Control": "no-store" } };
}) });

app.http("workspaceCallback", { methods: ["GET"], authLevel: "anonymous", route: "workspace/{p}/callback", handler: wrap(async (req) => {
  const c = await admin(req); const p = req.params.p; if (!["google", "zoho"].includes(p)) throw new HttpError(404, "Unknown platform.");
  if (req.query.get("error")) return back(`${drives.PLATFORMS[p]} wasn't connected: ` + (req.query.get("error_description") || req.query.get("error")));
  const st = portal.verify(req.query.get("state") || ""); if (!st || st.u !== c.principal.userId || st.p !== p) return back(`That ${drives.PLATFORMS[p]} sign-in expired. Try Connect again.`);
  try {
    const rec = await drives.connect(p, String(req.query.get("code") || ""), redirectUri(req, p), c.email, { "accounts-server": req.query.get("accounts-server") || "" });
    await audit(c, `Connected ${drives.PLATFORMS[p]}`, rec.email || "");
    return back(p + "-connected");
  } catch (e) { return back(e.message); }
}) });

app.http("workspaceDisconnect", { methods: ["POST"], authLevel: "anonymous", route: "workspace/{p}/disconnect", handler: wrap(async (req) => {
  const c = await admin(req); const p = req.params.p; if (!["google", "zoho", "dropbox"].includes(p)) throw new HttpError(404, "Unknown platform.");
  const w = await drives.workspace();
  if (w.platform === p && !(await req.json().catch(() => ({}))).confirm) throw new HttpError(409, `Client folders are on ${drives.PLATFORMS[p]}. Choose another platform first, or disconnect anyway (sync and listings stop for those clients).`);
  if (p === "dropbox" && (await require("../lib/blobs").provider()).provider === "dropbox") throw new HttpError(409, "Dropbox also stores your Power Tax documents. Change File storage first (Administrator › Firm › File storage).");
  await drives.disconnect(p); await audit(c, `Disconnected ${drives.PLATFORMS[p]}`, "");
  return json(200, await status(req, true));
}) });

app.http("workspaceTestEmail", { methods: ["POST"], authLevel: "anonymous", route: "workspace/test-email", handler: wrap(async (req) => {
  const c = await admin(req); const b = await req.json().catch(() => ({})); const to = String(b.to || c.email || "").trim();
  if (!EMAIL.test(to)) throw new HttpError(400, "Enter an address to send the test to.");
  if (!(await mail.configured())) throw new HttpError(400, "Set the mailbox first (and run scripts/setup-teams.sh so Power Tax may send from it).");
  try { const out = await mail.send({ to: [to], subject: "Power Tax test email", html: `<p style="font-family:Segoe UI,Arial,sans-serif">This is a test from Power Tax. Client listings will be sent from <b>${await mail.mailbox()}</b>, and replies to it are read every hour.</p>` });
    return json(200, { ok: true, from: out.from, to: out.to }); }
  catch (e) { throw new HttpError(502, `The email wasn't sent: ${e.message}${/403|denied|refused/i.test(e.message) ? " – run scripts/setup-teams.sh again to add the Mail.Send permission." : ""}`); }
}) });
