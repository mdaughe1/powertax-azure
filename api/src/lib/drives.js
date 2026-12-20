// Where each client's shared folder lives: Microsoft Teams / SharePoint (default), the firm's Dropbox, Google Drive or Zoho WorkDrive.
// An administrator chooses under Administrator › Firm › Client connection (saved in system/workspace). Every platform gives the same
// small set of operations, so the nightly scan, sync, questionnaire and listings work the same way on all of them.
//
// File links are kept as file:///<drive>/<item>: Graph drive ids for Teams, and the words dropbox / google / zoho for the others.
//
// App settings (each platform needs its own app, made once per firm – see README › Client connection):
//   Dropbox        DROPBOX_APP_KEY, DROPBOX_APP_SECRET                    (scripts/connect-dropbox.sh)
//   Google Drive   GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET                 (scripts/connect-google.sh)
//   Zoho WorkDrive ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_ACCOUNTS (e.g. https://accounts.zoho.com), ZOHO_EDITOR_ROLE / ZOHO_VIEWER_ROLE
//                                                                          (scripts/connect-zoho.sh)
// The administrator then signs in to the platform from Power Tax; the refresh token is kept encrypted in the private "system" collection.
const crypto = require("crypto");
const store = require("./store");
const graph = require("./graph");
const dropbox = require("./dropbox");
const enc = encodeURIComponent;
const PLATFORMS = { teams: "Microsoft Teams", dropbox: "Dropbox", google: "Google Drive", zoho: "Zoho WorkDrive" };
const OTHER = new Set(["dropbox", "google", "zoho"]);
const uriOf = (drive, id) => `file:///${drive}/${id}`;
function parse(u) { const m = /^file:\/\/\/([^/]+)\/([^/]+)$/.exec(String(u || "")); return m ? { drive: m[1], id: m[2] } : null; }
const err = (status, message) => Object.assign(new Error(message), { status });

// ---------- the firm's choice ----------
let ws = null, wsAt = 0;
async function workspace() { // {platform, root, rootId, mailFrom, ...}
  if (!ws || Date.now() - wsAt > 60e3) { ws = (await store.get("system", "workspace"))?.data || {}; wsAt = Date.now(); }
  return { platform: "teams", root: "Power Tax Clients", ...ws };
}
function setWorkspace(w) { ws = w; wsAt = Date.now(); }

// ---------- OAuth connections (Google, Zoho) ----------
const APP = { google: { id: "GOOGLE_CLIENT_ID", secret: "GOOGLE_CLIENT_SECRET" }, zoho: { id: "ZOHO_CLIENT_ID", secret: "ZOHO_CLIENT_SECRET" } };
const appId = (p) => process.env[APP[p].id] || "", appSecret = (p) => process.env[APP[p].secret] || "";
const ek = (p) => crypto.createHash("sha256").update(`pt-${p}|` + appSecret(p) + "|" + (process.env.SESSION_SECRET || "")).digest();
function seal(p, text) { const iv = crypto.randomBytes(12); const c = crypto.createCipheriv("aes-256-gcm", ek(p), iv); const e = Buffer.concat([c.update(text, "utf8"), c.final()]); return [iv, c.getAuthTag(), e].map((b) => b.toString("base64url")).join("."); }
function unseal(p, v) { const [iv, tag, e] = String(v).split(".").map((s) => Buffer.from(s, "base64url")); const d = crypto.createDecipheriv("aes-256-gcm", ek(p), iv); d.setAuthTag(tag); return Buffer.concat([d.update(e), d.final()]).toString("utf8"); }
const conns = {}; const access = {};
async function connection(p) {
  if (p === "dropbox") return dropbox.connection();
  if (p === "teams") return graph.configured() ? { email: "Microsoft 365 (app registration)" } : null;
  const c = conns[p]; if (c && Date.now() - c.at < 60e3) return c.v;
  const r = (await store.get("system", "conn-" + p))?.data; const v = r && r.token ? r : null; conns[p] = { v, at: Date.now() }; return v;
}
function configured(p) { return p === "teams" ? graph.configured() : p === "dropbox" ? dropbox.configured() : !!(appId(p) && appSecret(p)); }
const ZACC = () => String(process.env.ZOHO_ACCOUNTS || "https://accounts.zoho.com").replace(/\/+$/, "");
function authorizeUrl(p, redirect, state) {
  if (p === "dropbox") return dropbox.authorizeUrl(redirect, state);
  if (p === "google") return "https://accounts.google.com/o/oauth2/v2/auth?" + new URLSearchParams({ client_id: appId(p), redirect_uri: redirect, response_type: "code", access_type: "offline", prompt: "consent", include_granted_scopes: "true", scope: "https://www.googleapis.com/auth/drive openid email", state });
  if (p === "zoho") return ZACC() + "/oauth/v2/auth?" + new URLSearchParams({ client_id: appId(p), redirect_uri: redirect, response_type: "code", access_type: "offline", prompt: "consent", scope: "WorkDrive.files.ALL,WorkDrive.team.READ,WorkDrive.workspace.READ,WorkDrive.users.READ,ZohoFiles.files.ALL", state });
  throw err(400, "Unknown platform.");
}
async function tokenCall(url, params) {
  const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(params).toString() });
  const j = await r.json().catch(() => ({})); if (!r.ok || j.error) throw err(502, `${url.includes("google") ? "Google" : "Zoho"}: ${j.error_description || j.error || r.status}`); return j;
}
// returns the saved connection {email, name, at, by}
async function connect(p, code, redirect, by, query = {}) {
  if (p === "dropbox") { const { refresh, who } = await dropbox.exchange(code, redirect); return dropbox.saveConnection(refresh, who, by); }
  let t, who, extra = {};
  if (p === "google") {
    t = await tokenCall("https://oauth2.googleapis.com/token", { grant_type: "authorization_code", code, redirect_uri: redirect, client_id: appId(p), client_secret: appSecret(p) });
    const a = await (await fetch("https://www.googleapis.com/drive/v3/about?fields=user(emailAddress,displayName)", { headers: { Authorization: "Bearer " + t.access_token } })).json().catch(() => ({}));
    who = { email: a.user?.emailAddress || "", name: a.user?.displayName || "" };
  } else {
    const accounts = /^https:\/\/accounts\.zoho\.[a-z.]+$/.test(query["accounts-server"] || "") ? query["accounts-server"] : ZACC(); // Zoho says which data center the firm is in
    t = await tokenCall(accounts + "/oauth/v2/token", { grant_type: "authorization_code", code, redirect_uri: redirect, client_id: appId(p), client_secret: appSecret(p) });
    extra = { accounts, apiDomain: /^https:\/\/[a-z.]*zohoapis\.[a-z.]+$/.test(t.api_domain || "") ? t.api_domain : "https://www.zohoapis.com" };
    const me = await fetch(extra.apiDomain + "/workdrive/api/v1/users/me", { headers: { Authorization: "Zoho-oauthtoken " + t.access_token, Accept: "application/vnd.api+json" } }).then((r) => r.json()).catch(() => ({}));
    who = { email: me.data?.attributes?.email_id || "", name: me.data?.attributes?.display_name || "", userId: me.data?.id || "" };
  }
  if (!t.refresh_token) throw err(502, "The platform didn't give long-lived access. Try Connect again.");
  const rec = { token: seal(p, t.refresh_token), ...who, ...extra, at: Date.now(), by };
  await store.put("system", "conn-" + p, rec); conns[p] = null; access[p] = null; return rec;
}
async function disconnect(p) {
  if (p === "dropbox") return dropbox.forget();
  const c = await connection(p);
  if (c && p === "google") { try { const rt = unseal(p, c.token); await fetch("https://oauth2.googleapis.com/revoke?token=" + enc(rt), { method: "POST" }); } catch {} }
  await store.put("system", "conn-" + p, {}); conns[p] = null; access[p] = null;
}
async function bearer(p) {
  if (p === "dropbox") return dropbox.accessToken();
  const a = access[p]; if (a && a.exp > Date.now() + 60e3) return a.token;
  const c = await connection(p); if (!c) throw err(400, `${PLATFORMS[p]} isn't connected. An administrator can connect it under Administrator › Firm › Client connection.`);
  const rt = unseal(p, c.token);
  const t = p === "google" ? await tokenCall("https://oauth2.googleapis.com/token", { grant_type: "refresh_token", refresh_token: rt, client_id: appId(p), client_secret: appSecret(p) })
    : await tokenCall((c.accounts || ZACC()) + "/oauth/v2/token", { grant_type: "refresh_token", refresh_token: rt, client_id: appId(p), client_secret: appSecret(p) });
  access[p] = { token: t.access_token, exp: Date.now() + (t.expires_in || 3600) * 1000 }; return t.access_token;
}

// ---------- the operations, per platform ----------
// item: {id, name, size, folder, mime, webUrl, parentId}
const safeName = (s) => String(s || "file").replace(/[\\/:*?"<>|#%\u0000-\u001f]+/g, "-").trim().slice(0, 200) || "file";

function teamsDrive(driveId) {
  const norm = (it) => ({ id: it.id, name: it.name, size: it.size || 0, folder: !!it.folder, mime: it.file?.mimeType || "", webUrl: it.webUrl || "", parentId: it.parentReference?.id || "" });
  const pathOf = async (id) => { const it = await graph.call(`/drives/${enc(driveId)}/items/${enc(id)}?$select=id,name,parentReference,root`); return it.root ? "" : `${it.parentReference?.path || ""}/${it.name}`; };
  return { kind: "teams", drive: driveId,
    item: async (id) => norm(await graph.call(`/drives/${enc(driveId)}/items/${enc(id)}?$select=id,name,size,folder,file,webUrl,parentReference`)),
    children: async (id) => (await graph.all(`/drives/${enc(driveId)}/items/${enc(id)}/children?$select=id,name,size,folder,file,webUrl,parentReference&$top=200`)).map(norm),
    content: async (id, { pdf } = {}) => Buffer.from(await (await graph.call(`/drives/${enc(driveId)}/items/${enc(id)}/content${pdf ? "?format=pdf" : ""}`, { raw: true })).arrayBuffer()),
    canPdf: true,
    mkdir: async (parentId, name) => norm(await graph.folder(driveId, parentId, name)),
    upload: async (parentId, name, buf, { replace = true } = {}) => norm(replace ? await graph.upload(driveId, parentId, name, buf)
      : await graph.call(`/drives/${enc(driveId)}/items/${enc(parentId)}:/${enc(safeName(name))}:/content?@microsoft.graph.conflictBehavior=rename`, { method: "PUT", body: buf, headers: { "Content-Type": "application/octet-stream" } })),
    move: async (id, parentId, newName) => norm(await graph.call(`/drives/${enc(driveId)}/items/${enc(id)}?@microsoft.graph.conflictBehavior=rename`, { method: "PATCH", body: { parentReference: { id: parentId }, ...(newName ? { name: safeName(newName) } : {}) } })),
    inside: async (id, ancestorId) => { if (id === ancestorId) return true; const [p, a] = [await pathOf(id), await pathOf(ancestorId)]; return p === a || p.startsWith(a + "/"); },
    lock: null, share: null };
}

function dropboxDrive() {
  const api = (path, body) => dropbox.api(path, body);
  const web = (p) => "https://www.dropbox.com/home" + (process.env.DROPBOX_WEB_PREFIX || "") + String(p || "").split("/").map(enc).join("/");
  const norm = (m) => ({ id: m.id, name: m.name, size: m.size || 0, folder: m[".tag"] === "folder", mime: "", webUrl: web(m.path_display), path: m.path_display, pathLower: m.path_lower, sharedFolderId: m.shared_folder_id || m.sharing_info?.shared_folder_id || "" });
  const meta = async (id) => norm(await api("/2/files/get_metadata", { path: id }));
  return { kind: "dropbox", drive: "dropbox",
    item: meta,
    async children(id) { const out = []; let j = await api("/2/files/list_folder", { path: id === "root" ? "" : id, limit: 2000 });
      for (;;) { out.push(...j.entries.filter((e) => e[".tag"] !== "deleted").map(norm)); if (!j.has_more) break; j = await api("/2/files/list_folder/continue", { cursor: j.cursor }); } return out; },
    content: async (id) => { const b = await dropbox.download(id); if (!b) throw err(404, "That file is no longer in Dropbox."); return b; },
    async mkdir(parentId, name) { const base = parentId === "root" ? "" : (await meta(parentId)).path; const path = `${base}/${safeName(name)}`;
      try { return norm((await api("/2/files/create_folder_v2", { path, autorename: false })).metadata); }
      catch (e) { if (/conflict/.test(e.summary || "")) return meta(path); throw e; } },
    async upload(parentId, name, buf, { replace = true } = {}) { const base = (await meta(parentId)).path; const m = await dropbox.upload(`${base}/${safeName(name)}`, buf, !replace); return meta(m.id); },
    async move(id, parentId, newName) { const [it, to] = [await meta(id), await meta(parentId)];
      return norm((await api("/2/files/move_v2", { from_path: it.path, to_path: `${to.path}/${safeName(newName || it.name)}`, autorename: true })).metadata); },
    async inside(id, ancestorId) { const [p, a] = [(await meta(id)).pathLower, (await meta(ancestorId)).pathLower]; return p === a || p.startsWith(a + "/"); },
    async share(folderId, email, message) { // the client becomes an editor of their own folder (Dropbox sends the invitation)
      let it = await meta(folderId); let sid = it.sharedFolderId;
      if (!sid) { let j = await api("/2/sharing/share_folder", { path: it.path, force_async: false, member_policy: "anyone", acl_update_policy: "editors", shared_link_policy: "members" });
        for (let i = 0; j[".tag"] === "async_job_id" && i < 20; i++) { await new Promise((r) => setTimeout(r, 1000)); j = await api("/2/sharing/check_share_job_status", { async_job_id: j.async_job_id }); }
        sid = j.shared_folder_id; }
      if (!sid) throw err(502, "Dropbox didn't share the folder.");
      await api("/2/sharing/add_folder_member", { shared_folder_id: sid, members: [{ member: { ".tag": "email", email }, access_level: { ".tag": "editor" } }], quiet: false, ...(message ? { custom_message: message.slice(0, 1000) } : {}) });
      return { shared: true, sharedFolderId: sid }; },
    async lock(folderId, lock) { // Dropbox file locking (Dropbox plans with file locking): nobody but the firm can change a locked file
      const files = (await dropbox.listAll((await meta(folderId)).path)).filter((e) => e[".tag"] === "file"); const out = { done: 0, failed: 0 };
      for (let i = 0; i < files.length; i += 500) { const entries = files.slice(i, i + 500).map((f) => ({ path: f.path_lower }));
        try { const r = await api(lock ? "/2/files/lock_file_batch" : "/2/files/unlock_file_batch", { entries }); for (const e of r.entries || []) e[".tag"] === "success" ? out.done++ : (out.failed++, out.error = out.error || JSON.stringify(e.failure || e).slice(0, 160)); }
        catch (e) { out.failed += entries.length; out.error = e.message; } }
      return out; } };
}

function googleDrive() {
  const G = "https://www.googleapis.com/drive/v3", U = "https://www.googleapis.com/upload/drive/v3";
  const FIELDS = "id,name,mimeType,size,webViewLink,parents";
  const FOLDER = "application/vnd.google-apps.folder";
  async function call(url, { method = "GET", body, raw, headers = {} } = {}) {
    const r = await fetch(url + (url.includes("?") ? "&" : "?") + "supportsAllDrives=true", { method, headers: { Authorization: "Bearer " + (await bearer("google")), ...(body && !Buffer.isBuffer(body) ? { "Content-Type": "application/json" } : {}), ...headers }, body: body && !Buffer.isBuffer(body) ? JSON.stringify(body) : body });
    if (raw) { if (!r.ok) throw err(r.status === 404 ? 404 : 502, `Google Drive couldn't return the file (${r.status}).`); return r; }
    const j = r.status === 204 ? {} : await r.json().catch(() => ({}));
    if (!r.ok) throw err(r.status === 404 ? 404 : r.status === 403 ? 403 : 502, "Google Drive: " + (j.error?.message || r.status)); return j;
  }
  const norm = (f) => ({ id: f.id, name: f.name, size: Number(f.size || 0), folder: f.mimeType === FOLDER, mime: f.mimeType || "", webUrl: f.webViewLink || "", parentId: (f.parents || [])[0] || "" });
  const q = (s) => String(s).replace(/\\/g, "\\\\").replace(/'/g, "\\'");
  const list = async (query) => { const out = []; let tok = "";
    do { const j = await call(`${G}/files?q=${enc(query)}&fields=${enc("nextPageToken,files(" + FIELDS + ")")}&pageSize=200&includeItemsFromAllDrives=true${tok ? "&pageToken=" + enc(tok) : ""}`); out.push(...(j.files || []).map(norm)); tok = j.nextPageToken || ""; } while (tok);
    return out; };
  const item = async (id) => norm(await call(`${G}/files/${enc(id)}?fields=${FIELDS}`));
  async function sendFile(id, parentId, name, buf) { // resumable upload, one request
    const init = await call(id ? `${U}/files/${enc(id)}?uploadType=resumable` : `${U}/files?uploadType=resumable`, { method: id ? "PATCH" : "POST", body: id ? {} : { name: safeName(name), parents: [parentId] }, raw: true, headers: { "X-Upload-Content-Length": String(buf.length) } });
    const loc = init.headers.get("location"); if (!loc) throw err(502, "Google Drive didn't start the upload.");
    const r = await fetch(loc, { method: "PUT", headers: { "Content-Length": String(buf.length) }, body: buf }); const j = await r.json().catch(() => ({}));
    if (!r.ok) throw err(502, "Google Drive upload failed: " + (j.error?.message || r.status)); return item(j.id);
  }
  async function walk(folderId, out = []) { for (const k of await list(`'${q(folderId)}' in parents and trashed = false`)) { if (k.folder) await walk(k.id, out); else out.push(k); } return out; }
  return { kind: "google", drive: "google",
    item,
    children: (id) => list(`'${q(id)}' in parents and trashed = false`),
    async content(id) { const it = await item(id);
      const r = it.mime.startsWith("application/vnd.google-apps.") ? await call(`${G}/files/${enc(id)}/export?mimeType=${enc(/spreadsheet/.test(it.mime) ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : "application/pdf")}`, { raw: true }) : await call(`${G}/files/${enc(id)}?alt=media`, { raw: true });
      return Buffer.from(await r.arrayBuffer()); },
    async mkdir(parentId, name) { const f = (await list(`'${q(parentId)}' in parents and name = '${q(name)}' and mimeType = '${FOLDER}' and trashed = false`))[0]; if (f) return f;
      return norm(await call(`${G}/files?fields=${FIELDS}`, { method: "POST", body: { name: safeName(name), mimeType: FOLDER, parents: [parentId] } })); },
    async upload(parentId, name, buf, { replace = true } = {}) { const ex = replace ? (await list(`'${q(parentId)}' in parents and name = '${q(safeName(name))}' and trashed = false`)).find((x) => !x.folder) : null; return sendFile(ex?.id, parentId, name, buf); },
    async move(id, parentId, newName) { const f = await call(`${G}/files/${enc(id)}?fields=parents`);
      return norm(await call(`${G}/files/${enc(id)}?addParents=${enc(parentId)}&removeParents=${enc((f.parents || []).join(","))}&fields=${FIELDS}`, { method: "PATCH", body: newName ? { name: safeName(newName) } : {} })); },
    async inside(id, ancestorId) { let cur = id; for (let i = 0; i < 25 && cur; i++) { if (cur === ancestorId) return true; cur = (await call(`${G}/files/${enc(cur)}?fields=parents`)).parents?.[0]; } return false; },
    async share(folderId, email, message) { await call(`${G}/files/${enc(folderId)}/permissions?sendNotificationEmail=true${message ? "&emailMessage=" + enc(message.slice(0, 1000)) : ""}`, { method: "POST", body: { type: "user", role: "writer", emailAddress: email } }); return { shared: true }; },
    async lock(folderId, lock) { const out = { done: 0, failed: 0 }; // read-only content restriction that only the owner (the firm) can lift
      for (const f of await walk(folderId)) { try { await call(`${G}/files/${enc(f.id)}?fields=id`, { method: "PATCH", body: { contentRestrictions: [lock ? { readOnly: true, ownerRestricted: true, reason: "Tax year locked in Power Tax" } : { readOnly: false }] } }); out.done++; }
        catch (e) { out.failed++; out.error = out.error || e.message; } }
      return out; } };
}

function zohoDrive() {
  const base = async () => ((await connection("zoho"))?.apiDomain || "https://www.zohoapis.com") + "/workdrive/api/v1";
  async function call(path, { method = "GET", body, raw, form } = {}) {
    const url = path.startsWith("https://") ? path : (await base()) + path;
    const r = await fetch(url, { method, headers: { Authorization: "Zoho-oauthtoken " + (await bearer("zoho")), Accept: "application/vnd.api+json", ...(body ? { "Content-Type": "application/json" } : {}) }, body: form || (body ? JSON.stringify(body) : undefined) });
    if (raw) { if (!r.ok) throw err(r.status === 404 ? 404 : 502, `Zoho WorkDrive couldn't return the file (${r.status}).`); return r; }
    const j = r.status === 204 ? {} : await r.json().catch(() => ({}));
    if (!r.ok) throw err(r.status === 404 ? 404 : 502, "Zoho WorkDrive: " + (j.errors?.[0]?.title || j.errors?.[0]?.id || r.status)); return j;
  }
  const norm = (d) => { const a = d.attributes || {}; return { id: d.id || a.resource_id, name: a.name, size: Number(a.storage_info?.size_in_bytes || a.size_in_bytes || 0), folder: a.is_folder === true || a.type === "folder", mime: a.mime_type || "", webUrl: a.permalink || "", parentId: a.parent_id || "" }; };
  const item = async (id) => norm((await call(`/files/${enc(id)}`)).data);
  async function children(id) { const out = []; for (let off = 0; off < 5000; off += 50) { const j = await call(`/files/${enc(id)}/files?page%5Blimit%5D=50&page%5Boffset%5D=${off}`); const d = (j.data || []).map(norm); out.push(...d); if (d.length < 50) break; } return out; }
  return { kind: "zoho", drive: "zoho",
    item, children,
    async content(id) { const dl = (await base()).replace(/^https:\/\/[a-z.]*zohoapis\./, "https://download.zoho.").replace(/\/workdrive\/api\/v1$/, "");
      return Buffer.from(await (await call(`${dl}/v1/workdrive/download/${enc(id)}`, { raw: true })).arrayBuffer()); },
    async mkdir(parentId, name) { const f = (await children(parentId)).find((x) => x.folder && x.name.toLowerCase() === String(name).toLowerCase()); if (f) return f;
      return norm((await call("/files", { method: "POST", body: { data: { attributes: { name: safeName(name), parent_id: parentId }, type: "files" } } })).data); },
    async upload(parentId, name, buf, { replace = true } = {}) { const fd = new FormData(); fd.append("filename", safeName(name)); fd.append("parent_id", parentId); fd.append("override-name-exist", replace ? "true" : "false"); fd.append("content", new Blob([buf]), safeName(name));
      const j = await call("/upload", { method: "POST", form: fd }); const d = Array.isArray(j.data) ? j.data[0] : j.data; return item(d?.attributes?.resource_id || d?.id); },
    async move(id, parentId, newName) { const j = await call(`/files/${enc(id)}`, { method: "PATCH", body: { data: { attributes: { parent_id: parentId, ...(newName ? { name: safeName(newName) } : {}) }, type: "files" } } }); return j.data ? norm(j.data) : item(id); },
    async inside(id, ancestorId) { let cur = id; for (let i = 0; i < 25 && cur; i++) { if (cur === ancestorId) return true; cur = (await item(cur)).parentId; } return false; },
    async share(folderId, email, message) { await call("/permissions", { method: "POST", body: { data: { type: "permissions", attributes: { resource_id: folderId, shared_type: "personal", email_id: email, role_id: process.env.ZOHO_EDITOR_ROLE || "3", send_notification_mail: true, ...(message ? { message: message.slice(0, 1000) } : {}) } } } }); return { shared: true }; },
    lock: null };
}

// the drive a file link belongs to
function forDrive(drive) {
  if (drive === "dropbox") return dropboxDrive(); if (drive === "google") return googleDrive(); if (drive === "zoho") return zohoDrive();
  if (!graph.configured()) throw err(503, "Teams sync isn't set up on this server yet. An administrator needs to run scripts/setup-teams.sh.");
  return teamsDrive(drive);
}
const forUri = (u) => { const p = parse(u); if (!p) throw err(400, "That isn't a file link Power Tax knows."); return { drv: forDrive(p.drive), id: p.id }; };

// the firm's top folder for client folders on Dropbox / Google / Zoho (made the first time)
async function firmRoot(platform) {
  const w = await workspace(); const d = forDrive(platform);
  if (platform === "dropbox") { const path = "/" + String(w.root || "Power Tax Clients").replace(/^\/+|\/+$/g, ""); try { return await d.item(path); } catch { return d.mkdir("root", path.slice(1)); } }
  if (w.rootId && w.rootPlatform === platform) return d.item(w.rootId);
  let parent = "root";
  if (platform === "zoho") { const c = await connection("zoho"); // the administrator's private space in WorkDrive
    const r = await fetch(((c?.apiDomain) || "https://www.zohoapis.com") + `/workdrive/api/v1/users/${enc(c?.userId || "me")}/privatespace`, { headers: { Authorization: "Zoho-oauthtoken " + (await bearer("zoho")), Accept: "application/vnd.api+json" } }).then((x) => x.json()).catch(() => ({}));
    parent = (Array.isArray(r.data) ? r.data[0] : r.data)?.id; if (!parent) throw err(400, "Paste the ID of a Zoho WorkDrive folder for client folders (Administrator › Firm › Client connection)."); }
  const f = await d.mkdir(parent, w.root || "Power Tax Clients");
  const next = { ...w, rootId: f.id, rootPlatform: platform }; await store.put("system", "workspace", next); setWorkspace(next); return f;
}

module.exports = { PLATFORMS, OTHER, uriOf, parse, workspace, setWorkspace, connection, configured, authorizeUrl, connect, disconnect, forDrive, forUri, firmRoot, safeName };
