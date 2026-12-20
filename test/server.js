// Local stand-in for the Azure deployment, for testing only: serves app/ and runs the API functions in one Node process
// with an in-memory store. Simulations (all optional):
//   FAKE_AI=1      Claude answers with a fixed classification / extraction
//   FAKE_GRAPH=1   Microsoft 365: one team, one channel with a Files folder, file moves and retention labels
//   FAKE_PORTAL=1  Power Firm portal at http://portal.test (account ACC-1, people below), records usage reports
//   FAKE_DROPBOX=1 Dropbox app + account (files kept in memory; see /__state dropbox)
//   FAKE_GOOGLE=1  Google Drive app + account (folders and files in memory; see /__state drive)
//   FAKE_ZOHO=1    Zoho WorkDrive app + account (same)
//   FAKE_MAIL=1    the firm mailbox in Microsoft 365 (needs FAKE_GRAPH): sent mail in /__state mail.sent, POST /__mail adds a client email
//   FAKE workflow  posts to *.logic.azure.com are recorded
// Sign in as a Microsoft user with the cookie pt_user=<key in USERS>, or through the fake portal (/api/portal/signin?pp_token=<email>).
// Inspect: GET /__state (posts, usage reports, graph items, dropbox, drive (Google / Zoho), mail).
process.env.STORE_DRIVER = "memory"; process.env.DEV_AUTH = "1";
const http = require("http"), fs = require("fs"), path = require("path"), Module = require("module");
const routes = [], timers = {}; global.__timers = timers;
const fakeFunctions = { app: { http: (name, o) => routes.push({ name, ...o }), timer: (name, o) => { timers[name] = o; }, storageQueue: () => {} }, output: { storageQueue: (o) => o } };
const state = { posts: [], usage: [], labels: {}, dropbox: { files: new Map(), folders: new Map(), shares: [], locks: [] }, messages: [], drive: { items: new Map(), shares: [], locks: {} }, mail: { sent: [], inbox: [], replies: [] } }; global.__state = state;
const J = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "Content-Type": "application/json" } });

// ---- fake Claude ----
class FakeAnthropic { constructor() { this.beta = { messages: { stream: (body) => ({ abort() {}, finalMessage: async () => {
  const B = JSON.stringify(body); if (B.includes("replied in their Microsoft Teams channel")) { const text = JSON.stringify({ answers: [], docs: [{ d: 2, status: "later", note: "mortgage statement will come next week" }] }); return { id: "msg_" + Date.now(), model: body.model, stop_reason: "end_turn", usage: { input_tokens: 300, output_tokens: 40 }, content: [{ type: "text", text }] }; }
  if (B.includes("identity or banking record")) { const chk = /check/i.test(B.match(/tax return: \\"([^\\"]+)/)?.[1] || ""); const text = JSON.stringify(chk ? { docType: "voided check", person: "taxpayer", routing: "111000025", account: "000123456789", accountType: "checking" } : { docType: "driver's license", person: "taxpayer", dob: "1980-04-15", idNumber: "12345678", idState: "TX", idIssue: "2021-05-01", idExpires: "2029-04-15" });
    return { id: "msg_" + Date.now(), model: body.model, stop_reason: "end_turn", usage: { input_tokens: 500, output_tokens: 60 }, content: [{ type: "text", text }] }; }
  if (B.includes("Choose the folder") && /File name: \\"[^\\"]*(licen|check)/i.test(B)) { const n = (B.match(/(\d+)\. 00 Permanent information/) || [])[1]; const text = JSON.stringify({ folder: Number(n), docType: /check/i.test(B.match(/File name: \\"([^\\"]+)/)[1]) ? "voided check" : "driver's license", summary: "ID / bank record", request: null });
    return { id: "msg_" + Date.now(), model: body.model, stop_reason: "end_turn", usage: { input_tokens: 400, output_tokens: 40 }, content: [{ type: "text", text }] }; }
  const text = B.includes("Choose the folder") ? JSON.stringify({ folder: 1, docType: "W-2", taxYear: 2025, summary: "Wage statement", request: 0 }) : JSON.stringify({ docType: "W-2", fields: [] });
  return { id: "msg_" + Date.now(), model: body.model, stop_reason: "end_turn", usage: { input_tokens: 1200, output_tokens: 80 }, content: [{ type: "text", text }] }; } }) } }; } }
if (process.env.FAKE_AI) process.env.ANTHROPIC_API_KEY = "fake";
const origLoad = Module._load; Module._load = function (req, ...a) { if (req === "@azure/functions") return fakeFunctions; if (req === "@anthropic-ai/sdk" && process.env.FAKE_AI) return { default: FakeAnthropic }; return origLoad.call(this, req, ...a); };

// ---- fake Microsoft Graph, portal and Teams workflow ----
const items = new Map(); let n = 0; const add = (id, name, parent, extra = {}) => { items.set(id, { id, name, parent, ...extra }); return items.get(id); };
add("root", "root", null, { folder: true }); add("chan", "General", "root", { folder: true });
global.__fake = { items, add, byName: (nm) => [...items.values()].find((i) => i.name === nm) };
const meta = (it) => ({ id: it.id, name: it.name, size: it.content?.length || 0, webUrl: "https://sp.test/" + encodeURIComponent(it.name), parentReference: { driveId: "d1", id: it.parent }, ...(it.folder ? { folder: {} } : { file: { mimeType: it.mime || "text/plain" } }) });
const PEOPLE = { "owner@client.test": "admin", "amy@client.test": "user", "cara@client.test": "customer", "other@elsewhere.test": null };
const realFetch = global.fetch;
global.fetch = async (url, opt = {}) => {
  const u = new URL(url); const m = opt.method || "GET";
  if (process.env.FAKE_DROPBOX && /dropboxapi\.com$/.test(u.hostname)) {
    const D = state.dropbox; const auth = String(opt.headers?.Authorization || "");
    if (u.pathname === "/oauth2/token") { const b = new URLSearchParams(opt.body); if (auth !== "Basic " + Buffer.from("dbkey:dbsecret").toString("base64")) return J({ error: "invalid_client" }, 400);
      if (b.get("grant_type") === "authorization_code") return b.get("code") === "good" ? J({ access_token: "at1", refresh_token: "rt-secret", expires_in: 14400 }) : J({ error: "invalid_grant" }, 400);
      return b.get("refresh_token") === "rt-secret" ? J({ access_token: "at2", expires_in: 14400 }) : J({ error: "invalid_grant" }, 400); }
    if (!/^Bearer at[12]$/.test(auth)) return J({ error_summary: "invalid_access_token/" }, 401);
    const arg = opt.headers?.["Dropbox-API-Arg"] ? JSON.parse(opt.headers["Dropbox-API-Arg"]) : JSON.parse(opt.body || "{}");
    const find = (p) => p.startsWith("id:") ? [...D.files.entries()].find(([, f]) => f.id === p) : D.files.has(p.toLowerCase()) ? [p.toLowerCase(), D.files.get(p.toLowerCase())] : null;
    if (u.pathname === "/2/users/get_current_account") return J({ account_id: "dbid:1", email: "firm@dropbox.test", name: { display_name: "Firm Dropbox" } });
    if (u.pathname === "/2/auth/token/revoke") { D.revoked = true; return J(null); }
    if (u.pathname === "/2/files/upload") { let path = arg.path; if (arg.mode === "add" && arg.autorename) { let i = 1; while (D.files.has(path.toLowerCase())) path = arg.path.replace(/(\.[^./]*)?$/, ` (${++i})$1`); }
      const buf = Buffer.from(await new Response(opt.body).arrayBuffer()); const prev = D.files.get(path.toLowerCase()); const id = prev?.id || "id:f" + (++n); D.files.set(path.toLowerCase(), { id, path, buf }); return J({ id, path_display: path, name: path.split("/").pop(), size: buf.length }); }
    if (u.pathname === "/2/files/download") { const f = find(arg.path); if (!f) return J({ error_summary: "path/not_found/" }, 409); return new Response(f[1].buf, { status: 200, headers: { "Dropbox-API-Result": JSON.stringify({ name: f[1].path.split("/").pop() }) } }); }
    const DF = D.folders; const low = (x) => String(x).toLowerCase();
    const resolve = (p) => { if (!p) return { path: "", folder: true, id: "root" }; if (p.startsWith("id:")) { for (const f of D.files.values()) if (f.id === p) return { ...f, folder: false }; for (const f of DF.values()) if (f.id === p) return { ...f, folder: true }; return null; }
      if (D.files.has(low(p))) return { ...D.files.get(low(p)), folder: false }; if (DF.has(low(p))) return { ...DF.get(low(p)), folder: true }; return null; };
    const md = (f) => ({ ".tag": f.folder ? "folder" : "file", id: f.id, name: f.path.split("/").pop(), path_display: f.path, path_lower: low(f.path), ...(f.folder ? {} : { size: f.buf.length }), ...(f.sid ? { shared_folder_id: f.sid } : {}) });
    const parentOf = (path) => path.slice(0, path.lastIndexOf("/"));
    if (u.pathname === "/2/files/get_metadata") { const f = resolve(arg.path); return f ? J(md(f)) : J({ error_summary: "path/not_found/" }, 409); }
    if (u.pathname === "/2/files/create_folder_v2") { if (DF.has(low(arg.path))) return J({ error_summary: "path/conflict/folder/" }, 409); const f = { id: "id:d" + (++n), path: arg.path }; DF.set(low(arg.path), f); return J({ metadata: md({ ...f, folder: true }) }); }
    if (u.pathname === "/2/files/list_folder") { const base = resolve(arg.path); if (!base) return J({ error_summary: "path/not_found/" }, 409); const bp = low(base.path);
      const all = [...[...DF.values()].map((f) => ({ ...f, folder: true })), ...[...D.files.values()].map((f) => ({ ...f, folder: false }))];
      return J({ entries: all.filter((f) => arg.recursive ? low(f.path).startsWith(bp + "/") : low(parentOf(f.path)) === bp).map(md), has_more: false, cursor: "c" }); }
    if (u.pathname === "/2/files/move_v2") { const f = resolve(arg.from_path); if (!f) return J({ error_summary: "from_lookup/not_found/" }, 409); let to = arg.to_path; let i = 1; while (D.files.has(low(to)) || DF.has(low(to))) to = arg.to_path.replace(/(\.[^./]*)?$/, ` (${++i})$1`);
      if (f.folder) { const old = low(f.path); for (const [k, v] of [...DF.entries()]) if (k === old || k.startsWith(old + "/")) { DF.delete(k); v.path = to + v.path.slice(f.path.length); DF.set(low(v.path), v); } for (const [k, v] of [...D.files.entries()]) if (k.startsWith(old + "/")) { D.files.delete(k); v.path = to + v.path.slice(f.path.length); D.files.set(low(v.path), v); } }
      else { const v = D.files.get(low(f.path)); D.files.delete(low(f.path)); v.path = to; D.files.set(low(to), v); }
      return J({ metadata: md(resolve(f.id)) }); }
    if (u.pathname === "/2/sharing/share_folder") { const f = resolve(arg.path); const v = DF.get(low(f.path)); v.sid = "sf" + (++n); return J({ shared_folder_id: v.sid, name: f.path.split("/").pop() }); }
    if (u.pathname === "/2/sharing/add_folder_member") { D.shares.push({ sid: arg.shared_folder_id, members: arg.members.map((m) => m.member.email + ":" + m.access_level[".tag"]) }); return J(null); }
    if (u.pathname === "/2/files/lock_file_batch" || u.pathname === "/2/files/unlock_file_batch") { const lock = u.pathname.includes("/lock_"); arg.entries.forEach((e) => (lock ? D.locks.push(e.path) : (D.locks = D.locks.filter((x) => x !== e.path)))); return J({ entries: arg.entries.map(() => ({ ".tag": "success" })) }); }
    if (u.pathname === "/2/files/delete_v2") { const f = find(arg.path); if (!f) return J({ error_summary: "path_lookup/not_found/" }, 409); D.files.delete(f[0]); return J({ metadata: { id: f[1].id } }); }
    return J({ error_summary: "no fake route " + u.pathname }, 400);
  }
  if (process.env.FAKE_GOOGLE && /(^|\.)(googleapis\.com|google\.com)$/.test(u.hostname)) {
    const G = state.drive; const auth = String(opt.headers?.Authorization || "");
    if (u.hostname === "oauth2.googleapis.com" && u.pathname === "/token") { const b = new URLSearchParams(opt.body); if (b.get("client_secret") !== "gsecret") return J({ error: "invalid_client" }, 401);
      if (b.get("grant_type") === "authorization_code") return b.get("code") === "good" ? J({ access_token: "gat", refresh_token: "grt", expires_in: 3600 }) : J({ error: "invalid_grant" }, 400);
      return b.get("refresh_token") === "grt" ? J({ access_token: "gat", expires_in: 3600 }) : J({ error: "invalid_grant" }, 400); }
    if (u.hostname === "oauth2.googleapis.com" && u.pathname === "/revoke") { G.revoked = true; return J({}); }
    if (u.pathname.startsWith("/upload/session/")) { const buf = Buffer.from(await new Response(opt.body).arrayBuffer()); const pd = G.pending; let it = pd.id && G.items.get(pd.id);
      if (it) it.buf = buf; else { it = { id: "g" + (++n), name: pd.meta.name, parents: pd.meta.parents, buf, mime: /\.xlsx$/.test(pd.meta.name) ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : /\.pdf$/.test(pd.meta.name) ? "application/pdf" : "text/plain" }; G.items.set(it.id, it); }
      return J({ id: it.id, name: it.name }); }
    if (auth !== "Bearer gat") return J({ error: { message: "Invalid Credentials" } }, 401);
    if (!G.items.has("root")) G.items.set("root", { id: "root", name: "My Drive", folder: true, parents: [] });
    const gm = (it) => ({ id: it.id, name: it.name, mimeType: it.folder ? "application/vnd.google-apps.folder" : it.mime || "text/plain", ...(it.folder ? {} : { size: String(it.buf.length) }), webViewLink: "https://drive.google.test/" + it.id, parents: it.parents });
    let r;
    if (u.pathname === "/drive/v3/about") return J({ user: { emailAddress: "firm@gmail.test", displayName: "Firm Google" } });
    if (u.pathname === "/drive/v3/files" && m === "GET") { const q = u.searchParams.get("q") || ""; const par = /'([^']+)' in parents/.exec(q)?.[1]; const nm = /name = '((?:[^'\\]|\\.)*)'/.exec(q)?.[1]?.replace(/\\(.)/g, "$1"); const fo = /mimeType = 'application\/vnd\.google-apps\.folder'/.test(q);
      return J({ files: [...G.items.values()].filter((i) => i.id !== "root" && (i.parents || []).includes(par) && (!nm || i.name === nm) && (!fo || i.folder)).map(gm) }); }
    if (u.pathname === "/drive/v3/files" && m === "POST") { const b = JSON.parse(opt.body); const it = { id: "g" + (++n), name: b.name, folder: b.mimeType === "application/vnd.google-apps.folder", parents: b.parents, buf: Buffer.alloc(0) }; G.items.set(it.id, it); return J(gm(it)); }
    if ((r = /^\/upload\/drive\/v3\/files(?:\/([\w-]+))?$/.exec(u.pathname)) && u.searchParams.get("uploadType") === "resumable") { const b = JSON.parse(opt.body || "{}"); G.pending = { id: r[1], meta: b }; return new Response("", { status: 200, headers: { location: "https://www.googleapis.com/upload/session/" + (++n) } }); }
    if ((r = /^\/drive\/v3\/files\/([\w-]+)\/permissions$/.exec(u.pathname))) { const b = JSON.parse(opt.body); G.shares.push({ id: r[1], email: b.emailAddress, role: b.role, notify: u.searchParams.get("sendNotificationEmail") }); return J({ id: "p" + (++n) }); }
    if ((r = /^\/drive\/v3\/files\/([\w-]+)$/.exec(u.pathname))) { const it = G.items.get(r[1]); if (!it) return J({ error: { message: "File not found" } }, 404);
      if (m === "PATCH") { if (u.searchParams.get("addParents")) it.parents = [u.searchParams.get("addParents")]; const b = JSON.parse(opt.body || "{}"); if (b.name) it.name = b.name; if (b.contentRestrictions) G.locks[it.id] = !!b.contentRestrictions[0].readOnly; }
      if (u.searchParams.get("alt") === "media") return new Response(it.buf); return J(gm(it)); }
    return J({ error: { message: "fake google: no route " + m + " " + u.pathname } }, 400);
  }
  if (process.env.FAKE_ZOHO && /zoho/.test(u.hostname)) {
    const Z = state.drive; const auth = String(opt.headers?.Authorization || "");
    if (/^accounts\.zoho/.test(u.hostname) && u.pathname === "/oauth/v2/token") { const b = new URLSearchParams(opt.body); if (b.get("client_secret") !== "zsecret") return J({ error: "invalid_client" });
      if (b.get("grant_type") === "authorization_code") return b.get("code") === "good" ? J({ access_token: "zat", refresh_token: "zrt", api_domain: "https://www.zohoapis.com", expires_in: 3600 }) : J({ error: "invalid_code" });
      return b.get("refresh_token") === "zrt" ? J({ access_token: "zat", expires_in: 3600 }) : J({ error: "invalid_code" }); }
    if (auth !== "Zoho-oauthtoken zat") return J({ errors: [{ id: "F000", title: "Invalid OAuth token" }] }, 401);
    if (!Z.items.has("zps")) Z.items.set("zps", { id: "zps", name: "My Folders", folder: true, parents: [] });
    const zm = (it) => ({ id: it.id, type: "files", attributes: { name: it.name, is_folder: !!it.folder, type: it.folder ? "folder" : "file", storage_info: { size_in_bytes: it.folder ? 0 : it.buf.length }, permalink: "https://workdrive.zoho.test/file/" + it.id, parent_id: (it.parents || [])[0] || "" } });
    const p = u.pathname.replace(/^\/workdrive\/api\/v1/, ""); let r;
    if (p === "/users/me") return J({ data: { id: "zu1", attributes: { email_id: "firm@zoho.test", display_name: "Firm Zoho" } } });
    if (/^\/users\/[\w]+\/privatespace$/.test(p)) return J({ data: [{ id: "zps", type: "privatespace" }] });
    if ((r = /^\/files\/([\w-]+)\/files$/.exec(p))) { const off = Number(u.searchParams.get("page[offset]") || 0); return J({ data: [...Z.items.values()].filter((i) => (i.parents || [])[0] === r[1]).slice(off, off + 50).map(zm) }); }
    if (p === "/files" && m === "POST") { const a = JSON.parse(opt.body).data.attributes; const it = { id: "z" + (++n), name: a.name, folder: true, parents: [a.parent_id] }; Z.items.set(it.id, it); return J({ data: zm(it) }); }
    if (p === "/upload" && m === "POST") { const fd = opt.body; const name = fd.get("filename"), parent = fd.get("parent_id"); const buf = Buffer.from(await fd.get("content").arrayBuffer());
      let it = [...Z.items.values()].find((i) => i.parents?.[0] === parent && i.name === name && !i.folder); if (it && fd.get("override-name-exist") === "true") it.buf = buf; else { it = { id: "z" + (++n), name, parents: [parent], buf }; Z.items.set(it.id, it); }
      return J({ data: [{ attributes: { resource_id: it.id, permalink: "https://workdrive.zoho.test/file/" + it.id } }] }); }
    if (p === "/permissions" && m === "POST") { const a = JSON.parse(opt.body).data.attributes; Z.shares.push({ id: a.resource_id, email: a.email_id, role: a.role_id }); return J({ data: { id: "perm" + (++n) } }); }
    if ((r = /^\/files\/([\w-]+)$/.exec(p))) { const it = Z.items.get(r[1]); if (!it) return J({ errors: [{ id: "R008", title: "Resource not found" }] }, 404);
      if (m === "PATCH") { const a = JSON.parse(opt.body).data.attributes; if (a.parent_id) it.parents = [a.parent_id]; if (a.name) it.name = a.name; } return J({ data: zm(it) }); }
    if (u.hostname.startsWith("download.zoho") && (r = /^\/v1\/workdrive\/download\/([\w-]+)$/.exec(u.pathname))) { const it = Z.items.get(r[1]); return it ? new Response(it.buf) : J({}, 404); }
    return J({ errors: [{ id: "F404", title: "fake zoho: no route " + m + " " + u.pathname }] }, 400);
  }
  if (u.hostname.endsWith("logic.azure.com")) { state.posts.push(JSON.parse(opt.body)); return new Response("", { status: 202 }); }
  if (u.hostname === "portal.test") {
    if (opt.headers?.["x-app-key"] !== process.env.PORTAL_KEY) return J({ error: "Bad key" }, 401);
    const b = JSON.parse(opt.body || "{}");
    const mem = (email) => PEOPLE[email] ? [{ email, name: email.split("@")[0], role: PEOPLE[email], account: { code: "ACC-1", name: "Client One LLP" } }] : PEOPLE[email] === null ? [{ email, role: "admin", account: { code: "ACC-9", name: "Other firm" } }] : [];
    if (u.pathname === "/api/apps/token") { const ms = mem(b.token); return ms.length ? J({ ...ms[0], app: "Power Tax" }) : J({ error: "This sign-in link has expired." }, 401); }
    if (u.pathname === "/api/apps/check") return J({ memberships: mem(b.email) });
    if (u.pathname === "/api/apps/credits") return J({ ok: process.env.FAKE_NO_CREDITS !== "1", reason: "No prepaid credits left." });
    if (u.pathname === "/api/usage/ingest") { state.usage.push(b); return J({ ok: true }); }
    return J({ error: "no route" }, 404);
  }
  if (u.hostname === "sales.test") { if (opt.headers?.["x-integration-key"] !== process.env.POWERSALES_KEY) return J({ error: "unauthorized" }, 401);
    return J({ source: "Power Sales", orders: [{ id: "o1", number: "SO-1042", date: "2026-11-02", customer: "Client One LLP", amount: 1800, budgetHours: 6, lines: [{ name: "Individual return – 1040", qty: 1, price: 1800 }] }].filter((o) => (o.customer + o.number).toLowerCase().includes(String(u.searchParams.get("q") || "").toLowerCase())) }); }
  if (u.hostname === "time.test") { if (opt.headers?.["x-integration-key"] !== process.env.POWERTIME_KEY) return J({ error: "unauthorized" }, 401);
    const b = JSON.parse(opt.body); state.time = [...(state.time || []), b]; return J({ created: b.entries.filter((e) => !e.deleted).length, updated: 0, deleted: b.entries.filter((e) => e.deleted).length, problems: [] }); }
  if (process.env.FAKE_GRAPH && u.hostname === "login.microsoftonline.com") return J({ access_token: "fake", expires_in: 3600 });
  if (process.env.FAKE_GRAPH && u.hostname === "graph.microsoft.com") {
    const p = decodeURIComponent(u.pathname.replace(/^\/v1\.0/, "")); let r;
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/retentionLabel$/.exec(p))) { if (m === "DELETE") { delete state.labels[r[1]]; return new Response(null, { status: 204 }); } state.labels[r[1]] = JSON.parse(opt.body).name; return J({}); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/children$/.exec(p))) { if (m === "POST") { const b = JSON.parse(opt.body); return J(meta(add("f" + ++n, b.name, r[1], { folder: true })), 201); } return J({ value: [...items.values()].filter((i) => i.parent === r[1]).map(meta) }); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+):\/(.+):\/content$/.exec(p)) && m === "PUT") return J(meta(add("u" + ++n, r[2], r[1], { content: Buffer.from(opt.body) })), 201);
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/content$/.exec(p))) { const it = items.get(r[1]); return it ? new Response(it.content || "") : J({ error: { message: "nf" } }, 404); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)$/.exec(p))) { const it = items.get(r[1]); if (!it) return J({ error: { message: "Item not found" } }, 404);
      if (m === "PATCH") { const b = JSON.parse(opt.body); if (b.parentReference?.id) it.parent = b.parentReference.id; if (b.name) it.name = b.name; } return J(meta(it)); }
    if (/^\/teams\/\w+\/channels\/\w+\/messages$/.test(p)) return J({ value: state.messages });
    if (process.env.FAKE_MAIL && (r = /^\/users\/([^/]+)\/sendMail$/.exec(p))) { const b = JSON.parse(opt.body); state.mail.sent.push({ from: r[1], to: b.message.toRecipients.map((x) => x.emailAddress.address), subject: b.message.subject, html: b.message.body.content, attachments: (b.message.attachments || []).map((a) => ({ name: a.name, size: Buffer.from(a.contentBytes, "base64").length })) }); return new Response(null, { status: 202 }); }
    if (process.env.FAKE_MAIL && /^\/users\/[^/]+\/mailFolders\/inbox\/messages$/.test(p)) { const ge = Date.parse((/receivedDateTime ge (\S+)/.exec(u.searchParams.get("$filter") || "") || [])[1] || 0); return J({ value: state.mail.inbox.filter((x) => Date.parse(x.receivedDateTime) >= ge).map(({ files, ...x }) => ({ ...x, hasAttachments: !!(files || []).length })) }); }
    if (process.env.FAKE_MAIL && (r = /^\/users\/[^/]+\/messages\/([^/]+)\/attachments$/.exec(p))) { const msg = state.mail.inbox.find((x) => x.id === r[1]); return J({ value: (msg?.files || []).map((f) => ({ "@odata.type": "#microsoft.graph.fileAttachment", name: f.name, contentType: "text/plain", isInline: false, contentBytes: Buffer.from(f.text).toString("base64") })) }); }
    if (process.env.FAKE_MAIL && (r = /^\/users\/[^/]+\/messages\/([^/]+)\/reply$/.exec(p))) { state.mail.replies.push({ id: r[1], html: JSON.parse(opt.body).comment }); return new Response(null, { status: 202 }); }
    if (/^\/teams\/\w+\/channels\/\w+\/filesFolder$/.test(p)) return J(meta(items.get("chan")));
    return J({ error: { message: "fake graph: no route " + m + " " + p } }, 400);
  }
  return realFetch(url, opt);
};
if (process.env.FAKE_GRAPH) Object.assign(process.env, { GRAPH_TENANT_ID: "t", GRAPH_CLIENT_ID: "c", GRAPH_CLIENT_SECRET: "s" });
if (process.env.FAKE_DROPBOX) Object.assign(process.env, { DROPBOX_APP_KEY: "dbkey", DROPBOX_APP_SECRET: "dbsecret", SITE_URL: "http://localhost:" + (process.env.PORT || 4280) });
if (process.env.FAKE_GOOGLE) Object.assign(process.env, { GOOGLE_CLIENT_ID: "gid", GOOGLE_CLIENT_SECRET: "gsecret", SITE_URL: "http://localhost:" + (process.env.PORT || 4280) });
if (process.env.FAKE_ZOHO) Object.assign(process.env, { ZOHO_CLIENT_ID: "zid", ZOHO_CLIENT_SECRET: "zsecret", SITE_URL: "http://localhost:" + (process.env.PORT || 4280) });
if (process.env.FAKE_SALES) Object.assign(process.env, { POWERSALES_URL: "http://sales.test", POWERSALES_KEY: "p".repeat(32), POWERTIME_URL: "http://time.test", POWERTIME_KEY: "q".repeat(32) });
if (process.env.FAKE_PORTAL) Object.assign(process.env, { PORTAL_URL: "http://portal.test", PORTAL_KEY: "k".repeat(32), PORTAL_ACCOUNT: "ACC-1", SESSION_SECRET: "s".repeat(32) });

const api = path.join(__dirname, "../api/src/functions"); fs.readdirSync(api).forEach((f) => require(path.join(api, f)));
const match = (route, p) => { const rp = route.split("/"), pp = p.split("/"); if (rp.length !== pp.length) return null; const params = {}; for (let i = 0; i < rp.length; i++) { const mm = /^\{(\w+)\}$/.exec(rp[i]); if (mm) params[mm[1]] = decodeURIComponent(pp[i]); else if (rp[i] !== pp[i]) return null; } return params; };
const USERS = { owner: { userId: "u-owner", userDetails: "owner@firm.com", userRoles: ["anonymous", "authenticated", "admin"], identityProvider: "aad" },
  amyms: { userId: "u-amy", userDetails: "amy@client.test", userRoles: ["anonymous", "authenticated"], identityProvider: "aad" },
  stranger: { userId: "u-x", userDetails: "other@elsewhere.test", userRoles: ["anonymous", "authenticated"], identityProvider: "aad" } };
const who = (req) => { const m = /pt_user=(\w+)/.exec(req.headers.cookie || ""); return m ? USERS[m[1]] : null; };
http.createServer(async (req, res) => {
  const u = new URL(req.url, "http://x"); const p = who(req);
  if (u.pathname === "/__state") { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify({ ...state, dropbox: { revoked: state.dropbox.revoked, files: [...state.dropbox.files.values()].map((f) => ({ id: f.id, path: f.path, size: f.buf.length })), folders: [...state.dropbox.folders.values()].map((f) => f.path), shares: state.dropbox.shares, locks: state.dropbox.locks },
    drive: { items: [...state.drive.items.values()].map((i) => ({ id: i.id, name: i.name, parent: (i.parents || [])[0] || "", folder: !!i.folder, size: i.buf?.length || 0 })), shares: state.drive.shares, locks: state.drive.locks, revoked: state.drive.revoked }, items: [...items.values()].map((i) => ({ id: i.id, name: i.name, parent: i.parent, folder: !!i.folder })) })); }
  if (u.pathname === "/__addfile" && req.method === "POST") { const chunks = []; for await (const ch of req) chunks.push(ch); const f = global.__fake.byName(u.searchParams.get("folder")); const it = add("x" + ++n, u.searchParams.get("name"), f.id, { content: Buffer.concat(chunks) }); return res.end(it.id); }
  if (u.pathname === "/__file") { const it = items.get(u.searchParams.get("id")) || global.__fake.byName(u.searchParams.get("name")); return res.end(it?.content || ""); }
  if (u.pathname === "/__addfile") { const f = global.__fake.byName(u.searchParams.get("folder")); const it = add("x" + ++n, u.searchParams.get("name"), f.id, { content: Buffer.from(u.searchParams.get("text") || "x") }); return res.end(it.id); }
  if (u.pathname === "/__mail" && req.method === "POST") { let b = ""; for await (const ch of req) b += ch; const m = JSON.parse(b); state.mail.inbox.push({ id: "mail" + (++n), receivedDateTime: new Date().toISOString(), webLink: "https://outlook.test/m", ...m }); return res.end("ok"); }
  if (u.pathname === "/__dfile") { // add a file to a fake Google / Zoho folder: POST body, ?parent=<id>&name=
    const chunks = []; for await (const ch of req) chunks.push(ch); const it = { id: "x" + (++n), name: u.searchParams.get("name"), parents: [u.searchParams.get("parent")], buf: Buffer.concat(chunks) }; state.drive.items.set(it.id, it); return res.end(it.id); }
  if (u.pathname === "/__dbfile") { const chunks = []; for await (const ch of req) chunks.push(ch); const path = u.searchParams.get("path"); const id = "id:x" + (++n); state.dropbox.files.set(path.toLowerCase(), { id, path, buf: Buffer.concat(chunks) }); return res.end(id); }
  if (u.pathname === "/__dget") { const it = state.drive.items.get(u.searchParams.get("id")); return res.end(it?.buf || ""); }
  if (u.pathname === "/__msgs" && req.method === "POST") { let b = ""; for await (const ch of req) b += ch; state.messages = JSON.parse(b); return res.end("ok"); }
  if (u.pathname === "/__timer") { const t = timers[u.searchParams.get("name")]; await t.handler({}, { log: () => {}, error: console.error }); return res.end("ok"); }
  if (u.pathname === "/.auth/me") { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify({ clientPrincipal: p })); }
  if (u.pathname.startsWith("/api/")) {
    const sub = u.pathname.slice(5);
    for (const r of routes) { const params = match(r.route, sub); if (!params || !r.methods.includes(req.method)) continue;
      const chunks = []; for await (const c of req) chunks.push(c); const raw = Buffer.concat(chunks).toString();
      const headers = new Map(Object.entries(req.headers)); if (p) headers.set("x-ms-client-principal", Buffer.from(JSON.stringify(p)).toString("base64"));
      const fake = { method: req.method, params, headers: { get: (k) => headers.get(k.toLowerCase()) ?? null }, query: u.searchParams, json: async () => JSON.parse(raw || "{}") };
      const out = await r.handler(fake, { log: () => {}, error: console.error, extraOutputs: { set: () => {} } });
      res.statusCode = out.status || 200; Object.entries(out.headers || {}).forEach(([k, v]) => res.setHeader(k, v));
      if (out.jsonBody !== undefined) { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify(out.jsonBody)); }
      return res.end(out.body);
    }
    res.statusCode = 404; return res.end("{}");
  }
  const f = path.join(__dirname, "../app", u.pathname === "/" ? "index.html" : u.pathname);
  if (fs.existsSync(f)) res.end(fs.readFileSync(f)); else { res.statusCode = 404; res.end(); }
}).listen(+process.env.PORT || 4280, () => console.log("listening"));
