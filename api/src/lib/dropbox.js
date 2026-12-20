// The firm's own Dropbox as the store for client documents.
//   App settings: DROPBOX_APP_KEY, DROPBOX_APP_SECRET  (the firm's Dropbox app — scripts/connect-dropbox.sh explains how to make one)
//   The connection itself (refresh token, account) is made by an administrator in Power Tax (Administrator › Firm › File storage)
//   and kept encrypted in the private "system" collection; DROPBOX_REFRESH_TOKEN in the app settings works too.
const crypto = require("crypto");
const store = require("./store");

const KEY = () => process.env.DROPBOX_APP_KEY || "";
const SECRET = () => process.env.DROPBOX_APP_SECRET || "";
const configured = () => !!(KEY() && SECRET());
const API = "https://api.dropboxapi.com", CONTENT = "https://content.dropboxapi.com";

// ---- the refresh token, encrypted with a key derived from the app secret and the site's session secret ----
const ek = () => crypto.createHash("sha256").update("pt-dropbox|" + SECRET() + "|" + (process.env.SESSION_SECRET || "")).digest();
function seal(text) { const iv = crypto.randomBytes(12); const c = crypto.createCipheriv("aes-256-gcm", ek(), iv); const enc = Buffer.concat([c.update(text, "utf8"), c.final()]); return [iv, c.getAuthTag(), enc].map((b) => b.toString("base64url")).join("."); }
function unseal(v) { const [iv, tag, enc] = String(v).split(".").map((s) => Buffer.from(s, "base64url")); const d = crypto.createDecipheriv("aes-256-gcm", ek(), iv); d.setAuthTag(tag); return Buffer.concat([d.update(enc), d.final()]).toString("utf8"); }

let conn = null, connAt = 0;
async function connection() { // {account, email, name, at, by} or null
  if (conn && Date.now() - connAt < 60e3) return conn.id ? conn : null;
  const r = (await store.get("system", "dropbox"))?.data;
  conn = r && r.token ? r : process.env.DROPBOX_REFRESH_TOKEN ? { id: "env", env: true, email: "(set in app settings)" } : {}; connAt = Date.now();
  if (r && r.token) conn.id = "db";
  return conn.id ? conn : null;
}
function refreshToken(c) { return c.env ? process.env.DROPBOX_REFRESH_TOKEN : unseal(c.token); }
async function saveConnection(refresh, who, by) {
  const rec = { token: seal(refresh), account: who.account_id, email: who.email, name: who.name?.display_name || "", at: Date.now(), by };
  await store.put("system", "dropbox", rec); conn = null; access = null; return rec;
}
async function forget() { const c = await connection(); if (c && !c.env) { try { await api("/2/auth/token/revoke", null); } catch {} await store.put("system", "dropbox", {}); } conn = null; access = null; }

// ---- OAuth: the administrator's browser goes to Dropbox and comes back with a code ----
function authorizeUrl(redirect, state) {
  const q = new URLSearchParams({ client_id: KEY(), response_type: "code", token_access_type: "offline", redirect_uri: redirect, state });
  return "https://www.dropbox.com/oauth2/authorize?" + q;
}
async function token(params) {
  const r = await fetch(API + "/oauth2/token", { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded", Authorization: "Basic " + Buffer.from(KEY() + ":" + SECRET()).toString("base64") }, body: new URLSearchParams(params).toString() });
  const j = await r.json().catch(() => ({})); if (!r.ok) throw new Error("Dropbox: " + (j.error_description || j.error || r.status)); return j;
}
async function exchange(code, redirect) {
  const t = await token({ grant_type: "authorization_code", code, redirect_uri: redirect });
  if (!t.refresh_token) throw new Error("Dropbox didn't give long-lived access. Try again.");
  const who = await call(t.access_token, API + "/2/users/get_current_account", null);
  return { refresh: t.refresh_token, who };
}
let access = null;
async function accessToken() {
  if (access && access.exp > Date.now() + 60e3) return access.token;
  const c = await connection(); if (!c) throw new Error("Dropbox isn't connected. An administrator can connect it under Administrator › Firm › File storage.");
  const t = await token({ grant_type: "refresh_token", refresh_token: refreshToken(c) });
  access = { token: t.access_token, exp: Date.now() + (t.expires_in || 14400) * 1000 }; return access.token;
}

// ---- calls ----
const argHeader = (o) => JSON.stringify(o).replace(/[\u007f-\uffff]/g, (ch) => "\\u" + ch.charCodeAt(0).toString(16).padStart(4, "0")); // the header must be ASCII
async function call(tok, url, body, extra = {}) {
  const r = await fetch(url, { method: "POST", headers: { Authorization: "Bearer " + tok, ...(body === null ? {} : { "Content-Type": "application/json" }), ...extra }, body: body === null ? undefined : JSON.stringify(body) });
  const text = await r.text(); let j = {}; try { j = JSON.parse(text); } catch {}
  if (!r.ok) { const e = new Error("Dropbox: " + (j.error_summary || text.slice(0, 200) || r.status)); e.status = r.status; e.summary = j.error_summary || ""; throw e; }
  return j;
}
const api = async (path, body) => call(await accessToken(), API + path, body);
const notFound = (e) => e.status === 409 && /not_found/.test(e.summary);

async function upload(path, buf, add = false) {
  const mode = add ? { mode: "add", autorename: true } : { mode: "overwrite" };
  const tok = await accessToken();
  if (buf.length <= 140 * 1048576) {
    const r = await fetch(CONTENT + "/2/files/upload", { method: "POST", headers: { Authorization: "Bearer " + tok, "Content-Type": "application/octet-stream", "Dropbox-API-Arg": argHeader({ path, ...mode, mute: true }) }, body: buf });
    if (!r.ok) throw new Error("Dropbox upload failed: " + (await r.text()).slice(0, 200)); return r.json();
  }
  // big files: an upload session in 100 MB pieces
  const PART = 100 * 1048576; let off = 0;
  const s = await fetch(CONTENT + "/2/files/upload_session/start", { method: "POST", headers: { Authorization: "Bearer " + tok, "Content-Type": "application/octet-stream", "Dropbox-API-Arg": "{}" }, body: buf.subarray(0, PART) }).then((r) => r.json());
  off = PART;
  while (buf.length - off > PART) { await fetch(CONTENT + "/2/files/upload_session/append_v2", { method: "POST", headers: { Authorization: "Bearer " + tok, "Content-Type": "application/octet-stream", "Dropbox-API-Arg": argHeader({ cursor: { session_id: s.session_id, offset: off } }) }, body: buf.subarray(off, off + PART) }); off += PART; }
  const r = await fetch(CONTENT + "/2/files/upload_session/finish", { method: "POST", headers: { Authorization: "Bearer " + tok, "Content-Type": "application/octet-stream", "Dropbox-API-Arg": argHeader({ cursor: { session_id: s.session_id, offset: off }, commit: { path, ...mode, mute: true } }) }, body: buf.subarray(off) });
  if (!r.ok) throw new Error("Dropbox upload failed: " + (await r.text()).slice(0, 200)); return r.json();
}
async function download(path) {
  const r = await fetch(CONTENT + "/2/files/download", { method: "POST", headers: { Authorization: "Bearer " + await accessToken(), "Dropbox-API-Arg": argHeader({ path }) } });
  if (r.status === 409) return null; if (!r.ok) throw new Error("Dropbox download failed: " + r.status);
  return Buffer.from(await r.arrayBuffer());
}
async function listAll(path) {
  const out = []; let j;
  try { j = await api("/2/files/list_folder", { path, recursive: true, limit: 2000 }); } catch (e) { if (notFound(e)) return out; throw e; }
  for (;;) { out.push(...j.entries); if (!j.has_more) break; j = await api("/2/files/list_folder/continue", { cursor: j.cursor }); }
  return out;
}
async function del(path) { try { await api("/2/files/delete_v2", { path }); } catch (e) { if (!notFound(e)) throw e; } }

module.exports = { configured, connection, saveConnection, forget, authorizeUrl, exchange, upload, download, listAll, del, notFound, api, accessToken };
