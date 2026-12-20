// Microsoft Graph (app-only) for Teams & SharePoint sync on Azure.
// Settings: GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET (scripts/setup-teams.sh creates them).
const { HttpError } = require("./auth");
const configured = () => !!(process.env.GRAPH_TENANT_ID && process.env.GRAPH_CLIENT_ID && process.env.GRAPH_CLIENT_SECRET);
let tok = null;
async function token() {
  if (tok && tok.exp > Date.now() + 60000) return tok.v;
  const r = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(process.env.GRAPH_TENANT_ID)}/oauth2/v2.0/token`, {
    method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: process.env.GRAPH_CLIENT_ID, client_secret: process.env.GRAPH_CLIENT_SECRET, grant_type: "client_credentials", scope: "https://graph.microsoft.com/.default" }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new HttpError(502, "Teams sync couldn't sign in to Microsoft 365: " + String(j.error_description || r.status).split("\n")[0].slice(0, 200));
  tok = { v: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000 };
  return tok.v;
}
async function call(path, { method = "GET", body, headers = {}, raw = false } = {}) {
  const url = path.startsWith("https://") ? path : "https://graph.microsoft.com/v1.0" + path;
  const isBuf = Buffer.isBuffer(body);
  const r = await fetch(url, { method, redirect: "follow", headers: { Authorization: "Bearer " + (await token()), ...(body && !isBuf ? { "Content-Type": "application/json" } : {}), ...headers }, body: isBuf ? body : body ? JSON.stringify(body) : undefined });
  if (raw) { if (!r.ok) throw new HttpError(r.status === 404 ? 404 : 502, `Microsoft 365 couldn't return the file (${r.status}).`); return r; }
  const j = r.status === 204 ? {} : await r.json().catch(() => ({}));
  if (!r.ok) {
    const msg = j.error?.message || String(r.status);
    if (r.status === 403 || r.status === 401) throw new HttpError(403, "Microsoft 365 refused access: " + msg + " (check the app registration's permissions and admin consent)");
    if (r.status === 404) throw new HttpError(404, "Not found in Microsoft 365: " + msg);
    if (r.status === 429) throw new HttpError(429, "Microsoft 365 is busy. Try again in a minute.");
    throw new HttpError(502, "Microsoft 365 error: " + msg);
  }
  return j;
}
async function all(path) { const out = []; let u = path; while (u) { const j = await call(u); out.push(...(j.value || [])); u = j["@odata.nextLink"]; } return out; }
// Upload any size of file into a drive folder: simple PUT up to 4 MB, otherwise an upload session in 5 MB chunks.
async function upload(driveId, parentId, name, buf, contentType = "application/octet-stream") {
  const enc = encodeURIComponent; const safe = String(name).replace(/[\\/:*?"<>|#%]/g, "-").slice(0, 200);
  if (buf.length <= 4 * 1024 * 1024) return call(`/drives/${enc(driveId)}/items/${enc(parentId)}:/${enc(safe)}:/content?@microsoft.graph.conflictBehavior=replace`, { method: "PUT", body: buf, headers: { "Content-Type": contentType } });
  const s = await call(`/drives/${enc(driveId)}/items/${enc(parentId)}:/${enc(safe)}:/createUploadSession`, { method: "POST", body: { item: { "@microsoft.graph.conflictBehavior": "replace" } } });
  const CH = 16 * 320 * 1024; let last = null;
  for (let i = 0; i < buf.length; i += CH) {
    const part = buf.subarray(i, Math.min(i + CH, buf.length));
    const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Length": String(part.length), "Content-Range": `bytes ${i}-${i + part.length - 1}/${buf.length}` }, body: part });
    if (!r.ok && r.status !== 202) throw new HttpError(502, `Microsoft 365 upload failed (${r.status}).`);
    last = await r.json().catch(() => ({}));
  }
  return last;
}
// Find a child folder by name, or create it
async function folder(driveId, parentId, name) {
  const enc = encodeURIComponent;
  const kids = await all(`/drives/${enc(driveId)}/items/${enc(parentId)}/children?$select=id,name,folder,webUrl&$top=200`);
  const f = kids.find((k) => k.folder && k.name.toLowerCase() === String(name).toLowerCase()); if (f) return f;
  return call(`/drives/${enc(driveId)}/items/${enc(parentId)}/children`, { method: "POST", body: { name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" } });
}
module.exports = { configured, call, all, upload, folder };
