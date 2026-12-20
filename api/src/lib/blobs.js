// Uploaded client documents: Azure Blob Storage (production) or in-memory (local tests) —
// or, when an administrator chooses it (Administrator › Firm › File storage), the firm's own Dropbox.
// Internal working files (ai-jobs/, irs-forms/) always stay in Azure. Files saved before a switch stay where they were and keep opening.
const DRIVER = process.env.STORE_DRIVER || "cosmos";
const mem = new Map();
let cc = null;
async function container() {
  if (cc) return cc;
  const { BlobServiceClient } = require("@azure/storage-blob");
  const svc = BlobServiceClient.fromConnectionString(process.env.STORAGE_CONNECTION_STRING);
  cc = svc.getContainerClient(process.env.STORAGE_CONTAINER || "documents");
  await cc.createIfNotExists();
  return cc;
}
async function azSave(key, buf, type, name) {
  if (DRIVER === "memory") { mem.set(key, { buf, type, name }); return; }
  const c = await container();
  await c.getBlockBlobClient(key).uploadData(buf, { blobHTTPHeaders: { blobContentType: type || "application/octet-stream" }, metadata: { filename: encodeURIComponent(name || "file") } });
}
async function azLoad(key) {
  if (DRIVER === "memory") return mem.get(key) || null;
  const c = await container(); const b = c.getBlockBlobClient(key);
  try { const buf = await b.downloadToBuffer(); const p = await b.getProperties(); return { buf, type: p.contentType, name: decodeURIComponent(p.metadata?.filename || "file") }; }
  catch (e) { if (e.statusCode === 404) return null; throw e; }
}
async function azRemove(key) { if (DRIVER === "memory") { mem.delete(key); return; } const c = await container(); await c.getBlockBlobClient(key).deleteIfExists(); }
async function azList() {
  if (DRIVER === "memory") return [...mem.entries()].map(([key, v]) => ({ key, size: v.buf.length, type: v.type, name: v.name }));
  const c = await container(); const out = [];
  for await (const b of c.listBlobsFlat({ includeMetadata: true })) out.push({ key: b.name, size: b.properties.contentLength, type: b.properties.contentType, name: decodeURIComponent(b.metadata?.filename || b.name.split("/").pop()) });
  return out;
}

// ---- which store new documents go to ----
const store = require("./store");
const dropbox = require("./dropbox");
const INTERNAL = /^(ai-jobs|irs-forms)\//;
let prov = null, provAt = 0;
async function provider() { // {provider:"azure"|"dropbox", root}
  if (!prov || Date.now() - provAt > 60e3) { prov = (await store.get("system", "storage"))?.data || {}; provAt = Date.now(); }
  return { provider: prov.provider || "azure", root: prov.root || "/Power Tax", at: prov.at || 0 };
}
function setProvider(p) { prov = p; provAt = Date.now(); }
const mapId = (key) => key.replace(/\//g, "~");
const safe = (s) => String(s || "").replace(/[\\/:*?"<>|\u0000-\u001f]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+/, "").slice(0, 120);
const TYPES = { pdf: "application/pdf", png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", heic: "image/heic", txt: "text/plain", csv: "text/csv", json: "application/json",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xls: "application/vnd.ms-excel", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", doc: "application/msword", zip: "application/zip" };

// folder: a readable place for the file in the firm's storage, e.g. "Smith, John/2025 1040"
async function save(key, buf, type, name, folder) {
  const p = INTERNAL.test(key) ? { provider: "azure" } : await provider();
  if (p.provider !== "dropbox") return azSave(key, buf, type, name);
  const old = (await store.get("dropboxmap", mapId(key)))?.data;
  if (old?.path) await dropbox.del(old.path).catch(() => {});
  const parts = String(folder || "Unfiled").split("/").map(safe).filter(Boolean);
  const path = [p.root.replace(/\/+$/, ""), ...parts, safe(name) || "file"].join("/");
  const meta = await dropbox.upload(path, buf, true);
  await store.put("dropboxmap", mapId(key), { key, path: meta.path_display || path, id: meta.id, name: name || "file", type: type || "", size: buf.length, at: Date.now() });
}
async function load(key) {
  const m = INTERNAL.test(key) ? null : (await store.get("dropboxmap", mapId(key)))?.data;
  if (!m) return azLoad(key);
  const buf = await dropbox.download(m.id || m.path).catch((e) => { if (m.id) return dropbox.download(m.path); throw e; }); // by id, so it still opens after someone moves or renames it in Dropbox
  if (!buf) return null;
  const ext = (m.name.split(".").pop() || "").toLowerCase();
  return { buf, type: m.type || TYPES[ext] || "application/octet-stream", name: m.name };
}
async function remove(key) {
  const rec = INTERNAL.test(key) ? null : await store.get("dropboxmap", mapId(key));
  if (rec?.data?.path) { await dropbox.del(rec.data.id || rec.data.path); await store.del("dropboxmap", mapId(key)); }
  await azRemove(key);
}
// every document, wherever it is: [{key, size, type, name, where}]
async function list() {
  const out = (await azList()).map((b) => ({ ...b, where: "azure" }));
  for (const m of await store.all("dropboxmap")) if (m.key) out.push({ key: m.key, size: m.size, type: m.type, name: m.name, where: "dropbox" });
  return out;
}
// copy documents already in Azure into Dropbox (a batch at a time); folderOf(key) names the readable folder
async function moveToDropbox(folderOf, ms = 200e3) {
  const t0 = Date.now(); let moved = 0, left = 0, failed = [];
  for (const b of await azList()) {
    if (INTERNAL.test(b.key)) continue;
    if (Date.now() - t0 > ms) { left++; continue; }
    try { const f = await azLoad(b.key); if (!f) continue; await save(b.key, f.buf, f.type, f.name, await folderOf(b.key)); await azRemove(b.key); moved++; }
    catch (e) { failed.push(`${b.name}: ${e.message}`); }
  }
  return { moved, left, failed: failed.slice(0, 20) };
}
module.exports = { save, load, remove, list, provider, setProvider, moveToDropbox };
