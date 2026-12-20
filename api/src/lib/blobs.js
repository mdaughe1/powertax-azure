// Uploaded client documents: Azure Blob Storage (production) or in-memory (local tests).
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
async function save(key, buf, type, name) {
  if (DRIVER === "memory") { mem.set(key, { buf, type, name }); return; }
  const c = await container();
  await c.getBlockBlobClient(key).uploadData(buf, { blobHTTPHeaders: { blobContentType: type || "application/octet-stream" }, metadata: { filename: encodeURIComponent(name || "file") } });
}
async function load(key) {
  if (DRIVER === "memory") return mem.get(key) || null;
  const c = await container(); const b = c.getBlockBlobClient(key);
  try { const buf = await b.downloadToBuffer(); const p = await b.getProperties(); return { buf, type: p.contentType, name: decodeURIComponent(p.metadata?.filename || "file") }; }
  catch (e) { if (e.statusCode === 404) return null; throw e; }
}
async function remove(key) { if (DRIVER === "memory") { mem.delete(key); return; } const c = await container(); await c.getBlockBlobClient(key).deleteIfExists(); }
async function list() {
  if (DRIVER === "memory") return [...mem.entries()].map(([key, v]) => ({ key, size: v.buf.length, type: v.type, name: v.name }));
  const c = await container(); const out = [];
  for await (const b of c.listBlobsFlat({ includeMetadata: true })) out.push({ key: b.name, size: b.properties.contentLength, type: b.properties.contentType, name: decodeURIComponent(b.metadata?.filename || b.name.split("/").pop()) });
  return out;
}
module.exports = { save, load, remove, list };
