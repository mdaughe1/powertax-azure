const { app } = require("@azure/functions");
const blobs = require("../lib/blobs");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const ID = /^[A-Za-z0-9_-]{1,80}$/;
const MAX = 15 * 1024 * 1024;

// POST /api/files  { returnId, name, type, data(base64) }  ->  { id, url }
app.http("filesUpload", { methods: ["POST"], authLevel: "anonymous", route: "files", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c); const b = await req.json().catch(() => ({}));
  const ret = c.returns.find((r) => r.id === b.returnId);
  if (!ret || !c.canSeeReturn(ret)) throw new HttpError(403, "This return isn't shared with you.");
  if (!c.can("returns.edit")) throw new HttpError(403, "Your role can't add documents.");
  const buf = Buffer.from(String(b.data || ""), "base64"); if (!buf.length) throw new HttpError(400, "Empty file.");
  if (buf.length > MAX) throw new HttpError(413, "Files are limited to 15 MB.");
  const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  const cl = c.clients?.find?.((x) => x.id === ret.clientId);
  await blobs.save(`${ret.id}/${id}`, buf, b.type, b.name, `${cl?.name || ret.clientName || "Client " + ret.clientId}/${ret.year || ""} ${ret.form || ""}`.trim());
  return json(200, { id, url: `/api/files/${ret.id}/${id}`, sizeBytes: buf.length, contentType: b.type });
}) });

// GET / DELETE /api/files/{returnId}/{id}
app.http("filesItem", { methods: ["GET", "DELETE"], authLevel: "anonymous", route: "files/{returnId}/{id}", handler: wrap(async (req) => {
  const { returnId, id } = req.params; if (!ID.test(returnId) || !ID.test(id)) throw new HttpError(404, "Not found.");
  const c = await context(req); needTerms(c); const ret = c.returns.find((r) => r.id === returnId);
  if (!ret || !c.canSeeReturn(ret)) throw new HttpError(403, "This return isn't shared with you.");
  if (req.method === "DELETE") { if (!c.can("returns.edit")) throw new HttpError(403, "Your role can't remove documents."); await blobs.remove(`${returnId}/${id}`); return json(200, { deleted: true }); }
  const f = await blobs.load(`${returnId}/${id}`); if (!f) throw new HttpError(404, "File not found.");
  return { status: 200, body: f.buf, headers: { "Content-Type": f.type || "application/octet-stream", "Content-Disposition": `inline; filename="${encodeURIComponent(f.name)}"`, "Cache-Control": "private, no-store", "X-Content-Type-Options": "nosniff" } };
}) });
