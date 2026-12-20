// Automatic backups: every 24 hours (and on demand) Power Tax copies all firm data and every stored tax document
// to a separate backup container in Azure Storage, and to a Teams channel chosen in Administrator › Firm › Backups.
//   BACKUP_STORAGE_CONNECTION_STRING  – optional separate storage account for backups (defaults to the main account)
//   BACKUP_CONTAINER                  – container name (default "powertax-backups")
//   BACKUP_RETAIN_DAYS                – Azure copies older than this are deleted (default 30)
//   BACKUP_SCHEDULE                   – NCRONTAB in UTC (default 07:15 every day ≈ 1–2 AM US Central)
const { app } = require("@azure/functions");
const store = require("../lib/store");
const blobs = require("../lib/blobs");
const graph = require("../lib/graph");
const { context, json, wrap, HttpError } = require("../lib/auth");
const COLLS = ["clients", "returns", "preparers", "roles", "settings", "people", "audit"];
const SKIP = /^(ai-jobs|irs-forms)\//;

// separate backup container (in-memory for local tests)
const memB = new Map(); let bc = null;
async function bContainer() {
  if (bc) return bc;
  const { BlobServiceClient } = require("@azure/storage-blob");
  const svc = BlobServiceClient.fromConnectionString(process.env.BACKUP_STORAGE_CONNECTION_STRING || process.env.STORAGE_CONNECTION_STRING);
  bc = svc.getContainerClient(process.env.BACKUP_CONTAINER || "powertax-backups"); await bc.createIfNotExists(); return bc;
}
const mem = () => (process.env.STORE_DRIVER || "cosmos") === "memory";
async function bSave(key, buf, type) { if (mem()) { memB.set(key, { buf, type, at: Date.now() }); return; } const c = await bContainer(); await c.getBlockBlobClient(key).uploadData(buf, { blobHTTPHeaders: { blobContentType: type || "application/octet-stream" } }); }
async function bPrune(days) {
  const cutoff = Date.now() - days * 864e5; let n = 0;
  if (mem()) { for (const [k, v] of memB) if (v.at < cutoff) { memB.delete(k); n++; } return n; }
  const c = await bContainer(); for await (const b of c.listBlobsFlat()) if (b.properties.createdOn && b.properties.createdOn.getTime() < cutoff) { await c.deleteBlob(b.name).catch(() => {}); n++; } return n;
}

async function runBackup(trigger, by) {
  const started = Date.now(); const stamp = new Date().toISOString().replace(/[:.]/g, "-").slice(0, 19); const prefix = `${stamp}/`;
  const status = { status: "running", trigger, by: by || "", startedAt: started };
  await store.put("system", "backup", { ...((await store.get("system", "backup"))?.data || {}), ...status });
  try {
    // 1) firm data
    const data = { app: "Power Tax", version: 1, createdAt: new Date().toISOString(), trigger, collections: {} };
    for (const c of COLLS) data.collections[c] = await store.all(c);
    const dataBuf = Buffer.from(JSON.stringify(data));
    await bSave(prefix + "powertax-data.json", dataBuf, "application/json");
    // 2) tax documents and support stored in Power Tax
    const docs = (await blobs.list()).filter((b) => !SKIP.test(b.key)); let bytes = dataBuf.length; const files = [];
    for (const b of docs) { const f = await blobs.load(b.key); if (!f) continue; await bSave(prefix + "documents/" + b.key, f.buf, f.type); bytes += f.buf.length; files.push({ key: b.key, name: f.name, buf: f.buf, type: f.type }); }
    const manifest = { createdAt: data.createdAt, documents: files.map((f) => ({ key: f.key, name: f.name, bytes: f.buf.length })), counts: Object.fromEntries(Object.entries(data.collections).map(([k, v]) => [k, v.length])) };
    await bSave(prefix + "manifest.json", Buffer.from(JSON.stringify(manifest, null, 1)), "application/json");
    const pruned = await bPrune(Number(process.env.BACKUP_RETAIN_DAYS) || 30);
    // 3) copy to the firm's backup Teams channel
    let teams = { skipped: "No backup Teams channel is chosen (Administrator › Firm › Backups)." };
    const firm = data.collections.settings.find((s) => s.id === "firm") || {};
    const ch = firm.backup || {};
    if (ch.teamId && ch.channelId && graph.configured()) {
      try {
        const ff = await graph.call(`/teams/${encodeURIComponent(ch.teamId)}/channels/${encodeURIComponent(ch.channelId)}/filesFolder`);
        const driveId = ff.parentReference.driveId;
        const top = await graph.folder(driveId, ff.id, "Power Tax Backups");
        const day = await graph.folder(driveId, top.id, stamp);
        await graph.upload(driveId, day.id, "powertax-data.json", dataBuf, "application/json");
        await graph.upload(driveId, day.id, "manifest.json", Buffer.from(JSON.stringify(manifest, null, 1)), "application/json");
        if (files.length) { const dd = await graph.folder(driveId, day.id, "documents");
          for (const f of files) await graph.upload(driveId, dd.id, `${f.key.replace(/\//g, "_")}_${f.name}`, f.buf, f.type); }
        teams = { ok: true, channel: `${ch.teamName || ""} › ${ch.channelName || ""}`, webUrl: day.webUrl || top.webUrl || "" };
      } catch (e) { teams = { error: e.message || String(e) }; }
    } else if (ch.channelId && !graph.configured()) teams = { error: "Teams sync isn't set up on this server (run scripts/setup-teams.sh)." };
    const done = { status: teams.error ? "partial" : "ok", trigger, by: by || "", startedAt: started, finishedAt: Date.now(), name: stamp, documents: files.length, bytes, pruned, teams, last: started };
    await store.put("system", "backup", done); return done;
  } catch (e) {
    const err = { status: "error", trigger, by: by || "", startedAt: started, finishedAt: Date.now(), error: e.message || String(e) };
    await store.put("system", "backup", err); throw e;
  }
}

app.timer("backupDaily", { schedule: process.env.BACKUP_SCHEDULE || "0 15 7 * * *", runOnStartup: false, handler: async (t, ctx) => {
  try { const r = await runBackup("daily"); ctx.log?.(`backup ${r.name}: ${r.documents} documents, ${Math.round(r.bytes / 1024)} KB`); } catch (e) { ctx.error?.(e); }
} });

// GET /api/backup → status of the last backup; POST /api/backup → back up now (firm settings permission)
app.http("backup", { methods: ["GET", "POST"], authLevel: "anonymous", route: "backup", handler: wrap(async (req) => {
  const c = await context(req);
  if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can manage backups.");
  if (req.method === "POST") { const r = await runBackup("manual", c.me?.name || c.email); return json(200, r); }
  const s = (await store.get("system", "backup"))?.data || null;
  if (s && s.status === "running" && Date.now() - s.startedAt > 35 * 60000) s.status = "error", s.error = "The last backup didn't finish.";
  return json(200, { last: s, schedule: process.env.BACKUP_SCHEDULE || "0 15 7 * * *", retainDays: Number(process.env.BACKUP_RETAIN_DAYS) || 30, separateAccount: !!process.env.BACKUP_STORAGE_CONNECTION_STRING });
}) });
module.exports = { runBackup, _memB: memB };
