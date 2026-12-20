// Usage that Power Firm bills to the client account: Claude tokens (reported after every AI call) and data / file storage
// (reported every 6 hours for the day). Anything that can't be reported right away is kept and sent with the next report.
const crypto = require("crypto");
const store = require("./store");
const portal = require("./portal");
const today = () => new Date().toISOString().slice(0, 10);

// Tokens by model; with server-side fallbacks usage.iterations lists every attempt, which is what's billed.
function parts(msg) {
  const u = msg?.usage || {}; const its = Array.isArray(u.iterations) && u.iterations.length ? u.iterations : [u];
  const by = new Map();
  its.forEach((x, i) => {
    const model = x.model || (i === its.length - 1 ? msg.model : "") || msg.model || process.env.ANTHROPIC_MODEL || "claude-opus-5-5";
    const p = by.get(model) || { model, inputTokens: 0, outputTokens: 0, cacheWriteTokens: 0, cacheReadTokens: 0 };
    p.inputTokens += Number(x.input_tokens) || 0; p.outputTokens += Number(x.output_tokens) || 0;
    p.cacheWriteTokens += Number(x.cache_creation_input_tokens) || 0; p.cacheReadTokens += Number(x.cache_read_input_tokens) || 0;
    by.set(model, p);
  });
  return [...by.values()].filter((p) => p.inputTokens + p.outputTokens + p.cacheWriteTokens + p.cacheReadTokens > 0);
}
async function send(rec) {
  try {
    try { await portal.call("/api/usage/ingest", rec.body); }
    catch (e) { if (rec.body.source !== "claude" || !/Unknown model/i.test(e.message) || rec.body.model === (process.env.ANTHROPIC_MODEL || "claude-opus-5-5")) throw e;
      await portal.call("/api/usage/ingest", { ...rec.body, model: process.env.ANTHROPIC_MODEL || "claude-opus-5-5" }); } // a model without a rate yet: bill at the site's model
    await store.put("usage", rec.id, { ...rec, reported: true, reportedAt: Date.now(), error: "" }); return true;
  } catch (e) { await store.put("usage", rec.id, { ...rec, reported: false, error: String(e.message).slice(0, 300) }); return false; }
}
async function recordAi(msg, who) {
  const acct = portal.ACCOUNT(); const out = [];
  for (const p of parts(msg)) {
    const ref = `ai:${msg.id || crypto.randomUUID()}:${p.model}`.slice(0, 150);
    const rec = { id: ref.replace(/[^A-Za-z0-9_.:-]/g, "_"), at: Date.now(), who: who || "", body: { account: acct, source: "claude", ...p, day: today(), ref } };
    if (!portal.enabled() || !acct) { await store.put("usage", rec.id, { ...rec, reported: false, error: "not connected to Power Firm" }); continue; }
    out.push(await send(rec));
  }
  return out;
}
// Before AI work: does the account still have prepaid credits?
async function requireCredits() {
  if (!portal.enabled() || !portal.ACCOUNT()) return;
  const r = await portal.call("/api/apps/credits", { account: portal.ACCOUNT() });
  if (!r.ok) { const e = new Error(r.reason || "Your organization has no prepaid credits left for AI. Add credits in Power Firm."); e.status = 402; throw e; }
}
// Storage: data = every record the site keeps (JSON size); files = stored documents (not the shared IRS form cache or AI job scratch)
async function measure() {
  const blobs = require("./blobs");
  let data = 0; for (const coll of ["clients", "returns", "preparers", "roles", "settings", "audit", "people"]) for (const r of await store.list(coll, 0)) if (!r.deleted) data += JSON.stringify(r.data || {}).length + 200;
  let files = 0; for (const b of await blobs.list()) if (b.where !== "dropbox" && !/^(ai-jobs|irs-forms)\//.test(b.key)) files += Number(b.size) || 0; // files kept in the firm's own Dropbox aren't charged
  return { dataBytes: data, fileBytes: files };
}
const gb = (bytes) => Math.round((bytes / 1073741824) * 1e6) / 1e6;
async function reportStorage() {
  const acct = portal.ACCOUNT(); if (!portal.enabled() || !acct) return { skipped: "not connected to Power Firm" };
  const day = today(); const m = await measure(); const out = { day, ...m, sent: 0, failed: 0 };
  for (const [source, bytes, ref] of [["data-storage", m.dataBytes, `storage:tax:${acct}:${day}`], ["file-storage", m.fileBytes, `files:tax:${acct}:${day}`]]) {
    const ok = await send({ id: ref.replace(/[^A-Za-z0-9_.:-]/g, "_"), at: Date.now(), body: { account: acct, source, gb: gb(bytes), day, ref } }); ok ? out.sent++ : out.failed++;
  }
  // retry AI usage that couldn't be reported earlier
  for (const r of (await store.all("usage")).filter((x) => !x.reported && x.body?.source === "claude").slice(0, 500)) { if (!r.body.account) r.body.account = acct; await send(r); }
  return out;
}
module.exports = { parts, recordAi, requireCredits, measure, reportStorage };
