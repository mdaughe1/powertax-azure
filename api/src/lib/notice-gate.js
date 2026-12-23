"use strict";
// Staff sign the firm's monitoring notice in Power Monitor before they use a Power app (shared by the Power apps; no dependencies, Node 18+).
// needs(email, returnTo) -> the address of the signing page, or null when the person may go on.
// Uses the same settings as the activity relay: ACTIVITY_INGEST_URL (Power Monitor's address) and ACTIVITY_INGEST_KEY. Unset: no check.
// Power Monitor decides who has to sign (the firm's email domains; never clients). A signature is remembered for 10 minutes; "not signed" is
// always asked again, so people get in the moment they sign. If Power Monitor can't be reached, the last answer counts, and someone
// never checked before is let in: an outage there must not stop the firm's work.
function createGate(opts = {}) {
  const base = String(opts.url ?? process.env.ACTIVITY_INGEST_URL ?? "").trim().replace(/\/+$/, "");
  const key = String(opts.key ?? process.env.ACTIVITY_INGEST_KEY ?? "").trim();
  const enabled = !!(base && key), okMs = opts.okMs ?? 600000, timeoutMs = opts.timeoutMs ?? 4000, now = opts.now || Date.now;
  const doFetch = opts.fetch || ((...a) => fetch(...a)), log = opts.log || console;
  const seen = new Map(); // email -> { ok, at }
  async function needs(email, returnTo = "") {
    email = String(email || "").trim().toLowerCase();
    if (!enabled || !email) return null;
    const last = seen.get(email);
    let ok = last?.ok && now() - last.at < okMs;
    if (!ok) {
      try {
        const r = await doFetch(`${base}/api/notice/check?upn=${encodeURIComponent(email)}`, { headers: { "X-Activity-Key": key }, signal: AbortSignal.timeout(timeoutMs) });
        if (!r.ok) throw new Error("HTTP " + r.status);
        ok = (await r.json()).ok === true;
        if (seen.size > 5000) seen.clear();
        seen.set(email, { ok, at: now() });
      } catch (e) { log.error("Couldn't check the monitoring notice with Power Monitor:", e.message); ok = last ? last.ok : true; }
    }
    return ok ? null : `${base}/notice?return=${encodeURIComponent(returnTo)}`;
  }
  // For a page request: true if the person was sent to the signing page
  async function redirect(req, res, email) {
    const to = await needs(email, `https://${String(req.headers["x-forwarded-host"] || req.headers.host || "").split(",")[0].trim()}${req.url}`);
    if (!to) return false;
    res.writeHead(302, { Location: to, "Cache-Control": "no-store" }); res.end();
    return true;
  }
  return { enabled, needs, redirect };
}
module.exports = { createGate };
