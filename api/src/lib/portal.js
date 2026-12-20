// Power Firm portal connection (same contract as the Power Firm client apps):
//   POST {PORTAL_URL}/api/apps/token    {token}     -> {email, name, role, account:{code,name}, app}   one-time sign-in from the portal
//   POST {PORTAL_URL}/api/apps/check    {email}     -> {memberships:[{email,name,role,account:{code,name}}]}  is this person still allowed?
//   POST {PORTAL_URL}/api/apps/credits  {account}   -> {ok, reason}                                       prepaid credits left for AI?
//   POST {PORTAL_URL}/api/usage/ingest  {account, source, ...}                                            usage the portal bills
// Every call carries the site's key in x-app-key.  Settings:
//   PORTAL_URL      the Power Firm portal address
//   PORTAL_KEY      this site's key from the portal
//   PORTAL_ACCOUNT  the client account this site serves (its portal account code); people from other accounts are refused
//   PORTAL_APP      the app name used for the portal's "open app" link (default "tax")
//   SESSION_SECRET  signs the sign-in cookie for people who come from the portal
const crypto = require("crypto");
const URL_ = () => String(process.env.PORTAL_URL || "").replace(/\/+$/, "");
const KEY = () => process.env.PORTAL_KEY || "";
const ACCOUNT = () => String(process.env.PORTAL_ACCOUNT || "").trim();
const enabled = () => !!(URL_() && KEY());
const signinUrl = () => (URL_() ? `${URL_()}/go/${encodeURIComponent(process.env.PORTAL_APP || "tax")}` : "");

class PortalError extends Error { constructor(status, message, network) { super(message); this.status = status; this.network = !!network; } }
async function call(path, body) {
  if (!enabled()) throw new PortalError(503, "This site isn't connected to Power Firm.");
  let r;
  try { r = await fetch(URL_() + path, { method: "POST", headers: { "Content-Type": "application/json", "x-app-key": KEY() }, body: JSON.stringify(body || {}), signal: AbortSignal.timeout(20000) }); }
  catch { throw new PortalError(503, "Can't reach Power Firm right now. Please try again in a minute.", true); }
  const b = await r.json().catch(() => ({}));
  if (!r.ok) throw new PortalError(r.status === 401 || r.status === 403 ? r.status : 502, b.error || b.message || `Power Firm answered ${r.status}.`);
  return b;
}

// ---- the signed sign-in cookie for people who arrive from the portal ----
const COOKIE = "pt_pf";
const secret = () => process.env.SESSION_SECRET || crypto.createHash("sha256").update("powertax-session|" + KEY()).digest("hex");
const b64 = (s) => Buffer.from(s).toString("base64url");
function sign(data, hours = 12) { const body = b64(JSON.stringify({ ...data, exp: Date.now() + hours * 3600e3 })); return body + "." + crypto.createHmac("sha256", secret()).update(body).digest("base64url"); }
function verify(v) {
  const [body, sig] = String(v || "").split("."); if (!body || !sig) return null;
  const want = crypto.createHmac("sha256", secret()).update(body).digest("base64url");
  if (want.length !== sig.length || !crypto.timingSafeEqual(Buffer.from(want), Buffer.from(sig))) return null;
  try { const d = JSON.parse(Buffer.from(body, "base64url").toString("utf8")); return d.exp > Date.now() ? d : null; } catch { return null; }
}
function cookieOf(req) { const m = new RegExp(`(?:^|;\\s*)${COOKIE}=([^;]+)`).exec(req.headers.get("cookie") || ""); return m ? verify(decodeURIComponent(m[1])) : null; }
const setCookie = (v, maxAge = 12 * 3600) => `${COOKIE}=${encodeURIComponent(v)}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=${maxAge}`;
const clearCookie = () => `${COOKIE}=; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=0`;

// ---- is this person (any sign-in) a member of this site's account, and with what role? ----
const cache = new Map();
async function membership(email) {
  email = String(email || "").toLowerCase(); if (!email) return null;
  const hit = cache.get(email);
  if (hit && Date.now() - hit.at < 60000) return hit.m;
  try {
    const r = await call("/api/apps/check", { email });
    const m = (r.memberships || []).find((x) => x.account && (!ACCOUNT() || x.account.code === ACCOUNT())) || null;
    cache.set(email, { at: Date.now(), m }); return m;
  } catch (e) {
    if (e.network && hit && Date.now() - hit.at < 15 * 60000) return hit.m; // portal briefly down: keep the last answer up to 15 minutes
    throw e;
  }
}
// Power Firm role -> Power Tax role
const roleFor = (portalRole) => (portalRole === "admin" ? "administrator" : portalRole === "customer" ? "readonly" : "preparer");
module.exports = { enabled, call, signinUrl, ACCOUNT, membership, roleFor, sign, verify, cookieOf, setCookie, clearCookie, PortalError };
