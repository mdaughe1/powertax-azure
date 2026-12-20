// Who is calling, and what may they do. Identity comes from Azure Static Web Apps (x-ms-client-principal).
const store = require("./store");
const { DEFAULT_ROLES, LEGACY, PII_KEYS } = require("./perms");

function principalOf(req) {
  const h = req.headers.get("x-ms-client-principal");
  if (h) { try { const p = JSON.parse(Buffer.from(h, "base64").toString("utf8")); if (p && p.userId) return p; } catch {} }
  if (process.env.DEV_AUTH === "1") { const d = req.headers.get("x-dev-user"); if (d) { const [userId, email, roles] = d.split("|"); return { userId, userDetails: email, userRoles: ["anonymous", "authenticated", ...(roles ? roles.split(",") : [])], identityProvider: "dev" }; } }
  return null;
}
class HttpError extends Error { constructor(status, message) { super(message); this.status = status; } }

async function context(req) {
  const principal = principalOf(req);
  if (!principal) throw new HttpError(401, "Sign in with your Microsoft account to use Power Tax.");
  const [users, roleDocs, clients, returns] = await Promise.all([store.all("preparers"), store.all("roles"), store.all("clients"), store.all("returns")]);
  const roles = roleDocs.length ? Object.fromEntries(roleDocs.map((r) => [r.id, r])) : DEFAULT_ROLES;
  const email = String(principal.userDetails || "").toLowerCase();
  let me = users.find((u) => u.userId === principal.userId) || null;
  // Owners: emails listed in the OWNER_EMAILS setting (deploy.sh sets it to OWNER_EMAIL), or people invited with the Static Web Apps "admin" role. Any other Microsoft account
  // gets nothing until an administrator adds them as a user with their sign-in email.
  const owner = (principal.userRoles || []).includes("admin") || (!!email && String(process.env.OWNER_EMAILS || "").toLowerCase().split(/[,;\s]+/).includes(email)) || (process.env.ALLOW_FIRST_USER_SETUP === "1" && users.length === 0);
  const role = me ? roles[me.roleId] || roles[LEGACY[me.role]] || roles.preparer : null;
  const active = !!me && me.active !== false;
  const full = owner || (active && role?.id === "administrator");
  const can = (p) => full || (active && !!role?.perms?.[p]);
  const assigned = (cid) => !!me && returns.some((r) => r.clientId === cid && (r.preparerId === me.id || r.reviewerId === me.id));
  const canSeeClient = (c) => { if (!c) return false; if (full) return true; if (!active) return false; if (assigned(c.id) || (me.clientIds || []).includes(c.id)) return true; if (c.restricted) return can("clients.restricted") && can("files.viewAll"); return can("files.viewAll"); };
  const clientById = Object.fromEntries(clients.map((c) => [c.id, c]));
  const canSeeReturn = (r) => { if (!r) return false; if (full) return true; if (!active) return false; return r.preparerId === me.id || r.reviewerId === me.id || canSeeClient(clientById[r.clientId]); };
  return { principal, email, me, role, owner, full, active, can, canSeeClient, canSeeReturn, users, roles, clients, returns, clientById };
}
const mask = (v) => { const s = String(v ?? ""); return s ? "•••" + s.replace(/\W/g, "").slice(-4) : s; };
const isMasked = (v) => typeof v === "string" && v.startsWith("•••");
function maskReturn(r) { const d = { ...(r.data || {}) }; PII_KEYS.forEach((k) => { if (d[k]) d[k] = mask(d[k]); }); if (Array.isArray(d.owners)) d.owners = d.owners.map((o) => ({ ...o, tin: o.tin ? mask(o.tin) : o.tin })); if (d.dep_list) d.dep_list = String(d.dep_list).replace(/\d{3}-?\d{2}-?(\d{4})/g, "•••$1"); return { ...r, data: d }; }
function maskClient(c) { return { ...c, tin: c.tin ? mask(c.tin) : c.tin }; }
// Keep stored values when the browser sends back a masked placeholder.
function restoreReturnPII(next, old) {
  const d = next.data || {}, o = old?.data || {};
  PII_KEYS.forEach((k) => { if (isMasked(d[k])) d[k] = o[k]; });
  if (Array.isArray(d.owners)) d.owners = d.owners.map((ow, i) => (isMasked(ow.tin) ? { ...ow, tin: o.owners?.[i]?.tin } : ow));
  if (typeof d.dep_list === "string" && d.dep_list.includes("•••") && o.dep_list) d.dep_list = o.dep_list;
  next.data = d; return next;
}
function json(status, body) { return { status, jsonBody: body, headers: { "Cache-Control": "no-store" } }; }
function wrap(fn) { return async (req, ctx) => { try { return await fn(req, ctx); } catch (e) { if (e instanceof HttpError) return json(e.status, { error: e.message }); ctx.error?.(e); return json(500, { error: "Server error: " + (e.message || e) }); } }; }
module.exports = { principalOf, context, HttpError, mask, isMasked, maskReturn, maskClient, restoreReturnPII, json, wrap };
