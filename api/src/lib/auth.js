// Who is calling, and what may they do. Identity comes from Azure Static Web Apps (x-ms-client-principal).
const store = require("./store");
const { DEFAULT_ROLES, LEGACY, PII_KEYS } = require("./perms");
const portal = require("./portal");
const { TERMS_VERSION } = require("./terms");

function principalOf(req) {
  const h = req.headers.get("x-ms-client-principal");
  if (h) { try { const p = JSON.parse(Buffer.from(h, "base64").toString("utf8")); if (p && p.userId) return p; } catch {} }
  // signed in from the Power Firm portal (cookie set by /api/portal/signin)
  if (portal.enabled()) { const s = portal.cookieOf(req); if (s && s.email) return { userId: "pf:" + s.email, userDetails: s.email, userRoles: ["anonymous", "authenticated"], identityProvider: "powerfirm", claims: [{ typ: "name", val: s.name || s.email }], portal: s }; }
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
  // Sites connected to Power Firm: people and administrators are managed in Power Firm (People). Whoever signs in
  // (Microsoft 365 or Power Firm) must be a member of this site's client account; their Power Tax user is created or updated to match.
  if (portal.enabled()) {
    const ownerByEmail = !!email && String(process.env.OWNER_EMAILS || "").toLowerCase().split(/[,;\s]+/).includes(email);
    let m = null;
    try { m = await portal.membership(email); } catch (e) { if (!ownerByEmail) throw new HttpError(e.status === 401 || e.status === 403 ? 503 : e.status || 503, e.status === 401 || e.status === 403 ? "This Power Tax site's Power Firm key was refused. Ask the firm to reconnect the site." : e.message); }
    if (!m && !ownerByEmail) throw new HttpError(403, `You don't have access to Power Tax for this organization. Ask your administrator to add you in Power Firm (People).`);
    if (m) {
      const want = portal.roleFor(m.role); const nm = m.name || (principal.claims || []).find((x) => x.typ === "name")?.val || email;
      let rec = users.find((u) => u.userId === principal.userId) || users.find((u) => String(u.email || "").toLowerCase() === email && (!u.userId || String(u.userId).startsWith("pf:") || u.portalManaged));
      const now = Date.now();
      if (!rec) { rec = { id: "u" + now.toString(36) + Math.random().toString(36).slice(2, 6), name: nm, email, userId: principal.userId, roleId: want, active: true, portalManaged: true, portalRole: m.role, createdAt: now };
        await store.put("preparers", rec.id, rec); users.push(rec); }
      else {
        const next = { ...rec, userId: rec.userId || principal.userId, active: true, portalManaged: true, portalRole: m.role };
        // administrators are whoever Power Firm says; others keep the Power Tax role an administrator gave them (customers are always read-only)
        if (m.role === "admin") next.roleId = "administrator"; else if (m.role === "customer") next.roleId = "readonly"; else if (rec.roleId === "administrator" || rec.roleId === "readonly" || !rec.roleId) next.roleId = want;
        if (JSON.stringify(next) !== JSON.stringify(rec)) { await store.put("preparers", rec.id, next); Object.assign(rec, next); }
      }
    }
  }
  let me = users.find((u) => u.userId === principal.userId) || (portal.enabled() ? users.find((u) => u.portalManaged && String(u.email || "").toLowerCase() === email) : null) || null;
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
  const person = (await store.get("people", principal.userId))?.data || null;
  const termsOk = person?.terms?.version === TERMS_VERSION;
  return { principal, email, me, role, owner, full, active, can, canSeeClient, canSeeReturn, users, roles, clients, returns, clientById, person, termsOk };
}
const mask = (v) => { const s = String(v ?? ""); return s ? "•••" + s.replace(/\W/g, "").slice(-4) : s; };
const isMasked = (v) => typeof v === "string" && v.startsWith("•••");
function maskReturn(r) { const d = { ...(r.data || {}) }; PII_KEYS.forEach((k) => { if (d[k]) d[k] = mask(d[k]); }); if (Array.isArray(d.owners)) d.owners = d.owners.map((o) => ({ ...o, tin: o.tin ? mask(o.tin) : o.tin })); if (d.dep_list) d.dep_list = String(d.dep_list).replace(/\d{3}-?\d{2}-?(\d{4})/g, "•••$1"); if (Array.isArray(d.dependents)) d.dependents = d.dependents.map((x) => ({ ...x, ssn: x.ssn ? mask(x.ssn) : x.ssn })); ["eic_c1_ssn", "eic_c2_ssn", "eic_c3_ssn"].forEach((k) => { if (d[k]) d[k] = mask(d[k]); }); return { ...r, data: d }; }
function maskClient(c) { return { ...c, tin: c.tin ? mask(c.tin) : c.tin }; }
// Keep stored values when the browser sends back a masked placeholder.
function restoreReturnPII(next, old) {
  const d = next.data || {}, o = old?.data || {};
  PII_KEYS.forEach((k) => { if (isMasked(d[k])) d[k] = o[k]; });
  if (Array.isArray(d.owners)) d.owners = d.owners.map((ow, i) => (isMasked(ow.tin) ? { ...ow, tin: o.owners?.[i]?.tin } : ow));
  if (typeof d.dep_list === "string" && d.dep_list.includes("•••") && o.dep_list) d.dep_list = o.dep_list;
  if (Array.isArray(d.dependents)) d.dependents = d.dependents.map((x, i) => { if (!isMasked(x.ssn)) return x; const prev = (o.dependents || []).find((p) => p.first === x.first && p.last === x.last && p.dob === x.dob) || o.dependents?.[i]; return { ...x, ssn: prev?.ssn }; });
  ["eic_c1_ssn", "eic_c2_ssn", "eic_c3_ssn"].forEach((k) => { if (isMasked(d[k])) d[k] = o[k]; });
  next.data = d; return next;
}
function needTerms(c) { if (!c.termsOk) throw new HttpError(403, "Accept the Power Tax Terms of Service first (sign in again to see them)."); }
function json(status, body) { return { status, jsonBody: body, headers: { "Cache-Control": "no-store" } }; }
function wrap(fn) { return async (req, ctx) => { try { return await fn(req, ctx); } catch (e) { if (e instanceof HttpError) return json(e.status, { error: e.message }); if (e && Number.isInteger(e.status) && e.status >= 400 && e.status < 600) return json(e.status, { error: e.message }); ctx.error?.(e); return json(500, { error: "Server error: " + (e.message || e) }); } }; }
module.exports = { needTerms, principalOf, context, HttpError, mask, isMasked, maskReturn, maskClient, restoreReturnPII, json, wrap };
