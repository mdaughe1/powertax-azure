const { app } = require("@azure/functions");
const store = require("../lib/store");
const { context, json, wrap, HttpError, maskReturn, maskClient, restoreReturnPII } = require("../lib/auth");
const { TERMS_VERSION } = require("../lib/terms");
const { FINAL, DEFAULT_ROLES } = require("../lib/perms");

const COLLS = new Set(["clients", "returns", "preparers", "roles", "settings", "audit", "people"]);
const ID = /^[A-Za-z0-9_.:@+~-]{1,200}$/;
const deny = (msg) => { throw new HttpError(403, msg); };

// GET /api/data/{coll}?since=<ms> — records changed since the given time (including deletions), filtered to what the caller may see.
app.http("dataList", { methods: ["GET"], authLevel: "anonymous", route: "data/{coll}", handler: wrap(async (req) => {
  const coll = req.params.coll; if (!COLLS.has(coll)) throw new HttpError(404, "Unknown collection.");
  const c = await context(req); const since = Number(req.query.get("since") || 0) || 0;
  if (!c.termsOk && (coll === "clients" || coll === "returns" || coll === "audit")) return json(200, { docs: [], now: Date.now(), termsRequired: true }); // no client data before the terms are accepted
  const now = Date.now();
  let recs = await store.list(coll, since);
  const out = [];
  for (const r of recs) {
    if (r.deleted) { out.push({ id: r.id, deleted: true, updatedAt: r.updatedAt }); continue; }
    let d = { ...r.data, id: r.id };
    if (coll === "returns") { if (!c.canSeeReturn(d)) continue; if (!c.can("clients.pii")) d = maskReturn(d); }
    else if (coll === "clients") { const viaReturn = c.returns.some((x) => x.clientId === d.id && c.canSeeReturn(x)); if (!c.canSeeClient(d) && !viaReturn) continue; if (!c.can("clients.pii")) d = maskClient(d); }
    else if (coll === "preparers") { delete d.pinHash; }
    else if (coll === "audit") { if (!c.can("admin.audit")) continue; }
    else if (coll === "people") { if (!c.can("admin.users") && d.id !== c.principal.userId) continue; }
    out.push({ id: r.id, data: d, updatedAt: r.updatedAt });
  }
  if (coll === "audit") out.sort((a, b) => b.updatedAt - a.updatedAt).splice(500);
  return json(200, { docs: out, now: Math.max(now, ...recs.map((r) => r.updatedAt)) });
}) });

// PUT /api/data/{coll}/{id} — create or replace one record, with server-side permission checks.
app.http("dataPut", { methods: ["PUT"], authLevel: "anonymous", route: "data/{coll}/{id}", handler: wrap(async (req) => {
  const { coll, id } = req.params; if (!COLLS.has(coll) || !ID.test(id)) throw new HttpError(404, "Unknown record.");
  const c = await context(req);
  let body; try { body = await req.json(); } catch { throw new HttpError(400, "Send the record as JSON."); }
  let next = { ...(body?.data || body || {}), id }; delete next.updatedAt;
  const oldRec = await store.get(coll, id); const old = oldRec && !oldRec.deleted ? { ...oldRec.data, id } : null;
  if (JSON.stringify(next).length > 1_900_000) throw new HttpError(413, "That record is too large to save (2 MB limit). Remove some document notes and retry.");

  if (coll === "settings") { if (!c.can("admin.firm")) deny("Your role can't change firm settings."); }
  else if (coll === "roles") { if (!c.can("admin.roles")) deny("Your role can't change roles."); if (id === "administrator") next = { ...DEFAULT_ROLES.administrator, ...next, locked: true, perms: DEFAULT_ROLES.administrator.perms }; }
  else if (coll === "people") {
    if (id !== c.principal.userId) deny("You can only update your own profile.");
    next = { ...(old || {}), ...next, id };
    if (body?.data?.terms) { // acceptance of the Terms of Service: the server stamps who, when and from where
      const t = body.data.terms; if (t.version !== TERMS_VERSION) deny("Those aren't the current terms. Reload the page.");
      const name = String(t.name || "").trim().slice(0, 120); if (name.length < 3) deny("Type your full name to accept.");
      next.terms = { version: TERMS_VERSION, name, at: Date.now(), email: c.email, ip: String(req.headers.get("x-forwarded-for") || "").split(",")[0].trim() };
      next.termsHistory = [...(old?.termsHistory || []), next.terms].slice(-20);
      await store.put("audit", "t" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), { at: Date.now(), by: c.principal.userId, byName: name, action: "Accepted terms of service", detail: `version ${TERMS_VERSION} – ${c.email}` });
    } else if (old?.terms) { next.terms = old.terms; next.termsHistory = old.termsHistory; } // can't be changed any other way
  }
  if (coll !== "people" && !c.termsOk) deny("Accept the Power Tax Terms of Service first.");
  else if (coll === "audit") {
    if (old) deny("Activity entries can't be changed.");
    next = { id, at: Date.now(), by: c.principal.userId, byName: c.me?.name || c.principal.userDetails || "Unknown", action: String(next.action || "").slice(0, 120), detail: String(next.detail || "").slice(0, 400) };
  }
  else if (coll === "preparers") {
    if (old?.pinHash && !("pinHash" in next)) next.pinHash = old.pinHash;
    if (c.can("admin.users")) {
      const newRole = next.roleId; const oldRole = old?.roleId;
      if (newRole === "administrator" && oldRole !== "administrator" && !c.full) deny("Only an administrator can grant the Administrator role.");
      if (old && old.userId === c.principal.userId && newRole !== oldRole && !c.full) deny("You can't change your own role.");
    } else {
      // self-service: ask for (or withdraw) a sign-in link to an unclaimed user record
      const allowed = ["requestUserId", "requestedAt"]; const changed = Object.keys({ ...old, ...next }).filter((k) => k !== "id" && JSON.stringify(old?.[k]) !== JSON.stringify(next[k]));
      if (!old || old.userId || changed.some((k) => !allowed.includes(k)) || (next.requestUserId && next.requestUserId !== c.principal.userId)) deny("Your role can't change users.");
    }
  }
  else if (coll === "clients") {
    if (!old) { if (!c.can("returns.create") && !c.can("admin.clients")) deny("Your role can't add clients."); }
    else {
      if (!c.canSeeClient(old) && !c.returns.some((r) => r.clientId === id && c.canSeeReturn(r))) deny("This client isn't shared with you.");
      if (!c.can("clients.edit") && !c.can("admin.clients")) deny("Your role can't edit clients.");
      if (!!old.restricted !== !!next.restricted && !c.can("admin.clients")) deny("Only client administrators can restrict a client.");
      if (typeof next.tin === "string" && next.tin.startsWith("•••")) next.tin = old.tin;
    }
  }
  else if (coll === "returns") {
    const me = c.me?.id || "";
    if (!old) {
      if (!c.can("returns.create")) deny("Your role can't create returns.");
      if (!c.can("returns.assign")) { next.preparerId = me; if (next.reviewerId && next.reviewerId !== me) next.reviewerId = ""; } // can't assign others
    } else {
      if (!c.canSeeReturn(old)) deny("This return isn't shared with you.");
      restoreReturnPII(next, old);
      // locked tax years are read only; only roles that finalize returns lock or unlock them
      if (!!old.locked !== !!next.locked && !c.can("returns.finalize")) deny("Your role can't lock or unlock tax years.");
      if (old.locked && next.locked) { const ch = Object.keys({ ...old, ...next }).filter((k) => !["id", "updatedAt"].includes(k) && JSON.stringify(old[k]) !== JSON.stringify(next[k])); if (ch.length) deny("This tax year is locked. Unlock it to make changes."); }
      const changed = Object.keys({ ...old, ...next }).filter((k) => !["id", "updatedAt"].includes(k) && JSON.stringify(old[k]) !== JSON.stringify(next[k]));
      const assign = ["preparerId", "reviewerId"], other = changed.filter((k) => !assign.includes(k) && k !== "status" && k !== "ai");
      if (changed.some((k) => assign.includes(k)) && !c.can("returns.assign")) deny("Your role can't assign preparers or reviewers.");
      if (changed.includes("status") && FINAL.includes(next.status) && !c.can("returns.finalize")) deny("Your role can't set final statuses.");
      if (changed.includes("status") && !c.can("returns.edit") && !c.can("returns.finalize")) deny("Your role can't change status.");
      if (changed.includes("ai") && !old.ai?.reviewed && next.ai?.reviewed && !c.can("returns.review")) deny("Your role can't sign off AI-filled values.");
      if ((other.length || (changed.includes("ai") && !(next.ai?.reviewed && !old.ai?.reviewed))) && !c.can("returns.edit")) deny("This return is read-only for you.");
    }
    if (next.clientId && !c.clientById[next.clientId] && !(await store.get("clients", next.clientId))) throw new HttpError(400, "That client doesn't exist.");
  }
  const rec = await store.put(coll, id, next);
  return json(200, { id, updatedAt: rec.updatedAt });
}) });

// DELETE /api/data/{coll}/{id}
app.http("dataDelete", { methods: ["DELETE"], authLevel: "anonymous", route: "data/{coll}/{id}", handler: wrap(async (req) => {
  const { coll, id } = req.params; if (!COLLS.has(coll)) throw new HttpError(404, "Unknown collection.");
  const c = await context(req); const oldRec = await store.get(coll, id); const old = oldRec && !oldRec.deleted ? { ...oldRec.data, id } : null;
  if (!old) return json(200, { id, deleted: true });
  const need = { returns: "returns.delete", clients: "clients.delete", preparers: "admin.users", roles: "admin.roles" }[coll];
  if (!need) deny("These records can't be deleted.");
  if (!c.can(need)) deny("Your role can't delete these records.");
  if (coll === "returns" && !c.canSeeReturn(old)) deny("This return isn't shared with you.");
  if (coll === "roles" && id === "administrator") deny("The Administrator role can't be deleted.");
  if (coll === "clients" && c.returns.some((r) => r.clientId === id)) deny("Delete this client's returns first.");
  const rec = await store.del(coll, id);
  return json(200, { id, deleted: true, updatedAt: rec.updatedAt });
}) });
