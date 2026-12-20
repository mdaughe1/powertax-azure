const { app } = require("@azure/functions");
const store = require("../lib/store");
const { context, json, wrap } = require("../lib/auth");

// GET /api/me — who am I, and link my Microsoft sign-in to my Power Tax user by email the first time.
app.http("me", { methods: ["GET"], authLevel: "anonymous", route: "me", handler: wrap(async (req) => {
  let c = await context(req);
  const name = (c.principal.claims || []).find((x) => x.typ === "name")?.val || c.principal.userDetails || "";
  await store.put("people", c.principal.userId, { ...(c.person || {}), id: c.principal.userId, name, email: c.email, lastSeen: Date.now() });
  if (!c.me && c.email) {
    const match = c.users.find((u) => !u.userId && String(u.email || "").toLowerCase() === c.email && u.active !== false);
    if (match) { await store.put("preparers", match.id, { ...match, userId: c.principal.userId, linkedAt: Date.now() }); c = await context(req); }
  }
  return json(200, {
    principal: { id: c.principal.userId, email: c.principal.userDetails, name, provider: c.principal.identityProvider },
    userId: c.me?.id || null, terms: c.person?.terms || null, termsOk: c.termsOk, owner: c.owner, full: c.full, setup: c.users.length === 0,
    ai: !!process.env.ANTHROPIC_API_KEY, graph: !!(process.env.GRAPH_TENANT_ID && process.env.GRAPH_CLIENT_ID && process.env.GRAPH_CLIENT_SECRET), files: (process.env.STORE_DRIVER || "cosmos") === "memory" || !!process.env.STORAGE_CONNECTION_STRING,
  });
}) });
