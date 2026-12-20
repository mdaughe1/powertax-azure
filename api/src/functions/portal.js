// Sign-in from the Power Firm portal, and usage reporting to it.
//   GET  /api/portal/info              -> {enabled, signin}        (no sign-in needed: tells the page whether to offer "Sign in with Power Firm")
//   GET  /api/portal/signin?pp_token=  -> checks the one-time token with the portal, sets the sign-in cookie, goes to the app
//   POST /api/portal/signout           -> clears the cookie
//   GET  /api/portal/usage             -> this site's measured storage and unreported usage (administrators)
//   timer "usageReport" every 6 hours  -> data and file storage (and any AI usage not yet reported) sent to the portal
const { app } = require("@azure/functions");
const portal = require("../lib/portal");
const usage = require("../lib/usage");
const store = require("../lib/store");
const { context, json, wrap, HttpError } = require("../lib/auth");
const page = (status, title, text) => ({ status, headers: { "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store" },
  body: `<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${title}</title><body style="font-family:system-ui,sans-serif;max-width:520px;margin:60px auto;padding:0 16px;color:#14203a"><h1 style="font-size:1.3rem">${title}</h1><p>${text}</p><p><a href="${portal.signinUrl() || "/"}">Open Power Tax from Power Firm again</a></p></body>` });

app.http("portalInfo", { methods: ["GET"], authLevel: "anonymous", route: "portal/info", handler: async () => json(200, { enabled: portal.enabled(), signin: portal.signinUrl() }) });

app.http("portalSignin", { methods: ["GET"], authLevel: "anonymous", route: "portal/signin", handler: async (req, ctx) => {
  if (!portal.enabled()) return page(404, "Not connected", "This Power Tax site isn't connected to Power Firm.");
  const token = String(req.query.get("pp_token") || "").slice(0, 200);
  if (!token) return { status: 302, headers: { Location: portal.signinUrl() } };
  let who;
  try { who = await portal.call("/api/apps/token", { token }); }
  catch (e) { return page(e.status === 403 ? 403 : 401, "Please open Power Tax again", e.message); }
  const email = String(who.email || "").toLowerCase();
  if (!email || !who.account?.code) return page(401, "Please open Power Tax again", "Power Firm didn't say who you are.");
  if (portal.ACCOUNT() && who.account.code !== portal.ACCOUNT()) return page(403, "Wrong site", `This Power Tax site belongs to a different organization. Open Power Tax for ${who.account.name || "your organization"} from Power Firm.`);
  const cookie = portal.sign({ email, name: who.name || email, role: who.role || "user", acct: who.account.code, acctName: who.account.name || "" });
  await store.put("audit", "a" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), { at: Date.now(), by: "pf:" + email, byName: who.name || email, action: "Signed in from Power Firm", detail: `${who.account.name || who.account.code} · ${req.headers.get("x-forwarded-for") || ""}`.slice(0, 400) }).catch(() => {});
  return { status: 302, headers: { Location: "/", "Set-Cookie": portal.setCookie(cookie), "Cache-Control": "no-store" } }; // keeps the one-time token out of the address bar
} });

app.http("portalSignout", { methods: ["POST", "GET"], authLevel: "anonymous", route: "portal/signout", handler: async () => ({ status: 200, headers: { "Set-Cookie": portal.clearCookie(), "Content-Type": "application/json" }, jsonBody: { ok: true, signin: portal.signinUrl() } }) });

app.http("portalUsage", { methods: ["GET", "POST"], authLevel: "anonymous", route: "portal/usage", handler: wrap(async (req) => {
  const c = await context(req); if (!c.can("admin.firm")) throw new HttpError(403, "Only administrators can see usage.");
  if (req.method === "POST") return json(200, await usage.reportStorage());
  const recs = await store.all("usage"); const m = await usage.measure();
  const ai = recs.filter((r) => r.body?.source === "claude");
  return json(200, { connected: portal.enabled(), account: portal.ACCOUNT(), storage: m, aiCalls: ai.length, unreported: recs.filter((r) => !r.reported).length,
    tokens: ai.reduce((a, r) => ({ input: a.input + (r.body.inputTokens || 0), output: a.output + (r.body.outputTokens || 0) }), { input: 0, output: 0 }), lastErrors: recs.filter((r) => r.error).slice(-5).map((r) => r.error) });
}) });

app.timer("usageReport", { schedule: process.env.USAGE_SCHEDULE || "0 5 */6 * * *", handler: async (t, ctx) => {
  try { const r = await usage.reportStorage(); ctx.log?.("usage report", JSON.stringify(r)); } catch (e) { ctx.error?.(e); }
} });
