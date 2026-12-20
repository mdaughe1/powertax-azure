// Local stand-in for the Azure deployment, for testing only: serves app/ and runs the API functions in one Node process
// with an in-memory store. Simulations (all optional):
//   FAKE_AI=1      Claude answers with a fixed classification / extraction
//   FAKE_GRAPH=1   Microsoft 365: one team, one channel with a Files folder, file moves and retention labels
//   FAKE_PORTAL=1  Power Firm portal at http://portal.test (account ACC-1, people below), records usage reports
//   FAKE workflow  posts to *.logic.azure.com are recorded
// Sign in as a Microsoft user with the cookie pt_user=<key in USERS>, or through the fake portal (/api/portal/signin?pp_token=<email>).
// Inspect: GET /__state (posts, usage reports, graph items).
process.env.STORE_DRIVER = "memory"; process.env.DEV_AUTH = "1";
const http = require("http"), fs = require("fs"), path = require("path"), Module = require("module");
const routes = [], timers = {}; global.__timers = timers;
const fakeFunctions = { app: { http: (name, o) => routes.push({ name, ...o }), timer: (name, o) => { timers[name] = o; }, storageQueue: () => {} }, output: { storageQueue: (o) => o } };
const state = { posts: [], usage: [], labels: {} }; global.__state = state;
const J = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "Content-Type": "application/json" } });

// ---- fake Claude ----
class FakeAnthropic { constructor() { this.beta = { messages: { stream: (body) => ({ abort() {}, finalMessage: async () => {
  const text = JSON.stringify(body).includes("Choose the folder") ? JSON.stringify({ folder: 1, docType: "W-2", taxYear: 2025, summary: "Wage statement", request: 0 }) : JSON.stringify({ docType: "W-2", fields: [] });
  return { id: "msg_" + Date.now(), model: body.model, stop_reason: "end_turn", usage: { input_tokens: 1200, output_tokens: 80 }, content: [{ type: "text", text }] }; } }) } }; } }
if (process.env.FAKE_AI) process.env.ANTHROPIC_API_KEY = "fake";
const origLoad = Module._load; Module._load = function (req, ...a) { if (req === "@azure/functions") return fakeFunctions; if (req === "@anthropic-ai/sdk" && process.env.FAKE_AI) return { default: FakeAnthropic }; return origLoad.call(this, req, ...a); };

// ---- fake Microsoft Graph, portal and Teams workflow ----
const items = new Map(); let n = 0; const add = (id, name, parent, extra = {}) => { items.set(id, { id, name, parent, ...extra }); return items.get(id); };
add("root", "root", null, { folder: true }); add("chan", "General", "root", { folder: true });
global.__fake = { items, add, byName: (nm) => [...items.values()].find((i) => i.name === nm) };
const meta = (it) => ({ id: it.id, name: it.name, size: it.content?.length || 0, webUrl: "https://sp.test/" + encodeURIComponent(it.name), parentReference: { driveId: "d1", id: it.parent }, ...(it.folder ? { folder: {} } : { file: { mimeType: it.mime || "text/plain" } }) });
const PEOPLE = { "owner@client.test": "admin", "amy@client.test": "user", "cara@client.test": "customer", "other@elsewhere.test": null };
const realFetch = global.fetch;
global.fetch = async (url, opt = {}) => {
  const u = new URL(url); const m = opt.method || "GET";
  if (u.hostname.endsWith("logic.azure.com")) { state.posts.push(JSON.parse(opt.body)); return new Response("", { status: 202 }); }
  if (u.hostname === "portal.test") {
    if (opt.headers?.["x-app-key"] !== process.env.PORTAL_KEY) return J({ error: "Bad key" }, 401);
    const b = JSON.parse(opt.body || "{}");
    const mem = (email) => PEOPLE[email] ? [{ email, name: email.split("@")[0], role: PEOPLE[email], account: { code: "ACC-1", name: "Client One LLP" } }] : PEOPLE[email] === null ? [{ email, role: "admin", account: { code: "ACC-9", name: "Other firm" } }] : [];
    if (u.pathname === "/api/apps/token") { const ms = mem(b.token); return ms.length ? J({ ...ms[0], app: "Power Tax" }) : J({ error: "This sign-in link has expired." }, 401); }
    if (u.pathname === "/api/apps/check") return J({ memberships: mem(b.email) });
    if (u.pathname === "/api/apps/credits") return J({ ok: process.env.FAKE_NO_CREDITS !== "1", reason: "No prepaid credits left." });
    if (u.pathname === "/api/usage/ingest") { state.usage.push(b); return J({ ok: true }); }
    return J({ error: "no route" }, 404);
  }
  if (process.env.FAKE_GRAPH && u.hostname === "login.microsoftonline.com") return J({ access_token: "fake", expires_in: 3600 });
  if (process.env.FAKE_GRAPH && u.hostname === "graph.microsoft.com") {
    const p = decodeURIComponent(u.pathname.replace(/^\/v1\.0/, "")); let r;
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/retentionLabel$/.exec(p))) { if (m === "DELETE") { delete state.labels[r[1]]; return new Response(null, { status: 204 }); } state.labels[r[1]] = JSON.parse(opt.body).name; return J({}); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/children$/.exec(p))) { if (m === "POST") { const b = JSON.parse(opt.body); return J(meta(add("f" + ++n, b.name, r[1], { folder: true })), 201); } return J({ value: [...items.values()].filter((i) => i.parent === r[1]).map(meta) }); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+):\/(.+):\/content$/.exec(p)) && m === "PUT") return J(meta(add("u" + ++n, r[2], r[1], { content: Buffer.from(opt.body) })), 201);
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)\/content$/.exec(p))) { const it = items.get(r[1]); return it ? new Response(it.content || "") : J({ error: { message: "nf" } }, 404); }
    if ((r = /^\/drives\/d1\/items\/([\w.-]+)$/.exec(p))) { const it = items.get(r[1]); if (!it) return J({ error: { message: "Item not found" } }, 404);
      if (m === "PATCH") { const b = JSON.parse(opt.body); if (b.parentReference?.id) it.parent = b.parentReference.id; if (b.name) it.name = b.name; } return J(meta(it)); }
    if (/^\/teams\/\w+\/channels\/\w+\/filesFolder$/.test(p)) return J(meta(items.get("chan")));
    return J({ error: { message: "fake graph: no route " + m + " " + p } }, 400);
  }
  return realFetch(url, opt);
};
if (process.env.FAKE_GRAPH) Object.assign(process.env, { GRAPH_TENANT_ID: "t", GRAPH_CLIENT_ID: "c", GRAPH_CLIENT_SECRET: "s" });
if (process.env.FAKE_PORTAL) Object.assign(process.env, { PORTAL_URL: "http://portal.test", PORTAL_KEY: "k".repeat(32), PORTAL_ACCOUNT: "ACC-1", SESSION_SECRET: "s".repeat(32) });

const api = path.join(__dirname, "../api/src/functions"); fs.readdirSync(api).forEach((f) => require(path.join(api, f)));
const match = (route, p) => { const rp = route.split("/"), pp = p.split("/"); if (rp.length !== pp.length) return null; const params = {}; for (let i = 0; i < rp.length; i++) { const mm = /^\{(\w+)\}$/.exec(rp[i]); if (mm) params[mm[1]] = decodeURIComponent(pp[i]); else if (rp[i] !== pp[i]) return null; } return params; };
const USERS = { owner: { userId: "u-owner", userDetails: "owner@firm.com", userRoles: ["anonymous", "authenticated", "admin"], identityProvider: "aad" },
  amyms: { userId: "u-amy", userDetails: "amy@client.test", userRoles: ["anonymous", "authenticated"], identityProvider: "aad" },
  stranger: { userId: "u-x", userDetails: "other@elsewhere.test", userRoles: ["anonymous", "authenticated"], identityProvider: "aad" } };
const who = (req) => { const m = /pt_user=(\w+)/.exec(req.headers.cookie || ""); return m ? USERS[m[1]] : null; };
http.createServer(async (req, res) => {
  const u = new URL(req.url, "http://x"); const p = who(req);
  if (u.pathname === "/__state") { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify({ ...state, items: [...items.values()].map((i) => ({ id: i.id, name: i.name, parent: i.parent, folder: !!i.folder })) })); }
  if (u.pathname === "/__addfile") { const f = global.__fake.byName(u.searchParams.get("folder")); const it = add("x" + ++n, u.searchParams.get("name"), f.id, { content: Buffer.from(u.searchParams.get("text") || "x") }); return res.end(it.id); }
  if (u.pathname === "/__timer") { const t = timers[u.searchParams.get("name")]; await t.handler({}, { log: () => {}, error: console.error }); return res.end("ok"); }
  if (u.pathname === "/.auth/me") { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify({ clientPrincipal: p })); }
  if (u.pathname.startsWith("/api/")) {
    const sub = u.pathname.slice(5);
    for (const r of routes) { const params = match(r.route, sub); if (!params || !r.methods.includes(req.method)) continue;
      const chunks = []; for await (const c of req) chunks.push(c); const raw = Buffer.concat(chunks).toString();
      const headers = new Map(Object.entries(req.headers)); if (p) headers.set("x-ms-client-principal", Buffer.from(JSON.stringify(p)).toString("base64"));
      const fake = { method: req.method, params, headers: { get: (k) => headers.get(k.toLowerCase()) ?? null }, query: u.searchParams, json: async () => JSON.parse(raw || "{}") };
      const out = await r.handler(fake, { log: () => {}, error: console.error, extraOutputs: { set: () => {} } });
      res.statusCode = out.status || 200; Object.entries(out.headers || {}).forEach(([k, v]) => res.setHeader(k, v));
      if (out.jsonBody !== undefined) { res.setHeader("Content-Type", "application/json"); return res.end(JSON.stringify(out.jsonBody)); }
      return res.end(out.body);
    }
    res.statusCode = 404; return res.end("{}");
  }
  const f = path.join(__dirname, "../app", u.pathname === "/" ? "index.html" : u.pathname);
  if (fs.existsSync(f)) res.end(fs.readFileSync(f)); else { res.statusCode = 404; res.end(); }
}).listen(+process.env.PORT || 4280, () => console.log("listening"));
