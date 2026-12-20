// Engagement time: attach a Power Sales sales order (budgeted hours and fee) and send recorded time to Power Time.
//   GET  /api/worktime/config            -> {sales, time}   which connections are set up
//   GET  /api/sales/orders?q=            -> sales orders from Power Sales matching a customer or order number
//   POST /api/worktime/post {returnId, entries:[...]}  -> sends time entries to Power Time (account POWERTIME_ACCOUNT, else PORTAL_ACCOUNT)
// Settings (scripts/connect-books.sh): POWERSALES_URL / POWERSALES_KEY, POWERTIME_URL / POWERTIME_KEY / POWERTIME_ACCOUNT
const { app } = require("@azure/functions");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const sales = () => ({ url: String(process.env.POWERSALES_URL || "").replace(/\/+$/, ""), key: process.env.POWERSALES_KEY || "" });
const time = () => ({ url: String(process.env.POWERTIME_URL || "").replace(/\/+$/, ""), key: process.env.POWERTIME_KEY || "", account: process.env.POWERTIME_ACCOUNT || process.env.PORTAL_ACCOUNT || "" });
async function call(name, url, opt) {
  let r; try { r = await fetch(url, { ...opt, signal: AbortSignal.timeout(30000) }); } catch (e) { throw new HttpError(502, `${name} didn't answer (${e.message}).`); }
  const j = await r.json().catch(() => null);
  if (r.status === 401) throw new HttpError(502, `${name} refused the connection key. Run scripts/connect-books.sh again.`);
  if (!r.ok) throw new HttpError(502, j?.message || j?.error || `${name} error ${r.status}.`);
  return j;
}
app.http("worktimeConfig", { methods: ["GET"], authLevel: "anonymous", route: "worktime/config", handler: wrap(async (req) => {
  await context(req); const s = sales(), t = time();
  return json(200, { sales: !!(s.url && s.key), time: !!(t.url && t.key && t.account), timeAccount: t.account });
}) });
app.http("salesOrders", { methods: ["GET"], authLevel: "anonymous", route: "sales/orders", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c);
  if (!c.can("returns.edit")) throw new HttpError(403, "Your role can't attach sales orders.");
  const s = sales(); if (!s.url || !s.key) throw new HttpError(503, "Power Sales isn't connected yet. An administrator runs scripts/connect-books.sh.");
  const q = String(req.query.get("q") || "").slice(0, 100);
  return json(200, await call("Power Sales", `${s.url}/api/integrations/power-tax/orders?q=${encodeURIComponent(q)}`, { headers: { "x-integration-key": s.key, Accept: "application/json" } }));
}) });
app.http("worktimePost", { methods: ["POST"], authLevel: "anonymous", route: "worktime/post", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c);
  const t = time(); if (!t.url || !t.key || !t.account) throw new HttpError(503, "Power Time isn't connected for this site.");
  const b = await req.json().catch(() => ({}));
  const r = c.returns.find((x) => x.id === b.returnId); if (!r || !c.canSeeReturn(r)) throw new HttpError(404, "Return not found.");
  const cl = c.clientById[r.clientId] || {};
  const entries = (Array.isArray(b.entries) ? b.entries : []).slice(0, 200).map((e) => {
    // people may send only their own time unless they can edit everyone's (administrators / managers)
    if (String(e.person || "").toLowerCase() !== c.email && !c.can("admin.users")) throw new HttpError(403, "You can send only your own time.");
    return e.deleted ? { ref: String(e.ref), deleted: true } : { ref: String(e.ref), date: e.date, person: String(e.person || "").toLowerCase(), client: cl.name || "", project: `${r.form} ${r.year}${r.time?.order?.number ? " · " + r.time.order.number : ""}`, hours: Number(e.hours), billable: e.billable !== false, rate: e.rate ?? null, notes: String(e.notes || "") };
  });
  if (!entries.length) throw new HttpError(400, "No time entries to send.");
  return json(200, await call("Power Time", `${t.url}/integrations/power-tax/time`, { method: "POST", headers: { "Content-Type": "application/json", "x-integration-key": t.key }, body: JSON.stringify({ account: t.account, entries }) }));
}) });
