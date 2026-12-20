// Financial information from the firm's other apps (Power Books, Power Audit) for business and nonprofit returns.
// Both apps answer the same read-only contract at <app>/api/integrations/power-tax/{ping|clients|financials} with a shared key.
//   POWERBOOKS_URL / POWERBOOKS_KEY   – set by scripts/connect-books.sh
//   POWERAUDIT_URL / POWERAUDIT_KEY
const { app } = require("@azure/functions");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const SOURCES = {
  powerbooks: { name: "Power Books", url: () => process.env.POWERBOOKS_URL, key: () => process.env.POWERBOOKS_KEY },
  poweraudit: { name: "Power Audit", url: () => process.env.POWERAUDIT_URL, key: () => process.env.POWERAUDIT_KEY },
};
const ready = (s) => !!(s.url() && s.key());
async function pull(s, path) {
  const base = String(s.url()).replace(/\/+$/, "");
  let r;
  try { r = await fetch(`${base}/api/integrations/power-tax${path}`, { headers: { "x-integration-key": s.key(), Accept: "application/json" }, signal: AbortSignal.timeout(60000) }); }
  catch (e) { throw new HttpError(502, `${s.name} didn't answer (${e.name === "TimeoutError" ? "timed out" : e.message}).`); }
  const j = await r.json().catch(() => null);
  if (r.status === 401) throw new HttpError(502, `${s.name} refused the connection key. Run scripts/connect-books.sh again.`);
  if (r.status === 404 && !j?.message) throw new HttpError(502, `${s.name} doesn't have the Power Tax connection yet (update ${s.name}).`);
  if (!r.ok) throw new HttpError(r.status === 404 ? 404 : 502, j?.message || `${s.name} error ${r.status}.`);
  return j;
}
app.http("booksSources", { methods: ["GET"], authLevel: "anonymous", route: "books", handler: wrap(async (req) => {
  await context(req);
  return json(200, { sources: Object.entries(SOURCES).map(([id, s]) => ({ id, name: s.name, configured: ready(s) })) });
}) });
app.http("booksPull", { methods: ["GET"], authLevel: "anonymous", route: "books/{src}/{what}", handler: wrap(async (req) => {
  const c = await context(req); needTerms(c);
  if (!c.can("returns.edit") && !c.can("returns.create")) throw new HttpError(403, "Your role can't import financial information.");
  const s = SOURCES[req.params.src]; if (!s) throw new HttpError(404, "Unknown source.");
  if (!ready(s)) throw new HttpError(503, `${s.name} isn't connected yet. An administrator needs to run scripts/connect-books.sh.`);
  if (req.params.what === "clients") return json(200, await pull(s, "/clients"));
  if (req.params.what === "financials") {
    const client = String(req.query.get("client") || ""), year = Number(req.query.get("year"));
    if (!client || !(year >= 2000 && year <= 2100)) throw new HttpError(400, "Send client and year.");
    return json(200, await pull(s, `/financials?client=${encodeURIComponent(client)}&year=${year}`));
  }
  throw new HttpError(404, "Unknown request.");
}) });
