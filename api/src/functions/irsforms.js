// Official blank IRS forms: GET /api/irsform?f=f1040&y=2025
// Downloads the fillable PDF from irs.gov once (prior-year archive first, then the current revision),
// keeps a copy in Blob Storage and returns it. Only irs.gov is ever contacted.
const { app } = require("@azure/functions");
const blobs = require("../lib/blobs");
const { context, wrap, HttpError } = require("../lib/auth");
const FILE = /^[a-z0-9]{3,14}$/;
const UNDATED = new Set(["f2848", "f2553", "f8821", "f4868", "f7004"]); // forms the IRS doesn't publish per tax year

async function fromIRS(url) {
  const res = await fetch(url, { redirect: "follow", headers: { "User-Agent": "PowerTax/1.0 (tax preparation software)" } });
  if (!res.ok) return null;
  const buf = Buffer.from(await res.arrayBuffer());
  return buf.slice(0, 5).toString() === "%PDF-" ? buf : null;
}

app.http("irsForm", { methods: ["GET"], authLevel: "anonymous", route: "irsform", handler: wrap(async (req) => {
  await context(req); // signed-in firm users only
  const f = String(req.query.get("f") || "").toLowerCase(); const y = Number(req.query.get("y"));
  if (!FILE.test(f) || !(y >= 2019 && y <= 2030)) throw new HttpError(400, "Unknown form.");
  const key = `irs-forms/${UNDATED.has(f) ? "current" : y}/${f}.pdf`;
  let hit = await blobs.load(key); let buf = hit?.buf, src = hit?.name || "";
  if (!buf) {
    const tries = UNDATED.has(f) ? [`https://www.irs.gov/pub/irs-pdf/${f}.pdf`]
      : [`https://www.irs.gov/pub/irs-prior/${f}--${y}.pdf`, `https://www.irs.gov/pub/irs-pdf/${f}.pdf`, `https://www.irs.gov/pub/irs-dft/${f}--dft.pdf`];
    for (const u of tries) { buf = await fromIRS(u).catch(() => null); if (buf) { src = u; break; } }
    if (!buf) throw new HttpError(404, `The IRS website doesn't have ${f}.pdf for ${y}.`);
    // the current revision may later be replaced by the next year's form, so only archive copies are kept long-term
    if (src.includes("irs-prior") || UNDATED.has(f)) await blobs.save(key, buf, "application/pdf", src).catch(() => {});
  }
  return { status: 200, body: buf, headers: { "Content-Type": "application/pdf", "X-IRS-Source": src, "Cache-Control": "private, max-age=86400" } };
}) });
