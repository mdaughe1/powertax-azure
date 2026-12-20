const { app, output } = require("@azure/functions");
const Anthropic = require("@anthropic-ai/sdk").default || require("@anthropic-ai/sdk");
const store = require("../lib/store");
const blobs = require("../lib/blobs");
const { context, json, wrap, HttpError, needTerms } = require("../lib/auth");
const usage = require("../lib/usage");

// AI document reading runs as a background job so one document may take up to 5 minutes:
//   POST /api/ai            -> 202 { jobId }          (job input saved to Blob Storage, job id put on the "ai-jobs" queue)
//   queue trigger "aiWorker" -> calls Claude (5-minute limit), saves the answer on the job record
//   GET  /api/ai/jobs/{id}  -> { status: queued|running|done|error, text?, error? }   (browser checks every few seconds)
// Without AI_QUEUE=1 (local testing) the job runs in the same process instead of through the queue.
const MODEL = process.env.ANTHROPIC_MODEL || "claude-opus-5-5";
const EFFORT = process.env.ANTHROPIC_EFFORT || "high";
const TIME_LIMIT_MS = Math.min(Math.max(Number(process.env.AI_TIME_LIMIT_SECONDS) || 600, 600), 1500) * 1000; // per part: at least 10 minutes, at most 25 // per part; Power Tax reads long documents in parts
const IMAGE_TYPES = ["image/jpeg", "image/png", "image/gif", "image/webp"];
const LIMITS = { maxPromptBytes: 900000, timeLimitSeconds: TIME_LIMIT_MS / 1000, images: { maxCount: 8, maxInputBytes: 5 * 1024 * 1024, mediaTypes: IMAGE_TYPES } };
const USE_QUEUE = process.env.AI_QUEUE === "1";
const queueOut = output.storageQueue({ queueName: "ai-jobs", connection: "AzureWebJobsStorage" });
let client = null;
const kicked = new Set();
const limitText = () => (TIME_LIMIT_MS >= 60000 ? `${Math.round(TIME_LIMIT_MS / 60000)} minute${TIME_LIMIT_MS >= 120000 ? "s" : ""}` : `${Math.round(TIME_LIMIT_MS / 1000)} seconds`);
const jobId = () => "j" + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

app.http("aiLimits", { methods: ["GET"], authLevel: "anonymous", route: "ai/limits", handler: wrap(async (req) => {
  const c = await context(req);
  if (!process.env.ANTHROPIC_API_KEY || !c.can("ai.use")) return json(200, { maxPromptBytes: 0 });
  return json(200, LIMITS);
}) });

app.http("aiStart", { methods: ["POST"], authLevel: "anonymous", route: "ai", extraOutputs: USE_QUEUE ? [queueOut] : [], handler: wrap(async (req, ctx) => {
  const c = await context(req);
  if (!c.can("ai.use")) throw new HttpError(403, "Your role can't use AI document analysis.");
  needTerms(c);
  if (!process.env.ANTHROPIC_API_KEY) throw new HttpError(503, "AI isn't configured. Add ANTHROPIC_API_KEY to the Function App's settings.");
  try { await usage.requireCredits(); } catch (e) { throw new HttpError(e.status || 503, e.message); } // Power Firm prepaid credits
  const body = await req.json().catch(() => ({}));
  const prompt = String(body.prompt || ""); if (!prompt) throw new HttpError(400, "Nothing to analyze.");
  if (Buffer.byteLength(prompt) > LIMITS.maxPromptBytes) throw new HttpError(413, "The document text is too long. Split it into smaller files.");
  const images = (Array.isArray(body.images) ? body.images : []).slice(0, LIMITS.images.maxCount).filter((i) => IMAGE_TYPES.includes(i.type) && typeof i.data === "string");
  if (body.sync === true) {
    let timedOut = false; const t0 = Date.now();
    try {
      const msg = await callClaude({ prompt, images }, SYNC_LIMIT_MS, () => { timedOut = true; });
      if (msg.stop_reason === "refusal") throw new HttpError(422, "Claude declined to analyze this document.");
      ctx.log?.(`ai sync for ${c.me?.name || c.email}: ${msg.usage?.input_tokens} in / ${msg.usage?.output_tokens} out, ${Math.round((Date.now() - t0) / 1000)} s`);
      return json(200, { text: msg.content.filter((x) => x.type === "text").map((x) => x.text).join(""), truncated: msg.stop_reason === "max_tokens", seconds: Math.round((Date.now() - t0) / 1000) });
    } catch (e) { if (e instanceof HttpError) throw e; const er = aiError(e, timedOut, SYNC_LIMIT_MS); if (er.status === 504) return json(504, { error: er.msg, retryAsJob: true }); throw new HttpError(er.status, er.msg); }
  }
  const id = jobId();
  await blobs.save(`ai-jobs/${id}.json`, Buffer.from(JSON.stringify({ prompt, images })), "application/json", `${id}.json`);
  await store.put("aijobs", id, { id, status: "queued", owner: c.principal.userId, who: c.me?.name || c.email, createdAt: Date.now() });
  if (USE_QUEUE) ctx.extraOutputs.set(queueOut, JSON.stringify({ id }));
  else setImmediate(() => runJob(id, ctx).catch((e) => ctx.error?.(e)));
  return json(202, { jobId: id, timeLimitSeconds: TIME_LIMIT_MS / 1000 });
}) });

app.http("aiJob", { methods: ["GET"], authLevel: "anonymous", route: "ai/jobs/{id}", handler: wrap(async (req, ctx) => {
  const c = await context(req); const rec = await store.get("aijobs", req.params.id);
  if (!rec || rec.deleted || rec.data.owner !== c.principal.userId) throw new HttpError(404, "That AI job wasn't found.");
  const j = rec.data;
  // Fallback: if no queue worker has picked the job up within 15 s, read it here (the browser keeps checking, so this API stays awake).
  if (j.status === "queued" && Date.now() - j.createdAt > 15000 && !kicked.has(j.id)) { kicked.add(j.id); setImmediate(() => runJob(j.id, ctx).catch((e) => ctx.error?.(e))); }
  if ((j.status === "queued" || j.status === "running") && Date.now() - j.createdAt > TIME_LIMIT_MS + 90000) return json(200, { status: "error", error: "The AI job didn't finish in time. Try again, or split the document." });
  return json(200, { status: j.status, text: j.text, truncated: j.truncated, error: j.error, elapsedSeconds: Math.round(((j.finishedAt || Date.now()) - j.createdAt) / 1000) });
}) });

if (USE_QUEUE) app.storageQueue("aiWorker", { queueName: "ai-jobs", connection: "AzureWebJobsStorage", handler: async (msg, ctx) => {
  const { id } = typeof msg === "string" ? JSON.parse(msg) : msg; await runJob(id, ctx);
} });

// One Claude call; used directly (sync) and by background jobs.
async function callClaude({ prompt, images, pdfs }, timeoutMs, onAbort) {
  client = client || new Anthropic({ timeout: TIME_LIMIT_MS, maxRetries: 0 });
  const content = [...(pdfs || []).map((d) => ({ type: "document", source: { type: "base64", media_type: "application/pdf", data: d } })),
    ...(images || []).map((i) => ({ type: "image", source: { type: "base64", media_type: i.type, data: i.data } })), { type: "text", text: prompt }];
  const stream = client.beta.messages.stream({
    model: MODEL, max_tokens: 32000, output_config: { effort: EFFORT },
    betas: ["server-side-fallback-2026-07-01"], fallbacks: "default",
    messages: [{ role: "user", content }],
  }, { timeout: timeoutMs });
  const timer = setTimeout(() => { onAbort?.(); stream.abort(); }, timeoutMs);
  try { const m = await stream.finalMessage(); usage.recordAi(m).catch(() => {}); return m; } finally { clearTimeout(timer); }
}
function aiError(e, timedOut, limitMs) {
  const isA = (C) => typeof C === "function" && e instanceof C;
  if (timedOut || isA(Anthropic.APIUserAbortError) || isA(Anthropic.APIConnectionTimeoutError)) return { status: 504, msg: `Claude didn't finish this part within ${Math.round(limitMs / 60000) || 1} minute(s).` };
  if (isA(Anthropic.RateLimitError)) return { status: 429, msg: "Too many AI requests right now. Wait a minute and try again." };
  if (isA(Anthropic.AuthenticationError)) return { status: 503, msg: "The AI key is invalid. Check ANTHROPIC_API_KEY in the Function App settings." };
  if (isA(Anthropic.PermissionDeniedError)) return { status: 503, msg: "Your Anthropic account can't use this model or has no credit: " + e.message };
  if (isA(Anthropic.BadRequestError)) return { status: 400, msg: "The AI service rejected this document: " + e.message };
  if (isA(Anthropic.APIError)) return { status: 502, msg: `AI service error ${e.status}. Try again.` };
  return { status: 500, msg: "AI reading failed: " + (e.message || e) };
}
const SYNC_LIMIT_MS = Math.min(Number(process.env.AI_SYNC_LIMIT_SECONDS) || 210, 210) * 1000; // single web requests are cut off by Azure at about 230 s

async function runJob(id, ctx) {
  const rec = await store.get("aijobs", id); if (!rec || rec.deleted || rec.data.status !== "queued") return;
  const job = rec.data; const started = Date.now(); let timedOut = false;
  await store.put("aijobs", id, { ...job, status: "running", startedAt: started });
  const finish = (patch) => store.put("aijobs", id, { ...job, ...patch, startedAt: started, finishedAt: Date.now() });
  try {
    const input = await blobs.load(`ai-jobs/${id}.json`); if (!input) throw new Error("The document for this job is missing.");
    const { prompt, images } = JSON.parse(input.buf.toString("utf8"));
    const msg = await callClaude({ prompt, images }, TIME_LIMIT_MS, () => { timedOut = true; });
    if (msg.stop_reason === "refusal") return finish({ status: "error", error: "Claude declined to analyze this document." });
    const text = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("");
    ctx.log?.(`ai job ${id} for ${job.who}: ${msg.usage?.input_tokens} in / ${msg.usage?.output_tokens} out, ${Math.round((Date.now() - started) / 1000)} s`);
    await finish({ status: "done", text, truncated: msg.stop_reason === "max_tokens" });
  } catch (e) {
    await finish({ status: "error", error: aiError(e, timedOut, TIME_LIMIT_MS).msg });
  } finally { blobs.remove(`ai-jobs/${id}.json`).catch(() => {}); }
}
module.exports = { runJob, callClaude };
