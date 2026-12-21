// Client replies in Teams to the organizer listing: answers to questions and responses to document requests.
// The listing numbers every document request D1, D2 … and every question Q1, Q2 … (their place in the organizer, so the
// numbers never change). A reply such as
//     Q1 Yes – we bought a house in May
//     Q4 no
//     D3 attached            (with the file attached to the reply)
//     D5 we don't have one this year
// is read line by line; replies that don't use the numbers are read by Claude (when AI is available).
const strip = (html) => String(html || "").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|li|tr|h\d)>/gi, "\n").replace(/<[^>]+>/g, " ")
  .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'")
  .replace(/[ \t]+/g, " ").split("\n").map((l) => l.trim()).filter(Boolean).join("\n");

const YES = /^(yes|y|yep|yeah|correct|true)\b/i, NO = /^(no|n|nope|none|false)\b/i, NA = /^(n\/?a|not applicable|does not apply|doesn't apply)\b/i;
const HAVE_NOT = /\b(n\/?a|not applicable|don'?t have|do not have|didn'?t (get|receive|have)|did not (get|receive|have)|none|no longer|not this year|doesn'?t apply|does not apply|not needed|not required|we rent|don'?t own|do not own|never (got|received|had))\b|\bno\s+(\w+\s+){0,3}(bills?|statements?|forms?|documents?|letters?|receipts?|1099s?|w-?2s?|k-?1s?|1098s?)\b/i;
const SENT = /\b(attached|attaching|uploaded|upload(ed)? (it|them)|sent|sending (it )?now|here (it )?is|here are|included|in the files?|added)\b/i;
const LATER = /\b(later|next week|tomorrow|soon|will (send|upload|get|bring)|waiting (for|on)|haven'?t (got|received)|not yet|still waiting)\b/i;

// one reference per code: {kind:"q"|"d", n (1-based), rest}
function codes(text) {
  const out = []; const re = /(?:^|[\s,;(])(?:#\s*)?([QqDd])\s*\.?\s*(\d{1,3})\b[\s.:)\-–—]*/g; let m; const hits = [];
  while ((m = re.exec(text))) hits.push({ kind: m[1].toLowerCase(), n: Number(m[2]), start: m.index, end: re.lastIndex });
  hits.forEach((h, i) => out.push({ kind: h.kind, n: h.n, rest: text.slice(h.end, hits[i + 1] ? hits[i + 1].start : undefined).trim().replace(/^[,;]\s*/, "") }));
  return out;
}
// what the reply says, without AI
function parse(text, hasFiles) {
  const answers = [], docs = [];
  for (const c of codes(text)) {
    if (c.kind === "q") {
      const t = c.rest; let a = "", d = t;
      if (NA.test(t)) { a = "N/A"; d = t.replace(NA, ""); } else if (YES.test(t)) { a = "Yes"; d = t.replace(YES, ""); } else if (NO.test(t)) { a = "No"; d = t.replace(NO, ""); }
      d = d.replace(/^[\s,.:;\-–—]+/, "").trim();
      if (a || d) answers.push({ n: c.n, a, d });
    } else {
      const t = c.rest; let status = "";
      if (HAVE_NOT.test(t)) status = "na"; else if (LATER.test(t)) status = "later"; else if (SENT.test(t) || hasFiles || !t) status = hasFiles || SENT.test(t) ? "received" : "";
      const note = t.replace(SENT, "").replace(/^[\s,.:;\-–—]+|[\s,.:;\-–—]+$/g, "").length > 2 ? t : ""; // "D3 attached" needs no note
      if (status || t) docs.push({ n: c.n, status: status || "note", note });
    }
  }
  return { answers, docs };
}
// free text: ask Claude which questions and requests it answers
async function readWithAI(r, text, files, openQs, openDs) {
  const { callClaude } = require("../functions/ai");
  const prompt = `A tax client replied in their Microsoft Teams channel to their CPA firm's ${r.year} ${r.form || ""} organizer list.
Their reply:
"""
${text.slice(0, 6000)}
"""
${files.length ? `Files attached to the reply: ${files.join(", ")}\n` : ""}
Questions still open (Q number: question):
${openQs.map(([n, m]) => `Q${n}: ${m.q}${m.type === "text" ? " (text answer)" : " (Yes / No / N/A)"}`).join("\n") || "(none)"}
Documents still requested (D number: document):
${openDs.map(([n, t]) => `D${n}: ${t}`).join("\n") || "(none)"}
Which questions does the reply answer, and which document requests does it respond to? Only include ones the client clearly addresses; ignore greetings and thanks.
Return JSON only: {"answers":[{"q":<Q number>,"a":"Yes"|"No"|"N/A"|"","d":"the client's explanation in their words, or empty"}],
"docs":[{"d":<D number>,"status":"received" (sent or attached now) | "na" (they don't have it / doesn't apply) | "later" (will send later),"note":"short note in their words"}]}`;
  const msg = await callClaude({ prompt }, 2 * 60000);
  const t = msg.content.filter((b) => b.type === "text").map((b) => b.text).join("");
  const m = t.match(/\{[\s\S]*\}/); if (!m) return { answers: [], docs: [] };
  const j = JSON.parse(m[0]);
  return { answers: (j.answers || []).map((x) => ({ n: Number(x.q), a: ["Yes", "No", "N/A"].includes(x.a) ? x.a : "", d: String(x.d || "").slice(0, 2000) })),
    docs: (j.docs || []).map((x) => ({ n: Number(x.d), status: ["received", "na", "later"].includes(x.status) ? x.status : "note", note: String(x.note || "").slice(0, 500) })) };
}
const qDone = (m, a) => !!a && (m.type === "text" ? !!(a.d || "").trim() : !!a.a && (!(m.type === "text" || m.req === "always" || (m.req === "yes" && a.a === "Yes")) || !!(a.d || "").trim()));

// apply one reply to the return's organizer; returns what changed (for the log and the thank-you post)
function apply(r, parsed, who, files, at) {
  const o = { ...(r.organizer || {}) }; const list = o.list || [], qs = o.qlist || [];
  o.items = { ...(o.items || {}) }; o.q = { ...(o.q || {}) };
  const done = [];
  for (const x of parsed.answers) {
    const i = x.n - 1; const m = qs[i]; if (!m) continue;
    const old = o.q[i] || {}; const d = x.d ? (old.d && old.src === "teams" && !old.d.includes(x.d) ? old.d + "\n" + x.d : x.d) : old.d || "";
    o.q[i] = { ...old, ...(x.a && m.type !== "text" ? { a: x.a } : {}), d: m.type === "text" && !x.d && x.a ? x.a : d, at, by: who, src: "teams" };
    done.push(`Q${x.n} ${qDone(m, o.q[i]) ? "answered" : "noted (please add details)"}`);
  }
  for (const x of parsed.docs) {
    const i = x.n - 1; if (!list[i]) continue; const old = o.items[i] || {};
    const note = x.note ? `Client: ${x.note}`.slice(0, 500) : old.note;
    if (x.status === "received" || x.status === "na") {
      if (["received", "na"].includes(old.s) && old.src !== "teams") { o.items[i] = { ...old, note }; continue; } // the firm already checked it off
      o.items[i] = { ...old, s: x.status, at, by: who, src: "teams", note, ...(files.length && x.status === "received" && !old.docName ? { docName: files.join(", ") } : {}) };
      done.push(`D${x.n} ${x.status === "na" ? "marked N/A" : "received"}`);
    } else if (note && note !== old.note) { o.items[i] = { ...old, note }; done.push(`D${x.n} noted`); }
  }
  r.organizer = o; return done;
}
// example reply lines for the listing, using the client's own open numbers
function examples(openD, openQ) { // arrays of 1-based numbers
  const ex = [];
  if (openD[0]) ex.push(`D${openD[0]} attached`);
  if (openD[1]) ex.push(`D${openD[1]} don't have one this year`);
  if (openQ[0]) ex.push(`Q${openQ[0]} Yes – (your explanation)`);
  if (openQ[1]) ex.push(`Q${openQ[1]} No`);
  return ex;
}
// personal information from the questionnaire (birth dates, ID, bank): filled in where blank; differences are listed for review
const INFO_LABEL = { tp_dob: "Taxpayer date of birth", sp_dob: "Spouse date of birth", tp_dl_num: "Taxpayer ID number", sp_dl_num: "Spouse ID number", tp_dl_state: "Taxpayer ID state", sp_dl_state: "Spouse ID state",
  tp_dl_issue: "Taxpayer ID issue date", sp_dl_issue: "Spouse ID issue date", tp_dl_exp: "Taxpayer ID expiration", sp_dl_exp: "Spouse ID expiration", phone: "Phone", email: "Email", addr: "Street address", city: "City", state: "State", zip: "ZIP",
  dd_routing: "Direct deposit routing #", dd_account: "Direct deposit account #", dd_type: "Account type" };
function applyInfo(r, info, src) {
  r.data = { ...(r.data || {}) }; const filled = [], diff = []; const aiKeys = new Set(r.ai?.fields || []);
  for (const [k, v] of Object.entries(info || {})) {
    if (!INFO_LABEL[k] || v === "" || v == null) continue; const cur = r.data[k];
    if (cur === undefined || cur === "" || aiKeys.has(k)) { if (cur !== v) { r.data[k] = v; aiKeys.add(k); filled.push(INFO_LABEL[k]); } }
    else if (String(cur).trim().toLowerCase() !== String(v).trim().toLowerCase()) diff.push(`${INFO_LABEL[k]}: ${src} shows a different value than the one entered by hand – not changed.`);
  }
  if (filled.length) r.ai = { ...(r.ai || {}), fields: [...aiKeys], reviewed: false, at: Date.now() };
  if (diff.length) r.aiConflicts = [...(r.aiConflicts || []), ...diff].slice(-40);
  return { filled, diff };
}
// stage personal details read from a scanned ID / check for the preparer's approval (nothing on the return changes)
function stageInfo(r, info, docId, src) {
  const staged = []; r.review = [...(r.review || [])];
  for (const [k, v] of Object.entries(info || {})) {
    if (!INFO_LABEL[k] || v === "" || v == null) continue; const cur = (r.data || {})[k];
    if (cur !== undefined && cur !== "" && String(cur).trim().toLowerCase() === String(v).trim().toLowerCase()) continue;
    if (r.review.some((e) => e.docId === docId && e.key === k && String(e.value) === String(v) && e.status !== "rejected")) continue;
    r.review.push({ id: "e" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7), docId, key: k, value: v, box: `${INFO_LABEL[k]} (${src})`, status: "pending", at: Date.now(), src: "scan" });
    staged.push(INFO_LABEL[k]);
  }
  return { staged };
}
module.exports = { applyInfo, stageInfo, INFO_LABEL, examples, strip, codes, parse, readWithAI, apply, qDone };
