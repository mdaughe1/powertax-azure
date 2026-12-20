// Email to and from clients through the firm's Microsoft 365 mailbox (Microsoft Graph, app-only):
// listings go out by email and the client's replies (and attachments) are read back every hour.
// Needs the Graph application permissions Mail.Send and Mail.Read (scripts/setup-teams.sh adds them) and the mailbox to use,
// set by an administrator (Administrator › Firm › Client connection) or MAIL_FROM in the app settings.
// Tip: limit the app to that one mailbox with an Exchange application access policy (README › Client connection).
const graph = require("./graph");
const enc = encodeURIComponent;
async function mailbox() { const w = await require("./drives").workspace(); return String(w.mailFrom || process.env.MAIL_FROM || "").trim(); }
async function configured() { return graph.configured() && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(await mailbox()); }
const addr = (list) => [...new Set((list || []).map((x) => String(x).trim().toLowerCase()).filter((x) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)))].map((a) => ({ emailAddress: { address: a } }));

// {to:[...], cc:[...], subject, html, attachments:[{name, buf, type}]}
async function send({ to, cc, subject, html, attachments = [] }) {
  const mb = await mailbox(); if (!mb) throw new Error("no mailbox is set for client email (Administrator › Firm › Client connection)");
  const toR = addr(to); if (!toR.length) throw new Error("the client has no email address");
  await graph.call(`/users/${enc(mb)}/sendMail`, { method: "POST", body: { saveToSentItems: true, message: { subject, body: { contentType: "HTML", content: html }, toRecipients: toR, ccRecipients: addr(cc),
    attachments: attachments.map((a) => ({ "@odata.type": "#microsoft.graph.fileAttachment", name: a.name, contentType: a.type || "application/octet-stream", contentBytes: a.buf.toString("base64") })) } } });
  return { from: mb, to: toR.map((x) => x.emailAddress.address) };
}
// messages received since `since` (ms), oldest first
async function inbox(since) {
  const mb = await mailbox();
  const f = `receivedDateTime ge ${new Date(since).toISOString()}`;
  return graph.all(`/users/${enc(mb)}/mailFolders/inbox/messages?$filter=${enc(f)}&$orderby=receivedDateTime&$top=50&$select=id,subject,from,receivedDateTime,body,hasAttachments,webLink`);
}
async function attachments(id) {
  const mb = await mailbox();
  return (await graph.all(`/users/${enc(mb)}/messages/${enc(id)}/attachments`)).filter((a) => a["@odata.type"] === "#microsoft.graph.fileAttachment" && !a.isInline && a.contentBytes)
    .map((a) => ({ name: a.name || "attachment", type: a.contentType || "", buf: Buffer.from(a.contentBytes, "base64") }));
}
async function reply(id, html) { const mb = await mailbox(); await graph.call(`/users/${enc(mb)}/messages/${enc(id)}/reply`, { method: "POST", body: { comment: html } }); }
// the client's own words: the reply without the quoted listing underneath
function replyText(html) {
  const t = String(html || "").replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, "").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|tr|li|h\d)>/gi, "\n").replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/\r/g, "");
  const cut = t.search(/\n\s*(-{2,}\s*Original Message|_{5,}|From:\s.+\n\s*(Sent|Date):|On .{5,120}wrote:|>\s)/i);
  return (cut > 0 ? t.slice(0, cut) : t).replace(/\n{3,}/g, "\n\n").trim();
}
module.exports = { mailbox, configured, send, inbox, attachments, reply, replyText };
