// Roles & permissions — must match the page (src/8_access.js).
const PERMS = ["files.viewAll","returns.create","returns.edit","returns.delete","returns.assign","returns.finalize","returns.review","copies.generate",
  "clients.edit","clients.delete","clients.pii","clients.restricted","ai.use","teams.use","teams.post",
  "admin.users","admin.roles","admin.clients","admin.firm","admin.audit","data.export"];
const R = (ids) => Object.fromEntries(PERMS.map((k) => [k, ids === "*" || ids.includes(k)]));
const DEFAULT_ROLES = {
  administrator: { id: "administrator", name: "Administrator", locked: true, perms: R("*") },
  manager: { id: "manager", name: "Manager", perms: R(PERMS.filter((k) => k !== "admin.roles")) },
  reviewer: { id: "reviewer", name: "Reviewer", perms: R(["files.viewAll","returns.create","returns.edit","returns.finalize","returns.review","copies.generate","clients.edit","clients.pii","ai.use","teams.use","teams.post"]) },
  preparer: { id: "preparer", name: "Preparer", perms: R(["returns.create","returns.edit","copies.generate","clients.edit","clients.pii","ai.use","teams.use","teams.post"]) },
  dataentry: { id: "dataentry", name: "Data entry / Seasonal", perms: R(["returns.edit","ai.use","teams.use"]) },
  readonly: { id: "readonly", name: "Read-only", perms: R(["files.viewAll"]) },
};
const LEGACY = { Administrator: "administrator", Preparer: "preparer", Reviewer: "reviewer", Seasonal: "dataentry" };
const FINAL = ["Ready to file", "E-filed", "Mailed", "Accepted", "Paper filed"];
const PII_KEYS = ["tp_ssn", "sp_ssn", "ein", "tin", "dd_account", "dd_routing", "q_ippin_num", "tp_dl_num", "sp_dl_num"];
module.exports = { PERMS, DEFAULT_ROLES, LEGACY, FINAL, PII_KEYS };
