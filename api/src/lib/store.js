// Document store: Cosmos DB (production) or in-memory (local tests).
// Every record: { id, coll, data, updatedAt, deleted }  — partition key /coll
const DRIVER = process.env.STORE_DRIVER || "cosmos";
let container = null;
async function cosmos() {
  if (container) return container;
  const { CosmosClient } = require("@azure/cosmos");
  const client = process.env.COSMOS_CONNECTION_STRING
    ? new CosmosClient(process.env.COSMOS_CONNECTION_STRING)
    : new CosmosClient({ endpoint: process.env.COSMOS_ENDPOINT, key: process.env.COSMOS_KEY });
  const { database } = await client.databases.createIfNotExists({ id: process.env.COSMOS_DATABASE || "powertax" });
  ({ container } = await database.containers.createIfNotExists({ id: process.env.COSMOS_CONTAINER || "items", partitionKey: { paths: ["/coll"] } }));
  return container;
}
const mem = new Map(); // key coll|id -> record
let clock = 0;
function stamp() { const t = Date.now(); clock = t > clock ? t : clock + 1; return clock; }

async function list(coll, since = 0) {
  if (DRIVER === "memory") return [...mem.values()].filter((r) => r.coll === coll && r.updatedAt > since);
  const c = await cosmos();
  const { resources } = await c.items.query({ query: "SELECT * FROM c WHERE c.coll = @coll AND c.updatedAt > @since", parameters: [{ name: "@coll", value: coll }, { name: "@since", value: since }] }, { partitionKey: coll }).fetchAll();
  return resources;
}
async function get(coll, id) {
  if (DRIVER === "memory") return mem.get(coll + "|" + id) || null;
  const c = await cosmos();
  try { const { resource } = await c.item(id, coll).read(); return resource || null; } catch (e) { if (e.code === 404) return null; throw e; }
}
async function put(coll, id, data) {
  const rec = { id, coll, data, updatedAt: stamp(), deleted: false };
  if (DRIVER === "memory") { mem.set(coll + "|" + id, rec); return rec; }
  const c = await cosmos(); await c.items.upsert(rec); return rec;
}
async function del(coll, id) {
  const rec = { id, coll, data: null, updatedAt: stamp(), deleted: true }; // tombstone so other browsers learn about the delete
  if (DRIVER === "memory") { mem.set(coll + "|" + id, rec); return rec; }
  const c = await cosmos(); await c.items.upsert(rec); return rec;
}
async function all(coll) { return (await list(coll, 0)).filter((r) => !r.deleted).map((r) => ({ ...r.data, id: r.id })); }
module.exports = { list, get, put, del, all, _mem: mem };
