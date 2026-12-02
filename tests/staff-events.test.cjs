const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const express = require("express");
const { createStaffEventsRouter } = require("../server/staff-events");
const users = [{ id: "owner", displayName: "Organiser" }, { id: "one", displayName: "Staff One" }, { id: "two", displayName: "Staff Two" }];
const event = { title: "Christmas meal", date: "2026-12-18", time: "18:30", location: "Preston", description: "Join us for dinner." };
async function fixture(run) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), "staff-events-"));
  const servers = [];
  async function start() {
    const app = express();
    app.use(express.json());
    // Test-only authentication; production uses the existing portal session middleware.
    app.use((req, _res, next) => { req.user = users.find(user => user.id === req.get("X-Test-User")); next(); });
    app.use("/api/staff-events", createStaffEventsRouter({ dataDir, canManage: user => user.id === "owner", getUsers: async () => users }));
    const server = app.listen(0, "127.0.0.1");
    await new Promise(resolve => server.once("listening", resolve));
    servers.push(server);
    return async (route = "", body, actor = "owner", method = body ? "POST" : "GET", headers = {}) => {
      const response = await fetch(`http://127.0.0.1:${server.address().port}/api/staff-events${route}`, { method, headers: { "Content-Type": "application/json", "X-Staff-Events": "1", "X-Test-User": actor, ...headers }, body: body === undefined ? undefined : JSON.stringify(body) });
      return { status: response.status, body: await response.json() };
    };
  }
  try { await run({ req: await start(), dataDir, start }); }
  finally { await Promise.all(servers.map(server => new Promise(resolve => server.close(resolve)))); await fs.rm(dataDir, { recursive: true, force: true }); }
}
test("only authenticated staff can read; only organiser can post, edit or cancel", () => fixture(async ({ req }) => {
  assert.equal((await req("", undefined, "")).status, 401);
  assert.equal((await req("", event, "one")).status, 403);
  assert.equal((await req("", event, "owner", "POST", { "X-Staff-Events": "" })).status, 403);
  assert.equal((await req("", event, "owner", "POST", { "Sec-Fetch-Site": "cross-site" })).status, 403);
  const { body: { id } } = await req("", event);
  assert.equal((await req(`/${id}`, { ...event, revision: 1 }, "one", "PUT")).status, 403);
  assert.equal((await req(`/${id}/cancel`, { revision: 1 }, "one")).status, 403);
  const staff = (await req("", undefined, "one")).body;
  assert.equal(staff.canManage, false);
  assert.equal(staff.events[0].people, undefined);
  assert.equal(staff.events[0].responses, undefined);
}));
test("responses use the signed-in identity, can change, survive restart and keep concurrent replies", () => fixture(async ({ req, start }) => {
  const { body: { id } } = await req("", event);
  const replies = await Promise.all([req(`/${id}/response`, { answer: "coming", revision: 1, userId: "two" }, "one", "PUT"), req(`/${id}/response`, { answer: "not-coming", revision: 1 }, "two", "PUT")]);
  replies.forEach(reply => assert.equal(reply.status, 200));
  assert.equal((await req("", undefined, "one")).body.events[0].myResponse, "coming");
  await req(`/${id}/response`, { answer: "not-coming", revision: 1 }, "one", "PUT");
  const restarted = await start();
  const saved = (await restarted()).body.events[0];
  assert.deepEqual(saved.counts, { coming: 0, "not-coming": 2, pending: 1 });
  assert.equal(saved.people.find(person => person.id === "one").response, "not-coming");
  assert.equal(saved.people.find(person => person.id === "two").response, "not-coming");
}));
test("edits retain replies, stale forms are rejected and cancellation blocks replies", () => fixture(async ({ req, dataDir }) => {
  const { body: { id } } = await req("", event);
  await req(`/${id}/response`, { answer: "coming", revision: 1 }, "one", "PUT");
  assert.equal((await req(`/${id}`, { ...event, title: "Updated dinner", revision: 1 }, "owner", "PUT")).status, 200);
  assert.equal((await req(`/${id}/response`, { answer: "coming", revision: 1 }, "two", "PUT")).status, 409);
  assert.equal((await req(`/${id}`, { ...event, revision: 1 }, "owner", "PUT")).status, 409);
  const saved = (await req()).body.events[0];
  assert.equal(saved.counts.coming, 1);
  assert.equal(saved.title, "Updated dinner");
  assert.equal((await req(`/${id}/cancel`, { revision: saved.revision })).status, 200);
  assert.equal((await req(`/${id}/response`, { answer: "coming", revision: 3 }, "two", "PUT")).status, 409);
  assert.equal((await req()).body.events[0].status, "cancelled");
  assert.ok((await fs.readdir(path.join(dataDir, "backups"))).some(name => name.startsWith("staff-events-")));
}));
test("invalid inputs and missing events are rejected without changing saved events", () => fixture(async ({ req }) => {
  for (const change of [{ title: " " }, { date: "2026-02-30" }, { time: "25:00" }, { description: "x".repeat(4001) }]) assert.equal((await req("", { ...event, ...change })).status, 400);
  assert.equal((await req()).body.events.length, 0);
  assert.equal((await req("/missing/response", { answer: "coming", revision: 1 }, "one", "PUT")).status, 404);
  const { body: { id } } = await req("", event);
  assert.equal((await req(`/${id}/response`, { answer: "maybe", revision: 1 }, "one", "PUT")).status, 400);
}));
test("a corrupt register is never silently replaced", () => fixture(async ({ req, dataDir }) => {
  const file = path.join(dataDir, "staff-events.local.json");
  await fs.writeFile(file, "broken-json");
  assert.equal((await req("", event)).status, 500);
  assert.equal(await fs.readFile(file, "utf8"), "broken-json");
}));
