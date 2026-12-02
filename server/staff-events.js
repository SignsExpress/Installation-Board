const express = require("express");
const fs = require("node:fs/promises");
const path = require("node:path");
const { randomUUID } = require("node:crypto");
const { snapshotFile, writeTextFileAtomically } = require("./backup-store");

const fail = (status, message) => { throw Object.assign(new Error(message), { status }); };
function text(value, max, required = false) {
  if (value == null) value = "";
  if (typeof value !== "string" || value.length > max) fail(400, `Enter text of no more than ${max} characters.`);
  const result = value.trim();
  if (required && !result) fail(400, "An event title and date are required.");
  return result;
}
function details(body = {}) {
  const date = text(body.date, 10, true);
  const parsed = new Date(`${date}T12:00:00Z`);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date < "2000-01-01" || date > "2100-12-31" || !Number.isFinite(+parsed) || parsed.toISOString().slice(0, 10) !== date) fail(400, "Choose a valid event date.");
  const time = text(body.time, 5);
  if (time && !/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) fail(400, "Choose a valid event time.");
  return { title: text(body.title, 160, true), date, time, location: text(body.location, 300), description: text(body.description, 4000) };
}

function createStaffEventsRouter({ dataDir, canManage, getUsers }) {
  const router = express.Router();
  const file = path.join(dataDir, "staff-events.local.json");
  let pending = Promise.resolve();
  async function read() {
    try {
      const store = JSON.parse(await fs.readFile(file, "utf8"));
      if (!Array.isArray(store.events)) throw new Error("Invalid Staff Events store.");
      return store;
    } catch (error) { if (error.code === "ENOENT") return { events: [] }; throw error; }
  }
  function mutate(action) {
    const operation = pending.then(async () => {
      const store = await read();
      const result = action(store);
      await snapshotFile(file, "staff-events");
      await writeTextFileAtomically(file, JSON.stringify(store));
      return result;
    });
    pending = operation.catch(() => {});
    return operation;
  }
  const route = handler => (req, res, next) => Promise.resolve(handler(req, res)).catch(next);
  const find = (store, id) => store.events.find(event => event.id === id) || fail(404, "Event not found.");
  function checkRevision(event, revision) {
    if (event.revision !== revision) fail(409, "This event has changed. Refresh Staff Events and try again.");
  }
  router.use((req, res, next) => {
    res.set("Cache-Control", "private, no-store");
    if (!req.user?.id) return res.status(401).json({ error: "Sign in to see staff events." });
    if (!["GET", "HEAD", "OPTIONS"].includes(req.method) && (req.get("X-Staff-Events") !== "1" || req.get("Sec-Fetch-Site") === "cross-site")) return res.status(403).json({ error: "Open Staff Events in the portal to make changes." });
    next();
  });
  const manager = (req, _res, next) => { if (!canManage(req.user)) return next(Object.assign(new Error("Only the event organiser can manage events."), { status: 403 })); next(); };
  router.get("/", route(async (req, res) => {
    await pending;
    const store = await read();
    const manage = canManage(req.user);
    const users = await getUsers();
    const events = store.events.map(event => {
      const responses = event.responses || {};
      const people = users.map(user => ({ id: user.id, name: user.displayName, response: responses[user.id]?.answer || "pending" }));
      const counts = { coming: 0, "not-coming": 0, pending: 0 };
      people.forEach(person => { counts[person.response]++; });
      const { responses: _private, ...publicEvent } = event;
      return { ...publicEvent, myResponse: responses[req.user.id]?.answer || "pending", counts, ...(manage ? { people } : {}) };
    }).sort((a, b) => `${a.date}${a.time}`.localeCompare(`${b.date}${b.time}`));
    res.json({ canManage: manage, events });
  }));
  router.post("/", manager, route(async (req, res) => {
    const input = details(req.body);
    const event = await mutate(store => {
      if (store.events.length >= 500) fail(400, "The event register is full. Contact the portal administrator.");
      const now = new Date().toISOString();
      const event = { ...input, id: randomUUID(), revision: 1, status: "active", createdAt: now, updatedAt: now, createdBy: req.user.id, responses: {} };
      store.events.push(event);
      return event;
    });
    res.status(201).json({ id: event.id });
  }));
  router.put("/:id", manager, route(async (req, res) => {
    const input = details(req.body);
    await mutate(store => {
      const event = find(store, req.params.id);
      checkRevision(event, req.body.revision);
      if (event.status === "cancelled") fail(409, "Cancelled events cannot be edited.");
      Object.assign(event, input, { revision: event.revision + 1, updatedAt: new Date().toISOString() });
    });
    res.json({ ok: true });
  }));
  router.post("/:id/cancel", manager, route(async (req, res) => {
    await mutate(store => {
      const event = find(store, req.params.id);
      checkRevision(event, req.body.revision);
      event.status = "cancelled";
      event.revision++;
      event.updatedAt = new Date().toISOString();
    });
    res.json({ ok: true });
  }));
  router.put("/:id/response", route(async (req, res) => {
    const answer = req.body?.answer;
    if (!["coming", "not-coming"].includes(answer)) fail(400, "Choose Coming or Not coming.");
    await mutate(store => {
      const event = find(store, req.params.id);
      checkRevision(event, req.body.revision);
      if (event.status !== "active") fail(409, "This event has been cancelled.");
      event.responses ||= {};
      event.responses[req.user.id] = { answer, updatedAt: new Date().toISOString() };
    });
    res.json({ ok: true });
  }));
  router.use((error, _req, res, _next) => {
    if (!error.status) console.error("Staff Events failed.", error);
    res.status(error.status || 500).json({ error: error.status ? error.message : "Could not load or save Staff Events. Please try again." });
  });
  return router;
}
module.exports = { createStaffEventsRouter };
