const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const path = require("node:path");
const os = require("node:os");
const vm = require("node:vm");
const { execFile } = require("node:child_process");
const { promisify } = require("node:util");
const { writeJsonFileAtomically } = require("../server/backup-store");

test("streamed saves retain nested operational values and Unicode", async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "portal-store-"));
  try {
    const file = path.join(directory, "jobs.json");
    const shared = { text: "Signs £ é 🚚\n\"\\", boundary: "x".repeat(16383) + "🚚" + "é".repeat(70000) + "\ud800", missing: undefined };
    const store = { jobs: [shared, shared, null, undefined], wipBoard: { cards: [], count: NaN }, date: new Date("2026-12-02Z"), omit: undefined };
    await writeJsonFileAtomically(file, store);
    assert.deepEqual(JSON.parse(await fs.readFile(file, "utf8")), JSON.parse(JSON.stringify(store)));
    const circular = {}; circular.self = circular;
    await assert.rejects(writeJsonFileAtomically(file, circular), /circular/);
    assert.deepEqual(JSON.parse(await fs.readFile(file, "utf8")), JSON.parse(JSON.stringify(store)));
    assert.deepEqual(await fs.readdir(directory), ["jobs.json"]);
  } finally { await fs.rm(directory, { recursive: true, force: true }); }
});

test("a 250 MB save completes with a 96 MB JavaScript heap", async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), "portal-memory-"));
  try {
    const file = path.join(directory, "jobs.json");
    const script = `const {writeJsonFileAtomically}=require(${JSON.stringify(require.resolve("../server/backup-store"))});
      const row={description:'x'.repeat(1024*1024)};
      writeJsonFileAtomically(process.argv[1],{jobs:Array(250).fill(row)}).catch(e=>{console.error(e);process.exitCode=1});`;
    await promisify(execFile)(process.execPath, ["--max-old-space-size=96", "-e", script, file], { timeout: 60000 });
    assert.ok((await fs.stat(file)).size > 250 * 1024 * 1024);
  } finally { await fs.rm(directory, { recursive: true, force: true }); }
});

test("simultaneous cold reads share one load and wait for pending saves", async () => {
  const source = await fs.readFile(path.join(__dirname, "../server/index.js"), "utf8");
  const readStore = source.slice(source.indexOf("async function readStore()"), source.indexOf("async function loadBoardStore()"));
  let finishWrite;
  let loads = 0;
  const store = { jobs: [] };
  const context = vm.createContext({
    boardStoreWriteQueue: new Promise(resolve => { finishWrite = resolve; }),
    boardStoreCorruptionError: null, boardStoreReadPromise: null,
    getBoardStoreFileSignature: () => null, isBoardStoreCacheFresh: () => false,
    loadBoardStore: async () => { loads++; await new Promise(resolve => setTimeout(resolve, 10)); return store; }
  });
  vm.runInContext(readStore, context);
  const reads = Array.from({ length: 10 }, () => context.readStore());
  assert.equal(loads, 0);
  finishWrite();
  const results = await Promise.all(reads);
  assert.equal(loads, 1);
  results.forEach(result => assert.equal(result, store));
});
