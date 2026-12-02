const fs = require("node:fs");
const fsp = require("node:fs/promises");
const path = require("node:path");
const { Readable } = require("node:stream");
const { pipeline } = require("node:stream/promises");

// Serialize containers incrementally: the live store can be hundreds of MB.
// Never flatten the whole document into a string or UTF-8 buffer.
function* jsonTokens(value, ancestors = new Set(), key = "") {
  if (value && typeof value.toJSON === "function") value = value.toJSON(key);
  if (typeof value === "string") {
    yield '"';
    for (let offset = 0; offset < value.length;) {
      let end = Math.min(offset + 16384, value.length);
      const last = value.charCodeAt(end - 1);
      if (end < value.length && last >= 0xd800 && last <= 0xdbff) end--;
      yield JSON.stringify(value.slice(offset, end)).slice(1, -1);
      offset = end;
    }
    yield '"';
    return;
  }
  if (value === null || typeof value !== "object") {
    yield JSON.stringify(value) ?? "null";
    return;
  }
  if (ancestors.has(value)) throw new TypeError("Converting circular structure to JSON");
  ancestors.add(value);
  const array = Array.isArray(value);
  yield array ? "[" : "{";
  let separator = "";
  for (const entryKey of array ? value.keys() : Object.keys(value)) {
    const entry = value[entryKey];
    if (!array && ["undefined", "function", "symbol"].includes(typeof entry)) continue;
    yield separator;
    if (!array) yield `${JSON.stringify(entryKey)}:`;
    yield* jsonTokens(entry, ancestors, String(entryKey));
    separator = ",";
  }
  yield array ? "]" : "}";
  ancestors.delete(value);
}

function* jsonChunks(value) {
  let chunk = "";
  for (const token of jsonTokens(value)) {
    // Avoid splitting UTF-16 surrogate pairs between independently encoded chunks.
    if (chunk.length + token.length > 65536 && chunk) {
      yield chunk;
      chunk = "";
    }
    chunk += token;
  }
  if (chunk) yield chunk;
  yield "\n";
}

async function writeJsonFileAtomically(targetFile, value) {
  const directory = path.dirname(targetFile);
  const tempFile = path.join(directory, `.${path.basename(targetFile)}.${process.pid}.${require("node:crypto").randomUUID()}.tmp`);
  await fsp.mkdir(directory, { recursive: true });
  try {
    await pipeline(Readable.from(jsonChunks(value), { objectMode: false }), fs.createWriteStream(tempFile, { encoding: "utf8", flags: "wx" }));
    await fsp.rename(tempFile, targetFile);
  } finally {
    await fsp.rm(tempFile, { force: true });
  }
}

function toBackupStamp(date = new Date()) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  const seconds = String(date.getSeconds()).padStart(2, "0");
  return `${year}${month}${day}-${hours}${minutes}${seconds}`;
}

function sanitizeLabel(label) {
  return String(label || "backup")
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9-_]+/g, "-")
    .replace(/-+/g, "-")
    .replace(/^-|-$/g, "") || "backup";
}

async function pruneBackups(directory, prefix, keep = 20) {
  const entries = await fsp.readdir(directory, { withFileTypes: true });
  const matching = entries
    .filter((entry) => entry.isFile() && entry.name.startsWith(prefix))
    .map((entry) => entry.name)
    .sort()
    .reverse();
  const removals = matching.slice(keep);
  await Promise.all(removals.map((name) => fsp.unlink(path.join(directory, name))));
}

async function snapshotFile(sourceFile, label, keep = 20) {
  if (!sourceFile || !fs.existsSync(sourceFile)) return;
  const directory = path.join(path.dirname(sourceFile), "backups");
  await fsp.mkdir(directory, { recursive: true });
  const prefix = `${sanitizeLabel(label)}-`;
  const extension = path.extname(sourceFile) || ".json";
  const targetFile = path.join(directory, `${prefix}${toBackupStamp()}${extension}`);
  await fsp.copyFile(sourceFile, targetFile);
  await pruneBackups(directory, prefix, keep);
}

async function writeTextFileAtomically(targetFile, content) {
  const directory = path.dirname(targetFile);
  const tempFile = path.join(
    directory,
    `.${path.basename(targetFile)}.${process.pid}.${Date.now()}.tmp`
  );
  await fsp.mkdir(directory, { recursive: true });
  await fsp.writeFile(tempFile, content, "utf8");
  await fsp.rename(tempFile, targetFile);
}

module.exports = {
  snapshotFile,
  writeJsonFileAtomically,
  writeTextFileAtomically
};
