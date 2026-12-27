// Optional, single-machine revision store. Serve behind a same-origin HTTPS
// proxy. No account, access key, workbook or database is bundled with CWS.
import { createServer } from "node:http";
import { DatabaseSync } from "node:sqlite";
import { readFileSync } from "node:fs";
import { pathToFileURL } from "node:url";
import { createHash } from "node:crypto";
const digest = (text) => createHash("sha256").update(text).digest("hex");
const key = /^[\w-]{1,96}$/;
function check(ok, status = 400) {
  if (!ok) throw Object.assign(new Error("Rejected"), { status });
}
function validValue(value) {
  return (
    value === null ||
    typeof value === "boolean" ||
    Number.isFinite(value) ||
    (typeof value === "string" &&
      value.length <= 32767 &&
      !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(value))
  );
}
function sessionIndex(accounts) {
  const byKey = new Map(),
    users = new Set();
  for (const { user, token, rooms } of accounts) {
    const id = digest(token);
    if (
      typeof user !== "string" ||
      !key.test(user) ||
      !user ||
      users.has(user) ||
      byKey.has(id) ||
      !/^[\w-]{32,256}$/.test(token) ||
      Object.entries(rooms).some(([k, v]) => !key.test(k) || !["read", "edit", "owner"].includes(v))
    )
      throw Error("Invalid revision account");
    users.add(user);
    byKey.set(id, { user, rooms: new Map(Object.entries(rooms)) });
  }
  return byKey;
}
export function revisionServer({ accounts, filename }) {
  const index = sessionIndex(accounts);
  const db = new DatabaseSync(filename);
  db.exec(
    "PRAGMA busy_timeout=3000; CREATE TABLE IF NOT EXISTS revisions (room TEXT, sheet TEXT, address TEXT, version INTEGER, author TEXT NOT NULL, at TEXT NOT NULL, payload TEXT NOT NULL, restored INTEGER, request TEXT NOT NULL, intent TEXT NOT NULL, PRIMARY KEY(room,sheet,address,version), UNIQUE(author,request)) STRICT;",
  );
  const read = db.prepare(
    "SELECT version,author,at,payload,restored FROM revisions WHERE room=? AND sheet=? AND address=? AND version<=? ORDER BY version DESC LIMIT 51",
  );
  const prior = db.prepare(
    "SELECT room,sheet,address,version,intent FROM revisions WHERE author=? AND request=?",
  );
  const insert = db.prepare("INSERT INTO revisions VALUES(?,?,?,?,?,?,?,?,?,?)");
  function execute(account, op) {
    const { user, rooms } = account;
    const { room, sheet, row, col, before, base, request, restore, value } = op;
    const role = rooms.get(room);
    check(role, 403);
    check(
      typeof sheet === "string" && sheet.length > 0 && sheet.length <= 31 && !/[\u0000-\u001f]/.test(sheet),
    );
    check(
      Number.isInteger(row) &&
        row >= 1 &&
        row <= 1048576 &&
        Number.isInteger(col) &&
        col >= 1 &&
        col <= 16384,
    );
    const id = [room, sheet, row + ":" + col];
    if (op.action === "list") {
      check(before == null || (Number.isSafeInteger(before) && before > 0));
      const rows = read.all(...id, before ?? Number.MAX_SAFE_INTEGER);
      return {
        role,
        more: rows.length > 50,
        history: rows.slice(0, 50).map(({ payload, ...item }) => ({ ...item, value: JSON.parse(payload) })),
      };
    }
    check(role !== "read", 403);
    const reverting = op.action === "restore";
    check(reverting || op.action === "put");
    check(!reverting || role === "owner", 403);
    check(typeof request === "string" && key.test(request) && Number.isSafeInteger(base) && base >= 0);
    check(reverting ? Number.isSafeInteger(restore) && restore > 0 && restore <= base : validValue(value));
    const intent = digest(JSON.stringify([op.action, base, reverting ? restore : value]));
    db.exec("BEGIN IMMEDIATE");
    try {
      const seen = prior.get(user, request);
      if (seen) {
        check(
          seen.intent === intent && seen.room === room && seen.sheet === sheet && seen.address === id[2],
          409,
        );
        db.exec("COMMIT");
        return { version: seen.version };
      }
      const last = read.get(...id, Number.MAX_SAFE_INTEGER)?.version ?? 0;
      check(last === base, 409);
      const payload = reverting ? read.get(...id, restore)?.payload : JSON.stringify(value);
      check(payload !== undefined, 404);
      insert.run(
        ...id,
        last + 1,
        user,
        new Date().toISOString(),
        payload,
        reverting ? restore : null,
        request,
        intent,
      );
      db.exec("COMMIT");
      return { version: last + 1 };
    } catch (error) {
      db.exec("ROLLBACK");
      throw error;
    }
  }
  const server = createServer(async (req, res) => {
    res.setHeader("Content-Type", "application/json");
    res.setHeader("Cache-Control", "no-store");
    try {
      check(req.url === "/cws-revisions" && req.method === "POST", 404);
      const account = index.get(digest(/^Bearer ([\w-]+)$/.exec(req.headers.authorization || "")?.[1] || ""));
      check(account, 401);
      check(req.headers["content-type"] === "application/json", 415);
      let n = 0;
      const chunks = [];
      for await (const chunk of req) {
        n += chunk.length;
        check(n <= 256 * 1024, 413);
        chunks.push(chunk);
      }
      let op;
      try {
        op = JSON.parse(Buffer.concat(chunks).toString());
      } catch {
        check(false);
      }
      check(op && typeof op === "object");
      res.end(JSON.stringify(execute(account, op)));
    } catch (error) {
      res.statusCode = error.status || 500;
      res.end("{}");
    }
  });
  server.once("close", () => db.close());
  return server;
}
if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  process.umask(0o077);
  const config = JSON.parse(readFileSync(process.argv[2], "utf8"));
  revisionServer(config).listen(config.port ?? 8793, "127.0.0.1");
}
