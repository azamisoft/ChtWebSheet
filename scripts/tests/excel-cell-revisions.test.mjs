import test from "node:test";
import assert from "node:assert/strict";
import { once } from "node:events";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { randomUUID } from "node:crypto";
import { revisionServer } from "../workbook-revisions.mjs";
import { session } from "./helpers/excel-session.mjs";
import { fixture, tick } from "./helpers/excel-object-scenarios.mjs";
import JSZip from "jszip";
const accounts = ["owner", "edit", "read"].map((user) => ({
  user,
  token: randomUUID(),
  rooms: { project: user },
}));
const scope = { room: "project", sheet: "Sales", row: 2, col: 2 };
async function service(t) {
  const dir = await mkdtemp(join(tmpdir(), "cws-versions-"));
  t.after(() => rm(dir, { force: true, recursive: true }));
  async function start() {
    const server = revisionServer({ accounts, filename: join(dir, "history.db") });
    server.listen(0, "127.0.0.1");
    await once(server, "listening");
    const stop = () => (!server.listening ? Promise.resolve() : new Promise((r) => server.close(() => r())));
    t.after(stop);
    const url = "http://127.0.0.1:" + server.address().port + "/cws-revisions";
    const post = (who, body = {}) =>
      fetch(url, {
        method: "POST",
        headers: { "content-type": "application/json", authorization: "Bearer " + accounts[who]?.token },
        body: JSON.stringify({ action: "list", ...scope, ...body }),
      });
    return { url, post, stop };
  }
  return start;
}
test("Revision service • permissions, retry, concurrent writers, offline edits, restore and restart", async (t) => {
  const start = await service(t),
    { post, stop } = await start();
  assert.equal((await post(3)).status, 401);
  assert.equal((await post(0, { room: "other" })).status, 403);
  const edit = (base, value) => ({ action: "put", request: randomUUID(), base, value });
  assert.equal((await post(2, edit(0, 2))).status, 403);
  assert.equal((await post(1, edit(0, { formula: "=1" }))).status, 400);
  const first = edit(0, 0);
  assert.equal((await post(1, first)).status, 200);
  assert.equal((await post(1, first)).status, 200);
  assert.equal((await post(1, { ...first, value: false })).status, 409);
  const both = await Promise.all([post(0, edit(1, "a")), post(1, edit(1, "b"))]);
  assert.deepEqual(both.map((v) => v.status).sort(), [200, 409]);
  const restore = { action: "restore", request: randomUUID(), base: 2, restore: 1 };
  assert.equal((await post(1, restore)).status, 403);
  assert.equal((await post(0, restore)).status, 200);
  assert.equal((await post(1, edit(1, 15))).status, 409);
  await stop();
  const re = await start();
  const old = await (await re.post(2)).json();
  assert.equal(old.history.length, 3);
  assert.equal(old.history[0].value, 0);
  assert.equal(old.history[0].restored, 1);
  assert.equal(old.history[0].author, "owner");
  assert.equal((await (await re.post(0, { col: 3 })).json()).history.length, 0);
  for (let n = 3; n <= 51; n++) assert.equal((await re.post(0, edit(n, n))).status, 200);
  const page = await (await re.post(2)).json();
  assert.equal(page.more, true);
  assert.deepEqual(
    (await (await re.post(2, { before: page.history.at(-1).version - 1 })).json()).history.map(
      (r) => r.version,
    ),
    [2, 1],
  );
});
test("Two independent CWS sessions • live conflict, explicit apply and restore, no formula injection or token persistence", async (t) => {
  const { url } = await (await service(t))();
  const a = await session(t),
    b = await session(t);
  const xlsx = await fixture("widget");
  const attach = async (x, who) => {
    const p = x.p;
    await p.route("**/cws-revisions", async (route) => {
      const result = await route.fetch({ url });
      await route.fulfill({ response: result });
    });
    await x.open("local.xlsx", xlsx);
    await x.edit("B2", who ? "'＝test" : "12");
    await tick(p);
  };
  await attach(a, 0);
  await attach(b, 1);
  const connect = async (x, who) => {
    const p = x.p;
    await p.click("#workbookCompatibility");
    await p.click("#cellRevisions summary");
    await p.fill("#cellRevisions input[type=text]", "project");
    await p.fill("#cellRevisions input[type=password]", accounts[who].token);
    await p.click("#cellRevisions > button");
    await p
      .locator("#cellRevisions output")
      .filter({ hasText: /接続済み/ })
      .waitFor({ timeout: 5000 });
    assert.equal(await p.inputValue("#cellRevisions input[type=password]"), "");
  };
  const click = (x, what) =>
    x.p
      .locator('[data-revision="' + what + '"]')
      .last()
      .click();
  const wait = (x, version) =>
    x.p
      .locator("#cellRevisions output")
      .filter({ hasText: "v" + version })
      .waitFor({ timeout: 5000 });
  const close = (x) => x.p.click("#workbookCapabilities header button");
  await connect(a, 0);
  await connect(b, 1);
  await click(a, "share");
  await wait(a, 1);
  await b.p.locator("#cellRevisions output").filter({ hasText: "競合" }).waitFor({ timeout: 6500 });
  assert.equal(await b.grid("B2"), "＝test");
  await b.p.click("#cellRevisions div > button");
  await wait(b, 1);
  await click(b, "apply");
  await tick(b.p);
  assert.equal(await b.grid("B2"), "12");
  await b.edit("B2", "'=2+2");
  await connect(b, 1);
  await click(b, "share");
  await wait(b, 2);
  await close(b);
  await close(a);
  await connect(a, 0);
  await wait(a, 2);
  await click(a, "apply");
  await tick(a.p);
  assert.equal(await a.grid("B2"), "=2+2");
  const payload = await a.save("html");
  assert.ok(!payload.includes(accounts[0].token));
  const z = await JSZip.loadAsync(await a.save());
  assert.doesNotMatch(
    (await z.file("xl/worksheets/sheet1.xml").async("text")).match(/<c r="B2".*?<\/c>/)[0],
    /<f>/,
  );
  await connect(a, 0);
  await click(a, "restore");
  await wait(a, 3);
  await click(a, "apply");
  await tick(a.p);
  assert.equal(await a.grid("B2"), "12");
  assert.deepEqual([...a.errors, ...b.errors], []);
});
