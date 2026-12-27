// Moving a drawing in one list, in the real application: the lines follow the
// boxes they connect, and naming them in the same list is not a stale edit.
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";
import { cwsShapeRevision } from "../../src/modules/agent/existing-shape-model.js";

test("the Agent moves connected boxes and their lines in one list, and still refuses what somebody else changed", async (t) => {
  const server = await preview({
    logLevel: "error",
    preview: { host: "127.0.0.1", port: 0 },
    build: { outDir: process.env.CWS_DIST_DIR || "dist" },
  });
  t.after(() => server.close());
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
  await page.route(/^https?:/, (route) =>
    new URL(route.request().url()).origin === origin ? route.continue() : route.abort());
  await page.goto(origin);
  await page.waitForFunction(() => window.ChtWebSheetAgentRuntime?.state?.model?.sheets?.length > 0);

  // The page has no export of the revision; the test gives it the same function.
  await page.addScriptTag({ type: "module", content: (await readFile(new URL("../../src/modules/agent/existing-shape-model.js", import.meta.url), "utf8")) + "\nwindow.__revision = cwsShapeRevision;" });
  await page.waitForFunction(() => window.__revision);

  const apply = (ops) => page.evaluate((ops) => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheetName = state.model.sheets[0].name;
    try { operations.applyOps(ops.map((op) => ({ sheetName, ...op }))); return ""; } catch (error) { return String(error?.message || error); }
  }, ops);
  const read = async () => {
    const images = await page.evaluate(() => JSON.parse(JSON.stringify(window.ChtWebSheetAgentRuntime.state.model.sheets[0].images)));
    return Object.fromEntries(images.map((image) => [image.name, { image, edit: { type: "updateShape", shapeId: image.id, expectedRevision: cwsShapeRevision(image) } }]));
  };
  const box = (name, col) => ({ type: "addShape", name, shapeType: "rect", text: name, row: 2, col, width: 150, height: 40 });
  const line = (name, fromShape, toShape) => ({ type: "addShape", name, shapeType: "line", fromShape, toShape, fromSide: "right", toSide: "left" });
  assert.equal(await apply([box("a", 4), box("b", 8), box("c", 12), line("ab", "a", "b"), line("bc", "b", "c")]), "");

  const first = await read();
  assert.ok(first.ab.image.shape.connections.start && first.ab.image.shape.connections.end);
  const moved = (shapes, extra = {}) => Object.entries(shapes).map(([name, bounds]) => ({ ...first[name].edit, bounds, ...extra[name] }));
  // "bc" follows twice, with "b" and with "c", before the list comes to it.
  assert.equal(await apply(moved({ a: { left: 500 }, b: { left: 900 }, c: { left: 1300 }, ab: { top: 80 }, bc: { top: 80 } })), "");
  const second = await read();
  for (const name of ["a", "b", "c", "ab", "bc"]) assert.notEqual(second[name].edit.expectedRevision, first[name].edit.expectedRevision, name);
  for (const name of ["ab", "bc"]) assert.deepEqual(second[name].image.shape.connections, first[name].image.shape.connections);

  // Box, line, box: on the way the first box passes the second one, the line
  // turns round, and it is given its box while one end is still in the old
  // place. It ends up exactly where moving the boxes alone puts it. The boxes
  // of the lines are worked out from the gaps, without the margin of the stroke.
  const lines = await page.evaluate((add) => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const revisionOf = window.__revision;
    const result = {};
    for (const [sheetName, withLines] of [["boxes", false], ["both", true]]) {
      operations.applyOps([{ type: "addSheet", name: sheetName }, ...add.map((op) => ({ sheetName, ...op }))]);
      const sheet = state.model.sheets.find((item) => item.name === sheetName);
      const edit = Object.fromEntries(sheet.images.map((image) => [image.name, { type: "updateShape", sheetName, shapeId: image.id, expectedRevision: revisionOf(image) }]));
      const at = Object.fromEntries(sheet.images.map((image) => [image.name, operations && window.ChtWebSheetAgentRuntime.helpers.shapeEvidenceBounds(sheet, image)]));
      const by = 400, moved = (name) => ({ ...edit[name], bounds: { left: at[name].left + by } });
      const gap = (name, from, to) => ({ ...edit[name], bounds: { left: at[from].left + at[from].width + by, width: at[to].left - at[from].left - at[from].width } });
      operations.applyOps(withLines ? [moved("a"), gap("ab", "a", "b"), moved("b"), gap("bc", "b", "c"), moved("c")] : [moved("a"), moved("b"), moved("c")]);
      result[sheetName] = sheet.images.filter((image) => image.shape.connections).map((image) => ({ name: image.name,
        box: window.ChtWebSheetAgentRuntime.helpers.shapeEvidenceBounds(sheet, image), points: image.shape.points }));
    }
    return result;
  }, [...["a", "b", "c"].map((name, index) => ({ type: "addShape", name, shapeType: "rect", text: name, targetCell: `${"DHL"[index]}2`, width: 150, height: 40 })),
    line("ab", "a", "b"), line("bc", "b", "c")]);
  assert.equal(lines.boxes.length, 2);
  assert.ok(lines.boxes[0].box.left > 400 && lines.boxes[0].points.x1 < lines.boxes[0].points.x2);
  assert.deepEqual(lines.both, lines.boxes);

  // The line has been changed itself: what was read before is stale now.
  assert.match(await apply(moved({ ab: { top: 90 } })), /changed since it was read/);
  // A box has no such leave: only lines are moved by another shape's move.
  assert.match(await apply(moved({ a: { left: 520 } })), /changed since it was read/);

  // Somebody else recolours the line after it followed the box.
  assert.equal(await apply([{ ...second.a.edit, bounds: { left: 520 } }]), "");
  await page.evaluate((id) => { window.ChtWebSheetAgentRuntime.state.model.sheets[0].images.find((image) => image.id === id).shape.outlineColor = "#FF0000"; }, second.ab.image.id);
  assert.match(await apply([{ ...second.ab.edit, bounds: { top: 85 } }]), /changed since it was read/);
});
