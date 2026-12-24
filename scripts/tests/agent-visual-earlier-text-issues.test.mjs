// What the Agent's display check counts when it is asked about an edit to
// existing content, in the real application. On the hosted run of 2026-12-24 a
// task that changed the text of one shape was refused because the label of
// another shape, left too low by an earlier task, did not hold its text. Given
// the workbook as it was before the task, the check sets aside text that did
// not fit then and is the same text in a box of the same size now.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("text that already did not fit before the task is not a finding of the check of an edit", async (t) => {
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

  const seen = await page.evaluate(async () => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0];
    const sheetName = sheet().name;
    const shape = (name) => sheet().images.find((image) => image.name === name);
    const long = "折り返して三行になる長い説明文です。行の高さは一行ぶんしかありません。折り返して三行になる長い説明文です。";
    const layout = async (options) => {
      const [image] = await operations.captureVisualEvidence([sheetName], null, options);
      const { issues, existing = null, checkedShapes, checkedCells } = image.textLayout;
      return { issues: issues.map(({ kind, name, text }) => ({ kind, name, text })), existing, checkedShapes, checkedCells,
        picture: image.width > 0 && image.dataUrl.startsWith("data:image/png") };
    };
    // What an earlier task left: a label one row high whose text needs more, a
    // box that holds its text, a wrapped cell in a row of one line, and a
    // formula cell with the same fault.
    operations.applyOps([
      { type: "addShape", sheetName, shapeType: "rectangle", range: "B2:D4", text: "クライアント", name: "client" },
      { type: "addShape", sheetName, shapeType: "rectangle", range: "H2:J4", text: "サーバー", name: "server" },
      { type: "addShape", sheetName, shapeType: "textBox", range: "E2:G2", text: "HTTPS", name: "https-label" },
      { type: "setCell", sheetName, row: 9, col: 1, value: long },
      { type: "setCell", sheetName, row: 11, col: 1, value: `=REPT("${long.slice(0, 12)}",6)` },
      { type: "setStyle", sheetName, range: "A9:A11", style: { wrapText: true } },
      { type: "setRowHeight", sheetName, row: 9, height: 20 },
      { type: "setRowHeight", sheetName, row: 11, height: 20 },
    ]);
    const seen = { labelHeight: shape("https-label") ? Math.round(shape("https-label").ext?.height ?? -1) : null };
    seen.left = await layout(null);
    const before = operations.captureTaskWorkbook();
    seen.untouched = await layout({ baseline: before });
    // The task: another shape gets a new text, and a row goes in above the cells.
    operations.applyOps([
      { type: "setShapeText", sheetName, shapeId: shape("server").id, expectedText: "サーバー", text: "API サーバー" },
      { type: "insertRows", sheetName, row: 6, count: 1 },
    ]);
    seen.edited = await layout({ baseline: before });
    seen.editedWhole = await layout(null);
    // What the task itself gets wrong is a finding: its own text that does not
    // fit, and a second label with the fault of the first.
    operations.applyOps([
      { type: "setShapeText", sheetName, shapeId: shape("client").id, expectedText: "クライアント",
        text: "クライアント\n二行目\n三行目\n四行目\n五行目\n六行目" },
      { type: "addShape", sheetName, shapeType: "textBox", range: "E5:G5", text: "HTTPS", name: "https-label-2" },
    ]);
    seen.broken = await layout({ baseline: before });
    // The earlier label made higher by the task and still too low is the task's.
    sheet().images = sheet().images.filter((image) => image.name !== "https-label-2");
    const label = shape("https-label");
    seen.sameAgain = await layout({ baseline: before });
    label.ext = { ...label.ext, height: label.ext.height + 2 };
    seen.resized = await layout({ baseline: before });
    // A sheet the workbook did not have before the task is checked whole.
    seen.otherBook = await layout({ baseline: { sheets: [{ ...before.sheets[0], name: `${sheetName}-other` }] } });
    return seen;
  });

  const names = (list) => list.map((issue) => `${issue.kind}:${issue.name}`).sort();
  // The fixture is the hosted case: the label does not hold its text, the boxes do.
  assert.deepEqual(names(seen.left.issues), ["cell:R11C1", "cell:R9C1", "shape:https-label"], JSON.stringify(seen));
  assert.equal(seen.left.existing, null);
  assert.equal(seen.left.checkedShapes, 3);
  // Nothing changed yet: what can be told to be the same is set aside. What a
  // formula showed before the task cannot be, so its cell stays a finding.
  assert.deepEqual(names(seen.untouched.issues), ["cell:R11C1"], JSON.stringify(seen.untouched));
  assert.deepEqual(names(seen.untouched.existing), ["cell:R9C1", "shape:https-label"]);
  // After the task the cells stand one row lower and are the same findings as before.
  assert.deepEqual(names(seen.edited.issues), ["cell:R12C1"], JSON.stringify(seen.edited));
  assert.deepEqual(names(seen.edited.existing), ["cell:R10C1", "shape:https-label"]);
  assert.ok(seen.edited.picture && seen.edited.checkedShapes === 3 && seen.edited.checkedCells === seen.editedWhole.checkedCells);
  // Without the earlier workbook the check is of the whole sheet, as it was.
  assert.deepEqual(names(seen.editedWhole.issues), ["cell:R10C1", "cell:R12C1", "shape:https-label"]);
  assert.equal(seen.editedWhole.existing, null);
  // The task's own faults are findings; one earlier label accounts for one label now.
  assert.deepEqual(names(seen.broken.issues), ["cell:R12C1", "shape:client", "shape:https-label-2"], JSON.stringify(seen.broken));
  assert.deepEqual(names(seen.broken.existing), ["cell:R10C1", "shape:https-label"]);
  assert.deepEqual(names(seen.sameAgain.existing), ["cell:R10C1", "shape:https-label"]);
  assert.deepEqual(names(seen.resized.issues), ["cell:R12C1", "shape:client", "shape:https-label"], JSON.stringify(seen.resized));
  assert.deepEqual(names(seen.resized.existing), ["cell:R10C1"]);
  assert.deepEqual(names(seen.otherBook.issues), ["cell:R10C1", "cell:R12C1", "shape:client", "shape:https-label"]);
  assert.equal(seen.otherBook.existing, null);
});
