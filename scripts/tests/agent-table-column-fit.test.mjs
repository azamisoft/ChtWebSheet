// The fit the Agent's program adds for the columns of a table it has just made, in the
// real application: autoFitColumns with "growOnly" and the rows "top" to "bottom".
// Online on 2026-12-29 (22:59, 23:01) two new tables stood in columns of 64 px; the
// header 「電話番号」 was cut beside its filter button and the display check left the
// finished tables to the user as incomplete. The operations below are those of 22:59.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("the columns of a new table grow to its texts, and nothing else of the sheet changes", async (t) => {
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
    const first = state.model.sheets[0].name;
    const sheetOf = (name) => state.model.sheets.find((sheet) => sheet.name === name);
    const widths = (name, count) => Array.from({ length: count }, (unused, index) => sheetOf(name).columns[index]?.width ?? null);
    const issues = async (name) => {
      const [image] = await operations.captureVisualEvidence([name], null, null);
      return image.textLayout.issues.map(({ kind, name: cell, text, width, requiredWidth }) => ({ kind, cell, text, width, requiredWidth }));
    };
    const place = () => JSON.stringify([state.activeSheetIndex, state.selected, state.selectionRange]);
    const fit = (sheetName, left, right, top, bottom) => ({ type: "autoFitColumns", sheetName, left, right, growOnly: true, ...(top ? { top, bottom } : {}) });
    const seen = { capability: operations.growOnlyColumnFit };

    // 1. The task of 22:59, in a new sheet while the user looks at another.
    const table = [["会社名", "担当者", "電話番号"], ["株式会社サンプル商事", "山田 太郎", "03-0000-0001"], ["有限会社テスト工業", "佐藤 花子", "03-0000-0002"],
      ["サンプル物流株式会社", "鈴木 一郎", "03-0000-0003"], ["テストシステムズ株式会社", "高橋 美咲", "03-0000-0004"], ["株式会社サンプル企画", "田中 健", "03-0000-0005"]];
    operations.applyOps([{ type: "addSheet", name: "取引先" },
      { type: "setRange", sheetName: "取引先", top: 1, left: 1, bottom: 6, right: 3, values: table },
      { type: "createTable", sheetName: "取引先", top: 1, left: 1, bottom: 6, right: 3, hasHeaders: true },
      { type: "activateSheet", sheetName: first }]);
    seen.before = { issues: await issues("取引先"), widths: widths("取引先", 4) };
    operations.applyOps([{ type: "activateSheet", sheetName: first }]);
    const placeBefore = place();
    const result = operations.applyOps([fit("取引先", 1, 3, 1, 6)]);
    seen.applied = result.applied;
    seen.placeKept = place() === placeBefore;
    seen.after = { issues: await issues("取引先"), widths: widths("取引先", 4) };
    operations.applyOps([{ type: "activateSheet", sheetName: first }]);
    operations.applyOps([fit("取引先", 1, 3, 1, 6)]);
    seen.again = widths("取引先", 4);

    // 2. A table over a list that was there: the header row alone is read, a title
    // above it is not, and a column that is wider already stays as it is.
    operations.applyOps([{ type: "addSheet", name: "一覧" },
      { type: "setCell", sheetName: "一覧", row: 1, col: 1, value: "二〇二六年度 取引先別の連絡先と担当者の一覧（社内用）" },
      { type: "setRange", sheetName: "一覧", top: 3, left: 1, bottom: 5, right: 4, values: [["会社名", "担当者", "電話番号", "備考"], ["株式会社サンプル商事の東京第二営業所", "山田 太郎", "03-0000-0001", "至急"], ["有限会社テスト工業", "佐藤 花子", "03-0000-0002", ""]] },
      { type: "setColumnWidth", sheetName: "一覧", range: "B:B", width: 220 },
      { type: "createTable", sheetName: "一覧", top: 3, left: 1, bottom: 5, right: 4, hasHeaders: true },
      { type: "activateSheet", sheetName: first }]);
    seen.listBefore = { issues: await issues("一覧"), widths: widths("一覧", 4) };
    operations.applyOps([{ type: "activateSheet", sheetName: first }, fit("一覧", 1, 4, 3, 3)]);
    seen.listAfter = { issues: await issues("一覧"), widths: widths("一覧", 4) };

    // 3. Cells laid out another way ask for no width, a hidden column stays hidden and
    // as wide as it was.
    operations.applyOps([{ type: "addSheet", name: "書式" },
      { type: "setRange", sheetName: "書式", top: 1, left: 1, bottom: 2, right: 3, values: [["折り返して表示する長い見出し", "非表示の列の長い見出しです", "電話番号と内線番号"], ["a", "b", "c"]] },
      { type: "setStyle", sheetName: "書式", range: "A1", style: { wrapText: true } },
      { type: "hideColumns", sheetName: "書式", range: "B:B" },
      { type: "activateSheet", sheetName: first }, fit("書式", 1, 3, 1, 2)]);
    seen.styled = { widths: widths("書式", 3), hidden: sheetOf("書式").columns[1]?.hidden === true };

    // 4. A protected sheet that does not allow column formatting is left as it is, and
    // the list of operations still counts as applied; one that allows it is fitted.
    operations.applyOps([{ type: "addSheet", name: "保護" },
      { type: "setRange", sheetName: "保護", top: 1, left: 1, bottom: 2, right: 1, values: [["電話番号と内線番号"], ["03-0000-0001"]] },
      { type: "activateSheet", sheetName: first }]);
    sheetOf("保護").protection = { enabled: true, allowFormatColumns: false };
    seen.guarded = { applied: operations.applyOps([fit("保護", 1, 1, 1, 2)]).applied, widths: widths("保護", 1) };
    sheetOf("保護").protection = { enabled: true, allowFormatColumns: true };
    operations.applyOps([fit("保護", 1, 1, 1, 2)]);
    seen.allowed = widths("保護", 1);

    // 5. A drawing that begins in the columns stays where it is, so the columns do; a
    // chart right of the table moves with everything right of it.
    const drawn = (name, targetCell) => [{ type: "addSheet", name },
      { type: "setRange", sheetName: name, top: 1, left: 1, bottom: 3, right: 2, values: [["電話番号と内線番号", "金額"], ["03-0000-0001", 100], ["03-0000-0002", 200]] },
      { type: "createTable", sheetName: name, top: 1, left: 1, bottom: 3, right: 2, hasHeaders: true },
      { type: "addShape", sheetName: name, name: "枠", shapeType: "rect", text: "枠", targetCell, width: 120, height: 40 },
      { type: "activateSheet", sheetName: first }];
    operations.applyOps(drawn("図あり", "B6"));
    operations.applyOps([fit("図あり", 1, 2, 1, 3)]);
    seen.drawingInside = widths("図あり", 2);
    operations.applyOps(drawn("図は右", "E2"));
    const shape = () => sheetOf("図は右").images[0];
    const pixels = () => window.ChtWebSheetAgentRuntime.helpers.shapeEvidenceBounds(sheetOf("図は右"), shape()).left;
    const [anchor, leftBefore, widthsBefore] = [JSON.stringify(shape().tl), pixels(), widths("図は右", 2).map((width) => width ?? 64)];
    operations.applyOps([fit("図は右", 1, 2, 1, 3)]);
    seen.drawingRight = { widths: widths("図は右", 2), anchor, anchorKept: JSON.stringify(shape().tl) === anchor,
      moved: pixels() - leftBefore, grown: widths("図は右", 2).reduce((sum, width, index) => sum + width - widthsBefore[index], 0) };
    return seen;
  });

  assert.equal(seen.capability, true, "the page says that it reads the fit");

  // 1. Before: 64 px, and the check finds the header (22:59 was told the same, 78 px).
  assert.deepEqual(seen.before.widths.slice(0, 3).map((width) => width ?? 64), [64, 64, 64]);
  assert.deepEqual(seen.before.issues.map(({ cell, text }) => [cell, text]), [["R1C3", "電話番号"]]);
  assert.equal(seen.applied, 1);
  assert.equal(seen.placeKept, true, "the user's sheet and selection stay");
  assert.deepEqual(seen.after.issues, []);
  seen.after.widths.slice(0, 3).forEach((width, index) => assert.ok(width > 64 && width <= 640, `column ${index + 1}: ${width}`));
  assert.ok(seen.after.widths[2] >= seen.before.issues[0].requiredWidth - 6, JSON.stringify([seen.after.widths, seen.before.issues]));
  assert.ok(seen.after.widths[0] > seen.after.widths[1], "the longest company name asks for more than the longest person's name");
  assert.equal(seen.after.widths[3] ?? null, seen.before.widths[3] ?? null, "the column right of the table is not touched");
  assert.deepEqual(seen.again, seen.after.widths, "a second fit changes nothing");

  // 2. Only the header row was read.
  assert.deepEqual(seen.listBefore.issues.map(({ cell }) => cell), ["R3C3"]);
  assert.deepEqual(seen.listAfter.issues, []);
  // 「会社名」 with its button measures a pixel or so over 64: that, and no more.
  assert.ok((seen.listAfter.widths[0] ?? 64) < 80, "neither the title above nor the long name below widened column A: " + seen.listAfter.widths[0]);
  assert.equal(seen.listAfter.widths[1], 220, "a column that is wider stays");
  assert.ok(seen.listAfter.widths[2] > 64 && seen.listAfter.widths[2] < 110, String(seen.listAfter.widths[2]));

  // 3.
  assert.equal(seen.styled.widths[0] ?? 64, 64, "a wrapped header asks for no width");
  assert.equal(seen.styled.hidden, true);
  assert.equal(seen.styled.widths[1] ?? 64, 64, "a hidden column keeps its width");
  assert.ok(seen.styled.widths[2] > 64, "the plain header beside them is fitted");

  // 4.
  assert.equal(seen.guarded.applied, 1);
  assert.equal(seen.guarded.widths[0] ?? 64, 64, "a protected sheet keeps its columns");
  assert.ok(seen.allowed[0] > 64, "a protected sheet that allows column formatting is fitted");

  // 5.
  assert.deepEqual(seen.drawingInside.map((width) => width ?? 64), [64, 64], "with a drawing in the columns nothing moves");
  assert.ok(seen.drawingRight.widths[0] > 64, "a drawing further right does not stop the fit");
  assert.ok(seen.drawingRight.anchor && seen.drawingRight.anchor !== "null", "the drawing has a cell it stands on: " + seen.drawingRight.anchor);
  assert.equal(seen.drawingRight.anchorKept, true, "and stays on its cell");
  assert.ok(seen.drawingRight.grown > 0 && Math.abs(seen.drawingRight.moved - seen.drawingRight.grown) < 1, `it moved right with its cell, by what the columns grew: ${seen.drawingRight.moved} / ${seen.drawingRight.grown}`);
});
