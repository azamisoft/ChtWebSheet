// A range that gets a look and then becomes a table keeps that look. In a design
// document generated on 2026-12-28 chapter 3 styled its header before createTable
// and chapter 4 after it: one table came out white on blue, the other light blue.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("createTable keeps a look that was written before it", async (t) => {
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

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const values = [["機能ID", "機能名"], ["F010", "入荷登録"], ["F020", "在庫照会"], ["F030", "受注引当"]];
    const at = (top) => ({
      write: { type: "setRange", sheetName, top, left: 1, bottom: top + 3, right: 2, values },
      table: { type: "createTable", sheetName, top, left: 1, bottom: top + 3, right: 2, hasHeaders: true, name: `T${top}` },
      head: { type: "setStyle", sheetName, top, left: 1, bottom: top, right: 2, style: { backgroundColor: "#ddebf7", color: "#1f3864", fontWeight: "700" } },
    });
    const look = (top) => [0, 1, 2, 3].map((n) => {
      const cell = sheet().cells[`${top + n}:1`] || {};
      return [cell.css?.backgroundColor || "", cell.css?.color || "", cell.css?.fontWeight || "", cell.borders?.top?.color || "", cell.borders?.top?.style || ""].join(" ").toLowerCase();
    });
    const a = at(1), b = at(11), c = at(21), d = at(31), e = at(41);
    operations.applyOps([a.write, a.head, a.table]);
    operations.applyOps([b.write, b.table, b.head]);
    operations.applyOps([c.write, c.table]);
    operations.applyOps([d.write, { ...d.head, style: { backgroundColor: "#ffffff", color: "#000000" } }, d.table]);
    operations.applyOps([e.write, { ...e.head, top: 42, bottom: 44, style: { backgroundColor: "#fff2cc" } },
      { type: "setBorders", sheetName, range: "A41:B44", preset: "all" }, e.table]);
    return { before: look(1), after: look(11), plain: look(21), white: look(31), rows: look(41) };
  });

  assert.deepEqual(seen.before, seen.after, "the order of setStyle and createTable makes no difference");
  assert.match(seen.before[0], /^#ddebf7 #1f3864 700/);
  assert.match(seen.before[2], /^#d9eaf7 /, "the rest gets the look of a table");
  assert.match(seen.plain[0], /^#4472c4 #ffffff 700 #9cc2e5/);
  assert.match(seen.plain[2], /^#d9eaf7 /);
  assert.match(seen.white[0], /^#4472c4 #ffffff 700/, "a white ground is no look of a header");
  assert.match(seen.rows[0], /^#4472c4 #ffffff 700 #000000/, "borders written before stay");
  assert.deepEqual(seen.rows.slice(1).map((row) => row.split(" ")[0]), ["#fff2cc", "#fff2cc", "#fff2cc"], "rows with a fill of their own are not banded");
});

// A table made here has the look of Excel's default style and carries its name
// (TableStyleMedium2). When a row is inserted the look is drawn again from that name:
// the name has to lead to the colours the table was given. CWS Agent online on
// 2026-12-29: after one inserted row a table had blue and green stripes.
test("a row inserted into a table made here is striped in the table's own colour", async (t) => {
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

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const values = [["商品名", "単価"], ["りんご", 120], ["みかん", 80], ["もも", 300], ["ぶどう", 450], ["合計", 950]];
    const fills = () => [1, 2, 3, 4, 5, 6, 7].map((row) => (sheet().cells[`${row}:1`]?.css?.backgroundColor || "").toLowerCase());
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 1, bottom: 6, right: 2, values },
      { type: "createTable", sheetName, top: 1, left: 1, bottom: 6, right: 2, hasHeaders: true, name: "Sales" },
    ]);
    const made = fills();
    operations.applyOps([{ type: "insertRows", sheetName, row: 4, count: 1 }]);
    return { made, inserted: fills(), style: sheet().tables[0].style, range: sheet().tables[0].range };
  });

  assert.equal(seen.style, "TableStyleMedium2");
  assert.deepEqual(seen.made, ["#4472c4", "", "#d9eaf7", "", "#d9eaf7", "", ""]);
  assert.equal(seen.range.bottom, 7, "the table has grown by the row");
  assert.deepEqual(seen.inserted, ["#4472c4", "", "#d9eaf7", "", "#d9eaf7", "", "#d9eaf7"], "every other row, in one colour");
});

// CWS Agent online on 2026-12-29: 「なし」の下にキウイを追加. The table counted the bold row of
// totals among its data, the row was inserted just above it, and the new item came out bold.
test("a row inserted into a table looks like the row above it; above the first data row, like the row below", async (t) => {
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

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const values = [["商品名", "単価", "数量", "金額"], ["りんご", 120, 10, "=B2*C2"], ["みかん", 80, 25, "=B3*C3"], ["なし", 200, 6, "=B4*C4"], ["合計", "", "=SUM(C2:C4)", "=SUM(D2:D4)"]];
    const look = (row) => ["1", "2"].map((col) => {
      const cell = sheet().cells[`${row}:${col}`] || {};
      return [cell.css?.fontWeight || "", cell.css?.color || "", cell.numFmt || ""].join("|");
    });
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 1, bottom: 5, right: 4, values },
      { type: "createTable", sheetName, top: 1, left: 1, bottom: 5, right: 4, hasHeaders: true, name: "Sales" },
      { type: "setStyle", sheetName, top: 5, left: 1, bottom: 5, right: 4, style: { fontWeight: "700" } },
      { type: "setStyle", sheetName, top: 2, left: 1, bottom: 2, right: 4, style: { color: "#C00000" } },
      { type: "setNumberFormat", sheetName, top: 4, left: 2, bottom: 4, right: 2, numFmt: "#,##0" },
    ]);
    const before = { first: look(2), last: look(4), totals: look(5) };
    // Just above the totals, as the task did; two rows in the middle; one above the first data row.
    operations.applyOps([{ type: "insertRows", sheetName, row: 5, count: 1 }]);
    const aboveTotals = { added: look(5), totals: look(6) };
    operations.applyOps([{ type: "insertRows", sheetName, row: 3, count: 2 }]);
    const middle = [look(3), look(4)];
    operations.applyOps([{ type: "insertRows", sheetName, row: 2, count: 1 }]);
    return { before, aboveTotals, middle, top: { added: look(2), first: look(3) }, range: sheet().tables[0].range };
  });

  assert.deepEqual(seen.before.totals, ["700||", "700||"]);
  assert.deepEqual(seen.aboveTotals.added, seen.before.last, "the item above, not the totals it pushed down");
  assert.deepEqual(seen.aboveTotals.totals, seen.before.totals);
  assert.deepEqual(seen.middle, [seen.before.first, seen.before.first], "each of two rows looks like the row above the first");
  assert.deepEqual(seen.top.added, seen.before.first, "above the first data row there is only the header: the row below gives the look");
  assert.deepEqual(seen.top.first, seen.before.first);
  assert.equal(seen.range.bottom, 9);
});

// A sort operation sorts the rows it names. A table is sorted only as a whole, so a range that
// names part of one is refused, with the rows a sort of that table covers. Online on 2026-12-29
// such a sort (A2:E5 in a table that reached row 6) was widened without a word: the totals row
// that the table held as its last data row went to the top, and its sums became #REF!.
test("a sort of part of a table is refused and says which rows a sort of the table covers", async (t) => {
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

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const values = [["商品名", "単価", "数量", "金額"], ["りんご", 120, 10, "=B2*C2"], ["みかん", 80, 25, "=B3*C3"], ["なし", 200, 6, "=B4*C4"], ["合計", "", "=SUM(C2:C4)", "=SUM(D2:D4)"]];
    const rows = (left = 1) => [1, 2, 3, 4, 5].map((row) => [sheet().cells[`${row}:${left}`]?.raw ?? "", sheet().cells[`${row}:${left + 2}`]?.raw ?? ""].join(" "));
    const sort = (top, left, bottom, right, keyCol) => {
      try {
        operations.applyOps([{ type: "sortRange", sheetName, top, left, bottom, right, keyCol, direction: "desc", hasHeader: false }]);
        return "";
      } catch (error) {
        return String(error?.message || error);
      }
    };
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 1, bottom: 5, right: 4, values },
      { type: "createTable", sheetName, top: 1, left: 1, bottom: 5, right: 4, hasHeaders: true, name: "Stock" },
      // The same rows beside it, in no table.
      { type: "setRange", sheetName, top: 1, left: 7, bottom: 5, right: 10, values: values.map((row) => row.map((value) => String(value).startsWith("=") ? "" : value)) },
    ]);
    const start = rows();
    const part = sort(2, 1, 4, 4, 3), afterPart = rows();
    const column = sort(2, 3, 5, 3, 3), afterColumn = rows();
    const plain = sort(2, 7, 4, 10, 9), afterPlain = rows(7);
    const whole = sort(2, 1, 5, 4, 3), afterWhole = rows();
    return { start, part, afterPart, column, afterColumn, plain, afterPlain, whole, afterWhole };
  });

  assert.match(seen.part, /テーブル「Stock」の一部（A2:D4）だけを並べ替えることはできません。.*全データ行 A2:D5 /);
  assert.deepEqual(seen.afterPart, seen.start, "nothing moved");
  assert.match(seen.column, /一部（C2:C5）/, "one column of its rows is a part of it too");
  assert.deepEqual(seen.afterColumn, seen.start);
  assert.equal(seen.plain, "");
  assert.deepEqual(seen.afterPlain, ["商品名 数量", "みかん 25", "りんご 10", "なし 6", "合計 "], "outside a table the named rows are sorted, and no others");
  assert.equal(seen.whole, "", "the data rows of the table are the whole table");
  assert.equal(seen.afterWhole[0], "商品名 数量");
  assert.equal(seen.afterWhole[2], "みかん 25");
});
