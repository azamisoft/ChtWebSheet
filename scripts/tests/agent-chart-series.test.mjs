// A chart of some columns of a table. A chart operation could only draw its whole
// rectangle: asked online on 2026-12-29 for a bar chart of a table with unit price,
// quantity and amount, the CWS Agent titled it "amount by product", the page drew all
// three columns, and the final review refused the result. "seriesColumns" names the
// columns of the range that are drawn; the labels stay the first column of the range.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("createChart draws only the columns named in seriesColumns", async (t) => {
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
    operations.applyOps([{ type: "setRange", sheetName, top: 2, left: 1, bottom: 7, right: 4, values: [
      ["商品名", "単価", "数量", "金額"], ["ぶどう", 450, 3, 1350], ["もも", 300, 4, 1200], ["なし", 200, 6, 1200],
      ["りんご", 120, 10, 1200], ["みかん", 80, 25, 2000]] }]);
    const charts = () => (sheet().images || []).filter((image) => image.chart);
    const draw = (more) => {
      const before = charts().length;
      try {
        operations.applyOps([{ type: "createChart", sheetName, range: "A2:D7", chartType: "column", title: "商品別金額", targetCell: "F2", ...more }]);
      } catch (error) {
        return { error: String(error?.message || error), added: charts().length - before };
      }
      const chart = charts().at(-1).chart;
      return { added: charts().length - before, type: chart.type, title: chart.title, labels: chart.labels, sourceRange: chart.sourceRange,
        series: chart.series.map((series) => [series.name, series.values, series.valuesRef, series.nameRef]) };
    };
    const says = window.ChtWebSheetAgentRuntime.operations.chartSeriesColumns;
    const all = draw({});
    const amount = draw({ seriesColumns: ["D"] });
    const two = draw({ seriesColumns: [4, "b"] });
    const pie = draw({ chartType: "pie", seriesColumns: ["D"] });
    const labelColumn = draw({ seriesColumns: ["A", "D"] });
    const onlyLabels = draw({ seriesColumns: ["A"] });
    const outside = draw({ seriesColumns: ["F"] });
    const twoInPie = draw({ chartType: "pie", seriesColumns: ["B", "D"] });
    const empty = draw({ seriesColumns: [] });
    // A value of the drawn column changes: the chart follows its own column.
    operations.applyOps([{ type: "setCell", sheetName, row: 3, col: 4, value: 9999 }]);
    const followed = charts()[1].chart.series.map((series) => series.values[0]);
    return { says, all, amount, two, pie, labelColumn, onlyLabels, outside, twoInPie, empty, followed };
  });

  const names = (drawn) => drawn.series.map(([name]) => name);
  // The Agent hands the field only to a page that says it reads it.
  assert.equal(seen.says, true);
  assert.deepEqual(names(seen.all), ["単価", "数量", "金額"], JSON.stringify(seen.all));
  assert.deepEqual(names(seen.empty), ["単価", "数量", "金額"], "an empty list names no column");
  assert.deepEqual(names(seen.amount), ["金額"], JSON.stringify(seen.amount));
  assert.deepEqual(seen.amount.series[0][1], [1350, 1200, 1200, 1200, 2000]);
  assert.match(seen.amount.series[0][2], /\$D\$3:\$D\$7$/, "the series reads its own column");
  assert.match(seen.amount.series[0][3], /\$D\$2$/, "and takes its name from that column's header");
  assert.deepEqual(seen.amount.labels, ["ぶどう", "もも", "なし", "りんご", "みかん"], "the labels stay the first column of the range");
  assert.equal(seen.amount.title, "商品別金額");
  assert.equal(seen.amount.sourceRange, "A2:D7");
  assert.deepEqual(names(seen.two), ["単価", "金額"], "letters and numbers, in column order");
  assert.deepEqual([seen.pie.type, names(seen.pie)], ["pie", ["金額"]], "a pie of the named column, not of the first one");
  for (const [what, refused] of [["the label column", seen.labelColumn], ["a column outside the range", seen.outside], ["two columns in a pie", seen.twoInPie]]) {
    assert.ok(refused.error, `${what} was drawn: ${JSON.stringify(refused)}`);
    assert.equal(refused.added, 0, `${what} left a chart behind`);
  }
  assert.match(seen.labelColumn.error, /系列として描けるのは 1 列/);
  // Named columns that give no series are said as such, not as a range without numbers.
  assert.match(seen.onlyLabels.error, /系列に指定した 1 列のうち、系列として描けるのは 0 列/);
  assert.equal(seen.onlyLabels.added, 0);
  assert.match(seen.outside.error, /グラフ範囲内の列/);
  assert.deepEqual(seen.followed, [9999], "a chart of one column follows that column");
});
