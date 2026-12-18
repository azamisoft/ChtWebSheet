import { test } from "node:test";
import assert from "node:assert/strict";
import { session } from "./helpers/excel-session.mjs";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import {
  reportMatrix,
  initialLayout,
  itemKey,
  validLayout,
} from "../../src/modules/workbook/pivot-layout.js";
import { groupValue, isoDay } from "../../src/modules/workbook/pivot-analytics.js";
import { compileCalculation } from "../../src/modules/workbook/pivot-calculations.js";

const fields = ["Region", "Sales", "Date", "Cost"];
const records = [
  ["North", 10, "2024-01-10", 6],
  ["South", 30, "2024-04-30", 17],
  ["North", 20, "2025-01-02", 11],
  ["West", 40, "2025-02-28", 30],
  ["South", 50, "2025-04-01", 37],
];
const base = { ...initialLayout({ valueIndex: 1 }), values: [{ field: 1, op: "SUM" }] };
const matrix = (extra) => reportMatrix({ ...base, ...extra }, fields, records, (k) => k);
test("Grouped dates, decimal boundaries, manual sets and independent report filters", () => {
  assert.equal(isoDay(45292.75), "2024-01-01");
  assert.equal(isoDay("2024年2月29日"), "2024-02-29");
  assert.equal(isoDay("2025-02-29"), null);
  assert.equal(groupValue(-5, { kind: "number", step: 10, origin: 0 }), "-10 – <0");
  assert.equal(groupValue(0.3, { kind: "number", step: 0.1, origin: 0 }), "0.3 – <0.4");
  const dates = (kind) => matrix({ rows: [2], groups: { 2: { kind } } }).slice(1);
  assert.deepEqual(dates("quarter"), [
    ["2024 Q1", 10],
    ["2024 Q2", 30],
    ["2025 Q1", 60],
    ["2025 Q2", 50],
  ]);
  assert.deepEqual(dates("year"), [
    ["2024", 40],
    ["2025", 110],
  ]);
  assert.equal(dates("month")[3][0], "2025-02");
  const options = {
    groups: { 0: { kind: "custom", sets: [{ name: "Other", keys: ["North", "West"].map(itemKey) }] } },
    filters: { 0: ["North", "West"].map(itemKey) },
    timelines: { 2: { start: "2025-01-01", end: "2025-02-28", unit: "day" } },
  };
  assert.deepEqual(matrix(options).slice(1), [["Other", 60]]);
  assert.equal(matrix({ ...options, selections: { 0: [itemKey("South")] } })[1][0], "empty");
  assert.equal(validLayout({ ...base, ...options }, 4), true);
  assert.equal(
    validLayout({ ...base, timelines: { 2: { unit: "month", start: "2025-02-01", end: "2025-01-01" } } }, 4),
    false,
  );
});
test("Relative calculations compare matching members and exclude derived rows and totals", () => {
  const show = (show, extra = {}) =>
    matrix({ values: [{ field: 1, op: "SUM", show }], ...extra })
      .slice(1)
      .map((row) => row.slice(1));
  assert.deepEqual(show("rank"), [[3], [1], [2]]);
  assert.deepEqual(show("running"), [[30], [110], [150]]);
  assert.deepEqual(show("difference"), [[""], [50], [-40]]);
  assert.deepEqual(show("totalPct", { totals: { bottom: true } }), [[0.2], [80 / 150], [40 / 150], [1]]);
  const c = { columns: [2], groups: { 2: { kind: "year" } } };
  assert.deepEqual(show("rowPct", c)[0], [1 / 3, 2 / 3]);
  assert.deepEqual(show("columnPct", c)[0], [1 / 4, 2 / 11]);
  assert.deepEqual(show("yoy", c), [
    ["", 1],
    ["", 2 / 3],
    ["", ""],
  ]);
  const calc = compileCalculation("=([Sales]-[Cost])*2", fields);
  assert.equal(matrix({ values: [{ field: 1, op: "SUM", caption: "Profit", calc }] })[1][1], 26);
  const item = compileCalculation("[South]-[North]", ["North", "South"], true);
  assert.deepEqual(
    matrix({ items: [{ field: 0, caption: "Delta", calc: item }], totals: { bottom: true } }).slice(-2),
    [
      ["Delta", 50],
      ["Grand Total", 150],
    ],
  );
  for (const f of ["[Missing]", "[Sales] + alert(1)", "[Sales] /", "([Sales]", "[Cost][Sales]"])
    assert.throws(() => compileCalculation(f, fields));
  assert.equal(
    matrix({ values: [{ field: 1, op: "SUM", calc: compileCalculation("[Sales]/0", fields) }] })[1][1],
    "#DIV/0!",
  );
});
test("Field-level subtotal position, outline, repeated row labels and compact depth", () => {
  const cfg = { rows: [0, 2], groups: { 2: { kind: "year" } }, repeat: false };
  assert.deepEqual(matrix({ ...cfg, subtotals: { 0: { position: "above", op: "AVERAGE" } } }).slice(1, 4), [
    ["North Total", "", 15],
    ["North", "2024", 10],
    ["", "2025", 20],
  ]);
  assert.deepEqual(matrix({ ...cfg, subtotals: { 0: { position: "below", op: "SUM" } } })[3], [
    "North Total",
    "",
    30,
  ]);
  assert.deepEqual(matrix({ ...cfg, display: "outline" }).slice(1, 3), [
    ["North", "", ""],
    ["", "2024", 10],
  ]);
  assert.deepEqual(matrix({ ...cfg, display: "compact" })[2], ["\u20032024", 10]);
  assert.equal(matrix({ ...cfg, repeat: true })[2][0], "North");
});

async function capture(name, file) {
  if (!process.env.CWS_NATIVE_FIXTURE_DIR) return;
  const fs = await import("node:fs/promises");
  await fs.mkdir(process.env.CWS_NATIVE_FIXTURE_DIR, { recursive: true });
  await fs.writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/" + name + ".xlsx", file);
}
async function book(t, structured = false, dates = false) {
  const ctx = await session(t);
  const { p, open, grid } = ctx;
  const w = new ExcelJS.Workbook();
  const s = w.addWorksheet("Sales");
  if (structured)
    s.addTable({
      name: "MySales",
      ref: "A1",
      headerRow: true,
      columns: fields.map((name) => ({ name })),
      rows: structuredClone(records),
    });
  else s.addRows([fields, ...records]);
  if (dates) {
    w.properties.date1904 = true;
    records.forEach((r, i) => {
      const cell = s.getCell("C" + (i + 2));
      cell.value = dates === "mixed" && i % 2 ? r[2] : new Date(r[2] + "T11:00:00Z");
      cell.numFmt = "yyyy-mm-dd";
    });
  }
  if (structured === "composite")
    s.addTable({
      name: "Areas",
      ref: "G1",
      headerRow: true,
      columns: [{ name: "Region" }, { name: "Cost" }, { name: "Area" }],
      rows: records.map(([region, , , cost]) => [region, cost, [11, 30].includes(cost) ? "West" : "East"]),
    });
  if (structured === "related")
    s.addTable({
      name: "Areas",
      ref: "G1",
      headerRow: true,
      columns: [{ name: "Region" }, { name: "Area" }],
      rows: [
        ["North", "East"],
        ["South", "East"],
        ["West", "West"],
      ],
    });
  await open("sales.xlsx", await w.xlsx.writeBuffer());
  for (const key of structured === "composite"
    ? ["Region", "Cost"]
    : structured === "related"
      ? ["Region"]
      : []) {
    await p.click('[data-ribbon-tab="data"]');
    await p.click('[data-ribbon-command="data-relationships"]');
    await p.click('[data-data-dialog-action="relationship-new"]');
    for (const [side, index] of [
      ["source", 0],
      ["target", 1],
    ]) {
      await p.locator('[data-data-field="' + side + 'TableKey"]').selectOption({ index });
      await p.locator('[data-data-field="' + side + 'Column"]').selectOption(key);
    }
    await p.click('[data-data-dialog-action="relationship-ok"]');
    await p.click('[data-data-dialog="relationships"] [data-data-dialog-action="cancel"]');
  }
  const panel = p.locator("#pivotPanel");
  const tab = (i) => p.click('.sheet-tab[data-sheet-index="' + i + '"]');
  async function insert() {
    await p.locator('.sheet-cell[data-address="A1"]').first().click();
    const box = p.locator("#selectedCellLabel");
    await box.click();
    await box.fill("A1:D6");
    await box.press("Enter");
    await p.click('[data-ribbon-tab="insert"]');
    await p.click('[data-ribbon-command="insert-pivot-table"]');
    await panel.waitFor();
  }
  await insert();
  const check = async (map) => {
    assert.equal(await panel.locator(".pivot-alert").textContent(), "");
    for (const [addr, val] of Object.entries(map))
      if (val === "")
        assert.equal(
          await p
            .locator('.sheet-cell[data-address="' + addr + '"]')
            .evaluateAll((cells) =>
              cells.map((c) => c.querySelector(".cell-content")?.textContent || "").join(""),
            ),
          "",
          addr,
        );
      else assert.equal(await grid(addr), String(val), addr);
  };
  const tool = async (name) => {
    const d = panel.locator('[data-pivot-tools="' + name + '"]');
    if (!(await d.evaluate((e) => e.open))) await d.locator("summary").click();
    return d;
  };
  const add = async (i, zone) => {
    await panel
      .locator('.pivot-fields [data-field="' + i + '"]')
      .dragTo(panel.locator('[data-pivot-zone="' + zone + '"] .pivot-add'));
  };
  const option = (name) => panel.locator('[data-pivot-option="' + name + '"]');
  return { ...ctx, panel, check, insert, tab, tool, add, option };
}
test("Advanced panel edits calculations, filtered percentages, grouping, report layout and undo", async (t) => {
  const { p, panel, check, tool, add, option, tab, save, open, errors } = await book(t);
  await check({ C2: 30, C3: 80, C4: 40 });
  await add(0, "filters");
  await panel.locator('[data-report-filter="0"]').getByText("North").click();
  await check({ C2: 30, C3: "" });
  await panel.locator('[data-pivot-zone="filters"] .pivot-remove').click();
  await tool("show");
  await option("show-1").selectOption("totalPct");
  await check({ C2: "20.00%" });
  await option("show-1").selectOption("normal");
  const box = await tool("formulas");
  const calc = async (name, text) => {
    await box.locator("[data-pivot-input=name]").fill(name);
    await box.locator("[data-pivot-input=formula]").fill(text);
    await box.getByText("適用", { exact: true }).click();
  };
  await calc("Profit", "[Sales]-[Cost]");
  await check({ D1: "Profit", D2: 13 });
  await option("formulas").selectOption("calcItem");
  await calc("Delta", "[South]-[North]");
  await check({ A5: "Delta", C5: 50 });
  await p.keyboard.press("Control+z");
  await check({ A5: "", D2: 13 });
  await add(2, "rows");
  await tool("group");
  await option("group-2").selectOption("year");
  await check({ A2: "North", B2: 2024, E2: 4 });
  await tool("display");
  await option("subtotals-0").selectOption("below");
  await option("op-0").selectOption("AVERAGE");
  await check({ D4: 15 });
  await tab(0);
  const subtotalFile = await save();
  await capture("subtotal-field", subtotalFile);
  const subtotalZip = await JSZip.loadAsync(subtotalFile);
  assert.match(await subtotalZip.file("xl/pivotTables/pivotTable1.xml").async("text"), /avgSubtotal="1"/);
  await open("subtotal-field.xlsx", subtotalFile);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ D4: 15 });
  await tool("display");
  assert.equal(await option("op-0").inputValue(), "AVERAGE");
  await option("display").selectOption("compact");
  await check({ A2: "North", C3: 10 });
  await tab(0);
  for (const fmt of ["html", "xlsx"]) {
    const content = await save(fmt);
    if (fmt === "xlsx") await nativeDefinition("compact", content, /compact="1"/);
    await open("advanced." + fmt, content);
    await tab(1);
    await panel.waitFor();
    await check({ C3: 10 });
    await panel.locator("[data-pivot-refresh]").click();
    await check({ C3: 10 });
    assert.equal(await option("display").inputValue(), "compact");
    await tab(0);
  }
  assert.deepEqual(errors, []);
});
test("Timeline filters update a bound chart, sibling reports and saved Excel data", async (t) => {
  const { p, tab, panel, check, insert, option, open, save, errors } = await book(t);
  await tab(0);
  await insert();
  await panel.locator("[data-pivot-chart]").click();
  await p.locator(".sheet-image").first().waitFor();
  const chart = async () =>
    p
      .locator(".sheet-image")
      .first()
      .evaluate((el) => el.getAttribute("src") || el.querySelector("img")?.src || el.style.backgroundImage);
  const initial = await chart();
  assert.ok(initial);
  await p.click('[data-ribbon-tab="insert"]');
  await p.click('[data-ribbon-command="insert-timeline"]');
  await option("timeline").selectOption("2");
  await panel.locator("[data-pivot-tools=timeline]").getByText("+", { exact: true }).click();
  const line = panel.locator('[data-timeline="2"]');
  await line.getByText("2025-01", { exact: true }).click();
  await check({ C2: 20, A3: "" });
  assert.notEqual(await chart(), initial);
  await tab(1);
  await check({ C2: 20, A3: "" });
  await tab(0);
  const file = await save();
  const z = await JSZip.loadAsync(file);
  await capture("timeline", file);
  const xml = await z.file(/^xl\/charts\/chart.*xml$/)[0].async("text");
  assert.match(xml, /\$C\$2:\$C\$2|\$C\$2</);
  assert.equal(z.file(/^xl\/pivotTables\/pivotTable\d+.xml$/).length, 2);
  assert.equal(z.file(/^xl\/timelines\/timeline\d+.xml$/).length, 2);
  assert.equal(z.file(/^xl\/timelineCaches\/timelineCache\d+.xml$/).length, 1);
  const time = await z.file("xl/timelineCaches/timelineCache1.xml").async("text");
  assert.match(time, /selection startDate="2025-01-01T00:00:00" endDate="2025-02-01T00:00:00"/);
  assert.equal((time.match(/<pivotTable /g) || []).length, 2);
  assert.match(xml, /<c:pivotSource><c:name>\[[^\]]+\.xlsx\]PivotTable2!PivotTable2<\/c:name>/);
  for (const flag of [
    "dropZoneFilter",
    "dropZoneCategories",
    "dropZoneSeries",
    "dropZoneData",
    "dropZonesVisible",
  ])
    assert.ok(xml.includes("c14:" + flag + ' val="1"'), flag);
  // A third-party save can discard CWS metadata. Native parts must be sufficient.
  for (const f of z.file(/^xl\/worksheets\/sheet\d+.xml$/)) {
    const source = await f.async("text");
    z.file(
      f.name,
      source.replace(/<ext uri="\{939AC294-8328-4F28-ABB7-005F133E9D72\}"[^>]*>[\s\S]*?<\/ext>/g, ""),
    );
  }
  await open("timeline.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await tab(2);
  await check({ C2: 20 });
  const reopened = await chart();
  await panel.locator("[data-pivot-tools=timeline] summary").click();
  await line.getByText("解除", { exact: true }).click();
  await check({ C4: 40 });
  assert.notEqual(await chart(), reopened);
  await tab(1);
  await check({ C4: 40 });
  await tab(0);
  const again = await save();
  await capture("timeline-again", again);
  const saved = await JSZip.loadAsync(again);
  assert.doesNotMatch(await saved.file("xl/timelineCaches/timelineCache1.xml").async("text"), /<selection /);
  assert.equal(saved.file(/^xl\/timelineCaches\/timelineCache\d+.xml$/).length, 1);
  for (const f of saved.file(/^xl\/drawings\/drawing\d+.xml$/)) {
    const text = await f.async("text");
    assert.equal((text.match(/<tsle:timeslicer /g) || []).length, 1);
  }
  assert.deepEqual(errors, []);
});
test("Structured source follows appended rows and keeps Excel name binding", async (t) => {
  const { edit, tab, check, panel, open, save, errors } = await book(t, true);
  await tab(0);
  await edit("A7", "North");
  await edit("B7", "25");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C2: 55 });
  await tab(0);
  const file = await save();
  const z = await JSZip.loadAsync(file);
  await capture("dynamic", file);
  const xml = await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
  assert.match(xml, /worksheetSource[^>]+name="MySales"/);
  await open("table.xlsx", file);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C2: 55 });
  assert.deepEqual(errors, []);
});
test("Floating slicer moves and resizes, updates a chart and retains its style across HTML and XLSX", async (t) => {
  const { p, tab, panel, check, add, open, save, errors } = await book(t);
  await add(0, "slicers");
  await panel.locator('[data-slicer-dock="0"]').click();
  const card = panel.locator('[data-floating-slicer="0"]');
  const before = await card.boundingBox();
  const drag = async (selector, dx, dy) => {
    const r = await card.locator(selector).boundingBox();
    await p.mouse.move(r.x + 4, r.y + 4);
    await p.mouse.down();
    await p.mouse.move(r.x + 4 + dx, r.y + 4 + dy, { steps: 6 });
    await p.mouse.up();
  };
  await drag(".pivot-move", -60, 30);
  await drag(".pivot-size", 20, 26);
  await card.locator('[data-slicer-color="purple"]').click();
  const verify = async () => {
    const after = await card.boundingBox();
    assert.equal(after.x, before.x - 60);
    assert.equal(after.y, before.y + 30);
    assert.equal(after.width, before.width + 20);
    assert.equal(after.height, before.height + 26);
    assert.equal(await card.locator('[data-slicer-color="purple"]').getAttribute("aria-pressed"), "true");
  };
  await verify();
  await panel.locator("[data-pivot-chart]").click();
  const src = () =>
    p
      .locator(".sheet-image")
      .first()
      .evaluate((el) => el.getAttribute("src") || el.querySelector("img")?.src || el.style.backgroundImage);
  const initial = await src();
  await card.getByText("West").click();
  await check({ A2: "West", C2: 40, A3: "" });
  assert.notEqual(await src(), initial);
  if (process.env.CWS_PIVOT_SCREEN)
    await p.screenshot({ path: process.env.CWS_PIVOT_SCREEN + ".floating.png" });
  await tab(0);
  for (const fmt of ["html", "xlsx"]) {
    const file = await save(fmt);
    if (fmt === "xlsx") {
      await capture("floating", file);
      const z = await JSZip.loadAsync(file);
      assert.match(await z.file("xl/slicers/slicer1.xml").async("text"), /SlicerStyleLight5/);
    }
    await open("floating." + fmt, file);
    await tab(1);
    await card.waitFor();
    await verify();
    const prev = await src();
    await card.getByText("West").click();
    await check({ C3: 80 });
    assert.notEqual(await src(), prev);
    await card.getByText("West").click();
    await tab(0);
  }
  assert.deepEqual(errors, []);
});
test("Native percent measures survive reload and numeric and manual groups can be changed independently", async (t) => {
  const { tab, panel, check, tool, add, option, save, open, errors } = await book(t);
  await tool("show");
  await option("show-1").selectOption("totalPct");
  await check({ C2: "20.00%" });
  await tab(0);
  const file = await save();
  await capture("percent", file);
  const z = await JSZip.loadAsync(file);
  assert.match(await z.file("xl/pivotTables/pivotTable1.xml").async("text"), /showDataAs="percentOfTotal"/);
  await open("pct.xlsx", file);
  await tab(1);
  await tool("show");
  assert.equal(await option("show-1").inputValue(), "totalPct");
  await option("show-1").selectOption("normal");
  await check({ C2: 30 });
  const box = await tool("group");
  await option("group-0").selectOption("custom");
  await box.getByText("North", { exact: true }).click();
  await box.getByText("West", { exact: true }).click();
  await box.locator("[data-pivot-input=name]").fill("Combined");
  await box.getByText("適用", { exact: true }).click();
  await check({ A2: "Combined", C2: 70 });
  await add(1, "rows");
  await option("group-1").selectOption("number");
  await box.locator("[data-pivot-input=step]").fill("50");
  await box.locator('[data-group-field="1"]').getByText("適用", { exact: true }).click();
  await check({ B2: "0 – <50", D2: 70, B3: "0 – <50", B4: "50 – <100" });
  await tab(0);
  const grouped = await save();
  await capture("grouped", grouped);
  const groupedZip = await JSZip.loadAsync(grouped);
  const cache = await groupedZip.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
  assert.match(cache, /<discretePr count="3">/);
  assert.match(cache, /<rangePr [^>]+groupInterval="50"/);
  await open("grouped.xlsx", grouped);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ B2: "0 – <50", D2: 70, B3: "0 – <50", B4: "50 – <100" });
  assert.equal(await option("group-0").inputValue(), "custom");
  assert.equal(await option("group-1").inputValue(), "number");
  assert.deepEqual(errors, []);
});
test("Real Excel dates honor 1904 epochs, whole quarters and invalid intervals without modifying the result", async (t) => {
  const { panel, option, check, tool, errors } = await book(t, false, true);
  const d = await tool("timeline");
  assert.equal(await option("timeline").inputValue(), "2");
  await d.getByText("+", { exact: true }).click();
  await option("timeline-2").selectOption("quarter");
  await d.getByText("2025 Q1").click();
  await check({ C2: 20, C3: 40 });
  const start = d.locator("[data-pivot-input=start]"),
    end = d.locator("[data-pivot-input=end]");
  assert.equal(await start.inputValue(), "2025-01-01");
  assert.equal(await end.inputValue(), "2025-03-31");
  await start.fill("2025-05-01");
  await d.getByText("適用", { exact: true }).click();
  assert.ok(await panel.locator(".pivot-alert").textContent());
  await start.fill("2025-03-01");
  await d.getByText("適用", { exact: true }).click();
  await check({ A2: "該当なし" });
  await d.getByText("解除", { exact: true }).click();
  await check({ C2: 30, C4: 40 });
  assert.deepEqual(errors, []);
});

test("Reject incomplete saved measures, malformed calculations and orphaned field references", () => {
  for (const values of [
    [null],
    [{ field: 0, op: "SUM", calc: [{ ref: 3 }, "+"], caption: "Broken" }],
    [{ field: 1, op: "SUM", show: "rank", base: 4 }],
  ]) {
    assert.equal(validLayout({ ...base, values }, 4), false);
  }
  assert.equal(validLayout({ ...base, filters: { 4: [] } }, 4), false);
});
test("A copy made immediately after a table append follows subsequent appends and linked slicers", async (t) => {
  const { tab, edit, check, panel, add, errors } = await book(t, true);
  await tab(0);
  await edit("A7", "North");
  await edit("B7", "25");
  await tab(1);
  await panel.locator("[data-pivot-address]").fill("G1");
  await panel.locator("[data-pivot-copy]").click();
  await check({ I2: 55 });
  await edit("A8", "North");
  await edit("B8", "35");
  await tab(1);
  await add(0, "slicers");
  await panel.locator('[data-slicer="0"]').getByText("North").click();
  await check({ C2: 90, A3: "" });
  await tab(0);
  await check({ I2: 90, G3: "" });
  assert.deepEqual(errors, []);
});
test("Inserted source columns preserve calculated operands, timelines and field roles", async (t) => {
  const { tab, panel, p, check, tool, option, errors } = await book(t);
  const box = await tool("formulas");
  await box.locator("[data-pivot-input=name]").fill("Profit");
  await box.locator("[data-pivot-input=formula]").fill("[Sales]-[Cost]");
  await box.getByText("適用", { exact: true }).click();
  const line = await tool("timeline");
  await option("timeline").selectOption("2");
  await line.getByText("+", { exact: true }).click();
  await line.getByText("2024-04", { exact: true }).click();
  await check({ A2: "South", D2: 13 });
  await tab(0);
  await p.locator('.column-header[data-col="2"]').first().click({ button: "right" });
  await p.click('[data-cell-menu-action="insert-entire-column"]');
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ A2: "South", D2: 13 });
  await tool("timeline");
  await panel.locator('[data-timeline="3"]').getByText("2025-04", { exact: true }).click();
  await check({ A2: "South", D2: 13, C2: 50 });
  assert.deepEqual(errors, []);
});
test("Native calculated fields and items keep their field identities and formulas on refresh", async (t) => {
  const { panel, check, tool, option, save, tab, open, errors, edit } = await book(t);
  const form = await tool("formulas");
  async function add(name, formula) {
    await form.locator("[data-pivot-input=name]").fill(name);
    await form.locator("[data-pivot-input=formula]").fill(formula);
    await form.getByText("適用", { exact: true }).click();
  }
  await add("Profit", "[Sales]-[Cost]");
  await option("formulas").selectOption("calcItem");
  await add("Delta", "[South]-[North]");
  await check({ A5: "Delta", C5: 50, D5: 13, D2: 13 });
  await tab(0);
  async function inspect(name) {
    const file = await save();
    await capture(name, file);
    const z = await JSZip.loadAsync(file);
    const cache = await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
    assert.match(cache, /<cacheField name="Profit"[^>]+databaseField="0" formula="\(Sales-Cost\)"/);
    assert.match(cache, /<calculatedItem formula="\(Region\[South\]-Region\[North\]\)"/);
    assert.match(cache, /<s f="1" v="Delta"\/>/);
    const pivot = await z.file("xl/pivotTables/pivotTable1.xml").async("text");
    assert.match(pivot, /<item x="3" f="1"\/>/);
    assert.match(pivot, /<dataField [^>]*fld="4"/);
    return file;
  }
  await open("members.xlsx", await inspect("members"));
  await tab(1);
  await check({ A5: "Delta", D5: 13 });
  await tab(0);
  await edit("B2", "12");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C5: 48, D5: 11, D2: 15 });
  await tab(0);
  await inspect("members-again");
  assert.deepEqual(errors, []);
});
test("Native date grouping and 1904 timeline preserve date types, calendar selection and editability", async (t) => {
  const { tab, check, add, tool, option, save, open, panel, errors } = await book(t, false, true);
  await add(2, "rows");
  await tool("group");
  await option("group-2").selectOption("year");
  const d = await tool("timeline");
  await d.getByText("+", { exact: true }).click();
  await option("timeline-2").selectOption("quarter");
  await d.getByText("2025 Q1").click();
  await check({ B2: 2025, D2: 20, D3: 40 });
  await tab(0);
  const file = await save();
  await capture("calendar", file);
  const z = await JSZip.loadAsync(file);
  const xml = await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
  assert.match(xml, /<rangePr [^>]+groupBy="years"/);
  assert.match(xml, /<d v="2024-01-10T11:00:00"/);
  const pivot = await z.file("xl/pivotTables/pivotTable1.xml").async("text");
  const epoch = (Date.UTC(2025, 0, 1) - Date.UTC(1904, 0, 1)) / 86400000;
  assert.ok(pivot.includes('operator="greaterThanOrEqual" val="' + epoch + '"'));
  await open("calendar.xlsx", file);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ B2: 2025, D2: 20, D3: 40 });
  await tool("timeline");
  await d.getByText("2024 Q2").click();
  await check({ B2: 2024, D2: 30 });
  assert.deepEqual(errors, []);
});
test("Excel-native group caches stay separate, chart field button choices and unsupported formulas survive", async (t) => {
  const { check, tool, option, insert, tab, panel, save, open, errors } = await book(t);
  const form = await tool("formulas");
  await form.locator("[data-pivot-input=name]").fill("Profit");
  await form.locator("[data-pivot-input=formula]").fill("[Sales]-[Cost]");
  await form.getByText("適用", { exact: true }).click();
  await tab(0);
  await insert();
  await tool("group");
  await option("group-0").selectOption("custom");
  const box = panel.locator('[data-group-field="0"]');
  await box.getByText("North", { exact: true }).click();
  await box.getByText("West", { exact: true }).click();
  await box.locator("[data-pivot-input=name]").fill("NW");
  await box.getByText("適用", { exact: true }).click();
  await panel.locator("[data-pivot-chart]").click();
  await tab(0);
  const z = await JSZip.loadAsync(await save());
  const caches = z.file(/^xl\/pivotCache\/pivotCacheDefinition\d+.xml$/);
  assert.equal(caches.length, 2);
  const orig = await caches[0].async("text");
  assert.match(orig, /formula="\(Sales-Cost\)"/);
  const unsupported = orig.replace("(Sales-Cost)", "UNKNOWNFUNC(Sales-Cost,0)");
  z.file(caches[0].name, unsupported);
  const chart = z.file(/^xl\/charts\/chart.*xml$/)[0];
  const actual = await chart.async("text");
  assert.match(actual, /dropZoneData val="1"/);
  z.file(chart.name, actual.replace('dropZoneData val="1"', 'dropZoneData val="0"'));
  await open("external.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await tab(2);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ A2: "NW", C2: 70 });
  await tab(0);
  const out = await JSZip.loadAsync(await save());
  assert.equal(await out.file(caches[0].name).async("text"), unsupported);
  assert.match(await out.file(/^xl\/charts\/chart.*xml$/)[0].async("text"), /dropZoneData val="0"/);
  assert.equal(out.file(/^xl\/pivotCache\/pivotCacheDefinition\d+.xml$/).length, 2);
  assert.deepEqual(errors, []);
});

async function nativeDefinition(name, file, ...patterns) {
  await capture(name, file);
  const z = await JSZip.loadAsync(file);
  const part = z.file("xl/pivotTables/pivotTable1.xml");
  assert.ok(part, name + " lost pivot");
  const xml = await part.async("text");
  for (const re of patterns) assert.match(xml, re);
  return z;
}
test("P1B nested functions, dependent calculated items and refresh", async (t) => {
  const { panel, tool, option, save, open, tab, edit, check, errors } = await book(t);
  const form = await tool("formulas");
  async function calc(name, f) {
    await form.locator("[data-pivot-input=name]").fill(name);
    await form.locator("[data-pivot-input=formula]").fill(f);
    await form.getByText("適用", { exact: true }).click();
  }
  await calc("Profit", "ROUND(IFERROR(([Sales]-[Cost])*2,0),1)");
  await option("formulas").selectOption("calcItem");
  await calc("Delta", "[South]-[North]");
  await option("formulas").selectOption("calcItem");
  await calc("Derived", "ABS([Delta])+[North]");
  await check({ D2: 26, C5: 50, C6: 80, D6: 52 });
  await tab(0);
  const file = await save();
  const z = await nativeDefinition("dependent", file, /fld="4"/);
  const xml = await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
  assert.match(xml, /ROUND\(IFERROR/);
  assert.match(xml, /ABS\(Region\[Delta\]\)/);
  await open("dependent.xlsx", file);
  await edit("B3", "33");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C5: 53, C6: 83, D6: 58 });
  await panel.locator('[data-pivot-zone="values"] select').last().selectOption("AVERAGE");
  await check({ D2: 13, D6: 29 });
  await tab(0);
  const averaged = await save();
  const averagedZip = await JSZip.loadAsync(averaged);
  assert.match(
    await averagedZip.file("xl/pivotTables/pivotTable1.xml").async("text"),
    /<dataField [^>]*fld="4"[^>]*subtotal="average"/,
  );
  await open("average-calc.xlsx", averaged);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ D2: 13, D6: 29 });
  assert.deepEqual(errors, []);
});
test("P1B page filters, outline and value display modes survive native round trip", async (t) => {
  const { panel, tool, option, add, save, open, tab, check, errors } = await book(t);
  await add(2, "filters");
  await panel.locator('[data-report-filter="2"]').getByText("2024-01-10").click();
  await panel.locator('[data-report-filter="2"]').getByText("2024-04-30").click();
  await check({ C2: 10, C3: 30, C4: "" });
  await tool("display");
  await option("display").selectOption("outline");
  for (const [mode, re, result] of [
    ["rank", /pivotShowAs="rankDescending"/, 1],
    ["running", /showDataAs="runTotal"/, 40],
    ["runningPct", /pivotShowAs="percentOfRunningTotal"/, "100.00%"],
    ["parentRowPct", /pivotShowAs="percentOfParentRow"/, "75.00%"],
    ["parentColumnPct", /pivotShowAs="percentOfParentCol"/, "100.00%"],
    ["index", /showDataAs="index"/, 1],
    ["changePct", /showDataAs="percentDiff"/, "200.00%"],
  ]) {
    await tool("show");
    await option("show-1").selectOption(mode);
    await check({ C3: result });
    await tab(0);
    const file = await save();
    await nativeDefinition(mode, file, /axis="axisPage"/, /pageField fld="2"/, /outline="1"/, re);
    await open(mode + ".xlsx", file);
    await tab(1);
    await panel.locator("[data-pivot-refresh]").click();
    await check({ C3: result, C4: "" });
    assert.equal(await option("show-1").inputValue(), mode);
    assert.equal(await option("display").inputValue(), "outline");
  }
  assert.deepEqual(errors, []);
});
test("P1B year-quarter-month hierarchy with same-field slicer", async (t) => {
  const { panel, tool, option, add, save, open, tab, check, errors } = await book(t);
  await add(2, "rows");
  await tool("group");
  await option("group-2").selectOption("year");
  const levels = panel.locator('[data-period-levels="2"]');
  for (const level of ["quarter", "month"]) await levels.locator("input[value=" + level + "]").check();
  await add(2, "slicers");
  await panel.locator('[data-slicer="2"]').getByText("2024-01-10").click();
  await check({ F3: "", B2: 2024, C2: "2024 Q1", D2: "2024-01", F2: 10 });
  await tab(0);
  const file = await save();
  const z = await nativeDefinition("hierarchy", file, /rowFields count="4"/);
  assert.equal(z.file(/^xl\/slicers\/slicer\d+.xml$/).length, 1);
  await open("hierarchy.xlsx", file);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ B2: 2024, C2: "2024 Q1", D2: "2024-01", F2: 10, F3: "" });
  await panel.locator('[data-slicer="2"]').getByText("2024-01-10").click();
  await check({ F3: 20 });
  await tool("group");
  assert.equal(await levels.locator("input:checked").count(), 3);
  await tool("display");
  await option("subtotals-2").selectOption("below");
  await check({ F2: 10, F3: 10, F4: 10 });
  assert.deepEqual(errors, []);
});
test("P1B mixed date timeline reports disconnect independently and reconnect", async (t) => {
  const { panel, tool, option, save, open, tab, insert, check, errors } = await book(t, false, "mixed");
  await tab(0);
  await insert();
  const d = await tool("timeline");
  await option("timeline").selectOption("2");
  await d.getByText("+", { exact: true }).click();
  const connected = panel.locator('[data-timeline-connections="2"] input:enabled');
  await connected.uncheck();
  await d.getByText("2024-04", { exact: true }).click();
  await check({ A2: "South", C2: 30, C3: "" });
  await tab(1);
  await check({ C2: 30, C3: 80 });
  await tab(0);
  const isolated = await save();
  const separate = await JSZip.loadAsync(isolated);
  assert.equal(separate.file(/^xl\/timelines\/timeline\d+.xml$/).length, 1);
  await open("disconnected.xlsx", isolated);
  await tab(2);
  await tool("timeline");
  assert.equal(await connected.isChecked(), false);
  await connected.check();
  await tab(1);
  await check({ A2: "South", C2: 30, C3: "" });
  await tab(0);
  const file = await save();
  const z = await nativeDefinition("mixed-calendar", file);
  assert.equal(z.file(/^xl\/timelines\/timeline\d+.xml$/).length, 2);
  await open("mixed-calendar.xlsx", file);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ A2: "South", C2: 30, C3: "" });
  await tool("timeline");
  await connected.uncheck();
  await tab(0);
  const detached = await JSZip.loadAsync(await save());
  assert.equal(detached.file(/^xl\/timelines\/timeline\d+.xml$/).length, 1);
  const cache = await detached.file("xl/timelineCaches/timelineCache1.xml").async("text");
  assert.equal(cache.match(/<pivotTable /g)?.length, 1);
  assert.deepEqual(errors, []);
});
test("P1B chart field buttons change source filters and measures", async (t) => {
  const { p, panel, save, open, tab, check, errors } = await book(t);
  await panel.locator("[data-pivot-chart]").click();
  const row = p.locator("[data-pivot-button=rows]").first();
  await row.selectOption(itemKey("North"));
  await check({ C2: 30, A3: "" });
  await p.locator("[data-pivot-button=values][data-index='1']").first().selectOption("AVERAGE");
  await check({ C2: 15 });
  await tab(0);
  const file = await save();
  await nativeDefinition("chart-actions", file, /subtotal="average"/);
  await open("chart-actions.xlsx", file);
  await tab(1);
  await check({ C2: 15, A3: "" });
  await row.selectOption("");
  await check({ C2: 15, C3: 40 });
  assert.deepEqual(errors, []);
});

test("P1B joined dimension projects onto facts and rebinds after Excel export", async (t) => {
  const { panel, add, edit, save, open, tab, check, errors, prompts } = await book(t, "related");
  assert.equal(await panel.locator('.pivot-fields [data-field="5"]').textContent(), "Areas.Area");
  await add(5, "rows");
  await panel.locator("[data-pivot-zone=rows] .pivot-remove").first().click();
  await check({ A2: "East", C2: 110, A3: "West", C3: 40 });
  await tab(0);
  const file = await save();
  const z = await nativeDefinition("model-snapshot", file);
  assert.match(
    await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text"),
    /worksheetSource ref="A1:F6" sheet="CWS_ModelSnapshot_/,
  );
  assert.ok(prompts.length);
  await open("model.xlsx", file);
  await edit("H3", "West");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C2: 30, C3: 120 });
  await tab(0);
  await edit("G3", "North");
  await tab(1);
  assert.ok(await panel.locator(".pivot-alert").textContent());
  assert.equal(await panel.locator("[data-pivot-refresh]").isDisabled(), true);
  assert.deepEqual(errors, []);
});

test("P1B calculation dependencies, numeric summaries, errors, cycles and user order", () => {
  const names = ["North", "South", "Delta", "Percent"];
  const item = (caption, text) => ({ caption, field: 0, calc: compileCalculation(text, names, true) });
  const delta = item("Delta", "[South]-[North]"),
    percent = item("Percent", "IF([Delta]>0,ROUND([Delta]/[North],2),0)");
  assert.deepEqual(matrix({ items: [percent, delta] }).slice(-2), [
    ["Delta", 50],
    ["Percent", 1.67],
  ]);
  assert.equal(validLayout({ ...base, items: [item("Delta", "[Percent]"), percent] }, fields.length), false);
  const calc = compileCalculation("IFERROR([Sales]/0,MAX([Sales],[Cost]))", fields);
  assert.deepEqual(matrix({ values: [{ field: 1, caption: "Price", op: "AVERAGE", calc }] }).slice(1), [
    ["North", 15],
    ["South", 40],
    ["West", 40],
  ]);
  assert.throws(() => compileCalculation("ROUND([Sales])", fields));
});
test("P1B numeric bins remain dynamic when sliced on the same field", async (t) => {
  const { panel, add, edit, tool, option, save, open, tab, check, errors } = await book(t);
  await add(1, "rows");
  await panel.locator("[data-pivot-zone=rows] .pivot-remove").first().click();
  const grp = await tool("group");
  await option("group-1").selectOption("number");
  await grp.locator('[data-group-field="1"]').getByText("適用", { exact: true }).click();
  await add(1, "slicers");
  await tab(0);
  const file = await save();
  await nativeDefinition("numeric-slicer", file);
  await open("numeric.xlsx", file);
  await edit("B2", "19");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ A2: "10 – <20", C2: 19 });
  await tool("group");
  assert.equal(await option("group-1").inputValue(), "number");
  assert.deepEqual(errors, []);
});

test("Calendar comparison follows the previous year across parent levels without mixing regions or missing periods", () => {
  const layout = {
    ...base,
    rows: [0, 2],
    groups: { 2: { kind: "month", levels: ["year", "quarter", "month"] } },
    values: [{ field: 1, op: "SUM", show: "yoy", base: 2 }],
  };
  const rows = reportMatrix(layout, fields, [...records, ["North", 90, "2027-01-01", 3]], (k) => k);
  assert.deepEqual(
    rows.slice(1).map((r) => r.at(-1)),
    ["", 1, "", "", 2 / 3, ""],
  );
});
test("Contiguous annual comparisons stay editable after Excel reload", async (t) => {
  const { panel, add, tool, option, save, open, tab, check, errors } = await book(t, false, true);
  await add(2, "rows");
  await panel.locator("[data-pivot-zone=rows] .pivot-remove").first().click();
  await tool("group");
  await option("group-2").selectOption("year");
  await tool("show");
  await option("show-1").selectOption("yoy");
  await check({ C3: "175.00%" });
  await tab(0);
  const bytes = await save();
  await nativeDefinition("yoy", bytes, /showDataAs="percentDiff"/);
  await open("year.xlsx", bytes);
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C3: "175.00%" });
  assert.equal(await option("show-1").inputValue(), "yoy");
  assert.deepEqual(errors, []);
});

test("Refreshing linked slicers drops retired members without widening the other selected values", async (t) => {
  const { panel, add, insert, save, open, tab, edit, check, errors } = await book(t);
  await tab(0);
  await insert();
  await add(0, "slicers");
  for (const name of ["North", "West"])
    await panel.locator('[data-slicer="0"]').getByText(name, { exact: true }).click();
  await tab(0);
  await edit("A5", "Central");
  await tab(2);
  await panel.locator("[data-pivot-refresh]").click();
  for (const i of [1, 2]) {
    await tab(i);
    await check({ A2: "North", C2: 30, A3: "" });
  }
  await tab(0);
  const bytes = await save();
  const z = await JSZip.loadAsync(bytes);
  assert.equal(z.file(/^xl\/pivotTables\/pivotTable\d+.xml$/).length, 2);
  await open("linked.xlsx", bytes);
  for (const i of [1, 2]) {
    await tab(i);
    await check({ A2: "North", C2: 30, A3: "" });
    assert.equal(await panel.locator('[data-slicer="0"] [aria-pressed=true]').textContent(), "North");
  }
  assert.deepEqual(errors, []);
});

test("Parent percentages use original measures even without visible subtotals", () => {
  const input = [
    ["A", 10, "Jan", 1],
    ["A", 30, "Jan", 2],
    ["A", 40, "Feb", 3],
    ["B", 80, "Jan", 4],
  ];
  const compute = (rows, columns, show) =>
    reportMatrix(
      { ...base, rows, columns, values: [{ field: 1, op: "AVERAGE", show }] },
      fields,
      input,
      (k) => k,
    );
  const row = compute([0, 2], [], "parentRowPct");
  const col = compute([], [0, 2], "parentColumnPct");
  assert.deepEqual(
    row.slice(1).map((r) => r.at(-1)),
    [1.5, 0.75, 1],
  );
  assert.deepEqual(col[1].slice(-3), [1.5, 0.75, 1]);
});

test("Open timeline bounds survive native reopen and extend to new dates on refresh", async (t) => {
  const { panel, tool, option, save, open, tab, edit, check, errors } = await book(t, false, "mixed");
  const d = await tool("timeline");
  await option("timeline").selectOption("2");
  await d.getByText("+", { exact: true }).click();
  const bound = (key) => d.locator('[data-pivot-input="' + key + '"]');
  await bound("start").fill("2025-01-01");
  await d.getByText("適用", { exact: true }).click();
  await tab(0);
  const bytes = await save();
  await nativeDefinition("open-calendar", bytes);
  await open("open-calendar.xlsx", bytes);
  await edit("C3", "2026-05-01");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await tool("timeline");
  assert.equal(await bound("end").inputValue(), "");
  await check({ A2: "North", C2: 20, A3: "South", C3: 80 });
  assert.deepEqual(errors, []);
});

test("A two-key pivot relationship reloads as one dimension and refreshes on the full key", async (t) => {
  const { panel, add, edit, tab, check, save, open, errors } = await book(t, "composite");
  assert.equal(await panel.locator('.pivot-fields [data-field="6"]').textContent(), "Areas.Area");
  await add(6, "rows");
  await panel.locator("[data-pivot-zone=rows] .pivot-remove").first().click();
  await check({ A2: "East", C2: 90, A3: "West", C3: 60 });
  await tab(0);
  const bytes = await save();
  await nativeDefinition("model-composite", bytes);
  await open("joined.xlsx", bytes);
  await edit("I4", "East");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C2: 110, C3: 40 });
  assert.deepEqual(errors, []);
});
