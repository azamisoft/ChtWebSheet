import JSZip from "jszip";
import { assertNativeReports } from "./helpers/native-pivots.mjs";
import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";

async function setup(t, prepare) {
  const ctx = await session(t),
    { open, p } = ctx;
  const w = new ExcelJS.Workbook(),
    s = w.addWorksheet("Sales");
  s.addRows([
    ["Region", "Sales", "Channel", "Year"],
    ["North", 10, "Web", 2024],
    ["South", 90, "Web", 2025],
    ["North", 30, "Shop", 2025],
    ["North", 20, "Web", 2024],
    ["South", 50, "Office", 2024],
  ]);
  prepare?.(s);
  await open("sales.xlsx", await w.xlsx.writeBuffer());
  const tab = (i) => p.click('.sheet-tab[data-sheet-index="' + i + '"]');
  const panel = p.locator("#pivotPanel");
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
  const field = (i) => panel.locator('.pivot-fields [data-field="' + i + '"]');
  const zone = (name) => panel.locator('[data-pivot-zone="' + name + '"]');
  const item = (i, text) =>
    panel.locator('[data-slicer="' + i + '"]').getByRole("button", { name: text, exact: true });
  const check = async (map) => {
    for (const [a, v] of Object.entries(map)) assert.equal(await ctx.grid(a), String(v), a);
  };
  await insert();
  return { ...ctx, tab, panel, field, zone, item, check, insert };
}
test("Pivot fields can be dragged, reordered and aggregated; slicers survive undo, HTML and Excel", async (t) => {
  const { p, panel, tab, field, zone, item, check, save, open, errors } = await setup(t);
  await check({ A2: "North", B2: 3, C2: 60, C3: 140 });
  await field(2).dragTo(zone("columns"));
  await check({ D2: 1, E2: 30, F2: 2, G2: 30, G3: 90 });
  await zone("columns").locator(".pivot-chip").dragTo(zone("rows").locator(".pivot-add"));
  await check({ B2: "Shop", D2: 30, B3: "Web", D3: 30 });
  await zone("rows")
    .locator('[data-field="2"]')
    .dragTo(zone("rows").locator('[data-field="0"]'), { targetPosition: { x: 4, y: 3 } });
  await check({ A2: "Office", B2: "South", D2: 50 });
  await zone("rows").locator(".pivot-remove").first().click();
  await zone("values").locator("select").last().selectOption("AVERAGE");
  await check({ C2: 20, C3: 70 });
  await tab(0);
  await p.locator('.sheet-cell[data-address="A1"]').first().click();
  await p.click('[data-ribbon-tab="insert"]');
  await p.click('[data-ribbon-command="insert-slicer"]');
  await field(2).click();
  await item(2, "Web").click();
  await check({ C2: 15, C3: 90 });
  await p.keyboard.press("Control+z");
  await check({ C2: 20, C3: 70 });
  await p.keyboard.press("Control+y");
  await check({ C2: 15, C3: 90 });
  await item(2, "Shop").click();
  await check({ C2: 20, C3: 90 });
  await field(3).click();
  await zone("slicers").locator(".pivot-add").click();
  await item(3, "2024").click();
  await check({ A2: "North", C2: 15 });
  await item(2, "Web").click();
  await check({ A2: "該当なし" });
  await item(2, "Web").click();
  await check({ A2: "North", C2: 15 });
  if (process.env.CWS_PIVOT_SCREEN) await p.screenshot({ path: process.env.CWS_PIVOT_SCREEN });
  await tab(0);
  for (const format of ["html", "xlsx"]) {
    await open("pivot-" + format + "." + format, await save(format));
    await tab(1);
    await panel.waitFor();
    await check({ C2: 15 });
    assert.equal(await item(2, "Web").getAttribute("aria-pressed"), "true");
    await zone("slicers").locator(".pivot-clear").last().click();
    await check({ C2: 20, C3: 90 });
    await item(3, "2024").click();
    await tab(0);
  }
  // A second XLSX save must use the new field captions in both worksheet
  // cells and native PivotTable XML, including duplicate measures.
  await tab(1);
  await zone("values").locator("select").last().selectOption("SUM");
  await field(1).click();
  await zone("values").locator(".pivot-add").click();
  await check({ C2: 30, D2: 30 });
  await tab(0);
  const second = await save();
  const z = await JSZip.loadAsync(second);
  assert.equal(z.file(/^xl\/tables\/table\d+\.xml$/).length, 0);
  const tableXml = await z.file("xl/pivotTables/pivotTable1.xml").async("text");
  assert.match(tableXml, /name="合計 \/ Sales"/);
  assert.doesNotMatch(tableXml, /平均/);
  await open("second-export.xlsx", second);
  await tab(1);
  await panel.waitFor();
  await check({ C1: "合計 / Sales", D1: "合計 / Sales (2)", C2: 30, D2: 30 });
  assert.deepEqual(errors, []);
});
test("Linked slicers update independent reports atomically, including errors and source refresh", async (t) => {
  const { p, panel, tab, insert, field, zone, item, check, edit, errors } = await setup(t);
  await tab(0);
  await insert();
  await zone("values").locator("select").last().selectOption("MAX");
  await field(2).click();
  await zone("slicers").locator(".pivot-add").click();
  await item(2, "Web").click();
  await check({ C2: 20, C3: 90 });
  await tab(1);
  await check({ C2: 30, C3: 90 });
  await tab(0);
  await edit("B2", "25");
  await tab(1);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ C2: 45 });
  await tab(2);
  await check({ C2: 25 });
  await edit("D2", "keep");
  await field(3).dragTo(zone("columns"));
  assert.ok(await panel.locator(".pivot-alert").textContent());
  await check({ C2: 25, D2: "keep" });
  await edit("C2", "555");
  await tab(1);
  await item(2, "Shop").click();
  assert.ok(await panel.locator(".pivot-alert").textContent());
  await check({ C2: 45 });
  await tab(2);
  await check({ C2: 555, D2: "keep" });
  assert.deepEqual(errors, []);
});
test("Reopening a native local pivot keeps the original definition until an explicit layout edit", async (t) => {
  const { panel, save, open, tab, zone, check, errors, prompts, downloads } = await setup(t);
  await tab(0);
  const zip = async (bytes) => JSZip.loadAsync(bytes);
  const initial = await save();
  const part = "xl/pivotTables/pivotTable1.xml";
  const xml = await (await zip(initial)).file(part).async("text");
  await open("native.xlsx", initial);
  await tab(1);
  await panel.waitFor();
  await check({ A2: "North", C2: 60 });
  await tab(0);
  const unchanged = await zip(await save());
  assert.equal(await unchanged.file(part).async("text"), xml);
  assert.equal(unchanged.file(/^xl\/tables\/table\d+.xml/).length, 0);
  assert.deepEqual(prompts, []);
  await tab(1);
  await zone("values").locator("select").last().selectOption("MAX");
  await check({ C2: 30, C3: 90 });
  await tab(0);
  const maximum = await save();
  const native = await zip(maximum);
  assert.match(await native.file(part).async("text"), /subtotal="max"/);
  assert.deepEqual(prompts, []);
  await open("maximum.xlsx", maximum);
  await tab(1);
  await panel.waitFor();
  assert.equal(await zone("values").locator("select").last().inputValue(), "MAX");
  await zone("values").locator("select").last().selectOption("MEDIAN");
  await check({ C2: 20, C3: 70 });
  await tab(0);
  const before = downloads.length;
  await save("xlsx", false);
  assert.equal(downloads.length, before);
  assert.match(prompts.at(-1), /ピボット|Pivot|数据透视/);
  const result = await save();
  const edited = await zip(result);
  assert.equal(edited.file(part), null);
  assert.equal(edited.file(/^xl\/tables\/table\d+.xml/).length, 1);
  await open("edited-local.xlsx", result);
  await tab(1);
  await panel.waitFor();
  await check({ C2: 20, C3: 70 });
  assert.equal(await zone("values").locator("select").last().inputValue(), "MEDIAN");
  assert.deepEqual(errors, []);
});
test("Field panel language changes and collapse keep the selected items and leave the grid accessible", async (t) => {
  const { p, panel, field, zone, item, check, errors } = await setup(t);
  await field(2).click();
  await zone("slicers").locator(".pivot-add").click();
  await item(2, "Web").click();
  for (const [lang, heading, slicers] of [
    ["zh-CN", "数据透视表", "切片器"],
    ["en", "PivotTable", "Slicers"],
  ]) {
    await p.click("#cwsLanguageButton");
    await p.click('#cwsLanguageMenu [data-locale="' + lang + '"]');
    await panel.getByText(heading, { exact: true }).waitFor();
    assert.equal(await zone("slicers").locator(".pivot-add").textContent(), slicers);
    assert.equal(await field(2).textContent(), "Channel");
    assert.equal(await item(2, "Web").getAttribute("aria-pressed"), "true");
    await check({ C2: 30, C3: 90 });
  }
  await p.setViewportSize({ width: 900, height: 650 });
  await p.waitForFunction(() => {
    const box = document.getElementById("pivotPanel").getBoundingClientRect();
    return (
      box.right <= innerWidth + 1 &&
      box.left >= document.getElementById("sheetHost").getBoundingClientRect().right - 1 &&
      box.bottom <= document.getElementById("sheetFooter").getBoundingClientRect().top + 1
    );
  });
  await panel.locator("header button").last().click();
  await panel.getByRole("button", { name: "Fields", exact: true }).click();
  assert.equal(await item(2, "Web").getAttribute("aria-pressed"), "true");
  await check({ C2: 30, C3: 90 });
  assert.deepEqual(errors, []);
});
test("Shared native cache and slicer survive two reports, HTML, Excel reopen, filter changes and clearing", async (t) => {
  const { p, tab, panel, insert, field, zone, item, check, save, open, errors, prompts } = await setup(t);
  await field(2).dragTo(zone("columns"));
  await tab(0);
  await insert();
  await field(2).dragTo(zone("rows").locator(".pivot-add"));
  await zone("values").locator("select").last().selectOption("AVERAGE");
  await field(3).dragTo(zone("slicers"));
  await item(3, "2024").click();
  await tab(0);
  const bytes = await save();
  const first = await assertNativeReports(bytes, "linked-2024", ["2024"]);
  // Also simulate a workbook with non-sequential sheet IDs. ExcelJS
  // renumbers these on export, so compare rewritten slicer bindings separately.
  const originalBook = await first.file("xl/workbook.xml").async("text");
  const cachePath = "xl/slicerCaches/slicerCache1.xml";
  const originalCache = await first.file(cachePath).async("text");
  first.file(
    "xl/workbook.xml",
    originalBook.replace('sheetId="2"', 'sheetId="48"').replace('sheetId="3"', 'sheetId="13"'),
  );
  first.file(cachePath, originalCache.replace('tabId="2"', 'tabId="48"').replace('tabId="3"', 'tabId="13"'));
  await open("sparse-ids.xlsx", await first.generateAsync({ type: "nodebuffer" }));
  await assertNativeReports(await save(), "rebound", ["2024"]);
  first.file("xl/workbook.xml", originalBook);
  first.file(cachePath, originalCache);
  await open("linked.xlsx", bytes);
  await open("linked-copy.html", await save("html"));
  const second = await assertNativeReports(await save(), "unchanged", ["2024"]);
  for (const name of Object.keys(first.files).filter((path) =>
    /^xl\/(pivotTables|pivotCache|slicers|slicerCaches)\/[^/]+\.xml$/.test(path),
  )) {
    assert.equal(await second.file(name).async("text"), await first.file(name).async("text"), name);
  }
  await tab(1);
  await panel.waitFor();
  await check({ A2: "North", E2: 30, C3: 50 });
  assert.equal(await item(3, "2024").getAttribute("aria-pressed"), "true");
  await item(3, "2024").click();
  await item(3, "2025").click();
  await check({ A2: "North", C2: 30, E3: 90 });
  await tab(2);
  await check({ A2: "North", B2: "Shop", D2: 30, D3: 90 });
  assert.equal(await item(3, "2025").getAttribute("aria-pressed"), "true");
  await tab(0);
  const next = await save();
  await assertNativeReports(next, "linked-2025", ["2025"]);
  await open("linked-2025.xlsx", next);
  await tab(2);
  await panel.waitFor();
  await zone("slicers").locator(".pivot-clear").click();
  await tab(1);
  await check({ E2: 30, G2: 30, C3: 50, G3: 90 });
  await tab(0);
  await assertNativeReports(await save(), "cleared", ["2024", "2025"]);
  assert.deepEqual(prompts, []);
  assert.deepEqual(errors, []);
});

async function nativeFile(save, name) {
  const bytes = await save();
  if (process.env.CWS_NATIVE_FIXTURE_DIR) {
    const fs = await import("node:fs/promises");
    await fs.mkdir(process.env.CWS_NATIVE_FIXTURE_DIR, { recursive: true });
    await fs.writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/" + name + ".xlsx", bytes);
  }
  return JSZip.loadAsync(bytes);
}
test("Live formula values and same-sheet copies update without overwriting source or neighbours", async (t) => {
  const { p, open, panel, check, tab, edit, save, errors, zone, prompts, downloads } = await setup(t, (s) => {
    s.getCell("E2").value = 8;
    s.getCell("B2").value = { formula: "E2*2", result: 999 };
  });
  await check({ C2: 66 });
  const copy = async (addr) => {
    await panel.locator("[data-pivot-address]").fill(addr);
    await panel.locator("[data-pivot-copy]").click();
  };
  for (const address of ["B1", "E1"]) {
    await copy(address);
    assert.ok(await panel.locator(".pivot-alert").textContent());
  }
  await copy("G1");
  await check({ G2: "North", I2: 66, B2: 16, E2: 8 });
  await edit("E2", "14");
  await panel.locator("[data-pivot-refresh]").click();
  await check({ I2: 78, B2: 28 });
  const z = await nativeFile(save, "formula-copy");
  assert.equal(z.file(/^xl\/pivotTables\/pivotTable\d+.xml$/).length, 2);
  const def = await z.file("xl/pivotCache/pivotCacheDefinition1.xml").async("text");
  assert.match(def, /<n v="28"/);
  assert.doesNotMatch(def, /<n v="999"/);
  const sheet = await z.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheet, /<f>E2\*2<\/f><v>28<\/v>/);
  await open("formula-copy.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await check({ I2: 78, B2: 28 });
  // A precedent outside the source rectangle changes the cached numbers
  // without changing either the formula text or the report cells.
  const original = await JSZip.loadAsync(await save());
  const cache = "xl/pivotCache/pivotCacheDefinition1.xml";
  assert.equal(await original.file(cache).async("text"), def);
  assert.deepEqual(prompts, []);
  await edit("E2", "6");
  await check({ B2: 12 });
  const before = downloads.length;
  await save("xlsx", false);
  assert.equal(downloads.length, before);
  assert.match(prompts.at(-1), /更新|Refresh|刷新/);
  const stale = await JSZip.loadAsync(await save());
  assert.match(await stale.file(cache).async("text"), /refreshOnLoad="1"/);
  await panel.locator("[data-pivot-refresh]").click();
  await check({ I2: 62 });
  const fresh = await JSZip.loadAsync(await save());
  assert.match(await fresh.file(cache).async("text"), /<n v="12"/);
  assert.doesNotMatch(await fresh.file(cache).async("text"), /refreshOnLoad="1"/);
  await zone("values").locator("select").last().selectOption("MAX");
  await check({ I2: 30 });
  await tab(1);
  await check({ C2: 62 });
  assert.deepEqual(errors, []);
});

test("Grand totals and hierarchy subtotals aggregate raw values on both axes", async (t) => {
  const { p, open, tab, field, zone, panel, check, save, errors } = await setup(t);
  await field(2).dragTo(zone("rows").locator(".pivot-add"));
  await zone("values").locator("select").last().selectOption("AVERAGE");
  const toggle = (key) => panel.locator('[data-pivot-total="' + key + '"]');
  await toggle("subtotals").check();
  await check({ A4: "North Total", C4: 3, D4: 20, A7: "South Total", D7: 70 });
  await toggle("bottom").check();
  await check({ A8: "Grand Total", C8: 5, D8: 40 });
  await field(3).dragTo(zone("columns"));
  await toggle("right").check();
  await check({ G8: 5, H8: 40, H4: 20, H7: 70 });
  await tab(0);
  const z = await nativeFile(save, "totals");
  const report = await z.file("xl/pivotTables/pivotTable1.xml").async("text");
  assert.match(report, /rowGrandTotals="1" colGrandTotals="1"/);
  assert.equal(report.match(/<i t="grand"/g)?.length, 3);
  assert.equal(report.match(/<i t="default"/g)?.length, 2);
  await open("totals.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await tab(1);
  for (const k of ["bottom", "right", "subtotals"]) assert.ok(await toggle(k).isChecked());
  await toggle("subtotals").uncheck();
  await check({ A6: "Grand Total", G6: 5, H6: 40 });
  assert.deepEqual(errors, []);
});

test("Per-field report connections survive disconnection, refresh, save, reconnect and undo", async (t) => {
  const { p, open, tab, insert, field, zone, panel, item, check, save, errors } = await setup(t);
  await tab(0);
  await insert();
  await field(2).dragTo(zone("slicers"));
  await field(3).dragTo(zone("slicers"));
  await item(2, "Web").click();
  const change = async () => {
    const box = panel.locator('[data-connections="2"]');
    await box.locator("summary").click();
    await box.locator("input:enabled").click();
  };
  await change();
  await item(3, "2024").click();
  await check({ C2: 30 });
  await tab(1);
  await check({ C2: 30, C3: 50 });
  assert.equal(await panel.locator('[data-slicer="2"]').count(), 0);
  await tab(2);
  await panel.locator("[data-pivot-refresh]").click();
  await tab(0);
  const z = await nativeFile(save, "connections");
  const linked = await Promise.all(
    z
      .file(/^xl\/slicerCaches\/slicerCache\d+.xml$/)
      .map(async (f) => (await f.async("text")).match(/<pivotTable /g).length),
  );
  assert.deepEqual(linked.sort(), [1, 2]);
  await open("connections.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await tab(2);
  await change();
  await tab(1);
  assert.equal(await item(2, "Web").getAttribute("aria-pressed"), "true");
  await check({ C2: 30 });
  await p.keyboard.press("Control+z");
  await tab(1);
  await check({ C3: 50 });
  assert.deepEqual(errors, []);
});

test("Native slicer keeps customized anchor position, dimensions and formatting after filter edits", async (t) => {
  const { open, tab, field, zone, item, save, errors } = await setup(t);
  await field(3).dragTo(zone("slicers"));
  await tab(0);
  const z = await JSZip.loadAsync(await save());
  const anchor = "xl/drawings/drawing2.xml",
    control = "xl/slicers/slicer1.xml";
  const a = z.file(anchor) || z.file(/^xl\/drawings\/drawing\d+.xml$/)[0];
  z.file(
    a.name,
    (await a.async("text"))
      .replace(/<xdr:col>\d+/, "<xdr:col>17")
      .replace(/<xdr:rowOff>\d+/, "<xdr:rowOff>3750")
      .replaceAll("1905000", "3480000"),
  );
  z.file(
    control,
    (await z.file(control).async("text"))
      .replace("SlicerStyleLight1", "SlicerStyleDark3")
      .replace("228600", "342900")
      .replace('caption="Year"', 'caption="Custom &amp; year"'),
  );
  await open("styled.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await tab(1);
  await item(3, "2025").click();
  const out = await nativeFile(save, "styled");
  const dr = await out.file(/^xl\/drawings\/drawing\d+.xml$/)[0].async("text");
  for (const s of ["<xdr:col>17<", "<xdr:rowOff>3750<", 'cx="3480000"']) assert.ok(dr.includes(s), s);
  const view = await out.file(control).async("text");
  for (const s of ["SlicerStyleDark3", "342900", "Custom &amp; year"]) assert.ok(view.includes(s), s);
  assert.deepEqual(errors, []);
});

test("Table slicers filter real rows, compose and clear via Excel autoFilter, and persist across HTML and XLSX", async (t) => {
  const { p, open, save, errors } = await session(t);
  const w = new ExcelJS.Workbook();
  const s = w.addWorksheet("Sales");
  s.addTable({
    name: "SalesData",
    ref: "B2",
    headerRow: true,
    columns: ["Region", "Product", "Sales"].map((name) => ({ name, filterButton: true })),
    rows: [
      ["North", "A", 10],
      ["South", "B", 20],
      ["North", "B", 30],
      ["South", "A", 40],
    ],
  });
  await open("data.xlsx", await w.xlsx.writeBuffer());
  const cell = (a) => p.locator('.sheet-cell[data-address="' + a + '"]').first();
  const select = () => cell("B2").click();
  await select();
  await p.click('[data-ribbon-tab="insert"]');
  await p.click('[data-ribbon-command="insert-slicer"]');
  const panel = p.locator("#pivotPanel");
  const add = (i) => panel.locator('[data-table-field="' + i + '"]').click();
  const item = (i, name) =>
    panel.locator('[data-table-slicer="' + i + '"]').getByRole("button", { name, exact: true });
  const rows = async (visible) => {
    for (let i = 3; i <= 6; i++)
      assert.equal(await cell("B" + i).isVisible(), visible.includes(i), "row " + i);
  };
  await add(0);
  await item(0, "North").click();
  await rows([3, 5]);
  await add(1);
  await item(1, "B").click();
  await rows([5]);
  await p.keyboard.press("Control+z");
  await rows([3, 5]);
  await p.keyboard.press("Control+y");
  await rows([5]);
  await open("filtered.html", await save("html"));
  await select();
  await rows([5]);
  assert.equal(await item(0, "North").getAttribute("aria-pressed"), "true");
  const z = await nativeFile(save, "table");
  const table = await z.file("xl/tables/table1.xml").async("text");
  assert.match(table, /filter val="North"/);
  assert.match(table, /filter val="B"/);
  const refs = await Promise.all(
    z.file(/^xl\/slicerCaches\/slicerCache\d+\.xml$/).map((f) => f.async("text")),
  );
  assert.equal(refs.length, 2);
  assert.match(refs.join(""), /tableSlicerCache tableId="1" column="1"/);
  assert.match(refs.join(""), /tableSlicerCache tableId="1" column="2"/);
  await open("filtered.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await select();
  await rows([5]);
  assert.equal(await item(1, "B").getAttribute("aria-pressed"), "true");
  await panel.locator(".pivot-clear").first().click();
  await rows([4, 5]);
  await panel.locator(".pivot-clear").last().click();
  await rows([3, 4, 5, 6]);
  const saved = await nativeFile(save, "table-cleared");
  assert.equal(saved.file(/^xl\/slicerCaches\/slicerCache\d+\.xml$/).length, 2);
  assert.doesNotMatch(await saved.file("xl/tables/table1.xml").async("text"), /<filter /);
  assert.deepEqual(errors, []);
});
