import JSZip from "jszip";
import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";

async function setup(t) {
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
  // cells and Table XML, including duplicate measures.
  await tab(1);
  await zone("values").locator("select").last().selectOption("SUM");
  await field(1).click();
  await zone("values").locator(".pivot-add").click();
  await check({ C2: 30, D2: 30 });
  await tab(0);
  const second = await save();
  const z = await JSZip.loadAsync(second);
  const tableXml = await z.file(/^xl\/tables\/table\d+\.xml$/)[0].async("text");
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
  await check({ C2: 30, C3: 90 });
  assert.equal(await zone("values").locator("select").last().inputValue(), "MAX");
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
