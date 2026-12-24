import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import { cell, nodes, parse, structure, tick } from "./helpers/excel-object-scenarios.mjs";

async function openSheet(t) {
  const x = await session(t);
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("Sales");
  sheet.getColumn(2).width = 14;
  sheet.getRow(3).height = 36;
  sheet.getColumn(3).hidden = true;
  sheet.getRow(4).hidden = true;
  sheet.getCell("A1").value = "before";
  sheet.getCell("F9").value = "target";
  for (const addr of ["A3", "B2", "G11", "A10"]) sheet.getCell(addr).value = addr;
  sheet.getCell("K15").value = "end";
  await x.open("notes.xlsx", await book.xlsx.writeBuffer());
  return x;
}

async function draw(p, address, tool = "pen", span = false) {
  await p.click('[data-ribbon-tab="draw"]');
  await p.click('[data-ribbon-command="draw-' + tool + '"]');
  const { x, y } = await p.locator(cell(address)).first().boundingBox();
  await p.mouse.move(x + 8, y + 5);
  await p.mouse.down();
  await p.mouse.move(x + 26, y + 13, { steps: 5 });
  await p.mouse.move(x + (span ? 115 : 42), y + (span ? 39 : 6), { steps: 4 });
  await p.mouse.up();
  await p.click('[data-ribbon-command="draw-select"]');
  await p.click('[data-ribbon-tab="home"]');
  await tick(p);
}

async function offset(p, address, index = 0) {
  const target = await p.locator(cell(address)).first().boundingBox();
  const ink = await p.locator(".sheet-ink-stroke").nth(index).boundingBox();
  return [ink.x - target.x, ink.y - target.y, ink.width, ink.height].map(Math.round);
}

for (const [axis, at, moved] of [
  ["row", "A3", "F10"],
  ["column", "B2", "G9"],
]) {
  test("Pen follows its cell after whole " + axis + " insertion, undo, redo and reopen", async (t) => {
    const { p, errors, open, save, grid } = await openSheet(t);
    await draw(p, "A1", "highlighter");
    await draw(p, "F9");
    const fixed = await offset(p, "A1");
    const before = await offset(p, "F9", 1);
    await structure(p, at, "insert", "entire-" + axis);
    assert.equal(await grid(moved), "target");
    assert.deepEqual(await offset(p, "A1"), fixed);
    assert.deepEqual(await offset(p, moved, 1), before);
    await p.keyboard.press("Control+z");
    await tick(p);
    assert.deepEqual(await offset(p, "F9", 1), before);
    await p.keyboard.press("Control+y");
    await tick(p);
    assert.deepEqual(await offset(p, moved, 1), before);
    await open("reopened.html", await save("html"));
    assert.deepEqual(await offset(p, moved, 1), before);
    const z = await JSZip.loadAsync(await save("xlsx"));
    const xml = parse(await z.file(/^xl\/drawings\/drawing\d+\.xml$/)[0].async("text"));
    const anchors = nodes(xml, "from").map((a) => ["col", "row"].map((k) => +nodes(a, k)[0].textContent));
    assert.deepEqual(anchors, [[0, 0], axis === "row" ? [5, 9] : [6, 8]]);
    assert.deepEqual(errors, []);
  });
}

async function changeBand(p, kind, axis, end) {
  const box = p.locator("#selectedCellLabel");
  await box.click();
  await box.fill("A2:" + end);
  await box.press("Enter");
  await tick(p);
  assert.equal(await box.textContent(), "A2:" + end);
  await p.click('[data-ribbon-command="' + kind + '-cells"]');
  const dialog = p.locator("#cellStructureDialog");
  await dialog.locator('input[value="entire-' + axis + '"]').check();
  await dialog.locator('[data-cell-structure-action="ok"]').click();
  await dialog.waitFor({ state: "hidden" });
  await tick(p);
}

for (const [kind, col] of [
  ["insert", "J13"],
  ["delete", "B5"],
]) {
  test(
    "Pencil follows bulk " + kind + " across custom and hidden tracks, without changing the path",
    async (t) => {
      const { p, grid, errors } = await openSheet(t);
      await draw(p, "F9", "pencil");
      const before = await offset(p, "F9");
      await changeBand(p, kind, "column", "D2");
      const moved = col[0] + "9";
      assert.equal(await grid(moved), "target");
      assert.deepEqual(await offset(p, moved), before);
      await changeBand(p, kind, "row", "A5");
      assert.equal(await grid(col), "target");
      assert.deepEqual(await offset(p, col), before);
      for (const addr of [moved, "F9"]) {
        await p.keyboard.press("Control+z");
        await tick(p);
        assert.equal(await grid(addr), "target");
        assert.deepEqual(await offset(p, addr), before);
      }
      assert.deepEqual(errors, []);
    },
  );
}

test("Inserting inside a stroke leaves its anchor and path intact", async (t) => {
  const { p, errors } = await openSheet(t);
  await draw(p, "F9", "pen", true);
  const before = await offset(p, "F9");
  const path = await p.locator(".sheet-ink-stroke").getAttribute("d");
  assert.ok(before[2] > 80 && before[3] > 24);
  for (const [addr, axis] of [
    ["G11", "column"],
    ["A10", "row"],
  ]) {
    await structure(p, addr, "insert", "entire-" + axis);
    assert.deepEqual(await offset(p, "F9"), before);
    assert.equal(await p.locator(".sheet-ink-stroke").getAttribute("d"), path);
  }
  assert.deepEqual(errors, []);
});
