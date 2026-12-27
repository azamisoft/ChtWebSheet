import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";
import { tick } from "./helpers/excel-object-scenarios.mjs";

async function setup(t) {
  const x = await session(t);
  const book = new ExcelJS.Workbook();
  for (const name of ["Sales", "Archive"]) {
    const sheet = book.addWorksheet(name);
    for (let i = 1; i <= 6; i++) {
      sheet.getCell(i, i).value = i;
      const extra = name === "Sales" ? 0 : 2;
      sheet.getColumn(i).width = 8 + i + extra;
      sheet.getRow(i).height = 15 + i * 2 + extra;
    }
  }
  await x.open("dimensions.xlsx", await book.xlsx.writeBuffer());
  await tick(x.p);
  return x;
}

function headers(p, kind) {
  const column = kind === "column";
  const key = column ? "col" : "row";
  const header = (n) => p.locator("." + kind + "-header[data-" + key + '="' + n + '"]');
  const handle = (n) => header(n).locator("." + kind + "-resize-handle");
  const sizes = async () => {
    await tick(p);
    return p.evaluate(
      ({ kind, key, column }) =>
        [1, 2, 3, 4, 5, 6].map((i) => {
          const rect = document
            .querySelector("." + kind + "-header[data-" + key + '="' + i + '"]')
            .getBoundingClientRect();
          return Math.round(column ? rect.width : rect.height);
        }),
      { kind, key, column },
    );
  };
  async function start(n) {
    const rect = await handle(n).boundingBox();
    const x = Math.floor(rect.x + rect.width / 2);
    const y = Math.floor(rect.y + rect.height / 2);
    await p.mouse.move(x, y);
    await p.mouse.down();
    return async (delta) => {
      await p.mouse.move(x + (column ? delta : 0), y + (column ? 0 : delta), { steps: 4 });
      await tick(p);
      const current = await handle(n).boundingBox();
      const travel = column ? current.x - rect.x : current.y - rect.y;
      assert.ok(
        Math.abs(travel - delta) <= 1,
        kind + " edge moved " + travel + " for pointer delta " + delta,
      );
    };
  }
  return { header, sizes, start };
}

for (const kind of ["column", "row"]) {
  test(
    "Header resize • " + kind + " follows only the grabbed edge until release, one undo restores mixed sizes",
    async (t) => {
      const { p, errors, open, save } = await setup(t);
      const { header, sizes, start } = headers(p, kind);
      const before = await sizes();
      await header(2).click();
      await header(5).click({ modifiers: ["Shift"] });
      const move = await start(4);
      for (const delta of [11, -5, 25]) {
        await move(delta);
        assert.deepEqual(await sizes(), before.with(3, before[3] + delta));
      }
      await p.mouse.up();
      const after = before.map((v, i) => (i >= 1 && i <= 4 ? before[3] + 25 : v));
      assert.deepEqual(await sizes(), after);
      await p.keyboard.press("Control+z");
      assert.deepEqual(await sizes(), before);
      await p.keyboard.press("Control+y");
      assert.deepEqual(await sizes(), after);
      await open("reopened.html", await save("html"));
      assert.deepEqual(await sizes(), after);
      assert.deepEqual(errors, []);
    },
  );

  test("Header resize • " + kind + " non-contiguous selection, cancel and return to origin", async (t) => {
    const { p, errors } = await setup(t);
    const { header, sizes, start } = headers(p, kind);
    const before = await sizes();
    await header(2).click();
    await header(5).click({ modifiers: ["ControlOrMeta"] });
    for (const mode of ["Escape", "pointercancel", "origin", "apply"]) {
      const move = await start(5);
      await move(18);
      assert.deepEqual(await sizes(), before.with(4, before[4] + 18));
      if (mode === "Escape") await p.keyboard.press("Escape");
      if (mode === "pointercancel")
        await p.evaluate(() => window.dispatchEvent(new PointerEvent("pointercancel", { pointerId: 1 })));
      if (mode === "origin") await move(0);
      await p.mouse.up();
      const size = before[4] + 18;
      assert.deepEqual(await sizes(), mode === "apply" ? before.with(1, size).with(4, size) : before, mode);
    }
    await p.keyboard.press("Control+z");
    assert.deepEqual(await sizes(), before);
    assert.deepEqual(errors, []);
  });
}

test("Header resize • grouped sheets change together on release and restore their own prior widths", async (t) => {
  const { p, errors } = await setup(t);
  const { header, sizes, start } = headers(p, "column");
  const snapshot = () =>
    p.evaluate(() =>
      window.ChtWebSheetAgentRuntime.operations
        .captureTaskWorkbook()
        .sheets.map((sheet) => sheet.columns.slice(0, 6).map((c) => c.width)),
    );
  const before = await snapshot();
  assert.notDeepEqual(before[0], before[1]);
  await p.click('.sheet-tab[data-sheet-index="1"]', { modifiers: ["Meta"] });
  await header(2).click();
  await header(4).click({ modifiers: ["Shift"] });
  const original = await sizes();
  const move = await start(3);
  await move(19);
  assert.deepEqual(await sizes(), original.with(2, original[2] + 19));
  const during = await snapshot();
  assert.equal(during.flat().filter((v, i) => v !== before.flat()[i]).length, 1);
  await p.mouse.up();
  await tick(p);
  const after = before.map((row) => row.map((v, i) => (i >= 1 && i <= 3 ? original[2] + 19 : v)));
  assert.deepEqual(await snapshot(), after);
  await p.keyboard.press("Control+z");
  await tick(p);
  assert.deepEqual(await snapshot(), before);
  await p.keyboard.press("Control+y");
  await tick(p);
  assert.deepEqual(await snapshot(), after);
  assert.deepEqual(errors, []);
});
