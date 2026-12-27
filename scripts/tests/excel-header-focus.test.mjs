import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { openEditor } from "./helpers/excel-editor.mjs";

test("Header dialogs / delayed menu focus respects Enter and Escape for width and height", async (t) => {
  const e = await openEditor(
    t,
    () => {
      const book = new Excel.Workbook();
      book.addWorksheet("Sales").getCell("B3").value = 42;
      return book.xlsx.writeBuffer();
    },
    "header-dialog",
  );
  const { p } = e;
  const dimensions = [
    ['.column-header[data-col="2"]', "column-width", "width"],
    ['.row-header[data-row="3"]', "row-height", "height"],
  ];
  const expected = {};
  for (const [selector, action, dimension] of dimensions) {
    const header = p.locator(selector);
    const size = async () => Math.round((await header.boundingBox())[dimension]);
    for (const key of ["Enter", "Escape"]) {
      const before = await size();
      await header.click({ button: "right" });
      await p.click('#cellContextMenu [data-cell-menu-action="' + action + '"]');
      const input = p.locator("#headerSizeDialog [data-header-size-input]");
      await input.waitFor({ state: "visible" });
      // Both menu dismissal and its deferred focus restoration get a frame.
      // Filling the input first would silently refocus it and hide the race.
      await e.tick();
      await e.tick();
      assert.equal(
        await input.evaluate((n) => n === document.activeElement),
        true,
        action + " keyboard focus",
      );
      const target = Number(await input.inputValue()) + 19;
      await input.fill(String(target));
      assert.equal(await input.inputValue(), String(target));
      await p.keyboard.press(key);
      await p.waitForSelector("#headerSizeDialogOverlay", { state: "detached" });
      await e.tick();
      const actual = await size();
      if (key === "Enter")
        assert.ok(Math.abs(actual - target) <= 2, action + " applied " + actual + " vs " + target);
      else assert.equal(actual, before, action + " cancelled");
      expected[dimension] = actual;
    }
  }
  await e.cycle({ B3: 42 }, () => {});
  for (const [selector, , dimension] of dimensions) {
    const actual = (await p.locator(selector).boundingBox())[dimension];
    assert.ok(Math.abs(actual - expected[dimension]) <= 2, dimension + " after reopen");
  }
});
