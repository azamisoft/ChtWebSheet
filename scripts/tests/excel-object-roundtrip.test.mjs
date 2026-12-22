import assert from "node:assert/strict";
import test from "node:test";
import { session } from "./helpers/excel-session.mjs";
import {
  action,
  cell,
  fixture,
  printPDF,
  screen,
  tick,
  verifyPackage,
} from "./helpers/excel-object-scenarios.mjs";

// Original independent workbook set. Each action starts from its own input,
// including the HTML and cancellation paths (no chaining mutations).
const matrix = {
  all: "col edit html name same",
  areas: "html row same",
  cells: "same",
  chart: "col del html name price row undo",
  chartonly: "abort edit html same",
  charts: "price",
  color: "html row same",
  combo: "dup html price same",
  core: "col cut del dup name row undo same",
  customval: "cvalid invalid post same",
  dates: "html same",
  filters: "del html row same",
  foot: "del same",
  format: "html same",
  images: "col html row same",
  local: "name row",
  merged: "del",
  objects: "col row same",
  plain: "cut",
  plate: "edit html row undo same",
  print: "row",
  props: "edit html undo same",
  rich: "edit html same",
  rules: "col delcol dup row",
  security: "edit html unlock same",
  span: "price same",
  table: "dup html name row",
  valid: "bad cvalid html invalid list post valrow",
  view: "html same",
  widget: "html row same",
};
const cases = Object.entries(matrix).flatMap(([file, ops]) => ops.split(" ").map((op) => [file, op]));
assert.equal(Object.keys(matrix).length, 30);
assert.equal(cases.length, 100);
const originals = new Set(["plate", "core", "areas", "print", "foot", "color"]);
const outputs = new Set(["plate-same", "plate-row", "core-col", "core-row", "areas-row", "print-row"]);
const notes = new Set(["core-del", "core-row", "foot-del", "objects-row", "local-row"]);

test("Excel object round trip • 30 workbooks, 100 independent edits, 12 PDFs", async (t) => {
  const x = await session(t);
  const { p, errors, downloads, prompts, open, save } = x;
  await p.setViewportSize({ width: 1660, height: 980 });
  for (const [file, op] of cases)
    await t.test(file + "-" + op, async () => {
      const id = file + "-" + op;
      downloads.length = prompts.length = errors.length = 0;
      const data = await fixture(file);
      await open(id + ".xlsx", data);
      if (originals.has(file) && (op === "same" || id === "print-row")) await printPDF(p, file, "same");
      await action(x, file, op);
      const before = await screen(p);
      const output = await save();
      assert.equal(downloads.length, op === "html" ? 2 : 1);
      const sheet = op === "name" ? "Q4 Sales" : op === "dup" ? "Sales (2)" : "Sales";
      await open(id + "-again.xlsx", output, sheet);
      await tick(p);
      assert.deepEqual(await screen(p), before);
      assert.ok(before.A5 != null);
      if (outputs.has(id)) await printPDF(p, file, op);
      await verifyPackage(output, file, op);
      if (file === "core") {
        const row = op === "row" ? 6 : op === "del" ? 4 : 5;
        for (const [ref, addr, expected] of [
          ["A8", "A" + row, "ID4"],
          [
            "B8",
            op === "cut" ? "F10" : (op === "col" ? "F" : "E") + (row + 4),
            op === "del" ? "5,500.00" : "9,100.00",
          ],
        ]) {
          await p.click('.sheet-tab[data-sheet-index="2"]');
          // Overflow text spans multiple columns. Click inside the owning cell.
          await p
            .locator(cell(ref))
            .first()
            .click({ position: { x: 7, y: 7 } });
          await tick(p);
          assert.equal(
            await p.locator(".sheet-tab.is-active").textContent(),
            op === "name" ? "Q4 Sales" : "Sales",
          );
          assert.equal(await p.locator("#selectedCellLabel").textContent(), addr);
          assert.equal(await x.grid(addr), expected);
        }
      }
      if (file === "chartonly" || notes.has(id)) {
        assert.equal(prompts.length, op === "abort" ? 2 : 1);
        for (const prompt of prompts)
          assert.match(prompt, file === "chartonly" ? /chartsheets\/sheet1.xml/ : /VML notes/);
      } else assert.deepEqual(prompts, []);
      assert.deepEqual(errors, []);
    });
});
