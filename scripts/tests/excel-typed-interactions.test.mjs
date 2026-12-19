import test from "node:test";
import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import { openEditor, inspect, saved, press, snapshot } from "./helpers/excel-editor.mjs";
import { payments } from "./helpers/excel-statistics-expectations.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const dir = new URL("./fixtures/excel-360fe21/", import.meta.url);
const read = (name) => readFile(new URL(name, dir));
const cash = ["text", "paste", "bool", "date", "undo-edit", "repair"];
const fields = {
  "header-drag": ["ID", "ID2", "ID3"],
  "drag-up": ["ID", "10", "Units"],
  "header-from-row": ["ID", "30", "Units"],
  "header-rate": ["20%", "21%", "22%"],
  "header-code": ["0012", "0013", "0014"],
  "header-date": ["2026/1/2", "2026/1/3", "2026/1/4"],
  "header-true": ["TRUE", "TRUE2", "TRUE3"],
  "header-literal": ["=1+2", "=1+3", "=1+4"],
  "header-enter": ["ID", "0011", "Units"],
};
const UI = [...cash, ...Object.keys(fields)];
test("360fe21 / enforce all 15 interactions, including 174 formulas", async () => {
  assert.deepEqual(
    (await readdir(dir)).filter((n) => n.startsWith("ui-")).sort(),
    UI.map((k) => "ui-" + k + ".xlsx").sort(),
  );
  assert.equal(cash.length * 14 + Object.keys(fields).length * 10, 174);
});

async function again(e, before, values) {
  await e.tick();
  assert.equal(await e.p.locator("#messageBox").isVisible(), false);
  await e.display(values);
  const applied = await snapshot(e);
  assert.notDeepEqual(applied, before);
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), before, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), applied, "redo");
}
function verify(cells, values) {
  assert.deepEqual(
    Object.keys(cells)
      .filter((a) => cells[a].f)
      .sort(),
    Object.keys(values).sort(),
  );
  for (const [addr, v] of Object.entries(values)) saved(cells, addr, v);
}

for (const name of cash)
  test("360fe21 / interactive cash flows / " + name, async (t) => {
    const e = await openEditor(t, read, "ui-" + name);
    const input = await inspect(e.original);
    const mixed = ["paste", "text", "bool"].includes(name);
    const real = name === "date" || name === "repair";
    const text = !real && name !== "bool";
    const amounts = payments(real ? [-100, 55, 40, 60, 15, 20] : [-100, 55, 60, 15, 20]);
    const dated = name === "date" ? "#NUM!" : real ? null : "#VALUE!";
    const expected = {
      E1: amounts.sum,
      E2: amounts.sum,
      E3: amounts.rate,
      E4: mixed ? 21100 : 22000,
      E5: mixed ? 21100 : 22000,
      E6: 1,
      E7: 10,
      E8: dated ?? amounts.pv,
      E9: dated ?? amounts.rate,
      E10: dated ? -99 : amounts.pv,
      F1: text,
      F2: real,
      F3: mixed && text,
      F4: !mixed,
    };
    if (name === "text") await e.edit("A4", "'400");
    await e.tick();
    const before = await snapshot(e);
    if (name === "paste" || name === "bool")
      await e.external("A4", name === "paste" ? "'400\t'400" : "TRUE\tTRUE");
    else if (name === "date") await e.edit("D4", "44999");
    else if (name === "repair") await e.edit("A4", "40");
    else await e.edit(name === "text" ? "B4" : "A4", "'400");
    await again(e, before, expected);
    const external = [];
    await e.cycle(expected, async (cells, { zip }) => {
      verify(cells, expected);
      for (const addr of Object.keys(expected)) assert.equal(cells[addr].f, input.cells[addr].f);
      saved(cells, "A4", real ? 40 : text ? "400" : true, false);
      saved(cells, "B4", mixed ? (text ? "400" : true) : 30, false);
      saved(cells, "D4", name === "date" ? 44999 : 45730, false);
      if (name === "text" || name === "paste")
        external.push({
          zip,
          values: Object.fromEntries(Object.entries(expected).filter(([a]) => /^[EF][1-7]$/.test(a))),
        });
    });
    if (external.length) await recalculate(external);
  });

async function drag(e, from, to) {
  await e.sel(from);
  await e.tick();
  const handle = await e.p.locator(".sheet-selection-frame .sheet-fill-handle").boundingBox();
  const target = await e.p.locator('.sheet-cell[data-address="' + to + '"]').boundingBox();
  const mouse = e.p.mouse;
  await mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
  await mouse.down();
  await mouse.move(target.x + target.width / 2, target.y + target.height / 2, { steps: 12 });
  await mouse.up();
}
for (const [name, labels] of Object.entries(fields))
  test("360fe21 / table fill / " + name, async (t) => {
    const e = await openEditor(t, read, "ui-" + name);
    const [a, b, c] = labels;
    if (a !== "ID") await e.edit("A1", a);
    await e.tick();
    const before = await snapshot(e);
    if (["drag-up", "header-enter", "header-from-row"].includes(name))
      await drag(e, name === "header-from-row" ? "B4" : "B2", "B1");
    else await drag(e, "A1", "C1");
    const sum = name === "header-from-row" ? 90 : name === "header-enter" ? 50 : 60;
    const formulas = { A7: 6, A8: 3, B7: true, B8: true, C7: b, C8: c, D7: sum, D8: 9, D9: sum, D10: 9 };
    const values = { ...formulas, A1: a, B1: b, C1: c };
    await again(e, before, values);
    await e.cycle(values, async (cells, { xml }) => {
      verify(cells, formulas);
      for (const [i, label] of labels.entries()) {
        saved(cells, "ABC"[i] + "1", label, false);
        assert.ok(cells[["A7", "D7", "D8"][i]].f.includes("[" + label + "]"));
      }
      assert.deepEqual(
        [...(await xml("tables/table1")).querySelectorAll("tableColumn")].map((c) => c.getAttribute("name")),
        labels,
      );
    });
  });
