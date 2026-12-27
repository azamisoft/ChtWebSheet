import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { inspect, openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { sample, verify, verifyRecalculation } from "./helpers/excel-array-results.mjs";
import { recordConflict } from "../../src/modules/data/record-operations.js";
import { canWriteTableArea } from "../../src/modules/workbook/table-write-plan.js";
import { arrayTarget, spillBlocker, splitsSpill } from "../../src/modules/formula/excel-arrays.js";

function fixture({ merge, table, args = "3,2", setup, references = true } = {}) {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  if (merge) sheet.mergeCells(merge);
  if (table)
    sheet.addTable({
      name: "Orders",
      ref: table,
      columns: [{ name: "Field" }, { name: "Amount" }],
      rows: [
        [null, 100],
        [null, 200],
        [null, 300],
      ],
    });
  setup?.(sheet);
  sheet.getCell("B4").value = { formula: `_xlfn.SEQUENCE(${args},10,10)` };
  if (references) {
    sheet.getCell("G1").value = { formula: "SUM(_xlfn.ANCHORARRAY(B4))" };
    sheet.getCell("G2").value = { formula: "ISREF(_xlfn.ANCHORARRAY(B4))" };
    sheet.getCell("G3").value = { formula: "SUM(B5:C6)" };
  }
  return book.xlsx.writeBuffer();
}

const blocked = { B4: "#SPILL!", G1: "#REF!", G2: false, G3: 0 };
const ready = { B4: 10, C4: 20, B5: 30, C5: 40, B6: 50, C6: 60, G1: 210, G2: true, G3: 180 };
const body = ["C4", "B5", "C5", "B6", "C6"];

function verifyReady(cells) {
  assert.equal(cells.B4.ref, "B4:C6");
  for (const [a, value] of Object.entries(ready)) saved(cells, a, value, !body.includes(a));
}

// Confirming a compatibility warning must not turn a blocked formula
// into a successful array or leave values in its attempted footprint.
async function blockedCycle(e, options, expected) {
  await e.display(expected);
  const bytes = await e.save();
  const prompt = e.prompts.shift();
  assert.match(prompt, /Sales!B4/);
  assert.doesNotMatch(prompt, /array B4|blocked array cache/);
  const data = await inspect(bytes);
  const { cells } = data;
  assert.equal(cells.B4.f, `_xlfn.SEQUENCE(${options.args ?? "3,2"},10,10)`);
  assert.equal(cells.B4.v, undefined);
  assert.equal(cells.B4.ref, "B4:B4");
  const master = (await data.xml("worksheets/sheet1")).querySelector('c[r="B4"]');
  assert.equal(master.getAttribute("cm"), "1");
  assert.equal(master.querySelector("f").getAttribute("t"), "array");
  assert.ok(data.zip.file("xl/metadata.xml"));
  if (expected.G1) {
    for (const a of ["G1", "G2", "G3"]) saved(cells, a, expected[a]);
    assert.equal(cells.G1.f, "SUM(_xlfn.ANCHORARRAY(B4))");
  }
  await e.open("blocked-again.xlsx", bytes);
  await e.tick();
  await e.display(expected);
  return data;
}

test("spill bounds include the last worksheet cell and reject overflow on either axis", () => {
  const sheet = { cells: {} };
  for (const h of [1, 2, 9])
    for (const w of [1, 2, 11]) {
      const row = 1048577 - h,
        col = 16385 - w;
      assert.equal(spillBlocker(sheet, row, col, h, w), null);
      assert.equal(spillBlocker(sheet, row, col, h + 1, w), "grid");
      assert.equal(spillBlocker(sheet, row, col, h, w + 1), "grid");
    }
});

test("a result wider than the remaining grid shows SPILL and never exports a VALUE cache", async (t) => {
  const options = { args: "1,16384", references: false };
  const e = await openEditor(t, () => fixture(options), "spill-past-XFD");
  const { cells } = await blockedCycle(e, options, { B4: "#SPILL!", C4: undefined });
  assert.deepEqual(Object.keys(cells), ["B4"]);
});

for (const merge of ["B5:C5", "B4:C4", "A5:B5", "C6:D6"]) {
  test("any overlap with a merge blocks the entire array, including " + merge, async (t) => {
    const e = await openEditor(t, () => fixture({ merge }), "merge-" + merge.slice(0, 2));
    const { cells, xml } = await blockedCycle(e, { merge }, { ...blocked, C4: undefined, B6: undefined });
    assert.equal((await xml("worksheets/sheet1")).querySelector("mergeCell")?.getAttribute("ref"), merge);
    for (const a of body) assert.equal(cells[a]?.v, undefined, a);
    await e.sel(merge.split(":")[0]);
    await e.p.click('[data-ribbon-command="merge-center"]');
    await e.tick();
    await e.cycle(ready, verifyReady);
  });
}

test("resizing through a merge withdraws old followers and preserves undo, redo and cancelled saves", async (t) => {
  const e = await openEditor(
    t,
    () =>
      fixture({
        merge: "C6:D6",
        args: "H1,2",
        setup: (s) => {
          s.getCell("H1").value = 1;
        },
      }),
    "resize-merge",
  );
  const small = { B4: 10, C4: 20, G1: 30, G2: true, G3: 0 };
  const stopped = { ...blocked, C4: undefined, B6: undefined };
  await e.cycle(small, (cells) => {
    assert.equal(cells.B4.ref, "B4:C4");
    saved(cells, "C4", 20, false);
  });
  const downloads = e.downloads.length;
  await e.edit("H1", "3");
  await e.tick();
  await e.display(stopped);
  await e.save("xlsx", false);
  assert.match(e.prompts.shift(), /Sales!B4/);
  assert.equal(e.downloads.length, downloads);
  await e.display(stopped);
  await press(e, "Control+z");
  await e.display(small);
  await press(e, "Control+y");
  const { cells } = await blockedCycle(e, { args: "H1,2" }, stopped);
  for (const a of body) assert.equal(cells[a]?.v, undefined, a);
  await e.sel("C6");
  await e.p.click('[data-ribbon-command="merge-center"]');
  await e.tick();
  await e.display(ready);
  await press(e, "Control+z");
  await e.display(stopped);
  await press(e, "Control+y");
  await e.cycle(ready, verifyReady);
});

for (const table of ["C3", "B3"]) {
  test(
    "an empty Excel table field cannot receive an array from " + (table === "C3" ? "outside" : "inside"),
    async (t) => {
      const inside = table === "B3";
      const options = { table, args: inside ? "3,1" : "3,2" };
      const e = await openEditor(t, () => fixture(options), "table-" + table);
      const { cells, xml } = await blockedCycle(e, options, {
        ...blocked,
        B5: undefined,
        G3: inside ? 500 : 0,
      });
      const def = (await xml("tables/table1")).documentElement;
      assert.equal(def.getAttribute("name"), "Orders");
      assert.equal(def.getAttribute("ref"), inside ? "B3:C6" : "C3:D6");
      for (const r of [4, 5, 6]) {
        saved(cells, (inside ? "C" : "D") + r, (r - 3) * 100, false);
        if (!inside || r > 4) assert.equal(cells[(inside ? "B" : "C") + r]?.v, undefined);
      }
    },
  );
}

for (const value of ["", 0, false]) {
  test("a stored " + JSON.stringify(value) + " blocks the spill until cleared", async (t) => {
    const e = await openEditor(
      t,
      () =>
        fixture({
          setup: (s) => {
            s.getCell("C6").value = value;
          },
        }),
      "literal-" + typeof value,
    );
    const { cells } = await blockedCycle(e, {}, blocked);
    saved(cells, "C6", value, false);
    await e.jump("C6");
    await press(e, "Delete");
    await e.cycle(ready, verifyReady);
  });
}

test("a competing array shrinking away releases a blocked formula without editing its anchor", async (t) => {
  const e = await openEditor(
    t,
    () =>
      fixture({
        args: "2,4",
        setup: (s) => {
          s.getCell("H1").value = 3;
          s.getCell("D2").value = { formula: "_xlfn.SEQUENCE(H1,2)" };
        },
      }),
    "competing-spills",
  );
  const first = { ...blocked, D4: 5, E4: 6, B5: undefined };
  const second = {
    B4: 10,
    C4: 20,
    D4: 30,
    E4: 40,
    B5: 50,
    C5: 60,
    D5: 70,
    E5: 80,
    G1: 360,
    G2: true,
    G3: 110,
  };
  await e.display(first);
  await e.edit("H1", "2");
  await e.tick();
  await e.display(second);
  await press(e, "Control+z");
  await e.display(first);
  await press(e, "Control+y");
  await e.cycle(second, (cells) => {
    assert.equal(cells.D2.ref, "D2:E3");
    assert.equal(cells.B4.ref, "B4:E5");
    for (const [a, v] of Object.entries(second)) saved(cells, a, v, a === "B4" || a[0] === "G");
  });
});

test("one-cell results, adjacent merges and adjacent tables are allowed", async (t) => {
  const e = await openEditor(t, () => fixture({ merge: "B4:C4", args: "1,1" }), "single-master");
  await e.cycle({ B4: 10, G1: 10, G2: true, G3: 0 }, (cells) => assert.equal(cells.B4.ref, "B4:B4"));
  for (const [name, opts] of [
    ["table", { table: "D3" }],
    ["merge", { merge: "D4:E6" }],
  ]) {
    await e.open(name + ".xlsx", await fixture(opts));
    await e.cycle(ready, verifyReady);
  }
});

test("formatted blanks allow spills and a cache-free independent recalculation", async (t) => {
  const e = await openEditor(
    t,
    () =>
      fixture({
        references: false,
        merge: "D4:E6",
        setup: (s) => {
          s.getCell("C6").numFmt = "0.00";
          s.getCell("G3").value = { formula: "SUM(B5:C6)" };
        },
      }),
    "styled-blank",
  );
  const result = sample(
    { B4: "SEQUENCE(3,2,10,10)", G3: "SUM(B5:C6)" },
    {
      B4: [
        [10, 20],
        [30, 40],
        [50, 60],
      ],
      G3: 180,
    },
  );
  await e.cycle(result.want, async (cells, data) => {
    verify(cells, result);
    assert.ok(cells.C6.style);
    await verifyRecalculation(data, result);
  });
});

test("the export audit detects stale data and lost array identity even while the formula is blocked", async (t) => {
  const options = { merge: "B5:C5" };
  const e = await openEditor(t, () => fixture(options), "blocked-cache");
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const master = doc.querySelector('c[r="B4"] f[ref="B4:B4"]');
      if (master) {
        master.setAttribute("ref", "B4:C6");
        const v = doc.createElement("v");
        v.textContent = "10";
        master.parentElement.append(v);
      }
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  const prompt = e.prompts.shift();
  assert.match(prompt, /array B4:B4/);
  assert.match(prompt, /blocked array cache/);
  await e.p.evaluate(() => window.resetParser());
  await blockedCycle(e, options, blocked);
});

test("record moves and automatic writes protect only the blocked anchor, never a stale formula", () => {
  const sheet = { cells: { "4:2": { formula: "=SEQUENCE(3)" }, "6:2": { raw: 0 } } };
  const anchor = { top: 4, bottom: 4, left: 2, right: 2 };
  const obstruction = { ...anchor, top: 6, bottom: 6 };
  const remember = arrayTarget(sheet, { row: 3, col: 1 }, "CWSMATRIX");
  remember([[1], [2], [3]], spillBlocker(sheet, 4, 2, 3, 1));
  for (const deduplicate of [true, false]) {
    assert.match(recordConflict(sheet, { body: anchor, deduplicate }), /配列/);
    assert.equal(recordConflict(sheet, { body: obstruction, deduplicate }), "");
  }
  assert.equal(canWriteTableArea(sheet, anchor), false);
  assert.equal(canWriteTableArea(sheet, obstruction), true);
  assert.equal(splitsSpill(sheet, obstruction), false);
  sheet.cells["4:2"] = { raw: 7 };
  assert.equal(canWriteTableArea(sheet, anchor), true);
  assert.equal(recordConflict(sheet, { body: anchor, deduplicate: true }), "");
});
