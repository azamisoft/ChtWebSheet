import { verifyTableRules } from "../../src/modules/workbook/excel-table-audit.js";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { session } from "./helpers/excel-session.mjs";
import { inspect, saved, snapshot, doc } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { mapFormulaSheets } from "../../src/modules/formula/excel-references.js";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";

// Both inputs have a table with a calculated column, a workbook name, a
// custom validation and conditional formatting. local adds a different
// sheet-scoped RateValue on each tab. No fixture contains user data.
const fixture = (name) => readFile(new URL("./fixtures/excel-38178e1/" + name + ".xlsx", import.meta.url));
const original = ["Sales", "Costs", "Report"];

async function editor(t, name = "local") {
  const e = await session(t);
  const { p, open } = e;
  await open("source.xlsx", await fixture(name));
  const tab = (i) => p.locator('.sheet-tab[data-sheet-index="' + i + '"]');
  const tick = () =>
    p.evaluate(() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(() => done()))));
  const order = () => p.locator(".sheet-tab").allTextContents();
  const choose = async (i, modifiers = []) => {
    await tab(i).click({ modifiers });
    await tick();
  };
  const menu = async (i, m) => {
    await tab(i).click({ button: "right" });
    await p.locator('#sheetTabContextMenu [data-sheet-menu-action="' + m + '"]').click();
  };
  const rename = async (i, n) => {
    await menu(i, "rename");
    const box = p.locator(".sheet-tab-rename-input");
    await box.fill(n);
    await box.press("Enter");
    await tick();
  };
  const remove = async (i) => {
    await menu(i, "delete");
    await p.locator('[data-message-box-result="delete"]').click();
    await tick();
  };
  const move = async (i, before = "__end", copy = false) => {
    await menu(i, "move-copy");
    await p.locator('[data-data-field="sheetMoveBeforeIndex"]').selectOption(before);
    if (copy) await p.locator('[data-data-field="sheetMoveCreateCopy"]').check();
    await p.locator('[data-data-dialog="sheet-move-copy"] [data-data-dialog-action="ok"]').click();
    await tick();
  };
  const show = async (i, values) => {
    if (i != null) await choose(i);
    await tick();
    const actual = await snapshot(e);
    for (const [a, v] of Object.entries(values)) assert.equal(actual[a], String(v), "grid " + i + "!" + a);
  };
  const history = async (before, after, undo, redo) => {
    assert.deepEqual(await order(), after);
    await p.keyboard.press("Control+z");
    await tick();
    assert.deepEqual(await order(), before, "undo");
    if (undo) await undo();
    await p.keyboard.press("Control+y");
    await tick();
    assert.deepEqual(await order(), after, "redo");
    if (redo) await redo();
  };
  const roundtrip = async (check, validate, blankIndexes = []) => {
    await check();
    const names = await order();
    const active = await p.locator(".sheet-tab.is-active").textContent();
    const bytes = await e.save();
    assert.deepEqual(e.prompts, []);
    const data = await inspect(bytes);
    const book = await data.xml("workbook");
    const savedNames = [...book.querySelectorAll("sheets sheet")].map((s) => s.getAttribute("name"));
    assert.deepEqual(savedNames, names);
    const locals = [...book.querySelectorAll('definedName[name="RateValue"]')];
    if (name === "local") {
      const ownerNames = names.filter((_, i) => !blankIndexes.includes(i));
      assert.equal(locals.length, ownerNames.length);
      const owners = locals.map((n) => {
        const owner = names[+n.getAttribute("localSheetId")];
        assert.equal(n.textContent.replaceAll("'", ""), owner + "!$E$1");
        return owner;
      });
      assert.deepEqual(owners.sort(), ownerNames.sort());
    }
    if (validate) await validate({ ...data, book });
    await open("saved.xlsx", bytes, active);
    assert.deepEqual(await order(), names);
    await check();
    assert.deepEqual(e.errors, []);
    assert.deepEqual(e.prompts, []);
    return data;
  };
  return { ...e, tick, order, choose, menu, rename, remove, move, show, history, roundtrip };
}

async function rules({ xml, book }, ref) {
  const sheet = await xml("worksheets/sheet1");
  assert.equal(sheet.querySelector("cfRule formula").textContent, "B2>" + ref);
  assert.equal(sheet.querySelector("dataValidation formula1").textContent, "G3>" + ref);
  assert.equal(
    (await xml("tables/table1")).querySelector("calculatedColumnFormula").textContent,
    "B2*" + ref,
  );
  assert.equal(book.querySelector('definedName[name="Factor"]').textContent, ref);
}

test("delete and reuse the sheet name cannot revive a range, name, validation, rule or template", async (t) => {
  const e = await editor(t);
  await e.remove(1);
  const report = { C1: "#REF!", C2: 10, C3: 60, C4: -1, C5: "#REF!", C6: "Costs!A1", C7: -1, E2: 20 };
  await e.history(
    original,
    ["Sales", "Report"],
    () => e.show(2, { C1: 2, C4: 2, C5: 2, E2: 20 }),
    () => e.show(1, report),
  );
  await e.rename(1, "Costs");
  const { zip } = await e.roundtrip(
    async () => {
      await e.show(1, report);
      await e.show(0, { C2: "#REF!", F1: 60, F4: "#REF!", F5: -1, G2: "Costs!A1", E2: 5 });
    },
    async (d) => {
      await rules(d, "#REF!");
      saved(d.cells, "C2", "#REF!");
      saved(d.cells, "F5", -1);
      const dest = await d.xml("worksheets/sheet2");
      assert.equal(dest.querySelector('c[r="C5"] f').textContent, "SUM(#REF!)");
      assert.equal(dest.querySelector('c[r="C6"] f').textContent, '"Costs!A1"');
    },
  );
  await recalculate([{ zip, values: { F1: 60, F5: -1 } }]);
});

test("rename, undo, redo and extend a calculated column using the renamed precedent", async (t) => {
  const e = await editor(t, "sales");
  await e.rename(1, "Unit Rate");
  await e.history(original, ["Sales", "Unit Rate", "Report"]);
  await e.choose(0);
  await e.edit("B5", "40");
  const { zip } = await e.roundtrip(
    async () => {
      await e.show(2, { C1: 2, C4: 2, C5: 2, C6: "Costs!A1" });
      await e.show(0, { F1: 100, F2: 60, F3: 10, F4: 200, F5: 2, C5: 80, G2: "Costs!A1" });
    },
    async (d) => {
      await rules(d, "'Unit Rate'!$A$1");
      assert.equal(d.cells.C5.f, "B5*'Unit Rate'!$A$1");
      saved(d.cells, "F4", 200);
    },
  );
  await recalculate([{ zip, values: { F1: 100, F2: 60, F3: 10, F4: 200, F5: 2, C5: 80 } }]);
});

for (const first of [false, true])
  test(
    "copy " +
      (first ? "before" : "after") +
      " original preserves distinct tables, self references and local names",
    async (t) => {
      const e = await editor(t);
      const order = first ? ["Sales (2)", ...original] : [...original, "Sales (2)"];
      await e.move(0, first ? "0" : "__end", true);
      await e.history(original, order);
      const i = first ? 0 : 3;
      await e.choose(i);
      await e.edit("B2", "100");
      await e.edit("E1", "33");
      const updated = { F1: 150, F2: 150, F3: 100, F4: 300, C2: 200, E2: 33, E3: 33 };
      const { zip } = await e.roundtrip(
        async () => {
          await e.show(first ? 1 : 0, { F1: 60, F2: 60, F3: 10, F4: 120, E2: 5 });
          await e.show(first ? 3 : 2, { C1: 2, C2: 10, C3: 60, E2: 20 });
          await e.show(i, updated);
        },
        async (d) => {
          const copy = await d.xml("worksheets/sheet" + (i + 1));
          const table = await d.xml("tables/table" + (first ? 1 : 2));
          const n = table.documentElement.getAttribute("name");
          assert.notEqual(n.toLowerCase(), "orders");
          assert.equal(copy.querySelector('c[r="F1"] f').textContent, "SUM(" + n + "[Fee])");
          assert.equal(copy.querySelector('c[r="F3"] f').textContent, "'Sales (2)'!B2");
          assert.equal(copy.querySelector('c[r="F4"] v').textContent, "300");
        },
      );
      if (first) await recalculate([{ zip, values: updated }]);
    },
  );

test("moves and inserts follow scope owners, including the undo and redo path", async (t) => {
  const e = await editor(t);
  const moved = ["Costs", "Report", "Sales"];
  await e.move(0);
  await e.history(
    original,
    moved,
    () => e.show(0, { E2: 5 }),
    () => e.show(2, { E2: 5 }),
  );
  await e.menu(1, "insert");
  await e.p.locator('[data-data-dialog="sheet-insert"] [data-data-dialog-action="ok"]').click();
  await e.tick();
  const after = await e.order();
  assert.equal(after.length, 4);
  assert.deepEqual([after[0], after[2], after[3]], moved);
  await e.history(moved, after);
  await e.roundtrip(
    async () => {
      await e.show(0, { E2: 10, E3: 10 });
      await e.show(2, { E2: 20, E3: 20 });
      await e.show(3, { E2: 5, F1: 60, F4: 120 });
    },
    undefined,
    [1],
  );
});

test("deleting the table owner invalidates structured references before a new owner can reuse its name", async (t) => {
  const e = await editor(t);
  await e.remove(0);
  await e.history(original, ["Costs", "Report"], () => e.show(2, { C2: 10, C3: 60 }));
  await e.rename(0, "Sales");
  await e.roundtrip(
    async () => {
      await e.show(0, { C1: "#REF!", E2: 10 });
      await e.show(1, { C1: 2, C2: "#REF!", C3: "#REF!", E2: 20 });
    },
    async (d) => {
      const report = await d.xml("worksheets/sheet2");
      assert.equal(report.querySelector('c[r="C3"] f').textContent, "SUM(#REF!)");
      assert.equal(d.zip.file(/^xl\/tables\/table\d+.xml$/).length, 0);
    },
  );
});

test("group copy binds references within the copied group; group move and delete preserve the originals", async (t) => {
  const e = await editor(t);
  await e.choose(1, ["Meta"]);
  await e.move(1, "__end", true);
  const copies = [...original, "Sales (2)", "Costs (2)"];
  await e.history(original, copies);
  // Clear the multi-selection before editing a single copied sheet.
  await e.choose(2);
  await e.choose(4);
  await e.edit("A1", "4");
  await e.roundtrip(
    async () => {
      await e.show(0, { C2: 20, F4: 120, F5: 2, E2: 5 });
      await e.show(3, { C2: 40, F4: 240, F5: 4, E2: 5 });
      await e.show(4, { A1: 4, C1: 10, E2: 10 });
    },
    async (d) => {
      const s = await d.xml("worksheets/sheet4");
      assert.equal(s.querySelector("cfRule formula").textContent, "B2>'Costs (2)'!$A$1");
      assert.equal(s.querySelector("dataValidation formula1").textContent, "G3>'Costs (2)'!$A$1");
      assert.equal(
        (await d.xml("tables/table2")).querySelector("calculatedColumnFormula").textContent,
        "B2*'Costs (2)'!$A$1",
      );
    },
  );
  await e.choose(3);
  await e.choose(4, ["Meta"]);
  await e.move(4, "0");
  const front = ["Sales (2)", "Costs (2)", ...original];
  await e.history(copies, front);
  await e.show(4, { C3: 60, E2: 20 });
  await e.choose(0);
  await e.choose(1, ["Meta"]);
  await e.remove(1);
  await e.history(front, original);
  await e.roundtrip(async () => {
    await e.show(2, { C1: 2, C3: 60, E2: 20 });
    await e.show(0, { C2: 20, F4: 120, E2: 5 });
  });
});

test("Agent preview, original view, apply, undo and delete share the editor's name bindings", async (t) => {
  const e = await editor(t);
  const run = (method, ...args) =>
    e.p.evaluate(([key, args]) => window.ChtWebSheetAgentRuntime.operations[key](...args), [method, args]);
  const preview = await run("previewOps", [
    { type: "renameSheet", sheetName: "Costs", newName: "Unit Rate" },
  ]);
  assert.ok(preview.previewId);
  await run("setPreviewVisible", preview.previewId, false);
  assert.deepEqual(await e.order(), original);
  await run("setPreviewVisible", preview.previewId, true);
  await run("commitPreview", preview.previewId, { expectedOpsCount: 1 });
  const renamed = ["Sales", "Unit Rate", "Report"];
  await e.history(original, renamed);
  await e.choose(0);
  await e.edit("B5", "40");
  await e.show(0, { C5: 80, F4: 200 });
  const copy = await run("previewOps", [{ type: "duplicateSheet", sheetName: "Sales", newName: "Review" }]);
  await run("setPreviewVisible", copy.previewId, false);
  await e.show(2, { C1: 2, C3: 100, E2: 20 });
  await run("setPreviewVisible", copy.previewId, true);
  await run("commitPreview", copy.previewId);
  await e.history(renamed, ["Sales", "Review", "Unit Rate", "Report"]);
  await e.choose(1);
  await e.edit("B2", "100");
  await e.show(1, { F1: 190, F3: 100, F4: 380, E2: 5 });
  await run("applyOps", [{ type: "moveSheet", sheetName: "Review", position: "end" }]);
  assert.deepEqual(await e.order(), [...renamed, "Review"]);
  const del = await run("previewOps", [{ type: "deleteSheet", sheetName: "Unit Rate" }]);
  await e.show(2, { F1: 190, F4: "#REF!", F5: -1, E2: 5 });
  await run("clearPreview", { restore: true, quiet: true });
  await e.show(3, { F1: 190, F4: 380, E2: 5 });
  await run("applyOps", [{ type: "deleteSheet", sheetName: "Unit Rate" }]);
  await e.roundtrip(
    async () => {
      await e.show(1, { C1: "#REF!", C2: 10, C3: 100, E2: 20 });
      await e.show(2, { F1: 190, F4: "#REF!", F5: -1, E2: 5 });
      await e.show(0, { F1: 100, F4: "#REF!", E2: 5 });
    },
    (d) => rules(d, "#REF!"),
  );
});

test("deleted references consume a whole operand without changing literals, external links or other sheets", () => {
  const remove = (source) =>
    mapFormulaSheets(source, (ns) => (ns[0].toLowerCase() === "o'brien" ? null : undefined));
  for (const ref of [
    "$A$1",
    "A1:B7",
    "$C:$D",
    "1:$5",
    "Local",
    "A2#",
    "Tab[[#Data],[Fee]]",
    "名_前",
    "My.Name",
  ]) {
    assert.equal(remove("=SUM('O''Brien'!" + ref + ",Other!A1)"), "=SUM(#REF!,Other!A1)", ref);
  }
  for (const text of [
    '="O\'Brien!A1"',
    "='[1]O''Brien'!A1",
    "=Other!A1",
    "=T[Other!A1]",
    "=INDIRECT(\"'O''Brien'!A1\")",
  ])
    assert.equal(remove(text), text);
});

test("save audit detects swapped tab positions, local name collisions, stale formulas and orphaned bindings", async () => {
  const { zip } = await inspect(await fixture("local"));
  const model = {
    sheets: original.map((name) => ({ name, cells: {} })),
    definedNames: [
      { name: "Factor", scope: "workbook", refersTo: "=Costs!$A$1" },
      ...original.map((name, sheetIndex) => ({
        name: "RateValue",
        scope: "sheet",
        sheetIndex,
        refersTo: "=" + name + "!$E$1",
      })),
    ],
  };
  const path = "xl/workbook.xml",
    xml = await zip.file(path).async("text");
  const audit = async (mutated) => {
    zip.file(path, mutated);
    const losses = [];
    await verifyValueSemantics(
      zip,
      model,
      (_, v) => losses.push(v),
      { serializeFormula: (x) => x },
      (text) => doc(text).documentElement,
    );
    return losses;
  };
  assert.deepEqual(await audit(xml), []);
  assert.match((await audit(xml.replace('name="Sales"', 'name="Other"'))).join(), /sheet order/);
  assert.match(
    (await audit(xml.replace('localSheetId="2"', 'localSheetId="1"'))).join(),
    /duplicate defined name/,
  );
  assert.match((await audit(xml.replace("Costs!$E$1", "Sales!$E$1"))).join(), /1:RateValue.*reference edit/);
  assert.match(
    (await audit(xml.replace('localSheetId="0"', 'localSheetId="9"'))).join(),
    /unexpected defined name/,
  );
  assert.match(
    (
      await audit(
        xml.replace("</definedNames>", '<definedName name="Fake">#N/A</definedName></definedNames>'),
      )
    ).join(),
    /unexpected defined name/,
  );
});

test("Agent validates the projected order before writing and resolves each structural target at execution", async (t) => {
  const e = await editor(t);
  const run = (method, ...args) =>
    e.p.evaluate(([key, args]) => window.ChtWebSheetAgentRuntime.operations[key](...args), [method, args]);
  const move = { type: "moveSheet", sheetName: "Sales", position: "end" };
  const del = { type: "deleteSheet", sheetName: "Costs" };
  for (const invalid of [
    [move, del, del],
    [move, del, { type: "setCell", sheetName: "Costs", cell: "A1", value: 777 }],
    [{ type: "setCell", sheetName: "Missing", cell: "B2", value: 999 }],
    [{ type: "renameSheet", sheetName: "Sales", newName: "rEport" }],
  ]) {
    await assert.rejects(run("applyOps", invalid), /シート/);
    assert.deepEqual(await e.order(), original);
    await e.show(0, { B2: 10, F1: 60, F4: 120 });
  }
  const preview = await run("previewOps", [move, del]);
  assert.deepEqual(
    preview.results.map((r) => r.sheetName),
    ["Sales", "Costs"],
  );
  assert.deepEqual(await e.order(), ["Report", "Sales"]);
  await e.show(0, { C1: "#REF!", C2: 10, C4: -1, E2: 20 });
  await run("clearPreview", { restore: true, quiet: true });
  assert.deepEqual(await e.order(), original);
  const rename = { type: "renameSheet", sheetName: "Costs", newName: "Unit Rate" };
  const result = await run("previewOps", [
    move,
    rename,
    { type: "setCell", sheetName: "unit rate", cell: "A1", value: 3 },
  ]);
  await run("commitPreview", result.previewId);
  await e.history(original, ["Unit Rate", "Report", "Sales"]);
  await e.roundtrip(async () => {
    await e.show(1, { C1: 3, C2: 10, C3: 60, E2: 20 });
    await e.show(2, { C2: 30, F1: 60, F4: 180, E2: 5 });
  });
});

test("conditional formats and validation cannot silently retain the obsolete name in saved XML", async () => {
  const { xml, zip } = await inspect(await fixture("sales"));
  const part = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const parse = (text) => doc(text).documentElement;
  const sheet = { excelConditions: [{ ref: "B2:B4", rules: [{ formulas: ["B2>Costs!$A$1"] }] }] };
  const validations = (await xml("worksheets/sheet1")).querySelector("dataValidations").outerHTML;
  const audit = (source) => {
    const losses = [];
    verifyTableRules(
      sheet,
      source,
      (_, extended) => (extended ? "" : validations),
      (a, msg) => losses.push([a, msg]),
      parse,
    );
    return losses;
  };
  assert.deepEqual(audit(part), []);
  assert.deepEqual(audit(part.replace("B2&gt;Costs!", "B2&gt;Old!")), [
    ["B2:B4", "conditional formatting references"],
  ]);
  assert.deepEqual(audit(part.replace("G3&gt;Costs!", "G3&gt;Old!")), [
    ["sheet", "table validation bindings"],
  ]);
});
