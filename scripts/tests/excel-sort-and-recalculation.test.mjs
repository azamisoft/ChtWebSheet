import JSZip from "jszip";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";
import { planFormula, planSortedValue } from "../../src/modules/workbook/edit-intent.js";
import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { openEditor, saved, inspect, doc, snapshot, press, roundTrip } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";
const fixture = (name) => readFile(new URL("./fixtures/excel-3c4ac2e/" + name, import.meta.url));
const matrix = JSON.parse(await fixture("matrix.json"));
const functions = JSON.parse(await fixture("functions.json"));
test("3c4ac2e / 336 checkpoints and 22 prefixed functions with two controls", () => {
  assert.equal(
    Object.values(matrix).reduce((n, r) => n + Object.keys(r.manifest).length * 2, 0),
    336,
  );
  assert.equal(Object.values(functions).filter((m) => m.code !== m.formula).length, 22);
  assert.equal(Object.keys(functions).length, 24);
  const literal = "=\"XLOOKUP(\"&'IFNA('!A1&Table1[IFS(x)]&Sheet1!SWITCH(A2)&_xlpm.AGGREGATE(9)&MyXLOOKUP(1)";
  assert.equal(functionSpelling(literal, "xlsx"), literal);
  assert.equal(invalidFunctionSpelling(literal), undefined);
  for (const { code, formula } of Object.values(functions)) {
    assert.equal(functionSpelling(code, "display"), formula);
    assert.equal(functionSpelling(code, "xlsx"), code);
    assert.equal(invalidFunctionSpelling(code), undefined);
    if (code !== formula) assert.ok(invalidFunctionSpelling(formula));
  }
});
for (const [name, { change, manifest }] of Object.entries(matrix)) {
  test("Force recalculation / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    const runs = [];
    for (const phase of [0, 1]) {
      if (phase) await e.edit(...change);
      const values = Object.fromEntries(
        Object.entries(manifest).map(([a, x]) => [a, x.want[phase] ?? x.want[0]]),
      );
      await e.cycle(values, (cells, { zip }) => {
        for (const [a, v] of Object.entries(values)) {
          saved(cells, a, v);
          assert.equal(cells[a].f, manifest[a].f.replace(/\bAGGREGATE\(/g, "_xlfn.AGGREGATE("));
        }
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
}
for (const source of ["typed", "native"]) {
  test("Force recalculation / " + source + " future functions", async (t) => {
    const e = await openEditor(t, fixture, "function-" + source);
    if (source === "typed") for (const [a, m] of Object.entries(functions)) await e.edit(a, "=" + m.formula);
    const runs = [];
    for (const phase of [0, 1]) {
      if (phase) await e.edit("A2", "40");
      const values = Object.fromEntries(Object.entries(functions).map(([a, x]) => [a, phase ? x.w : x.v]));
      await e.sel("D1");
      assert.equal(await e.p.locator("#formulaInput").inputValue(), "=" + functions.D1.formula);
      await e.cycle(values, (cells, { zip }) => {
        for (const [a, m] of Object.entries(functions)) {
          saved(cells, a, values[a]);
          assert.equal(cells[a].f, m.code, a);
        }
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
}
async function quickSort(e, address = "A2", direction = "asc") {
  await e.p.locator('[data-ribbon-tab="home"]').click();
  await e.sel(address);
  await e.p.locator('[data-ribbon-command="sort-filter"]').click();
  await e.p.locator('[data-home-sort-filter-action="sort-' + direction + '"]').click();
  await e.tick();
}
async function customSort(e, across) {
  const p = e.p;
  await e.sel("A1");
  await p
    .locator('.sheet-cell[data-address="' + (across ? "D6" : "F4") + '"]')
    .click({ modifiers: ["Shift"] });
  await p.locator('[data-ribbon-tab="data"]').click();
  await p.locator('[data-ribbon-command="data-sort-dialog"]').click();
  if (across) {
    await p.locator('[data-data-dialog-action="sort-options-toggle"]').click();
    await p.locator("[data-data-field='sortOrientation'][value='columns']").check();
    await p.waitForFunction(() => document.querySelector("[data-sort-axis-caption]")?.textContent === "行");
  }
  await p.locator('[data-data-field="header"]').check();
  await p.selectOption('[data-data-sort-key="0"]', "1");
  await p.selectOption('[data-data-sort-order="0"]', "asc");
  await p.locator('[data-data-dialog-action="ok"]').click();
}

for (const name of [
  "sort-asc",
  "sort-desc",
  "sort-mixed",
  "sort-formula",
  "sort-table",
  "axis-columns",
  "axis-rows",
  "axis-rows-static",
]) {
  test("Record mapping / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    const across = name === "axis-columns",
      custom = name.startsWith("axis-"),
      desc = name === "sort-desc";
    const values = {},
      formulas = {};
    const orders = [
      [10, 25, 1],
      [20, 70, 2],
      [30, 100, 3],
    ];
    if (desc) orders.reverse();
    for (const [i, [id, price, qty]] of orders.entries()) {
      const a = (n) => String.fromCharCode(65 + (across ? i + 1 : n)) + (across ? n + 1 : i + 2);
      [id, price, qty, price * qty, price * qty > 150 ? "review" : "ok", price * qty].forEach((v, j) => {
        values[a(j)] = v;
        formulas[a(j)] = null;
      });
      if (name !== "axis-rows-static")
        formulas[a(3)] =
          (name === "sort-mixed" ? "$" : "") + a(1) + "*" + a(2) + (name === "sort-mixed" ? "*$C$6" : "");
      formulas[a(4)] = "IF(" + a(3) + '>150,"review","ok")';
    }
    if (!custom) Object.assign(values, { D6: 465, E6: 1, F6: 465, D7: 25, F7: 25 });
    await roundTrip(
      e,
      () =>
        custom
          ? customSort(e, across)
          : quickSort(e, name === "sort-formula" ? "D2" : "A2", desc ? "desc" : "asc"),
      values,
      formulas,
    );
    if (!custom) {
      await e.edit("B2", "90");
      Object.assign(values, { B2: 90, D2: desc ? 270 : 90, D6: desc ? 435 : 530, D7: desc ? 25 : 90 });
      await e.cycle(values, (cells) => {
        for (const a of ["D2", "D3", "D4", "D6", "D7", "E2"]) saved(cells, a, values[a]);
        assert.equal(cells.D2.f, formulas.D2);
      });
    }
  });
}
for (const kind of ["stored", "removed", "resave", "static", "static-control"]) {
  test("Restore order / " + kind, async (t) => {
    const name = "restore-" + kind;
    const input = await inspect(await fixture(name + ".xlsx"));
    const e = await openEditor(t, fixture, name);
    const hasSort = !["removed", "static-control"].includes(kind);
    const values = {};
    if (kind.startsWith("static")) {
      if (hasSort) await quickSort(e);
      await e.sel("B3");
      await e.edit("A2", "60");
      Object.assign(
        values,
        hasSort
          ? { A2: 60, A3: 20, A4: 30, F1: "South", F2: 6, F3: "review" }
          : { A2: 60, A3: 10, A4: 20, F1: "North", F2: 2, F3: "ok" },
      );
    } else {
      for (const a of ["A2", "A3", "A4", "B2", "B3", "B4"]) values[a] = Number(input.cells[a].v);
      await e.display(values);
    }
    for (let phase = 0; phase < 2; phase++) {
      await e.cycle(values, async (cells, data) => {
        for (const [a, v] of Object.entries(values)) saved(cells, a, v, a.startsWith("F"));
        if (!kind.startsWith("static"))
          for (const [a, m] of Object.entries(input.cells)) if (m.f) assert.equal(cells[a].f, m.f, a);
        assert.equal(!!(await data.xml("worksheets/sheet1")).querySelector("sortState"), hasSort);
      });
    }
    if (kind === "static") {
      await e.p.locator('[data-ribbon-tab="data"]').click();
      await e.p.locator('[data-ribbon-command="data-reapply-filter"]').click();
      await e.tick();
      await e.display({ A2: 20, A3: 30, A4: 60, F1: "East", F2: 7 });
    }
  });
}
for (const [kind, addr, option] of [
  ["down", "B2", "shift-down"],
  ["up", "B2", "shift-up"],
  ["right", "A2", "shift-right"],
  ["left", "A2", "shift-left"],
  ["top", "A1", "shift-down"],
  ["header", "B1", "shift-up"],
  ["whole", "B1", "entire-column"],
  ["wholeRow", "B2", "entire-row"],
  ["rename", "B1", "edit"],
  ["delete", "B1", "entire-column"],
  ["both", "A1", "shift-down"],
]) {
  test("Table identity / " + kind, async (t) => {
    const e = await openEditor(t, fixture, "field-" + kind);
    const p = e.p;
    const whole = kind === "whole",
      drop = kind === "delete",
      body = kind === "wholeRow",
      both = kind === "both",
      rename = kind === "rename";
    const fee = rename ? "NewFee" : "Fee",
      move = body || both;
    const header = both ? 2 : 1;
    const labels = drop ? ["ID"] : whole ? ["ID", "Column2", fee] : ["ID", fee];
    const expected = {},
      formulas = {};
    labels.forEach((v, i) => {
      const a = "ABC"[i] + header;
      expected[a] = v;
      formulas[a] = null;
    });
    for (let i = 1; i <= 3; i++) {
      const row = i + 1 + Number(move);
      expected["A" + row] = i;
      if (!drop) expected[(whole ? "C" : "B") + row] = i * 100;
    }
    const pos = (i) => (whole ? "F" : drop ? "D" : "E") + (6 + i + Number(body));
    (drop ? ["#REF!", "#REF!", "#REF!", "#REF!", 6, -1] : [600, "review", 600, 200, 6, 600]).forEach(
      (v, i) => (expected[pos(i)] = v),
    );
    const arg = drop ? "#REF!" : rename ? "SalesData[[NewFee]]" : "SalesData[Fee]";
    formulas[pos(0)] = "SUM(" + arg + ")";
    formulas[pos(2)] = "SUM(" + (drop ? "#REF!" : whole ? "C2:C4" : move ? "B3:B5" : "B2:B4") + ")";
    formulas[pos(3)] = "SUMIF(SalesData[ID],2," + arg + ")";
    const verify = async (cells, { xml }) => {
      const table = await xml("tables/table1");
      assert.equal(table.documentElement.getAttribute("name"), "SalesData");
      assert.equal(
        table.documentElement.getAttribute("ref"),
        "A" + header + ":" + "ABC"[labels.length - 1] + (4 + Number(move)),
      );
      assert.deepEqual(
        [...table.querySelectorAll("tableColumn")].map((n) => n.getAttribute("name")),
        labels,
      );
      for (let i = 0; i < 6; i++) saved(cells, pos(i), expected[pos(i)]);
    };
    const action = async () => {
      if (rename) return e.edit(addr, "NewFee");
      await e.sel(addr);
      if (both) await p.locator('.sheet-cell[data-address="B1"]').click({ modifiers: ["Shift"] });
      const op = ["up", "left", "delete", "header"].includes(kind) ? "delete" : "insert";
      await p.locator('[data-ribbon-tab="home"]').click();
      await p.locator('[data-ribbon-command="' + op + '-cells"]').click();
      await p.locator('#cellStructureDialog input[value="' + option + '"]').check();
      await p.locator('#cellStructureDialog [data-cell-structure-action="ok"]').click();
    };
    if (!both && option.startsWith("shift-")) {
      const original = await snapshot(e);
      await e.edit("G1", "before");
      await e.tick();
      const initial = await snapshot(e);
      assert.equal(initial.G1, "before");
      await action();
      assert.match(
        await p.locator("#messageBoxText").innerText({ timeout: 2500 }),
        /テーブル.*行全体.*列全体/,
      );
      await p.locator("#messageBox [data-message-box-close]").click();
      await p.locator('#cellStructureDialog [data-cell-structure-action="cancel"]').click();
      assert.deepEqual(await snapshot(e), initial);
      // A rejected shift must not consume the next undo or invalidate redo.
      await press(e, "Control+z");
      assert.deepEqual(await snapshot(e), original);
      await press(e, "Control+y");
      assert.deepEqual(await snapshot(e), initial);
      await press(e, "Control+z");
      assert.deepEqual(await snapshot(e), original);
      await e.cycle(expected, verify);
    } else await roundTrip(e, action, expected, formulas, verify);
  });
}

test("Semantic audit catches record and table damage even with matching caches", async () => {
  const cells = {
    "1:1": { row: 1, col: 1, raw: "Fee" },
    "2:1": { row: 2, col: 1, raw: 30 },
    "2:2": { row: 2, col: 2, formula: "=A2*1" },
    "2:3": { row: 2, col: 3, formula: "=AGGREGATE(9,4,A2:A2)" },
  };
  const sheet = {
    name: "Orders",
    cells,
    tables: [{ name: "Sales", range: { left: 1, right: 1, top: 1, bottom: 2 }, columns: [{ name: "Fee" }] }],
  };
  const audit = async ({ ref = "A1:A2", field = "Fee", prefix = "_xlfn.", link = "rId8" } = {}) => {
    const zip = new JSZip();
    const root = "xl/worksheets/";
    zip.file(
      root + "_rels/sheet1.xml.rels",
      '<Relationships><Relationship Type="test/table" Target="../tables/table7.xml" Id="rId8"/></Relationships>',
    );
    zip.file(
      "xl/tables/table7.xml",
      '<table name="Sales" ref="' +
        ref +
        '"><tableColumns><tableColumn name="' +
        field +
        '"/></tableColumns></table>',
    );
    const formula = prefix + "AGGREGATE(9,4,A2:A2)";
    zip.file(
      root + "sheet1.xml",
      '<worksheet xmlns:r="test"><sheetData><row><c r="A1" t="inlineStr"><is><t>' +
        cells["1:1"].raw +
        '</t></is></c></row><row><c r="A2"><v>' +
        cells["2:1"].raw +
        '</v></c><c r="B2"><f>' +
        cells["2:2"].formula.slice(1) +
        '</f><v>30</v></c><c r="C2"><f>' +
        formula +
        '</f><v>30</v></c></row></sheetData><tableParts><tablePart r:id="' +
        link +
        '"/></tableParts></worksheet>',
    );
    const issues = [];
    await verifyValueSemantics(
      zip,
      { sheets: [sheet] },
      (_, v) => issues.push(v),
      {
        columnName: (i) => "ABC"[i - 1],
        mac: false,
        expectedSerial: () => undefined,
        spillFor: () => null,
        expectedCache: () => 30,
        // Simulate the writer and expected-formula builder sharing the same bug.
        expectedFormula: (c) => (c.col === 3 ? formula : c.formula.slice(1)),
      },
      (s) => doc(s).documentElement,
    );
    return issues.sort();
  };
  assert.deepEqual(await audit(), []);
  assert.deepEqual(await audit({ link: "missing" }), ["Orders!A1 / table missing"]);
  assert.deepEqual(await audit({ ref: "A1:A3" }), ["Orders!A1 / table bounds"]);
  assert.deepEqual(await audit({ field: "Wrong" }), ["Orders!A1 / table field"]);
  assert.deepEqual(await audit({ prefix: "" }), ["Orders!C2 / function prefix AGGREGATE"]);
  cells["1:1"].raw = "Other";
  planSortedValue(cells["2:1"]);
  cells["2:1"].raw = 29;
  planFormula(cells["2:2"], "=A2*1");
  cells["2:2"].formula = "=A3*1";
  assert.deepEqual(await audit(), [
    "Orders!A1 / table header",
    "Orders!A2 / sort record",
    "Orders!B2 / formula reference edit",
  ]);
});
