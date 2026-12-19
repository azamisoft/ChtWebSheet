import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { openEditor, saved, column } from "./helpers/excel-editor.mjs";
import { session } from "./helpers/excel-session.mjs";
const fixture = (name) => readFile(new URL("./fixtures/excel-c484907/" + name, import.meta.url));
const matrix = JSON.parse(await fixture("matrix.json"));
test("c484907 covers all 336 direct formula results", () => {
  assert.equal(
    Object.values(matrix).reduce((n, r) => n + Object.keys(r.manifest).length * 2, 0),
    336,
  );
});
for (const [name, { change, manifest }] of Object.entries(matrix)) {
  test("Edit and reopen / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    for (const phase of [0, 1]) {
      if (phase) await e.edit(...change);
      const values = Object.fromEntries(
        Object.entries(manifest).map(([a, x]) => [a, x.want[phase] ?? x.want[0]]),
      );
      await e.cycle(values, (cells) => {
        for (const [a, v] of Object.entries(values)) {
          saved(cells, a, v);
          assert.equal(cells[a].f, manifest[a].f);
        }
      });
    }
  });
}
const snapshot = (e) =>
  e.p.evaluate(() =>
    Object.fromEntries(
      [..."ABCDEFG"].flatMap((c) =>
        Array.from({ length: 13 }, (_, i) => {
          const a = c + (i + 1);
          return [
            a,
            document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent ?? "",
          ];
        }),
      ),
    ),
  );
async function press(e, key) {
  await e.p.keyboard.press(key);
  await e.tick();
}
async function roundTrip(e, action, expected, formulas = {}, verify = () => {}) {
  const initial = await snapshot(e);
  await action();
  await e.tick();
  await e.display(expected);
  const changed = await snapshot(e);
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), initial, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), changed, "redo");
  await e.cycle(expected, async (cells, data) => {
    for (const [a, f] of Object.entries(formulas)) {
      if (f !== null) assert.equal(cells[a]?.f, f, a + " reference");
      saved(cells, a, expected[a], f !== null);
    }
    await verify(cells, data);
  });
}
const bindings = {
  namedBoth: [
    { E1: 25, E2: 1025, E3: 25, E4: "ok" },
    { E1: "A1_Tax", E2: "A1_Tax+B1", E3: "IFERROR(A1_Tax,0)", E4: 'IF(A1_Tax>100,"check","ok")' },
  ],
  structuredBoth: [
    { E1: 600, E2: 605, E3: 200, E4: "check" },
    {
      E1: "SUM(Fees[A1])",
      E2: "SUM(Fees[A1])+B2",
      E3: "AVERAGE(Fees[A1])",
      E4: 'IF(SUM(Fees[A1])>500,"check","ok")',
    },
  ],
  offLeft: [{ C1: 777, C2: "#REF!", C3: 0, C4: 501 }, { C1: "IFERROR(#REF!,777)", C4: "$A1+1" }, "C1"],
  offTop: [
    { D1: 777, D2: "#REF!", D3: 0, D4: 501 },
    { D1: "IFERROR(#REF!,777)", D4: "A$1+1" },
    "D1",
    "D2",
    "D5",
  ],
  offRight: [
    { E1: 777, E2: 500, E3: 300, E4: 1002 },
    { E1: "IFERROR(#REF!,777)", E2: "IFERROR(#REF!,500)", E4: "B1+2" },
  ],
  offBottom: [
    { D2: 777, D3: 555, D4: 321, D5: 27 },
    { D2: "IFERROR(#REF!,777)", D3: "IFERROR(#REF!,555)", D5: "A2+2" },
    "D2",
  ],
  safeMixed: [
    { E1: "A11000", E2: 2000, E3: 1000, E4: 3000 },
    { E1: '"A1"&B1', E2: "$A1+B$1+$A$1", E4: "SUM(B1:B2)" },
  ],
  logMasked: [
    { E1: Math.log10(300), E2: Math.log10(300), E3: "check", E4: 1000 },
    { E1: "IFERROR(LOG10(B3),0)", E4: "B1+C1" },
  ],
};
for (const [tag, [results, formulas, to = "E1", from = "D1", end = "D4"]] of Object.entries(bindings)) {
  test("Reference identity / " + tag, async (t) => {
    const e = await openEditor(t, fixture, "probe-" + tag);
    await roundTrip(e, () => e.paste(from, to, "ordinary", undefined, end), results, formulas);
    if (tag === "structuredBoth" || tag === "namedBoth") {
      await e.edit("A2", "150");
      await e.display(
        tag === "structuredBoth" ? { D1: 650, E1: 650, E4: "check" } : { D1: 150, E1: 150, E4: "check" },
      );
    }
  });
}
const changes = {
  down: [
    "shift-down",
    { E5: 200, E6: 200, E7: 10, E8: 100, E9: 600, F5: 100, F6: "ok", F8: 200, F9: 200 },
    { E5: "B4", E6: "$B$4", E8: "B3", E9: "SUM(B3:B5)" },
    "B$4",
  ],
  up: [
    "shift-up",
    { E5: 200, E6: 200, E7: 10, E8: "#REF!", E9: 500, F5: 888, F6: "ok", F8: 200, F9: 200 },
    { E5: "B2", E6: "$B$2", E8: "#REF!", F5: "IFERROR(#REF!,888)", E9: "SUM(B2:B3)" },
    "B$2",
  ],
  left: [
    "shift-left",
    { E7: 10, E8: "#REF!", F5: 888, F7: "ok" },
    { E7: "B2", E8: "#REF!", F5: "IFERROR(#REF!,888)" },
    "B$3",
  ],
  right: ["shift-right", { E7: 10, E8: 100, F5: 100, F7: "ok" }, { E7: "D2", E8: "C2" }, "B$3"],
  row: [
    "entire-row",
    { E6: 200, E7: 200, E8: 10, E10: 600, F9: 200 },
    { E6: "B4", E7: "$B$4", E10: "SUM(B3:B5)" },
    "B$4",
  ],
  col: [
    "entire-column",
    { F5: 200, F6: 200, F7: 10, F9: 600, G8: 200 },
    { F5: "C3", F6: "$C$3", F9: "SUM(C2:C4)" },
    "C$3",
  ],
  delRow: [
    "entire-row",
    { E4: 200, E5: 200, E6: "#REF!", F4: 888, F7: 200 },
    { E4: "B2", F4: "IFERROR(#REF!,888)" },
    "B$2",
  ],
  delCol: [
    "entire-column",
    { D5: "#REF!", D7: 10, E5: 888 },
    { D5: "#REF!", D7: "B2", E5: "IFERROR(#REF!,888)" },
    "#REF!",
  ],
  log: ["entire-row", { E6: 2, E7: Math.log10(200) }, { E6: "LOG10(B3)", E7: "IFERROR(LOG10(B4),-10)" }, "B$4"],
  table: [
    "entire-column",
    { F5: 600, G5: "review" },
    { F5: "SUM(Fees[A1])", G5: 'IF(SUM(Fees[A1])>500,"review","ok")' },
    "C$3",
  ],
};
async function changeCells(e, address, option, remove) {
  await e.sel(address);
  const p = e.p;
  await p.locator('[data-ribbon-tab="home"]').click();
  await p.locator('[data-ribbon-command="' + (remove ? "delete" : "insert") + '-cells"]').click();
  await p.locator('#cellStructureDialog input[value="' + option + '"]').check();
  await p.locator('#cellStructureDialog [data-cell-structure-action="ok"]').click();
  await e.tick();
}
for (const [tag, [option, values, formulas, addr]] of Object.entries(changes)) {
  test("Structure dependencies / " + tag, async (t) => {
    const e = await openEditor(t, fixture, "change-" + tag);
    await roundTrip(
      e,
      () =>
        changeCells(e, tag === "table" ? "A1" : "B2", option, ["up", "left", "delRow", "delCol"].includes(tag)),
      values,
      formulas,
      async (cells, { xml }) => {
        const ref = addr === "#REF!" ? addr : "Sales!$" + addr;
        const book = await xml("workbook"),
          second = await xml("worksheets/sheet2");
        assert.equal(book.querySelector('definedName[name="Qty"]').textContent, ref);
        assert.equal(second.querySelector('c[r="A1"] f').textContent, ref);
        if (tag === "left" || tag === "right")
          assert.equal(
            second.querySelector('c[r="A2"] f').textContent,
            tag === "left" ? "Sales!B2" : "Sales!D2",
          );
        if (tag === "up" || tag === "left")
          assert.equal(second.querySelector('c[r="A3"] v').textContent, "777");
        if (tag === "table")
          assert.equal((await xml("tables/table1")).documentElement.getAttribute("ref"), "B1:C4");
      },
    );
    if (tag === "down" || tag === "up") {
      await e.edit(tag === "up" ? "B2" : "B4", "550");
      await e.display({ E5: 550, E6: 550, F6: "review", F8: 550, F9: 550 });
    }
  });
}
const text = [
  "1¥23",
  "12$34",
  "1,00",
  "1 2",
  "1,200.00",
  "12%",
  "12:00",
  "0:30:00",
  "(200)",
  "¥-100",
  "1E3",
  "12.5",
  "12$34.5",
];
for (const [mode, op] of [
  ["values", "add"],
  ["all", "add"],
  ["valuesNumberFormats", "add"],
  ["values", "multiply"],
  ["values", "none"],
]) {
  test("Paste operands / " + mode + " " + op, async (t) => {
    const e = await openEditor(t, fixture, "operate-" + mode + "-" + op);
    const values = column(
      "B",
      op === "none"
        ? text
        : [null, null, null, null, 1200, 0.12, 0.5, 1 / 48, -200, -100, 1000, 12.5, null].map((x) =>
            x === null ? "#VALUE!" : op === "add" ? 10 + x : 10 * x,
          ),
    );
    await roundTrip(
      e,
      () => e.paste("A1", "B1", mode, op === "none" ? undefined : op, "A13"),
      values,
      Object.fromEntries(Object.keys(values).map((a) => [a, null])),
    );
  });
}

const right = [
  {
    E1: 3,
    E2: 1001,
    E3: 102,
    E4: 1003,
    E5: 104,
    E6: 11000,
    E7: 1000,
    E8: "A1:1000",
    E9: 3,
    E10: 1100,
    E11: 100,
    E12: 1100,
  },
  {
    E1: "LOG10(B1)",
    E2: "B1+1",
    E3: "$A1+2",
    E4: "B$1+3",
    E5: "$A$1+4",
    E6: "SUM(B1:B2)",
    E7: "IFERROR(B1,777)",
    E8: '"A1:"&B1',
    E9: "IFERROR(LOG10(B1),-999)",
    E10: "SUM($A$1:B1)",
    E11: "ROUND(B1/10,1)",
    E12: "B1+$A$1",
  },
];
const copies = {
  right,
  rightF: right,
  rightFill: right,
  left: [
    { C1: "#REF!", C3: 102, C5: 104, C7: 777, C9: -999 },
    { C1: "LOG10(#REF!)", C3: "$A1+2", C5: "$A$1+4", C7: "IFERROR(#REF!,777)" },
    "D1",
    "D12",
    "C1",
  ],
  up: [
    { D1: "#REF!", D3: 103, D4: 104, D6: 777 },
    { D1: "#REF!+1", D3: "A$1+3", D6: "IFERROR(#REF!,777)" },
    "D2",
    "D12",
    "D1",
  ],
  down: [
    { D2: 3, D3: 1001, D4: 1002, D5: 103, D6: 104, D7: 1014 },
    { D2: "LOG10(A2)", D3: "A2+1", D4: "$A2+2", D5: "A$1+3", D7: "SUM(A2:A3)" },
    "D1",
    "D11",
    "D2",
  ],
  downFill: [{ D2: 3 }, { D2: "LOG10(A2)" }],
  cut: [
    { E1: 2, E2: 101, E6: 1100, E8: "A1:100" },
    { E1: "LOG10(A1)", E2: "A1+1", E6: "SUM(A1:A2)", E8: '"A1:"&A1' },
  ],
  named: [
    { E1: 14, E2: 1014, E3: 30, E4: 16, E5: 1014, E6: 11000 },
    {
      E1: "A1_Tax",
      E2: "A1_Tax+B1",
      E3: "Q1.Rate*2",
      E4: "B2_TOTAL",
      E5: "IFERROR(A1_Tax+B1,-999)",
      E6: "SUM(B1,B2)",
    },
    "D1",
    "D6",
  ],
  table: [
    { E1: 600, E2: 3, E3: 18, E4: 600, E5: 18 },
    {
      E1: "SUM(Fees[A1])",
      E2: "COUNT(Fees[A1])",
      E3: "SUM(Fees[Cost])",
      E4: "IFERROR(SUM(Fees[A1]),-5)",
      E5: "SUM(B2:B4)",
    },
    "D1",
    "D5",
  ],
};
for (const [tag, [expected, formulas, from = "D1", end = "D12", to = "E1"]] of Object.entries(copies)) {
  test("Copy and fill / " + tag, async (t) => {
    const e = await openEditor(t, fixture, "copy-" + tag);
    await roundTrip(
      e,
      async () => {
        if (tag.endsWith("Fill")) {
          await e.selectRange("D1", tag === "rightFill" ? "E12" : "D2");
          await press(e, tag === "rightFill" ? "Control+r" : "Control+d");
        } else if (tag === "cut") {
          await e.selectRange(from, end);
          await press(e, "Control+x");
          await e.sel(to);
          await press(e, "Control+v");
          await e.p.waitForFunction(
            () => document.querySelector('.sheet-cell[data-address="E1"] .cell-content')?.textContent === "2",
          );
        } else await e.paste(from, to, tag === "rightF" ? "formulas" : "ordinary", undefined, end);
      },
      expected,
      formulas,
    );
  });
}
test("Explicit horizontal fill advances qualified fields while ordinary copy retains them", async (t) => {
  const e = await openEditor(t, fixture, "probe-structuredBoth");
  await roundTrip(
    e,
    async () => {
      await e.selectRange("D1", "E4");
      await press(e, "Control+r");
    },
    { E1: 18, E2: 23, E3: 6, E4: "ok" },
    { E1: "SUM(Fees[B1])", E2: "SUM(Fees[B1])+B2", E3: "AVERAGE(Fees[B1])" },
  );
});
test("General and preformatted percent inputs remain numerically equivalent", async (t) => {
  const e = await openEditor(t, fixture, "percent");
  const values = ["20%", "12.50%", "-1.2%", "0.05%", "100%", "200%", "0%"];
  for (const c of "AB") for (const [i, text] of values.entries()) await e.edit(c + (i + 1), text);
  await e.cycle(
    {
      ...column(
        "C",
        values.map(() => true),
      ),
      ...column("D", values.map(parseFloat)),
    },
    (cells) => {
      for (const c of "AB")
        for (const [i, v] of values.entries()) saved(cells, c + (i + 1), parseFloat(v) / 100, false);
    },
  );
});
async function switchTo(e, name) {
  await e.p.locator(".sheet-tab").filter({ hasText: name }).first().click();
  await e.p.waitForFunction((n) => document.querySelector(".sheet-tab.is-active")?.textContent === n, name);
  await e.tick();
}
for (const mode of ["move", "update", "copy"]) {
  test("Cross sheet dependencies / " + mode, async (t) => {
    const e = await openEditor(t, fixture, "cross-" + mode);
    const sum = mode === "update" ? 4050 : 3800,
      first = mode === "update" ? 1750 : 1500;
    await e.sel("A1");
    await press(e, mode === "copy" ? "Control+c" : "Control+x");
    if (mode === "update") await e.edit("A1", "1750");
    await switchTo(e, "Costs");
    await e.sel("A1");
    await press(e, "Control+v");
    await e.p.waitForFunction(
      () => document.querySelector('.sheet-cell[data-address="A1"] .cell-content')?.textContent === "1500",
    );
    await e.display({ A1: 1500, B1: sum, B2: first });
    await switchTo(e, "Sales");
    await e.cycle({ B1: mode === "move" ? 2300 : sum, C1: first * 2, D1: sum }, async (cells, { xml }) => {
      assert.equal(cells.A1?.v, mode === "move" ? undefined : String(first));
      const sheet = await xml("worksheets/sheet2");
      assert.equal(sheet.querySelector('c[r="B1"] v').textContent, String(sum));
      assert.equal(sheet.querySelector('c[r="B2"] v').textContent, String(first));
    });
  });
}
const formats = (name) => readFile(new URL("./fixtures/excel-25adeb0/" + name, import.meta.url));
test("Unrelated edit leaves existing styled labels and sheet values intact", async (t) => {
  const e = await openEditor(t, formats, "formats");
  for (const v of [5, 7]) {
    if (v === 7) await e.edit("B1", "7");
    await e.cycle({ A6: "Filled", A7: "Price", A8: "Hatch", A9: "Grad", B1: v }, (cells) => {
      for (const a of ["A6", "A7"]) assert.ok(cells[a].style);
    });
  }
});
test("XLSB destructive save still requires acknowledgement and can be cancelled", async (t) => {
  const x = await session(t);
  const XLSX = await import("@e965/xlsx");
  const cell = (bytes) => XLSX.read(bytes, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
  const b = await formats("binary.xlsb");
  assert.equal(cell(b).f, "$A$1");
  await x.open("binary.xlsb", b);
  await x.edit("A1", "19");
  const count = x.downloads.length;
  await x.save("xlsb", false);
  assert.equal(x.downloads.length, count);
  const output = await x.save("xlsb");
  assert.equal(cell(output).v, 19);
  assert.equal(x.prompts.length, 2);
  for (const m of x.prompts) assert.match(m, /XLSB/);
  assert.deepEqual(x.errors, []);
});

test("Intent survives matched wrong XML and model while legitimate errors remain allowed", async () => {
  const { checkEdit, planFormula, planOperation, editIntent } = await import(
    "../../src/modules/workbook/edit-intent.js"
  );
  const { verifyValueSemantics } = await import("../../src/modules/workbook/excel-value-audit.js");
  const { default: JSZip } = await import("jszip");
  const { doc } = await import("./helpers/excel-editor.mjs");
  const cells = {
    A1: { row: 1, col: 1, formula: "=A1_Tax" },
    B1: { row: 1, col: 2, raw: "#VALUE!", cached: { error: "#VALUE!" } },
    C1: { row: 1, col: 3, raw: 10.5 },
  };
  planFormula(cells.A1, "=A1_Tax");
  planOperation(cells.B1, { error: "#VALUE!" });
  planOperation(cells.C1, 10.5);
  const read = (c) => c.raw;
  for (const c of Object.values(cells)) checkEdit(c, read);
  assert.ok(!JSON.stringify(cells).includes("workbook edit"));
  const definition = { name: "Qty", refersTo: "=Sales!$B$4", [editIntent]: "=Sales!$B$4" };
  async function audit() {
    const zip = new JSZip();
    zip.file(
      "xl/workbook.xml",
      '<workbook><definedNames><definedName name="Qty">' +
        definition.refersTo.slice(1) +
        "</definedName></definedNames></workbook>",
    );
    zip.file(
      "xl/worksheets/sheet1.xml",
      '<worksheet><sheetData><row><c r="A1"><f>' +
        cells.A1.formula.slice(1) +
        '</f><v>25</v></c><c r="B1"' +
        (cells.B1.cached ? ' t="e"' : "") +
        "><v>" +
        cells.B1.raw +
        '</v></c><c r="C1"><v>' +
        cells.C1.raw +
        "</v></c></row></sheetData></worksheet>",
    );
    const losses = [];
    await verifyValueSemantics(
      zip,
      { sheets: [{ name: "Sales", cells }], definedNames: [definition] },
      (_, v) => losses.push(v),
      {
        columnName: (i) => "ABC"[i - 1],
        mac: false,
        spillFor: () => null,
        expectedSerial: () => undefined,
        expectedFormula: (c) => c.formula.slice(1),
        expectedCache: () => 25,
        errorCode: (x) => x?.error,
      },
      (s) => doc(s).documentElement,
    );
    return losses.sort();
  }
  assert.deepEqual(await audit(), []);
  cells.A1.formula = "=B1_Tax";
  cells.B1.raw = 133;
  delete cells.B1.cached;
  cells.C1.raw = 105;
  definition.refersTo = "=Sales!$B$3";
  for (const c of Object.values(cells)) assert.throws(() => checkEdit(c, read), /Excel/);
  assert.deepEqual(await audit(), [
    "Sales!A1 / formula reference edit",
    "Sales!B1 / paste operation error",
    "Sales!C1 / paste operation value",
    "book:Qty / defined name reference edit",
  ]);
});
test("An equal-result changed field blocks unconfirmed export, then retries cleanly", async (t) => {
  const e = await openEditor(t, fixture, "probe-structuredBoth");
  await e.edit("B2", "100");
  await e.edit("B3", "200");
  await e.edit("B4", "300");
  await e.paste("D1", "E1", "ordinary");
  await e.display({ D1: 600, E1: 600 });
  await e.p.evaluate(() => {
    const old = DOMParser.prototype.parseFromString;
    window.restoreParser = () => {
      DOMParser.prototype.parseFromString = old;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = old.call(this, text, type);
      if (doc.documentElement.localName === "row") {
        const f = doc.querySelector('c[r="E1"] f');
        if (f) f.textContent = "SUM(Fees[B1])";
      }
      return doc;
    };
  });
  const before = e.downloads.length;
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, before);
  assert.match(e.prompts.shift(), /Sales!E1.*formula source/);
  await e.p.evaluate(() => window.restoreParser());
  await e.cycle({ D1: 600, E1: 600 }, (cells) => assert.equal(cells.E1.f, "SUM(Fees[A1])"));
});
test("A later intentional edit replaces the formula and arithmetic plans", async (t) => {
  const e = await openEditor(t, fixture, "probe-namedBoth");
  await e.paste("D1", "E1", "ordinary");
  await e.paste("A2", "B2", "values", "add");
  await e.display({ E1: 25, B2: 2025 });
  await e.edit("E1", "=B1_Tax");
  // The first Enter accepts the defined-name completion. Commit the edit.
  await press(e, "Enter");
  await e.display({ E1: 2025 });
  await e.edit("B2", "41");
  await e.cycle({ E1: 41, B2: 41 }, (cells) => assert.equal(cells.E1.f, "B1_Tax"));
});
