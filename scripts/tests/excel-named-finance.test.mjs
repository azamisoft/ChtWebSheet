import test from "node:test";
import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import Excel from "exceljs";
import { inspect, openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { expected, settlement } from "./helpers/excel-reference-expectations.mjs";
import { compileDefinedNames, indexNamedAddresses } from "../../src/modules/formula/named-references.js";

const dir = new URL("./fixtures/excel-9e0bab1/", import.meta.url);
const fixture = (name) => readFile(new URL(name, dir));
const names = (await readdir(dir)).filter((file) => file.endsWith(".xlsx")).map((file) => file.slice(0, -5));
const rank = (name) => ["ties", "pct", "rank"].includes(name);

test("9e0bab1 / cover the original 3,658 formula checks across 29 inputs and two saves", async () => {
  const totals = { matrix: 0, names: 0, offsets: 0, areas: 0, ui: 0 };
  assert.equal(names.length, 29);
  for (const name of names) {
    const { cells } = await inspect(await fixture(name + ".xlsx"));
    const suite = name.startsWith("ref-")
      ? "names"
      : name.startsWith("offset-")
        ? "offsets"
        : name.startsWith("area-")
          ? "areas"
          : rank(name) || ["switch", "named"].includes(name)
            ? "ui"
            : "matrix";
    const selected = Object.keys(cells)
      .filter((k) => cells[k].f && (name !== "switch" || ["E2", "G3", "G5", "G8", "G9"].includes(k)))
      .sort();
    for (const pass of [0, 1]) {
      assert.deepEqual(Object.keys(expected(name, pass)).sort(), selected, name);
      totals[suite] += selected.length;
    }
  }
  assert.deepEqual(totals, { matrix: 1740, names: 980, offsets: 168, areas: 336, ui: 434 });
});

// Calc's financial error codes, treatment of referenced booleans, precision
// of percent ranks, day-count conventions and last-coupon pricing differ.
// Check all results against the independent expectations above. Additionally,
// remove every cache and compare portable controls from every export.
function externalControl(name, pass, a) {
  if (name.startsWith("bond-")) return /^[E-I](1|2|3|5|11|12|13|14)$/.test(a);
  if (name.startsWith("loan-")) return !/^[EF]1[34]$/.test(a);
  if (name.startsWith("cum")) return !/^E/.test(a) || +a.slice(1) > 10;
  if (name === "ref-bool" && !pass) return /^(?:[C-G]14|[HI][56])$/.test(a);
  if (name === "named") return a[0] !== "J";
  if (rank(name)) return /^[GH]/.test(a) || (name === "rank" && /^E[1-4]$/.test(a));
  if (name === "area-rect") return !/^[GH]14$/.test(a);
  return true;
}

async function change(e, name) {
  if (rank(name)) return e.paste("B3", "B1", "values");
  if (name === "named") return e.edit("A4", "400");
  if (name === "switch") return e.edit("B4", "0");
  if (name.startsWith("ref-")) return e.edit("A4", name === "ref-numeric" ? "'400" : "401");
  if (name.startsWith("offset-")) return e.edit("A2", "2");
  if (name.startsWith("area-")) return e.edit("A2", "23");
  if (name.startsWith("loan-")) return e.edit("B2", "0.02");
  if (name.startsWith("cum")) return e.edit("B1", "0.01");
  return e.edit("B1", String(settlement(name, 1)));
}

for (const name of names) {
  test("9e0bab1 / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    const { cells: original, xml } = await inspect(e.original);
    const defs = async (read) =>
      [...(await read("workbook")).querySelectorAll("definedName")].map((el) => [
        el.getAttribute("name"),
        el.getAttribute("localSheetId"),
        el.textContent,
      ]);
    const before = await defs(xml);
    const controls = [];
    if (name === "switch") {
      await e.display({ B4: 0, ...expected(name, 1) });
      await e.edit("B4", "1");
      for (const [key, pass] of [
        ["Control+z", 0],
        ["Control+y", 1],
      ]) {
        await e.tick();
        await e.display({ B4: 1 - pass, ...expected(name, pass) });
        await e.p.keyboard.press(key);
      }
    }
    for (const pass of [0, 1]) {
      if (pass) await change(e, name);
      const values = expected(name, pass);
      await e.cycle(values, async (cells, { zip, xml }) => {
        assert.deepEqual(await defs(xml), before);
        for (const [addr, want] of Object.entries(values)) {
          assert.equal(cells[addr]?.f, original[addr].f, addr + " must retain Excel source");
          saved(cells, addr, want);
        }
        if (name === "switch") saved(cells, "B4", 1 - pass, false);
        const agree = Object.fromEntries(
          Object.entries(values).filter(([a]) => externalControl(name, pass, a)),
        );
        assert.ok(Object.keys(agree).length > 0);
        controls.push({ zip, values: agree });
      });
    }
    await recalculate(controls);
  });
}

test("Defined names / shadowing, scoped aliases, address chains, constants and unrelated tokens", () => {
  const aliases = {
    byKey: new Map([["workbook:Item", "Item"]]),
    scopes: new Map([["LOCAL", 1]]),
    byName: new Map([
      ["ITEM", "Item"],
      ["LINK", "Link"],
      ["TAX", "Tax"],
      ["X", "X"],
      ["Y", "Y"],
    ]),
    bySheetName: new Map([[1, new Map([["ITEM", "LOCAL"]])]]),
    bySheetDisplayName: new Map([["q 1", new Map([["ITEM", "LOCAL"]])]]),
    references: new Map([
      ["ITEM", "Sales!$B$4"],
      ["LOCAL", "'Q 1'!$A$1"],
      ["LINK", "item"],
      ["TAX", "0.1"],
      ["X", "Y"],
      ["Y", "X"],
    ]),
  };
  aliases.addresses = indexNamedAddresses(aliases);
  const compile = (f, s = 0) => compileDefinedNames(f, aliases, s);
  assert.equal(compile("=ITEM+'Q 1'!item+Link"), "=Sales!$B$4+'Q 1'!$A$1+Sales!$B$4");
  assert.equal(compile("=Item+Link", 1), "='Q 1'!$A$1+Sales!$B$4");
  assert.equal(compile("=Item!B4+ItemCount+Tax+X"), "=Item!B4+ItemCount+Tax+X");
  assert.equal(compile('=IF(Item,"Item",Table1[Item])'), '=IF(Sales!$B$4,"Item",Table1[Item])');
  assert.equal(
    compile("=LET(Item,Item,LET(Item,2,Item)+Item)+Item"),
    "=LET(Item,Sales!$B$4,LET(Item,2,Item)+Item)+Sales!$B$4",
  );
  assert.equal(compile("=MAP(Link,LAMBDA(Item,Item+1))"), "=MAP(Sales!$B$4,LAMBDA(Item,Item+1))");
});

test("Named references / retargeting live dependencies, retaining names across sheets and edits", async (t) => {
  const wb = new Excel.Workbook();
  const sheet = wb.addWorksheet("Sales");
  const other = wb.addWorksheet("Q 1");
  other.getCell("B4").value = "400";
  wb.definedNames.add("'Q 1'!$B$4", "OtherValue");
  wb.definedNames.add("Sales!$B$4", "Anchor");
  sheet.getCell("A1").value = 1;
  sheet.getCell("B4").value = 10;
  sheet.getCell("C4").value = 20;
  sheet.getCell("D4").value = 30;
  const expressions = {
    A6: "SUM(OFFSET(Anchor,0,A1))",
    B6: "IFERROR(A6,-1)",
    C6: "SUM(OtherValue,Anchor)",
    D6: "ISREF(OtherValue)",
    E6: "ROW(OtherValue)",
    F6: "COLUMN(OtherValue)",
    A7: "SUM(Anchor:D4)",
    B7: 'IF(ISREF(Anchor),"Anchor","bad")',
    C7: "LET(Anchor,4,Anchor+1)",
    D7: "SUM((Anchor))",
    E7: "SUM(Anchor,OtherValue)",
    F7: "SUM(OFFSET(OtherValue,0,0))",
  };
  for (const [a, formula] of Object.entries(expressions)) sheet.getCell(a).value = { formula };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "dependencies");
  const check = async (x, sum) => {
    const values = {
      A6: x,
      B6: x,
      C6: 10,
      D6: true,
      E6: 4,
      F6: 2,
      A7: sum,
      B7: "Anchor",
      C7: 5,
      D7: 10,
      E7: 10,
      F7: 0,
    };
    await e.cycle(values, (cells) => {
      for (const [a, v] of Object.entries(values)) {
        saved(cells, a, v);
        assert.equal(cells[a].f, a === "C7" ? "_xlfn.LET(_xlpm.Anchor,4,_xlpm.Anchor+1)" : expressions[a]);
      }
    });
  };
  await check(20, 60);
  await e.edit("C4", "24");
  await e.display({ A6: 24, B6: 24, A7: 64 });
  await e.edit("A1", "2");
  await e.display({ A6: 30, B6: 30 });
  await e.edit("D4", "37");
  await check(37, 71);
});

test("Finance / partial payments, residual value, invalid type, zero yield and premium quotes", async (t) => {
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  const formulas = {
    A1: "IPMT(0.02,2,6,6000,300,1)",
    A2: "PPMT(0.02,2,6,6000,300,1)",
    A3: "CUMIPMT(0.02,6,6000,2,5,1)",
    A4: "CUMPRINC(0.02,6,6000,2,5,1)",
    A5: "CUMIPMT(0.02,6,6000,1,1,1)",
    A6: "CUMPRINC(0.02,6,6000,1,1,2)",
    A7: "PRICE(DATE(2026,4,15),DATE(2026,7,15),0.06,0,100,2,0)",
    A8: "YIELD(DATE(2026,4,15),DATE(2026,7,15),0.06,102,100,2,0)",
    A9: "YIELD(DATE(2026,4,15),DATE(2026,7,15),0.06,A7,100,2,0)",
    A10: "PERCENTRANK.EXC(B1:B4,B4)",
    A11: "PERCENTRANK.EXC(B1:B4,B1)",
  };
  for (const [a, formula] of Object.entries(formulas)) s.getCell(a).value = { formula };
  for (let i = 1; i <= 4; i++) s.getCell("B" + i).value = i;
  const annuity = Array.from({ length: 6 }, (_, i) => 1.02 ** -i).reduce((a, b) => a + b);
  const payment = -(6000 + 300 / 1.02 ** 6) / annuity;
  const interest = -(6000 + payment) * 0.02;
  let total = 0,
    balance = 6000 - 6000 / annuity;
  for (let i = 2; i <= 5; i++) {
    total -= balance * 0.02;
    balance = balance * 1.02 - 6000 / annuity;
  }
  const values = {
    A1: interest,
    A2: payment - interest,
    A3: total,
    A4: -24000 / annuity - total,
    A5: 0,
    A6: "#NUM!",
    A7: 101.5,
    A8: 4 * (103 / 103.5 - 1),
    A9: 0,
    A10: 0.8,
    A11: 0.2,
  };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "partial");
  await e.cycle(values, (cells) => {
    for (const [a, v] of Object.entries(values)) saved(cells, a, v);
  });
});

test("Actual/360 / published Excel prices, durations and calendar days use independent controls", async (t) => {
  // https://fsprojects.github.io/ExcelFinancialFunctions/openofficediff.html
  // and the Microsoft Support examples for DURATION and COUPDAYSNC.
  const wb = new Excel.Workbook();
  const s = wb.addWorksheet("Sales");
  const formulas = {
    A1: "DATE(1980,2,15)",
    A2: "DATE(2000,2,28)",
    B1: "PRICE(A1,A2,0.07,0.1,100,1,2)",
    B2: "DURATION(A1,A2,100,0.03,1,2)",
    B3: "MDURATION(A1,A2,100,0.03,2,2)",
    B4: "COUPDAYSNC(A1,A2,1,2)",
    B5: "COUPDAYS(A1,A2,1,2)",
    B6: "COUPDAYBS(A1,A2,1,2)",
    B7: "YIELD(A1,A2,0.07,74.44251583657,100,1,2)",
    B8: "DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)",
    B9: "COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)",
    C1: "ROUND(B1,6)",
    C2: "ROUND(B2,6)",
    C3: "ROUND(B3,6)",
    C4: "ROUND(B8,7)",
  };
  for (const [a, formula] of Object.entries(formulas)) s.getCell(a).value = { formula };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "nominal-period");
  const expected = {
    B4: 13,
    B5: 360,
    B6: 352,
    B7: 0.1,
    B9: 110,
    C1: 74.442516,
    C2: 8.949173,
    C3: 8.860247,
    C4: 10.9191453,
  };
  await e.cycle(expected, (cells) => {
    for (const [a, v] of Object.entries(expected)) saved(cells, a, v);
  });
});

test("YIELD / premium and discount quotes across zero with independent cash flows", async (t) => {
  // The first two premiums imply negative yields. Invert a zero-coupon
  // cash flow and a two-payment quadratic independently of PRICE.
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  const formulas = {
    A1: "DATE(2025,1,1)",
    A2: "DATE(2027,1,1)",
    B1: "YIELD(A1,A2,0,C1,100,1,0)",
    B2: "YIELD(A1,A2,0.05,120,100,1,0)",
    B3: "YIELD(A1,A2,0,100,100,2,0)",
    B4: "YIELD(A1,A2,0.05,110,100,1,0)",
    B5: "PRICE(A1,A2,0.05,-0.01,100,1,0)",
    B6: "YIELD(A1,A2,0,90,100,2,0)",
    B7: "YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)",
    B8: "PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)",
    B9: "DURATION(A1,A2,0,0.1,1,0)",
    B10: "MDURATION(A1,A2,0,0.1,1,0)",
    B11: "YIELD(DATE(2026,1,1),A2,0,110,100,1,0)",
    B12: "YIELD(A1,A2,0,105,100,4,0)",
    B13: "YIELD(A1,A2,0,0,100,1,0)",
    B14: "YIELD(A1,A2,-0.01,105,100,1,0)",
    B15: "ROUND(B7,6)",
    B16: "ROUND(B8,2)",
    B17: "YIELD(A1,A2,0.05,100,100,1,0)",
  };
  for (const [a, formula] of Object.entries(formulas)) s.getCell(a).value = { formula };
  s.getCell("C1").value = 110;
  const expected = {
    B1: Math.sqrt(100 / 110) - 1,
    B2: (5 + Math.sqrt(25 + 4 * 120 * 105)) / (2 * 120) - 1,
    B3: 0,
    B4: 0,
    B5: "#NUM!",
    B6: 2 * ((100 / 90) ** 0.25 - 1),
    B9: 2,
    B10: 2 / 1.1,
    B11: 100 / 110 - 1,
    B12: 4 * ((100 / 105) ** (1 / 8) - 1),
    B13: "#NUM!",
    B14: "#NUM!",
    B15: 0.065,
    B16: 94.63,
    B17: 0.05,
  };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "yield");
  const controls = [];
  const cycle = async (checks) =>
    e.cycle(checks, (cells, { zip }) => {
      for (const [a, v] of Object.entries(checks)) saved(cells, a, v);
      for (const [a, formula] of Object.entries(formulas)) assert.equal(cells[a].f, formula);
      const { B5, B13, B14, ...values } = checks;
      controls.push({ zip, values });
    });
  await cycle(expected);
  await e.edit("C1", "100");
  await e.display({ B1: 0 });
  await e.edit("C1", "90");
  await cycle({ ...expected, B1: Math.sqrt(100 / 90) - 1 });
  await recalculate(controls);
});
