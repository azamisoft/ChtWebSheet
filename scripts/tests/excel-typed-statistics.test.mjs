import assert from "node:assert/strict";
import test from "node:test";
import { readFile, readdir } from "node:fs/promises";
import Excel from "exceljs";
import { inspect, saved, openEditor, press } from "./helpers/excel-editor.mjs";
import { session } from "./helpers/excel-session.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { expected } from "./helpers/excel-statistics-expectations.mjs";

const dir = new URL("./fixtures/excel-360fe21/", import.meta.url);
const fixture = (name) => readFile(new URL(name, dir));
const all = (await readdir(dir)).filter((s) => s.endsWith(".xlsx")).map((s) => s.slice(0, -5));
const cases = all.filter((s) => !s.startsWith("ui-"));
test("360fe21 / bind all 4,004 results to original formula addresses", async () => {
  const totals = [0, 0, 0];
  assert.equal(all.length, 51);
  assert.equal(cases.length, 36);
  for (const name of all) {
    const { cells } = await inspect(await fixture(name + ".xlsx"));
    const ui = name.startsWith("ui-");
    const addresses = Object.keys(cells)
      .filter((k) => cells[k].f && (ui || /^[E-K]/.test(k)))
      .sort();
    if (ui) {
      totals[2] += addresses.length;
      continue;
    }
    for (const pass of [0, 1]) {
      const wants = expected(name, pass);
      assert.deepEqual(Object.keys(wants).sort(), addresses, name);
      totals[/^(ref|dates|errors)-/.test(name) ? 1 : 0] += addresses.length;
    }
  }
  assert.deepEqual(totals, [2150, 1680, 174]);
});

// The independent engine differs on #N/A, Boolean and date handling.
// Always assert Excel semantics in CWS. Also force Calc to evaluate the
// agreed controls and dependent branches from un-cached expressions.
const controls = {
  "pairs-clean": (a) => a !== "I3",
  "pairs-txt": (a) => !["I3", "E10", "F12"].includes(a),
  "finance-txt": (a) => !["E12", "E13"].includes(a),
  "ref-astext": () => true,
  "errors-full": () => true,
  "errors-short": (a) => /^[FI]/.test(a),
  "dates-unsorted": (a) => ["E1", "E2", "E3", "E8", "E9", "E10"].includes(a),
};
for (const name of cases) {
  test("360fe21 / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    const input = await inspect(e.original);
    const external = [];
    for (const phase of [0, 1]) {
      if (phase) {
        if (name.startsWith("dates-")) await e.edit("B4", name === "dates-valid" ? "44999" : "45730");
        else
          await e.edit("A3", name.startsWith("finance-") ? "65" : /^(errors|ref)-/.test(name) ? "36" : "30");
      }
      const values = expected(name, phase);
      await e.cycle(values, async (cells, { zip }) => {
        for (const [addr, value] of Object.entries(values)) {
          saved(cells, addr, value);
          if (value === 0 && /^(INTERCEPT|STEYX)\(/.test(cells[addr].f)) {
            assert.equal(+cells[addr].v, 0, addr + " exact linear data");
            assert.equal(await e.grid(addr), "0");
          }
          assert.equal(
            cells[addr].f,
            input.cells[addr].f.replace(/^IFNA\(/, "_xlfn.IFNA("),
            addr + " formula",
          );
        }
        if (controls[name]) {
          const subset = Object.fromEntries(Object.entries(values).filter(([a]) => controls[name](a)));
          assert.ok(Object.keys(subset).length > 0);
          external.push({ zip, values: subset });
        }
      });
    }
    if (external.length) await recalculate(external);
  });
}

function workbook(entries) {
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  for (const [a, v] of Object.entries(entries))
    s.getCell(a).value = typeof v === "string" && v.startsWith("=") ? { formula: v.slice(1) } : v;
  return wb.xlsx.writeBuffer();
}
test("Scalar literals and arithmetic still coerce while direct, 1x1 and computed references retain their types", async (t) => {
  const e = await openEditor(
    t,
    () =>
      workbook({
        A1: "3",
        A2: true,
        A3: 4,
        A4: "=1/0",
        A5: "A1",
        A6: 0,
        B1: '=SUMSQ("3",TRUE,4)',
        B2: "=SUMSQ(A1,A2,A3)",
        B3: "=SUMSQ(A1:A3)",
        B4: "=SUMSQ(A1+0,A2+0,A3)",
        B9: "=SUM((A1),(A2),A3)",
        B10: "=GEOMEAN((A1),A3)",
        B5: "=SUMSQ((A1),A2:A2,A3)",
        B6: "=SUMSQ(A4,A3)",
        B7: "=SUMSQ(A3:A4)",
        B8: "=NPV(0,A4,A3)",
        C1: "=SUMSQ(INDIRECT(A5),A3)",
        C2: "=SUMSQ(OFFSET(A1,A6,0),A3)",
        C3: "=SUMSQ(INDEX(A1:A3,A6+1),A3)",
        C4: "=IFERROR(SUMSQ(1/0),-99)",
        C5: '=IFERROR(SUMSQ(INDIRECT("not an address")),-99)',
      }),
    "provenance",
  );
  const vals = {
    B1: 26,
    B2: 16,
    B3: 16,
    B4: 26,
    B5: 16,
    B9: 4,
    B10: 4,
    B6: 16,
    B7: 16,
    B8: 4,
    C1: 16,
    C2: 16,
    C3: 16,
    C4: -99,
    C5: -99,
  };
  await e.display(vals);
  await e.edit("A5", "A3");
  await e.edit("A6", "2");
  const changed = { ...vals, C1: 32, C2: 32, C3: 32 };
  await e.cycle(changed, async (cells) => {
    for (const [a, v] of Object.entries(changed)) saved(cells, a, v);
  });
  await e.edit("A6", "0");
  await e.edit("A5", "A1");
  await e.display(vals);
});
test("Paired errors, aligned blanks, orientation and a changing range propagate into IFNA and recover", async (t) => {
  const e = await openEditor(
    t,
    () =>
      workbook({
        A1: 1,
        A2: 2,
        A3: "5",
        A4: 4,
        A5: 6,
        B1: 10,
        B2: "12",
        B3: 20,
        B4: 40,
        B5: 60,
        C1: 4,
        C2: 1,
        D2: 2,
        E2: 3,
        D4: "=CORREL(A1:A5,OFFSET(B1,0,0,C1,1))",
        D5: "=IFNA(D4,-99)",
        D6: "=ISNA(D4)",
        D7: '=SUMXMY2(A1:A5,INDIRECT("B1:B"&C1))',
        D8: "=SLOPE(B1:B5,A1:A5)",
        D9: "=SLOPE(A1:A3,C2:E2)",
        D10: "=IFERROR(D4,-88)",
        D11: "=SLOPE(A1:A2,C2:D2)",
      }),
    "moving-pairs",
  );
  const fail = { D4: "#N/A", D5: -99, D6: true, D7: "#N/A", D8: 10, D9: 1, D10: -88, D11: 1 };
  const ok = { ...fail, D4: 1, D5: 1, D6: false, D7: 4293, D10: 1 };
  await e.display(fail);
  await e.edit("C1", "5");
  await e.display(ok);
  await press(e, "Control+z");
  await e.display(fail);
  await press(e, "Control+y");
  await e.cycle(ok, async (cells) => {
    for (const [a, v] of Object.entries(ok)) saved(cells, a, v);
  });
  await e.edit("B4", "=1/0");
  const err = { ...ok, D4: "#DIV/0!", D5: "#DIV/0!", D6: false, D7: "#DIV/0!", D8: "#DIV/0!", D10: -88 };
  await e.cycle(err, async (cells) => {
    for (const [a, v] of Object.entries(err)) saved(cells, a, v);
  });
});
test("Unverified inputs cannot turn into trusted summaries or IFERROR caches. A corrected reference recovers", async (t) => {
  const e = await session(t);
  await e.open(
    "untrusted.xlsx",
    await workbook({
      A1: 1,
      A2: "=IFERROR(UNKNOWN360(1),0)",
      A3: 3,
      B1: 2,
      B2: 4,
      B3: 6,
      C1: "=SUMSQ(A1:A3)",
      C2: "=IFERROR(CORREL(A1:A3,B1:B3),0)",
      C3: "=NPV(0,A1:A3)",
      C4: "=SUMSQ(B1:B3)",
      D1: "=IFERROR(C1+C2+C3,0)",
      D2: "=CORREL(A1:A3,B1:B2)",
      D3: "=IFNA(D2,-99)",
      E1: "=IFERROR(SUMSQ({1,UNKNOWN360(1)}),0)",
      E2: "=IFERROR(E1,1)",
    }),
  );
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  const first = await inspect(await e.save());
  for (const k of ["A2", "C1", "C2", "C3", "D1", "D2", "D3", "E1", "E2"]) {
    assert.ok(first.cells[k].f);
    assert.equal(first.cells[k].v, undefined, k);
  }
  saved(first.cells, "C4", 56);
  await e.edit("A2", "2");
  await e.edit("E1", "=SUMSQ({1,2})");
  const after = await inspect(await e.save());
  assert.equal(e.prompts.length, 2);
  for (const [k, v] of Object.entries({
    C1: 14,
    C2: 1,
    C3: 6,
    C4: 56,
    D1: 21,
    D2: "#N/A",
    D3: -99,
    E1: 5,
    E2: 5,
  }))
    saved(after.cells, k, v);
  assert.deepEqual(e.errors, []);
});
