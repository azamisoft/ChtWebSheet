import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";
import { groupedMatrix } from "../../src/modules/formula/grouping.js";

test("Compound sorts, signed subtotal depth, flat fields and relative denominators", () => {
  const rows = [
      ["A", 2],
      ["B", 1],
      ["A", 1],
      ["B", 1],
    ],
    values = [[20], [20], [30], [30]];
  const base = { rows, values, headers: 0, rowDepth: 0, operation: "SUM" };
  assert.deepEqual(groupedMatrix({ ...base, rowSort: [[2, -1]], relationship: 1 }, null), [
    ["B", 1, 50],
    ["A", 1, 30],
    ["A", 2, 20],
  ]);
  assert.deepEqual(groupedMatrix({ ...base, rowSort: [[-1], [2]], rowDepth: -2 }, null), [
    ["Grand Total", "", 100],
    ["B", "Total", 50],
    ["B", 1, 50],
    ["A", "Total", 50],
    ["A", 1, 30],
    ["A", 2, 20],
  ]);
  for (const bad of [
    { rowDepth: 1.2 },
    { filter: [[true]] },
    { relationship: 1, rowDepth: 2 },
    { rowSort: [-2, 2] },
    { colSort: 2 },
    { rowSort: [-1, 3] },
    { operation: "constructor" },
    { relative: 5 },
  ]) {
    assert.equal(groupedMatrix({ ...base, ...bad }, null), null);
  }
  const data = {
    ...base,
    rows: rows.map((r) => [r[0]]),
    columns: [[1], [2], [2], [1]],
    colDepth: 0,
    operation: "PERCENTOF",
  };
  for (const [relative, val] of [
    [0, 0.4],
    [1, 0.4],
    [2, 0.2],
    [3, 0.2],
    [4, 0.2],
  ])
    assert.equal(groupedMatrix({ ...data, relative }, null)[1][1], val);
  assert.deepEqual(groupedMatrix({ ...base, operation: ["SUM", "MAX"], vertical: true }, null).slice(-2), [
    ["B", 1, 50],
    ["B", 1, 30],
  ]);
});

test("Live GROUPBY and PIVOTBY vector arguments, filters, lambda, sorting and spill dependents survive export", async (t) => {
  const { open, edit, grid, save, errors, prompts, p } = await session(t);
  const w = new ExcelJS.Workbook(),
    s = w.addWorksheet("Sales");
  s.addRows([
    ["North", "X", 10, 1],
    ["South", "X", 30, 0],
    ["North", "Y", 20, 1],
    ["South", "Y", 60, 1],
  ]);
  const fx = {
    E1: "GROUPBY(A1:A4,C1:C4,HSTACK(SUM,MAX),0,0,-2)",
    E4: "GROUPBY(A1:B4,C1:C4,SUM,0,0,{2,-1},D1:D4>0,1)",
    E8: "GROUPBY(A1:A4,C1:C4,LAMBDA(x,MAX(x)-MIN(x)),0,0)",
    E11: "PIVOTBY(A1:A4,B1:B4,C1:C4,PERCENTOF,0,0,,0,,,2)",
    E15: "GROUPBY(A1:A4,C1:C4,VSTACK(SUM,AVERAGE),0,0)",
    K1: "PERCENTOF(C1:C2,C1:C4)",
    I1: "SUM(F1:F2)",
    I2: "GROUPBY(A1:A4,C1:C4,SUM,0,0,,D1:D3)",
    I4: "GROUPBY(A1:A4,C1:D4,SUM,0,0)",
    I8: "GROUPBY(A1:A4,C1:C4,SUM,0,0,,D1:D4>0)",
    I11: "PIVOTBY(A1:A4,B1:B4,C1:C4,LAMBDA(x,y,SUM(x)/SUM(y)),0,0,,0,,,1)",
  };
  for (const [a, formula] of Object.entries(fx)) s.getCell(a).value = { formula, result: "old" };
  await open("matrix.xlsx", await w.xlsx.writeBuffer());
  const check = async (expected) => {
    const got = await p
      .locator(".sheet-cell[data-address] .cell-content")
      .evaluateAll((els) =>
        Object.fromEntries(els.map((el) => [el.closest("[data-address]").dataset.address, el.textContent])),
      );
    for (const [k, v] of Object.entries(expected))
      assert.equal(
        got[k],
        String(v),
        k + " " + JSON.stringify(Object.fromEntries(Object.keys(expected).map((k) => [k, got[k]]))),
      );
  };
  await check({
    E1: "South",
    F1: 90,
    G1: 60,
    F2: 30,
    G2: 20,
    E4: "North",
    F4: "X",
    G4: 10,
    E5: "South",
    F5: "Y",
    G5: 60,
    G6: 20,
    F8: 10,
    F9: 30,
    F11: "X",
    G11: "Y",
    G13: 0.5,
    F15: 30,
    F16: 15,
    F17: 90,
    F18: 45,
    I1: 120,
    I2: "#VALUE!",
    J4: 30,
    K4: 2,
    J5: 90,
    K5: 1,
    J8: 30,
    J9: 60,
  });
  await check({ J11: "X", K11: "Y" });
  assert.ok(Math.abs(Number(await grid("K1")) - 1 / 3) < 1e-6);
  assert.ok(Math.abs(Number(await grid("J12")) - 1 / 3) < 1e-6);
  await edit("D4", "0");
  await check({ J8: 30, E5: "North", G5: 20 });
  assert.equal(
    await p
      .locator('[data-address="J9"] .cell-content')
      .allTextContents()
      .then((a) => a.join("")),
    "",
  );
  await edit("C3", "120");
  await check({ E1: "North", F1: 130, G1: 120, I1: 220, F8: 110, J8: 130 });
  const bytes = await save();
  await open("matrix-return.xlsx", bytes);
  await check({ E1: "North", F1: 130, G1: 120, I1: 220, F8: 110, J8: 130, F15: 130, F16: 65 });
  assert.deepEqual(errors, []);
});
