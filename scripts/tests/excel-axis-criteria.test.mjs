import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

function fill(sheet, entries) {
  for (const [address, value] of Object.entries(entries)) {
    sheet.getCell(address).value =
      typeof value === "string" && value.startsWith("=") ? { formula: value.slice(1) } : value;
  }
}
function check(cells, expected) {
  for (const [address, value] of Object.entries(expected)) saved(cells, address, value);
}

// With three amounts, qualifying rows can be checked by hand. Calc does
// not implement the same formula criteria, so also test ordinary aggregates
// independently in the cache-free controls below.
test("Database / translated whole axes, nested arrays and live range dependencies", async (t) => {
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  s.addRows([
    ["ID", "Amount"],
    [1, 10],
    [2, 20],
    [3, 30],
  ]);
  fill(wb.addWorksheet("Other tab"), { A2: 10, A3: 20, A4: 30, C1: 5, C3: 10 });
  fill(s, { F1: 5, F3: 10 });
  const criteria = [
    "B2>SUM({10,5})",
    "B2>SUM({2,3;4,6})",
    "B2>SUM(F:F)",
    "B2>MAX($F:$F)",
    "SUM(2:2)>15",
    "SUM('Other tab'!2:2)>15",
    "B2>SUM('Other tab'!$C:$C)",
    "B2>SUM($1:$1)",
    "B2>SUM(1:2)/3",
    "B2>SUM({10,5})+SUM(G:G)",
    "B2>SUM({10,5})+SUM($G$1:$G$2)",
    'INDIRECT("B"&ROW(B2))>SUM({10,5})',
    "B2>SUM({10,5})+SUM(G2:H2)",
    "B2>IF(ROWS(F:F)=1048576,15,40)",
    "B2>IF(COLUMNS(2:2)=16384,15,40)",
    "B2>MAX({10,15})",
    "B2>SUM({5,10})+COUNTBLANK(F:F)-1048574",
  ];
  const formulas = {};
  for (const [i, expr] of criteria.entries()) {
    const header = 6 + 2 * i,
      row = 7 + i;
    fill(s, { ["A" + header]: "Check" });
    formulas["A" + (header + 1)] = expr;
    formulas["C" + row] = 'DSUM(A1:B4,"Amount",A' + header + ":A" + (header + 1) + ")";
    formulas["D" + row] = "IFERROR(C" + row + ",555)";
  }
  for (const [a, formula] of Object.entries(formulas)) s.getCell(a).value = { formula };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "records");
  const totals = (overrides = {}) => {
    const values = { A7: false, A11: false, A15: false };
    for (let i = 0; i < criteria.length; i++) {
      const r = i + 7;
      values["C" + r] = values["D" + r] = overrides[r] ?? ([14, 15].includes(r) ? 60 : 50);
    }
    return values;
  };
  const round = async (expected) =>
    e.cycle(expected, (cells) => {
      check(cells, expected);
      for (const [a, formula] of Object.entries(formulas)) assert.equal(cells[a].f, formula, a);
    });
  await round(totals());
  await e.edit("F3", "20");
  await e.display(totals({ 9: 30, 10: 30 }));
  await e.edit("H4", "-50");
  const changed = totals({ 9: 30, 10: 30, 11: 20 });
  await e.display(changed);
  await press(e, "Control+z");
  await e.display(totals({ 9: 30, 10: 30 }));
  await press(e, "Control+y");
  await round(changed);
  // A previously unused column participates in the third translated row.
  await e.edit("K4", "60");
  await e.display(totals({ 9: 30, 10: 30 }));
  await e.edit("H3", "40");
  await e.display({ C19: 30, D19: 30, C11: 50 });
  await e.edit("A15", "=SUM($2:$2)>15");
  await e.display({ C11: 0, D11: 0, A15: false });
  await e.edit("K4", "0");
  await e.display({ C11: 0, D11: 0 });
  await e.edit("A15", "=SUM(2:2)>15");
  await e.display({ C11: 20, D11: 20 });
  await e.edit("H4", "0");
  await e.display({ C11: 50, D11: 50 });
});

test("Whole axes / used bounds, blank tails and shape checks across sheets", async (t) => {
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  fill(wb.addWorksheet("Other"), { A1: 1, A14: 10 });
  fill(s, { A1: 1, A2: 0, A3: '=""', A4: "test", B1: 2, B4: 4, A5: "=1/0" });
  const expressions = [
    ["ROWS(A:A)", 1048576],
    ["COLUMNS(1:1)", 16384],
    ["COUNTBLANK(A:A)", 1048572],
    ['COUNTIF(A:A,"")', 1048572],
    ['COUNTIF(A:A,"<>")', 4],
    ['COUNTIFS(A:A,"",B:B,"")', 1048572],
    ['COUNTIFS(A:A,"",Other!A:A,"")', 1048571],
    ['SUMIFS(Other!A:A,A:A,"")', 10],
    ['SUMIFS(A:A,Other!A:A,">0")', 1],
    ['COUNTIFS(A:A,">0",B1:B12,">0")', "#VALUE!"],
    ["COUNTBLANK(5:5)", 16383],
    ['COUNTIF(5:5,"")', 16383],
    ['COUNTIFS(A:A,"",B1:B20,"")', "#VALUE!"],
    ["COUNTBLANK(A:B)", 2097146],
    ['COUNTIF(2:3,"")', 32767],
  ];
  const expected = {};
  for (const [i, [formula, v]] of expressions.entries()) {
    const a = "D" + (6 + i);
    s.getCell(a).value = { formula };
    expected[a] = v;
  }
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "axis");
  const controls = [];
  await e.cycle(expected, (cells, { zip }) => {
    check(cells, expected);
    // Calc counts the zero-length formula result for "<>" as nonempty.
    const { D10, ...values } = expected;
    controls.push({ zip, values });
  });
  await e.edit("A14", "7");
  await e.cycle(
    { ...expected, D8: 1048571, D9: 1048571, D10: 5, D11: 1048571, D13: 0, D14: 8, D19: 2097145 },
    (cells) => {
      saved(cells, "D12", 1048571);
      saved(cells, "D13", 0);
    },
  );
  await recalculate(controls);
});

test("Whole axes / a single occupied cell cannot collapse a range to a scalar", async (t) => {
  const wb = new Excel.Workbook(),
    s = wb.addWorksheet("Sales");
  wb.addWorksheet("One").getCell("A1").value = 3;
  wb.addWorksheet("Blank");
  const expressions = [
    "ROWS(One!A:A)",
    "COLUMNS(One!1:1)",
    "COUNTBLANK(One!A:A)",
    'COUNTIF(One!A:A,"")',
    "COUNTBLANK(One!1:1)",
    'COUNTIF(One!1:1,"")',
    "ROWS(Blank!A:A)",
    "COLUMNS(Blank!1:1)",
    "COUNTBLANK(Blank!A:A)",
    'COUNTIF(Blank!1:1,"")',
    'SUMIF(One!A:A,">0",One!A:A)',
    'SUMIFS(One!A:A,One!A:A,">0")',
  ];
  expressions.forEach((formula, i) => (s.getCell("B" + (i + 1)).value = { formula }));
  const expected = {
    B1: 1048576,
    B2: 16384,
    B3: 1048575,
    B4: 1048575,
    B5: 16383,
    B6: 16383,
    B7: 1048576,
    B8: 16384,
    B9: 1048576,
    B10: 16384,
    B11: 3,
    B12: 3,
  };
  const e = await openEditor(t, () => wb.xlsx.writeBuffer(), "one-cell");
  await e.cycle(expected, async (cells, { zip }) => {
    check(cells, expected);
    await recalculate([{ zip, values: expected }]);
  });
});
