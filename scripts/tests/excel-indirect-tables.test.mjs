import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved, press, inspect } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const ref = "#REF!";
const q = "'Q1 O''Brien'!";
const qtySelector = "Orders[Qty]";
const forms = {
  D1: "SUM(INDIRECT(A1))",
  D2: 'SUM(INDIRECT(A2&"["&A3&"]"))',
  D3: "SUM(Orders[Qty])",
  D4: 'SUM(INDIRECT("Orders[Qty]"))',
  D5: "SUM(INDIRECT(A4))",
  D6: 'SUM(INDIRECT("' + q + "B3:" + q + 'B5"))',
  D7: 'SUM(INDIRECT("' + q + 'LocalBlock"))',
  D8: 'SUM(INDIRECT("Sales!LocalBlock"))',
  D9: 'SUM(INDIRECT("Orders[Rate, Local]"))',
  D10: "SUM(Orders[[Rate, Local]])",
  E1: "ROWS(INDIRECT(A1))",
  E2: "COLUMNS(INDIRECT(A1))",
  E3: "ISREF(INDIRECT(A1))",
  E4: "IFERROR(SUM(INDIRECT(A1)),-1)",
  E5: "INDEX(INDIRECT(A1),2,1)",
  E6: 'SUMIF(INDIRECT(A1),">1",INDIRECT("Orders[Fee]"))',
  E7: "SUM(OFFSET(INDIRECT(A1),0,1))",
  E8: "SUM(INDEX(INDIRECT(A1),1,1):INDEX(INDIRECT(A1),2,1))",
  E9: "SUM(INDIRECT(A5,FALSE))",
  E10: "SUM(INDIRECT(A6,FALSE))",
  F1: "INDIRECT(A1)",
  H1: "SUM(F1#)",
  H2: "ROWS(F1#)",
  H3: 'COUNTIF(INDIRECT(A1),">1")',
  H4: 'SUM(INDIRECT("Orders[Fee]"))',
  H5: 'SUM(INDIRECT("Orders[Raw!]"))',
  H6: 'SUM(INDIRECT("Orders"))',
  H7: 'SUM(INDIRECT("Orders[[#Data],[Qty]:[Fee]]"))',
  H8: "SUM(INDIRECT(A7))",
  H9: "SUM(INDIRECT(A8))",
  H10: "SUM(INDIRECT(A9))",
};
const columns = ["Qty", "Fee", "Raw!", "品名", "#Gross", "Rate, Local"];
const data = [
  [1, 10, 2, "Rice", 90, 11],
  [2, 20, 4, "Tea", 80, 12],
  [3, 30, 6, "Milk", 70, 13],
];
async function source(labels, formulas, totals = false) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales"),
    b = book.addWorksheet("Q1 O'Brien");
  b.addTable({
    name: "Orders",
    ref: "B2",
    totalsRow: totals,
    columns: columns.map((name, i) => (i === 1 && totals ? { name, totalsRowFunction: "sum" } : { name })),
    rows: data,
  });
  s.getColumn(1).width = 42;
  labels.forEach((v, i) => (s.getCell("A" + (i + 1)).value = v));
  for (const [a, f] of Object.entries(formulas))
    s.getCell(a).value = { formula: f.replace("F1#", "_xlfn.ANCHORARRAY(F1)") };
  for (const [i, v] of [
    [1, 100],
    [2, 200],
    [3, 300],
  ])
    s.getCell("J" + i).value = v;
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries = [
    '<definedName name="LocalBlock" localSheetId="0">$J$1:$J$3</definedName>',
    '<definedName name="LocalBlock" localSheetId="1">$B$3:$B$5</definedName>',
  ];
  zip.file(
    "xl/workbook.xml",
    xml.replace("<calcPr", "<definedNames>" + entries.join("") + "</definedNames><calcPr"),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}
const selectors = [
  "Orders",
  "Orders[Qty]",
  "orders[fee]",
  "Orders[#Data]",
  "Orders[#Headers]",
  "Orders[#All]",
  "Orders[[Qty]:[Fee]]",
  "Orders[[#Data],[Fee]]",
  "Orders[[#Headers],[Qty]]",
  "Orders[[#Data],[Qty]:[Fee]]",
  q + "Orders[Qty]",
  "Sales!Orders[Qty]",
  "Orders[Missing]",
  "Orders[[#Totals],[Fee]]",
  q + "B3:B5",
  q + "B3:" + q + "B5",
  q + "$B$3:" + q + "$B$5",
  q + "LocalBlock",
  "Sales!LocalBlock",
  "Orders[Raw!]",
  "Orders[品名]",
  "Orders['#Gross]",
  "Orders[[#All],[Fee]]",
  "Orders[Rate, Local]",
  "Orders[Qty]junk",
  "Orders[Qty]+1",
  "Orders[Qty]:Orders[Fee]",
  "SUM(Orders[Qty])",
];
const grid = [
  [354, 3, 6],
  [6, 3, 1],
  [60, 3, 1],
  [354, 3, 6],
  [0, 1, 6],
  [354, 4, 6],
  [66, 3, 2],
  [60, 3, 1],
  [0, 1, 1],
  [66, 3, 2],
  [6, 3, 1],
  null,
  null,
  null,
  [6, 3, 1],
  [6, 3, 1],
  [6, 3, 1],
  [6, 3, 1],
  [600, 3, 1],
  [12, 3, 1],
  [0, 3, 1],
  [240, 3, 1],
  [60, 4, 1],
  [36, 3, 1],
  null,
  null,
  null,
  null,
];
test("INDIRECT / cell text and literal references select the same table areas and qualified endpoints", async (t) => {
  assert.equal(grid.length, selectors.length);
  const formulas = {},
    want = {},
    independent = {};
  for (const [i, text] of selectors.entries()) {
    const row = i + 1;
    const [sum, h, w] = grid[i] ?? [ref, ref, ref];
    const valid = !!grid[i];
    const values = [sum, h, w, valid, valid ? h * w : 1, sum];
    for (const [j, fn] of ["SUM", "ROWS", "COLUMNS", "ISREF", "COUNTA", "SUM"].entries()) {
      const addr = "BCDEFG"[j] + row;
      formulas[addr] = fn + "(INDIRECT(" + (j === 5 ? '"' + text + '"' : "A" + row) + "))";
      want[addr] = values[j];
      // Calc rejects sheet-qualified tables and escaped # fields. It also
      // differs on missing fields and on sheet-local names inside strings.
      if (![11, 13, 18, 22].includes(row)) independent[addr] = values[j];
    }
  }
  const e = await openEditor(t, () => source(selectors, formulas), "table-addresses");
  await e.p.setViewportSize({ width: 1440, height: 1100 });
  await e.cycle(want, async (cells, { zip }) => {
    for (const [addr, v] of Object.entries(want)) {
      saved(cells, addr, v);
      assert.equal(cells[addr].f, formulas[addr]);
    }
    assert.equal(Object.keys(independent).length, 144);
    await recalculate([{ zip, values: independent }]);
  });
});
const initial = [
  qtySelector,
  "Orders",
  "Qty",
  q + "B3:" + q + "B5",
  q + "R3C2:" + q + "R5C2",
  "Orders[Qty]",
  q + "B3:Sales!B5",
  "Orders[Missing]",
  q + "Orders[Qty]",
];
async function choose(e, id) {
  await e.p.locator('.sheet-tab[data-sheet-index="' + id + '"]').click();
  await e.tick();
}
function expected(stage) {
  const extended = ["grow", "missing", "recover", "rename", "retarget"].includes(stage);
  const changed = extended || stage === "update";
  const renamed = ["rename", "retarget"].includes(stage);
  const invalid = ["missing", "rename"].includes(stage);
  const fee = ["fee", "update", "grow"].includes(stage);
  const qty = extended ? 10 : 6;
  const amount = extended ? 105 : changed ? 65 : 60;
  const list = invalid ? [ref] : fee ? [10, changed ? 25 : 20, 30] : [1, 2, 3];
  if (!invalid && extended) list.push(fee ? 40 : 4);
  const n = invalid ? ref : fee ? amount : qty;
  const want = {
    D1: n,
    D2: stage === "rename" ? ref : qty,
    D3: qty,
    D4: renamed ? ref : qty,
    D5: 6,
    D6: 6,
    D7: 6,
    D8: 600,
    D9: 36,
    D10: 36,
    E1: invalid ? ref : list.length,
    E2: invalid ? ref : 1,
    E3: !invalid,
    E4: invalid ? -1 : n,
    E5: invalid ? ref : list[1],
    E6: invalid ? ref : fee ? amount : amount - 10,
    E7: invalid ? ref : fee ? 12 : amount,
    E8: invalid ? ref : list[0] + list[1],
    E9: 6,
    E10: renamed ? ref : qty,
    H1: n,
    H2: invalid ? ref : list.length,
    H3: invalid ? ref : list.filter((v) => v > 1).length,
    H4: amount,
    H5: 12,
    H6: 288 + qty + amount,
    H7: renamed ? ref : qty + amount,
    H8: ref,
    H9: ref,
    H10: renamed ? ref : qty,
  };
  list.forEach((v, i) => (want["F" + (i + 1)] = v));
  return { want, extended, renamed, invalid, list };
}
test("INDIRECT / switch columns, edit, extend, invalidate and restore live spills through save and reopen", async (t) => {
  const e = await openEditor(t, () => source(initial, forms), "table-retarget");
  const runs = [];
  async function cycle(stage) {
    const { want, extended, renamed, invalid, list } = expected(stage);
    await e.cycle(want, async (cells, { xml, zip }) => {
      const table = (await xml("tables/table1")).documentElement;
      assert.equal(table.getAttribute("ref"), extended ? "B2:G6" : "B2:G5");
      assert.equal(table.querySelector("tableColumn").getAttribute("name"), renamed ? "Units" : "Qty");
      for (const [addr, v] of Object.entries(want)) saved(cells, addr, v, addr in forms);
      for (const [addr, f] of Object.entries(forms)) {
        const formula =
          addr === "D3" && renamed ? "SUM(Orders[[Units]])" : f.replace("F1#", "_xlfn.ANCHORARRAY(F1)");
        assert.equal(cells[addr].f, formula, addr);
      }
      assert.equal(cells.F1.ref, "F1:F" + list.length);
      for (let i = list.length + 1; i <= 4; i++) assert.equal(cells["F" + i]?.v, undefined);
      // Compare live and constant table reads, reference consumers and
      // explicit endpoints independently. Excel spill syntax, invalid text,
      // R1C1 and sheet-local text names have separate grid and XML assertions.
      const stable = ["D3", "D5", "D6", "D8", "D9", "D10", "H4", "H5", "H6", "E3", "E4"];
      if (!renamed) stable.push("D4", "H7");
      if (stage !== "rename") stable.push("D2");
      if (!invalid) stable.push("D1", "E1", "E2", "E5", "E6", "E7", "E8", "F1", "H3");
      runs.push({ zip, values: Object.fromEntries(stable.map((a) => [a, want[a]])) });
    });
  }
  await cycle("base");
  await e.edit("A1", "Orders[Fee]");
  await e.display(expected("fee").want);
  await press(e, "Control+z");
  await e.display(expected("base").want);
  await press(e, "Control+y");
  await cycle("fee");
  await choose(e, 1);
  await e.edit("C4", "25");
  await choose(e, 0);
  await cycle("update");
  await choose(e, 1);
  await e.edit("B6", "4");
  await e.edit("C6", "40");
  await choose(e, 0);
  await cycle("grow");
  await e.edit("A1", "Orders[Missing]");
  await cycle("missing");
  await e.edit("A1", qtySelector);
  await cycle("recover");
  await choose(e, 1);
  await e.edit("B2", "Units");
  await choose(e, 0);
  await cycle("rename");
  await e.edit("A1", "Orders[Units]");
  await e.edit("A3", "Units");
  await cycle("retarget");
  await recalculate(runs);
});
test("INDIRECT / malformed and mixed-owner addresses cannot read a partial reference", async (t) => {
  const bad = [
    "Orders[[]:[Fee]]",
    "Orders[[Qty]:[]]",
    "Orders[[#Data],[Qty]:[]]",
    "Orders[@[]]",
    "Orders[[]:[]]",
    "Orders[@[Qty]:[]]",
    "Orders[Qty]junk",
    "Orders[Qty]+1",
    "Orders[[#Data],[Qty],[Fee]]",
    "Orders[[#Data],[]]",
    "Orders[[#Data],]",
    "Orders[]",
    "Orders[Qty",
    "Orders[Qty]]",
    "Orders[Qty]#",
    "Orders[Qty]:Orders[Fee]",
    "Orders[Qty],Orders[Fee]",
    "Orders[Qty][Fee]",
    "SUM(Orders[Qty])",
    "=Orders[Qty]",
    "Sheet9!Orders[Fee]",
    "'[Old.xlsx]Sales'!Orders[Qty]",
    "Sales!Sales!J1",
    "Sales!X!J1",
    "Sales!J1:" + q + "J2",
    q + "B3:Sales!B5",
    "Sales!J1:Sales!J2:Sales!J3",
    q + "B3:" + q + "B5#",
  ];
  const tests = {},
    want = {};
  for (const [i, v] of bad.entries()) {
    const r = i + 1;
    tests["B" + r] = "SUM(INDIRECT(A" + r + "))";
    tests["C" + r] = 'SUM(INDIRECT("' + v + '"))';
    tests["D" + r] = "ISREF(INDIRECT(A" + r + "))";
    tests["E" + r] = "IFERROR(SUM(INDIRECT(A" + r + ")),-1)";
    Object.assign(want, { ["B" + r]: ref, ["C" + r]: ref, ["D" + r]: false, ["E" + r]: -1 });
  }
  const e = await openEditor(t, () => source(bad, tests), "table-text-guard");
  await e.cycle(want, (cells) => {
    for (const [addr, v] of Object.entries(want)) {
      saved(cells, addr, v);
      assert.equal(cells[addr].f, tests[addr]);
    }
  });
});
test("INDIRECT / totals, headers and table width remain distinct after editing", async (t) => {
  const tokens = [
    "Orders",
    "Orders[#Data]",
    "Orders[#All]",
    "Orders[[#Headers],[Fee]]",
    "Orders[[#Totals],[Fee]]",
    "Orders[[#Data],[Fee]]",
    "Orders[[#Headers],[#Data],[Fee]]",
    "Orders[[#Data],[#Totals],[Fee]]",
    "Orders[[Qty]:[Fee]]",
    "Orders[Rate, Local]",
  ];
  const tests = { D4: "INDIRECT(A4)", D5: "INDIRECT(A5)", D6: "SUM(Orders[Rate, Local])" };
  for (const [i] of tokens.entries()) {
    const row = i + 1;
    for (const [k, fn] of ["SUM", "ROWS", "COLUMNS"].entries())
      tests["BCE"[k] + row] = fn + "(INDIRECT(A" + row + "))";
  }
  const e = await openEditor(t, () => source(tokens, tests, true), "table-text-sections");
  for (const n of [60, 65]) {
    if (n === 65) {
      await choose(e, 1);
      await e.edit("C4", "25");
      await choose(e, 0);
    }
    const totals = [294 + n, 294 + n, 294 + 2 * n, 0, n, n, n, 2 * n, 6 + n, 36],
      heights = [3, 3, 5, 1, 1, 3, 4, 4, 3, 3],
      widths = [6, 6, 6, 1, 1, 1, 1, 1, 2, 1];
    const want = { D4: "Fee", D5: n, D6: 36 };
    for (const [i, x] of totals.entries())
      Object.assign(want, { ["B" + (i + 1)]: x, ["C" + (i + 1)]: heights[i], ["E" + (i + 1)]: widths[i] });
    await e.cycle(want, (cells) => {
      for (const [a, v] of Object.entries(want)) saved(cells, a, v);
    });
  }
});
test("INDIRECT / changing a table selector cannot overwrite a spill blocker or save an old cache", async (t) => {
  const e = await openEditor(
    t,
    () => source(["Orders[[#Headers],[Qty]]"], { D1: "INDIRECT(A1)", E1: "SUM(D1#)" }),
    "table-spill",
  );
  await e.edit("D3", "77");
  await e.edit("A1", "Orders[Qty]");
  const blocked = { D1: "#SPILL!", D3: 77, E1: ref };
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!D1/);
  const bytes = await e.save();
  assert.match(e.prompts.shift(), /Sales!D1/);
  const { cells } = await inspect(bytes);
  assert.equal(cells.D1.f, "INDIRECT(A1)");
  assert.equal(cells.D1.v, undefined);
  assert.equal(cells.D2?.v, undefined);
  saved(cells, "D3", 77, false);
  await e.open("blocked-reopen.xlsx", bytes);
  await e.tick();
  await e.display(blocked);
  await e.sel("D3");
  await press(e, "Delete");
  const want = { D1: 1, D2: 2, D3: 3, E1: 6 };
  await e.display(want);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.cycle(want, (cells) => assert.equal(cells.D1.ref, "D1:D3"));
});
