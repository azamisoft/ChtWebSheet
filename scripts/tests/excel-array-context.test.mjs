import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { column, openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { explicitIntersection, scalarArrayFormula } from "../../src/modules/formula/array-context.js";

const formulas = {
  ...column("E", [
    "@B4:B6",
    "@B4",
    '@"hello@B4"',
    "@B4:B6",
    "@B4:B6",
    "@B6:B4",
    "@B4:B6",
    "@SEQUENCE(2,2,4,2)",
    "@{7,8;9,10}",
    "@B10#",
    "@B10#",
    "@B10#",
    "@B10#",
    "@B10#",
  ]),
  ...column("F", [
    "@A:A",
    "@B4#",
    "@B4:D6",
    "@A:A",
    "@A:A",
    "@A:A",
    "@A:A",
    "@B4+1",
    "@B10#:B13",
    "@INDEX(C10#,0,1)",
    "@INDEX(C10#,0,1)",
    "@INDEX(C10#,0,1)",
    "@INDEX(C10#,0,1)",
    "@INDEX(C10#,0,1)",
  ]),
  ...column("G", [
    '@INDIRECT("A1:A8")',
    "_xlfn.SINGLE(A1:A8)",
    "@OFFSET(A1,0,0,8,1)",
    "@OFFSET(A1,0,0,8,1)",
    "@OFFSET(B4#,0,0,3,1)",
    "@INDEX(B4#,0,1)",
    "@(B4#*2)",
    "@TRANSPOSE(A4:A6)",
    "@A20",
    '@INDIRECT("C10#")',
    '@INDIRECT("C10#")',
    '@INDIRECT("C10#")',
    '@INDIRECT("C10#")',
    '@INDIRECT("C10#")',
  ]),
  ...column("H", [
    "@A1:A8*2",
    "2*@A1:A8",
    "@A1:A8+@B4",
    "@A4:A6^2",
    "-@A4:A6",
    "IFERROR(@A4:A6,999)",
    "IFERROR(@A4:A6,999)",
    "SUM(@A4:A8)+1",
    "@INDEX(SEQUENCE(4),0,1)",
    "@B10:B13",
    "@B10:B13",
    "@B10:B13",
    "@B10:B13",
    "@B10:B13",
  ]),
  ...column("I", [
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@'Q 1'!B4:B6",
    "@'Q 1'!B4:B6",
    "@'Q 1'!B4:B6",
    "@'Q 1'!B4:B6",
    "@A:A",
    "@A:A",
    "@'Q 1'!C10#",
    "@'Q 1'!C10#",
    "@'Q 1'!C10#",
    "@'Q 1'!C10#",
    "@'Q 1'!C10#",
  ]),
  ...column("J", [
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
    "@A1:A8",
  ]),
};

function populate(sheet, map) {
  for (const [key, formula] of Object.entries(map)) sheet.getCell(key).value = { formula };
}

test("Implicit intersection / explicit operator and Excel SINGLE through resizes and edits", async t => {
  const book = new Excel.Workbook();
  for (const name of ["Sales", "Q 1"]) {
    const sheet = book.addWorksheet(name);
    [3, 2, 2, 1, 2, 3, 4, 5].forEach((v, i) => {
      sheet.getCell("A" + (i + 1)).value = v;
    });
    populate(sheet, {
      B4: name === "Sales" ? "SEQUENCE(A1,A2,10,10)" : "SEQUENCE(A1,A2,100,100)",
      B10: "SEQUENCE(A1,1,1,1)",
      C10: "SEQUENCE(A1,1,10,10)",
    });
  }
  populate(book.worksheets[0], formulas);
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "intersection");
  const err = "#VALUE!";
  for (const [edit, n, a] of [
    [null, 3, 1],
    [["A1", "1"], 1, 1],
    [["A1", "4"], 4, 1],
    [["A4", "12"], 4, 12],
  ]) {
    if (edit) await e.edit(...edit);
    const one = n === 1;
    // A single cell always resolves. A longer column must intersect the
    // formula row. A fixed reference to a vacated follower sees a blank.
    const select = factor => [1, 2, 3, 4, 5].map(i => (one ? factor : i <= n ? i * factor : err));
    const want = {
      ...column("E", [err, 10, "hello@B4", 10, one ? 0 : 30, one ? 0 : 50, err, 4, 7, ...select(1)]),
      ...column("F", [n, err, err, a, 2, 3, 4, 11, err, ...select(10)]),
      ...column("G", [n, 2, 2, a, one ? 0 : 30, one ? 10 : 50, 20, a, 0, ...select(10)]),
      ...column("H", [n * 2, 4, 12, a * a, -2, 3, 999, 6, 1, 1, one ? 0 : 2, one ? 0 : 3, n === 4 ? 4 : 0, err]),
      ...column("I", [n, 2, 2, 100, 300, 500, err, 5, 0, 10, 20, 30, err, err]),
      ...column("J", [n, 2, 2, a, 2, 3, 4, 5, err, err, err, err, err, err]),
    };
    assert.equal(Object.keys(want).length, 84);
    await e.cycle(want, cells => {
      for (const [key, value] of Object.entries(want)) {
        saved(cells, key, value);
        assert.match(cells[key].f, /_xlfn\.SINGLE\(/i, key);
        assert.doesNotMatch(cells[key].f, /CWSSINGLE/i);
        assert.equal(cells[key].ref, null, key);
      }
      assert.equal(cells.E3.f, '_xlfn.SINGLE("hello@B4")');
      assert.equal(cells.E10.f, "_xlfn.SINGLE(_xlfn.ANCHORARRAY(B10))");
    });
  }
});

const reductions = {
  ...column("E", [
    "SUM(A4:A6*2)",
    "SUM(2*A4:A6)",
    "SUM(A4:A6*A4:A6)",
    "SUM(A4:A6+1)",
    "SUM(IF(A4:A6>1,A4:A6,0))",
    "SUM(ROUND(A4:A6/2,0))",
    "SUM(A4:A6)",
    "SUM(A4:A6)+1",
    "SUMPRODUCT(A4:A6,A4:A6)",
    "SUM(ABS(-A4:A6))",
    "SUM(--(A4:A6>1))",
    "SUM(ABS(A4:A6))",
    "SUM(A4:A6,2*3)",
    "SUM(A4:A6)+SUM(A4:A6)",
  ]),
  ...column("F", [
    "AVERAGE(A4:A6*2)",
    "SUM((A4:A6>1)*A4:A6)",
    "SUM((A4:A6+10)/2)",
    "SUM(A4:A6^2)",
    "SUM(IFERROR(12/A4:A6,0))",
    "SUM(A4:A6-1)",
    "SUM(A4:A6*0)",
    "SUM(--(A4:A6=0))",
    "SUM(ABS(A4:A6-5))",
    "SUM(A4:A6)*3",
    "SUM(2*3,A4:A6)",
    "SUM(A4:A6,A4:A6)",
    "SUM(A4:A6*2)+SUM(A4:A6)",
    "SUMPRODUCT(A4:A6*2)",
  ]),
};

test("Scalar array evaluation / raw Excel exports recalculate without any spill source or cache", async t => {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  for (const i of [1, 2, 3]) sheet.getCell("A" + (3 + i)).value = i;
  populate(sheet, reductions);
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "reduction");
  const checks = [];
  for (const [edit, a, c] of [
    [null, 1, 3],
    [["A4", "4"], 4, 3],
    [["A6", "0"], 4, 0],
  ]) {
    if (edit) await e.edit(...edit);
    const vs = [a, 2, c],
      sum = vs.reduce((s, v) => s + v, 0);
    const squares = vs.reduce((s, v) => s + v * v, 0);
    const large = vs.filter(v => v > 1),
      total = large.reduce((s, v) => s + v, 0);
    const values = {
      ...column("E", [
        2 * sum,
        2 * sum,
        squares,
        sum + 3,
        total,
        vs.reduce((s, v) => s + Math.round(v / 2), 0),
        sum,
        sum + 1,
        squares,
        sum,
        large.length,
        sum,
        sum + 6,
        sum * 2,
      ]),
      ...column("F", [
        (2 * sum) / 3,
        total,
        (sum + 30) / 2,
        squares,
        vs.reduce((s, v) => s + (v ? 12 / v : 0), 0),
        sum - 3,
        0,
        vs.filter(v => !v).length,
        15 - sum,
        sum * 3,
        sum + 6,
        sum * 2,
        sum * 3,
        sum * 2,
      ]),
    };
    await e.cycle(values, async (cells, { zip, xml }) => {
      const sheet = await xml("worksheets/sheet1");
      for (const [key, value] of Object.entries(values)) {
        saved(cells, key, value);
        assert.equal(cells[key].f, reductions[key]);
        const array = !["E7", "E8", "E9", "E13", "E14", "F10", "F11", "F12", "F14"].includes(key);
        assert.equal(cells[key].ref, array ? key + ":" + key : null, key);
        assert.equal(sheet.querySelector('c[r="' + key + '"]').getAttribute("cm"), array ? "1" : null, key);
      }
      checks.push({ zip, values });
    });
  }
  await recalculate(checks);
});

test("Array context / token boundaries, quoted text, table rows and separate scalar arguments", () => {
  for (const f of ['"@A1"+"x""@B4"', "Table1[@Net]", "Table1[[#Data],[@Net]]", "'Q@1'!A1", "[@[Unit price]]"])
    assert.equal(explicitIntersection(f), f);
  for (const [source, expected] of [
    ["@B4#+1", "_xlfn.SINGLE(B4#)+1"],
    ["@'Q 1'!$A$2:$A$9*2", "_xlfn.SINGLE('Q 1'!$A$2:$A$9)*2"],
    ["@INDEX(A1:A5,@C1:C5)", "_xlfn.SINGLE(INDEX(A1:A5,_xlfn.SINGLE(C1:C5)))"],
    ["@Table1[Amount]", "_xlfn.SINGLE(Table1[Amount])"],
    ["@A1:INDEX(B:B,5)", "_xlfn.SINGLE(A1:INDEX(B:B,5))"],
    ["@(A1:A4+5)", "_xlfn.SINGLE((A1:A4+5))"],
  ])
    assert.equal(explicitIntersection(source), expected);
  for (const f of [
    'SUM("a:b*#")',
    "SUM(A1:A5,3*2)",
    "SUM(A1:A5)*2",
    "SUM(@A1:A5*2)",
    "SUM(ROWS(A1:A5)*2)",
    "SUMPRODUCT(A1:A5*B1:B5)",
    "SUM(B4#)",
    "SUM(Table1[@Amount]*2)",
    "SUM(OFFSET(INDEX(A1:A4,2),-1,0))",
    "SUM(INDEX(A:A,0,B1-1))",
    "SUM(XLOOKUP(E1,A2:A14,B2:B14,-1):XLOOKUP(E2,A2:A14,B2:B14))",
    'SUM(INDEX(INDIRECT("B"&A1&":B6"),2))',
  ])
    assert.equal(scalarArrayFormula("=" + f), false, f);
});

test("Scalar array evaluation / preserve the source operation separately from selector arithmetic", () => {
  for (const f of [
    "SUM(INDEX(B2:B5+0,3,1))",
    "INDEX(IFERROR(INDIRECT(A1),0),3)",
    "SUM(INDEX(INDEX(IFNA(B2:B5,0),0),2))",
    "ROWS(IFERROR(OFFSET(B2,0,0,D1),0))",
    "COLUMNS(IFNA(Prices[Qty],-1))",
    'ROWS(TEXTAFTER(A1:A4,"-")+0)',
    'SUM(TEXTAFTER(A1:A4,"-"))',
    "INDEX(ABS(A1:A4*2),2)",
    "SUMPRODUCT(--ISNA(_xlfn.LET(_xlpm.z,B2:B5,_xlpm.z)))",
    "SUMPRODUCT(IFERROR(LET(z,B2:B5,z),0),{1;2;3;4})",
  ]) assert.equal(scalarArrayFormula("=" + f), true, f);
  for (const f of [
    "INDEX(B2:B5,D1-1)",
    "INDEX(B2:B5,MATCH(2,A2:A5,0)+1)",
    "INDEX(SUM(B2:B5),1)",
    "ROWS(OFFSET(B2,-1,0,4))",
    "COLUMNS(@B2:B5)",
    "ROWS(IFERROR(B2,0))",
    'ROWS(TEXTAFTER(A1:A4,"-"))',
    'COLUMNS(_xlfn.TEXTBEFORE(A1:D1,"-"))',
    'INDEX(TEXTAFTER(A1:A4,"-"),2)',
    "ROWS(FILTER(A1:A4,B1:B4>0))",
    'SUMPRODUCT(LET(v,5,v+1),2)',
    'SUMPRODUCT("LET(z,A1:A2,z)",B2:B5)',
    "SUMPRODUCT(A1:A5*B1:B5)",
    "SUM(INDEX(B2:B5,2),3*4)",
  ]) assert.equal(scalarArrayFormula("=" + f), false, f);
});

test("Scalar array evaluation / resize computed inputs without inventing spill followers", async t => {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = "B2:B5";
  sheet.getCell("A2").value = 2;
  for (const [k, v] of Object.entries({ B2: 10, B4: 30, B5: 40 })) sheet.getCell(k).value = v;
  populate(sheet, {
    B3: "NA()",
    D1: "SUM(INDEX(IFERROR(INDIRECT(A1),0),0,1))",
    D2: "ROWS(IFERROR(INDIRECT(A1),0))",
    D3: "COLUMNS(IFERROR(INDIRECT(A1),0))",
    D4: "SUMPRODUCT(IFERROR(LET(data,INDIRECT(A1),data),0))",
    D5: "INDEX(IFERROR(INDIRECT(A1),0),A2,1)",
    E1: "INDEX(B2:B5,A2+1)",
    E2: "ROWS(B2:B5)",
    E3: "SUMPRODUCT(B4:B5*2)",
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "array-inputs");
  const checks = [];
  for (const [input, sum, rows, second] of [
    [null, 80, 4, 0],
    ["B3:B4", 30, 2, 30],
    ["B2:B5", 80, 4, 0],
  ]) {
    if (input) await e.edit("A1", input);
    const values = { ...column("D", [sum, rows, 1, sum, second]), E1: 30, E2: 4, E3: 140 };
    await e.cycle(values, async (cells, { zip, xml }) => {
      const sheet = await xml("worksheets/sheet1");
      for (const [a, v] of Object.entries(values)) {
        saved(cells, a, v);
        const marked = a[0] === "D";
        assert.equal(cells[a].ref, marked ? a + ":" + a : null, a);
        assert.equal(sheet.querySelector('c[r="' + a + '"]').getAttribute("cm"), marked ? "1" : null, a);
      }
      checks.push({ zip, values });
    });
  }
  await recalculate(checks);
});

test("Array evaluation / a lost array marker blocks download on cancel and preserves the sheet", async t => {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = 4;
  sheet.getCell("A2").value = 5;
  sheet.getCell("B1").value = { formula: "SUM(A1:A2*2)" };
  sheet.getCell("B2").value = { formula: "SUM(INDEX(IFERROR(A1:A2,0),0))" };
  sheet.getCell("B3").value = { formula: "INDEX(ABS(A1:A2),2)" };
  sheet.getCell("B4").value = { formula: "MATCH(5,ABS(LET(nums,A1:A2,nums)),0)" };
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "array-warning");
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const result = original.call(this, text, type);
      result.querySelector('c[r="B1"] f[ref="B1:B1"]')?.removeAttribute("t");
      result.querySelector('c[r="B2"] f[ref="B2:B2"]')?.removeAttribute("ref");
      result.querySelector('c[r="B3"] f[ref="B3:B3"]')?.removeAttribute("t");
      result.querySelector('c[r="B4"] f[ref="B4:B4"]')?.removeAttribute("ref");
      return result;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!B1.*array B1:B1/);
  assert.match(warning, /Sales!B2.*array B2:B2/);
  assert.match(warning, /Sales!B3.*array B3:B3/);
  assert.match(warning, /Sales!B4.*array B4:B4/);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle({ B1: 18, B2: 9, B3: 5, B4: 2 }, cells => {
    saved(cells, "B3", 5);
    saved(cells, "B4", 2);
    assert.equal(cells.B3.ref, "B3:B3");
    assert.equal(cells.B4.ref, "B4:B4");
    saved(cells, "B2", 9);
    assert.equal(cells.B2.ref, "B2:B2");
    saved(cells, "B1", 18);
    assert.equal(cells.B1.ref, "B1:B1");
  });
});

test("Implicit intersection / horizontal ranges, input, scalar errors and mixed array arithmetic", async t => {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  [2, 4, 8].forEach((v, i) => {
    sheet.getCell(1, i + 1).value = v;
  });
  populate(sheet, {
    A2: "@A1:C1",
    B2: "_xlfn.SINGLE(A1:C1)",
    C2: "@1:1",
    D2: "@A1:C1",
    F1: "A1:C1+@A1:A2",
    B3: "@(A1:C1*2)",
    D3: "@(1/0)",
    F3: "SUM(F1#)",
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "horizontal");
  await e.edit("C3", "=@A1:C1+1");
  for (const v of [8, 16]) {
    if (v !== 8) await e.edit("C1", String(v));
    await e.cycle(
      { A2: 2, B2: 4, C2: v, D2: "#VALUE!", F1: 4, G1: 6, H1: v + 2, B3: 4, C3: v + 1, D3: "#DIV/0!", F3: v + 12 },
      cells => {
        assert.equal(cells.C3.f, "_xlfn.SINGLE(A1:C1)+1");
        assert.equal(cells.F1.ref, "F1:H1");
      },
    );
  }
});

test("Scalar array evaluation / merged followers never claim the master's formula on import", async t => {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = 3;
  sheet.getCell("A2").value = 5;
  sheet.mergeCells("B1:D2");
  sheet.getCell("B1").value = { formula: "SUM(A1:A2*2)", result: 16, shareType: "array", ref: "B1:B1" };
  sheet.getCell("E1").value = { formula: "B1+1" };
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "merged-total");
  for (const n of [3, 0, 7]) {
    if (n !== 3) await e.edit("A1", String(n));
    const total = (n + 5) * 2;
    await e.cycle({ B1: total, E1: total + 1 }, async (cells, { xml }) => {
      const sheet = await xml("worksheets/sheet1");
      assert.ok(sheet.querySelector('mergeCell[ref="B1:D2"]'));
      saved(cells, "B1", total);
      assert.equal(cells.B1.ref, "B1:B1");
      for (const key of ["C1", "D1", "B2", "C2", "D2"]) assert.equal(cells[key]?.f, undefined);
    });
  }
});
