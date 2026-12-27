import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";
const records = [
  "Tokyo,A,001",
  "Osaka,B,002",
  "Sendai",
  "Kobe,C,004",
  ",X,,009",
  "001,AB",
  2,
  3,
  4,
  5,
  6,
  7,
  8,
  9,
  10,
];
const headers = '{"City","Area","Code"}';
const stack = (range, seed = headers) =>
  "REDUCE(" + seed + "," + range + ',LAMBDA(acc,item,VSTACK(acc,TEXTSPLIT(item,","))))';
const cases = {
  rows: {
    B1: stack("A1:A4"),
    F1: "IFERROR(ROWS(B1#),-1)",
    F2: "IFERROR(COLUMNS(B1#),-1)",
    F3: 'IFERROR(D2,"err")',
    F4: 'IFERROR(C4,"none")',
    F5: 'IFERROR(B5,"error")',
    B7: "DROP(" + stack("A1:A4", '""') + ",1)",
    F7: "IFERROR(ROWS(B7#),-1)",
    F8: "IFERROR(COLUMNS(B7#),-1)",
    F9: 'IFERROR(D10,"err")',
    F10: 'IFERROR(B9,"err")',
    B12: 'REDUCE("ID",A7:A10,LAMBDA(acc,item,HSTACK(acc,item*2)))',
    B13: "IFERROR(COLUMNS(B12#),-1)",
    B14: "IFERROR(SUM(C12:F12),-1)",
    B15: "IFERROR(SUM(B12#),-1)",
  },
  scan: {
    B1: "SCAN(0,A7:A11,LAMBDA(acc,item,acc+item))",
    C1: "SCAN(1,A7:A11,LAMBDA(acc,item,acc*item))",
    D1: "SCAN(,A7:A11,LAMBDA(acc,item,acc*item))",
    E1: 'SCAN("",A7:A11,LAMBDA(acc,item,acc&item))',
    F1: "IFERROR(ROWS(B1#),-1)",
    F2: "IFERROR(SUM(B1#),-1)",
    F3: "IFERROR(B4,-1)",
    F4: "IFERROR(ROWS(C1#),-1)",
    F5: "IFERROR(D5,-1)",
    B7: "SCAN(0,{1,2;3,4},LAMBDA(acc,item,acc+item))",
    D7: "SCAN(0,TAKE(A7:A12,3),LAMBDA(acc,item,acc+item))",
    F7: "IFERROR(COLUMNS(B7#),-1)",
    F8: "IFERROR(ROWS(B7#),-1)",
    F9: "IFERROR(ROWS(D7#),-1)",
    B11: "REDUCE(,A7:A11,LAMBDA(acc,item,acc*item))",
    B12: "REDUCE(,A7:A10,LAMBDA(acc,item,acc-item))",
    B13: "REDUCE(,A7,LAMBDA(acc,item,acc+item+1))",
    B14: "REDUCE(0,A7:A10,LAMBDA(acc,item,acc+item))",
    B15: "IFERROR(ROWS(B14#),-1)",
  },
  nested: {
    B1: 'MAP(A1:A4,LAMBDA(item,TEXTSPLIT(item,",")))',
    D1: 'BYROW(A1:A4,LAMBDA(item,TEXTSPLIT(item,",")))',
    F1: 'SCAN("",A1:A4,LAMBDA(acc,item,VSTACK(acc,item)))',
    B7: "BYCOL({1,2;3,4},LAMBDA(item,item*2))",
    E7: "MAKEARRAY(2,2,LAMBDA(ii,jj,SEQUENCE(ii+1)))",
    B10: "IFERROR(ROWS(B1#),-1)",
    B11: "IFERROR(ROWS(D1#),-1)",
    B12: "IFERROR(ROWS(F1#),-1)",
    B13: "IFERROR(ROWS(B7#),-1)",
    B14: "IFERROR(ROWS(E7#),-1)",
  },
  direct: {
    B1: "MAP(A7:A10,LAMBDA(item,item*2))",
    C1: "BYROW(A7:A10,LAMBDA(item,SUM(item)))",
    D1: "MAKEARRAY(2,2,LAMBDA(ii,jj,ii*10+jj))",
    F1: "IFERROR(ROWS(B1#),-1)",
    F2: "IFERROR(ROWS(C1#),-1)",
    F3: "IFERROR(ROWS(D1#),-1)",
    F4: "IFERROR(COLUMNS(D1#),-1)",
    F5: "IFERROR(SUM(D1#),-1)",
    B7: "BYCOL({1,2;3,4},LAMBDA(item,SUM(item)))",
    D7: "IFERROR(COLUMNS(B7#),-1)",
    D8: "IFERROR(SUM(B7#),-1)",
    B10: "REDUCE(0,A7:A9,LAMBDA(acc,item,acc+{1,2}*item))",
    D10: "IFERROR(COLUMNS(B10#),-1)",
    B12: "LET(out," + stack("A1:A3") + ",out)",
    F12: "IFERROR(ROWS(B12#),-1)",
  },
};
async function make(forms, extra = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  records.forEach((v, i) => (s.getCell("A" + (i + 1)).value = v));
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f.replace(
        /\b(REDUCE|TEXTJOIN|SCAN|LAMBDA|TEXTSPLIT|HSTACK|VSTACK|DROP|TAKE|SEQUENCE|MAP|BYROW|BYCOL|MAKEARRAY|LET)\(/g,
        "_xlfn.$1(",
      ),
    };
  return book.xlsx.writeBuffer();
}
const scalar = {
  scalar: {
    B1: "REDUCE(,A7:A11,LAMBDA(acc,item,acc*item))",
    B2: "REDUCE(0,A7:A11,LAMBDA(acc,item,acc*item))",
    B3: "REDUCE(,A7:A11,LAMBDA(acc,item,acc-item))",
    B4: "REDUCE(,A7,LAMBDA(acc,item,acc+item*2))",
    B5: "REDUCE(0,A7,LAMBDA(acc,item,acc+item*2))",
    B6: "REDUCE(,A7,LAMBDA(item,item))",
    B7: "REDUCE(,{1,2;3,4},LAMBDA(acc,item,acc*10+item))",
    B8: "REDUCE(0,{1;1/0;3},LAMBDA(acc,item,acc+item))",
    B9: "REDUCE(0,{1;1/0;3},LAMBDA(acc,item,acc+IFERROR(item,0)))",
    B10: "REDUCE(0,{1;1/0;3},LAMBDA(acc,item,IFERROR(acc,0)+item))",
    B11: "REDUCE(0,A7:A11,LAMBDA(_xlpm.acc,_xlpm.item,_xlpm.acc+_xlpm.item))",
    B12: 'REDUCE("",A7:A9,LAMBDA(acc,item,acc&"item:"&item))',
    B13: "REDUCE(0,A7:A9,LAMBDA(acc,item,acc+LET(item,item*2,item)))",
    B14: "REDUCE(0,A7:A9,LAMBDA(acc,item,acc+item*2))",
    B15: "REDUCE(1,A7:A9,LAMBDA(acc,item,acc+item))",
    C1: "SCAN(,A7:A10,LAMBDA(acc,item,acc-item))",
    D1: "SCAN(0,A7:A10,LAMBDA(acc,item,acc-item))",
    E1: "SCAN(0,{1;1/0;3},LAMBDA(acc,item,IFERROR(acc,0)+item))",
    F1: "SCAN(0,{1;1/0;3},LAMBDA(acc,item,acc+item))",
    G1: "SCAN(0,A7:A11,LAMBDA(_xlpm.acc,_xlpm.item,_xlpm.acc+_xlpm.item))",
    C6: "MAKEARRAY(0,1,LAMBDA(ii,jj,ii+jj))",
    D6: "MAKEARRAY(-1,1,LAMBDA(ii,jj,ii+jj))",
    E6: "MAKEARRAY(1/0,1,LAMBDA(ii,jj,ii+jj))",
    F6: "MAKEARRAY(1,0,LAMBDA(ii,jj,ii+jj))",
    C9: "MAP({1;2;3},LAMBDA(n,IF(n=2,NA(),n*10)))",
    D9: "SCAN(,A7,LAMBDA(acc,item,acc+item+1))",
    E9: "MAP({1;2;3},{10;20},LAMBDA(a,b,a+b))",
    F9: "BYROW({1,2;3,4},LAMBDA(rowData,SUM(rowData)))",
    C13: "MAKEARRAY(2,2,LAMBDA(ii,jj,IF(ii=jj,1/0,ii+jj)))",
    E13: "MAP({1,2;3,4},LAMBDA(item,item*2))",
    G13: "SUM(E13#)",
  },
};
const resize = {
  B1: "SCAN(0,TAKE(A7:A12,F1),LAMBDA(acc,item,acc+item))",
  C1: "MAP(TAKE(A7:A12,F1),LAMBDA(item,item*2))",
  G1: "IFERROR(ROWS(B1#),-1)",
  G2: "IFERROR(SUM(B1#),-1)",
  G3: "IFERROR(B4,-1)",
  G4: "IFERROR(C4,-1)",
  G5: "IFERROR(ROWS(C1#),-1)",
  B8: "REDUCE(0,TAKE(A7:A12,F1),LAMBDA(acc,item,IF(item<=2,item,HSTACK(acc,item))))",
  G8: "IFERROR(COLUMNS(B8#),-1)",
  G9: "IFERROR(SUM(B8#),-1)",
  G10: "IFERROR(B8,-1)",
  G11: "IFERROR(E8,-1)",
  B10: stack("TAKE(A1:A5,F1)"),
  G12: "IFERROR(ROWS(B10#),-1)",
  G13: "IFERROR(COLUMNS(B10#),-1)",
  G14: 'IFERROR(D12,"err")',
  G15: 'IFERROR(B14,"err")',
};
const control = {
  B12: '"ID"',
  B14: "PRODUCT(A7:A11)",
  C14: "A7-SUM(A8:A11)",
  D14: "A7-SUM(A8:A10)",
  E14: "SUM(A7:A10)",
  F14: "SUM(A7:A9)*2",
  G14: "SUM(A7:A9)",
  B15: "SUM(B1:B5)",
  C15: "SUM(C12:F12)",
  D15: "SUM(E1:E5)",
};
for (let i = 1; i <= 5; i++) {
  control["B" + i] = "SUM(A7:A" + (i + 6) + ")";
  control["C" + i] = "PRODUCT(A7:A" + (i + 6) + ")";
  control["D" + i] = 'TEXTJOIN("",FALSE,A7:A' + (i + 6) + ")";
  control["E" + i] = "A" + (i + 6) + "*2";
}
for (let i = 1; i <= 4; i++) {
  const key = "A" + i,
    first = 'FIND(",",' + key + ")",
    second = 'FIND(",",' + key + "," + first + "+1)";
  control["B" + (i + 6)] = "IFERROR(LEFT(" + key + "," + first + "-1)," + key + ")";
  control["C" + (i + 6)] = "IFERROR(MID(" + key + "," + first + "+1," + second + "-" + first + "-1),NA())";
  control["D" + (i + 6)] = "IFERROR(RIGHT(" + key + ",LEN(" + key + ")-" + second + "),NA())";
  control["CDEF"[i - 1] + "12"] = "A" + (i + 6) + "*2";
}
const fixtures = { ...cases, ...scalar, control };
const CALC = "#CALC!",
  NA = "#N/A",
  DIV = "#DIV/0!",
  VALUE = "#VALUE!";
function block(start, rows) {
  const row = Number(start.slice(1));
  return Object.fromEntries(
    rows.flatMap((line, i) =>
      line.map((v, j) => [String.fromCharCode(start.charCodeAt(0) + j) + (row + i), v]),
    ),
  );
}
const col = (start, values) =>
  block(
    start,
    values.map((v) => [v]),
  );
const heading = ["City", "Area", "Code"];
const details = [
  ["Tokyo", "A", "001"],
  ["Osaka", "B", "002"],
  ["Sendai", NA, NA],
  ["Kobe", "C", "004"],
  ["", "X", "", "009"],
];
const sums = [2, 5, 9, 14, 20],
  products = [2, 6, 24, 120, 720],
  strings = ["2", "23", "234", "2345", "23456"],
  doubles = [4, 6, 8, 10, 12];
const expected = {
  rows: {
    ...block("B1", [heading, ...details.slice(0, 4)]),
    ...col("F1", [5, 3, "001", "none", "Kobe"]),
    ...block("B7", details.slice(0, 4)),
    ...col("F7", [4, 3, "004", "Sendai"]),
    ...block("B12", [["ID", 4, 6, 8, 10]]),
    B13: 5,
    B14: 28,
    B15: 28,
  },
  scan: {
    ...col("B1", sums),
    ...col("C1", products),
    ...col("D1", products),
    ...col("E1", strings),
    ...col("F1", [5, 50, 14, 5, 720]),
    ...block("B7", [
      [1, 3],
      [6, 10],
    ]),
    ...col("D7", [2, 5, 9]),
    ...col("F7", [2, 2, 3]),
    ...col("B11", [720, -10, 2, 14, -1]),
  },
  nested: { B1: CALC, D1: CALC, F1: CALC, B7: CALC, E7: CALC, ...col("B10", [-1, -1, -1, -1, -1]) },
  direct: {
    ...col("B1", doubles.slice(0, 4)),
    ...col("C1", [2, 3, 4, 5]),
    ...block("D1", [
      [11, 12],
      [21, 22],
    ]),
    ...col("F1", [4, 4, 2, 2, 66]),
    B7: 4,
    C7: 6,
    D7: 2,
    D8: 10,
    B10: 9,
    C10: 18,
    D10: 2,
    ...block("B12", [heading, ...details.slice(0, 3)]),
    F12: 4,
  },
  scalar: {
    ...col("B1", [720, 0, -16, 2, 4, VALUE, 1234, DIV, 4, 3, 20, "item:2item:3item:4", 18, 18, 10]),
    ...col("C1", [2, -1, -5, -10]),
    ...col("D1", [-2, -5, -9, -14]),
    ...col("E1", [1, DIV, 3]),
    ...col("F1", [1, DIV, DIV]),
    ...col("G1", sums),
    C6: VALUE,
    D6: VALUE,
    E6: DIV,
    F6: VALUE,
    ...col("C9", [10, NA, 30]),
    D9: 2,
    ...col("E9", [11, 22, NA]),
    F9: 3,
    F10: 7,
    ...block("C13", [
      [DIV, 3, 2, 4],
      [3, DIV, 6, 8],
    ]),
    G13: 20,
  },
  control: {
    ...col("B1", sums),
    ...col("C1", products),
    ...col("D1", strings),
    ...col("E1", doubles),
    ...block("B7", details.slice(0, 4)),
    ...block("B12", [["ID", 4, 6, 8, 10]]),
    ...block("B14", [
      [720, -16, -10, 14, 18, 9],
      [50, 28, 40],
    ]),
  },
};
const refs = {
  rows: ["B1:D5", "B7:D10", "B12:F12"],
  scan: ["B1:B5", "C1:C5", "D1:D5", "E1:E5", "B7:C8", "D7:D9"],
  nested: ["B1:B1", "D1:D1", "F1:F1", "B7:B7", "E7:E7"],
  direct: ["B1:B4", "C1:C4", "D1:E2", "B7:C7", "B10:C10", "B12:D15"],
  scalar: [
    "C1:C4",
    "D1:D4",
    "E1:E3",
    "F1:F3",
    "G1:G5",
    "C6:C6",
    "D6:D6",
    "E6:E6",
    "F6:F6",
    "C9:C11",
    "D9:D9",
    "E9:E11",
    "F9:F10",
    "C13:D14",
    "E13:F14",
  ],
  control: [],
};
const total = (values) => values.reduce((a, b) => a + b, 0);
function resized(n) {
  const count = Math.max(1, n),
    seq = [2, 3, 4, 5, 6].slice(0, n);
  const grid = n ? [heading, ...details.slice(0, n)] : [heading, [CALC, NA, NA]];
  return {
    ...col("B1", n ? sums.slice(0, n) : [CALC]),
    ...col("C1", n ? doubles.slice(0, n) : [CALC]),
    ...col("G1", [n || -1, n ? total(sums.slice(0, n)) : -1, n >= 4 ? 14 : 0, n >= 4 ? 10 : 0, n || -1]),
    ...block("B8", [n ? seq : [CALC]]),
    ...block(
      "B10",
      grid.map((row) => (n === 5 && row.length === 3 ? [...row, NA] : row)),
    ),
    ...col("G8", [
      n > 1 ? n : -1,
      n > 1 ? total(seq) : -1,
      n ? 2 : -1,
      n >= 4 ? 5 : 0,
      count + 1,
      n === 5 ? 4 : 3,
      n >= 2 ? "002" : 0,
      n >= 4 ? "Kobe" : 0,
    ]),
  };
}
function resizedRefs(n) {
  const count = Math.max(1, n);
  return [
    "B1:B" + count,
    "C1:C" + count,
    "B8:" + "BCDEF"[count - 1] + "8",
    "B10:" + (n === 5 ? "E" : "D") + (10 + count),
  ];
}
function verify(cells, want, forms, ranges) {
  for (const [k, v] of Object.entries(want)) saved(cells, k, v, !!forms[k]);
  assert.deepEqual(
    Object.values(cells)
      .map((v) => v.ref)
      .filter(Boolean)
      .sort(),
    [...ranges].sort(),
  );
  for (const [k, f] of Object.entries(forms)) {
    assert.ok(Object.hasOwn(want, k), k + " missing expected value");
    assert.doesNotMatch(cells[k].f, /CWSMATRIX|CWSAPPLY|CWSSPILL/);
    if (f.includes("LAMBDA(")) assert.match(cells[k].f, /_xlfn\.LAMBDA\(_xlpm\./);
  }
}
for (const [name, forms] of Object.entries(fixtures)) {
  test("Excel lambda results in the grid, caches and reopened workbook / " + name, async (t) => {
    const e = await openEditor(t, () => make(forms), "lambda-" + name);
    const runs = [];
    await e.cycle(expected[name], (cells, { zip }) => {
      verify(cells, expected[name], forms, refs[name]);
      if (name === "control") runs.push({ zip, values: expected.control });
    });
    // Calc builds without LAMBDA support can still independently recompute
    // these equivalent arithmetic and text formulas with all caches removed.
    if (runs.length) await recalculate(runs);
  });
}
test("REDUCE can shrink to a scalar while SCAN retains its one-cell spill", async (t) => {
  const e = await openEditor(t, () => make(resize, { F1: 4 }), "lambda-resize");
  for (const [step, n] of [4, 2, 1, 5, 0, 4].entries()) {
    if (step) await e.edit("F1", String(n));
    if (n === 1) {
      await e.display(resized(1));
      await press(e, "Control+z");
      await e.display(resized(2));
      await press(e, "Control+y");
    }
    const want = resized(n);
    await e.cycle(want, (cells) => {
      verify(cells, want, resize, resizedRefs(n));
      for (const k of ["B2", "B4", "C4", "C8", "D8", "F8", "C12", "D13", "E10", "E15"])
        if (!(k in want)) assert.equal(cells[k]?.v, undefined, k);
    });
  }
});

test("XLSX parameter names follow LAMBDA scope and do not escape across LET or references", () => {
  const pairs = [
    [
      'LAMBDA(item,item+"item"&Sheet1!item&Table1[item])',
      '_xlfn.LAMBDA(_xlpm.item,_xlpm.item+"item"&Sheet1!item&Table1[item])',
    ],
    [
      "LAMBDA(x,LET(x,x+1,x)+x)(3)+x",
      "_xlfn.LAMBDA(_xlpm.x,_xlfn.LET(_xlpm.x,_xlpm.x+1,_xlpm.x)+_xlpm.x)(3)+x",
    ],
    [
      "LAMBDA(x,MAP(A1:A2,LAMBDA(y,x+y)))",
      "_xlfn.LAMBDA(_xlpm.x,_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.y,_xlpm.x+_xlpm.y)))",
    ],
    ["LAMBDA(fn,v,fn(v))", "_xlfn.LAMBDA(_xlpm.fn,_xlpm.v,_xlpm.fn(_xlpm.v))"],
    ["LAMBDA(料金,料金*2)", "_xlfn.LAMBDA(_xlpm.料金,_xlpm.料金*2)"],
    ['LAMBDA(n,IF(n=0,"_xlpm.n",n))', '_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n=0,"_xlpm.n",_xlpm.n))'],
  ];
  for (const [display, encoded] of pairs) {
    assert.equal(functionSpelling(display, "xlsx"), encoded);
    assert.equal(functionSpelling(encoded, "xlsx"), encoded);
    assert.equal(functionSpelling(encoded, "display"), display);
    assert.equal(invalidFunctionSpelling(encoded), undefined);
    assert.equal(invalidFunctionSpelling(encoded.replace("_xlpm.", "")), "LAMBDA parameter");
  }
});
test("LET encodes only bound parameters, including nested scopes and callable values", () => {
  for (const [display, encoded] of [
    [
      "LET(Price,Price+2,Fee,Price*3,Fee+Price)+Price",
      "_xlfn.LET(_xlpm.Price,Price+2,_xlpm.Fee,_xlpm.Price*3,_xlpm.Fee+_xlpm.Price)+Price",
    ],
    [
      'LET(Item,2,Item+Table1[Item]+Sales!Item+LEN("Item"))',
      '_xlfn.LET(_xlpm.Item,2,_xlpm.Item+Table1[Item]+Sales!Item+LEN("Item"))',
    ],
    [
      "LET(額,3,LET(額,額+1,額)+額)",
      "_xlfn.LET(_xlpm.額,3,_xlfn.LET(_xlpm.額,_xlpm.額+1,_xlpm.額)+_xlpm.額)",
    ],
    ["LET(fn,LAMBDA(x,x+1),fn(9))", "_xlfn.LET(_xlpm.fn,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.fn(9))"],
  ]) {
    assert.equal(functionSpelling(display, "xlsx"), encoded);
    assert.equal(functionSpelling(encoded, "display"), display);
    assert.equal(functionSpelling(encoded, "xlsx"), encoded);
    assert.equal(invalidFunctionSpelling(encoded), undefined);
    assert.equal(invalidFunctionSpelling(encoded.replace("_xlpm.", "")), "LET parameter");
    const doubled = encoded.replace("_xlpm.", "_xlpm._xlpm.");
    assert.equal(invalidFunctionSpelling(doubled), "LET parameter");
    assert.equal(functionSpelling(doubled, "xlsx"), encoded);
  }
});

test("LET save audit rejects a missing parameter marker and recovers on retry", async (t) => {
  const e = await openEditor(t, () => make({ B1: "LET(units,A1,units*2)" }, { A1: 5 }), "let-audit");
  await e.display({ B1: 10 });
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="B1"] f');
      if (fn) fn.textContent = fn.textContent.replace("_xlpm.units*", "units*");
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /function prefix LET parameter/);
  await e.p.evaluate(() => window.resetParser());
  await e.cycle({ B1: 10 }, (cells) => assert.equal(cells.B1.f, "_xlfn.LET(_xlpm.units,A1,_xlpm.units*2)"));
});

test("failed nested result clears all old followers, then input edits restore the array", async (t) => {
  const forms = {
    B1: 'MAP(A1:A3,LAMBDA(item,TEXTSPLIT(item,",")))',
    C1: "IFERROR(ROWS(B1#),-1)",
    C2: "B2",
    C3: "B3",
  };
  const e = await openEditor(t, () => make(forms, { A1: "Tokyo", A2: "Osaka" }), "map-restore");
  const good = { B1: "Tokyo", B2: "Osaka", B3: "Sendai", C1: 3, C2: "Osaka", C3: "Sendai" };
  await e.cycle(good, (cells) => verify(cells, good, forms, ["B1:B3"]));
  await e.edit("A2", "Osaka,B");
  const failed = { B1: CALC, C1: -1, C2: 0, C3: 0 };
  await e.cycle(failed, (cells) => {
    verify(cells, failed, forms, ["B1:B1"]);
    for (const k of ["B2", "B3"]) assert.equal(cells[k]?.v, undefined);
  });
  await e.edit("A2", "Osaka");
  await e.cycle(good, (cells) => verify(cells, good, forms, ["B1:B3"]));
});
test("REDUCE respects occupied cells and retries without altering existing content", async (t) => {
  const forms = { B1: stack("TAKE(A1:A4,F1)"), G1: "IFERROR(ROWS(B1#),-1)", G2: 'IFERROR(D5,"err")' };
  const e = await openEditor(t, () => make(forms, { F1: 2, D5: "reserved" }), "reduce-blocked");
  await e.display({ G1: 3, G2: "reserved", B3: "Osaka" });
  await e.edit("F1", "4");
  await e.display({ B1: "#SPILL!", D5: "reserved", G1: -1, G2: "reserved" });
  await press(e, "Control+z");
  await e.display({ G1: 3, G2: "reserved", B3: "Osaka" });
  await e.sel("D5");
  await press(e, "Delete");
  await e.edit("F1", "4");
  const ready = { ...block("B1", [heading, ...details.slice(0, 4)]), G1: 5, G2: "004" };
  await e.cycle(ready, (cells) => verify(cells, ready, forms, ["B1:D5"]));
});
test("save audit rejects altered parameter spelling, missing array range and wrong cached value", async (t) => {
  const e = await openEditor(t, () => make(resize, { F1: 2 }), "reduce-damage");
  await e.cycle(resized(2), (cells) => verify(cells, resized(2), resize, resizedRefs(2)));
  await e.edit("F1", "1");
  await e.display(resized(1));
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="B8"] f[ref="B8:B8"]');
      if (fn) {
        fn.removeAttribute("ref");
        fn.textContent = fn.textContent.replace("_xlpm.acc", "acc");
        fn.parentElement.querySelector("v").textContent = "999";
      }
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 1);
  const warning = e.prompts.shift();
  for (const key of ["array B8:B8", "formula source", "function prefix LAMBDA parameter", "formula cache"])
    assert.ok(warning?.includes(key), warning);
  await e.p.evaluate(() => window.resetParser());
  await e.cycle(resized(1), (cells) => verify(cells, resized(1), resize, resizedRefs(1)));
});
