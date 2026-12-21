import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

async function make(forms, extra = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (let i = 1; i <= 9; i++) s.getCell("A" + i).value = 10 + i;
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f
        .replace(/\b(WRAPCOLS|WRAPROWS|EXPAND|TOROW|TOCOL|DROP|TAKE)\(/g, "_xlfn.$1(")
        .replace(/([A-H]\d+)#/g, "_xlfn.ANCHORARRAY($1)"),
    };
  return book.xlsx.writeBuffer();
}

const NA = "#N/A",
  DIV = "#DIV/0!",
  CALC = "#CALC!",
  VAL = "#VALUE!",
  NUM = "#NUM!";
const fixtures = {
  rows: [
    [1, "WRAPROWS(A1:A3,5,77)", [[11, 12, 13]]],
    [
      4,
      "WRAPROWS(A1:A5,3,NA())",
      [
        [11, 12, 13],
        [14, 15, NA],
      ],
    ],
    [
      7,
      "WRAPROWS(A1:A5,2,1/0)",
      [
        [11, 12],
        [13, 14],
        [15, DIV],
      ],
    ],
    [
      11,
      "WRAPROWS(A1:A4,2,NA())",
      [
        [11, 12],
        [13, 14],
      ],
    ],
  ],
  cols: [
    [1, "WRAPCOLS(A1:A3,5,77)", [[11], [12], [13]]],
    [
      7,
      "WRAPCOLS(A1:A5,3,NA())",
      [
        [11, 14],
        [12, 15],
        [13, NA],
      ],
    ],
    [
      11,
      "WRAPCOLS(A1:A5,2,1/0)",
      [
        [11, 13, 15],
        [12, 14, DIV],
      ],
    ],
    [
      14,
      "WRAPCOLS(A1:A4,2,NA())",
      [
        [11, 13],
        [12, 14],
      ],
    ],
  ],
  invalid: [
    [1, "WRAPROWS({1,2;3,4},2)", VAL],
    [4, "WRAPCOLS({1,2;3,4},2)", VAL],
    [7, "WRAPROWS(A1:A3,0)", NUM],
    [11, "WRAPCOLS(A1:A3,-1)", NUM],
  ],
  slices: [
    [
      1,
      "TAKE({1,2,3;4,5,6},,-2)",
      [
        [2, 3],
        [5, 6],
      ],
    ],
    [
      4,
      "DROP({1,2,3;4,5,6},,1)",
      [
        [2, 3],
        [5, 6],
      ],
    ],
    [7, "TAKE({1,2,3;4,5,6},1,)", [[1, 2, 3]]],
    [10, "TAKE(A1:A4,0)", CALC],
    [13, "DROP(A1:A4,4)", CALC],
  ],
  grow: [
    [
      1,
      "EXPAND(A1:A2,,3,99)",
      [
        [11, 99, 99],
        [12, 99, 99],
      ],
    ],
    [
      4,
      "EXPAND({1,2;3,4},3,,0)",
      [
        [1, 2],
        [3, 4],
        [0, 0],
      ],
    ],
    [
      8,
      "EXPAND(A1:A2,3,2,NA())",
      [
        [11, NA],
        [12, NA],
        [NA, NA],
      ],
    ],
    [
      12,
      "EXPAND(1/0,2,3,42)",
      [
        [DIV, 42, 42],
        [42, 42, 42],
      ],
    ],
  ],
  typed: [
    [
      1,
      'WRAPROWS({TRUE,FALSE,"001","#N/A",""},3,"no")',
      [
        [true, false, "001"],
        [NA, "", "no"],
      ],
    ],
    [
      4,
      "WRAPCOLS(A1:A5,3,FALSE)",
      [
        [11, 14],
        [12, 15],
        [13, false],
      ],
    ],
    [
      8,
      "EXPAND(NA(),2,2,0)",
      [
        [NA, 0],
        [0, 0],
      ],
    ],
    [11, "WRAPROWS(NA(),2,88)", NA],
    [
      13,
      "WRAPROWS({1,2,3},2,NA())",
      [
        [1, 2],
        [3, NA],
      ],
    ],
  ],
  nest: [
    [
      1,
      "TAKE(WRAPROWS(A1:A5,3),,-2)",
      [
        [12, 13],
        [15, NA],
      ],
    ],
    [
      5,
      "DROP(EXPAND({1,2;3,4},,4,0),,1)",
      [
        [2, 0, 0],
        [4, 0, 0],
      ],
    ],
    [
      8,
      'WRAPROWS(TOCOL({1,2;3,4}),3,"x")',
      [
        [1, 2, 3],
        [4, "x", "x"],
      ],
    ],
    [
      11,
      'WRAPCOLS(TOROW({1,2;3,4}),3,"x")',
      [
        [1, 4],
        [2, "x"],
        [3, "x"],
      ],
    ],
  ],
  axis: [
    [
      1,
      "TAKE({1,2,3;4,5,6},-9,2)",
      [
        [1, 2],
        [4, 5],
      ],
    ],
    [4, "DROP({1,2,3;4,5,6},-1,-1)", [[1, 2]]],
    [6, "TAKE(A1:A4,NA())", NA],
    [8, "EXPAND(A1:A2,1,3)", VAL],
    [10, 'WRAPROWS(A1:A3,"bad")', VAL],
    [12, "TAKE(A1:A2,A15)", CALC],
  ],
  blanks: [
    [
      1,
      "EXPAND(A8:A10,4,2,FALSE)",
      [
        [18, false],
        [19, false],
        [0, false],
        [false, false],
      ],
    ],
    [
      6,
      'WRAPROWS(A8:A11,3,"pad")',
      [
        [18, 19, 0],
        [0, "pad", "pad"],
      ],
    ],
    [
      9,
      'WRAPCOLS(A8:A12,2,"pad")',
      [
        [18, 0, 0],
        [19, 0, "pad"],
      ],
    ],
    [12, "TAKE(A8:A10,,1)", [[18], [19], [0]]],
  ],
  limits: [
    [1, "EXPAND(A1:A2,1048577,1)", NUM],
    [3, "EXPAND(A1:A2,2,16385)", NUM],
    [5, "WRAPCOLS(A1:A3,1000000000)", [[11], [12], [13]]],
    [9, "WRAPROWS(A1:A2,1000000000)", [[11, 12]]],
    [11, "WRAPROWS(A1:A2,1/0)", DIV],
    [13, "TAKE(A1:A2,1,0)", CALC],
  ],
};

function put(want, refs, row, result) {
  const grid = Array.isArray(result) ? result : [[result]];
  const last = "BCDEF"[grid[0].length - 1] + (row + grid.length - 1);
  refs.push("B" + row + ":" + last);
  grid.forEach((line, i) => line.forEach((v, j) => (want["BCDEF"[j] + (row + i)] = v)));
}
function sample(entries) {
  const forms = {},
    want = {},
    refs = [];
  for (const [row, source, result] of entries) {
    const key = "B" + row;
    forms[key] = source;
    put(want, refs, row, result);
    forms["G" + row] = "IFERROR(ROWS(" + key + "#),-1)";
    forms["H" + row] = "IFERROR(COLUMNS(" + key + "#),-1)";
    want["G" + row] = Array.isArray(result) ? result.length : -1;
    want["H" + row] = Array.isArray(result) ? result[0].length : -1;
  }
  return { forms, want, refs };
}
function verify(cells, { forms, want, refs }, textError = false) {
  for (const [a, v] of Object.entries(want)) {
    // The literal "#N/A" in an array constant must survive as text.
    if (textError && a === "B2") {
      assert.equal(cells[a].t, "s");
      assert.equal(cells[a].v, v);
      assert.equal(cells[a].f, undefined);
    } else saved(cells, a, v, !!forms[a]);
  }
  assert.deepEqual(
    Object.values(cells)
      .map((c) => c.ref)
      .filter(Boolean)
      .sort(),
    [...refs].sort(),
  );
  for (const [k, f] of Object.entries(forms)) {
    assert.doesNotMatch(cells[k].f, /CWSMATRIX|CWSSPILL/);
    if (k.startsWith("B")) assert.equal(cells[k].f.replaceAll("_xlfn.", ""), f);
  }
}
for (const [name, entries] of Object.entries(fixtures)) {
  test("Excel reshape grid, types, dimensions and reopened file / " + name, async (t) => {
    const data = sample(entries);
    const e = await openEditor(t, () => make(data.forms), "reshape-" + name);
    await e.cycle(data.want, (cells) => verify(cells, data, name === "typed"));
  });
}
const moving = {
  B1: "WRAPROWS(A1:A5,F7,0)",
  B8: "WRAPCOLS(A1:A5,F7,0)",
  G1: "IFERROR(ROWS(B1#),-1)",
  G2: "IFERROR(COLUMNS(B1#),-1)",
  G3: "IFERROR(SUM(B1#),-1)",
  G4: "C2",
  G5: "F2",
  G6: "B4",
  G8: "IFERROR(ROWS(B8#),-1)",
  G9: "IFERROR(COLUMNS(B8#),-1)",
  G10: "IFERROR(SUM(B8#),-1)",
  G11: "C9",
  G12: "B12",
  G13: "F8",
  G14: "IFERROR(SUM(TAKE(B1#,,-1)),-1)",
  G15: "IFERROR(SUM(TAKE(B8#,-1)),-1)",
};
const changes = [
  [
    3,
    [
      [11, 12, 13],
      [14, 15, 0],
    ],
    13,
  ],
  [7, [[11, 12, 13, 14, 15]], 15],
  [1, [[11], [12], [13], [14], [15]], 65],
  [
    2,
    [
      [11, 12],
      [13, 14],
      [15, 0],
    ],
    26,
  ],
  [0, null, -1],
];
function frame([n, rows, total]) {
  const h = rows?.length ?? -1,
    w = rows?.[0].length ?? -1;
  const want = {
    G1: h,
    G2: w,
    G3: n ? 65 : -1,
    G4: n === 3 ? 15 : n === 2 ? 14 : 0,
    G5: 0,
    G6: n === 1 ? 14 : 0,
    G8: w,
    G9: h,
    G10: n ? 65 : -1,
    G11: n === 3 ? 15 : n === 2 ? 14 : 0,
    G12: n === 7 ? 15 : 0,
    G13: n === 1 ? 15 : 0,
    G14: total,
    G15: total,
  };
  const refs = [];
  put(want, refs, 1, rows ?? NUM);
  put(want, refs, 8, rows?.[0].map((_, i) => rows.map((r) => r[i])) ?? NUM);
  return { forms: moving, want, refs };
}
test("WRAP resizes in both directions, clears obsolete owners and recovers after an invalid edit", async (t) => {
  const e = await openEditor(t, () => make(moving, { F7: 3 }), "reshape-resize");
  for (const [i, step] of [...changes, changes[0]].entries()) {
    const data = frame(step);
    if (i) await e.edit("F7", String(step[0]));
    if (step[0] === 0) {
      await e.display(data.want);
      await press(e, "Control+z");
      await e.display(frame(changes[i - 1]).want);
      await press(e, "Control+y");
    }
    await e.cycle(data.want, (cells) => {
      verify(cells, data);
      for (const key of ["F1", "B5", "D2", "B12", "F8", "C9"])
        if (!(key in data.want)) assert.equal(cells[key]?.v, undefined, key);
    });
  }
});
const controls = {
  B1: "SUM(TAKE({1,2,3;4,5,6},,-2))",
  B2: "SUM(DROP({1,2,3;4,5,6},,1))",
  B3: "SUM(EXPAND(A1:A2,,3,99))",
  B4: "SUM(EXPAND({1,2;3,4},3,,0))",
  B5: "SUM(WRAPROWS(A1:A5,3,77))",
  B6: "SUM(WRAPCOLS(A1:A5,3,77))",
  B7: "COLUMNS(WRAPROWS(A1:A3,5,77))",
  B8: "ROWS(WRAPCOLS(A1:A3,5,77))",
  B9: "IFERROR(SUM(WRAPCOLS({1,2;3,4},2)),-1)",
  B10: "IFERROR(SUM(WRAPROWS({1,2;3,4},2)),-1)",
  B11: "SUM(TAKE(WRAPROWS(A1:A5,3,0),,-2))",
  B12: "SUM(DROP(EXPAND({1,2;3,4},,4,0),,1))",
  B13: "INDEX(WRAPROWS(A1:A5,3,0),2,1)",
  B14: "INDEX(WRAPCOLS(A1:A5,3,0),1,2)",
  B15: "SUM(TAKE({1,2,3;4,5,6},1,))",
};
const numbers = [16, 16, 419, 10, 142, 142, 3, 3, -1, -1, 40, 6, 14, 14, 6];
const sums = Object.fromEntries(numbers.map((v, i) => ["B" + (i + 1), v]));
test("Calc independently evaluates native nested reshape functions without cached outputs", async (t) => {
  const e = await openEditor(t, () => make(controls), "reshape-control");
  const runs = [];
  await e.cycle(sums, (cells, { zip }) => {
    verify(cells, { forms: controls, want: sums, refs: [] });
    // Calc pads a vector even when the count exceeds its length. Check
    // Excel's shorter result in CWS above and compare shared rules in Calc.
    const { B7, B8, ...values } = sums;
    runs.push({ zip, values });
  });
  await recalculate(runs);
});

test("Only cells in the actual WRAP extent can block the spill", async (t) => {
  const forms = { B1: "WRAPROWS(A1:A3,F7,0)", G1: "IFERROR(COLUMNS(B1#),-1)", G2: "D1" };
  const e = await openEditor(
    t,
    () => make(forms, { F7: 2, D1: "inside", E1: "outside" }),
    "reshape-occupied",
  );
  const initial = { B1: 11, C1: 12, B2: 13, C2: 0, D1: "inside", E1: "outside", G1: 2, G2: "inside" };
  await e.display(initial);
  await e.edit("F7", "5");
  await e.display({ B1: "#SPILL!", D1: "inside", E1: "outside", G1: -1, G2: "inside" });
  await press(e, "Control+z");
  await e.display(initial);
  await e.sel("D1");
  await press(e, "Delete");
  await e.edit("F7", "5");
  const data = { forms, want: { B1: 11, C1: 12, D1: 13, E1: "outside", G1: 3, G2: 13 }, refs: ["B1:D1"] };
  await e.cycle(data.want, (cells) => {
    verify(cells, data);
    assert.equal(cells.B2?.v, undefined);
  });
});

test("Save audit stops a damaged resize and a clean retry keeps ignored axes", async (t) => {
  const data = sample([
    [
      1,
      "TAKE(EXPAND(A1:A2,,4,99),,2)",
      [
        [11, 99],
        [12, 99],
      ],
    ],
  ]);
  const e = await openEditor(t, () => make(data.forms), "reshape-audit");
  await e.cycle(data.want, (cells) => verify(cells, data));
  const count = e.downloads.length;
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.restoreParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const f = doc.querySelector('c[r="B1"] f[ref="B1:C2"]');
      if (f) {
        f.setAttribute("ref", "B1:B2");
        f.textContent = f.textContent.replace(",,4", ",1,4");
      }
      const follower = doc.querySelector('c[r="C2"] v');
      if (follower) follower.textContent = "777";
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, count);
  const warning = e.prompts.shift();
  for (const part of ["array B1:C2", "formula source", "array value"])
    assert.ok(warning?.includes(part), warning);
  await e.p.evaluate(() => window.restoreParser());
  await e.cycle(data.want, (cells) => verify(cells, data));
});
