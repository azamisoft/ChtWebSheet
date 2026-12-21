import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const mixed = ["2", 10, false, "10", 2, true, null, "A2", "a10", 0];
const pairs = [
  [2, 10],
  [1, 9],
  [2, 20],
  [1, 8],
  [2, 20],
];
const inputs = {
  badkeys: pairs,
  combo: pairs,
  control: pairs,
  motion: [
    [12, 1],
    [2, 0],
    [31, 1],
    [18, 0],
    [4, 1],
  ],
  mixed: mixed.map((v, i) => [v, i + 1]),
  keys: pairs,
  orders: pairs,
  horizontal: pairs,
  badsort: pairs,
  masks: [
    [1, true],
    [2, "oops"],
    [3, false],
    [4, null],
    [5, true],
  ],
  kinds: [["ABC"], ["abc"], [true], [1], ["1"], ["001"], [false], [0], ["abc"]],
};
const cases = {
  badkeys: {
    C1: "SORTBY(A1:B5,{1,2,3,4,5})",
    C7: "SORTBY(A1:B5,{2;1})",
    C9: "SORT(A1:B5,{1,2},{1,1,-1})",
    C15: "SORT(A1:B5,NA())",
    F1: "SORT(A1:B5,{1,3},{1,-1})",
    F7: "SORTBY(A1:B5,A1:A5,1,B1:B5,0)",
    F9: "SORT(A1:B5,{1,2},{1,0})",
    F15: "SORTBY(A1:B5,A1:A5,1/0)",
  },
  combo: {
    C1: "SORT(UNIQUE(FILTER(A1:B5,B1:B5>8)),{1,2},{1,-1})",
    F1: "SORTBY(FILTER(A1:B5,B1:B5>8),FILTER(B1:B5,B1:B5>8),-1)",
    C7: "FILTER(A1:B5,{0,1},NA())",
    D7: "FILTER(A1:A5,{0;0;0;0;0},SORT(B1:B5,,-1))",
    E7: "FILTER(A1:A5,VSTACK(0,0,1/0,0,0),99)",
    F7: 'IFERROR(SUM(FILTER(A1:A5,{0;0;"x";0;1},99)),-1)',
    G7: "UNIQUE(FILTER(A1:A5,B1:B5>8),,TRUE)",
    H7: "FILTER(A1:A5,B1:B5>19,NA())",
    C14: "SUM(D7#)",
    D14: "SUM(C7#)",
    E14: "ROWS(C1#)",
    F14: "SUM(G1:G4)",
    G14: "COUNT(G7#)",
  },
  control: {
    C1: "INDEX(SORT(A1:B5,,-1),1,2)",
    C2: "INDEX(SORT(A1:B5,2,,FALSE),1,2)",
    C3: "INDEX(SORT(A1:B5,{1,2},{1,-1}),3,2)",
    C4: "INDEX(SORTBY(A1:B5,A1:A5,1,B1:B5,-1),3,2)",
    C5: "INDEX(SORTBY(A1:B5,A1:A5,,B1:B5,-1),3,2)",
    C6: "SUM(FILTER(B1:B5,A1:A5=2))",
    C7: "SUM(UNIQUE(B1:B5))",
    C8: "SUM(UNIQUE(B1:B5,FALSE,TRUE))",
    C9: "SUM(UNIQUE(FILTER(B1:B5,A1:A5=2)))",
    C10: "SUM(FILTER(A1:A5,B1:B5>100,42))",
    C11: "SUM(SORT(B1:B5))",
    C12: "IFERROR(SUM(SORTBY(A1:A5,B1:B2)),55)",
    C13: "ROWS(UNIQUE(A1:B5))",
    C14: "SUM(FILTER(B1:B5,B1:B5>9))",
    C15: "INDEX(SORT(B1:B5,1,-1),1)",
  },
  mixed: {
    C1: "SORT(A1:B10,1,1)",
    E1: "SORT(A1:B10,1,-1)",
    G1: "SORTBY(B1:B10,A1:A10,1)",
    H1: "SORTBY(B1:B10,A1:A10,-1)",
    C12: "SUM(D1:D10)",
    D12: "SUM(F1:F10)",
    E12: "INDEX(C1#,1,2)",
    F12: "INDEX(E1#,1,2)",
  },
  keys: {
    C1: "SORT(A1:B5,,-1)",
    E1: "SORT(A1:B5,2,,FALSE)",
    G1: "SORT(A1:B5,,)",
    C8: "SORTBY(A1:B5,A1:A5,1,B1:B5,-1)",
    E8: "SORTBY(A1:B5,A1:A5,,B1:B5,-1)",
    G8: "SORTBY(A1:B5,A1:A5,1,B1:B5)",
  },
  orders: {
    C1: "SORT(A1:B5,{1,2},{1,-1})",
    E1: "SORT(A1:B5,{2,1})",
    G1: "SORT(A1:B5,{1,2},-1)",
    C8: "SORT(A1:B5,{1,2},{-1,1})",
    E8: "SORT(A1:B5,{1,2;2,1},-1)",
    G8: "SORT(A1:B5,2,0)",
  },
  horizontal: {
    C1: "SORT(TRANSPOSE(A1:B5),1,-1,TRUE)",
    C4: "SORTBY(TRANSPOSE(A1:B5),TRANSPOSE(A1:A5),1,TRANSPOSE(B1:B5),-1)",
    C7: "SORT(TRANSPOSE(A1:B5),{1,2},{1,-1},TRUE)",
    C10: "SORT(TRANSPOSE(A1:B5),,1,TRUE)",
    C13: "SORTBY({1,2,3},{3,1,2})",
  },
  badsort: {
    C1: "SORTBY(A1:B5,A1:A4)",
    D1: "SORTBY(A1:B5,A1:B5)",
    E1: "SORTBY(A1:B5,A1:A5,0)",
    F1: "SORT(A1:B5,0)",
    G1: "SORT(A1:B5,3)",
    C4: "SORTBY(A1:B5,A1:A5,1,B1:B4,1)",
    C6: "SORTBY(A1:B5,A1:A5,1,{2,1},1)",
    C8: "SORTBY(A1:B5,A1:A5,NA())",
  },
  masks: {
    C1: 'FILTER(A1:A5,B1:B5,"none")',
    D1: 'FILTER(A1:A3,{1;"bad";0},99)',
    E1: 'FILTER(A1:A3,{0;"bad";0},99)',
    F1: "FILTER(A1:A3,{0;-2;1},99)",
    G1: 'FILTER(A1:A3,{"TRUE";"FALSE";"TRUE"},99)',
    H1: 'FILTER(A1:A3,{"1";"0";"1"},99)',
    C7: "FILTER(A1:A3,{1;0},99)",
    D7: "FILTER(A1:A3,VSTACK(1,NA(),0),99)",
    E7: "FILTER(A1:A3,{0;0;0},{33,44})",
    G7: "FILTER(A1:A3,{1;0;0},1/0)",
    C10: 'FILTER({1,2;3,4},{1,"oops"},8)',
    F10: 'FILTER(A1:A3,{1;"";1},8)',
    G10: "FILTER(NA(),FALSE,55)",
    C14: "IFERROR(ROWS(C1#),-1)",
    E14: "IFERROR(SUM(C1#),-1)",
  },
  kinds: {
    C1: "UNIQUE(A1:A9)",
    D1: "UNIQUE(A1:A9,,TRUE)",
    E1: "SORT(UNIQUE(A1:A9))",
    F1: "SORT(UNIQUE(A1:A9),,-1)",
    G1: "UNIQUE(A1:A9,FALSE,TRUE)",
    H1: "UNIQUE(A1:A9,,FALSE)",
    C12: "ROWS(C1#)",
    D12: "ROWS(D1#)",
    E12: "ROWS(E1#)",
  },
  errors: {
    C1: 'SORT(VSTACK(3,NA(),1,1/0,2,FALSE,"2","10"))',
    D1: 'SORT(VSTACK(3,NA(),1,1/0,2,FALSE,"2","10"),1,-1)',
    E1: 'SORTBY(SEQUENCE(8),VSTACK(3,NA(),1,1/0,2,FALSE,"2","10"))',
    F1: 'UNIQUE(VSTACK(NA(),1/0,NA(),VALUE("x"),TAKE({1;2},0)))',
    G1: 'UNIQUE(VSTACK(NA(),1/0,NA(),VALUE("x"),TAKE({1;2},0)),,TRUE)',
    H1: 'UNIQUE(VSTACK(NA(),"#N/A",NA(),1))',
    C11: "IFERROR(ROWS(F1#),-1)",
    E11: "IFERROR(ROWS(G1#),-1)",
    G11: "IFERROR(ROWS(H1#),-1)",
  },
  collision: {
    C1: 'UNIQUE(VSTACK(HSTACK("a"&CHAR(1)&"string:b","c"),HSTACK("a","b"&CHAR(1)&"string:c")))',
    F1: "ROWS(C1#)",
    C5: "UNIQUE({1,2,1,2;3,4,3,5},TRUE,TRUE)",
    G5: "COLUMNS(C5#)",
    C9: "UNIQUE({1,2,1,2;3,4,3,4},TRUE,TRUE)",
    E9: "IFERROR(COLUMNS(C9#),-1)",
  },
};
async function make(forms, extra = {}, name = "") {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (const row of inputs[name] || []) s.addRow(row);
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f
        .replace(/\b(SORT|FILTER)\(/g, "_xlfn._xlws.$1(")
        .replace(/\b(SORTBY|UNIQUE|SEQUENCE|TAKE|HSTACK|VSTACK|LET)\(/g, "_xlfn.$1(")
        .replace(/([A-H]\d+)#/g, "_xlfn.ANCHORARRAY($1)"),
    };
  return book.xlsx.writeBuffer();
}
const moving = {
  C1: "SORT(FILTER(A1:A5,B1:B5),,F1)",
  D1: "UNIQUE(FILTER(A1:A5,B1:B5))",
  E1: "SORTBY(SEQUENCE(5),A1:A5,-1)",
  G1: "IFERROR(ROWS(C1#),-1)",
  G2: "IFERROR(ROWS(D1#),-1)",
  G3: "IFERROR(SUM(C1#),-1)",
  G4: "IFERROR(SUM(D1#),-1)",
  G5: "C3",
  G6: "D3",
  G7: "C4",
  G8: "D4",
  G9: "IFERROR(INDEX(C1#,1),-1)",
};
const edits = [
  ["initial"],
  ["add", "B2", "1"],
  ["repeat", "A5", "12"],
  ["reverse", "F1", "-1"],
  ["reject", "B2", "oops"],
  ["recover", "B2", "0"],
  ["shrink", "B5", "0"],
  ["edit", "A1", "1"],
];

const VAL = "#VALUE!",
  DIV = "#DIV/0!",
  NA = "#N/A",
  CALC = "#CALC!";
const rowOrder = (ids) => ids.map((i) => pairs[i - 1]);
const horizontal = (ids) => [ids.map((i) => pairs[i - 1][0]), ids.map((i) => pairs[i - 1][1])];
const asc = [10, 5, 2, 4, 1, 9, 8, 3, 6, 7],
  desc = [6, 3, 8, 9, 1, 4, 2, 5, 10, 7];
const mixedTable = (ids) => ids.map((i) => [mixed[i - 1] ?? 0, i]);
const distinct = ["ABC", true, 1, "1", "001", false, 0];
const once = distinct.slice(1);
const priority = [2, 4, 3, 5, 1];
const keyed = rowOrder(priority);
const numbers = [10, 8, 20, 20, 20, 50, 47, 27, 30, 42, 67, 55, 4, 50, 20];
const values = Object.fromEntries(numbers.map((v, i) => ["C" + (i + 1), v]));

// One-dimensional lists below are vertical. Use explicit inner rows
// for horizontal results, and scalars only for downstream checks.
const expected = {
  mixed: { C1: mixedTable(asc), E1: mixedTable(desc), G1: asc, H1: desc, C12: 55, D12: 55, E12: 10, F12: 6 },
  keys: {
    C1: rowOrder([1, 3, 5, 2, 4]),
    E1: rowOrder([4, 2, 1, 3, 5]),
    G1: rowOrder([2, 4, 1, 3, 5]),
    C8: keyed,
    E8: keyed,
    G8: rowOrder([4, 2, 1, 3, 5]),
  },
  orders: {
    C1: keyed,
    E1: rowOrder([4, 2, 1, 3, 5]),
    G1: rowOrder([3, 5, 1, 2, 4]),
    C8: rowOrder([1, 3, 5, 4, 2]),
    E8: [VAL],
    G8: [VAL],
  },
  horizontal: {
    C1: horizontal([1, 3, 5, 2, 4]),
    C4: horizontal(priority),
    C7: horizontal(priority),
    C10: horizontal([2, 4, 1, 3, 5]),
    C13: [[2, 3, 1]],
  },
  badsort: { C1: [VAL], D1: [VAL], E1: [VAL], F1: [VAL], G1: [VAL], C4: [VAL], C6: [VAL], C8: [NA] },
  badkeys: { C1: [VAL], C7: [VAL], C9: [VAL], C15: [NA], F1: [VAL], F7: [VAL], F9: [VAL], F15: [DIV] },
  masks: {
    C1: [VAL],
    D1: [VAL],
    E1: [VAL],
    F1: [2, 3],
    G1: [VAL],
    H1: [VAL],
    C7: [VAL],
    D7: [NA],
    E7: [[33, 44]],
    G7: [1],
    C10: [VAL],
    F10: [VAL],
    G10: [NA],
    C14: -1,
    E14: -1,
  },
  kinds: {
    C1: distinct,
    D1: once,
    E1: [0, 1, "001", "1", "ABC", false, true],
    F1: [true, false, "ABC", "1", "001", 1, 0],
    G1: once,
    H1: distinct,
    C12: 7,
    D12: 6,
    E12: 7,
  },
  errors: {
    C1: [1, 2, 3, "10", "2", false, NA, DIV],
    D1: [NA, DIV, false, "2", "10", 3, 2, 1],
    E1: [3, 5, 1, 8, 7, 6, 2, 4],
    F1: [NA, DIV, VAL, CALC],
    G1: [DIV, VAL, CALC],
    H1: [NA, "#N/A", 1],
    C11: 4,
    E11: 3,
    G11: 3,
  },
  collision: {
    C1: [
      ["a\u0001string:b", "c"],
      ["a", "b\u0001string:c"],
    ],
    F1: 2,
    C5: [
      [2, 2],
      [4, 5],
    ],
    G5: 2,
    C9: [CALC],
    E9: -1,
  },
  combo: {
    C1: rowOrder([2, 3, 1]),
    F1: rowOrder([3, 5, 1, 2]),
    C7: [10, 9, 20, 8, 20],
    D7: [20, 20, 10, 9, 8],
    E7: [DIV],
    F7: -1,
    G7: [1],
    H7: [2, 2],
    C14: 67,
    D14: 67,
    E14: 3,
    F14: 59,
    G14: 1,
  },
  control: values,
};

function sample(formulas, results) {
  const want = {},
    refs = [];
  for (const [address, value] of Object.entries(results)) {
    assert.ok(formulas[address], address);
    if (!Array.isArray(value)) {
      want[address] = value;
      continue;
    }
    const grid = Array.isArray(value[0]) ? value : value.map((v) => [v]);
    const pos = (i, j) => String.fromCharCode(address.charCodeAt(0) + j) + (Number(address.slice(1)) + i);
    refs.push(address + ":" + pos(grid.length - 1, grid[0].length - 1));
    grid.forEach((row, i) =>
      row.forEach((v, j) => {
        assert.ok(!(pos(i, j) in want));
        want[pos(i, j)] = v;
      }),
    );
  }
  for (const key in formulas) assert.ok(key in want, key);
  return { forms: formulas, want, refs };
}
function verify(cells, { forms, want, refs }, name) {
  for (const [key, v] of Object.entries(want)) {
    const formula = Object.hasOwn(forms, key);
    // "#N/A" as text, and CHAR(1) as escaped XLSX text, must stay distinct.
    if (name === "errors" && key === "H2") {
      assert.equal(cells[key].t, "s");
      assert.equal(cells[key].v, "#N/A");
    } else saved(cells, key, typeof v === "string" ? v.replaceAll("\u0001", "_x0001_") : v, formula);
    if (formula) {
      assert.doesNotMatch(cells[key].f, /CWSMATRIX|CWSSPILL|CWSINDEX/);
      const source = cells[key].f
        .replaceAll("_xlfn.", "")
        .replaceAll("_xlws.", "")
        .replace(/ANCHORARRAY\(([A-Z]\d+)\)/g, "$1#");
      assert.equal(source, forms[key], key);
    }
  }
  assert.deepEqual(
    Object.values(cells)
      .map((c) => c.ref)
      .filter(Boolean)
      .sort(),
    [...refs].sort(),
  );
}
for (const [name, formulas] of Object.entries(cases)) {
  test("Excel typed record arrays / " + name, async (t) => {
    const e = await openEditor(t, () => make(formulas, {}, name), "array-" + name);
    const data = sample(formulas, expected[name]);
    const runs = [];
    await e.cycle(data.want, (cells, { zip }) => {
      verify(cells, data, name);
      if (name === "control") runs.push({ zip, values });
    });
    if (runs.length) await recalculate(runs);
  });
}
const normal = [3, 4, 1, 5, 2];
const frames = {
  initial: [[4, 12, 31], [12, 31, 4], normal],
  add: [[2, 4, 12, 31], [12, 2, 31, 4], normal],
  repeat: [[2, 12, 12, 31], [12, 2, 31], normal],
  reverse: [[31, 12, 12, 2], [12, 2, 31], normal],
  reject: [[VAL], [VAL], normal],
  recover: [[31, 12, 12], [12, 31], normal],
  shrink: [[31, 12], [12, 31], normal],
  edit: [
    [31, 1],
    [1, 31],
    [3, 4, 5, 2, 1],
  ],
};
function change(name) {
  const [sorted, unique, ids] = frames[name];
  const total = (xs) => xs.reduce((a, b) => a + b, 0);
  const bad = name === "reject";
  return sample(moving, {
    C1: sorted,
    D1: unique,
    E1: ids,
    G1: bad ? -1 : sorted.length,
    G2: bad ? -1 : unique.length,
    G3: bad ? -1 : total(sorted),
    G4: bad ? -1 : total(unique),
    G5: sorted[2] ?? 0,
    G6: unique[2] ?? 0,
    G7: sorted[3] ?? 0,
    G8: unique[3] ?? 0,
    G9: bad ? -1 : sorted[0],
  });
}
test("Filter errors invalidate both sorted and distinct lists and recover after reopening", async (t) => {
  const e = await openEditor(t, () => make(moving, { F1: 1 }, "motion"), "array-edits");
  for (const [name, addr, v] of edits) {
    if (addr) await e.edit(addr, v);
    const data = change(name);
    if (name === "reject") {
      await e.display(data.want);
      await press(e, "Control+z");
      await e.display(change("reverse").want);
      await press(e, "Control+y");
    }
    await e.cycle(data.want, (cells) => {
      verify(cells, data, name);
      for (const k of ["C2", "C3", "C4", "C5", "D2", "D3", "D4", "D5"])
        if (!(k in data.want)) assert.equal(cells[k]?.v, undefined, k);
    });
  }
});

test("Editing the secondary sort direction updates the same spill and lookup", async (t) => {
  const formulas = {
    C1: "SORT(A1:B5,E7:F7,E8:F8)",
    G1: "INDEX(C1#,3,2)",
    G2: "SORTBY(A1:B5,NA())",
    G3: "SORTBY(1/0,A1:A5)",
  };
  const e = await openEditor(t, () => make(formulas, { E7: 1, F7: 2, E8: 1, F8: -1 }, "keys"), "record-keys");
  const view = (rows, third) => sample(formulas, { C1: rows, G1: third, G2: [NA], G3: [DIV] });
  const start = view(keyed, 20),
    end = view(rowOrder([4, 2, 1, 3, 5]), 10);
  await e.cycle(start.want, (cells) => verify(cells, start));
  await e.edit("F8", "1");
  await e.cycle(end.want, (cells) => verify(cells, end));
  await e.edit("F8", "0");
  // The bad direction is a value error. C1# has no extent to reference.
  await e.display({ C1: VAL, G1: "#REF!" });
  await press(e, "Control+z");
  await e.display(end.want);
});

test("An expanded filter preserves adjacent data and recovers after removing the blocker", async (t) => {
  const formulas = { C1: "FILTER(A1:B5,A1:A5=G7)", H1: "IFERROR(ROWS(C1#),-1)" };
  const e = await openEditor(t, () => make(formulas, { G7: 1, D3: "keep" }, "keys"), "record-occupied");
  await e.display({ C1: 1, D1: 9, D2: 8, H1: 2, D3: "keep" });
  await e.edit("G7", "2");
  await e.display({ C1: "#SPILL!", H1: -1, D3: "keep" });
  await e.sel("D3");
  await press(e, "Delete");
  const data = sample(formulas, { C1: rowOrder([1, 3, 5]), H1: 3 });
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("A changed sort instruction and an incorrect follower value both stop export", async (t) => {
  const data = sample({ C1: cases.orders.C1 }, { C1: keyed });
  const e = await openEditor(t, () => make(data.forms, {}, "orders"), "record-damage");
  await e.cycle(data.want, (cells) => verify(cells, data));
  const before = e.downloads.length;
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="C1"] f[ref="C1:D5"]');
      if (fn) fn.textContent = fn.textContent.replace("{1,-1}", "{1,1}");
      const v = doc.querySelector('c[r="D3"] v');
      if (v) v.textContent = "999";
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, before);
  const warning = e.prompts.shift();
  for (const part of ["formula source", "array value"]) assert.ok(warning?.includes(part), warning);
  await e.p.evaluate(() => window.resetParser());
  await e.cycle(data.want, (cells) => verify(cells, data));
});
