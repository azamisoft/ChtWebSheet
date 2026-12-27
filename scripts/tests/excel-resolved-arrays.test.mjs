import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { inspect, openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { sample, verify, verifyRecalculation } from "./helpers/excel-array-results.mjs";

// Each group has ten formula positions and three consumers for every
// result. Explicit and aggregate intersections must stay scalar.
const cases = {
  table: [
    "Orders[Qty]",
    "Orders[Qty]+0",
    "Orders[Qty]*2",
    'Orders[Qty]&"x"',
    "Orders[Qty]=2",
    "Orders",
    "IF(TRUE,Orders[Qty],7)",
    "IFERROR(Orders[Qty],7)",
    "SUM(Orders[Qty])",
    "ROWS(Orders)",
  ],
  end: [
    "A1:OFFSET(A1,2,0)",
    'A1:INDIRECT("A3")',
    "A1:INDEX(A1:A5,3)",
    "A1:(OFFSET(A1,B1-1,0))",
    'A1:(INDIRECT("A"&B1))',
    "A1:OFFSET(A1,B1-1,0)+0",
    'A1:INDIRECT("A"&B1)+0',
    'A1:INDIRECT("A3")*2',
    "SUM(A1:OFFSET(A1,B1-1,0))",
    'SUM(A1:INDIRECT("A"&B1))',
  ],
  axis: [
    "First:Last",
    "First:A3",
    "A1:Last",
    "First:INDEX(A1:A5,B1)",
    'First:INDIRECT("A"&B1)',
    "A1:OFFSET(First,B1-1,0)",
    "SUM(Items)",
    "ROWS(Items)",
    "@Items",
    "Items+Items",
  ],
  cross: [
    "'Other Sales'!A1:A3",
    "'Other Sales'!A1:'Other Sales'!A3",
    "'Other Sales'!A1:INDEX('Other Sales'!A1:A5,B1)",
    "One",
    "One+0",
    "_xlfn.SINGLE(One)",
    "_xlfn.SINGLE(Items)",
    "IF(B1>1,Items,0)",
    "IF(B1>1,Items,0)+1",
    "A1:INDEX(A1:A5,B1)^2",
  ],

  direct: [
    "A1:A3",
    "(A1:A3)",
    "+A1:A3",
    "-A1:A3",
    "A1:A3+0",
    "A1:A3*1",
    "A1:A3%",
    "A1:A3^2",
    'A1:A3&"x"',
    "A1:A3=A2",
  ],
  literals: [
    "{1;2;3}",
    "({1;2;3})",
    "+{1;2;3}",
    "-{1;2;3}",
    "{1;2;3}+0",
    "{1;2;3}*1",
    "{1;2;3}%",
    "{1;2;3}^2",
    '{1;2;3}&"x"',
    "{1;2;3}=2",
  ],
  dynamic: [
    "A1:INDEX(A1:A5,B1)",
    "INDEX(A1:A5,1):INDEX(A1:A5,B1)",
    "A1:OFFSET(A1,B1-1,0)",
    'INDIRECT("A1:A"&B1)',
    "OFFSET(A1,0,0,B1,1)",
    'A1:INDIRECT("A"&B1)',
    'INDIRECT("A1"):A3',
    "OFFSET(A1,0,0):A3",
    "INDEX(A1:A5,1):A3",
    "A1:INDEX(A1:A5,B1)+0",
  ],
  named: [
    "Items",
    "(Items)",
    "+Items",
    "-Items",
    "Items+0",
    "Items*1",
    "Items%",
    "Items^2",
    'Items&"x"',
    "Items=2",
  ],
  let: [
    "LET(x,A1:A3,x)",
    "LET(x,Items,x)",
    "LET(x,A1:A3,x*2)",
    "LET(x,A1:A3,ABS(x))",
    "LET(x,{1;2;3},x)",
    "IF(TRUE,Items,1)",
    "IF(TRUE,A1:A3,1)",
    "IFERROR(A1:A3,0)",
    "A1:A3 A1:A5",
    "(A1:A3 A1:A5)*1",
  ],
  map: [
    "ABS(Items)",
    "ROUND(Items,1)",
    "LEN(Items)",
    "ABS({1;2;3})",
    "ABS(A1:A3)",
    "ABS(A1:INDEX(A1:A5,B1))",
    'ABS(INDIRECT("A1:A3"))',
    "ABS(OFFSET(A1,0,0,3,1))",
    "ABS(INDEX(A1:A3,0))",
    "ABS(Items*1)",
  ],
};
const axis = [..."DEFGHIJKLM"];

const vertical = [1, 2, 3];
const arithmetic = [
  vertical,
  vertical,
  vertical,
  [-1, -2, -3],
  vertical,
  vertical,
  [0.01, 0.02, 0.03],
  [1, 4, 9],
  ["1x", "2x", "3x"],
  [false, true, false],
];
const twice = [2, 4, 6];
const full = Array(10).fill(vertical);
const expected = {
  direct: arithmetic,
  literals: arithmetic,
  named: arithmetic,
  dynamic: full,
  table: [vertical, vertical, twice, arithmetic[8], arithmetic[9], vertical, vertical, vertical, 6, 3],
  end: [...full.slice(0, 7), twice, 6, 6],
  axis: [...full.slice(0, 6), 6, 3, 1, twice],
  cross: [...full.slice(0, 5), 1, 1, vertical, [2, 3, 4], [1, 4, 9]],
  let: [vertical, vertical, twice, ...full.slice(3)],
  map: [vertical, vertical, [1, 1, 1], ...full.slice(3)],
};

function build({ distinct = false } = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (let r = 1; r <= 5; r++) s.getCell("A" + r).value = r;
  s.getCell("B1").value = 3;
  book.definedNames.add("Sales!$A$1:$A$3", "Items");
  const z = book.addWorksheet("Other Sales");
  for (let r = 1; r <= 5; r++) z.getCell("A" + r).value = distinct ? 10 * r : r;
  z.addTable({
    name: "Orders",
    ref: "C1",
    columns: [{ name: "Qty" }],
    rows: vertical.map((v) => [distinct ? 100 * v : v]),
  });
  book.definedNames.add("Sales!$A$1", "First");
  book.definedNames.add("Sales!$A$3", "Last");
  book.definedNames.add("'Other Sales'!$A$1:$A$3", "One");
  return { book, s, z };
}

function write(sheet, forms) {
  for (const [a, formula] of Object.entries(forms)) {
    sheet.getCell(a).value = { formula: formula.replace(/([A-Z]\d+)#/g, "_xlfn.ANCHORARRAY($1)") };
  }
}

function group(forms, results) {
  const source = {},
    values = {};
  for (const [i, f] of forms.entries()) {
    const col = axis[i],
      key = col + 1;
    const result = results[i];
    assert.notEqual(result, undefined);
    source[key] = f;
    values[key] = result;
    const array = Array.isArray(result);
    const numbers = array ? result : [result];
    const sum =
      numbers.find((n) => typeof n === "string" && n.startsWith("#")) ??
      numbers.reduce((s, n) => (typeof n === "number" ? s + n : s), 0);
    source[col + 7] = "SUM(" + key + "#)";
    source[col + 8] = "SUM(" + key + ":" + col + "5)";
    source[col + 9] = "ROWS(" + key + "#)";
    values[col + 7] = array ? sum : "#REF!";
    values[col + 8] = sum;
    values[col + 9] = array ? numbers.length : "#REF!";
  }
  const input = { ...source };
  for (const a of Object.keys(source)) {
    if (source[a] === "Orders") source[a] = "Orders[#Data]";
    if (source[a] === "@Items") source[a] = "SINGLE(Items)";
    source[a] = source[a].replace("_xlfn.", "").replace("(Orders)", "(Orders[#Data])");
  }
  return { ...sample(source, values), input };
}

async function fixture(data, options = {}) {
  const { book, s } = build(options);
  write(s, data.input);
  options.setup?.(s);
  return book.xlsx.writeBuffer();
}

for (const [key, forms] of Object.entries(cases)) {
  test("Resolved references / " + key, async (t) => {
    const data = group(forms, expected[key]);
    const e = await openEditor(t, () => fixture(data), "resolved-" + key);
    // Keep the unmarked input to cover older XLSX writers. Compare both
    // the exact saved formula and its original spill extent after export.
    const parameters = key === "let" ? {
      D1: "LET(_xlpm.x,A1:A3,_xlpm.x)",
      E1: "LET(_xlpm.x,Items,_xlpm.x)",
      F1: "LET(_xlpm.x,A1:A3,_xlpm.x*2)",
      G1: "LET(_xlpm.x,A1:A3,ABS(_xlpm.x))",
      H1: "LET(_xlpm.x,{1;2;3},_xlpm.x)",
    } : {};
    await e.cycle(data.want, (cells) => {
      for (const [addr, body] of Object.entries(parameters)) assert.equal(cells[addr].f, "_xlfn." + body);
      verify(cells, { ...data, forms: { ...data.forms, ...parameters } });
    });
  });
}

const changing = [
  "A1:OFFSET(A1,B1-1,0)",
  'A1:INDIRECT("A"&B1)',
  "A1:INDEX(A1:A5,B1)",
  "INDEX(A1:A5,1):INDEX(A1:A5,B1)",
  'A1:INDIRECT("A"&B1)+0',
  "A1:OFFSET(A1,B1-1,0)*1",
  "A1:INDEX(A1:A5,B1)+0",
  'First:INDIRECT("A"&B1)',
  "A1:OFFSET(First,B1-1,0)",
  "(A1:INDEX(A1:A5,B1))",
];

test("Computed endpoints retain their range identity at one position and retire old followers", async (t) => {
  const data = (n) =>
    group(
      changing,
      axis.map(() => Array.from({ length: n }, (_, i) => i + 1)),
    );
  const e = await openEditor(t, () => fixture(data(3)), "endpoint-resize");
  for (const [i, n] of [3, 1, 5, 2, 1, 3].entries()) {
    if (i) await e.edit("B1", String(n));
    if (i === 1) {
      await press(e, "Control+z");
      await e.display(data(3).want);
      await press(e, "Control+y");
    }
    const now = data(n),
      display = { ...now.want };
    for (const col of axis) for (let r = n + 1; r <= 5; r++) display[col + r] = undefined;
    await e.cycle(display, (cells) => {
      verify(cells, now);
      for (const [k, v] of Object.entries(display))
        if (v === undefined) assert.equal(cells[k]?.v, undefined, k);
    });
  }
});

const different = [
  "Items",
  "One",
  "Orders[Qty]",
  "Items+One",
  "Items+Orders[Qty]",
  "One+Orders[Qty]",
  "SUM(Items)",
  "SUM(One)",
  "SUM(Orders[Qty])",
  "Items&One",
];
const tableValues = [100, 200, 300],
  foreign = [10, 20, 30];

test("Same workbook, cross-sheet name and table have distinct sources through an edit and two reopens", async (t) => {
  const data = (b) =>
    group(different, [
      [1, b, 3],
      foreign,
      tableValues,
      [11, b + 20, 33],
      [101, b + 200, 303],
      [110, 220, 330],
      b + 4,
      60,
      600,
      ["110", b + "20", "330"],
    ]);
  const e = await openEditor(t, () => fixture(data(2), { distinct: true }), "different-sources");
  for (const b of [2, 7]) {
    if (b === 7) await e.edit("A2", "7");
    const now = data(b);
    await e.cycle(now.want, (cells) => verify(cells, now));
  }
});

const boundaries = [
  "Items",
  "(One)",
  "Orders[Qty]",
  "Items+0",
  "Orders[Qty]+0",
  "One+0",
  "First:Last",
  'A1:INDIRECT("A"&B1)',
  "A1:OFFSET(A1,B1-1,0)",
  "Orders",
];
test("A typed source error propagates to its row and reductions without losing spill dimensions", async (t) => {
  const err = [1, "#N/A", 3];
  const data = group(boundaries, [
    err,
    foreign,
    tableValues,
    err,
    tableValues,
    foreign,
    err,
    err,
    err,
    tableValues,
  ]);
  const e = await openEditor(
    t,
    () =>
      fixture(data, {
        distinct: true,
        setup: (s) => {
          s.getCell("A2").value = { error: "#N/A" };
        },
      }),
    "named-source-error",
  );
  await e.cycle(data.want, (cells) => verify(cells, data));
  await e.edit("A2", "2");
  const fixed = group(boundaries, [
    vertical,
    foreign,
    tableValues,
    vertical,
    tableValues,
    foreign,
    vertical,
    vertical,
    vertical,
    tableValues,
  ]);
  await e.cycle(fixed.want, (cells) => verify(cells, fixed));
});

test("Blocked resolved ranges cannot leak values through fallback display or save", async (t) => {
  const data = group(boundaries, full);
  const e = await openEditor(
    t,
    () =>
      fixture(data, {
        setup: (s) => {
          for (const col of axis) s.getCell(col + "3").value = 77;
        },
      }),
    "named-obstruction",
  );
  const blocked = {};
  for (const col of axis) {
    for (const [r, v] of [
      [1, "#SPILL!"],
      [2, undefined],
      [3, 77],
      [7, "#REF!"],
      [8, "#SPILL!"],
      [9, "#REF!"],
    ])
      blocked[col + r] = v;
  }
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!D1/);
  const bytes = await e.save();
  assert.match(e.prompts.shift(), /Sales!D1/);
  const { cells } = await inspect(bytes);
  for (const col of axis) {
    const key = col + "1";
    assert.equal(cells[key].ref, key + ":" + key);
    assert.equal(cells[key].v, undefined);
    assert.equal(cells[key].f, data.forms[key]);
    assert.equal(cells[col + 2]?.v, undefined);
    saved(cells, col + 3, 77, false);
  }
  await e.open("reopen-blocked.xlsx", bytes);
  await e.tick();
  await e.display(blocked);
  await e.selectRange("D3", "M3");
  await press(e, "Delete");
  await e.display(data.want);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Horizontal names retain their orientation beside an ordinary scalar", async (t) => {
  const { book, s, z } = build();
  [3, 1, 2].forEach((v, i) => {
    z.getCell("EFG"[i] + 1).value = v;
  });
  book.definedNames.add("'Other Sales'!$E$1:$G$1", "Prices");
  const forms = {
    D1: "Prices",
    G1: "Prices*2",
    J1: "SUM(Prices)",
    D7: "COLUMNS(D1#)",
    G7: "SUM(G1#)",
    J7: "ISREF(J1#)",
  };
  write(s, forms);
  const data = sample(forms, { D1: [[3, 1, 2]], G1: [[6, 2, 4]], J1: 6, D7: 3, G7: 12, J7: false });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "named-row");
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Independent calculation from names and computed endpoints without cached cells", async (t) => {
  const { book, s } = build({ distinct: true });
  const forms = {
    D1: "Items",
    E1: "Items*2",
    F1: "One",
    G1: "Items+One",
    H1: "A1:OFFSET(A1,B1-1,0)",
    I1: 'A1:INDIRECT("A"&B1)',
    J1: "A1:INDEX(A1:A5,B1)",
    K1: "Orders[Qty]",
    L1: "SUM(D1:K3)",
  };
  write(s, forms);
  const data = sample(forms, {
    D1: vertical,
    E1: twice,
    F1: foreign,
    G1: [11, 22, 33],
    H1: vertical,
    I1: vertical,
    J1: vertical,
    K1: tableValues,
    L1: 762,
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "fresh-resolved");
  await e.cycle(data.want, async (cells, current) => {
    verify(cells, data);
    await verifyRecalculation(current, data);
  });
});
