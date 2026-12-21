import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { column, doc, openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const rows = 1048576,
  cols = 16384,
  ref = "#REF!";
const names = [
  "'Q 1'",
  "'q 1'",
  "'Cost$USD'",
  "'CostUSD'",
  "'O''Brien'",
  "'At!Home'",
  "'Gone'",
  "'[1]Sales'",
  "'[1]Q 1'",
  "'sALes'",
  "'costusd'",
  "'cost$usd'",
  "'o''brien'",
  "'at!home'",
];
const fees = [2100, 2100, 105, 147, 231, 420, ref, ref, ref, 210, 147, 105, 231, 420];
const indirect = text => 'INDIRECT("' + text + '")';
const address = f => 'CELL("address",' + f + ")";
const use = (fn, list) => list.map(f => fn + "(" + f + ")");
const expressions = list => [
  ...use("ROWS", list),
  ...use("COLUMNS", list),
  ...use("ISREF", list),
  ...list.map(address),
];

function fixture(remote) {
  const book = new Excel.Workbook();
  for (const [name, step] of Object.entries({
    Sales: 10,
    ...(remote ? { "Q 1": 100, Cost$USD: 5, CostUSD: 7, "O'Brien": 11, "At!Home": 20 } : {}),
  })) {
    const sheet = book.addWorksheet(name);
    const data = {
      A1: 3,
      A2: 2,
      A3: 2,
      A4: 1,
      A5: 2,
      A6: 3,
      A7: 4,
      A8: 5,
      B3: 7,
      C3: 8,
      D3: 9,
      D4: 11,
      D5: 13,
      D6: 15,
      D7: 17,
      D8: 19,
      A10: 2,
      A11: 3,
      A12: 4,
      A13: 5,
      A14: 6,
      B4: { formula: `SEQUENCE(A1,A2,${step},${step})` },
      B10: { formula: "SEQUENCE(A1,1,1,1)" },
      C10: { formula: "SEQUENCE(A1,1,10,10)" },
    };
    if (!remote)
      Object.assign(data, {
        A9: "B:B",
        A15: "30:30",
        A16: "B4",
        A17: "B4#",
        A18: "C2:C2",
        A19: "R30:R30",
        A20: "R4C2",
        A21: "B4:C4",
        A22: "R4C2#",
      });
    for (const [k, v] of Object.entries(data)) sheet.getCell(k).value = v;
  }
  return book;
}

async function exercise(t, book, title, formulas, states, supported) {
  const sheet = book.worksheets[0];
  const keys = formulas.map((formula, i) => {
    const key = "EFGHIJ"[Math.floor(i / 14)] + ((i % 14) + 1);
    sheet.getCell(key).value = { formula };
    return key;
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), title);
  const checks = [];
  for (const [edits, want] of states) {
    for (const [key, value] of edits) await e.edit(key, value);
    if (edits.length) await e.jump("A1");
    assert.equal(keys.length, Object.keys(want).length);
    await e.cycle(want, async (cells, { zip }) => {
      for (const [i, k] of keys.entries()) {
        saved(cells, k, want[k]);
        assert.equal(cells[k].f.replace(/_xlfn\.ANCHORARRAY\(([^)]+)\)/g, "$1#"), formulas[i], k);
      }
      // Remove the fixture's formula-less followers as well as all formula
      // caches. Calc receives unmodified formulas. It lacks Excel's # syntax.
      for (const part of zip.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
        const xml = doc(await part.async("text"));
        for (const k of ["B5", "B6", "C4", "C5", "C6", "B11", "B12", "C11", "C12"])
          xml.querySelector('c[r="' + k + '"] v')?.remove();
        zip.file(part.name, xml.documentElement.outerHTML);
      }
      const values = Object.fromEntries(keys.filter(supported).map(k => [k, want[k]]));
      checks.push({ zip, values });
    });
  }
  await recalculate(checks);
}

test("INDIRECT / A1 and R1C1 full axes keep Excel dimensions after growth, retargeting and reopen", async t => {
  const list = [
    "INDIRECT(A9)",
    "INDIRECT(A15)",
    "INDIRECT(A18,FALSE)",
    "INDIRECT(A19,FALSE)",
    "INDIRECT(A20,FALSE)",
    "INDIRECT(A16)",
    "INDIRECT(A17)",
    "INDIRECT(A22,FALSE)",
    "INDIRECT(A21)",
    'INDIRECT("B:B")',
    'INDIRECT("30:30")',
    'INDIRECT("C2:C2",FALSE)',
    'INDIRECT("R30:R30",FALSE)',
    'INDIRECT("R4C2#",FALSE)',
  ];
  const formulas = [...expressions(list), ...use("COUNTBLANK", list), ...use("SUM", list)];
  function stage(edits, b, n, c = false, small = false) {
    const h = small ? 1 : 3,
      base = small ? 18 : 103,
      total = small ? 30 : 210;
    const bCount = 1 + 2 * h + (b ? 1 : 0),
      rowCount = Number(!!b) + Number(!!n);
    const target = c ? "$C$1" : "$B$1",
      count = c ? 1 + 2 * h : bCount;
    const sum = c ? (small ? 38 : 188) : base + b;
    return [
      edits,
      {
        ...column("E", [rows, 1, rows, 1, 1, 1, h, h, 1, rows, 1, rows, 1, h]),
        ...column("F", [1, cols, 1, cols, 1, 1, 2, 2, 2, 1, cols, 1, cols, 2]),
        ...column("G", Array(14).fill(true)),
        ...column("H", [
          target,
          "$A$30",
          target,
          "$A$30",
          ...Array(5).fill("$B$4"),
          "$B$1",
          "$A$30",
          "$B$1",
          "$A$30",
          "$B$4",
        ]),
        ...column("I", [
          rows - count,
          cols - rowCount,
          rows - count,
          cols - rowCount,
          0,
          0,
          0,
          0,
          0,
          rows - bCount,
          cols - rowCount,
          rows - bCount,
          cols - rowCount,
          0,
        ]),
        ...column("J", [
          sum,
          b + n,
          sum,
          b + n,
          10,
          10,
          total,
          total,
          30,
          base + b,
          b + n,
          base + b,
          b + n,
          total,
        ]),
      },
    ];
  }
  await exercise(
    t,
    fixture(false),
    "indirect-axes",
    formulas,
    [
      stage([], 0, 0),
      stage([["B30", "51"]], 51, 0),
      stage([["N30", "17"]], 51, 17),
      stage(
        [
          ["A9", "C:C"],
          ["A18", "C3:C3"],
        ],
        51,
        17,
        true,
      ),
      stage([["A1", "1"]], 51, 17, true, true),
    ],
    k => ![7, 8, 14].includes(+k.slice(1)),
  );
});

test("INDIRECT / sheet identity is insensitive to case and preserves embedded punctuation", async t => {
  const refs = [
    "B4",
    "B4#",
    "$B$4#",
    "C10#",
    "B4#:#REF!",
    "B4:C5:??",
    "B4:B4:missing#",
    "B4:B5#",
    "B4##",
    "=B4#",
    "B5#",
    "A1#",
    "C3#",
    "B10#",
  ];
  const formulas = [
    ...names.map(n => "SUM(" + indirect(n + "!B4#") + ")"),
    ...names.map(n => "SUM(" + indirect(n + "!B4:C6") + ")"),
    ...names.map(n => 'SUM(INDIRECT("' + n + '!R4C2#",FALSE))'),
    ...use("SUM", refs.map(indirect)),
    ...use("ISREF", refs.map(indirect)),
    ...names.map(n => "SUM(" + n + "!B4#)"),
  ];
  const local = [10, 210, 210, 60, ...Array(9).fill(ref), 6];
  const want = {
    ...column("E", fees),
    ...column("F", fees),
    ...column("G", fees),
    ...column("H", local),
    ...column(
      "I",
      local.map(v => v !== ref),
    ),
    ...column("J", fees),
  };
  await exercise(
    t,
    fixture(true),
    "indirect-sheets",
    formulas,
    [[[], want]],
    k => k.startsWith("F") || k === "H1" || k === "I1",
  );
});

test("INDIRECT / malformed text, function text and closed workbooks never select local data", async t => {
  const list = [
    "=B4",
    "B4:C5:notAnAddress",
    "B4:C5:",
    "B4:B4:bad#",
    "B4##",
    "B$$4#",
    "B4$#",
    "INDEX(B4:C6,1,1)",
    "OFFSET(B4,1,0)",
    "'[1]Sales'!B4",
    "'[1]Sales'!B4#",
    "'Cost$$USD'!B4#",
    "'missing'!B4#",
    "'Q 1'!B4:C5:garbage",
  ].map(indirect);
  const formulas = [
    ...use("SUM", list),
    ...use("ISREF", list),
    ...use("ROWS", list),
    ...list.map(address),
    ...use("COUNTBLANK", list),
    ...list.map(f => "IFERROR(SUM(" + f + "),-1)"),
  ];
  const want = Object.assign(
    {},
    ...["E", "F", "G", "H", "I", "J"].map(c =>
      column(c, Array(14).fill(c === "F" ? false : c === "J" ? -1 : ref)),
    ),
  );
  // Calc reports the address shape for a closed book in two aggregators.
  await exercise(
    t,
    fixture(true),
    "indirect-invalid",
    formulas,
    [[[], want]],
    k => !["G10", "I10"].includes(k),
  );
});

test("INDIRECT / named ranges, relative axes, last row and column, conditional sums and nested errors", async t => {
  const book = fixture(false);
  book.definedNames.add("Sales!$B$4:$C$6", "AllFees");
  book.definedNames.add("Sales!$B$4", "SpillHead");
  const list = [
    'INDIRECT("AllFees")',
    'INDIRECT("allfees")',
    'INDIRECT("ALLFEES",FALSE)',
    'INDIRECT("SpillHead#")',
    'INDIRECT("B4",FALSE)',
    'INDIRECT("R4C2",TRUE)',
    'INDIRECT("B4#")',
    "INDIRECT(A9)",
    "INDIRECT(A15)",
    'INDIRECT("R30",FALSE)',
    'INDIRECT("C2",FALSE)',
    'INDIRECT("C[-3]:C[-3]",FALSE)',
    'INDIRECT("R[20]:R[20]",FALSE)',
    'INDIRECT("B1048577")',
  ];
  const i = "INDIRECT(A9)",
    j = "INDIRECT(A15)";
  const formulas = [
    ...expressions(list),
    "ROW(INDEX(" + i + ",1048576,1))",
    "COLUMN(INDEX(" + j + ",1,16384))",
    'CELL("address",INDEX(' + i + ",1048576,1))",
    'CELL("address",INDEX(' + j + ",1,16384))",
    "COUNTIF(" + i + ',">0")',
    "COUNTIF(" + j + ',">0")',
    "SUMIF(" + i + ',">0",C:C)',
    "SUMIF(" + j + ',">0",31:31)',
    "SUM(IFERROR(" + i + ",0))",
    "SUM(IFERROR(" + j + ",0))",
    "SUM(OFFSET(" + i + ",0,1))",
    "SUM(OFFSET(" + j + ",1,0))",
    "ISREF(INDEX(" + i + ",1048576,1))",
    "ISREF(INDEX(" + j + ",1,16384))",
  ];
  function stage(edits, col, amounts) {
    return [
      edits,
      {
        ...column("E", [3, 3, 3, 3, ref, ref, 3, rows, 1, 1, rows, rows, 1, ref]),
        ...column("F", [2, 2, 2, 2, ref, ref, 2, 1, cols, cols, 1, 1, cols, ref]),
        ...column(
          "G",
          list.map((_, i) => ![4, 5, 13].includes(i)),
        ),
        ...column("H", [
          "$B$4",
          "$B$4",
          "$B$4",
          "$B$4",
          ref,
          ref,
          "$B$4",
          "$" + col + "$1",
          "$A$30",
          "$A$30",
          "$B$1",
          "$E$1",
          "$A$33",
          ref,
        ]),
        ...column("I", [rows, cols, "$" + col + "$1048576", "$XFD$30", ...amounts, true, true]),
      },
    ];
  }
  await exercise(
    t,
    book,
    "indirect-sparse",
    formulas,
    [
      stage([], "B", [7, 0, 188, 0, 103, 0, 188, 0]),
      stage(
        [
          ["B30", "51"],
          ["C30", "19"],
          ["B31", "25"],
        ],
        "B",
        [9, 2, 207, 25, 179, 70, 207, 25],
      ),
      stage([["A9", "D:D"]], "D", [6, 2, 128, 25, 84, 70, ref, 25]),
    ],
    k => k.startsWith("I") || ![4, 7].includes(+k.slice(1)),
  );
});
