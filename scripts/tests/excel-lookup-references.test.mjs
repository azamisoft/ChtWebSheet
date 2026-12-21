import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const na = "#N/A";
const div = "#DIV/0!";
const bad = "#VALUE!";
const ref = "#REF!";
const xl = (key, result = "B2:B14", tail = "") => "XLOOKUP(" + key + ",A2:A14," + result + tail + ")";
const x = xl("A16");
const y = xl("A17");

function fixture() {
  const book = new Excel.Workbook();
  for (const name of ["Sales", "Q 1"]) {
    const sheet = book.addWorksheet(name);
    sheet.addRows([
      ["ID", "Val", "Qty"],
      [1, 10, 100], [2, 20, 200], [3, { formula: "B3+10" }, 300],
      [4, 40, 400], [5, 50, 500], [2, 60, 600], [7, null, 700],
      [8, { formula: "1/0" }, 800], [9, "11", 900], [10, true, 1000],
      [11, 0, 1100], [12, { formula: '""' }, 1200], [13, { formula: "NA()" }, 1300],
    ]);
    sheet.getCell("A16").value = 2;
    sheet.getCell("A17").value = 4;
  }
  book.definedNames.add("Sales!$B$2:$B$14", "Prices");
  return book;
}

// Each case supplies Excel expectations, independent of the two engines.
// Check the visible grid, the XML and the reopened grid before the next edit.
async function scenario(t, name, formulas, rounds, differences = []) {
  const book = fixture();
  const sheet = book.worksheets[0];
  const keys = formulas.map((formula, i) => {
    const key = String.fromCharCode(68 + Math.floor(i / 14)) + (i % 14 + 1);
    sheet.getCell(key).value = { formula };
    return key;
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), name);
  const controls = [];
  for (const [edits, expected] of rounds) {
    assert.equal(expected.length, keys.length);
    for (const edit of edits) await e.edit(...edit);
    if (edits.length) await e.jump("A1");
    const want = Object.fromEntries(keys.map((k, i) => [k, expected[i]]));
    await e.cycle(want, (data, { zip }) => {
      const values = {};
      for (const [i, k] of keys.entries()) {
        saved(data, k, want[k]);
        assert.equal(data[k].f.replace(/_xlfn\.(?:_xlws\.)?/g, ""), formulas[i], k);
        if (!differences.includes(k)) values[k] = want[k];
      }
      controls.push({ zip, values });
    });
  }
  await recalculate(controls);
}

test("Lookup references / endpoints, named sources, duplicates, metadata and sheet identity", async (t) => {
  const probes = (a, b = x) => [
    "SUM(" + a + ":" + b + ")", "SUM(B2:" + a + ")", "SUM(" + a + ":B6)",
    "ROW(" + a + ")", "COLUMN(" + a + ")", "ISREF(" + a + ")", 'CELL("address",' + a + ")",
    "SHEET(" + a + ")", "ISFORMULA(" + a + ")", "FORMULATEXT(" + a + ")",
    "SUM(OFFSET(" + a + ",1,0))", 'SUMIF(A2:A4,">0",' + a + ")",
    "ROWS(" + a + ":" + b + ")", "COUNT(" + a + ":" + b + ")",
  ];
  const other = "'Q 1'!B2:B14";
  const formulas = [
    ...probes(x, y), ...probes(xl(3)), ...probes(xl(2, "B2:B14", ",-1,0,-1")),
    ...probes(xl(99)), ...probes(xl("A16", "Prices")), ...probes(xl("A16", other), xl("A17", other)),
  ];
  const expected = [
    90, 30, 140, 3, 2, true, "$B$3", 1, false, na, 30, 90, 3, 3,
    50, 60, 120, 4, 2, true, "$B$4", 1, true, "=B3+10", 40, 120, 2, 2,
    200, 210, 110, 7, 2, true, "$B$7", 1, false, na, 0, div, 5, 5,
    na, na, na, na, na, false, na, na, false, na, na, na, na, 0,
    20, 30, 140, 3, 2, true, "$B$3", 1, false, na, 30, 90, 1, 1,
    90, ref, ref, 3, 2, true, "$B$3", 2, false, na, 30, 90, 3, 3,
  ];
  // No silent projection of endpoints on different sheets onto one sheet.
  // Calc also qualifies a cross-sheet CELL address differently.
  await scenario(t, "ranges", formulas, [[[], expected]], ["I2", "I3", "I7"]);
});

test("Lookup references / blanks, numeric text, logicals, zero, errors and a missing key", async (t) => {
  const formulas = [7, 8, 9, 10, 11, 12, 13, 99].flatMap((key) =>
    ["ISREF", "ISBLANK", "ROW", "SUM", "COUNT", "COUNTA", "COUNTBLANK", "AVERAGE", "MIN", "ISERROR"]
      .map((fn) => fn + "(" + xl(key) + ")"),
  );
  const expected = [
    true, true, 8, 0, 0, 0, 1, div, 0, false,
    true, false, 9, div, 0, 1, 0, div, div, true,
    true, false, 10, 0, 0, 1, 0, div, 0, false,
    true, false, 11, 0, 0, 1, 0, div, 0, false,
    true, false, 12, 0, 1, 1, 0, 0, 0, false,
    true, false, 13, 0, 0, 1, 1, div, 0, false,
    true, false, 14, na, 0, 1, 0, na, na, true,
    false, false, na, na, 0, 1, na, na, na, true,
  ];
  // Numeric reducers ignore referenced booleans. Calc counts TRUE as 1.
  await scenario(t, "types", formulas, [[[], expected]], ["F6", "F7", "F10", "F11"]);
});

test("Lookup references / one-cell ranges retain the same type rules even on error", async (t) => {
  const formulas = [7, 8, 9, 10, 12, 13].flatMap((key) => {
    const row = key + 1;
    const v = "XLOOKUP(" + key + ",A" + row + ",B" + row + ")";
    const functions = ["ISREF", "ISBLANK", "ROW", "SUM", "COUNT", "COUNTA", "COUNTBLANK", "ISERROR", "ROWS", "COLUMNS"];
    return [v, ...functions.map((fn) => fn + "(" + v + ")"), "SUM(" + v + ":B" + row + ")"];
  });
  const expected = [
    0, true, true, 8, 0, 0, 0, 1, false, 1, 1, 0,
    div, true, false, 9, div, 0, 1, 0, true, 1, 1, div,
    "11", true, false, 10, 0, 0, 1, 0, false, 1, 1, 0,
    true, true, false, 11, 0, 0, 1, 0, false, 1, 1, 0,
    "", true, false, 13, 0, 0, 1, 1, false, 1, 1, 0,
    na, true, false, 14, na, 0, 1, 0, true, 1, 1, na,
  ];
  await scenario(t, "single", formulas, [[[], expected]], ["F13", "F14", "G6"]);
});

test("Lookup references / equal-value formula edits and changing endpoints invalidate readers", async (t) => {
  const line = "SUM(OFFSET(" + x + ",0,1):C5)";
  const formulas = [
    "ROW(" + x + ")", "ISFORMULA(" + x + ")", "FORMULATEXT(" + x + ")",
    "SUM(" + x + ":" + y + ")", 'SUMIF(A2:A4,">0",' + x + ")", "ISREF(" + x + ")",
    'CELL("address",' + x + ")", "SUM(OFFSET(" + x + ",0,1))", line, line + "*2",
  ];
  await scenario(t, "identity", formulas, [
    [[], [3, false, na, 90, 90, true, "$B$3", 200, 900, 1800]],
    [[["B3", "=10+10"]], [3, true, "=10+10", 90, 90, true, "$B$3", 200, 900, 1800]],
    [[["A16", "3"]], [4, true, "=B3+10", 70, 120, true, "$B$4", 300, 700, 1400]],
    [[["B4", "30"], ["C4", "505"]], [4, false, na, 70, 120, true, "$B$4", 505, 905, 1810]],
    [[["A16", "2"]], [3, true, "=10+10", 90, 90, true, "$B$3", 200, 1105, 2210]],
  ]);
});

test("Lookup references / rectangular endpoints, dynamic bounds and reference fallbacks", async (t) => {
  const formulas = [
    "SUM(XLOOKUP(A16,A2:A14,B2:B14):XLOOKUP(A17,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A17,A2:A14,B2:B14):XLOOKUP(A16,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14):INDEX(B2:B14,A17))",
    "SUM(INDEX(B2:B14,A16):XLOOKUP(A17,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14):OFFSET(B2,A17-1,0))",
    "SUM(OFFSET(B2,A16-1,0):XLOOKUP(A17,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14):INDIRECT(\"B\"&A17+1))",
    "SUM(XLOOKUP(A16,A2:A14,B2:C14):XLOOKUP(A17,A2:A14,B2:C14))",
    "SUM(XLOOKUP(A16,A2:A14,C2:C14):XLOOKUP(A17,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:C14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:C14):B5)",
    "SUM(B5:XLOOKUP(A16,A2:A14,B2:C14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14*2):XLOOKUP(A17,A2:A14,B2:B14))",
    "ISREF(XLOOKUP(A16,A2:A14,B2:B14*2))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14,-1):XLOOKUP(99,A2:A14,B2:B14,-1))",
    "ISREF(XLOOKUP(99,A2:A14,B2:B14,-1))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14,-1):XLOOKUP(99,A2:A14,B2:B14,B5))",
    "ISREF(XLOOKUP(99,A2:A14,B2:B14,B5))",
    "SUM(XLOOKUP(2,A2:A7,B2:B7):XLOOKUP(4,A2:A7,B2:B7))",
    "SUM(XLOOKUP(2,A:A,B:B):XLOOKUP(4,A:A,B:B))",
    "ROW(XLOOKUP(2,A:A,B:B))",
    "SUMIF(A2:A4,\">0\",XLOOKUP(A16,A2:A14,B2:B14))",
    "AVERAGEIF(A2:A4,\">0\",XLOOKUP(A16,A2:A14,B2:B14))",
    "SUM(XLOOKUP(A16,A2:A14,B2:B14):XLOOKUP(A17,A2:A14,B2:B14))+SUM(XLOOKUP(1,A2:A14,B2:B14):XLOOKUP(3,A2:A14,B2:B14))",
    "ISREF(XLOOKUP(A16,A2:A14,B2:B14):XLOOKUP(A17,A2:A14,B2:B14))",
    "ROW(XLOOKUP(A16,A2:A14,B2:B14):XLOOKUP(A17,A2:A14,B2:B14))",
    "COLUMN(XLOOKUP(A16,A2:A14,B2:B14):XLOOKUP(A17,A2:A14,B2:B14))",
    "SUM((XLOOKUP(A16,A2:A14,B2:B14)):(XLOOKUP(A17,A2:A14,B2:B14)))",
  ];
  await scenario(t, "compose", formulas, [
    [[], [
      90, 90, 90, 90, 90, 90, 90, 990, 990, 220, 990, 990, bad, false,
      bad, false, 90, true, 90, 90, 3, 90, 30, 150, true, 3, 2, 90,
    ]],
    [[["A16", "4"], ["A17", "5"], ["B5", "45"]], [
      95, 95, 95, 95, 95, 95, 95, 995, 995, 445, 445, 445, bad, false,
      bad, false, 45, true, 95, 95, 3, 155, 155 / 3, 155, true, 5, 2, 95,
    ]],
  ]);
});

test("Lookup references / horizontal projections, offset anchors and lazy fallback errors", async (t) => {
  const formulas = [
    "SUM(XLOOKUP(1,A2:C2,A3:C3):XLOOKUP(100,A2:C2,A3:C3))",
    "SUM(XLOOKUP(100,A2:C2,A3:C3):XLOOKUP(1,A2:C2,A3:C3))",
    "SUM(XLOOKUP(10,A2:C2,A3:C6):A6)",
    "SUM(XLOOKUP(100,A2:C2,A3:C6):XLOOKUP(10,A2:C2,A3:C6))",
    "SUM(OFFSET(XLOOKUP(10,A2:C2,A3:C6),0,1))",
    "COLUMN(XLOOKUP(100,A2:C2,A3:C3))",
    "ROW(XLOOKUP(100,A2:C2,A3:C3))",
    "ISREF(XLOOKUP(2,A2:A6,CHOOSECOLS(B2:C6,1)))",
    "SUM(OFFSET(XLOOKUP(8,A2:A14,B2:B14),0,1))",
    "ISREF(XLOOKUP({1;2},A2:A14,B2:B14))",
    "SUM(XLOOKUP(1,A2:A14,B2:B14):XLOOKUP(99,A2:A14,B2:B14,1/0))",
    "ISREF(XLOOKUP(99,A2:A14,B2:B14,NA()))",
    "ISREF(XLOOKUP(2,A2:A14,B2:B14,NA()))",
    "SUM(XLOOKUP(2,A2:A14,B2:B14):XLOOKUP(4,A2:A14,B2:B14,1/0))",
    "SUM(OFFSET(XLOOKUP(2,A2:A14,B2:C14),1,0))",
    "SUM(XLOOKUP(2,A2:A14,INDIRECT(\"B2:B\"&14)):B5)",
    "ROW(XLOOKUP(2,A2:A14,OFFSET(B2,0,0,13,1)))",
    "SUM(OFFSET(XLOOKUP(2,A2:A14,B2:B14),1,0,2,1))",
    "SUM(XLOOKUP(2,A2:A14,B2:B14):XLOOKUP(4,A2:A14,C2:C14))",
    "SUM(OFFSET(XLOOKUP(2,A2:A14,B2:B14),1,0):XLOOKUP(4,A2:A14,B2:B14))",
    "SUM(XLOOKUP(2,A2:A14,B2:B14):XLOOKUP(4,A2:A14,B2:B14))+SUM(OFFSET(XLOOKUP(2,A2:A14,B2:B14),0,0))",
    "SUM(XLOOKUP(1,A2:A14,B2:B14):XLOOKUP(99,A2:A14,B2:B14,NA()))",
    "SUM(XLOOKUP(2,A2:A14,B2:B14):XLOOKUP(3,A2:A14,B2:B14))&\":XLOOKUP(100)\"",
    "COUNTIF(XLOOKUP(8,A2:A14,B2:B14),\"#DIV/0!\")",
    "COUNTBLANK(XLOOKUP(8,A2:A14,B2:B14))",
    "ROW(XLOOKUP(2,A2:A14,B2:B14))",
    "SUM(XLOOKUP(2,A2:A14,B2:B14):B5)",
    "SUM(B2:XLOOKUP(2,A2:A14,B2:B14))",
  ];
  const expected = [
    222, 222, 154, 1540, 1400, 3, 3, false, 800, false, div, false, true, 90,
    330, 90, 3, 70, 990, 70, 110, na, "50:XLOOKUP(100)", 1, 0, 3, 90, 30,
  ];
  await scenario(t, "horizontal", formulas, [[[], expected]]);
});

test("Lookup references / nested ranges, literal colons and edits beyond the initial anchor", async (t) => {
  const formulas = [
    "SUM(XLOOKUP(2,A2:A5,B2:XLOOKUP(4,A2:A14,B2:B14)):B5)",
    "SUM(XLOOKUP(2,A2:INDEX(A2:A14,A17),B2:INDEX(B2:B14,A17)):B5)",
    "SUM((XLOOKUP(2,A2:A5,B2:B5)) : (B5))",
    "SUM( ( B2 ) : ( XLOOKUP(2,A2:A5,B2:B5) ) )",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):XLOOKUP(3,A2:A5,B2:B5)) + SUM(XLOOKUP(3,A2:A5,B2:B5):B5)",
    "ROW(OFFSET(XLOOKUP(2,A2:A5,B2:B5),1,0))",
    "COLUMN(OFFSET(XLOOKUP(2,A2:A5,B2:B5),1,1))",
    "SUMIF(A2:A4,\">1\",XLOOKUP(2,A2:A3,B2:B3))",
    "AVERAGEIF(A2:A4,\">1\",XLOOKUP(2,A2:A3,B2:B3))",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):XLOOKUP(99,A2:A5,B2:B5,B6))",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):XLOOKUP(99,A2:A5,B2:B5,0))",
    "IFERROR(SUM(XLOOKUP(1,A2:A5,B2:B5):XLOOKUP(99,A2:A5,B2:B5)),-9)",
    "IFNA(SUM(XLOOKUP(1,A2:A5,B2:B5):XLOOKUP(99,A2:A5,B2:B5)),-11)",
    "ISREF(XLOOKUP(8,A9:A9,B9:B9))",
    "ROW(XLOOKUP(8,A9:A9,B9:B9))",
    "COUNTBLANK(XLOOKUP(8,A9:A9,B9:B9))",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):XLOOKUP(3,A2:A5,B2:B5))&\" A1:XLOOKUP(A1,A:A,B:B)\"",
    "SUM(XLOOKUP(1,A2:A5,B2:B5):XLOOKUP(2,A2:A5,B2:B5*2))",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):XLOOKUP(3,A2:A5,C2:C5))",
    "SUM(OFFSET(OFFSET(XLOOKUP(2,A2:A5,B2:B5),0,0),1,1))",
    "SUM(XLOOKUP(1,A2:A5,B2:C5):XLOOKUP(2,A2:A5,B2:C5))",
    "ISREF(XLOOKUP(1,{1;2},{3;4}))",
    "ROW(XLOOKUP(2,A2:A5,B2:B5,1/0))",
    "SUM(XLOOKUP(7,A2:A8,B2:B8):B8)",
    "COUNTBLANK(XLOOKUP(7,A2:A8,B2:B8):B8)",
    "SUM(XLOOKUP(2,A2:A5,B2:B5):B5)/COUNT(XLOOKUP(2,A2:A5,B2:B5):B5)",
  ];
  await scenario(t, "nested", formulas, [
    [[], [
      90, 90, 90, 30, 120, 4, 3, 70, 35, 140, bad, -9, -11, true,
      9, 0, "50 A1:XLOOKUP(A1,A:A,B:B)", bad, 550, 300, 330, false, 3, 0, 1, 30,
    ]],
    [[["B5", "101"]], [
      151, 151, 151, 30, 181, 4, 3, 131, 65.5, 201, bad, -9, -11, true,
      9, 0, "50 A1:XLOOKUP(A1,A:A,B:B)", bad, 550, 300, 330, false, 3, 0, 1, 151 / 3,
    ]],
  ]);
});

test("Lookup references / missing sources cannot be treated as error-valued cells", async (t) => {
  const formulas = [
    'XLOOKUP(1,A2:A6,INDIRECT("Missing!B2:B6"),-1)',
    'XLOOKUP(1,A2,INDIRECT("Missing!B2"),-1)',
    'ROW(XLOOKUP(1,A2,INDIRECT("Missing!B2")))',
    'ISREF(XLOOKUP(1,A2,INDIRECT("Missing!B2")))',
    'IFERROR(XLOOKUP(1,A2,INDIRECT("Missing!B2")),-1)',
    'SUM(B2:XLOOKUP(1,A2,INDIRECT("Missing!B2")))',
    "ROW(XLOOKUP(8,A9,B9))",
    "ROW(XLOOKUP(8,A9:A9,B9:B9))",
    "ISREF(XLOOKUP(8,A9,B9))",
    "COUNTBLANK(XLOOKUP(8,A9,B9))",
  ];
  // The other engine maps an invalid array reference to a different
  // error. Assert Excel source errors in the grid and serialized cache.
  const expected = [ref, ref, ref, false, -1, ref, 9, 9, true, 0];
  await scenario(t, "sources", formulas, [[[], expected]], ["D1", "D2"]);
});
