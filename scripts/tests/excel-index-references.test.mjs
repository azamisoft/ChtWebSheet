import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { doc, openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { scenario } from "./helpers/excel-reference-case.mjs";

const ref = "#REF!", na = "#N/A", bad = "#VALUE!", div = "#DIV/0!";

const metadata = a => [
  a, "SUM(" + a + ")", "ROW(" + a + ")", "COLUMN(" + a + ")", "ISREF(" + a + ")",
  'CELL("address",' + a + ")", "SHEET(" + a + ")", "ISFORMULA(" + a + ")", "FORMULATEXT(" + a + ")",
  "SUM(OFFSET(" + a + ",1,0))", 'SUMIF(A2:A4,">0",' + a + ")", "SUM(B2:" + a + ")",
  "ISBLANK(" + a + ")", "COUNTBLANK(" + a + ")",
];
const b3 = [20, 20, 3, 2, true, "$B$3", 1, false, na, 30, 90, 30, false, 0];
const b4 = [30, 30, 4, 2, true, "$B$4", 1, true, "=B3+10", 40, 120, 60, false, 0];
const b6 = [50, 50, 6, 2, true, "$B$6", 1, false, na, 60, 110, 150, false, 0];

test("INDEX / multi-area selection, default area, invalid selectors and sheet identity", async t => {
  const area = (n, r = "2", c = "1", base = "B2:B4,B5:B7") =>
    "INDEX((" + base + ")," + r + "," + c + (n ? "," + n : "") + ")";
  const formulas = [
    ...["1", "2", "A16", "", "3"].flatMap(n => metadata(area(n))),
    ...["2", "A16", "1"].flatMap(n => [
      area(n, 1, 1, "B2:B4,'Q 1'!B5:B7"), "SUM(" + area(n, 0) + ")",
      "SUM(" + area(n, "", "") + ")", "AREAS((B2:B4,B5:B7))",
    ]),
  ];
  const expected = second => [
    ...b3, ...b6, ...(second ? b6 : b3), ...b3,
    ref, ref, ref, ref, false, ref, ref, false, ref, ref, ref, ref, false, ref,
    bad, 150, 150, 2, bad, second ? 150 : 60, second ? 150 : 60, 2, bad, 60, 60, 2,
  ];
  // Microsoft explicitly disallows areas on different sheets. Calc selects one.
  await scenario(t, "area", formulas, [
    [[], expected(true)], [[["A16", "1"]], expected(false)],
  ], ["I1", "I5", "I9"]);
});

test("INDEX / nested references keep their coordinates and bounds", async t => {
  const formulas = [
    "INDEX(OFFSET(B2,A16,0,3,1),1)", 'INDEX(INDIRECT("B"&A16&":B6"),2)',
    "INDEX(XLOOKUP(A16,A2:A14,B2:C14),1,2)", "INDEX(B2:INDEX(B2:B14,A17),A16)",
    "INDEX(INDEX(B2:C7,0,A16),A17)", "INDEX(B2:B14,A16)",
  ].flatMap(metadata);
  await scenario(t, "nested-index", formulas, [[[], [
    ...b4, ...b3, 200, 200, 3, 3, true, "$C$3", 1, false, na, 300, 900, 330, false, 0,
    ...b3, 400, 400, 5, 3, true, "$C$5", 1, false, na, 500, 1500, 1100, false, 0, ...b3,
  ]]]);
});

test("INDEX / omitted and zero axes on rectangular, vertical, horizontal and single-cell sources", async t => {
  const formulas = ["B2:C5", "B2:B5", "B2:C2", "B2:B2"].flatMap(base =>
    ["1", "2", "0", "A16", "A16,0", "0,A16", "A16,", "0,", "0,0", ",A16"].flatMap(selector =>
      ["SUM", "ROWS"].map(fn => fn + "(INDEX(" + base + "," + selector + "))")));
  await scenario(t, "index-axes", formulas, [[[], [
    110, 1, 220, 1, 1100, 4, 220, 1, 220, 1, 1000, 4, 220, 1, 1100, 4, 1100, 4, 1000, 4,
    10, 1, 20, 1, 100, 4, 20, 1, 20, 1, ref, ref, 20, 1, 100, 4, 100, 4, ref, ref,
    10, 1, 100, 1, 110, 1, 100, 1, ref, ref, 100, 1, ref, ref, 110, 1, 110, 1, 100, 1,
    10, 1, ref, ref, 10, 1, ref, ref, ref, ref, ref, ref, ref, ref, 10, 1, 10, 1, ref, ref,
  ]]]);
});

test("INDEX / blank and error cells, array sources, alias resolution and changing area", async t => {
  const formulas = [
    ...["INDEX((B2:B4,B5:B7),2,1,A16)", "INDEX(OFFSET(B2,A16,0,2,1),1)",
      "INDEX((B2:B4,B5:B7),1,1,A16+1)", "INDEX((B2:B4,B5:B7),1,1,NA())",
      "INDEX((B9:B9,B8:B8),1,1,A16)", "INDEX((B9,B8),1,1,A16)",
    ].flatMap(a => [a, "ISREF(" + a + ")", "ISBLANK(" + a + ")", "ROW(" + a + ")", "SUM(" + a + ")",
      'CELL("address",' + a + ")", "SUM(OFFSET(" + a + ",-1,0))"]),
    ...["INDEX({1,2;3,4},A16)", "INDEX({1,2;3,4},A16,0)", "INDEX({1,2;3,4},0,1)",
      "INDEX(XLOOKUP(2,A2:A4,{5,6;7,8;9,10}),1,A16)", "INDEX(XLOOKUP(999,A2:A4,B2:C4,42),1)",
      "INDEX(SEQUENCE(3,2),A16,0)", "INDEX((B2:B4,B5:B7),,,A16)",
    ].flatMap(a => ["ISREF", "SUM", "COLUMNS", "ROWS"].map(fn => fn + "(" + a + ")")),
    "INDEX((B2:B4,B5:B7),2,1,A16-1)", 'INDEX((B2:B4,B5:B7),2,1,"2")',
    "INDEX((B2:B4,B5:B7),2,1,1/0)", 'INDEX((B2:B4,B5:B7),2,1,"x")',
    "INDEX((A2:A4,Prices),2,1,A16)", "INDEX((Sales!B2:B4,B5:B7),2,1,A16)",
    "INDEX((Sales!B2:B4,'Sales'!B5:B7),2,1,A16)", "SUM(INDEX(B2:C5,A16))",
    "SUM(INDEX(OFFSET(B2,A16,0,2,2),A16))",
  ];
  const blank = [0, true, true, 8, 0, "$B$8", 60];
  const error = [div, true, false, 9, div, "$B$9", 0];
  const missing = [na, false, false, na, na, na, na];
  // Calc rejects some value-only XLOOKUP outputs in reference consumers
  // and reports a different error code for area zero.
  const lookup = ["H1", "H2", "H4", "H5", "H6"];
  await scenario(t, "index-types", formulas, [
    [[], [
      50, true, false, 6, 50, "$B$6", 40, 30, true, false, 4, 30, "$B$4", 20,
      ref, false, false, ref, ref, ref, ref, ...missing, ...blank, ...blank,
      false, 7, 2, 1, false, 7, 2, 1, false, 4, 1, 2, false, 8, 1, 1, false, 42, 1, 1,
      false, 7, 2, 1, true, 150, 1, 3, 20, 50, div, bad, 20, 50, 50, 220, 440,
    ], lookup],
    [[["A16", "1"]], [
      20, true, false, 3, 20, "$B$3", 10, 20, true, false, 3, 20, "$B$3", 10,
      40, true, false, 5, 40, "$B$5", 30, ...missing, ...error, ...error,
      false, 3, 2, 1, false, 3, 2, 1, false, 4, 1, 2, false, 7, 1, 1, false, 42, 1, 1,
      false, 3, 2, 1, true, 60, 1, 3, ref, 50, div, bad, 2, 20, 20, 110, 220,
    ], [...lookup, "I1"]],
  ]);
});

test("INDEX / sparse full axes and calculated areas", async t => {
  const formulas = [
    "ROW(INDEX(B:B,1048574+A16))", "ISBLANK(INDEX(B:B,1048574+A16))", "INDEX(B:B,1048574+A16)",
    "COLUMN(INDEX(20:20,16382+A16))", "ROWS(INDEX(B:C,0,A16))", "COLUMNS(INDEX(20:21,A16,0))",
    "SUM(INDEX(A:A,0,A16-1))", "SUM(INDEX(20:21,A16,0))", "SUM(INDEX(A:C,0,A16+1))",
    "INDEX((B:B,C:C),3,1,A16)", "INDEX((B2:B4,OFFSET(B2,A16,0,3,1)),1,1,A16)",
    "INDEX((B2:B4,B5:INDEX(B2:B7,A17)),1,1,A16)",
  ];
  // Calc rejects unions containing these calculated ranges.
  await scenario(t, "index-axes-dynamic", formulas,
    [[[], [1048576, true, 0, 16384, 1048576, 16384, 93, 0, 9100, 200, 30, 40]]], ["D11", "D12"]);
});

test("INDEX / spill masters survive an invalid area, two saves and recovery", async t => {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  sheet.addRows([["id", "qty", "pay"], [1, 10, 100], [2, 20, 200], [3, 30, 300],
    [4, 40, 400], [5, 50, 500], [6, 60, 600]]);
  sheet.getCell("A11").value = 2;
  sheet.getCell("A12").value = 2;
  const formulas = {
    D1: "INDEX(B2:C7,A11)", D3: "INDEX((B2:C4,B5:C7),A11,0,A12)", D5: "INDEX((B2:C4,B5:C7),0,A11,A12)",
    F1: "SUM(D1#)", F3: "SUM(D3#)", F5: "SUM(D5#)", G1: "COLUMNS(D1#)", G3: "COLUMNS(D3#)", G5: "ROWS(D5#)",
    D9: "INDEX(B2:C7,1)", F9: "SUM(D9#)", D11: "INDEX(OFFSET(B2,A11,0,3,2),2)", F11: "SUM(D11#)",
  };
  for (const [k, formula] of Object.entries(formulas)) sheet.getCell(k).value = { formula };
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "index-spill");
  const controls = [];
  async function cycle(first, second, column, initial, offset) {
    const horizontal = (row, [a, b]) => ({
      ["D" + row]: a, ["E" + row]: b, ["F" + row]: a === ref ? ref : a + b,
    });
    const failed = second[0] === ref;
    const expected = {
      ...horizontal(1, first), ...horizontal(3, second), ...horizontal(9, initial), ...horizontal(11, offset),
      D5: column[0], D6: column[1], D7: column[2], F5: failed ? ref : column.reduce((x, y) => x + y),
      G1: 2, G3: failed ? ref : 2, G5: failed ? ref : 3,
    };
    const refs = { D1: "D1:E1", D3: failed ? "D3:D3" : "D3:E3", D5: failed ? "D5:D5" : "D5:D7",
      D9: "D9:E9", D11: "D11:E11" };
    await e.cycle(expected, async (cells, { zip }) => {
      const native = {}, ranges = {}, followers = {};
      for (const [k, value] of Object.entries(expected)) {
        if (value === undefined) {
          assert.equal(cells[k]?.v, undefined, k);
          assert.equal(cells[k]?.f, undefined, k);
          continue;
        }
        saved(cells, k, value, k in formulas);
        assert.equal(cells[k].ref ?? undefined, refs[k], k);
        const formula = formulas[k];
        if (formula) assert.equal(cells[k].f.replace(/_xlfn\.ANCHORARRAY\((D\d+)\)/g, "$1#"), formula);
        if (!formula) followers[k] = value;
        else if (!formula.includes("#")) native[k] = value;
        else if (value !== ref) ranges[k] = value;
      }
      // Followers carry cached numbers without an <f> of their own.
      // Clear these as well, so only a real array calculation can pass.
      const path = "xl/worksheets/sheet1.xml";
      const source = doc(await zip.file(path).async("text"));
      for (const k of Object.keys(followers)) source.querySelector('c[r="' + k + '"] v').remove();
      const xml = source.documentElement.outerHTML;
      zip.file(path, xml);
      controls.push({ zip, values: native, verify(recalculated) {
        for (const [k, value] of Object.entries(followers)) saved(recalculated, k, value, false);
      } });
      // Calc lacks ANCHORARRAY. Also check its aggregates against the
      // independently expected extents on a second copy of the export.
      const copy = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }));
      copy.file(path, xml.replace(/_xlfn\.ANCHORARRAY\((D\d+)\)/g, (_, k) => refs[k]));
      controls.push({ zip: copy, values: ranges });
    });
  }
  await cycle([20, 200], [50, 500], [400, 500, 600], [10, 100], [40, 400]);
  await e.edit("A12", "1");
  await cycle([20, 200], [20, 200], [100, 200, 300], [10, 100], [40, 400]);
  await e.edit("A11", "1");
  await e.edit("B2", "15");
  await cycle([15, 100], [15, 100], [15, 20, 30], [15, 100], [30, 300]);
  await e.edit("A12", "3");
  for (let n = 0; n < 2; n++) await cycle([15, 100], [ref], [ref], [15, 100], [30, 300]);
  await e.edit("A12", "2");
  await cycle([15, 100], [40, 400], [40, 50, 60], [15, 100], [30, 300]);
  await recalculate(controls);
});
