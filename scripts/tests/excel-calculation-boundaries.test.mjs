import { test } from "node:test";
import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { session } from "./helpers/excel-session.mjs";

// Each probe has an Excel expression, a typed initial cache and, when it
// changes, the expected result after a single edit to a precedent.
let checks = 0;
function confirm(name, rows, cases, editCell, editTo, opts = {}) {
  const keys = Object.keys(cases);
  const visible = keys.concat(Object.keys(opts.followers || {}));
  checks += keys.length;
  test("Calculation boundaries / " + name, async (t) => {
    const { open, p, save, edit, errors, prompts } = await session(t);
    const book = new ExcelJS.Workbook(),
      sheet = book.addWorksheet("Sales");
    sheet.addRows(rows);
    if (opts.mac) book.properties.date1904 = true;
    if (opts.other) book.addWorksheet(opts.otherName || "Other Sheet").addRows(opts.other);
    for (const [address, [formula, result]] of Object.entries(cases))
      sheet.getCell(address).value = { formula, result };
    for (const [address, fmt] of Object.entries(opts.fmt || {})) sheet.getCell(address).numFmt = fmt;
    for (let i = 1; i <= sheet.columnCount; i++) sheet.getColumn(i).width = 16;
    const differences = [];
    function compare(address, phase, actual, want) {
      if (!Object.is(actual, want)) differences.push([address, phase, actual, want]);
    }
    function expected(address, edited) {
      const [, initial, changed = initial] = cases[address] ?? opts.followers[address];
      return edited ? changed : initial;
    }
    async function grid(phase, edited) {
      const values = await p.evaluate(
        (list) =>
          list.map((addr) => document.querySelector('.sheet-cell[data-address="' + addr + '"]')?.textContent),
        visible,
      );
      visible.forEach((k, i) => {
        const v = expected(k, edited);
        let text = typeof v === "boolean" ? String(v).toUpperCase() : String(v?.error ?? v);
        if (opts.fmt?.[k] === "yyyy-mm-dd")
          text = new Date(Date.UTC(1904, 0, 1) + v * 86400000).toISOString().slice(0, 10);
        else if (typeof v === "number" && values[i]?.trim()) {
          const numeric = Number(values[i].replaceAll(",", ""));
          compare(k, phase, Number.isNaN(numeric) ? values[i] : numeric, v);
          return;
        }
        compare(k, phase, values[i], text);
      });
    }
    await open(name + ".xlsx", await book.xlsx.writeBuffer());
    for (const edited of [false, true]) {
      const phase = edited ? "changed" : "initial";
      if (edited) await edit(editCell, editTo);
      await grid(phase, edited);
      const data = await save();
      const zip = await JSZip.loadAsync(data);
      const xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
      const win = new JSDOM(xml, { contentType: "application/xml" }).window;
      for (const k of keys) {
        const cell = win.document.querySelector('c[r="' + k + '"]');
        const v = expected(k, edited);
        const kind = v?.error ? "e" : typeof v === "boolean" ? "b" : typeof v === "string" ? "str" : "n";
        const cached = cell?.querySelector("v")?.textContent;
        compare(
          k,
          phase + " formula",
          cell?.querySelector("f")?.textContent.replace(/_xlfn\.(?:_xlws\.)?/g, ""),
          cases[k][0],
        );
        compare(k, phase + " type", cell?.getAttribute("t") || "n", kind);
        compare(
          k,
          phase + " cache",
          kind === "n" && cached ? Number(cached) : cached,
          kind === "b" ? String(Number(v)) : (v?.error ?? v),
        );
      }
      win.close();
      const file = "boundary-" + name + "-" + phase + ".xlsx";
      if (!opts.extra && process.env.CWS_NATIVE_FIXTURE_DIR)
        await writeFile(join(process.env.CWS_NATIVE_FIXTURE_DIR, file), data);
      await open(file, data);
      await grid(phase + " reopen", edited);
    }
    if (differences.length) {
      const examples = new Map();
      for (const [address, ...details] of differences)
        if (!examples.has(address)) examples.set(address, details);
      assert.fail(name + " " + examples.size + " mismatches " + JSON.stringify(Object.fromEntries(examples)));
    }
    assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
  });
}

const err = { error: "#VALUE!" },
  na = { error: "#N/A" },
  div = { error: "#DIV/0!" };
confirm(
  "01-numeric",
  [[123456789012345], [100000000000000], [1], [2], [0.07], [0.29]],
  {
    B1: ["A1", 123456789012345],
    B2: ["A1+0", 123456789012345],
    B3: ["A1+A3", 123456789012346, 123456789012347],
    B4: ["B3-A1", 1, 2],
    B5: ["SUM(A1,A3)", 123456789012346, 123456789012347],
    B6: ["A2+A3-A2", 1, 2],
    B7: ["A2+1=A2", false],
    B8: ["ROUND(1/7,12)", 0.142857142857],
    B9: ["B8*1000000000000", 142857142857],
    B10: ["ROUND(1.005,2)", 1.01],
    B11: ["ROUNDUP(A5*100,0)", 7],
    B12: ["ROUNDDOWN(A6*100,0)", 29],
    C1: ["A2+1-A2", 1],
    C2: ["A2+2-A2", 2],
    C3: ["SUM(100000000000001,-100000000000000)", 1],
    C4: ['IF(A2+1=A2,"same","different")', "different"],
    C5: ["123456789012345", 123456789012345],
    C6: ["ROUND(123456.789012345,9)", 123456.789012345],
  },
  "A3",
  "2",
);
confirm(
  "02-types",
  [
    [3, 10, "0012"],
    [1, 20, 12],
    ["0012", 30, "12"],
    [false, 40, "x"],
    [null, 50, "y"],
    [na, 60],
    [div, 70],
    [null, 80],
  ],
  {
    D1: ["XMATCH(12,C1:C3,0)", 2],
    D2: ['XMATCH("12",C1:C3,0)', 3],
    D3: ["XLOOKUP(12,C1:C3,B1:B3)", 20, 25],
    D4: ['XLOOKUP("12",C1:C3,B1:B3)', 30],
    D5: ["MATCH(12,C1:C3,0)", 2],
    D6: ['MATCH("12",C1:C3,0)', 3],
    D7: ['XLOOKUP("0012",C1:C3,B1:B3)', 10],
    D8: ["SUMPRODUCT(A1:A3,B1:B3)", 50, 55],
    D9: ["SUMPRODUCT(A1:A3)", 4],
    D10: ["SUMPRODUCT(A1:A3,B1)", err],
    D11: ["SUMPRODUCT(A1:A2,B1:B2)", 50, 55],
    D12: ["SUMPRODUCT(A1:A3*B1:B3)", 410, 415],
    E1: ["AVERAGEA(A1:A5)", 1],
    E2: ["MAXA(A1:A5)", 3],
    E3: ["VARPA(A1:A5)", 1.5],
    E4: ["AVERAGE(A1:A5)", 2],
    E5: ["MEDIAN(A1:A5)", 2],
    E6: ["MEDIAN(A1,A2,A3,A4,A5)", 2],
    E7: ['MEDIAN(3,1,"12")', 3],
    E8: ['COUNTIF(A6:A7,"#N/A")', 1],
    E9: ['COUNTIF(A6:A7,"#DIV/0!")', 1],
    E10: ['SUMIF(A6:A7,"#N/A",B6:B7)', 60],
    E11: ['COUNTIF(A6:A7,"<>")', 2],
    E12: ["COUNTA(A6:A7)", 2],
    E13: ["COUNTIF(A6:A7,NA())", na],
    E14: ["IFERROR(E13,-1)", -1],
    F1: ["A5", 0],
    F2: ["ISBLANK(F1)", false],
    F3: ["ISNUMBER(F1)", true],
    F4: ["COUNTA(F1)", 1],
    F5: ["A5+0", 0],
    F6: ["ISBLANK(A5)", true],
    F7: ['IF(B1>0,"","v")', ""],
    F8: ["ISBLANK(F7)", false],
    F9: ["COUNTA(F7)", 1],
    F10: ["COUNTBLANK(F7)", 1],
  },
  "B2",
  "25",
);
confirm(
  "03-refs",
  [
    [1, 10],
    [2, 20],
    [3, 30],
    [4, 40],
    [5, 50],
  ],
  {
    C1: ['SUMIF(A1:A3,">0",B2)', 90, 120],
    C2: ['SUMIF(A1:A3,">0",OFFSET(B1,1,0))', 90, 120],
    C3: ['SUMIF(A1:A3,">0",INDEX(B1:B5,2))', 90, 120],
    C4: ['SUMIF(A1:A3,">0",INDIRECT("B2"))', 90, 120],
    C5: ['AVERAGEIF(A1:A3,">0",OFFSET(B1,1,0))', 30, 40],
    C6: ['SUMIF(OFFSET(A1,0,0,3,1),">0",B2)', 90, 120],
    C7: ["IFERROR(C2,-1)", 90, 120],
    C8: ['SUMIF(A1:A3,">0",B2:B4)', 90, 120],
    C9: ['SUMIFS(B1:B2,A1:A3,">0")', err],
    D1: ["SUM(INDEX(B1:B4,0,1))", 100, 130],
    D2: ["ROWS(INDEX(B1:B4,0,1))", 4],
    D3: ["SUM(OFFSET(B1,0,0,4,1))", 100, 130],
    D4: ['SUM(INDIRECT("B1:B4"))', 100, 130],
    D5: ["INDEX(B1:B4,4)", 40, 70],
    D6: ["IFERROR(D1,-1)", 100, 130],
    D7: ["SUM(INDEX(B1:B4,0))", 100, 130],
  },
  "B4",
  "70",
);
confirm(
  "04-parse",
  [[1], [2], [3], [4]],
  {
    B1: ['TEXT(7.5,"0.0"" h""")', "7.5 h"],
    B2: ['TEXT(0,"0.00;(0.00);""zero""")', "zero"],
    B3: ['"a""b"', 'a"b'],
    B4: ["1E-12", 1e-12],
    B5: ["1E-12*1E12", 1],
    B6: ["1.2E+3", 1200],
    B7: ["1.2E-3", 0.0012],
    B8: ["ROUND(1.005,2)", 1.01],
    B9: ['TEXT(A1,"0000")', "0001", "0002"],
    C1: ['IFERROR(FILTER(A1:A4,A1:A4>99),"none")', "none"],
    C6: ['FILTER(A1:A4,A1:A4>99,"none")', "none"],
    D1: ["IF(1,,3)", 0],
    D2: ["IF(FALSE,1)", false],
    D3: ["IFERROR(C1,-1)", "none"],
    D4: ["IFERROR(NA(),-1)", -1],
  },
  "A1",
  "2",
);
confirm(
  "05-indirect",
  [
    [10, "A1"],
    [20, "A1:A3"],
    [30, "R1C1"],
  ],
  {
    C1: ["A1", 10, 50],
    C2: ['INDIRECT("A1")', 10, 50],
    C3: ["INDIRECT(B1)", 10, 50],
    C4: ['INDIRECT("A1")+1', 11, 51],
    C5: ["SUM(INDIRECT(B2))", 60, 100],
    C6: ["SUM(A1:A3)", 60, 100],
    C7: ['INDIRECT("R1C1",FALSE)', 10, 50],
    C8: ['IFERROR(INDIRECT("R1C1",FALSE),-1)', 10, 50],
    C9: ["INDIRECT(B3,FALSE)", 10, 50],
    C10: ['INDIRECT("R1C1",FALSE)+1', 11, 51],
    C11: ["C2+1", 11, 51],
    C12: ['INDIRECT("A1:A3")', 10, 50],
  },
  "A1",
  "50",
  { followers: { C13: [null, 20], C14: [null, 30] } },
);
confirm(
  "06-1904",
  [[1], [2], [0], [3], [365]],
  {
    B1: ["DATE(1904,1,2)", 1],
    B2: ['TEXT(A1,"yyyy-mm-dd")', "1904-01-02"],
    B3: ['TEXT(A3,"yyyy-mm-dd")', "1904-01-01"],
    B4: ['TEXT(A4,"yyyy-mm-dd")', "1904-01-04", "1904-01-05"],
    B5: ["YEAR(A1)", 1904],
    B6: ["DAY(A1)", 2],
    B7: ["A1+0", 1],
    B8: ["A4-A1", 2, 3],
    C1: ["A1", 1],
    C2: ["A1+0", 1],
    C3: ["A3", 0],
    C4: ["A4", 3, 4],
    C5: ["DATE(1904,1,2)", 1],
    C6: ["C5+1", 2],
    C7: ['TEXT(C5,"yyyy-mm-dd")', "1904-01-02"],
    C8: ["YEAR(C1)", 1904],
  },
  "A4",
  "4",
  {
    mac: true,
    fmt: Object.fromEntries(
      ["A1", "A2", "A3", "C1", "C2", "C3", "C4", "C5", "C6"].map((k) => [k, "yyyy-mm-dd"]),
    ),
  },
);
assert.equal(checks, 113);

// Go beyond literal reference strings. Move a pointer across sheets and
// change the values of both direct and transitive precedents.
const dynamicRows = [
  [1, 10, "B1"],
  [2, 20, "B2"],
  [3, 30, "B1:B3"],
  [4, 40, "B2:B3"],
  [5, 50, "B3"],
  [6, 60, "D11"],
  [7, 70, "R1C2"],
];
confirm(
  "runtime-target",
  dynamicRows,
  {
    D1: ["INDIRECT(C1)", 10, 90],
    D2: ["INDIRECT(C1)+3", 13, 93],
    D3: ["SUM(INDIRECT(C3))", 60, 140],
    D4: ["INDIRECT(C7,FALSE)+1", 11, 91],
    D5: ['IFERROR(INDIRECT("B"&A1),-1)', 10, 90],
    D6: ['SUMIF(A1:A3,">0",INDIRECT(C2))', 90],
    D7: ['SUMIF(A1:A3,">0",INDEX(B1:B6,A2))', 90],
    D8: ['SUMIF(A1:A3,">0",OFFSET(B1,A1,0))', 90],
    D9: ["SUM(INDEX(A1:B4,0,A2))", 100, 180],
    D10: ["INDEX(B1:B3,A1)+0", 10, 90],
    D11: ["B1*2", 20, 180],
    D12: ["INDIRECT(C6)+1", 21, 181],
    D13: ["IFERROR(INDIRECT(C6),-1)", 20, 180],
    D14: ['IFERROR(INDIRECT("R[-13]C[-2]",FALSE),-1)', 10, 90],
    E1: ['IFERROR(FILTER(A1:A4,A1:A4>99),"none")', "none"],
    E2: ["IFERROR(E1,-1)", "none"],
    E3: ["IFERROR(TAKE(B1:B4,0),-1)", -1],
    E4: ["IFERROR(DROP(B1:B4,4),-1)", -1],
    E5: ['IFERROR(FILTER(B1:B4,A1:A4>99,"#CALC!"),0)', "#CALC!"],
  },
  "B1",
  "90",
  { extra: true },
);
confirm(
  "runtime-address",
  dynamicRows,
  {
    D1: ["INDIRECT(C1)", 10, 47],
    D2: ["INDIRECT(C1)+3", 13, 50],
    D3: ['SUMIF(A1:A3,">0",INDIRECT(C1))', 60, 57],
    D4: ["D1*2", 20, 94],
  },
  "C1",
  "''Other Sheet'!B1",
  {
    extra: true,
    other: [
      [1, 47],
      [2, 4],
      [3, 6],
    ],
  },
);
confirm(
  "runtime-epoch",
  [[1, "A1"], [2], [3]],
  {
    D1: ["INDIRECT(B1)", 1, 4],
    D2: ["INDEX(A1:A3,1)", 1, 4],
    D3: ["OFFSET(A2,-1,0)", 1, 4],
    D4: ["D1+D2+D3", 3, 12],
  },
  "A1",
  "4",
  { extra: true, mac: true, fmt: { A1: "yyyy-mm-dd", D1: "yyyy-mm-dd", D2: "yyyy-mm-dd", D3: "yyyy-mm-dd" } },
);

confirm(
  "runtime-spill",
  [
    [1, 10, "B1:B3"],
    [2, 20],
    [3, 30],
    [4, 40],
  ],
  {
    D1: ["INDIRECT(C1)", 10, 20],
    E1: ["SUM(D1:D3)", 60, 90],
    E2: ["D3+1", 31, 41],
  },
  "C1",
  "B2:B4",
  { extra: true, followers: { D2: [null, 20, 30], D3: [null, 30, 40] } },
);

confirm(
  "runtime-selector",
  [
    [0, 10],
    [2, 20],
    [3, 30],
  ],
  {
    D1: ["SUM(INDEX(B1:B3,A1))", 60, 20],
    D2: ["ROWS(INDEX(B1:B3,A1))", 3, 1],
    D3: ['SUMIF(B1:B2,">0",OFFSET(B1,A1,0))', 30, 30],
    E1: ["FILTER(B1:B3,B1:B3>99)", { error: "#CALC!" }],
    F1: ['IFERROR(E1,"caught")', "caught"],
    F2: ['IFERROR(INDIRECT("missing!B1"),"caught")', "caught"],
  },
  "A1",
  "2",
  { extra: true },
);

test("A real cell blocks an indirect spill until the user clears it", async (t) => {
  const { open, grid, edit, save, errors } = await session(t);
  const book = new ExcelJS.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.addRows([
    [11, "A1:A2"],
    [22, null, "Keep"],
  ]);
  sheet.getCell("C1").value = { formula: "INDIRECT(B1)", result: { error: "#SPILL!" } };
  await open("occupied.xlsx", await book.xlsx.writeBuffer());
  async function check(expected) {
    assert.deepEqual(await Promise.all(["C1", "C2"].map(grid)), expected);
  }
  await check(["#SPILL!", "Keep"]);
  await open("occupied-again.xlsx", await save());
  await check(["#SPILL!", "Keep"]);
  await edit("C2", "");
  await check(["11", "22"]);
  await open("cleared.xlsx", await save());
  await check(["11", "22"]);
  assert.deepEqual(errors, []);
});

confirm(
  "unicode-sheets",
  [[2]],
  {
    B1: ["取引明細_12!A1", 7],
    B2: ["取引明細_12!B1", "sample"],
    B3: ["SUM(取引明細_12!A1:A2)+A1", 12, 15],
    B4: ['INDIRECT("取引明細_12!A1")', 7],
    B5: ['"取引明細_12!A1"', "取引明細_12!A1"],
    B6: ["'取引明細_12'!A1", 7],
    B7: ["B1+1", 8],
    B8: ['SUMIF(取引明細_12!A1:A2,">0",取引明細_12!C1)', 9],
  },
  "A1",
  "5",
  {
    extra: true,
    otherName: "取引明細_12",
    other: [
      [7, "sample", 5],
      [3, "other", 4],
    ],
  },
);

confirm(
  "centred-fit",
  [[1000000001, 2, 2], [1000000002, 4, 4], [1000000003, 6, 8], [1000000004]],
  {
    D1: ["TREND(B1:B3,A1:A3,A4)", 8, 10],
    D2: ["GROWTH(C1:C3,A1:A3,A4)", 16, 32],
    D3: ["SLOPE(B1:B3,A1:A3)", 2],
    D4: ["INTERCEPT(B1:B3,A1:A3)", -2000000000],
    D5: ["TREND(B1:B3,{1;2;3},4,FALSE)", 8],
  },
  "A4",
  "1000000005",
  { extra: true },
);
