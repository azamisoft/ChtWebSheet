import { test } from "node:test";
import { session } from "./helpers/excel-session.mjs";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import assert from "node:assert/strict";
import { checkWorkbook } from "./helpers/calculation-session.mjs";

// First import, save, reopen, edit a precedent, save again, reopen.
// Count the stale-cache control separately from the original diagnostics.
let checks = 0;
function confirm(name, rows, cases, cell, value, options = {}) {
  if (!options.seeds) checks += Object.keys(cases).length;
  checkWorkbook(name, rows, cases, cell, value, {
    suite: "Dynamic calculation",
    nativePrefix: "dynamic",
    ...options,
  });
}
const NA = { error: "#N/A" },
  DIV = { error: "#DIV/0!" },
  VAL = { error: "#VALUE!" },
  CAL = { error: "#CALC!" };

confirm(
  "01-chain",
  [
    [2, "G1", "A1"],
    [5, "G2", "A2"],
    [7, "G1:G2", "A1:A2"],
    [9, "H1", "A4"],
  ],
  {
    D1: ["INDIRECT(B1)", 20, 40],
    D2: ["INDIRECT(B1)+1", 21, 41],
    D3: ["SUM(INDIRECT(B3))", 45, 65],
    D4: ["IFERROR(INDIRECT(B4),-1)", 40, 80],
    D5: ['SUMIF(A1:A2,">0",INDIRECT(B1))', 45, 65],
    D6: ['SUMIF(A1:A2,">0",G1)', 45, 65],
    E1: ["OFFSET(F1,0,A1/2)", 20, 80],
    E2: ["OFFSET(F1,0,ROW(A1))", 20, 40],
    E3: ["SUM(OFFSET(F1,0,ROW(A1),2))", 45, 65],
    E4: ['SUMIF(A1:A2,">0",OFFSET(F1,0,ROW(A1)))', 45, 65],
    F2: ["INDIRECT(C1)+INDIRECT(B1)", 22, 44],
    F3: ["SUM(INDIRECT(C3))", 7, 9],
    G1: ["A1*10", 20, 40],
    G2: ["A2*5", 25],
    H1: ["G1*2", 40, 80],
    H2: ["INDIRECT(B1)+1", 21, 41],
    H3: ["SUM(INDIRECT(B3))", 45, 65],
    H4: ["INDIRECT(B4)", 40, 80],
  },
  "A1",
  "4",
);
confirm(
  "02-blank",
  [
    [null, "A1"],
    [2, "A2"],
    [null, "A3"],
  ],
  {
    C1: ["ISBLANK(A1)", true, false],
    C2: ['ISBLANK(INDIRECT("A1"))', true, false],
    C3: ["ISBLANK(INDIRECT(B1))", true, false],
    C4: ["ISBLANK(OFFSET(A2,-1,0))", true, false],
    C5: ["ISBLANK(OFFSET(A2,-ROW(A1),0))", true, false],
    C6: ["ISBLANK(INDEX(A1:A2,1))", true, false],
    C7: ["ISBLANK(INDEX(A1:A2,ROW(A1)))", true, false],
    C8: ["ISREF(INDIRECT(B1))", true],
    D1: ["COUNTBLANK(INDIRECT(B1))", 1, 0],
    D2: ["COUNTA(INDIRECT(B1))", 0, 1],
    D3: ["COUNT(INDIRECT(B1))", 0, 1],
    D4: ["COUNTBLANK(OFFSET(A2,-ROW(A1),0))", 1, 0],
    D5: ["COUNTBLANK(INDEX(A1:A2,1))", 1, 0],
    D6: ["AVERAGE(INDIRECT(B1),10)", 10, 7],
    E1: ["ROW(INDIRECT(B2))", 2],
    E2: ["COLUMN(INDIRECT(B2))", 1],
    E3: ["ROW(INDEX(A1:A3,2))", 2],
    E4: ["ROW(OFFSET(A1,ROW(A1),0))", 2],
    E5: ["INDIRECT(B1)", 0, 4],
    E6: ["INDEX(A1:A3,1)", 0, 4],
    E7: ["OFFSET(A2,-1,0)", 0, 4],
    E8: ['IFERROR(INDIRECT("NoSuchSheet!A1"),99)', 99],
  },
  "A1",
  "4",
);
confirm(
  "03-dates",
  [[59], [60], [61], [1], [0], [1462]],
  {
    B1: ['TEXT(A1,"yyyy-mm-dd")', "1900-02-28", "1900-03-02"],
    B2: ['TEXT(A2,"yyyy-mm-dd")', "1900-02-29"],
    B3: ['TEXT(A3,"yyyy-mm-dd")', "1900-03-01"],
    B4: ['TEXT(A4,"yyyy-mm-dd")', "1900-01-01"],
    B5: ["DAY(A2)", 29],
    B6: ["YEAR(A2)", 1900],
    B7: ["MONTH(A2)", 2],
    B8: ["DATE(1900,3,1)", 61],
    C1: ["DATE(1900,1,1)", 1],
    C2: ["DATE(1900,2,28)", 59],
    C3: ["DATE(1900,2,29)", 60],
    C4: ["DATE(1904,1,1)", 1462],
    C5: ["EOMONTH(A1,0)", 60, 91],
    C6: ["EOMONTH(A3,0)", 91],
    C7: ['TEXT(A6,"yyyy-mm-dd")', "1904-01-01"],
    D1: ["WEEKDAY(A3,2)", 4],
    D2: ["WEEKDAY(A4,2)", 7],
    D3: ["DAY(A1)", 28, 2],
    D4: ["A3-A1", 2, -1],
  },
  "A1",
  "62",
);
confirm(
  "04-mac",
  [
    [1, "A1"],
    [2, "A2"],
    [3, "A3"],
    [365, "A4"],
    [0, "A5"],
  ],
  {
    C1: ["SUM(A1:A3)", 6, 9],
    C2: ["SUM(OFFSET(A1,0,0,3))", 6, 9],
    C3: ['SUM(INDIRECT("A1:A3"))', 6, 9],
    C4: ['TEXT(INDIRECT(B1),"yyyy-mm-dd")', "1904-01-02", "1904-01-05"],
    C5: ['TEXT(INDEX(A1:A3,1),"yyyy-mm-dd")', "1904-01-02", "1904-01-05"],
    C6: ["YEAR(INDIRECT(B1))", 1904],
    D1: ["DATE(1904,1,1)", 0],
    D2: ["DATE(1904,3,1)", 60],
    D3: ["YEAR(A5)", 1904],
    D4: ['TEXT(A4,"yyyy-mm-dd")', "1904-12-31"],
    D5: ["WEEKDAY(A5,2)", 5],
    D6: ["EOMONTH(A1,0)", 30],
    D7: ["EDATE(A1,1)", 32, 35],
    D8: ['DATEVALUE("1904-01-02")', 1],
    E1: ["XLOOKUP(A1,A1:A3,A1:A3)", 1, 4],
    E2: ["INDEX(A1:A3,ROW(A1))", 1, 4],
    E3: ["IF(TRUE,A1,0)", 1, 4],
  },
  "A1",
  "4",
  { mac: true, fmt: Object.fromEntries(["A1", "A2", "A3", "A4", "A5"].map((k) => [k, "yyyy-mm-dd"])) },
);

const src = [
  [2, "G1"],
  [5, "G2"],
  [7, "G1:G2"],
  [9, "H1"],
];
const target = { G1: ["A1*10", 20, 40], G2: ["A2*5", 25], H1: ["G1*2", 40, 80] };
for (const [n, f] of Object.entries({
  pointer: { D1: ["INDIRECT(B1)", 20, 40] },
  chain: { D1: ["IFERROR(INDIRECT(B4),-1)", 40, 80] },
  sums: { D1: ["SUM(INDIRECT(B3))", 45, 65] },
  offset: { D1: ["OFFSET(F1,0,ROW(A1))", 20, 40] },
  agg: { D1: ['SUMIF(A1:A2,">0",INDIRECT(B1))', 45, 65] },
  control: { D1: ["G1+1", 21, 41], D2: ['INDIRECT("G1")', 20, 40] },
})) {
  confirm("05-" + n, src, { ...f, ...target }, "A1", "4");
}
confirm(
  "06-lookup",
  [
    ["0012", 10, 12, 12],
    ["12", 20, "12", "0012"],
    [12, 30, "0012", "12"],
    [true, 40],
    ["TRUE", 50],
  ],
  {
    E1: ["VLOOKUP(12,A1:B5,2,FALSE)", 30, 35],
    E2: ['VLOOKUP("12",A1:B5,2,FALSE)', 20],
    E3: ['VLOOKUP("0012",A1:B5,2,FALSE)', 10],
    E4: ['VLOOKUP("TRUE",A1:B5,2,FALSE)', 50],
    E5: ["VLOOKUP(TRUE,A1:B5,2,FALSE)", 40],
    E6: ["MATCH(12,A1:A5,0)", 3],
    E7: ["XLOOKUP(12,A1:A5,B1:B5)", 30, 35],
    E8: ["XLOOKUP(TRUE,A1:A5,B1:B5)", 40],
    E9: ['XMATCH("12",A1:A5,0)', 2],
    E10: ['XLOOKUP("TRUE",A1:A5,B1:B5)', 50],
    F1: ["COUNTIF(A1:A5,TRUE)", 1],
    F2: ['COUNTIF(A1:A5,"*")', 3],
    F3: ['COUNTIF(A1:A5,"?*")', 3],
    F4: ['SUMIF(A1:A5,"*",B1:B5)', 80],
    F5: ['SUMIF(A1:A5,"?*",B1:B5)', 80],
    F6: ['XLOOKUP("*",A1:A5,B1:B5,999,2,-1)', 50],
    F7: ['MATCH("*",C1:C3,0)', 2],
    F8: ['EXACT("0012",12)', false],
    F9: ['COUNTIF(C1:C3,"??")', 1],
    F10: ['COUNTIF(C1:C3,"1*")', 1],
  },
  "B3",
  "35",
);
confirm(
  "07-errors",
  [
    [NA, "#N/A", 10],
    [DIV, "#DIV/0!", 20],
    [VAL, "#VALUE!", 30],
    [3, "", 40],
    [null, null, 50],
  ],
  {
    D1: ["IFERROR(A1,99)", 99, 7],
    D2: ["IFERROR(B1,99)", "#N/A"],
    D3: ["ISERROR(A1)", true, false],
    D4: ["ISERROR(B1)", false],
    D5: ["IFNA(A1,8)", 8, 7],
    D6: ["IFNA(A2,8)", DIV],
    D7: ["IFNA(B1,8)", "#N/A"],
    D8: ['IFERROR(1/0,"#DIV/0!")', "#DIV/0!"],
    D9: ["IFERROR(D8,0)", "#DIV/0!"],
    D10: ["ISERROR(D8)", false],
    E1: ['SUMIF(C1:C3,">10",A1:A3)', DIV],
    E2: ['SUMIF(C1:C3,">20",A1:A3)', VAL],
    E3: ['SUMIF(C1:C3,">30",A1:A3)', 0],
    E4: ['SUMIF(A1:A4,">0",C1:C4)', 40, 50],
    E5: ['COUNTIF(A1:A3,"*")', 0],
    E6: ['COUNTIF(A1:A3,"<>")', 3],
    E7: ['COUNTIF(A1:A3,"#N/A")', 1, 0],
    E8: ['COUNTIF(B1:B3,"*")', 3],
    F1: ["XLOOKUP(C1,C1:C4,A1:A4,99)", NA, 7],
    F2: ["XLOOKUP(C1,C1:C4,B1:B4,99)", "#N/A"],
    F3: ["IFERROR(XLOOKUP(C1,C1:C4,A1:A4,99),-1)", -1, 7],
    F4: ["ERROR.TYPE(A1)", 7, NA],
    F5: ["IFERROR(ERROR.TYPE(B1),-1)", -1],
    F6: ["COUNT(A1:A4)", 1, 2],
    F7: ["SUMPRODUCT(A1:A3,C1:C3)", NA, DIV],
  },
  "A1",
  "7",
);
confirm(
  "08-filter",
  [
    [1, 10],
    [2, 20],
    [3, 30],
    [4, 40],
  ],
  {
    D1: ["FILTER(B1:B4,A1:A4>9)", CAL],
    E1: ["IFERROR(D1,42)", 42],
    F1: ["ISERROR(D1)", true],
    D2: ['FILTER(B1:B4,A1:A4>9,"#CALC!")', "#CALC!"],
    E2: ["IFERROR(D2,42)", "#CALC!"],
    F2: ["ISERROR(D2)", false],
    D3: ["FILTER(B1:B4,A1:A4>9,0)", 0],
    E3: ["SUM(FILTER(B1:B4,A1:A4>9,0))", 0],
    D4: ["FILTER(B1:B4,A1:A4>9,1+2)", 3],
    E4: ["SUM(FILTER(B1:B4,A1:A4>9,1+2))", 3],
    D5: ["FILTER(B1:B4,A1:A4>9,B1)", 10, 15],
    E5: ["SUM(FILTER(B1:B4,A1:A4>9,B1))", 10, 15],
    D6: ['IFERROR(FILTER(B1:B4,A1:A4>9),"fallback")', "fallback"],
    E6: ['IFERROR(FILTER(B1:B4,A1:A4>9,1/0),"caught")', "caught"],
    D7: ["IFERROR(TAKE(B1:B4,0),100)", 100],
    E7: ["IFERROR(DROP(B1:B4,4),100)", 100],
    F4: ["IFERROR(D4,99)", 3],
    F5: ["D5+1", 11, 16],
    F6: ["IFERROR(FILTER(B1:B4,A1:A4=1,1/0),99)", 10, 15],
  },
  "B1",
  "15",
);
confirm(
  "09-calendar",
  [[1], [59], [60], [61], [1462], [45658]],
  Object.fromEntries(
    [1, 2, 3, 4, 5, 6].flatMap((i) => [
      ["B" + i, ["EOMONTH(A" + i + ",0)", [31, 60, 60, 91, 1492, 45688][i - 1], i === 6 ? 45716 : undefined]],
      [
        "C" + i,
        ["EOMONTH(A" + i + ",1)", [60, 91, 91, 121, 1521, 45716][i - 1], i === 6 ? 45747 : undefined],
      ],
      [
        "D" + i,
        [
          "DATE(YEAR(A" + i + "),MONTH(A" + i + ")+1,0)",
          [31, 60, 60, 91, 1492, 45688][i - 1],
          i === 6 ? 45716 : undefined,
        ],
      ],
      ["E" + i, ["EDATE(A" + i + ",1)", [32, 88, 89, 92, 1493, 45689][i - 1], i === 6 ? 45717 : undefined]],
    ]),
  ),
  "A6",
  "45689",
);

const cases = { D1: ["INDIRECT(B1)", 20, 40], G1: ["A1*10", 20, 40], H1: ["5+5", 10] };
confirm("10-order", [[2, "G1"]], cases, "A1", "4");
confirm("10-back", [[2, "C1"]], { C1: cases.G1, D1: cases.D1, H1: cases.H1 }, "A1", "4");
confirm("10-refonly", [[2, "G1"]], { ...cases, D1: ["INDIRECT(B1)+0", 20, 40] }, "A1", "4");
confirm("10-stale", [[2, "G1"]], cases, "A1", "4", { seeds: { D1: 777, G1: 888, H1: 999 } });
confirm(
  "11-empty",
  [
    [null, "A1", 1],
    [2, "A2", 2],
    [null, "A3", 3],
  ],
  {
    D1: ["INDEX(A1:A3,1)", 0, 4],
    D2: ["XLOOKUP(1,C1:C3,A1:A3)", 0, 4],
    D3: ["VLOOKUP(1,C1:C3,1,FALSE)", 1],
    D4: ["IF(TRUE,A1,3)", 0, 4],
    D5: ["INDEX(A1:A3,1)+1", 1, 5],
    D6: ["IFERROR(A1,9)", 0, 4],
    E1: ["ISBLANK(D1)", false],
    E2: ["ISBLANK(D2)", false],
    E3: ["ISBLANK(D4)", false],
    E4: ["ISBLANK(D6)", false],
    E5: ['IF(ISBLANK(INDIRECT(B1)),"empty","full")', "empty", "full"],
    E6: ['IF(COUNT(INDIRECT(B1))=0,"missing","present")', "missing", "present"],
    F1: ["IFERROR(1/INDIRECT(B1),-1)", -1, 0.25],
    F2: ["AVERAGE(OFFSET(A2,-ROW(A1),0),10)", 10, 7],
    F3: ["COUNTIF(INDIRECT(B1),0)", 0, 0],
  },
  "A1",
  "4",
);
confirm(
  "12-criteria",
  [
    [true, 10],
    ["TRUE", 20],
    [false, 30],
    ["FALSE", 40],
    [1, 50],
    ["1", 60],
    [null, 70],
  ],
  {
    C1: ["COUNTIF(A1:A7,TRUE)", 1, 0],
    C2: ["COUNTIF(A1:A7,FALSE)", 1, 2],
    C3: ["SUMIF(A1:A7,TRUE,B1:B7)", 10, 0],
    C4: ["SUMIF(A1:A7,FALSE,B1:B7)", 30, 40],
    C5: ['COUNTIFS(A1:A7,TRUE,B1:B7,">0")', 1, 0],
    C6: ["AVERAGEIF(A1:A7,TRUE,B1:B7)", 10, DIV],
    D1: ['COUNTIF(A1:A7,"*")', 3],
    D2: ['COUNTIF(A1:A7,"T*")', 1],
    D3: ['COUNTIF(A1:A7,"FALSE*")', 1],
    D4: ['COUNTIF(A1:A7,"?")', 1],
    D5: ["ISLOGICAL(A1)", true],
    D6: ["ISTEXT(A2)", true],
    D7: ["SUMPRODUCT(--ISLOGICAL(A1:A7))", 2],
  },
  "A1",
  "FALSE",
);
confirm(
  "13-nested",
  [
    [1, 10],
    [2, 20],
    [3, 30],
    [4, 40],
  ],
  {
    D1: ["FILTER(B1:B4,A1:A4>9,B1*2)", 20, 30],
    D2: ["FILTER(B1:B4,A1:A4>9,SUM(B1:B4))", 100, 105],
    D3: ['FILTER(B1:B4,A1:A4>9,IF(B1>12,"A","B"))', "B", "A"],
    D4: ["FILTER(B1:B4,A1:A4>9,1/0)", DIV],
    D5: ['FILTER(B1:B4,A1:A4>9,"a""b")', 'a"b'],
    D6: ["FILTER(B1:B4,A1:A4=1,NA())", 10, 15],
    E1: ["D1+1", 21, 31],
    E2: ["D2+1", 101, 106],
    E3: ['IFERROR(D3,"error")', "B", "A"],
    E4: ["ISERROR(D4)", true],
    E5: ["IFERROR(D6,-1)", 10, 15],
    E6: ["IFERROR(FILTER(B1:B4,A1:A4=1,NA()),-1)", 10, 15],
    F1: ["IFERROR(FILTER(B1:B4,A1:A4>9,1/0),7)", 7],
    F2: ["SUM(FILTER(B1:B4,(A1:A4>1)*(A1:A4<4)))", 50],
    F3: ["SUM(TAKE(B1:B4,1+1))", 30, 35],
    F4: ["SUM(DROP(B1:B4,1+1))", 70],
    F5: ["SUM(FILTER(B1:B4,A1:A4>MAX(A1:A4)-2))", 70],
  },
  "B1",
  "15",
);
confirm(
  "14-spill",
  [
    [1, 10],
    [2, 20],
    [3, 30],
    [4, 40],
  ],
  {
    D1: ["TAKE(B1:B4,1+1)", 10, 15],
    D5: ["DROP(B1:B4,1+1)", 30],
    D9: ["FILTER(B1:B4,(A1:A4>1)*(A1:A4<4))", 20],
    D14: ["FILTER(B1:B4,A1:A4>MAX(A1:A4)-2)", 30],
    E1: ["SUM(D1:D2)", 30, 35],
    E5: ["SUM(D5:D6)", 70],
    E9: ["SUM(D9:D10)", 50],
    E14: ["SUM(D14:D15)", 70],
  },
  "B1",
  "15",
  { followers: { D2: [null, 20], D6: [null, 40], D10: [null, 30], D15: [null, 40] } },
);

confirm(
  "15-text",
  [
    [2, "ABC"],
    [3, "xyz"],
  ],
  {
    C1: ["VALUETOTEXT(A1)", "2", "4"],
    C2: ["VALUETOTEXT(B1,1)", '"ABC"'],
    C3: ["ARRAYTOTEXT(A1:A2)", "2, 3", "4, 3"],
    C4: ["ARRAYTOTEXT(A1:A2,1)", "{2;3}", "{4;3}"],
    C5: ["FORMULATEXT(D1)", "=A1+3"],
    D1: ["A1+3", 5, 7],
    D2: ['TEXTJOIN("-",TRUE,B1:B2)', "ABC-xyz"],
    D3: ['TEXTBEFORE(B1,"C")', "AB"],
    D4: ['TEXTAFTER(B2,"x")', "yz"],
    D5: ["SUM(A1:A2)", 5, 7],
    D6: ["CONCAT(B1:B2)", "ABCxyz"],
    D7: ['IFERROR(VALUETOTEXT(B2),"missing")', "xyz"],
  },
  "A1",
  "4",
);
confirm(
  "16-reference",
  [
    [1, 5],
    [2, 10],
    [3, 15],
  ],
  {
    D1: ["SUM(A1:INDEX(A1:A3,2))", 3, 5],
    D2: ["SUM(A1:INDEX(A1:A3,ROW(A2)))", 3, 5],
    D3: ["SUM(B1:OFFSET(B1,1,0))", 15],
    D4: ['SUM(B1:INDIRECT("B2"))', 15],
    D5: ['SUM(B1:INDIRECT("B"&A2))', 15],
    D6: ["IFERROR(SUM(A1:INDEX(A1:A3,ROW(A2))),0)", 3, 5],
    E1: ["ROWS(INDEX(A1:B3,0,2))", 3],
    E2: ["SUM(INDEX(A1:B3,0,2))", 30],
    E3: ["SUM(INDEX(A1:B3,2,0))", 12],
    E4: ["SUM(OFFSET(B1,0,0,A2,1))", 15],
    E5: ["SUM(INDEX(B1:B3,1):INDEX(B1:B3,2))", 15],
    E6: ["SUM(A1:INDEX(A1:A3,COUNTA(A1:A3)))", 6, 8],
  },
  "A1",
  "3",
);

confirm(
  "17-masked",
  [[2, "abc"]],
  {
    C1: ['IFERROR(_xlfn.VALUETOTEXT(B1),"missing")', "abc", "def"],
    C2: ['IFERROR(_xlfn.ARRAYTOTEXT(B1),"missing")', "abc", "def"],
    C3: ["IFERROR(_xlfn.VALUETOTEXT(A1),0)", "2"],
  },
  "B1",
  "def",
);
confirm(
  "18-prefixed",
  [
    [1, 10],
    [2, 20],
    [3, 30],
    [4, 40],
  ],
  {
    D1: ["_xlfn._xlws.FILTER(B1:B4,A1:A4>9,B1*2)", 20, 30],
    D2: ["_xlfn._xlws.FILTER(B1:B4,A1:A4=1,NA())", 10, 15],
    D3: ["_xlfn.TAKE(B1:B4,1+1)", 10, 15],
    D7: ["_xlfn.DROP(B1:B4,1+1)", 30],
    E1: ["D1+1", 21, 31],
    E2: ["IFERROR(D2,-1)", 10, 15],
    E3: ["SUM(D3:D4)", 30, 35],
    E7: ["SUM(D7:D8)", 70],
  },
  "B1",
  "15",
  { followers: { D4: [null, 20], D8: [null, 40] } },
);

assert.equal(checks, 286);

async function cache(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
  assert.doesNotMatch(xml, /\bCWS(?:TRACK|RANGE|MATRIX|CELL|INDEX|OFFSET|REFERENCE)\s*\(/);
  const win = new JSDOM(xml, { contentType: "application/xml" }).window;
  const cells = Object.fromEntries(
    [...win.document.querySelectorAll("c")].map((c) => [
      c.getAttribute("r"),
      c.querySelector("v")?.textContent,
    ]),
  );
  win.close();
  return cells;
}

test("Unsupported calls masked by IFERROR cannot certify the fallback or its dependents", async (t) => {
  const ui = await session(t);
  const b = new ExcelJS.Workbook(),
    s = b.addWorksheet("Sales");
  s.getCell("A1").value = 4;
  for (const [k, formula] of Object.entries({
    B1: "IFERROR(FUTUREFUNC(A1),0)",
    B2: "B1+2",
    C1: "IFERROR(SUM(B1:B2),10)",
    D1: "IFERROR(1/0,7)",
    D2: "A1+2",
    D3: '"FUTUREFUNC(A1)"',
  }))
    s.getCell(k).value = { formula, result: 999 };
  await ui.open("unavailable.xlsx", await b.xlsx.writeBuffer());
  assert.deepEqual(await Promise.all(["B1", "B2", "C1", "D1", "D2"].map(ui.grid)), [
    "#NAME?",
    "#NAME?",
    "#NAME?",
    "7",
    "6",
  ]);
  await ui.save("xlsx", false);
  assert.equal(ui.downloads.length, 0);
  const warning = ui.prompts.join(" ");
  for (const k of ["B1", "B2", "C1"]) assert.ok(warning.includes("Sales!" + k), warning);
  assert.doesNotMatch(warning, /Sales!D/);
  const saved = await ui.save();
  const values = await cache(saved);
  assert.deepEqual([values.B1, values.B2, values.C1], [undefined, undefined, undefined]);
  assert.deepEqual([values.D1, values.D2, values.D3], ["7", "6", "FUTUREFUNC(A1)"]);
  await ui.open("unavailable-again.xlsx", saved);
  await ui.edit("B1", "=IFERROR(A1*2,0)");
  ui.prompts.length = 0;
  const repaired = await cache(await ui.save());
  assert.deepEqual([repaired.B1, repaired.B2, repaired.C1], ["8", "10", "18"]);
  assert.deepEqual([ui.errors, ui.prompts], [[], []]);
});

test("Rebinding a dynamic edge, rejecting a cycle and changing back preserves independent formulas", async (t) => {
  const ui = await session(t);
  const b = new ExcelJS.Workbook(),
    s = b.addWorksheet("Sales");
  s.addRow([2, "G1"]);
  for (const [k, formula] of Object.entries({
    C1: "INDIRECT(B1)",
    D1: "C1+1",
    E1: "A1*3",
    F1: "D1+1",
    G1: "A1*5",
    H1: "5+5",
  }))
    s.getCell(k).value = { formula, result: 999 };
  await ui.open("moving.xlsx", await b.xlsx.writeBuffer());
  const expected = async (v) =>
    assert.deepEqual(await Promise.all(["C1", "D1", "H1"].map(ui.grid)), [String(v), String(v + 1), "10"]);
  await expected(10);
  await ui.edit("A1", "3");
  await expected(15);
  await ui.edit("B1", "E1");
  await expected(9);
  await ui.edit("A1", "4");
  await expected(12);
  await ui.edit("B1", "F1");
  const blocked = await cache(await ui.save());
  assert.equal(blocked.H1, "10");
  assert.equal(blocked.C1, undefined);
  assert.match(ui.prompts.join(" "), /Sales!C1/);
  ui.prompts.length = 0;
  await ui.edit("B1", "G1");
  await expected(20);
  await ui.open("moving-again.xlsx", await ui.save());
  await expected(20);
  await ui.edit("C1", "=A1+1");
  await expected(5);
  await ui.edit("B1", "F1");
  await expected(5);
  assert.deepEqual([ui.errors, ui.prompts], [[], []]);
});
