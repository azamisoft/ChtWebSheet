import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press } from "./helpers/excel-editor.mjs";
import { sample, verify, verifyRecalculation } from "./helpers/excel-array-results.mjs";
const rows = [
  [11, 210, 3],
  [12, 50, 7],
  [13, 130, 4],
  [14, 380, 1],
  [15, 160, 6],
];
const cases = {
  totals: {
    D1: "ROUND(B1:B5/3,2)",
    E1: "ABS(B1:B5-150)",
    F1: "INT(B1:B5/3)",
    G1: "MOD(B1:B5,7)",
    H1: "SIGN(B1:B5-150)",
    D7: "SUM(D1#)",
    E7: "SUM(E1#)",
    F7: "SUM(F1#)",
    G7: "SUM(G1#)",
    H7: "SUM(H1#)",
    D9: "ROUNDUP(B1:B5/3,0)",
    E9: "ROUNDDOWN(B1:B5/3,0)",
    F9: "TRUNC(B1:B5/3,1)",
    G9: "SQRT(C1:C5^2)",
    H9: "POWER(C1:C5,2)",
  },
  generated: {
    D1: "ABS(SEQUENCE(5,1,-2))",
    E1: "ROUND(SEQUENCE(5,1,1)/3,2)",
    F1: "ROUND(FILTER(B1:B5,C1:C5>3)/3,0)",
    G1: "ABS(TAKE(B1:B5,3)-150)",
    H1: "MOD(SORT(B1:B5),7)",
    D7: "SUM(D1#)",
    E7: "SUM(E1#)",
    F7: "SUM(F1#)",
    G7: "SUM(G1#)",
    H7: "SUM(H1#)",
    D9: "ABS(-SEQUENCE(3))",
    E9: "ROUND(ABS(B1:B5-150)/3,0)",
    F9: "ROUND(INDEX(B1:B5,{3;1;5})/3,1)",
    G9: "ABS(SUMIF(A1:A5,{11;13;15},B1:B5)-150)",
    H9: "ROUND(SEQUENCE(3,1,3,-1),0)+10",
  },
  axes: {
    D1: "ROUND(B1:B5/3,{0,1,2})",
    G1: "POWER(C1:C5,{1,2})",
    D8: "ABS({-1,0,1;-9,8,-7})",
    G8: "MOD({11;12;13},{3,4})",
    D12: "SUM(D1#)",
    G12: "SUM(G1#)",
    E12: "SUM(D8#)",
    H12: "SUM(G8#)",
  },
  dates: {
    D1: "YEAR(A8:A12)",
    E1: "MONTH(A8:A12)",
    F1: "DAY(A8:A12)",
    G1: "WEEKDAY(A8:A12,2)",
    H1: "DAY(EOMONTH(A8:A12,0))",
    D7: "SUM(D1#)",
    E7: "SUM(E1#)",
    F7: "SUM(F1#)",
    G7: "SUM(G1#)",
    H7: "SUM(H1#)",
    D9: "HOUR(C8:C12)",
    E9: "MINUTE(C8:C12)",
    F9: "SECOND(C8:C12)",
    G9: "YEAR(DATE({2022;2023;2024},3,1))",
    H9: "MONTH(EDATE(A8:A12,1))",
  },
  kinds: {
    D1: "ISNUMBER(B8:B12)",
    E1: "ISTEXT(B8:B12)",
    F1: "ISBLANK(B8:B12)",
    G1: "ISLOGICAL(B8:B12)",
    H1: "NOT(ISNUMBER(B8:B12))",
    D7: "ROWS(D1#)",
    E7: "ROWS(E1#)",
    F7: "ROWS(F1#)",
    G7: "ROWS(G1#)",
    H7: "ROWS(H1#)",
    D9: "ISERROR(1/(C1:C5-1))",
    E9: "ISNA(XMATCH({11;19;15},A1:A5))",
    F9: "ISODD(A1:A5)",
    G9: "ISEVEN(A1:A5)",
    H9: "IFERROR(ROUND(60/(C1:C5-1),0),-1)",
  },
  words: {
    D1: 'UPPER({"Office";"cws";"Excel"})',
    E1: 'LOWER({"Office";"CWS";"Excel"})',
    F1: 'TRIM({" a ";"b  c";" d"})',
    G1: 'VALUE({"10";"20";"30"})',
    H1: 'TEXT(A1:A5,"000")',
    D7: "ROWS(D1#)",
    E7: "ROWS(E1#)",
    F7: "ROWS(F1#)",
    G7: "SUM(G1#)",
    H7: "ROWS(H1#)",
    D9: 'EXACT({"a";"B";"c"},{"a";"b";"C"})',
    E9: "CHAR({65;66;67})",
    F9: 'CODE({"A";"B";"C"})',
    G9: 'CLEAN({"a";"b";"c"})',
    H9: 'PROPER({"apple";"cat";"leaf"})',
  },
  faults: {
    D1: "ROUND(60/(C1:C5-1),0)",
    E1: "IFERROR(ROUND(60/(C1:C5-1),0),0)",
    F1: "IFERROR(SQRT({4;-1;9}),-1)",
    G1: "MOD(B1:B5,{7;0;10;3;5})",
    H1: 'ABS({-1;"bad";-3})',
    D7: "ROWS(D1#)",
    E7: "SUM(E1#)",
    F7: "SUM(F1#)",
    G7: "ROWS(G1#)",
    H7: "ROWS(H1#)",
    D9: "ROUND(B1:B5/3,0)+1",
    E9: "-ABS(B1:B5-150)",
    F9: "(ABS(B1:B5-150))",
    G9: "1+ROUND(B1:B5/3,0)",
    H9: "IFERROR(1/(C1:C5-1),0)*60",
  },
  controls: {
    D1: "ROUND(B1/3,2)",
    D2: "ABS(B2-150)",
    D3: "MOD(B3,7)",
    D4: "ISNUMBER(B4)",
    D5: "DAY(A10)",
    E1: "SUM(ROUND(B1:B5/3,2))",
    E2: "SUM(ABS(B1:B5-150))",
    E3: "SUM(MOD(B1:B5,7))",
    E4: "SUM(INT(B1:B5/3))",
    E5: "SUM(POWER(C1:C5,2))",
    F1: "SUM(B1:B5)",
    F2: "ROUND(SUM(B1:B5)/3,2)",
    F3: "ROWS(B1:B5)",
    F4: "AVERAGE(B1:B5)",
    F5: "COUNT(B1:B5)",
    G1: "SUMPRODUCT(B1:B5,C1:C5)",
    G2: "SUMIF(A1:A5,12,B1:B5)",
    G3: "COUNTIF(A1:A5,12)",
    G4: "MAX(B1:B5)",
    G5: "SUM(ROUND(ABS(B1:B5-150)/3,0))",
  },
  scalar: {
    D1: "ROUND(B1/3,2)",
    D2: "IFERROR(ROWS(D1#),-1)",
    E1: "ABS(SUM(B1:B5))",
    E2: "IFERROR(ROWS(E1#),-1)",
    F1: "ABS(TAKE(B1:B5,1))",
    F2: "IFERROR(ROWS(F1#),-1)",
    G1: "ROUND(TAKE(B1:B5,1)/3,2)",
    G2: "IFERROR(ROWS(G1#),-1)",
    H1: "ABS(-SEQUENCE(1))",
    H2: "IFERROR(ROWS(H1#),-1)",
    D5: "ISNUMBER(B1)",
    E5: "IFERROR(ROWS(D5#),-1)",
    D7: "ABS(ROUND(SEQUENCE(1),2))",
    E7: "IFERROR(ROWS(D7#),-1)",
    F7: "ROUND(SUMIF(A1:A5,12,B1:B5),1)",
    G7: "IFERROR(ROWS(F7#),-1)",
    D9: "ROUND(B1:B5/3,0)",
    F9: "SUM(D9#)",
    F10: "ROUND(SUM(D9#),1)",
    F11: "IFERROR(ROWS(F10#),-1)",
  },
  cash: {
    D1: "ROUND(B1:B5/3,2)",
    E1: "ROUND(B1:B5*C1:C5/3,2)",
    F1: "ABS(B1:B5-150)",
    G1: "MOD(B1:B5,7)",
    H1: "ROUNDUP(B1:B5/3,0)",
    D7: "SUM(D1:D5)",
    E7: "SUM(E1:E5)",
    F7: "SUM(F1:F5)",
    G7: "SUM(G1:G5)",
    H7: "SUM(H1:H5)",
  },
  joins: {
    D1: 'A1:A5&"-"&ROUND(B1:B5/3,0)',
    E1: '"R-"&TEXT(A1:A5,"000")',
    F1: 'ROUND(B1:B5/3,0)&" USD"',
    G1: "0+ABS(B1:B5-150)",
    H1: "ROUND(B1:B5/3,0)>50",
    D7: 'UPPER(TRIM({" a ";" b ";"cd"}))',
    E7: "-ROUND(B1:B5/3,1)",
    F7: "ABS(ROUND(B1:B5/3,1)-40)",
    G7: "--ISNUMBER(B8:B12)",
    H7: "ROUND(B1:B5/3,0)%",
    D13: "ROWS(D1#)",
    E13: "ROWS(E1#)",
    F13: "ROWS(F1#)",
    G13: "SUM(G7#)",
    H13: "SUM(H7#)",
  },
  converted: {
    D1: "DAY(EOMONTH(+A8:A12,0))",
    E1: "MONTH(EDATE(+A8:A12,1))",
    F1: "ISODD(+A1:A5)",
    G1: "ISEVEN(+A1:A5)",
    H1: "YEAR(EDATE(A8:A12+0,1))",
    D7: "SUM(D1#)",
    E7: "SUM(E1#)",
    F7: "ROWS(F1#)",
    G7: "ROWS(G1#)",
    H7: "SUM(H1#)",
    D9: "ISODD({1;2;3})",
    E9: "ISEVEN(SEQUENCE(3))",
    F9: "DAY(EOMONTH({45292;45351},0))",
    G9: "MONTH(EDATE(A10,1))",
    H9: "ISODD(A1)",
  },
  paths: {
    D1: "ROUND(TAKE(B1:B5,1)/3,2)",
    E1: "ABS(-SEQUENCE(1))",
    F1: "ROUND(TAKE(B1:B5,1),0)%",
    G1: 'TAKE(B1:B5,1)&" USD"',
    H1: "ROUND(TAKE(B1:B5,1)/3,2)>10",
    D3: "ROWS(D1#)",
    E3: "ROWS(E1#)",
    F3: "ROWS(F1#)",
    G3: "ROWS(G1#)",
    H3: "ROWS(H1#)",
    D5: "ABS(100-SUM(B1:B5))",
    E5: "ROUND(AVERAGE(B1:B5),0)",
    F5: "ABS(SUM(B1:B5)-SUM(B1:B5))",
    G5: "ISNUMBER(SUM(B1:B5))",
    H5: "ISNUMBER(MATCH(14,A1:A5,0))",
    D7: "IFERROR(ROWS(D5#),-1)",
    E7: "IFERROR(ROWS(E5#),-1)",
    F7: "IFERROR(ROWS(F5#),-1)",
    G7: "IFERROR(ROWS(G5#),-1)",
    H7: "IFERROR(ROWS(H5#),-1)",
    D10: "ROUND(SUM(B1:B5)/3,2)",
    E10: 'UPPER("round(b1:b5,0)")',
    F10: 'LEN("A1:A3")',
  },
  aggregation: {
    D1: "ROUND(B1:B5/3,2)",
    E1: "ROUNDUP(B1:B5/3,0)",
    F1: "ROUNDDOWN(B1:B5/3,0)",
    G1: "ABS(B1:B5-150)",
    H1: "POWER(C1:C5,2)",
    D7: "SUM(D1:D5)",
    E7: "SUM(E1:E5)",
    F7: "SUM(F1:F5)",
    G7: "SUM(G1:G5)",
    H7: "SUM(H1:H5)",
    D9: 'UPPER({"ab";"cd";"ef"})',
    E9: 'LOWER({"HELLO";"ABC";"WORLD"})',
    F9: "ISNUMBER(B8:B12)",
    G9: "MONTH(A8:A12)",
    H9: "DAY(A8:A12)",
  },
};
async function make(forms, extra = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (const row of rows) s.addRow(row);
  extra = {
    A8: 44927,
    A9: 45292,
    A10: 45351,
    A11: 45658,
    A12: 46023,
    B8: 12,
    B9: "12",
    B10: true,
    B12: "x",
    C8: 0,
    C9: 0.5,
    C10: 0.25,
    C11: 1 / 24 + 2 / 1440 + 3 / 86400,
    C12: 86399 / 86400,
    ...extra,
  };
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f
        .replace(/\b(SORT|FILTER)\(/g, "_xlfn._xlws.$1(")
        .replace(/\b(XMATCH|SEQUENCE|TAKE)\(/g, "_xlfn.$1(")
        .replace(/([A-H]\d+)#/g, "_xlfn.ANCHORARRAY($1)"),
    };
  return book.xlsx.writeBuffer();
}
const rounded = [70, 16.67, 43.33, 126.67, 53.33];
const integers = [70, 17, 43, 127, 53];
const below = [70, 16, 43, 126, 53];
const above = [70, 17, 44, 127, 54];
const delta = [60, 100, 20, 230, 10];
const mod = [0, 1, 4, 2, 6];
const squares = [9, 49, 16, 1, 36];
const years = [2023, 2024, 2024, 2025, 2026];
const months = [1, 1, 2, 1, 1];
const days = [1, 1, 29, 1, 1];
const isNum = [true, false, false, false, false];
const abbr = ["011", "012", "013", "014", "015"];
const bad = "#VALUE!",
  div = "#DIV/0!";
const expected = {
  totals: {
    D1: rounded,
    E1: delta,
    F1: below,
    G1: mod,
    H1: [1, -1, -1, 1, 1],
    D7: 310,
    E7: 420,
    F7: 308,
    G7: 13,
    H7: 1,
    D9: above,
    E9: below,
    F9: [70, 16.6, 43.3, 126.6, 53.3],
    G9: [3, 7, 4, 1, 6],
    H9: squares,
  },
  generated: {
    D1: [2, 1, 0, 1, 2],
    E1: [0.33, 0.67, 1, 1.33, 1.67],
    F1: [17, 43, 53],
    G1: [60, 100, 20],
    H1: [1, 4, 6, 0, 2],
    D7: 6,
    E7: 5,
    F7: 113,
    G7: 180,
    H7: 13,
    D9: [1, 2, 3],
    E9: [20, 33, 7, 77, 3],
    F9: [43.3, 70, 53.3],
    G9: [60, 20, 10],
    H9: [13, 12, 11],
  },
  axes: {
    D1: [
      [70, 70, 70],
      [17, 16.7, 16.67],
      [43, 43.3, 43.33],
      [127, 126.7, 126.67],
      [53, 53.3, 53.33],
    ],
    G1: [
      [3, 9],
      [7, 49],
      [4, 16],
      [1, 1],
      [6, 36],
    ],
    D8: [
      [1, 0, 1],
      [9, 8, 7],
    ],
    G8: [
      [2, 3],
      [0, 0],
      [1, 1],
    ],
    D12: 930,
    G12: 132,
    E12: 26,
    H12: 7,
  },
  dates: {
    D1: years,
    E1: months,
    F1: days,
    G1: [7, 1, 4, 3, 4],
    H1: [bad],
    D7: 10122,
    E7: 6,
    F7: 33,
    G7: 19,
    H7: "#REF!",
    D9: [0, 12, 6, 1, 23],
    E9: [0, 0, 0, 2, 59],
    F9: [0, 0, 0, 3, 59],
    G9: [2022, 2023, 2024],
    H9: [bad],
  },
  kinds: {
    D1: isNum,
    E1: [false, true, false, false, true],
    F1: [false, false, false, true, false],
    G1: [false, false, true, false, false],
    H1: [false, true, true, true, true],
    D7: 5,
    E7: 5,
    F7: 5,
    G7: 5,
    H7: 5,
    D9: [false, false, false, true, false],
    E9: [false, true, false],
    F9: [bad],
    G9: [bad],
    H9: [30, 10, 20, -1, 12],
  },
  words: {
    D1: ["OFFICE", "CWS", "EXCEL"],
    E1: ["office", "cws", "excel"],
    F1: ["a", "b c", "d"],
    G1: [10, 20, 30],
    H1: abbr,
    D7: 3,
    E7: 3,
    F7: 3,
    G7: 60,
    H7: 5,
    D9: [true, false, false],
    E9: ["A", "B", "C"],
    F9: [65, 66, 67],
    G9: ["a", "b", "c"],
    H9: ["Apple", "Cat", "Leaf"],
  },
  faults: {
    D1: [30, 10, 20, div, 12],
    E1: [30, 10, 20, 0, 12],
    F1: [2, -1, 3],
    G1: [0, div, 0, 2, 0],
    H1: [1, bad, 3],
    D7: 5,
    E7: 72,
    F7: 4,
    G7: 5,
    H7: 3,
    D9: [71, 18, 44, 128, 54],
    E9: [-60, -100, -20, -230, -10],
    F9: delta,
    G9: [71, 18, 44, 128, 54],
    H9: [30, 10, 20, 0, 12],
  },
  controls: {
    D1: 70,
    D2: 100,
    D3: 4,
    D4: true,
    D5: 29,
    E1: [310],
    E2: [420],
    E3: [13],
    E4: [308],
    E5: [111],
    F1: 930,
    F2: 310,
    F3: 5,
    F4: 186,
    F5: 5,
    G1: 2840,
    G2: 50,
    G3: 1,
    G4: 380,
    G5: [140],
  },
  scalar: {
    D1: 70,
    D2: -1,
    E1: 930,
    E2: -1,
    F1: [210],
    F2: 1,
    G1: [70],
    G2: 1,
    H1: [1],
    H2: 1,
    D5: true,
    E5: -1,
    D7: [1],
    E7: 1,
    F7: 50,
    G7: -1,
    D9: integers,
    F9: 310,
    F10: 310,
    F11: -1,
  },
  cash: {
    D1: rounded,
    E1: [210, 116.67, 173.33, 126.67, 320],
    F1: delta,
    G1: mod,
    H1: above,
    D7: 310,
    E7: 946.67,
    F7: 420,
    G7: 13,
    H7: 312,
  },
  joins: {
    D1: ["11-70", "12-17", "13-43", "14-127", "15-53"],
    E1: abbr.map((v) => "R-" + v),
    F1: integers.map((v) => v + " USD"),
    G1: delta,
    H1: [true, false, false, true, true],
    D7: ["A", "B", "CD"],
    E7: [-70, -16.7, -43.3, -126.7, -53.3],
    F7: [30, 23.3, 3.3, 86.7, 13.3],
    G7: [1, 0, 0, 0, 0],
    H7: [0.7, 0.17, 0.43, 1.27, 0.53],
    D13: 5,
    E13: 5,
    F13: 5,
    G13: 1,
    H13: 3.1,
  },
  converted: {
    D1: [31, 31, 29, 31, 31],
    E1: [2, 2, 3, 2, 2],
    F1: [true, false, true, false, true],
    G1: [false, true, false, true, false],
    H1: years,
    D7: 153,
    E7: 11,
    F7: 5,
    G7: 5,
    H7: 10122,
    D9: [true, false, true],
    E9: [false, true, false],
    F9: [31, 29],
    G9: 3,
    H9: true,
  },
  paths: {
    D1: [70],
    E1: [1],
    F1: [2.1],
    G1: ["210 USD"],
    H1: [true],
    D3: 1,
    E3: 1,
    F3: 1,
    G3: 1,
    H3: 1,
    D5: 830,
    E5: 186,
    F5: 0,
    G5: true,
    H5: true,
    D7: -1,
    E7: -1,
    F7: -1,
    G7: -1,
    H7: -1,
    D10: 310,
    E10: "ROUND(B1:B5,0)",
    F10: 5,
  },
  aggregation: {
    D1: rounded,
    E1: above,
    F1: below,
    G1: delta,
    H1: squares,
    D7: 310,
    E7: 312,
    F7: 308,
    G7: 420,
    H7: 111,
    D9: ["AB", "CD", "EF"],
    E9: ["hello", "abc", "world"],
    F9: isNum,
    G9: months,
    H9: days,
  },
};
const forms = {
  D1: "ROUND(TAKE(B1:B5,H1)/3,H2)",
  E1: "ABS(TAKE(B1:B5,H1)-150)",
  F1: "ISNUMBER(D1#)",
  G1: "ROUND(D1#*3,0)",
  D7: "SUM(D1#)",
  E7: "SUM(E1#)",
  F7: "IFERROR(ROWS(D1#),-1)",
  G7: "SUM(G1#)",
  H7: "IFERROR(ROWS(E1#),-1)",
};
const setup = { H1: 3, H2: 0 };
const steps = [
  [null, null, [70, 17, 43], [60, 100, 20], [210, 51, 129]],
  ["B2", "35", [70, 12, 43], [60, 115, 20], [210, 36, 129]],
  ["H2", "2", [70, 11.67, 43.33], [60, 115, 20], [210, 35, 130]],
  ["H1", "2", [70, 11.67], [60, 115], [210, 35]],
  ["H1", "1", [70], [60], [210]],
  ["B1", "100", [33.33], [50], [100]],
  ["H1", "5", [33.33, 11.67, 43.33, 126.67, 53.33], [50, 115, 20, 230, 10], [100, 35, 130, 380, 160]],
  ["H2", "0", [33, 12, 43, 127, 53], [50, 115, 20, 230, 10], [99, 36, 129, 381, 159]],
  ["B5", "190", [33, 12, 43, 127, 63], [50, 115, 20, 230, 40], [99, 36, 129, 381, 189]],
  ["H1", "-2", [127, 63], [230, 40], [381, 189]],
  ["B2", "50", [127, 63], [230, 40], [381, 189]],
  ["H1", "5", [33, 17, 43, 127, 63], [50, 100, 20, 230, 40], [99, 51, 129, 381, 189]],
];
function motion(amounts, distances, restored) {
  const sum = (values) => Number(values.reduce((a, b) => a + b, 0).toFixed(2));
  return sample(forms, {
    D1: amounts,
    E1: distances,
    F1: amounts.map(() => true),
    G1: restored,
    D7: sum(amounts),
    E7: sum(distances),
    F7: amounts.length,
    G7: sum(restored),
    H7: distances.length,
  });
}
for (const [name, formulas] of Object.entries(cases)) {
  test("Excel mapped results / " + name, async (t) => {
    const data = sample(formulas, expected[name]);
    const e = await openEditor(t, () => make(formulas), "mapped-" + name);
    await e.cycle(data.want, async (cells, archive) => {
      verify(cells, data);
      if (name === "cash" || name === "controls") await verifyRecalculation(archive, data);
    });
  });
}

test("Native and mapped spills keep separate owners after two Excel round trips", async (t) => {
  const formulas = {
    D1: 'REGEXEXTRACT("ABC-12","([A-Z]+)-([0-9]+)",2)',
    F1: "ABS(B1:B5-150)",
    G1: "ROUND(B1:B5/3,2)",
    D3: "COLUMNS(D1#)",
    D4: "SUM(F1#)",
  };
  const data = sample(formulas, { D1: [["ABC", "12"]], F1: delta, G1: rounded, D3: 2, D4: 420 });
  const e = await openEditor(t, () => make({ ...formulas, D1: "_xlfn." + formulas.D1 }), "mapped-owners");
  for (let i = 0; i < 2; i++) await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Explicit intersection and reductions keep a single value without creating a spill", async (t) => {
  const formulas = {
    D2: "ROUND(_xlfn.SINGLE(B1:B5)/3,2)",
    E2: "_xlfn.SINGLE(ROUND(B1:B5/3,2))",
    F2: "ABS(SUM(B1:B5)-1000)",
    G2: "ISNUMBER(COUNT(B1:B5))",
    D4: "IFERROR(ROWS(D2#),-1)",
    E4: "IFERROR(ROWS(E2#),-1)",
    F4: "IFERROR(ROWS(F2#),-1)",
    G4: "IFERROR(ROWS(G2#),-1)",
  };
  const data = sample(
    Object.fromEntries(Object.entries(formulas).map(([a, f]) => [a, f.replace("_xlfn.", "")])),
    { D2: 16.67, E2: 70, F2: 70, G2: true, D4: -1, E4: -1, F4: -1, G4: -1 },
  );
  const e = await openEditor(t, () => make(formulas), "mapped-intersection");
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Expressions preserve each 1x1 spill, drop stale followers and rebind readers on expansion", async (t) => {
  const e = await openEditor(t, () => make(forms, setup), "mapped-motion");
  const all = Object.keys(motion(...steps.at(-1).slice(2)).want);
  for (const [key, text, ...columns] of steps) {
    if (key) await e.edit(key, text);
    const data = motion(...columns);
    const stale = all.filter((a) => !(a in data.want));
    await e.cycle({ ...data.want, ...Object.fromEntries(stale.map((k) => [k, undefined])) }, (cells) => {
      verify(cells, data);
      for (const key of stale) assert.equal(cells[key]?.v, undefined, key);
    });
  }
  await e.edit("B1", "210");
  await e.display({ D1: 70, E1: 60, F1: true, G1: 210, D7: 320 });
  await press(e, "Control+z");
  await e.display({ D1: 33, E1: 50, G1: 99, D7: 283 });
  await press(e, "Control+y");
  await e.display({ D1: 70, E1: 60, G1: 210, D7: 320 });
});

test("An occupied follower rejects expansion and recovers after clearing the blocker", async (t) => {
  const selected = { D1: forms.D1, D7: forms.D7, F7: forms.F7 };
  const e = await openEditor(t, () => make(selected, { ...setup, H1: 1, D3: "keep" }), "mapped-blocked");
  await e.display({ D1: 70, D3: "keep", D7: 70, F7: 1 });
  await e.edit("H1", "3");
  await e.display({ D1: "#SPILL!", D3: "keep", F7: -1 });
  await e.sel("D3");
  await press(e, "Delete");
  const data = sample(selected, { D1: [70, 17, 43], D7: 130, F7: 3 });
  await e.cycle(data.want, (cells) => verify(cells, data));
});
test("Changed rounding precision and an incorrect follower value both stop export", async (t) => {
  const data = sample({ D1: cases.axes.D1 }, { D1: expected.axes.D1 });
  const e = await openEditor(t, () => make(data.forms), "mapped-damage");
  await e.cycle(data.want, (cells) => verify(cells, data));
  const before = e.downloads.length;
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="D1"] f[ref="D1:F5"]');
      if (fn) fn.textContent = fn.textContent.replace("{0,1,2}", "{1,0,2}");
      const v = doc.querySelector('c[r="E3"] v');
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
