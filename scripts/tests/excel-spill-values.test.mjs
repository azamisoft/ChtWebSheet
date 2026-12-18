import test from "node:test";
import assert from "node:assert/strict";
import { session } from "./helpers/excel-session.mjs";
import { JSDOM } from "jsdom";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { checkWorkbook } from "./helpers/calculation-session.mjs";

function confirm(name, rows, cases, cell, value, options = {}) {
  checkWorkbook(name, rows, cases, cell, value, { suite: "Spill values", nativePrefix: "spill", ...options });
}
const NA = { error: "#N/A" },
  DIV = { error: "#DIV/0!" },
  VAL = { error: "#VALUE!" },
  CAL = { error: "#CALC!" };

confirm(
  "01-text",
  [["ab-cd-ef"], ["-"], [DIV]],
  {
    B1: ["TEXTBEFORE(UPPER(A1),A2)", "AB", "XY"],
    B2: ['TEXTAFTER(A1&"-tail","-",-1)', "tail"],
    B3: ['TEXTBEFORE(A1,"-",LEN("xx"))', "ab-cd", NA],
    B4: ['TEXTAFTER(A1,"!",1,0,0,UPPER(A1))', "AB-CD-EF", "XY-ZW"],
    B5: ['TEXTBEFORE(A1,"!")', NA],
    B6: ['TEXTAFTER(A1,"-",1+1,0,0,"no")', "ef", "no"],
    B7: ['TEXTBEFORE(A3,"-")', DIV],
    B8: ['TEXTBEFORE(A1,"-")&TEXTAFTER(A1,"-",-1)', "abef", "xyzw"],
    B9: ['TEXTBEFORE(A1,"-",1,0,0,A3)', "ab", "xy"],
    C1: ['B1&"!"', "AB!", "XY!"],
    C3: ["UPPER(B3)", "AB-CD", NA],
    C7: ["IFERROR(B7,11)", 11],
    C9: ["B9", "ab", "xy"],
  },
  "A1",
  "xy-zw",
);

confirm(
  "02-date",
  [[43831], [45292], [DIV]],
  {
    B1: ['DATEDIF(A1+1,A2,"y")', 3, 2],
    B2: ['DATEDIF(A1,A2,"y")+1', 5, 4],
    B3: ['DATEDIF(A1,A2,"y")', 4, 3],
    B4: ['DATEDIF(A2,A1,"M")', { error: "#NUM!" }],
    B5: ['DATEDIF(A3,A2,"D")', DIV],
    B6: ['DATEDIF(A1,A2-1,"M")', 47, 35],
    B7: ['DATEDIF(DATE(2020,1,1),A2,"m")', 48],
    C1: ["B1*12", 36, 24],
    C5: ["IFERROR(B5,12)", 12],
  },
  "A1",
  "44197",
);

confirm(
  "03-typed",
  [
    [7, 1],
    [DIV, 1],
    ["#N/A", 1],
    [true, 1],
    [42, 0],
  ],
  {
    C1: ["FILTER(A1:A5,B1:B5)", 7],
    D1: ["C1", 7],
    D2: ["C2", DIV, "#N/A"],
    D3: ["C3", "#N/A", true],
    D4: ["C4", true, 0],
    E1: ["SUM(C1:C4)", DIV, 7],
    E2: ["ISERROR(C2)", true, false],
    E3: ["ISTEXT(C3)", true, false],
    E4: ["IFERROR(C2,20)", 20, "#N/A"],
    E5: ["ROWS(C1#)", 4, 3],
    E6: ["INDEX(C1#,2)", DIV, "#N/A"],
    F1: ["TAKE(A1:A5,3)", 7],
    G2: ["F2", DIV],
    G3: ["F3", "#N/A"],
  },
  "B2",
  "0",
  {
    followers: {
      C2: [null, DIV, "#N/A"],
      C3: [null, "#N/A", true],
      C4: [null, true, null],
      F2: [null, DIV],
      F3: [null, "#N/A"],
    },
  },
);

confirm(
  "04-stack",
  [
    [4, 8],
    [DIV, 10],
    [3, 14],
  ],
  {
    C1: ["HSTACK(A1:A3,B1:B2)", 4],
    E1: ["IFERROR(C2,23)", 23],
    E2: ["D2", 10, 60],
    E3: ["D3", NA],
    E4: ["IFNA(D3,24)", 24],
    E5: ["SUM(D1:D3)", NA],
    E6: ["ROWS(C1#)", 3],
    F1: ["VSTACK(B1:B2,A1:A3)", 8],
    G1: ["F4", DIV],
    G2: ["F2", 10, 60],
    G3: ["F5", 3],
    G4: ["SUM(F1:F5)", DIV],
  },
  "B2",
  "60",
  { followers: { C2: [null, DIV], D3: [null, NA], F4: [null, DIV] } },
);

confirm(
  "05-arrays",
  [
    [4, 8],
    [6, 10],
    [3, 14],
  ],
  {
    C1: ["CHOOSECOLS(A1:B3,1+1)", 8],
    C5: ["CHOOSEROWS(A1:B3,1+1)", 6],
    C7: ['SORT(A1:B3,LEN("ab"),-1)', 3, 6],
    E1: ["C2", 10, 60],
    E2: ["D5", 10, 60],
    E3: ["C8", 6, 3],
    E4: ["ROWS(C1#)", 3],
    E5: ["COLUMNS(C5#)", 2],
    E6: ["SUM(C7#)", 45, 95],
    F1: ["SORTBY(A1:A3,B1:B3,-1)", 3, 6],
    G1: ["F2", 6, 3],
    G2: ["INDEX(F1#,1)", 3, 6],
    G3: ["SUM(F1#)", 13],
    F5: ["SEQUENCE(1+2,1,B2+1)", 11, 61],
    G5: ["F7", 13, 63],
  },
  "B2",
  "60",
);

confirm(
  "06-arraycalc",
  [
    [4, 8],
    [6, 10],
    [3, 14],
  ],
  {
    C1: ["FILTER(A1:A3,B1:B3>9)", 6, 3],
    D1: ["C1+1", 7, 4],
    D2: ["C2", 3, 0],
    D3: ["SUM(C1#)", 9, 3],
    E1: ["UNIQUE(A1:A3*2)", 8],
    F1: ["SUM(E1#)", 26],
    F2: ["E2", 12],
    G1: ["SORT(B1:B3*2)", 16, 10],
    H1: ["G2", 20, 16],
    H2: ["SUM(G1#)", 64, 54],
    C6: ["TAKE(SORT(B1:B3),2)", 8, 5],
    D6: ["C7", 10, 8],
    D7: ["SUM(C6#)", 18, 13],
    E6: ["TRANSPOSE(B1:B3*2)", 16],
    H6: ["SUM(E6#)", 64, 54],
  },
  "B2",
  "5",
);

confirm(
  "07-padding",
  [[1], [2], [3], [DIV], ["#N/A"]],
  {
    B1: ["WRAPROWS(A1:A3,2)", 1],
    D1: ["C1", 2, 8],
    D2: ["IFNA(C2,12)", 12],
    B4: ["WRAPCOLS(A1:A3,2)", 1],
    D4: ["IFNA(C5,15)", 15],
    B7: ["EXPAND(A1:A2,3,2)", 1],
    D7: ["IFNA(B9,19)", 19],
    D8: ["IFNA(C7,17)", 17],
    E1: ["TOCOL(A1:A5,2)", 1],
    F1: ["E4", "#N/A"],
    F2: ["ISTEXT(E4)", true],
    F3: ["ROWS(E1#)", 4],
    E7: ["TOROW(A4:A5,2)", "#N/A"],
    E8: ["ISTEXT(E7)", true],
    E9: ["TOCOL(A4:A4,2)", CAL],
    F9: ["IFERROR(E9,27)", 27],
  },
  "A2",
  "8",
);

confirm(
  "08-textsplit",
  [["q,a;t"], [","]],
  {
    B1: ['TEXTSPLIT(UPPER(A1),A2,";")', "Q", "B"],
    J1: ["C1", "A", "C"],
    J2: ["B2", "T", "E"],
    J3: ['IFNA(C2,"empty")', "empty", "F"],
    J4: ["ROWS(B1#)", 2],
    J5: ["COLUMNS(B1#)", 2, 3],
    E1: ['TEXTSPLIT(A1,",")', "q", "b"],
    E2: ["F1", "a;t", "c"],
    E3: ["G1", 0, "d;e"],
  },
  "A1",
  "b,c,d;e,f,g",
);

confirm(
  "09-dimensions",
  [
    [2, 8],
    [6, 10],
    [3, 14],
  ],
  {
    C1: ["SEQUENCE(3,1,A1+1,B1/4)", 3, 2],
    D1: ["C2", 5, 4],
    D2: ["SUM(C1#)", 15, 12],
    E1: ["TAKE(B1:B3,A1)", 8],
    F1: ["SUM(E1#)", 18, 8],
    F2: ["ROWS(E1#)", 2, 1],
    G1: ["CHOOSEROWS(B1:B3,A1)", 10, 8],
    H1: ["SUM(G1#)", 10, 8],
    C6: ["SORT(A1:B3,3)", VAL],
    D6: ["SORT(A1:B3,1,0)", VAL],
    E6: ["EXPAND(B1:B3,2,1)", VAL],
    F6: ["CHOOSEROWS(B1:B3,0)", VAL],
    G6: ["CHOOSECOLS(A1:B3,-3)", VAL],
  },
  "A1",
  "1",
);

confirm(
  "10-blank",
  [
    [1, 1],
    [null, 1],
    [3, 1],
    [null, 1],
  ],
  {
    C1: ["FILTER(A1:A4,B1:B4)", 1],
    D1: ["C2", 0, 19],
    D2: ["ISBLANK(C2)", false],
    D3: ["COUNT(C1:C4)", 4],
    D4: ["COUNT(C1#)", 4],
    E1: ["TAKE(A1:A4,3)", 1],
    F1: ["COUNT(E1:E3)", 3],
    F2: ["COUNT(E1#)", 3],
    G1: ["CHOOSECOLS(A1:B4,1)", 1],
    H1: ["COUNT(G1:G4)", 4],
    H2: ["ISBLANK(G2)", false],
  },
  "A2",
  "19",
);

confirm(
  "11-nested",
  [
    [7, 1],
    [DIV, 1],
    ["#N/A", 1],
    [true, 1],
    [42, 0],
  ],
  {
    C1: ["IFERROR(FILTER(A1:A5,B1:B5),77)", 7],
    D1: ["C2", 77, "#N/A"],
    D2: ["C3", "#N/A", true],
    D3: ["SUM(C1#)", 84, 7],
    E1: ["IFERROR(HSTACK(B1:B4,B1:B3),88)", 1],
    G1: ["F4", 88],
    G2: ["SUM(E1#)", 95, 93],
    C7: ["IFNA(WRAPROWS(B1:B3,2),12)", 1],
    E7: ["D8", 12],
    E8: ["SUM(C7#)", 15, 14],
  },
  "B2",
  "0",
);

confirm(
  "12-delimiters",
  [["abc"], [DIV]],
  {
    B1: ['TEXTBEFORE(A1,"")', ""],
    B2: ['TEXTAFTER(A1,"")', "abc", "abcd"],
    B3: ['TEXTBEFORE(A1,"",-1)', "abc", "abcd"],
    B4: ['TEXTAFTER(A1,"",-1)', ""],
    B5: ['TEXTBEFORE(A1,"b",4)', VAL, NA],
    B6: ['TEXTBEFORE("",",")', ""],
    B7: ["TEXTAFTER(A1,A2)", DIV],
    B8: ['TEXTAFTER(A1,"b",1,0,0,1/0)', "c", "cd"],
    B9: ['TEXTAFTER(A1,"z",1,0,0,1/0)', DIV],
    C8: ["B8", "c", "cd"],
    C9: ["B9", DIV],
  },
  "A1",
  "abcd",
);

confirm(
  "13-falsy",
  [[0], [false], ["text"], [5]],
  {
    B1: ["TAKE(A1:A4,2)", 0, 9],
    C1: ["DROP(A1:A4,1)", false],
    D1: ["B2", false],
    D2: ["C2", "text"],
    D3: ["C3", 5],
    E1: ['FILTER(A1:A4,A1:A4="x",0)', 0],
    E2: ['FILTER(A1:A4,A1:A4="x",FALSE)', false],
    E3: ['FILTER(A1:A4,A1:A4="x","")', ""],
  },
  "A1",
  "9",
);

confirm("14-mac", [[1], [2], [3]], { B1: ["TAKE(A1:A3,2)", 1], C1: ["B2+1", 3, 5] }, "A2", "4", {
  mac: true,
  fmt: { B1: "yyyy-mm-dd", B2: "yyyy-mm-dd" },
  followers: { B2: [null, 2, 4] },
});

confirm(
  "15-extended-errors",
  [[1], [{ error: "#NULL!" }], [CAL], ["#NULL!"], ["#CALC!"]],
  {
    B1: ["TAKE(A1:A5,5)", 1, 8],
    C1: ["IFERROR(A2,8)", 8],
    C2: ["B2", { error: "#NULL!" }],
    C3: ["B3", CAL],
    C4: ["ISTEXT(B4)", true],
    C5: ["ISTEXT(B5)", true],
    D1: ["IFERROR(B2,42)", 42],
    D2: ["IFERROR(B3,43)", 43],
    D3: ["ISERROR(B3)", true],
    D4: ["ISERROR(A2)", true],
    D5: ["ISERROR(A3)", true],
    E1: ["IFERROR(#NULL!,17)", 17],
    E2: ["IFERROR(#CALC!,18)", 18],
    E3: ['"#NULL!"', "#NULL!"],
    E4: ['"#CALC!"', "#CALC!"],
  },
  "A1",
  "8",
  {
    followers: {
      B2: [null, { error: "#NULL!" }],
      B3: [null, CAL],
      B4: [null, "#NULL!"],
      B5: [null, "#CALC!"],
    },
  },
);

confirm(
  "16-scalars",
  [[4], [DIV], [8]],
  {
    B1: ["VSTACK(A1,A2,A3)", 4, 1],
    C1: ["B2", DIV],
    C2: ["B3", 8],
    C3: ["IFERROR(B2,19)", 19],
    C4: ["ROWS(B1#)", 3],
    D1: ["HSTACK(A2,A1,A3)", DIV],
    D2: ["E1", 4, 1],
    D3: ["F1", 8],
    D4: ["COLUMNS(D1#)", 3],
    E2: ["IFERROR(D1,20)", 20],
    E3: ["SUM(B1:B3)", DIV],
    E4: ["IFERROR(SUM(D1#),30)", 30],
  },
  "A1",
  "1",
);

test("Unverified array sources do not publish their followers as trusted Excel caches", async (t) => {
  const ui = await session(t);
  const book = new ExcelJS.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = 6;
  for (const [addr, formula] of Object.entries({
    B1: "SEQUENCE(3,1,IFERROR(FUTUREFUNC(A1),0))",
    C1: "B2+1",
    C2: "SUM(B2:B3)",
    D1: "C1+5",
    D2: "A1*2",
  }))
    sheet.getCell(addr).value = { formula, result: 999 };
  await ui.open("uncertain.xlsx", await book.xlsx.writeBuffer());
  const grid = () => Promise.all(["B1", "B2", "C1", "C2", "D1", "D2"].map(ui.grid));
  const first = await grid();
  const file = await ui.save();
  const zip = await JSZip.loadAsync(file),
    xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
  const win = new JSDOM(xml, { contentType: "application/xml" }).window;
  const caches = Array.from(win.document.querySelectorAll("c:has(v)"), (c) => c.getAttribute("r"));
  win.close();
  await ui.open("again.xlsx", file);
  assert.deepEqual(
    { first, caches, redo: await grid() },
    {
      first: ["#NAME?", "#NAME?", "#NAME?", "#NAME?", "#NAME?", "12"],
      caches: ["A1", "D2"],
      redo: ["#NAME?", "#NAME?", "#NAME?", "#NAME?", "#NAME?", "12"],
    },
  );
  for (const addr of ["B1", "C1", "C2", "D1"]) assert.ok(ui.prompts.join(" ").includes("Sales!" + addr));
  await ui.edit("B1", "=SEQUENCE(3,1,A1)");
  assert.deepEqual(await grid(), ["6", "7", "8", "15", "13", "12"]);
  const saved = await ui.save();
  await ui.open("resolved.xlsx", saved);
  assert.deepEqual(await grid(), ["6", "7", "8", "15", "13", "12"]);
  assert.equal(ui.prompts.length, 1);
  assert.deepEqual(ui.errors, []);
});
