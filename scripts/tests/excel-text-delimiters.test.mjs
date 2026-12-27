import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { textPartFormulaValue, textSplitFormulaMatrix } from "../../src/modules/formula/text-delimiters.js";
import { ErrorType } from "hyperformula";

const NA = "#N/A",
  DIV = "#DIV/0!",
  VALUE = "#VALUE!",
  CALC = "#CALC!";
const data = [
  "a-b-c",
  "aaa",
  "a--b",
  "a,b;c,d",
  "a,,b;;c,d",
  "a,b;;d",
  "a;b",
  "İxZy",
  "",
  true,
  123,
  ",",
  ";",
  "-",
  "abc",
];
const expr = [
  'A1,"-",-1,0,1',
  'A1,"-",-2,0,1',
  'A1,"-",-3,0,1',
  'A1,"-",-4,0,1,"miss"',
  'A1,"-",-6',
  'A1,"-",3,0,1',
  'A1,"!",-1,0,1',
  'A1,"!",-2,0,1,"miss"',
  'A1,"-",1,2',
  'A1,"-",1,-1',
  'A1,"-",1,0,2',
  'A1,"-",1,0,-1',
  'A1,"-",1.9',
  'A1,"-",-1.9',
  'A1,"-",0',
  'A2,"aa",-1',
  'A2,"aa",1',
  'A2,"aa",-2',
  'A2,"aa",-2,0,1',
  'A8,"z",1,1',
  'A10,"R"',
  "A11,2",
  'A3,"--",-1',
  'A3,"-",-1,0,1',
  'A15,"b",1,1,1',
  'A1,"",3',
  'A1,"!",1,0,0,99',
  'A1,"-",1,0,0,1/0',
  'A1,"-",1/0',
  'A1,"-",1,1/0',
  'A1,"-",1,0,1/0',
  "A1,1/0",
  'A1,"-",1,0,0,NA()',
  'A1,"!",1,0,0,FALSE',
  'A1,"!",1,0,0,"foo"',
  'A1,"-",,1,1',
  'A15,"z",-1,0,1',
  '"abcabc","abc",-1,0,1',
  '"ababab","aba",-1',
  '"ababa","aba",-1',
  'A1,"-",1,0,1',
  'A1,"-",2,0,1',
  'A1,"-",4,0,1,"miss"',
  'A1,"-",,1,0',
  '"甲"&CHAR(10)&"乙",CHAR(10),-1,0,1',
];
const split = [
  'A4,",",";"',
  'A5,",",";",TRUE',
  'A6,",",";",TRUE',
  'A6,",",";",FALSE',
  'A7,,";"',
  'A5,",",";",TRUE,0,"-"',
  "A4,1/0",
  'A4,",",1/0',
  'A4,",",";",1/0',
  'A4,",",";",0,1/0',
  'A4,",",";",0,2',
  'A4,",",";",0,-1',
  'A4,",",";","bad"',
  'A4,",",";",0,"bad"',
  '1/0,","',
  'A4,{",",";"}',
  "A4,A12:A13",
  'A4,{",",1/0}',
  'A4,""',
  "A4,",
  "A4",
  '"",","',
  '",,",",",,TRUE',
  'A6,",",";",TRUE,0,1/0',
  'A4,"A",";",FALSE,1',
  'A4,",",";",FALSE,0,1/0',
  '"a,,b",",",,TRUE',
  '"a,,b",",",,FALSE',
  '"a"&CHAR(10)&"b",,CHAR(10)',
  'A5,",",";",1,0,99',
];
const parts = (name) => expr.map((v) => name + "(" + v + ")");
const cases = {
  part: [...parts("TEXTBEFORE"), ...parts("TEXTAFTER")],
  split: ["ROWS(@)", "COLUMNS(@)", 'TEXTJOIN("|",FALSE,@)'].flatMap((f) =>
    split.map((v) => f.replace("@", "TEXTSPLIT(" + v + ")")),
  ),
};
function spec(list) {
  return Object.fromEntries(list.map((x, i) => ["BCDEFGH"[Math.floor(i / 15)] + ((i % 15) + 1), x]));
}

const before = [
  "a-b",
  "a",
  "",
  "miss",
  NA,
  "a-b-c",
  "",
  "miss",
  "a",
  "a",
  "a",
  "a",
  "a",
  "a-b",
  VALUE,
  "a",
  "",
  NA,
  "",
  "İx",
  "T",
  "1",
  "a",
  "a-",
  "a",
  "",
  99,
  "a",
  DIV,
  DIV,
  DIV,
  DIV,
  "a",
  false,
  "foo",
  "a",
  "",
  "abc",
  "ab",
  "ab",
  "a",
  "a-b",
  "miss",
  "a",
  "甲",
];
const after = [
  "c",
  "b-c",
  "a-b-c",
  "miss",
  NA,
  "",
  "a-b-c",
  "miss",
  "b-c",
  "b-c",
  "b-c",
  "b-c",
  "b-c",
  "c",
  VALUE,
  "",
  "a",
  NA,
  "aaa",
  "y",
  "UE",
  "3",
  "b",
  "b",
  "c",
  "a-b-c",
  99,
  "b-c",
  DIV,
  DIV,
  DIV,
  DIV,
  "b-c",
  false,
  "foo",
  "b-c",
  "abc",
  "",
  "b",
  "",
  "b-c",
  "c",
  "miss",
  "b-c",
  "乙",
];
const joined = "a|b|c|d";
const shape = [
  [2, 2, joined],
  [2, 2, joined],
  [2, 2, NA],
  [3, 2, NA],
  [2, 1, "a|b"],
  [2, 2, joined],
  DIV,
  DIV,
  DIV,
  DIV,
  [2, 2, joined],
  [2, 2, joined],
  VALUE,
  VALUE,
  DIV,
  [1, 4, joined],
  [1, 4, joined],
  DIV,
  VALUE,
  VALUE,
  VALUE,
  CALC,
  CALC,
  [2, 2, DIV],
  [2, 2, NA],
  [2, 2, joined],
  [1, 2, "a|b"],
  [1, 3, "a||b"],
  [2, 1, "a|b"],
  [2, 2, joined],
];
const answers = {
  part: spec([...before, ...after]),
  split: spec([0, 1, 2].flatMap((axis) => shape.map((x) => (Array.isArray(x) ? x[axis] : x)))),
};
const spelling = (f) => f.replace(/\b(TEXTAFTER|TEXTBEFORE|TEXTSPLIT|TEXTJOIN)\(/g, "_xlfn.$1(");
async function make(forms, values = {}) {
  const b = new Excel.Workbook(),
    s = b.addWorksheet("Sales");
  for (const [k, x] of Object.entries(values)) s.getCell(k).value = x;
  for (const [k, f] of Object.entries(forms)) s.getCell(k).value = { formula: spelling(f) };
  return b.xlsx.writeBuffer();
}
test("Delimiter scans / 180 extraction, dimensions and content checks before and after saving", async (t) => {
  const runs = [];
  const values = Object.fromEntries(data.map((x, i) => ["A" + (i + 1), x]));
  const e = await openEditor(t, () => make(spec(cases.part), values), "delimiters");
  for (const name of ["part", "split"]) {
    const formulas = spec(cases[name]),
      expected = answers[name];
    if (name === "split") await e.open("split.xlsx", await make(formulas, values));
    assert.equal(Object.keys(expected).length, 90);
    await e.cycle(expected, (cells, { zip }) => {
      const shared = {};
      for (const [i, [key, want]] of Object.entries(expected).entries()) {
        saved(cells, key, want);
        assert.equal(cells[key].f, spelling(formulas[key]), key);
        // Compare ordinary extraction, non-overlapping scans, decimal indices,
        // text fallbacks, rectangular and ragged splits and input failures.
        // Directional match_end, empty arrays and lazy error arguments differ
        // between Calc and Excel. Their explicit expectations above still apply.
        const n = (i % (name === "part" ? expr.length : split.length)) + 1;
        if (
          name === "part"
            ? [5, 9, 10, 13, 14, 17, 18, 20, 22, 23, 29, 30, 31, 32, 35, 44].includes(n)
            : n <= 17 || [25, 27, 28, 29, 30].includes(n)
        )
          shared[key] = want;
      }
      runs.push({ zip, values: shared });
    });
  }
  await recalculate(runs);
});
test("Delimiter scans / literal metacharacters, Unicode boundaries and allocation before padding", () => {
  for (const d of ["?", "$", "\\", "*", "[", "}", "..", "|", "😀", "𠮶", "👩‍💻", "\r\n"]) {
    const s = "甲" + d + "𠮷" + d + "乙";
    assert.equal(textPartFormulaValue(s, d, -1, 0, true), "甲" + d + "𠮷");
    assert.equal(textPartFormulaValue(s, d, -2, 0, true, NA, true), "𠮷" + d + "乙");
    assert.deepEqual(textSplitFormulaMatrix(s, d), [["甲", "𠮷", "乙"]]);
  }
  assert.equal(
    textSplitFormulaMatrix(",".repeat(2048) + ";".repeat(2048), ",", ";")[0][0].type,
    ErrorType.SPILL,
  );
});
test("Delimiter scans / shrinking, failure and recovery refresh dependents and remove obsolete spill cells", async (t) => {
  const e = await openEditor(
    t,
    () =>
      make(
        {
          B1: 'TEXTSPLIT(A1,A2,A3,A4,0,"pad")',
          F1: "IFERROR(ROWS(B1#),-1)",
          F2: "IFERROR(COLUMNS(B1#),-1)",
          F3: 'IFERROR(TEXTJOIN("|",FALSE,B1#),"blocked")',
          F4: 'IFERROR(B1,"error")',
          F5: "C2",
          F6: "D1",
          F7: "B3",
          G1: "TEXTBEFORE(A1,A2,-1,0,1)",
          G2: "TEXTAFTER(A1,A2,-1,0,1)",
        },
        { A1: "x,y,z;;a,b", A2: ",", A3: ";", A4: true },
      ),
    "split-change",
  );
  const wide = {
    B1: "x",
    C1: "y",
    D1: "z",
    B2: "a",
    C2: "b",
    D2: "pad",
    F1: 2,
    F2: 3,
    F3: "x|y|z|a|b|pad",
    F4: "x",
    F5: "b",
    F6: "z",
    F7: 0,
    G1: "x,y,z;;a",
    G2: "b",
  };
  const small = { B1: "m", C1: "n", F1: 1, F2: 2, F3: "m|n", F4: "m", F5: 0, F6: 0, F7: 0, G1: "m", G2: "n" };
  await e.display(wide);
  await e.edit("A1", "m,n");
  await e.display(small);
  await press(e, "Control+z");
  await e.display(wide);
  await press(e, "Control+y");
  await e.cycle(small, (cells) => {
    assert.equal(cells.B1.ref, "B1:C1");
    for (const k of ["B2", "C2", "D1", "D2", "B3"]) assert.equal(cells[k]?.v, undefined, k);
    for (const [k, v] of Object.entries(small)) saved(cells, k, v, k !== "C1");
  });
  await e.edit("A2", "=1/0");
  await e.cycle(
    { B1: DIV, F1: -1, F2: -1, F3: "blocked", F4: "error", G1: DIV, G2: DIV, F5: 0, F6: 0, F7: 0 },
    (cells) => {
      saved(cells, "B1", DIV);
      assert.equal(cells.B1.ref, "B1:B1");
      assert.equal(cells.C1?.v, undefined);
    },
  );
  await e.edit("A2", ",");
  await e.cycle(small, (cells) => {
    saved(cells, "C1", "n", false);
    assert.equal(cells.B1.ref, "B1:C1");
  });
});
test("Delimiter scans / delimiter ranges, errors, escaped token values and selective padding", async (t) => {
  const e = await openEditor(
    t,
    () =>
      make(
        {
          B1: "TEXTBEFORE(A1,A2:A3,-1,0,1)",
          B2: "TEXTAFTER(A1,A2:A3,-1,0,1)",
          B3: 'TEXTJOIN("|",FALSE,TEXTSPLIT(A1,A2:A3))',
          B4: 'IFERROR(TEXTBEFORE(A1,A2:A3),"bad")',
          B5: 'TEXTAFTER(A1,":",1,0,0,"__WEBSHEET_FORMULA_NA__")',
          D1: 'TEXTSPLIT(A1,",",";",TRUE,0,NA())',
          G1: 'IFNA(E2,"gap")',
          G2: "ROWS(D1#)",
        },
        { A1: "red,green;blue", A2: ",", A3: ";" },
      ),
    "split-range",
  );
  const normal = {
    B1: "red,green",
    B2: "blue",
    B3: "red|green|blue",
    B4: "red",
    B5: "__WEBSHEET_FORMULA_NA__",
    D1: "red",
    E1: "green",
    D2: "blue",
    E2: NA,
    G1: "gap",
    G2: 2,
  };
  await e.cycle(normal, (cells) => {
    saved(cells, "E2", NA, false);
    assert.equal(cells.D1.ref, "D1:E2");
  });
  await e.edit("A3", "=1/0");
  await e.cycle({ ...normal, B1: DIV, B2: DIV, B3: DIV, B4: "bad" }, (cells) => saved(cells, "B3", DIV));
});

test("Delimiter scans / failed master still requires metadata, error and formula", async (t) => {
  const e = await openEditor(
    t,
    () => make({ B1: "TEXTSPLIT(A1,A2)", F1: "IFERROR(ROWS(B1#),-1)" }, { A1: "a,b", A2: "," }),
    "split-guard",
  );
  await e.cycle({ B1: "a", C1: "b", F1: 1 }, (cells) => assert.equal(cells.B1.ref, "B1:C1"));
  await e.edit("A2", "=NA()");
  await e.display({ B1: NA, F1: -1 });
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const f = doc.querySelector('c[r="B1"] f[ref="B1:B1"]');
      if (f) {
        f.parentElement.removeAttribute("cm");
        f.parentElement.querySelector("v").textContent = "#DIV/0!";
        f.textContent = "NA()";
      }
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 1);
  const warning = e.prompts.shift();
  for (const p of [/Sales!B1.*array B1:B1/, /Sales!B1.*formula cache/, /Sales!B1.*formula source/])
    assert.match(warning, p);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle({ B1: NA, F1: -1 }, (cells) => {
    assert.equal(cells.B1.ref, "B1:B1");
    saved(cells, "B1", NA);
  });
});

test("Delimiter scans / row-only growth, blocked output and corrected input", async (t) => {
  const e = await openEditor(
    t,
    () =>
      make(
        { B1: "TEXTSPLIT(A1,,A2,TRUE)", D1: "IFERROR(ROWS(B1#),-1)", D2: "B2", D3: "B3" },
        { A1: "x;;y", A2: ";", B3: "held" },
      ),
    "split-block",
  );
  const initial = { B1: "x", B2: "y", B3: "held", D1: 2, D2: "y", D3: "held" };
  await e.cycle(initial, (c) => assert.equal(c.B1.ref, "B1:B2"));
  await e.edit("A1", "x;;y;z");
  await e.display({ B1: "#SPILL!", B3: "held", D1: -1, D2: 0, D3: "held" });
  await e.edit("A1", "x;;y");
  await e.cycle(initial, (c) => {
    saved(c, "B3", "held", false);
    assert.equal(c.B1.ref, "B1:B2");
  });
});
