import test from "node:test";
import assert from "node:assert/strict";
import { JSDOM } from "jsdom";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";
import Excel from "exceljs";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { textSplitFormulaMatrix } from "../../src/modules/formula/text-delimiters.js";
import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
const records = [
  "Tokyo,A,001",
  "Osaka,B,002",
  "Sendai",
  "Kobe,C,004",
  ",X,,009",
  "001,AB",
  ";M,N",
  "alpha;beta,x",
  "函館,店舗,-",
  " Kyoto, SPACE",
  "A|B,CD",
  ",,,",
  "Y;Z",
  "S,,E",
  "T,;G",
];
const cases = {
  source: {
    B1: 'TEXTSPLIT(A1:A12,",")',
    C1: 'TEXTSPLIT(A1:A12,",",,TRUE)',
    D1: 'TEXTSPLIT(A1:A12,{"|",","},";",TRUE)',
    E1: 'TEXTSPLIT(A1:A12,,";")',
    F1: 'IFERROR(TEXTSPLIT(A1:A12,",",,TRUE),"missing")',
    G1: "IFERROR(ROWS(B1#),-1)",
    G2: "IFERROR(COLUMNS(B1#),-1)",
    G3: "IFERROR(ROWS(D1#),-1)",
    G4: "IFERROR(COLUMNS(D1#),-1)",
    G5: 'IFERROR(B6,"err")',
    G6: 'IFERROR(C6,"err")',
    G7: 'IFERROR(D6,"err")',
    G8: 'IFERROR(B12,"err")',
    G9: 'IFERROR(C12,"err")',
    G10: 'IFERROR(D12,"err")',
    G11: 'IFERROR(TEXTJOIN("|",FALSE,B1#),"bad")',
    G12: 'IFERROR(TEXTJOIN("|",FALSE,C1#),"bad")',
  },
  matrix: {
    B1: 'TEXTSPLIT({"a-b-c","x-y";"q","-r";"s-t","u-v"},"-")',
    D1: 'TEXTSPLIT(TRANSPOSE(A1:A4),",")',
    D3: 'TEXTSPLIT(A1,",")',
    D5: 'TEXTSPLIT("A,B;C",",",";",FALSE,0,99)',
    B6: 'TEXTSPLIT({"a;b,c";"d,e";"f;g"},",",";")',
    C6: 'TEXTSPLIT(UPPER(A1:A4),",")',
    D8: 'TEXTSPLIT(A1:A4,",")',
    E8: 'TEXTSPLIT(D8#,"o")',
    F8: 'TEXTSPLIT(TAKE(A1:A4,3),",")',
    G8: "IFERROR(ROWS(B1#),-1)",
    G9: "IFERROR(COLUMNS(B1#),-1)",
    G10: "IFERROR(COLUMNS(D1#),-1)",
    G11: "IFERROR(ROWS(E8#),-1)",
    B13: 'TEXTJOIN("|",FALSE,TEXTSPLIT(A1:A4,","))',
    B14: 'ROWS(TEXTSPLIT(A1:A4,","))',
    B15: 'COLUMNS(TEXTSPLIT(A1:A4,","))',
  },
  errors: {
    B1: 'TEXTSPLIT({"aa-b";1/0;"cc-d"},"-")',
    C1: 'TEXTSPLIT({"aa-b";"";"cc-d"},"-")',
    D1: 'TEXTSPLIT({"--";"AB";"-X-"},"-",,TRUE)',
    E1: 'TEXTSPLIT({"aaa";1/0;"bbb"},"a",,TRUE)',
    F1: 'TEXTSPLIT(A1:A3,{",",1/0})',
    G1: 'TEXTSPLIT({"a-b";"b-c"},"-",,1/0)',
    H1: 'TEXTSPLIT(A1:A3,",",,FALSE,0,1/0)',
    B5: 'TEXTSPLIT(A1:A5,"X",,FALSE,1)',
    C5: 'TEXTSPLIT(A1:A5,"X",,FALSE,0)',
    D5: 'TEXTSPLIT({123;TRUE;FALSE;"007";"a-b"},"-")',
    E5: 'TEXTSPLIT({"a,b,c";"d";"e,,"},",",,TRUE,0,NA())',
    F5: 'TEXTSPLIT({"a|b";"b:c";"d"} ,{"|",":"})',
    G5: 'TEXTSPLIT({"%";"z,y"},",")',
    B11: "IFERROR(ROWS(D1#),-1)",
    B12: "IFERROR(ROWS(E1#),-1)",
    B13: 'IFERROR(D2,"err")',
    B14: 'IFERROR(D3,"err")',
    B15: 'IFERROR(B3,"err")',
  },
};
async function make(forms, extra = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  records.forEach((v, i) => (s.getCell("A" + (i + 1)).value = v));
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = { formula: f.replace(/\b(TEXTSPLIT|TEXTJOIN|TAKE|TEXTBEFORE)\(/g, "_xlfn.$1(") };
  return book.xlsx.writeBuffer();
}
const single = {
  single: {
    B1: 'TEXTSPLIT(A1,",")',
    B2: 'TEXTSPLIT({"Tokyo,A,001"},",")',
    B3: 'TEXTSPLIT(TAKE(A1:A3,1),",")',
    B4: 'TEXTSPLIT(INDEX(A1:A3,1),",")',
    B5: 'TEXTSPLIT(CHOOSECOLS(TEXTSPLIT("X;Tokyo,A,001", ";"),2),",")',
    B6: 'TEXTSPLIT(TEXTJOIN(";",FALSE,A1:A2),",",";")',
    B8: 'TEXTSPLIT("a,b;c",",",";",FALSE,0,99)',
    B10: 'TEXTSPLIT("a,b;c",",",";",FALSE,0,FALSE)',
    B12: 'TEXTSPLIT("a,b;c",",",";",FALSE,0,1/0)',
    E1: "IFERROR(COLUMNS(B1#),-1)",
    E2: "IFERROR(COLUMNS(B2#),-1)",
    E3: "IFERROR(COLUMNS(B3#),-1)",
    E4: "IFERROR(COLUMNS(B4#),-1)",
    E5: "IFERROR(COLUMNS(B5#),-1)",
    E6: "IFERROR(COLUMNS(B6#),-1)",
    E7: "IFERROR(ROWS(B6#),-1)",
    E8: "IFERROR(COLUMNS(B8#),-1)",
    E9: "IFERROR(ROWS(B8#),-1)",
    E10: "IFERROR(COLUMNS(B10#),-1)",
    E11: "IFERROR(ROWS(B10#),-1)",
    E12: "IFERROR(COLUMNS(B12#),-1)",
    E13: "IFERROR(ROWS(B12#),-1)",
  },
};
const controls = {
  control: {
    B1: 'TEXTSPLIT(A1:A12,",")',
    D1: 'TEXTSPLIT(A1,",")',
    D3: 'TEXTSPLIT("a,b;c,d",",",";")',
    D6: 'TEXTSPLIT(A6,",")',
  },
};
for (let n = 1; n <= 12; n++) controls.control["C" + n] = "LEFT(A" + n + ',FIND(",",A' + n + '&",")-1)';
const resize = {
  B1: 'TEXTSPLIT(TAKE(A1:A6,D1),",")',
  C1: 'TEXTSPLIT(TAKE(A1:A6,D1),",",,TRUE)',
  E1: "IFERROR(ROWS(B1#),-1)",
  E2: 'IFERROR(TEXTJOIN("|",FALSE,B1#),"fail")',
  E3: "B3",
  E4: "C3",
  E5: "IFERROR(COLUMNS(C1#),-1)",
  E6: "B6",
  E7: 'IFERROR(ROWS(TEXTSPLIT(TAKE(A1:A6,D1),",")),-1)',
  E8: "IFERROR(COLUMNS(B1#),-1)",
  E9: 'IFERROR(TEXTJOIN("|",FALSE,C1#),"fail")',
  E10: 'IFERROR(B5,"err")',
  E11: 'IFERROR(C5,"err")',
};
const fixtures = { ...cases, ...single, ...controls };
const CALC = "#CALC!",
  DIV = "#DIV/0!";
function columns(start, ...cols) {
  const row = Number(start.slice(1));
  return Object.fromEntries(
    cols.flatMap((col, i) =>
      col.map((v, j) => [String.fromCharCode(start.charCodeAt(0) + i) + (row + j), v]),
    ),
  );
}
const left = ["Tokyo", "Osaka", "Sendai", "Kobe", "", "001", ";M", "alpha;beta", "函館", " Kyoto", "A|B", ""];
const nonempty = [
  "Tokyo",
  "Osaka",
  "Sendai",
  "Kobe",
  "X",
  "001",
  ";M",
  "alpha;beta",
  "函館",
  " Kyoto",
  "A|B",
  CALC,
];
const expected = {
  source: columns(
    "B1",
    left,
    nonempty,
    ["Tokyo", "Osaka", "Sendai", "Kobe", "X", "001", "M", "alpha", "函館", " Kyoto", "A", CALC],
    [...records.slice(0, 6), "", "alpha", ...records.slice(8, 12)],
    [...nonempty.slice(0, 11), "missing"],
    [12, 1, 12, 1, "001", "001", "001", "", "err", "err", left.join("|"), "bad"],
  ),
  matrix: {
    ...columns("B1", ["a", "q", "s"], ["x", "", "u"]),
    D1: "Tokyo",
    E1: "Osaka",
    F1: "Sendai",
    G1: "Kobe",
    D3: "Tokyo",
    E3: "A",
    F3: "001",
    D5: "A",
    E5: "B",
    D6: "C",
    E6: 99,
    ...columns("B6", ["a", "d", "f"], ["TOKYO", "OSAKA", "SENDAI", "KOBE"]),
    ...columns("D8", left.slice(0, 4), ["T", "Osaka", "Sendai", "K"], left.slice(0, 3), [3, 2, 4, 4]),
    B13: "Tokyo|Osaka|Sendai|Kobe",
    B14: 4,
    B15: 1,
  },
  errors: {
    ...columns(
      "B1",
      ["aa", DIV, "cc"],
      ["aa", CALC, "cc"],
      [CALC, "AB", "X"],
      [CALC, DIV, "bbb"],
      [DIV],
      [DIV],
      left.slice(0, 3),
    ),
    ...columns(
      "B5",
      [...records.slice(0, 4), ","],
      [...records.slice(0, 4), ","],
      ["123", "TRUE", "FALSE", "007", "a"],
      ["a", "d", "e"],
      ["a", "b", "d"],
      ["%", "z"],
    ),
    ...columns("B11", [3, 3, "AB", "X", "cc"]),
  },
  single: {
    ...columns("B1", Array(6).fill("Tokyo"), ["A"], ["001"], [3, 1, 1, 3, 1, 3, 2, 2, 2, 2, 2, 2, 2]),
    C4: "A",
    D4: "001",
    C6: "A",
    D6: "001",
    B7: "Osaka",
    C7: "B",
    D7: "002",
    B8: "a",
    C8: "b",
    B9: "c",
    C9: 99,
    B10: "a",
    C10: "b",
    B11: "c",
    C11: false,
    B12: "a",
    C12: "b",
    B13: "c",
    C13: DIV,
  },
  control: {
    ...columns("B1", left, left),
    D1: "Tokyo",
    E1: "A",
    F1: "001",
    D3: "a",
    E3: "b",
    D4: "c",
    E4: "d",
    D6: "001",
    E6: "AB",
  },
};
const refs = {
  source: ["B1:B12", "C1:C12", "D1:D12", "E1:E12", "F1:F12"],
  matrix: ["B1:C3", "D1:G1", "D3:F3", "D5:E6", "B6:B8", "C6:C9", "D8:D11", "E8:E11", "F8:F10"],
  errors: [
    "B1:B3",
    "C1:C3",
    "D1:D3",
    "E1:E3",
    "F1:F1",
    "G1:G1",
    "H1:H3",
    "B5:B9",
    "C5:C9",
    "D5:D9",
    "E5:E7",
    "F5:F7",
    "G5:G6",
  ],
  single: ["B1:D1", "B2:B2", "B3:B3", "B4:D4", "B5:B5", "B6:D7", "B8:C9", "B10:C11", "B12:C13"],
  control: ["B1:B12", "D1:F1", "D3:E4", "D6:E6"],
};
function resized(n) {
  const data = n ? columns("B1", left.slice(0, n), nonempty.slice(0, n)) : { B1: CALC, C1: CALC };
  return {
    ...data,
    ...columns("E1", [
      n || -1,
      n ? left.slice(0, n).join("|") : "fail",
      n >= 3 ? "Sendai" : 0,
      n >= 3 ? "Sendai" : 0,
      n ? 1 : -1,
      0,
      n || -1,
      n ? 1 : -1,
      n ? nonempty.slice(0, n).join("|") : "fail",
      n >= 5 ? "" : 0,
      n >= 5 ? "X" : 0,
    ]),
  };
}
function verify(cells, want, forms, ranges) {
  for (const [key, value] of Object.entries(want)) saved(cells, key, value, !!forms[key]);
  for (const [k, f] of Object.entries(forms)) {
    assert.doesNotMatch(cells[k].f, /CWSSPILL|CWSMATRIX/);
    if (f.includes("TEXTSPLIT(")) assert.match(cells[k].f, /_xlfn\.TEXTSPLIT\(/);
  }
  assert.deepEqual(
    Object.values(cells)
      .map((c) => c.ref)
      .filter(Boolean)
      .sort(),
    [...ranges].sort(),
  );
}
for (const name of ["source", "matrix", "errors", "single"]) {
  test("TEXTSPLIT preserves array dimensions, values and cell types: " + name, async (t) => {
    const forms = fixtures[name];
    const e = await openEditor(t, () => make(forms), "split-" + name);
    await e.cycle(expected[name], (cells) => verify(cells, expected[name], forms, refs[name]));
  });
}
test("TEXTSPLIT respects source identity through resizing, undo, failure and recovery", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 4 }), "split-resize");
  for (const [index, n] of [4, 2, 1, 5, 0, 4].entries()) {
    if (index) await e.edit("D1", String(n));
    if (n === 1) {
      await e.display(resized(1));
      await press(e, "Control+z");
      await e.display(resized(2));
      await press(e, "Control+y");
    }
    await e.cycle(resized(n), (cells) => {
      verify(cells, resized(n), resize, ["B1:B" + (n || 1), "C1:C" + (n || 1)]);
      for (let i = Math.max(n + 1, 2); i <= 6; i++)
        for (const c of ["B", "C"]) assert.equal(cells[c + i]?.v, undefined);
    });
  }
});
test("a spill obstacle survives a failed expansion, undo and retry", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 2, B3: "reserved" }), "split-obstacle");
  await e.edit("D1", "4");
  await e.display({ B1: "#SPILL!", B3: "reserved", C4: "Kobe", E1: -1, E3: "reserved" });
  await press(e, "Control+z");
  await e.display({ B1: "Tokyo", B2: "Osaka", B3: "reserved", E1: 2 });
  await e.sel("B3");
  await press(e, "Delete");
  await e.edit("D1", "4");
  await e.cycle(resized(4), (cells) => verify(cells, resized(4), resize, ["B1:B4", "C1:C4"]));
});
test("TEXTSPLIT updates downstream spills after source edits and isolates one error", async (t) => {
  const forms = {
    B1: 'TEXTSPLIT(A1:A4,",")',
    C1: 'TEXTSPLIT(B1#,"o")',
    D1: 'IFERROR(C2,"err")',
    D2: "ROWS(B1#)",
    D3: "ROWS(C1#)",
  };
  const e = await openEditor(t, () => make(forms), "split-edit");
  for (const [v, b, c] of [
    ["=1/0", DIV, DIV],
    ["Sapporo,Z,38", "Sapporo", "Sapp"],
  ]) {
    await e.edit("A2", v);
    const want = columns(
      "B1",
      ["Tokyo", b, "Sendai", "Kobe"],
      ["T", c, "Sendai", "K"],
      [c === DIV ? "err" : c, 4, 4],
    );
    await e.cycle(want, (cells) => verify(cells, want, forms, ["B1:B4", "C1:C4"]));
  }
});

test("array projection and scalar splitting agree across blank, case and delimiter options", () => {
  const data = [
    ["A|B,C", "||;x,y", ";c", "AxbX", "a..b", "|,|", ";|;;"],
    ["", "x", "A|!|B", "𠮷|城", "001", 0, true],
    [";b|A", ";Z,x", "a;b;c", ";;,;;", "----", "品；,番", new CellError(ErrorType.DIV_BY_ZERO)],
  ];
  for (const col of [",", ["|", ","], "x", ["|!|", "|"], undefined])
    for (const line of [";", [";", "；"], undefined])
      for (const skip of [true, false])
        for (const mode of [1, 0]) {
          if (!line && !col) continue;
          const options = [col, line, skip, mode, 99];
          const first = data.map((row) => row.map((s) => textSplitFormulaMatrix(s, ...options)[0][0]));
          assert.deepEqual(textSplitFormulaMatrix(data, ...options), first);
          assert.deepEqual(textSplitFormulaMatrix(SimpleRangeValue.onlyValues(data), ...options), first);
        }
  const huge = Object.create(SimpleRangeValue.prototype, {
    height: { value: () => 1048576 },
    width: { value: () => 2 },
    data: {
      get() {
        throw Error("oversized input was read");
      },
    },
  });
  assert.equal(textSplitFormulaMatrix(huge, ",")[0][0].type, ErrorType.SPILL);
});
test("a missing spill value and a changed master trigger the save warning and cancellation keeps the workbook", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 4 }), "split-loss");
  const check = (cells) => verify(cells, resized(4), resize, ["B1:B4", "C1:C4"]);
  await e.cycle(resized(4), async (cells, { zip }) => {
    check(cells);
    // Remove the whole child from the file before the audit batches its XML.
    const path = "xl/worksheets/sheet1.xml";
    const xml = await zip.file(path).async("text");
    const audit = async () => {
      const losses = [];
      const master = { row: 1, col: 2, formula: "=" + resize.B1 };
      await verifyValueSemantics(
        zip,
        { sheets: [{ name: "Sales", cells: { "1:2": master } }] },
        (_, msg) => losses.push(msg),
        {
          columnName: (i) => String.fromCharCode(64 + i),
          spillFor: () => left.slice(0, 4).map((v) => [v]),
          errorCode: () => null,
        },
        (s) => new JSDOM(s, { contentType: "text/xml" }).window.document.documentElement,
      );
      return losses;
    };
    assert.deepEqual(await audit(), []);
    zip.file(path, xml.replace(/<c r="B3"[^>]*>.*?<\/c>/, ""));
    assert.deepEqual(await audit(), ["Sales!B3 / array member"]);
  });
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.restoreParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      doc.querySelector('c[r="B1"] f[ref="B1:B4"]')?.setAttribute("ref", "B1:B1");
      doc.querySelector('c[r="C3"] v')?.remove();
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 1);
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!B1.*array B1:B4/);
  assert.match(warning, /Sales!C3.*array value/);
  await e.p.evaluate(() => window.restoreParser());
  await e.cycle(resized(4), check);
});
// Calc can repeat the first source value across an array. Recompute the
// complete set of row controls as well as genuine scalar TEXTSPLIT spills.
test("independent recalculation clears formula caches and every derived field", async (t) => {
  const forms = fixtures.control,
    want = expected.control;
  const e = await openEditor(t, () => make(forms), "split-control");
  const runs = [];
  await e.cycle(want, async (cells, { zip }) => {
    verify(cells, want, forms, refs.control);
    const path = "xl/worksheets/sheet1.xml";
    const followers = Object.keys(want).filter((k) => !forms[k]);
    const fields = new RegExp('<c\\b[^>]*\\br="(?:' + followers.join("|") + ')"[^>]*>.*?</c>', "gs");
    const xml = await zip.file(path).async("text");
    assert.equal(xml.match(fields)?.length, followers.length);
    zip.file(path, xml.replace(fields, ""));
    runs.push({
      zip,
      values: Object.fromEntries(Object.keys(forms).map((k) => [k, want[k]])),
      verify(rebuilt) {
        for (const k of followers.filter((k) => !k.startsWith("B"))) {
          assert.equal(rebuilt[k]?.v, want[k], k);
          assert.equal(rebuilt[k]?.t, "str", k);
        }
      },
    });
  });
  await recalculate(runs);
});
