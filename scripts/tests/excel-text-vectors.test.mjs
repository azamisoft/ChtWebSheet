import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const values = [
  "Tokyo-A-001",
  "Osaka-B-002",
  "Sendai",
  "Kobe-C-004",
  "ZZ-1",
  "-D-",
  "X",
  "HK-E-7",
  "名古屋-F-008",
  "Office-G-009",
  "函館",
  "Niigata-Z-11",
];
const cases = {
  list: {
    B1: 'TEXTBEFORE(A1:A12,"-",1,0,0,"none")',
    C1: 'TEXTAFTER(A1:A12,"-",-1,0,1)',
    D1: 'TEXTBEFORE(A1:A12,"-",1,0,0,A1:A12)',
    E1: 'TEXTAFTER(A1:A12,"-",2,0,0,99)',
    F1: 'TEXTAFTER(A1:A12,"-",2,0,0,FALSE)',
    G1: 'TEXTBEFORE(TEXTAFTER(A1:A12,"-",1,0,0,"x"),"-",1,0,0,"skip")',
    H1: 'IFNA(TEXTAFTER(A1:A12,"-"),"no")',
  },
  ranges: {
    B1: 'TEXTBEFORE(A1:A4,"-")',
    C1: 'TEXTAFTER(A1:A4,"-")',
    D1: 'TEXTBEFORE(A1:A4,{"-","e"})',
    E1: 'TEXTAFTER(A1:A4,"-",{1;2;1;-1},0,0,0)',
    F1: 'TEXTBEFORE(A1:A4,"-",{1,-1},0,0,"no")',
    H1: 'TEXTAFTER(UPPER(A1:A4),"-",-1,0,1)',
    B6: 'TEXTJOIN("|",FALSE,TEXTBEFORE(A1:A4,"-",1,0,0,"?"))',
    B7: 'ROWS(TEXTAFTER(A1:A4,"-"))',
    B8: "IFERROR(ROWS(B1#),-1)",
    B9: "IFERROR(COLUMNS(F1#),-1)",
    B10: 'IFERROR(TEXTJOIN("|",FALSE,H1#),"bad")',
    B11: 'IFERROR(B3,"missing")',
    B12: 'IFERROR(C3,"missing")',
    C6: 'TEXTBEFORE(A1:A4,"-",1,0,0,{1;2;3;4})',
    D6: 'TEXTAFTER({"A-1","B-2";"Z","D-4"},"-",1,0,0,FALSE)',
    F6: 'TEXTAFTER(A1:A4,"-",{1;2},0,0,"nf")',
    G6: 'TEXTBEFORE(A1,"-",{1;2})',
  },
  types: {
    B1: 'TEXTBEFORE(A3,"-",1,0,0,99)',
    B2: 'TEXTAFTER(A3,"-",1,0,0,FALSE)',
    B3: 'TEXTBEFORE(A3,"-",1,0,0,1/0)',
    B4: 'TEXTAFTER(A1,"-",1,0,0,1/0)',
    B5: 'TEXTAFTER(A3,"-",1,0,0,A1)',
    B6: 'TEXTBEFORE(A1,"-",0)',
    B7: 'TEXTAFTER(A1,"-",,1)',
    B8: 'TEXTAFTER(A1,"-",-1,0,1)',
    B9: 'TEXTBEFORE(A1,"-",-1,0,1)',
    B10: 'TEXTAFTER(A1,"-",-3,0,1)',
    B11: 'TEXTBEFORE(A1,"-",-3,0,1)',
    B12: 'TEXTAFTER(A1,"-",-4,0,1,"miss")',
  },
};
for (let n = 1; n <= 12; n++)
  for (const [col, ex] of Object.entries({
    C: "TYPE(@)",
    D: "ISNUMBER(@)",
    E: "ISLOGICAL(@)",
    F: "ISTEXT(@)",
    G: 'IFERROR(@&"!","error")',
  }))
    cases.types[col + n] = ex.replace("@", "B" + n);
const NA = "#N/A",
  VALUE = "#VALUE!",
  DIV = "#DIV/0!";
function columns(first, start, ...data) {
  return Object.fromEntries(
    data.flatMap((col, i) =>
      col.map((v, j) => [String.fromCharCode(first.charCodeAt(0) + i) + (start + j), v]),
    ),
  );
}
const suffix = ["001", "002", "Sendai", "004", "1", "", "X", "7", "008", "009", "函館", "11"];
const typeValues = [
  99,
  false,
  DIV,
  "A-001",
  values[0],
  VALUE,
  "A-001",
  "001",
  "Tokyo-A",
  values[0],
  "",
  "miss",
];
const types = [1, 4, 16, 2, 2, 16, 2, 2, 2, 2, 2, 2];
const expected = {
  list: columns(
    "B",
    1,
    ["Tokyo", "Osaka", "none", "Kobe", "ZZ", "", "none", "HK", "名古屋", "Office", "none", "Niigata"],
    suffix,
    ["Tokyo", "Osaka", "Sendai", "Kobe", "ZZ", "", "X", "HK", "名古屋", "Office", "函館", "Niigata"],
    ["001", "002", 99, "004", 99, "", VALUE, "7", "008", "009", 99, "11"],
    ["001", "002", false, "004", false, "", VALUE, "7", "008", "009", false, "11"],
    ["A", "B", "skip", "C", "skip", "D", "skip", "E", "F", "G", "skip", "Z"],
    ["A-001", "B-002", "no", "C-004", "1", "D-", "no", "E-7", "F-008", "G-009", "no", "Z-11"],
  ),
  ranges: {
    ...columns(
      "B",
      1,
      ["Tokyo", "Osaka", NA, "Kobe"],
      ["A-001", "B-002", NA, "C-004"],
      ["Tokyo", "Osaka", "S", "Kob"],
      ["A-001", "002", 0, "004"],
      ["Tokyo", "Osaka", "no", "Kobe"],
      ["Tokyo-A", "Osaka-B", "no", "Kobe-C"],
      ["001", "002", "SENDAI", "004"],
    ),
    ...columns(
      "B",
      6,
      ["Tokyo|Osaka|?|Kobe", 4, 4, 2, "001|002|SENDAI|004", "missing", "missing"],
      ["Tokyo", "Osaka", 3, "Kobe"],
      ["1", false],
      ["2", "4"],
      ["A-001", "002", NA, NA],
      ["Tokyo", "Tokyo-A"],
    ),
  },
  types: columns(
    "B",
    1,
    typeValues,
    types,
    types.map((n) => n === 1),
    types.map((n) => n === 4),
    types.map((n) => n === 2),
    [
      "99!",
      "FALSE!",
      "error",
      "A-001!",
      values[0] + "!",
      "error",
      "A-001!",
      "001!",
      "Tokyo-A!",
      values[0] + "!",
      "!",
      "miss!",
    ],
  ),
};
const refs = {
  list: Object.fromEntries([..."BCDEFGH"].map((c) => [c + "1", c + "1:" + c + "12"])),
  ranges: {
    B1: "B1:B4",
    C1: "C1:C4",
    D1: "D1:D4",
    E1: "E1:E4",
    F1: "F1:G4",
    H1: "H1:H4",
    C6: "C6:C9",
    D6: "D6:E7",
    F6: "F6:F9",
    G6: "G6:G7",
  },
  types: {},
};
async function make(forms, extra = {}) {
  const b = new Excel.Workbook(),
    s = b.addWorksheet("Sales");
  values.forEach((x, i) => (s.getCell("A" + (i + 1)).value = x));
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = { formula: f.replace(/\b(TEXTAFTER|TEXTBEFORE|TEXTJOIN|TAKE)\(/g, "_xlfn.$1(") };
  return b.xlsx.writeBuffer();
}
function verify(cells, want, forms) {
  for (const [k, v] of Object.entries(want)) {
    saved(cells, k, v, !!forms[k]);
    if (forms[k]) assert.doesNotMatch(cells[k].f, /CWSMATRIX|CWSSPILL/);
  }
}
for (const [name, forms] of Object.entries(cases)) {
  test("text extraction keeps worksheet shape and cached types: " + name, async (t) => {
    const e = await openEditor(t, () => make(forms), "text-" + name);
    await e.cycle(expected[name], (cells) => {
      verify(cells, expected[name], forms);
      for (const k of Object.keys(forms)) assert.equal(cells[k].ref, refs[name][k] ?? null, k);
    });
  });
}
const resize = {
  B1: 'TEXTAFTER(TAKE(A1:A6,D1),"-",-1,0,1)',
  C1: 'TEXTBEFORE(TAKE(A1:A6,D1),"-",1,0,0,"none")',
  E1: "IFERROR(ROWS(B1#),-1)",
  E2: 'IFERROR(TEXTJOIN("|",FALSE,B1#),"fail")',
  E3: "B3",
  E4: "C3",
  E5: "IFERROR(COLUMNS(C1#),-1)",
  E6: "B6",
  E7: 'IFERROR(ROWS(TEXTAFTER(TAKE(A1:A6,D1),"-",-1,0,1)),-1)',
};
function resized(n) {
  const sources = columns("B", 1, suffix.slice(0, n), ["Tokyo", "Osaka", "none", "Kobe", "ZZ"].slice(0, n));
  return {
    ...(n ? sources : { B1: "#CALC!", C1: "#CALC!" }),
    E1: n || -1,
    E2: n ? suffix.slice(0, n).join("|") : "fail",
    E3: n >= 3 ? "Sendai" : 0,
    E4: n >= 3 ? "none" : 0,
    E5: n ? 1 : -1,
    E6: 0,
    E7: n || -1,
  };
}
test("resize, undo and recover through a one-cell text spill and a failed master", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 4 }), "text-resize");
  for (const [step, n] of [4, 2, 1, 5, 0, 4].entries()) {
    if (step) await e.edit("D1", String(n));
    if (n === 1) {
      await e.display(resized(1));
      await press(e, "Control+z");
      await e.display(resized(2));
      await press(e, "Control+y");
    }
    await e.cycle(resized(n), (cells) => {
      verify(cells, resized(n), resize);
      for (const col of ["B", "C"]) {
        assert.equal(cells[col + 1].ref, col + "1:" + col + (n || 1));
        for (let i = Math.max(2, n + 1); i <= 6; i++) assert.equal(cells[col + i]?.v, undefined, col + i);
      }
    });
  }
});
test("a delimiter list or unused fallback does not create a spill on scalar hits", async (t) => {
  const forms = {
    B1: 'TEXTBEFORE(A1,{"-","x"})',
    B2: 'TEXTAFTER(A1,"-",1,0,0,A1:A3)',
    B3: 'TEXTAFTER(A1,"-",1,0,0,1/0)',
    C1: "IFERROR(ROWS(B1#),-1)",
    C2: "IFERROR(ROWS(B2#),-1)",
  };
  const e = await openEditor(t, () => make(forms), "text-scalar");
  const want = { B1: "Tokyo", B2: "A-001", B3: "A-001", C1: -1, C2: -1 };
  await e.cycle(want, (cells) => {
    verify(cells, want, forms);
    for (const key of Object.keys(forms)) assert.equal(cells[key].ref, null);
  });
});
test("errors are local to their element and dependent references follow edits", async (t) => {
  const forms = {
    B1: 'TEXTAFTER(A1:A4,"-",1,0,0,1/0)',
    C1: 'TEXTBEFORE(A1:A4,"-",1,0,0,"none")',
    D1: "IFERROR(B2,0)",
    D2: "IFERROR(C2,0)",
    D3: "ROWS(B1#)",
  };
  const e = await openEditor(t, () => make(forms), "text-error");
  for (const [value, after, before] of [
    ["=1/0", DIV, DIV],
    ["札幌-A-02", "A-02", "札幌"],
  ]) {
    await e.edit("A2", value);
    const want = {
      ...columns("B", 1, ["A-001", after, DIV, "C-004"], ["Tokyo", before, "none", "Kobe"]),
      D1: after === DIV ? 0 : after,
      D2: before === DIV ? 0 : before,
      D3: 4,
    };
    await e.cycle(want, (cells) => verify(cells, want, forms));
  }
});
test("a blocked text spill respects existing data and can grow after undo", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 2, B3: "reserved" }), "text-blocked");
  await e.edit("D1", "4");
  await e.display({ B1: "#SPILL!", B3: "reserved", E1: -1, E3: "reserved", C4: "Kobe" });
  await press(e, "Control+z");
  await e.display({ B1: "001", B2: "002", B3: "reserved", E1: 2 });
  await e.sel("B3");
  await press(e, "Delete");
  await e.edit("D1", "4");
  await e.cycle(resized(4), (cells) => verify(cells, resized(4), resize));
});
test("a damaged exported text array cannot silently pass the save audit", async (t) => {
  const e = await openEditor(t, () => make(resize, { D1: 4 }), "text-fault");
  await e.cycle(resized(4), (cells) => assert.equal(cells.B1.ref, "B1:B4"));
  await e.edit("D1", "0");
  await e.display(resized(0));
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const f = doc.querySelector('c[r="B1"] f[ref="B1:B1"]');
      if (f) {
        f.removeAttribute("ref");
        f.parentElement.querySelector("v").textContent = "#VALUE!";
      }
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 1);
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!B1.*array B1:B1/);
  assert.match(warning, /Sales!B1.*formula cache/);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle(resized(0), (cells) => verify(cells, resized(0), resize));
});
// Some Calc versions repeat the first entry of a TEXTBEFORE/AFTER array.
// Calculate each row independently via legacy functions in the same file.
test("independent recalculation checks every row without cached results", async (t) => {
  const forms = { B1: 'TEXTBEFORE(A1:A12,"-",1,0,0,"none")', C1: 'TEXTAFTER(A1:A12,"-",1,0,0,"no")' };
  const check = {};
  for (let i = 1; i <= 12; i++) {
    forms["D" + i] = "IFERROR(LEFT(A" + i + ',FIND("-",A' + i + ')-1),"none")';
    forms["E" + i] = "IFERROR(MID(A" + i + ',FIND("-",A' + i + ")+1,LEN(A" + i + ')),"no")';
    check["D" + i] = expected.list["B" + i];
    check["E" + i] = expected.list["H" + i];
  }
  const want = { ...check };
  for (let i = 1; i <= 12; i++) {
    want["B" + i] = check["D" + i];
    want["C" + i] = check["E" + i];
  }
  const e = await openEditor(t, () => make(forms), "text-independent");
  const runs = [];
  await e.cycle(want, async (cells, { zip }) => {
    verify(cells, want, forms);
    const path = "xl/worksheets/sheet1.xml";
    const xml = (await zip.file(path).async("text")).replace(
      /<c\b[^>]*\br="[BC](?:[2-9]|1[0-2])"[^>]*>.*?<\/c>/g,
      "",
    );
    assert.doesNotMatch(xml, /<c\b[^>]*\br="[BC](?:[2-9]|1[0-2])"/);
    zip.file(path, xml);
    runs.push({ zip, values: { ...check, B1: want.B1, C1: want.C1 } });
  });
  await recalculate(runs);
});
