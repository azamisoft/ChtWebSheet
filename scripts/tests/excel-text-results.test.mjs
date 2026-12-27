import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { column, openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const groups = {
  D: [
    "TEXTJOIN(B1:B2,TRUE,A1:A6)",
    'TEXTJOIN({",",";"},TRUE,A1:A6)',
    "TEXTJOIN(B1:B2,FALSE,A1:A6)",
    'TEXTJOIN("|",FALSE,A1:A6)',
    'TEXTJOIN("|",TRUE,A1:A6)',
    "TEXTJOIN(A2,TRUE,A1:A4)",
    'TEXTJOIN("-",TRUE,A1:A7)',
    'TEXTJOIN(B1:B2,TRUE,"ab","","cd","ef","gh")',
    'TEXTJOIN("",TRUE,A1:A4)',
    'TEXTJOIN(B1:B3,FALSE,"",1,2,3,"")',
    'TEXTJOIN(B1:B2,TRUE,"one")',
    'TEXTJOIN(",",TRUE,0.1+0.2,TRUE,FALSE)',
    'TEXTJOIN("",TRUE,A7,A8)',
    'TEXTJOIN({"/","+"},FALSE,A1:A2,A3:A4)',
  ],
  E: [
    "VALUETOTEXT(A7)",
    "VALUETOTEXT(A8,1)",
    "VALUETOTEXT(A9,0)",
    "VALUETOTEXT(A1,1)",
    "VALUETOTEXT(A3,1)",
    "ARRAYTOTEXT(A1:A4,1)",
    "ARRAYTOTEXT(A1:A4)",
    "ARRAYTOTEXT(A7:A9,0)",
    "ARRAYTOTEXT(A7,1)",
    "ARRAYTOTEXT(A9)",
    "VALUETOTEXT(A10)",
    "VALUETOTEXT(A1,0.5)",
    "VALUETOTEXT(A1,2)",
    "VALUETOTEXT(A1:A3)",
  ],
  F: [
    'IFERROR(VALUETOTEXT(A7),"caught")',
    "TYPE(VALUETOTEXT(A7))",
    "TYPE(ARRAYTOTEXT(A7,1))",
    'IFERROR(ARRAYTOTEXT(A7),"caught")',
    'A1&"!"',
    "CONCAT(A1:A4)",
    'A10&"!"',
    'CONCAT(A10,"!")',
    'CONCATENATE(A10,"!")',
    "ARRAYTOTEXT(A10)",
    "CONCAT(A1:A7)",
    'IFERROR(TEXTJOIN("",TRUE,A7),"err")',
    "ISLOGICAL(A3)",
    "COUNT(A1:A6)",
  ],
  G: [
    'LEN(CONCAT(REPT("a",32766),"b"))',
    'LEN(CONCAT(REPT("a",32767),"b"))',
    'LEN(CONCATENATE(REPT("a",32767),"b"))',
    'LEN(REPT("a",32767)&"b")',
    'LEN(TEXTJOIN(",",TRUE,REPT("a",32766),"b"))',
    'LEN(ARRAYTOTEXT(REPT("a",32766),1))',
    'LEN(VALUETOTEXT(REPT("a",32766),1))',
    'LEN(REPT("a",32768))',
    'LEN(REPT("x",2.8))',
    'LEN(TEXTJOIN("-",FALSE,A:A))',
    'LEN(CONCAT(REPT("a",32767),"",A7))',
    "LEN(CONCAT(1,A7,A8))",
    "LEN(TEXTJOIN(B1:B2,TRUE,A1:A6))",
    'LEN(SUBSTITUTE(REPT("x",201),"x",REPT("a",170)))',
  ],
  H: [
    'IFERROR(LEN(CONCAT(REPT("a",32767),"b")),-1)',
    'IFERROR(LEN(TEXTJOIN(",",TRUE,REPT("a",32766),"b")),-1)',
    'IFERROR(LEN(REPT("a",32767)&"b"),-1)',
    'LEN(TEXTJOIN(",",FALSE,B:B))',
    'LEN(TEXTJOIN("",FALSE,B:B))',
    'LEN(TEXTJOIN(",",TRUE,B:B))',
    'TEXTJOIN(",",TRUE,B:B)',
    'TEXTJOIN("-",TRUE,A1:A4,NA())',
    'TEXTJOIN({",",";"},TRUE,A1:A4,NA())',
    'LEN(REPLACE(REPT("x",32767),1,0,"!"))',
    'LEN(REPT("a",0.5))',
    'LEN(REPT("a",-0.1))',
    "ARRAYTOTEXT(A5:A6,1)",
    "ARRAYTOTEXT(A5:A6)",
  ],
};

async function fixture() {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales");
  const put = (a, f) => {
    s.getCell(a).value = { formula: f };
  };
  [true, false, "true", 12].forEach((x, i) => (s.getCell("A" + (i + 1)).value = x));
  [",", ";", "-"].forEach((x, i) => (s.getCell("B" + (i + 1)).value = x));
  for (const [k, f] of Object.entries({
    A6: '""',
    A7: "NA()",
    A8: 'VALUE("BAD")',
    A9: "1/0",
    A10: "0.1+0.2",
  }))
    put(k, f);
  for (const [c, fs] of Object.entries(groups)) fs.forEach((f, i) => put(c + (i + 1), f));

  return w.xlsx.writeBuffer();
}
// Strings that look like errors must stay strings. The editor helper
// normally expects a leading # to mean an Excel error.
function textResult(cells, address, value, formula = true) {
  const cell = cells[address];
  assert.equal(cell.t, formula ? "str" : "s", address + " text type");
  assert.equal(!!cell.f, formula, address + " formula");
  assert.equal(cell.v, value, address + " value");
}

function expected(edited) {
  const second = edited ? "TRUE" : "FALSE";
  const sep = edited ? "/" : ";";
  const csv = "TRUE," + second + sep + "true,12";
  const words = "TRUE" + second + "true12";
  const fail = "#VALUE!",
    na = "#N/A";
  return {
    ...column("D", [
      csv,
      "TRUE," + second + ";true,12",
      csv + sep + ",",
      "TRUE|" + second + "|true|12||",
      "TRUE|" + second + "|true|12",
      "TRUE" + second + second + second + "true" + second + "12",
      na,
      "ab,cd" + sep + "ef,gh",
      words,
      ",1" + sep + "2-3,",
      "one",
      "0.3,TRUE,FALSE",
      na,
      "TRUE/" + second + "+true/12",
    ]),
    ...column("E", [
      na,
      fail,
      "#DIV/0!",
      "TRUE",
      '"true"',
      "{TRUE;" + second + ';"true";12}',
      "TRUE, " + second + ", true, 12",
      "#N/A, #VALUE!, #DIV/0!",
      "{#N/A}",
      "#DIV/0!",
      "0.3",
      fail,
      fail,
      "TRUE",
      second,
      "true",
    ]),
    ...column("F", [na, 2, 2, na, "TRUE!", words, "0.3!", "0.3!", "0.3!", "0.3", na, "err", false, 1]),
    ...column("G", [32767, fail, fail, fail, fail, fail, fail, fail, 2, na, na, na, csv.length, fail]),
    ...column("H", [-1, -1, -1, fail, 3, 5, ",," + sep + ",-", na, na, fail, 0, fail, '{;""}', ", "]),
  };
}

test("Text conversion / errors as text, delimiter cycles, precision and overflow across edits", async (t) => {
  const e = await openEditor(t, fixture, "text-cycles");
  const independent = [];
  for (const edited of [false, true]) {
    if (edited) {
      await e.edit("B2", "/");
      await e.edit("A2", "TRUE");
    }
    const grid = expected(edited);
    await e.cycle(grid, (cells, { zip }) => {
      for (const [a, x] of Object.entries(grid)) {
        if (["E1", "E2", "E3", "E8", "E10", "F1", "F4", "E15", "E16"].includes(a))
          textResult(cells, a, x, !["E15", "E16"].includes(a));
        else saved(cells, a, x);
      }
      assert.equal(cells.E14.ref, "E14:E16");
      assert.equal(cells.D1.ref, null);
      assert.equal(cells.D1.f, "_xlfn.TEXTJOIN(B1:B2,TRUE,A1:A6)");
      // Calc currently treats logical values as numbers in concatenations,
      // does not implement all converters and has a different text limit.
      const keys = [
        "D7",
        "D8",
        "D10",
        "D11",
        "D13",
        "F7",
        "F8",
        "F9",
        "F11",
        "F12",
        "F13",
        "G1",
        "G9",
        "G10",
        "G11",
        "G12",
        "H5",
        "H6",
        "H7",
        "H8",
        "H9",
        "H11",
        "H12",
      ];
      independent.push({ zip, values: Object.fromEntries(keys.map((k) => [k, grid[k]])) });
    });
  }
  await recalculate(independent);
});

async function sample(values, formulas) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales");
  for (const [k, v] of Object.entries(values)) s.getCell(k).value = v;
  for (const [k, formula] of Object.entries(formulas)) s.getCell(k).value = { formula };
  return w.xlsx.writeBuffer();
}

test("Text conversion / blocked array, recovery and dependent joins", async (t) => {
  const e = await openEditor(
    t,
    () =>
      sample(
        { A1: 'Part "X"', A2: false, B2: "occupied", A4: 12 },
        {
          A3: "NA()",
          B1: "VALUETOTEXT(A1:A4,1)",
          C1: 'TEXTJOIN("|",TRUE,B1#)',
          D1: "ISTEXT(B3)",
          E1: 'IFERROR(B3,"caught")',
        },
      ),
    "text-recover",
  );
  await e.display({ B1: "#SPILL!", B2: "occupied" });
  await e.sel("B2");
  await press(e, "Delete");
  for (const edited of [false, true]) {
    if (edited) await e.edit("A2", "TRUE");
    const label = edited ? "TRUE" : "FALSE";
    const result = ['"Part ""X"""', label, "#N/A", "12"];
    await e.cycle({ ...column("B", result), C1: result.join("|"), D1: true, E1: "#N/A" }, (cells) => {
      assert.equal(cells.B1.ref, "B1:B4");
      result.forEach((v, i) => textResult(cells, "B" + (i + 1), v, i === 0));
      saved(cells, "C1", result.join("|"));
      saved(cells, "D1", true);
      textResult(cells, "E1", "#N/A");
    });
  }
});

test("Text conversion / substitutions are literal and expansions respect the cell limit", async (t) => {
  const cases = [
    ['SUBSTITUTE("aaa","a","$&")', "$&$&$&"],
    ['SUBSTITUTE("aabba","a","zz",2)', "azzbba"],
    ['SUBSTITUTE("AB","","x")', "AB"],
    ['SUBSTITUTE("aba","a","!",0)', "#VALUE!"],
    ['SUBSTITUTE("aaaa","aa","b",2)', "aab"],
    ['SUBSTITUTE("a","b","c",3)', "a"],
    ['LEN(SUBSTITUTE(REPT("a",32767),"a",REPT("A",32767)))', "#VALUE!"],
    ['LEN(REPT("a",1000000000))', "#VALUE!"],
    ['REPT("",1000000000)', ""],
    ["REPT(0.1+0.2,2)", "0.30.3"],
    ['REPLACE(0.1+0.2,2,1,",")', "0,3"],
    ['SUBSTITUTE(0.1+0.2,".","-")', "0-3"],
    ['REPLACE("abc",2,0,"!")', "a!bc"],
    ['LEN(TEXTJOIN(";",FALSE,REPT("x",32765),"z"))', 32767],
    ["LEN(ARRAYTOTEXT(B:B,1))", "#VALUE!"],
    ["LEN(ARRAYTOTEXT(B:B,0))", "#VALUE!"],
  ];
  const e = await openEditor(
    t,
    () =>
      sample(
        {},
        column(
          "A",
          cases.map((x) => x[0]),
        ),
      ),
    "text-bounds",
  );
  const grid = column(
    "A",
    cases.map((x) => x[1]),
  );
  await e.cycle(grid, (cells) => {
    for (const [k, v] of Object.entries(grid)) saved(cells, k, v);
  });
});

test("Text conversion / changing a text cache into an error requires confirmation", async (t) => {
  const e = await openEditor(t, () => sample({}, { A1: "VALUETOTEXT(NA())", B1: "TYPE(A1)" }), "text-loss");
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      doc.querySelector('c[r="A1"] f')?.parentElement.setAttribute("t", "e");
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!A1.*formula cache/);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle({ A1: "#N/A", B1: 2 }, (cells) => textResult(cells, "A1", "#N/A"));
});
