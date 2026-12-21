import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { column, openEditor, saved, inspect } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const uri = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
const ns = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
const data = [
  "甲𠮷田Z",
  "🧾税😀",
  "A📦B",
  "✈️便",
  "a*~?b",
  "か\u3099く",
  "👩‍💻X",
  "A😀😀B",
  "AB𠀋",
  "ＡＢＣ",
  "a\nB",
  "😀*b",
  "北京",
  "OK",
  "a~b",
];
const forms = {
  B: data.map((v, i) => "LEN(A" + (i + 1) + ")"),
  C: [
    'FIND("田",A1)',
    'SEARCH("z",A1)',
    'SEARCH("税",A2)',
    'FIND("B",A3)',
    'SEARCH("b",A3)',
    'FIND("便",A4)',
    'FIND("X",A7)',
    'FIND("😀",A8,3)',
    'FIND("B",A8)',
    'SEARCH("?b",A3)',
    'SEARCH("?b",A11)',
    'SEARCH("a?b",A11)',
    'SEARCH("~*",A12)',
    'SEARCH("~~",A15)',
    'SEARCH("~?",A5)',
  ],
  D: [
    "MID(A1,2,1)",
    "MID(A1,3,1)",
    "LEFT(A2,1)",
    "RIGHT(A2,1)",
    "MID(A3,2,1)",
    "MID(A4,2,1)",
    "MID(A7,2,1)",
    "MID(A7,3,1)",
    "LEFT(A1,2)",
    "RIGHT(A9,1)",
    "MID(A8,3,1)",
    "MID(A2,2,1)",
    "MID(A1,2,2)",
    "RIGHT(A3,2)",
    "LEFT(A8,2)",
  ],
  E: [
    'REPLACE(A1,2,1,"吉")',
    'REPLACE(A1,3,1,"町")',
    'REPLACE(A2,1,1,"領")',
    'REPLACE(A2,3,0,"込")',
    'REPLACE(A3,2,1,"+")',
    'REPLACE(A4,2,1,"")',
    'REPLACE(A7,2,1,"-")',
    'REPLACE(A8,3,2,"Z")',
    'REPLACE(A8,4,1,".")',
    'REPLACE(A9,3,1,"漢")',
    'REPLACE(A1,99,2,"!")',
    'REPLACE(A1,1,99,"new")',
    'REPLACE("abc",2.8,1.2,"X")',
    'REPLACE(A1,0,1,"X")',
    'REPLACE(A1,2,-1,"X")',
  ],
  F: [
    "LEN(UNICHAR(128512))",
    "UNICODE(UNICHAR(128512))",
    "UNICHAR(55296)",
    "UNICHAR(57343)",
    "UNICHAR(0)",
    "UNICHAR(1114112)",
    'UNICODE("")',
    "UNICODE(MID(A1,2,1))",
    "UNICODE(LEFT(A2,1))",
    "UNICODE(RIGHT(A9,1))",
    'IFNA(UNICHAR(55296),"bad")',
    'IFERROR(MID(A1,0,1),"bad")',
    "LENB(A13)",
    "LEFTB(A13,2)",
    "RIGHTB(A13,2)",
  ],
  G: [
    'LEFT("abc",1.9)',
    'RIGHT("abc",1.9)',
    'MID("abcd",2.9,1.9)',
    'MID("abc",1,0)',
    'LEFT("abc",0)',
    'RIGHT("abc",0)',
    'MID("abc",99,1)',
    'MID("abc",0,1)',
    'LEFT("abc",-1)',
    'MID("abc",1,-1)',
    'FIND("a","aba",2.9)',
    'SEARCH("a","aba",2.9)',
    'FIND("","abc",3)',
    'SEARCH("","abc",3)',
    'SEARCH("a","abc",4)',
  ],
  H: [
    'MID(A1,FIND("田",A1),2)',
    'TEXTJOIN("|",TRUE,LEFT(A2,1),RIGHT(A2,1))',
    "LEN(MID(A1,2,2))",
    "LEN(LEFT(A1,2))",
    "LEN(RIGHT(A1,3))",
    'SEARCH("a?b",A3)',
    'SEARCH("A*b",A3)',
    'SEARCH("A??B",A3)',
    'FIND("a",A3)',
    'FIND("Z",A1,5)',
    'SEARCH("b",A3,4)',
    'LEN(REPLACE(A1,2,1,""))',
    'MID("ABCDE",2,2)',
    'LEN("Ａz東京")',
    'SEARCH("~*",A5)',
  ],
};
async function make(version) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales");
  s.columns = Array.from({ length: 8 }, () => ({ width: 13 }));
  for (const [i, v] of data.entries()) s.getCell("A" + (i + 1)).value = v;
  for (const [c, fs] of Object.entries(forms))
    fs.forEach((formula, i) => (s.getCell(c + (i + 1)).value = { formula }));
  return withVersion(w, version);
}
async function withVersion(w, version) {
  const z = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const a = "xl/workbook.xml";
  if (version !== 0)
    z.file(
      a,
      (await z.file(a).async("string")).replace(
        "</workbook>",
        '<extLst><ext uri="' +
          uri +
          '" xmlns:cv="' +
          ns +
          '"><cv:version setVersion="' +
          version +
          '" warnBelowVersion="1"/></ext></extLst></workbook>',
      ),
    );
  return z.generateAsync({ type: "nodebuffer" });
}
const fail = "#VALUE!";
function expected(version, edited) {
  const modern = version === 2;
  const glyph = edited ? "😀" : "𠮷";
  const [hh, ll] = glyph.split("");
  return {
    ...column(
      "B",
      modern ? [4, 3, 3, 3, 5, 3, 4, 4, 3, 3, 3, 3, 2, 2, 3] : [5, 5, 4, 3, 5, 3, 6, 6, 4, 3, 3, 4, 2, 2, 3],
    ),
    ...column(
      "C",
      modern ? [3, 4, 2, 3, 3, 3, 4, 3, 4, 2, 2, 1, 2, 2, 4] : [4, 5, 3, 4, 4, 3, 6, 4, 6, 3, 2, 1, 3, 2, 4],
    ),
    ...column(
      "D",
      modern
        ? [
            glyph,
            "田",
            "🧾",
            "😀",
            "📦",
            "\uFE0F",
            "\u200D",
            "💻",
            "甲" + glyph,
            "𠀋",
            "😀",
            "税",
            glyph + "田",
            "📦B",
            "A😀",
          ]
        : [
            hh,
            ll,
            "🧾"[0],
            "😀"[1],
            "📦"[0],
            "\uFE0F",
            "👩"[1],
            "\u200D",
            "甲" + hh,
            "𠀋"[1],
            "😀"[1],
            "🧾"[1],
            glyph,
            "📦"[1] + "B",
            "A" + "😀"[0],
          ],
    ),
    ...column("E", [
      "甲吉" + (modern ? "" : ll) + "田Z",
      "甲" + (modern ? glyph + "町" : hh + "町田") + "Z",
      "領" + (modern ? "" : "🧾"[1]) + "税😀",
      modern ? "🧾税込😀" : "🧾込税😀",
      "A+" + (modern ? "" : "📦"[1]) + "B",
      "✈便",
      (modern ? "👩" : "👩"[0]) + "-" + (modern ? "" : "\u200D") + "💻X",
      modern ? "A😀Z" : "A" + "😀"[0] + "Z" + "😀"[1] + "B",
      modern ? "A😀😀." : "A😀." + "😀"[1] + "B",
      "AB漢" + (modern ? "" : "𠀋"[1]),
      "甲" + glyph + "田Z!",
      "new",
      "aXc",
      fail,
      fail,
    ]),
    ...column("F", [
      modern ? 1 : 2,
      128512,
      "#N/A",
      "#N/A",
      fail,
      fail,
      fail,
      modern ? glyph.codePointAt(0) : fail,
      modern ? 129534 : fail,
      modern ? 131083 : fail,
      "bad",
      "bad",
      4,
      "北",
      "京",
    ]),
    ...column("G", ["a", "c", "b", "", "", "", "", fail, fail, fail, 3, 3, 3, 3, fail]),
    ...column("H", [
      "田Z",
      modern ? "🧾|😀" : "🧾"[0] + "|" + "😀"[1],
      2,
      2,
      3,
      modern ? 1 : fail,
      1,
      modern ? fail : 1,
      fail,
      modern ? fail : 5,
      modern ? fail : 4,
      modern ? 3 : 4,
      "BC",
      4,
      2,
    ]),
  };
}
async function assertVersion(xml, version, warn = "1") {
  const root = await xml("workbook");
  const nodes = [...root.getElementsByTagNameNS(ns, "version")];
  assert.equal(nodes.length, version ? 1 : 0);
  if (version) {
    const [node] = nodes;
    assert.equal(node.parentElement.getAttribute("uri"), uri);
    assert.equal(node.getAttribute("setVersion"), String(version));
    assert.equal(node.getAttribute("warnBelowVersion"), warn);
  }
}

test("Character compatibility / V2 and V1 positions, absent setting, edits, typed Excel caches and reopen", async (t) => {
  const e = await openEditor(t, () => make(2), "unicode");
  const independent = [];
  for (const version of [2, 1, 0]) {
    if (version !== 2) await e.open("source" + version + ".xlsx", await make(version));
    for (const edited of [false, true]) {
      if (edited) await e.edit("A1", "甲😀田Z");
      const grid = expected(version, edited);
      await e.tick();
      await e.display(grid);
      const file = await e.save();
      const { cells, xml, zip } = await inspect(file);
      await assertVersion(xml, version);
      let omitted = 0;
      for (const [key, value] of Object.entries(grid)) {
        if (typeof value === "string" && /[\uD800-\uDFFF]/u.test(value)) {
          // A V1 intermediate can contain a lone UTF-16 unit. It must not
          // be committed as U+FFFD or silently treated as a valid code point.
          assert.equal(cells[key].v, undefined, key);
          const formula = forms[key[0]][Number(key.slice(1)) - 1];
          assert.equal(cells[key].f, formula.replace(/^TEXTJOIN\(/, "_xlfn.TEXTJOIN("));
          omitted++;
        } else saved(cells, key, value);
      }
      assert.equal(omitted, version === 2 ? 0 : 21);
      if (omitted) assert.match(e.prompts.shift(), /Sales!D1/);
      assert.deepEqual(e.prompts, []);
      await e.open("v" + version + "-" + edited + ".xlsx", file);
      await e.tick();
      await e.display(grid);
      if (version === 2) {
        // Calc uses code points without a compatibility switch. Its behavior
        // differs for newlines, empty needles, invalid UNICHAR and start bounds.
        const except = new Set(["B11", "C11", "C12", "F3", "F4", "F5", "F11", "G13", "G14", "H10", "H11"]);
        const values = Object.fromEntries(Object.entries(grid).filter(([a]) => !except.has(a)));
        assert.equal(Object.keys(values).length, 94);
        independent.push({ zip, values });
      }
    }
  }
  await recalculate(independent);
});

test("Character compatibility / cancelling a lossy UTF-16 cache save preserves the edit", async (t) => {
  const e = await openEditor(t, () => make(1), "legacy-surrogate");
  await e.edit("A1", "甲😀田Z");
  await e.save("xlsx", false);
  assert.match(e.prompts.shift(), /Sales!D1/);
  assert.equal(e.downloads.length, 0);
  await e.display({ A1: "甲😀田Z", C1: 4, D13: "😀", F8: fail });
});

test("Character compatibility / corrupted version triggers a cancellable loss warning", async (t) => {
  const e = await openEditor(t, () => make(2), "version-loss");
  await e.p.evaluate((ns) => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const root = original.call(this, text, type);
      root.getElementsByTagNameNS(ns, "version")[0]?.setAttribute("setVersion", "1");
      return root;
    };
  }, ns);
  await e.save("xlsx", false);
  assert.match(e.prompts.shift(), /workbook\.xml.*compatibilityVersion/);
  assert.equal(e.downloads.length, 0);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle({ D1: "𠮷", E1: "甲吉田Z" }, (cells, { xml }) => assertVersion(xml, 2));
});

test("Character compatibility / new CWS book, HTML, Excel and opening a legacy file in the same page", async (t) => {
  const w = new Excel.Workbook();
  const s = w.addWorksheet("Sales");
  s.getCell("A1").value = "𠮷田";
  s.getCell("B1").value = { formula: "LEN(A1)" };
  s.getCell("C1").value = { formula: "RIGHT(A1,1)" };
  const e = await openEditor(t, () => w.xlsx.writeBuffer(), "switch");
  await e.cycle({ B1: 3, C1: "田" }, (cells, { xml }) => assertVersion(xml, 0));
  await e.p.click('[data-ribbon-tab="file"]');
  await e.p.click('[data-ribbon-command="new-workbook"]');
  await e.p.waitForFunction(() => document.querySelector(".sheet-tab.is-active")?.textContent === "Sheet1");
  await e.edit("A1", "𠮷田");
  await e.edit("B1", "=LEN(A1)");
  await e.edit("C1", "=LEFT(A1)");
  await e.tick();
  const expected = { A1: "𠮷田", B1: 2, C1: "𠮷" };
  await e.display(expected);
  await e.open("new.html", await e.save("html"), "Sheet1");
  await e.tick();
  await e.display(expected);
  const bytes = await e.save();
  const { cells, xml } = await inspect(bytes);
  await assertVersion(xml, 2, null);
  saved(cells, "B1", 2);
  saved(cells, "C1", "𠮷");
  await e.open("new.xlsx", bytes, "Sheet1");
  await e.tick();
  await e.display(expected);
  await e.open("legacy.xlsx", e.original);
  await e.tick();
  await e.display({ B1: 3, C1: "田" });
});

test("Character compatibility / array results, wildcards, literal punctuation and existing byte functions", async (t) => {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales");
  const inputs = ["𠮷田", "😀田", "鈴木田"];
  inputs.forEach((v, i) => (s.getCell("A" + (i + 1)).value = v));
  for (const [addr, formula] of Object.entries({
    B1: "LEN(A1:A3)",
    C1: "LEFT(A1:A3)",
    D1: "RIGHT(A1:A3)",
    E1: 'FIND("田",A1:A3)',
    F1: 'SEARCH("?田",A1:A3)',
    G1: "MID(A1:A3,2,1)",
    H1: 'REPLACE(A1:A3,1,1,"田")',
    B6: 'SEARCH("a~*?b","Aa*📦B")',
    C6: 'SEARCH("a**c?d","東京aB📦c😀d")',
    D6: 'SEARCH("*📦?","A📦B")',
    E6: 'SEARCH("~?","a?b")',
    F6: 'SEARCH("~~","𠮷~")',
    G6: 'FIND("a*","a?b")',
    H6: 'SEARCH(".[x]","あ.[X]")',
    B7: 'LENB("Aa漢字ｱ")',
    C7: 'LEFTB("東西",2)',
    D7: 'RIGHTB("東西",2)',
    E7: 'MIDB("東西",3,2)',
    F7: 'FINDB("東","a西東")',
    G7: 'SEARCHB("C","a西c")',
    H7: 'REPLACEB("東西",3,2,"京")',
  }))
    s.getCell(addr).value = { formula };
  const e = await openEditor(t, () => withVersion(w, 2), "unicode-arrays");
  for (const edited of [false, true]) {
    if (edited) await e.edit("A1", "新𠮷田");
    const grid = {
      ...column("B", [edited ? 3 : 2, 2, 3]),
      ...column("C", [edited ? "新" : "𠮷", "😀", "鈴"]),
      ...column("D", ["田", "田", "田"]),
      ...column("E", [edited ? 3 : 2, 2, 3]),
      ...column("F", [edited ? 2 : 1, 1, 2]),
      ...column("G", [edited ? "𠮷" : "田", "田", "木"]),
      ...column("H", [edited ? "田𠮷田" : "田田", "田田", "田木田"]),
      B6: 2,
      C6: 3,
      D6: 1,
      E6: 2,
      F6: 2,
      G6: fail,
      H6: 2,
      B7: 7,
      C7: "東",
      D7: "西",
      E7: "西",
      F7: 4,
      G7: 4,
      H7: "東京",
    };
    await e.cycle(grid, async (cells, { xml }) => {
      await assertVersion(xml, 2);
      for (const [key, value] of Object.entries(grid)) saved(cells, key, value, !/[23]$/.test(key));
      for (const col of "BCDEFGH") assert.equal(cells[col + "1"].ref, col + "1:" + col + "3");
    });
  }
});

test("Character compatibility / manual calculation, explicit refresh and deferred save", async (t) => {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = "甲𠮷田Z";
  sheet.getCell("B1").value = { formula: "LEN(A1)", result: 4 };
  sheet.getCell("C1").value = { formula: "MID(A1,2,1)", result: "𠮷" };
  const z = await JSZip.loadAsync(await withVersion(book, 2));
  const path = "xl/workbook.xml";
  z.file(
    path,
    (await z.file(path).async("text")).replace("<calcPr ", '<calcPr calcMode="manual" calcOnSave="0" '),
  );
  const e = await openEditor(t, () => z.generateAsync({ type: "nodebuffer" }), "manual-text");
  await e.edit("A1", "A😀B");
  for (const refresh of [false, true]) {
    if (refresh) {
      await e.p.click('[data-ribbon-tab="formula"]');
      await e.p.click('[data-ribbon-command="formula-calculate-now"]');
    }
    const grid = { A1: "A😀B", B1: refresh ? 3 : 4, C1: refresh ? "😀" : "𠮷" };
    await e.cycle(grid, async (cells, { xml }) => {
      await assertVersion(xml, 2);
      for (const [k, v] of Object.entries(grid)) saved(cells, k, v, k !== "A1");
    });
  }
});

test("Character compatibility / malformed V1 follower is omitted without discarding its array formula", async (t) => {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = "東京";
  sheet.getCell("A2").value = "𠮷田";
  sheet.getCell("A3").value = "名古屋";
  sheet.getCell("B1").value = { formula: "LEFT(A1:A3,1)" };
  const e = await openEditor(t, () => withVersion(book, 1), "legacy-array");
  const bytes = await e.save();
  assert.match(e.prompts.shift(), /Sales!B2/);
  const { cells, xml } = await inspect(bytes);
  await assertVersion(xml, 1);
  assert.equal(cells.B1.ref, "B1:B3");
  saved(cells, "B1", "東");
  assert.equal(cells.B2?.v, undefined);
  saved(cells, "B3", "名", false);
  await e.open("legacy-array-again.xlsx", bytes);
  await e.edit("A2", "吉田");
  await e.cycle({ B1: "東", B2: "吉", B3: "名" }, (cells) => saved(cells, "B2", "吉", false));
});
