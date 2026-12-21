import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { verifyRecalculation } from "./helpers/excel-array-results.mjs";

const defs = [
  ["Block", "'Input Data'!$B$2:$B$4"],
  ["TopItem", "'Input Data'!$B$2"],
  ["HeightCell", "'Input Data'!$D$2"],
  ["LiveBlock", "OFFSET(TopItem,0,0,HeightCell,1)"],
  ["EndBlock", "'Input Data'!$B$2:INDEX('Input Data'!$B$2:$B$6,HeightCell)"],
  ["LocalBlock", "OFFSET($B$2,0,0,$D$2,1)", 1],
  ["LocalBox", "$B$2:$B$4", 1],
  ["Nested", "'Input Data'!LocalBlock"],
  ["FirstTwo", "OFFSET('Input Data'!$B$2,0,0,2,1)"],
  ["AtEnd", "INDEX('Input Data'!$B$2:$B$6,HeightCell)"],
  ["LiveTotal", "SUM(LiveBlock)"],
  ["TextTotal", 'SUM(INDIRECT("LiveBlock"))'],
  ["Spilled", "_xlfn.ANCHORARRAY('Input Data'!$F$2)"],
];
const fields = defs.map(([name, , scope]) => (scope == null ? name : "'Input Data'!" + name));
async function source() {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales"),
    b = book.addWorksheet("Input Data");
  for (let r = 2; r <= 6; r++) b.getCell("B" + r).value = 10 * (r - 1);
  b.getCell("D2").value = 3;
  b.getCell("G7").value = "end";
  b.getCell("F2").value = { formula: "_xlfn.SEQUENCE(D2)" };
  for (let i = 0; i < fields.length; i++) {
    const x = fields[i],
      r = i + 1;
    s.getCell("A" + r).value = defs[i][0];
    const exprs = [
      "SUM(" + x + ")",
      'SUM(INDIRECT("' + x + '"))',
      "ROWS(" + x + ")",
      "ISREF(" + x + ")",
      "SUM(" + x + ")+1",
    ];
    exprs.forEach((formula, j) => (s.getCell("BCDEF"[j] + r).value = { formula }));
  }
  s.getColumn(1).width = 20;
  s.getCell("H1").value = { formula: "LiveBlock" };
  s.getCell("I1").value = { formula: "EndBlock" };
  s.getCell("J1").value = { formula: 'INDIRECT("LiveBlock")' };
  for (const c of "HIJ") s.getCell(c + 8).value = { formula: "SUM(_xlfn.ANCHORARRAY(" + c + "1))" };
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries = defs
    .map(
      ([name, value, id]) =>
        '<definedName name="' +
        name +
        '"' +
        (id == null ? "" : ' localSheetId="' + id + '"') +
        ">" +
        value +
        "</definedName>",
    )
    .join("");
  zip.file("xl/workbook.xml", xml.replace("<calcPr", "<definedNames>" + entries + "</definedNames><calcPr"));
  return zip.generateAsync({ type: "nodebuffer" });
}
const tick = (p) =>
  p.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
const tab = (p, i) => p.locator('.sheet-tab[data-sheet-index="' + i + '"]');
async function change(p, job) {
  const [op, a, b] = job;
  if (op === "plain") return;
  await tab(p, 1).click();
  await tick(p);
  if (op === "rename" || op === "remove") {
    await tab(p, 1).click({ button: "right" });
    await p
      .locator(
        '#sheetTabContextMenu [data-sheet-menu-action="' + (op === "remove" ? "delete" : "rename") + '"]',
      )
      .click();
    if (op === "remove") await p.locator('[data-message-box-result="delete"]').click();
    if (op === "rename") {
      const box = p.locator(".sheet-tab-rename-input");
      await box.fill(a);
      await box.press("Enter");
    }
  } else {
    const sel = (key) => p.locator('.sheet-cell[data-address="' + key + '"]');
    await sel(a).click();
    if (op === "cut") {
      await p.keyboard.press("Control+x");
      const box = p.locator("#selectedCellLabel");
      await box.click();
      await box.fill(b);
      await box.press("Enter");
      await tick(p);
      await p.keyboard.press("Control+v");
      await p.waitForFunction(
        (k) => document.querySelector('.sheet-cell[data-address="' + k + '"] .cell-content')?.textContent,
        b,
      );
    } else {
      await p.locator('[data-ribbon-tab="home"]').click();
      await p.locator('[data-ribbon-command="' + op + '-cells"]').click();
      await p.locator('#cellStructureDialog input[value="' + b + '"]').check();
      await p.locator('#cellStructureDialog [data-cell-structure-action="ok"]').click();
    }
  }
  await tick(p);
  await tab(p, 0).click();
  await tick(p);
}
const jobs = {
  base: ["plain"],
  before: ["insert", "B2", "entire-row"],
  inside: ["insert", "B3", "entire-row"],
  col: ["insert", "B2", "entire-column"],
  shrink: ["delete", "B3", "entire-row"],
  drop: ["delete", "B2", "entire-row"],
  dropcol: ["delete", "B2", "entire-column"],
  dropheight: ["delete", "D2", "entire-column"],
  move: ["cut", "D2", "C3"],
  rename: ["rename", "Cost O'Brien"],
  subset: ["delete", "B3", "shift-up"],
  rm: ["remove"],
};

const ref = "#REF!";
function expected(k) {
  const dropped = ["drop", "rm", "dropcol"].includes(k);
  const heightGone = ["drop", "rm", "dropheight"].includes(k);
  const first = dropped ? ref : 10,
    height = heightGone ? ref : 3;
  const shorter = ["shrink", "subset"].includes(k);
  const block = k === "rm" || k === "dropcol" ? ref : k === "drop" ? 50 : shorter ? 40 : 60;
  const size = block === ref ? ref : k === "inside" ? 4 : k === "drop" || shorter ? 2 : 3;
  const live = dropped || heightGone ? ref : k === "inside" ? 30 : shorter ? 80 : 60;
  const pair = dropped ? ref : k === "inside" ? 10 : shorter ? 40 : 30;
  const last = live === ref ? ref : live - pair;
  const sums = [
    block,
    first,
    height,
    live,
    live,
    live,
    block,
    live,
    pair,
    last,
    live,
    live,
    heightGone ? ref : 6,
  ];
  const counts = [size, 1, 1, 3, 3, 3, size, 3, 2, 1, 1, 1, 3];
  const want = {};
  sums.forEach((v, i) => {
    const row = i + 1;
    const scalar = row === 11 || row === 12;
    // Formula qualifiers move with a renamed sheet. A literal inside INDIRECT stays exact.
    const oldText = k === "rename" && (row === 6 || row === 7);
    want["B" + row] = v;
    want["C" + row] = scalar || oldText ? ref : v;
    want["D" + row] = v === ref ? ref : counts[i];
    want["E" + row] = v !== ref && !scalar;
    want["F" + row] = v === ref ? ref : v + 1;
  });
  for (const c of "HIJ") {
    want[c + 1] = live === ref ? ref : first;
    if (live !== ref) {
      want[c + 2] = pair - first;
      want[c + 3] = last;
    }
    want[c + 8] = live;
  }
  return want;
}
const geometry = {
  base: ["B2:B4", "B2", "D2", "B2:B6", "F2"],
  before: ["B3:B5", "B3", "D3", "B3:B7", "F3"],
  inside: ["B2:B5", "B2", "D2", "B2:B7", "F2"],
  col: ["C2:C4", "C2", "E2", "C2:C6", "G2"],
  shrink: ["B2:B3", "B2", "D2", "B2:B5", "F2"],
  drop: ["B2:B3", ref, ref, "B2:B5", ref],
  dropcol: [ref, ref, "C2", ref, "E2"],
  dropheight: ["B2:B4", "B2", ref, "B2:B6", "E2"],
  move: ["B2:B4", "B2", "C3", "B2:B6", "F2"],
  rm: [ref, ref, ref, ref, ref],
};
async function verifyGeometry(k, xml, cells) {
  const [block, first, height, items, anchor] =
    geometry[k === "subset" ? "shrink" : k === "rename" ? "base" : k];
  const prefix = k === "rename" ? "'Cost O''Brien'!" : "'Input Data'!";
  const address = (x) => (x === ref ? ref : x.replace(/[A-Z]|\d+/g, (v) => "$" + v));
  const qualified = (x) => (x === ref ? ref : prefix + address(x));
  const wanted = {
    Block: qualified(block),
    TopItem: qualified(first),
    HeightCell: qualified(height),
    LiveBlock: "OFFSET(TopItem,0,0,HeightCell,1)",
    EndBlock: qualified(first) + ":INDEX(" + qualified(items) + ",HeightCell)",
    Nested: k === "rm" ? ref : prefix + "LocalBlock",
    FirstTwo: "OFFSET(" + qualified(first) + ",0,0,2,1)",
    AtEnd: "INDEX(" + qualified(items) + ",HeightCell)",
    LiveTotal: "SUM(LiveBlock)",
    TextTotal: 'SUM(INDIRECT("LiveBlock"))',
    Spilled: "_xlfn.ANCHORARRAY(" + qualified(anchor) + ")",
  };
  if (k !== "rm") {
    wanted.LocalBox = address(block);
    wanted.LocalBlock = "OFFSET(" + address(first) + ",0,0," + address(height) + ",1)";
  }
  const ns = [...(await xml("workbook")).querySelectorAll("definedName")];
  assert.equal(ns.length, Object.keys(wanted).length);
  for (const node of ns) {
    const key = node.getAttribute("name");
    assert.equal(node.textContent, wanted[key], key);
    assert.equal(node.getAttribute("localSheetId"), key.startsWith("Local") ? "1" : null);
  }
  assert.equal(cells.B6.f, "SUM(" + wanted.Nested + ")");
  assert.equal(cells.C6.f, "SUM(INDIRECT(\"'Input Data'!LocalBlock\"))");
  for (const [a, f] of Object.entries({ H1: "LiveBlock", I1: "EndBlock", J1: 'INDIRECT("LiveBlock")' })) {
    assert.equal(cells[a].f, f);
    if (expected(k).H1 === ref) {
      for (const r of [2, 3]) assert.equal(cells[a[0] + r]?.v, undefined);
    } else assert.equal(cells[a].ref, a + ":" + a[0] + "3");
  }
}
for (const [k, job] of Object.entries(jobs))
  test("Named reference edits / " + k, async (t) => {
    const e = await openEditor(t, source, "name-edit-" + k);
    const original = expected("base"),
      want = expected(k);
    await e.display(original);
    if (k !== "base") {
      await change(e.p, job);
      await e.display(want);
      for (const [key, values] of [
        ["Control+z", original],
        ["Control+y", want],
      ]) {
        await press(e, key);
        await tab(e.p, 0).click();
        await e.tick();
        await e.display(values);
      }
    }
    await e.cycle(want, async (cells, { xml }) => {
      for (const [a, v] of Object.entries(want)) saved(cells, a, v, !/^[HIJ][23]$/.test(a));
      await verifyGeometry(k, xml, cells);
    });
  });

// The same workbook combines invalid ranges and healthy readers. A syntax
// failure must never make other cells silently reuse their imported caches.
const invalid = [
  "OFFSET(#REF!,0,0)",
  "OFFSET(#REF!,0,0,3,1)",
  "INDEX(#REF!,1,1)",
  "SUM(#REF!:A3)",
  "SUM(A1:#REF!)",
  "SUM(#REF!:#REF!)",
  "SUM(#REF!:INDEX(A1:A3,B1))",
  "SUM(INDEX(A1:A3,B1):#REF!)",
  "SUM((#REF!):OFFSET(A1,B1,0))",
  "SUM(Dead:INDEX(A1:A3,B1))",
  "SUM(INDEX(A1:A3,B1):Dead)",
  "SUM(OFFSET(Dead,0,0))",
  "SUM(OFFSET(Chain,0,0))",
  "SUM(OFFSET(INDEX(#REF!,1),0,0))",
  "SUM(OFFSET(#REF!:A3,1,0))",
  "SUM(OFFSET(BadStart,0,0))",
  "SUM(BadStart)",
  "SUM(BadEnd)",
  'SUM(INDIRECT("BadEnd"))',
  'SUM(INDIRECT("Dead"))',
  'SUM(INDIRECT("BadStart"))',
  "ROWS(#REF!:A2)",
  "SUM(Sales!#REF!)",
  "SUM('Sales'!#REF!)",
  "SUM(OFFSET(Sales!#REF!,0,0))",
  "SUM(OFFSET(A1,#REF!,0))",
  "SUM(A1:OFFSET(#REF!,1,0))",
  "SUM(OFFSET(#REF!,1,0):A3)",
  "SUM(#REF!:A2:A3)",
  "SUM(A1:A2:#REF!)",
  "SUM(A1:#REF!:A3)",
  "SUM(A1:(#REF!))",
  "SUM((#REF!):A3)",
  'SUM(#REF!:INDIRECT("B1"))',
  'SUM(INDIRECT("B1"):#REF!)',
  "SUM(#REF!A1:A3)",
  "SUM(A1:#REF!A3)",
  "SUM(#REF!$A$1:$A$3)",
  "SUM(OFFSET(#REF!$A$1,0,0))",
  "SUM(Dead:A1)",
  "SUM(A1:Chain)",
  "SUM(Sales!#REF!:A1)",
  "SUM(Sales!A1:Sales!#REF!)",
  "SUM(#REF!:A)",
  "SUM(A:#REF!)",
  "SUM($A:#REF!)",
  "SUM(#REF!:$B)",
  "SUM(1:#REF!)",
  "SUM(#REF!:3)",
  "SUM(#REF!:INDEX(A1:A3,2))",
  "SUM(OFFSET(A1,1,0):#REF!)",
  "SUM(A1:#REF!+1)",
  "SUM(#REF!:#REF!:#REF!)",
  "SUM((#REF!:A1):A3)",
  "SUM(A1:( A3 : #REF! ))",
];
const refs = {
  Dead: "#REF!",
  Chain: "Dead",
  BadStart: "OFFSET(Chain,0,0,2,1)",
  BadEnd: "Sales!$A$1:INDEX(#REF!,1)",
};
const wrappers = [
  (f) => f,
  (f) => "IFERROR(" + f + ",77)",
  (f) => "IF(FALSE," + f + ",91)",
  (f) => "ISERROR(" + f + ")",
  (f) => "ISREF(" + f + ")",
  (f) => '"' + f.replaceAll('"', '""') + '"',
];
async function fixture() {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (const [a, v] of Object.entries({ A1: 10, A2: 20, A3: 30, B1: 2 })) s.getCell(a).value = v;
  invalid.forEach((expr, r) =>
    wrappers.forEach(
      (wrap, i) => (s.getCell("CDEFGH"[i] + (r + 1)).value = { formula: wrap(expr), result: 999 }),
    ),
  );
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries = Object.entries(refs)
    .map(([name, value]) => '<definedName name="' + name + '">' + value + "</definedName>")
    .join("");
  zip.file("xl/workbook.xml", xml.replace("<calcPr", "<definedNames>" + entries + "</definedNames><calcPr"));
  return zip.generateAsync({ type: "nodebuffer" });
}
const invalidExpected = (expr) => [ref, 77, 91, true, false, expr];
async function checkGrid(e) {
  for (let start = 0; start < invalid.length; start += 10) {
    await e.jump("C" + (start + 1));
    const end = Math.min(start + 10, invalid.length);
    await e.jump("C" + end);
    const want = {};
    for (let i = start; i < end; i++)
      invalidExpected(invalid[i]).forEach((v, j) => (want["CDEFGH"[j] + (i + 1)] = v));
    await e.display(want);
  }
  await e.jump("A1");
}

test("Invalid reference endpoints / errors, guards, unused branches, predicates and literal strings", async (t) => {
  const e = await openEditor(t, fixture, "invalid-endpoints");
  await checkGrid(e);
  await e.cycle({ A1: 10, A2: 20, A3: 30 }, async (cells, data) => {
    const forms = {},
      want = {};
    for (const [i, expr] of invalid.entries()) {
      const row = i + 1;
      const expected = invalidExpected(expr);
      for (const [j, wrap] of wrappers.entries()) {
        const key = "CDEFGH"[j] + row;
        saved(cells, key, expected[j]);
        assert.equal(cells[key].f, wrap(expr), key);
        // Calc imports an unqualified literal #REF! inside a formula as
        // #NAME?. Verify the four consumers independently in every case.
        if (j >= 1 && j <= 4) {
          forms[key] = wrap(expr);
          want[key] = expected[j];
        }
      }
    }
    await verifyRecalculation(data, { forms, want });
  });
  await checkGrid(e);
});
test("Invalid reference endpoints / error cells remain addresses and quoted sheet names stay intact", async (t) => {
  const forms = {
    B1: "1/0",
    B2: "ISREF(B1)",
    B3: "ISREF(1/0)",
    B4: "ISREF(NA())",
    B5: "ISREF({1;2})",
    B6: "ISREF(B1:B2)",
    B7: "ISREF(#REF!)",
    B8: "ISREF(SUM(B1:B2))",
    B9: "IFERROR(OFFSET(#REF!,0,0),B2)",
    B10: 'ISREF(INDIRECT("B1"))',
    B11: 'ISREF(INDIRECT("Missing"))',
    C1: "'Fees #REF!'!A1",
    C2: "SUM('Fees #REF!'!A1:A2)",
    C3: "IFERROR(SUM(A1:#REF!),SUM(A1:A2))",
    C4: '"#REF!:B1"',
    C5: "SUM('Fees #REF!'!A1:INDEX('Fees #REF!'!A1:A2,A1))",
  };
  const want = {
    B1: "#DIV/0!",
    B2: true,
    B3: false,
    B4: false,
    B5: false,
    B6: true,
    B7: false,
    B8: false,
    B9: true,
    B10: true,
    B11: false,
    C1: 40,
    C2: 60,
    C3: 5,
    C4: "#REF!:B1",
    C5: 60,
  };
  const e = await openEditor(
    t,
    async () => {
      const book = new Excel.Workbook(),
        s = book.addWorksheet("Sales"),
        b = book.addWorksheet("Fees #REF!");
      s.getCell("A1").value = 2;
      s.getCell("A2").value = 3;
      b.getCell("A1").value = 40;
      b.getCell("A2").value = 20;
      for (const [k, formula] of Object.entries(forms)) s.getCell(k).value = { formula };
      return book.xlsx.writeBuffer();
    },
    "ref-controls",
  );
  await e.cycle(want, async (cells) => {
    for (const [a, v] of Object.entries(want)) {
      if (a === "C4") {
        assert.equal(cells[a].t, "str");
        assert.equal(cells[a].v, v);
      } else saved(cells, a, v);
      assert.equal(cells[a].f, forms[a]);
    }
  });
});
