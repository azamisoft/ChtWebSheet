import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, press, saved, inspect } from "./helpers/excel-editor.mjs";
import { mapFormulaSheets } from "../../src/modules/formula/excel-references.js";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const src = "Q1 O'Brien",
  dst = "Sales";
const q = "'Q1 O''Brien'!";
const fixtures = [
  ["LocalPrice", "$A$1"],
  ["LocalBlock", "$A$1:$A$3"],
  ["HeightCell", "$B$1"],
  ["LiveRows", "OFFSET(LocalPrice,0,0,HeightCell,1)"],
  ["LocalTotal", "SUM(LocalBlock)"],
  ["税率", "$A$2"],
  ["LocalAlias", "LocalPrice"],
  ["OnlyHere", "$A$3"],
  ["LocalEnd", "INDEX(LocalBlock,HeightCell)"],
];
const expressions = [
  "LocalPrice",
  "SUM(LocalBlock)",
  "SUM(LiveRows)",
  "LocalTotal",
  "税率+1",
  "LocalAlias",
  "OnlyHere",
  "LocalEnd",
  "LocalPrice+A1",
  'SUM(INDIRECT("LocalPrice"))',
  "_xlfn.LET(LocalPrice,5,LocalPrice+1)",
  "_xlfn.LET(LocalPrice,LocalPrice+2,LocalPrice*2)",
  '"LocalPrice"',
  "SUM(" + q + "LocalBlock)",
  "GlobalValue+LocalPrice",
  "SUM(LocalPrice:LocalEnd)",
  "ISREF(LocalBlock)",
  "ROWS(LiveRows)",
];
function source() {
  return scopeBook(fixtures, expressions, [
    "SUM(" + q + "LocalBlock)",
    'SUM(INDIRECT("' + q + 'LocalBlock"))',
    "SUM(LocalBlock)",
    "SUM(GlobalValue)",
  ]);
}
async function scopeBook(definitions, formulas, readers) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet(dst),
    b = book.addWorksheet(src),
    backup = book.addWorksheet("Backup");
  for (const [sheet, base] of [
    [s, 100],
    [b, 10],
    [backup, 1000],
  ]) {
    for (let i = 1; i <= 3; i++) sheet.getCell("A" + i).value = base * i;
    sheet.getCell("B1").value = sheet === b ? 3 : 2;
    sheet.getCell("G20").value = "end";
    for (const i of [3, 4, 5]) sheet.getColumn(i).width = 20;
  }
  formulas.forEach((formula, i) => {
    b.getCell("C" + (i + 1)).value = { formula };
    s.getCell("E" + (i + 1)).value = { formula: q + "C" + (i + 1) };
  });
  s.getCell("G1").value = { formula: "LocalPrice" };
  readers.forEach((formula, i) => {
    s.getCell("G" + (i + 2)).value = { formula };
  });
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries = ['<definedName name="GlobalValue">Sales!$B$1</definedName>'];
  for (const id of [0, 1, 2])
    for (const [name, def] of definitions) {
      if (name === "OnlyHere" && id !== 1) continue;
      entries.push('<definedName name="' + name + '" localSheetId="' + id + '">' + def + "</definedName>");
    }
  zip.file(
    "xl/workbook.xml",
    xml.replace("<calcPr", "<definedNames>" + entries.join("") + "</definedNames><calcPr"),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}
const tick = (p) =>
  p.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
const tab = (p, i) => p.locator('.sheet-tab[data-sheet-index="' + i + '"]');
async function choose(p, i) {
  await tab(p, i).click();
  await tick(p);
}
async function menu(p, i, action) {
  await tab(p, i).click({ button: "right" });
  await p.locator('#sheetTabContextMenu [data-sheet-menu-action="' + action + '"]').click();
}
async function rename(p, i, n) {
  await menu(p, i, "rename");
  const box = p.locator(".sheet-tab-rename-input");
  await box.fill(n);
  await box.press("Enter");
  await tick(p);
}
async function remove(p, i) {
  await menu(p, i, "delete");
  await p.locator('[data-message-box-result="delete"]').click();
  await tick(p);
}
async function duplicate(p, i) {
  await menu(p, i, "move-copy");
  await p.locator('[data-data-field="sheetMoveBeforeIndex"]').selectOption("__end");
  await p.locator('[data-data-field="sheetMoveCreateCopy"]').check();
  await p.locator('[data-data-dialog="sheet-move-copy"] [data-data-dialog-action="ok"]').click();
  await tick(p);
}
async function move(p, from = "C1", to = "D1", width = 1, rows = expressions.length, conflict = false) {
  await choose(p, 1);
  await p.locator('.sheet-cell[data-address="' + from + '"]').click();
  for (let i = 1; i < rows; i++) await p.keyboard.press("Shift+ArrowDown");
  for (let i = 1; i < width; i++) await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+x");
  await tick(p);
  await choose(p, 0);
  const box = p.locator("#selectedCellLabel");
  await box.click();
  await box.fill(to);
  await box.press("Enter");
  await tick(p);
  await p.keyboard.press("Control+v");
  if (conflict) await p.locator("#messageBoxText").waitFor();
  else await p.waitForFunction(() => /貼り付け/.test(document.querySelector("#statusText").textContent));
  await tick(p);
}
async function runCase(e, job, rows = expressions.length) {
  const { p, edit } = e;
  if (job === "cut" || job === "edit" || job === "rename" || job === "replace")
    await move(p, "C1", "D1", 1, rows);
  if (job === "all") await move(p, "A1", "H1", 3, rows);
  if (job === "data") await move(p, "A1", "H1", 1, 3);
  if (job === "edit") {
    await choose(p, 1);
    await edit("A1", "17");
  }
  if (job === "copy") {
    await choose(p, 1);
    await duplicate(p, 1);
    await choose(p, 3);
    await edit("A1", "17");
  }
  if (job === "rename") await rename(p, 1, "New Data");
  if (job === "replace" || job === "recreate") {
    await remove(p, 1);
    await rename(p, 1, src);
  }
  await choose(p, 0);
}

const ref = "#REF!";
function checks(job) {
  const moved = ["cut", "all", "edit", "rename", "replace"].includes(job);
  const gone = ["recreate", "replace"].includes(job);
  const v = job === "edit" ? 17 : 10;
  const total = v + 50;
  const vals = [
    v,
    total,
    total,
    total,
    21,
    v,
    30,
    30,
    v * 2,
    moved ? 100 : v,
    6,
    (v + 2) * 2,
    "LocalPrice",
    total,
    v + 2,
    total,
    true,
    3,
  ];
  const want = {
    G1: 100,
    G2: gone ? ref : total,
    G3: gone ? 6000 : job === "rename" ? ref : total,
    G4: 600,
    G5: 2,
  };
  const col = job === "all" ? "J" : "D";
  for (const [i, val] of vals.entries()) {
    const n = i + 1;
    const result = gone ? (moved ? ({ 10: 100, 11: 6, 13: "LocalPrice", 17: false }[n] ?? ref) : ref) : val;
    want["E" + n] = result;
    if (moved) want[col + n] = result;
  }
  return want;
}
function movedForms(k) {
  const name = k === "rename" ? "'New Data'!" : q;
  const a = k === "all" ? "H1" : name + "A1";
  return [
    name + "LocalPrice",
    "SUM(" + name + "LocalBlock)",
    "SUM(" + name + "LiveRows)",
    name + "LocalTotal",
    name + "税率+1",
    name + "LocalAlias",
    name + "OnlyHere",
    name + "LocalEnd",
    name + "LocalPrice+" + a,
    expressions[9],
    "_xlfn.LET(_xlpm.LocalPrice,5,_xlpm.LocalPrice+1)",
    "_xlfn.LET(_xlpm.LocalPrice," + name + "LocalPrice+2,_xlpm.LocalPrice*2)",
    expressions[12],
    "SUM(" + name + "LocalBlock)",
    "GlobalValue+" + name + "LocalPrice",
    "SUM(" + name + "LocalPrice:" + name + "LocalEnd)",
    "ISREF(" + name + "LocalBlock)",
    "ROWS(" + name + "LiveRows)",
  ];
}
async function verify(job, want, cells, data) {
  for (const [a, v] of Object.entries(want)) saved(cells, a, v);
  const names = [...(await data.xml("workbook")).querySelectorAll("definedName")];
  const locals = names.filter((n) => n.getAttribute("name") === "LocalBlock");
  const gone = ["replace", "recreate"].includes(job);
  assert.equal(locals.length, gone ? 2 : job === "copy" ? 4 : 3);
  for (const [i, el] of [...locals]
    .sort((a, b) => a.getAttribute("localSheetId") - b.getAttribute("localSheetId"))
    .entries()) {
    assert.equal(+el.getAttribute("localSheetId"), i);
    assert.equal(el.textContent, i === 1 && ["data", "all"].includes(job) ? "Sales!$H$1:$H$3" : "$A$1:$A$3");
  }
  assert.equal(cells.G3.f, 'SUM(INDIRECT("' + q + 'LocalBlock"))');
  const col = job === "all" ? "J" : "D";
  const original = await data.xml("worksheets/sheet2");
  if (col + 1 in want) {
    const forms = movedForms(job);
    for (const [i, f] of forms.entries()) {
      const key = col + (i + 1);
      assert.equal(cells["E" + (i + 1)].f, key);
      if (!gone) {
        assert.equal(cells[key].f, f, key);
        assert.equal(original.querySelector('c[r="C' + (i + 1) + '"] f'), null);
      }
    }
    if (gone) {
      assert.equal(cells.D1.f, ref);
      assert.equal(cells.D16.f, "SUM(#REF!:#REF!)");
    }
  } else if (gone) assert.equal(cells.E1.f, ref);
  if (job === "copy") {
    const copy = await data.xml("worksheets/sheet4");
    assert.equal(copy.querySelector('c[r="C14"] f').textContent, "SUM('Q1 O''Brien (2)'!LocalBlock)");
    assert.equal(copy.querySelector('c[r="C14"] v').textContent, "67");
    assert.equal(original.querySelector('c[r="C14"] v').textContent, "60");
  }
  if (["cut", "edit", "all", "data", "copy", "rename"].includes(job)) {
    // Calc resolves sheet-qualified INDIRECT text differently. LET
    // shadowing must now agree even after all cached values are removed.
    const values = Object.fromEntries(Object.entries(want).filter(([a]) => a !== "G3"));
    await recalculate([{ zip: data.zip, values }]);
  }
}
for (const k of ["base", "cut", "edit", "data", "all", "copy", "rename", "recreate", "replace"]) {
  test("Cross-sheet named references / " + k, async (t) => {
    const e = await openEditor(t, source, "scope-" + k);
    await e.display(checks("base"));
    await runCase(e, k);
    const want = checks(k);
    await e.display(want);
    if (["cut", "data", "all"].includes(k)) {
      await press(e, "Control+z");
      await choose(e.p, 0);
      await e.display(checks("base"));
      await press(e, "Control+y");
      await choose(e.p, 0);
      await e.display(want);
    }
    await e.cycle(want, (cells, data) => verify(k, want, cells, data));
    if (k === "copy") {
      await choose(e.p, 3);
      await e.display({ A1: 17, C1: 17, C2: 67, C3: 67, C10: 17, C14: 67, C16: 67 });
      await choose(e.p, 1);
      await e.display({ A1: 10, C1: 10, C2: 60, C3: 60, C10: 10, C14: 60, C16: 60 });
    }
    if (k === "cut" || k === "all") {
      if (k === "cut") await choose(e.p, 1);
      await e.edit(k === "cut" ? "A1" : "H1", "17");
      await choose(e.p, 0);
      const col = k === "all" ? "J" : "D";
      await e.cycle(
        { E1: 17, E2: 67, E3: 67, E4: 67, E9: 34, E10: 100, E12: 38, E16: 67, G1: 100, G2: 67, G4: 600 },
        async (cells) => {
          saved(cells, col + 1, 17);
          saved(cells, col + 16, 67);
        },
      );
    }
  });
}

const forms = [
  "WorkbookQty",
  "SUM(WorkbookQty)+A1",
  "_xlfn.LET(_xlpm.WorkbookQty,7,_xlpm.WorkbookQty+1)",
  '"WorkbookQty"',
  'INDIRECT("WorkbookQty")',
  "Sales!WorkbookQty",
  "_xlfn.LET(_xlpm.WorkbookQty,WorkbookQty,_xlpm.WorkbookQty+1)",
];
async function conflictSheet() {
  const book = new Excel.Workbook(),
    s = book.addWorksheet(dst),
    b = book.addWorksheet(src);
  s.getCell("A1").value = 99;
  b.getCell("A1").value = 7;
  for (const [i, formula] of forms.entries()) b.getCell("C" + (i + 1)).value = { formula };
  s.getCell("D1").value = 38;
  s.getCell("D2").value = 39;
  s.getCell("G1").value = { formula: "WorkbookQty" };
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries =
    '<definedName name="WorkbookQty">' +
    q +
    '$A$1</definedName><definedName name="WorkbookQty" localSheetId="0">Sales!$A$1</definedName>';
  zip.file("xl/workbook.xml", xml.replace("<calcPr", "<definedNames>" + entries + "</definedNames><calcPr"));
  return zip.generateAsync({ type: "nodebuffer" });
}
test("Workbook name shadowed at destination / reject before overwriting either range", async (t) => {
  const e = await openEditor(t, conflictSheet, "scope-collision");
  const { p } = e;
  const initial = { C1: 7, C2: 14, C3: 8, C4: "WorkbookQty", C5: 7, C6: 99, C7: 8 };
  await move(p, "C1", "D1", 1, forms.length, true);
  assert.match(await p.locator("#messageBoxText").textContent(), /WorkbookQty/);
  await p.locator('[data-message-box-result="ok"]').click();
  await e.tick();
  await e.cycle({ D1: 38, D2: 39, G1: 99 }, async (cells, { xml }) => {
    saved(cells, "D1", 38, false);
    saved(cells, "D2", 39, false);
    const orig = await xml("worksheets/sheet2");
    for (const [i, f] of forms.entries())
      assert.equal(orig.querySelector('c[r="C' + (i + 1) + '"] f').textContent, f);
  });
  await choose(p, 1);
  await e.display(initial);
});
test("Workbook name shadowing / allow local parameters, literals, text addresses and explicit qualifiers", async (t) => {
  const e = await openEditor(t, conflictSheet, "scope-safe");
  await move(e.p, "C3", "D3", 1, 4);
  const want = { D3: 8, D4: "WorkbookQty", D5: 99, D6: 99 };
  await e.cycle(want, async (cells) => {
    for (const [i, a] of Object.keys(want).entries()) {
      saved(cells, a, want[a]);
      assert.equal(cells[a].f, forms[i + 2]);
    }
  });
});

const pointForms = {
  D1: "SUM(Sales!$A$1:Sales!$A$3)",
  D2: "SUM(Sales!A1:Sales!A3)",
  D3: "SUM($A$1:Sales!$A$3)",
  D4: "SUM(A1:Sales!A3)",
  D5: "SUM(LocalPrice:Sales!$A$3)",
  D6: "SUM(Sales!$A$1:LocalEnd)",
  D7: "SUM(" + q + "$A$1:" + q + "$A$3)",
  D8: "SUM(" + q + "A1:" + q + "A3)",
  D9: "SUM(" + q + "LocalPrice:" + q + "$A$3)",
  D10: "SUM(" + q + "$A$1:" + q + "LocalEnd)",
  D11: "SUM('Sales:Backup'!A1)",
  D12: "SUM(Sales:Backup!A1)",
  D13: '"Q1 O\'Brien!A1"',
  D14: "SUM(Sales!$A$1:" + q + "$A$3)",
  D15: "SUM(A1:Missing!A3)",
};
async function pointSource() {
  const zip = await JSZip.loadAsync(await source());
  const n = "xl/worksheets/sheet1.xml";
  let xml = await zip.file(n).async("string");
  for (const [addr, f] of Object.entries(pointForms)) {
    xml = xml.replace(
      '<c r="E' + addr.slice(1) + '"',
      '<c r="' + addr + '"><f>' + f + '</f></c><c r="E' + addr.slice(1) + '"',
    );
  }
  zip.file(n, xml);
  return zip.generateAsync({ type: "nodebuffer" });
}
test("Range endpoints / quoted local names, absolute addresses and true 3D spans survive rename", async (t) => {
  const e = await openEditor(t, pointSource, "point-scopes");
  const want = {
    D1: 600,
    D2: 600,
    D3: 600,
    D4: 600,
    D5: 600,
    D6: 300,
    D7: 60,
    D8: 60,
    D9: 60,
    D10: 60,
    D11: 1110,
    D12: 1110,
    D13: "Q1 O'Brien!A1",
    D14: ref,
    D15: ref,
  };
  await e.cycle(want, async (cells) => {
    for (const [a, v] of Object.entries(want)) {
      saved(cells, a, v);
      assert.equal(cells[a].f, pointForms[a]);
    }
  });
  await rename(e.p, 0, "Final Report");
  await e.display(want);
  const bytes = await e.save();
  const { cells } = await inspect(bytes);
  for (const [a, v] of Object.entries(want)) saved(cells, a, v);
  assert.equal(cells.D1.f, "SUM('Final Report'!$A$1:'Final Report'!$A$3)");
  assert.equal(cells.D3.f, "SUM($A$1:'Final Report'!$A$3)");
  assert.equal(cells.D4.f, "SUM(A1:'Final Report'!A3)");
  assert.equal(cells.D5.f, "SUM(LocalPrice:'Final Report'!$A$3)");
  assert.equal(cells.D11.f, "SUM('Final Report:Backup'!A1)");
  assert.equal(cells.D12.f, cells.D11.f);
  await e.open("point-rename.xlsx", bytes, "Final Report");
  await e.tick();
  await e.display(want);
});
const functions = [
  ["LocalPrice", "$A$1"],
  ["Charge", "_xlfn.LAMBDA(_xlpm.qty,_xlpm.qty*LocalPrice)"],
  ["ShiftFee", "_xlfn.LAMBDA(_xlpm.qty,_xlpm.qty+$A$1)"],
  ["Bundle", "_xlfn.LAMBDA(_xlpm.qty,Charge(_xlpm.qty)+ShiftFee(_xlpm.qty))"],
  ["FixedFee", "_xlfn.LAMBDA(_xlpm.qty,_xlpm.qty+5)"],
  ["増額", "_xlfn.LAMBDA(_xlpm.数量,_xlpm.数量+LocalPrice)"],
];
const calls = [
  "Charge(2)",
  "ShiftFee(1)",
  "Bundle(3)",
  "増額(2)",
  "_xlfn.LET(Charge,5,Charge+1)",
  "_xlfn.LET(Charge,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1),Charge(4))",
  "_xlfn.LAMBDA(_xlpm.Charge,_xlpm.Charge*2)(7)",
  "_xlfn.LET(LocalPrice,5,LocalPrice+1)",
  "_xlfn.LET(_xlpm.LocalPrice,5,_xlpm.LocalPrice+1)",
  "_xlfn.LET(_xlpm.LocalPrice,LocalPrice+2,_xlpm.LocalPrice*2)",
  "Charge(LocalPrice)",
  "Charge(A1)",
  '"Charge(2)"',
  "FixedFee(2)",
  "SUM(_xlfn.MAP(A1:A2,Charge))",
  q + "Charge(2)",
  "Sales!Charge(2)",
  "_xlfn.LET(LocalPrice,5,Charge(2)+LocalPrice)",
];
function lambdaSheet() {
  return scopeBook(functions, calls, [q + "Charge(2)", q + "ShiftFee(2)", "Charge(2)", q + "Bundle(3)"]);
}
function lambdaResults(job) {
  const price = job === "edit" ? 17 : 10;
  const gone = job === "replace";
  const vals = [
    price * 2,
    price + 1,
    price * 4 + 3,
    price + 2,
    6,
    5,
    14,
    6,
    6,
    (price + 2) * 2,
    price ** 2,
    price ** 2,
    "Charge(2)",
    7,
    (price + 20) * price,
    price * 2,
    200,
    price * 2 + 5,
  ];
  const result = {
    G1: 100,
    G2: gone ? ref : price * 2,
    G3: gone ? ref : price + 2,
    G4: 200,
    G5: gone ? ref : price * 4 + 3,
  };
  for (const [i, value] of vals.entries()) {
    const n = i + 1;
    const want = gone && !((n >= 5 && n <= 9) || n === 13 || n === 17) ? ref : value;
    result["E" + n] = want;
    if (["cut", "edit", "rename", "replace", "all"].includes(job))
      result[(job === "all" ? "J" : "D") + n] = want;
  }
  return result;
}
for (const job of ["cut", "edit", "rename", "replace", "all", "data", "copy"]) {
  test("Scoped LAMBDA / " + job, async (t) => {
    const e = await openEditor(t, lambdaSheet, "scoped-lambda-" + job);
    await e.display(lambdaResults("base"));
    await runCase(e, job, calls.length);
    const want = lambdaResults(job);
    if (job === "cut") {
      await e.display(want);
      await press(e, "Control+z");
      await choose(e.p, 0);
      await e.display(lambdaResults("base"));
      await press(e, "Control+y");
      await choose(e.p, 0);
    }
    const verify = async (cells, { xml }) => {
      for (const [a, v] of Object.entries(want)) saved(cells, a, v);
      const sheet = await xml("workbook");
      const defs = [...sheet.querySelectorAll('definedName[name="Charge"]')];
      assert.equal(defs.length, job === "copy" ? 4 : job === "replace" ? 2 : 3);
      for (const node of defs) assert.equal(node.textContent, functions[1][1]);
      for (const c of Object.values(cells))
        if (c.f) assert.doesNotMatch(c.f, /CWS(?:INVOKE|NAMED|VAR_)|__WEBSHEET|_xlpm\._xlpm|#REF!\s*\(/);
      if (job === "copy") {
        const copy = await xml("worksheets/sheet4");
        const read = (a, k) => copy.querySelector('c[r="' + a + '"] ' + k).textContent;
        assert.equal(read("C1", "v"), "34");
        assert.equal(read("C16", "f"), "'Q1 O''Brien (2)'!Charge(2)");
        assert.equal(read("C16", "v"), "34");
        assert.equal(read("C18", "v"), "39");
      }
      if (!cells.D1 && !cells.J1) return;
      const c = (n) => cells[(job === "all" ? "J" : "D") + n].f;
      assert.equal(c(5), "_xlfn.LET(_xlpm.Charge,5,_xlpm.Charge+1)");
      assert.equal(c(6), "_xlfn.LET(_xlpm.Charge,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1),_xlpm.Charge(4))");
      assert.equal(c(7), calls[6]);
      assert.equal(c(8), calls[8]);
      assert.equal(c(9), calls[8]);
      assert.equal(c(13), calls[12]);
      assert.equal(c(17), calls[16]);
      if (job === "replace") {
        assert.equal(c(1), ref);
        assert.equal(c(18), "_xlfn.LET(_xlpm.LocalPrice,5,#REF!+_xlpm.LocalPrice)");
      } else {
        const prefix = job === "rename" ? "'New Data'!" : q;
        assert.equal(c(1), prefix + "Charge(2)");
        assert.equal(c(4), prefix + "増額(2)");
        assert.equal(c(10), "_xlfn.LET(_xlpm.LocalPrice," + prefix + "LocalPrice+2,_xlpm.LocalPrice*2)");
        assert.equal(c(11), prefix + "Charge(" + prefix + "LocalPrice)");
        assert.equal(c(12), prefix + "Charge(" + (job === "all" ? "H1" : prefix + "A1") + ")");
        assert.equal(
          c(15),
          "SUM(_xlfn.MAP(" + (job === "all" ? "H1:H2" : prefix + "A1:A2") + "," + prefix + "Charge))",
        );
        assert.equal(c(16), prefix + "Charge(2)");
      }
    };
    await e.cycle(want, verify);
    if (job === "edit") await e.cycle(want, verify);
  });
}
test("Scoped LAMBDA / destination would override a workbook function", async (t) => {
  const e = await openEditor(
    t,
    async () => {
      const zip = await JSZip.loadAsync(await conflictSheet());
      const book = "xl/workbook.xml",
        sheet = "xl/worksheets/sheet2.xml";
      zip.file(
        book,
        (await zip.file(book).async("string")).replace(
          "</definedNames>",
          '<definedName name="Fee">_xlfn.LAMBDA(_xlpm.n,_xlpm.n+1)</definedName><definedName name="Fee" localSheetId="0">_xlfn.LAMBDA(_xlpm.n,_xlpm.n+20)</definedName></definedNames>',
        ),
      );
      zip.file(sheet, (await zip.file(sheet).async("string")).replace("<f>WorkbookQty</f>", "<f>Fee(2)</f>"));
      return zip.generateAsync({ type: "nodebuffer" });
    },
    "lambda-conflict",
  );
  await choose(e.p, 1);
  await e.display({ C1: 3 });
  await move(e.p, "C1", "D1", 1, 1, true);
  assert.match(await e.p.locator("#messageBoxText").textContent(), /Fee/);
  await e.p.locator('[data-message-box-result="ok"]').click();
  await e.cycle({ D1: 38, D2: 39 }, async (cells, { xml }) => {
    saved(cells, "D1", 38, false);
    const original = await xml("worksheets/sheet2");
    assert.equal(original.querySelector('c[r="C1"] f').textContent, "Fee(2)");
  });
  await choose(e.p, 1);
  await e.display({ C1: 3 });
});

test("Deleted named calls consume just their own arguments", () => {
  const drop = (source) => mapFormulaSheets(source, (names) => (names[0] === "Gone" ? [] : undefined));
  assert.equal(drop('=IFERROR(Gone!Fee(IF(A1,")",2),Other!A2),9)+B1'), "=IFERROR(#REF!,9)+B1");
  assert.equal(drop("=Gone!Fee ('Q(1)'!A1)+Other!Fee(1)"), "=#REF!+Other!Fee(1)");
  assert.equal(drop("=SUM(Gone!A1 (Other!B2))"), "=SUM(#REF! (Other!B2))");
  assert.equal(drop('="Gone!Fee(1)"&Gone!Fee(2)&Gone!Fee(3)'), '="Gone!Fee(1)"&#REF!&#REF!');
});
