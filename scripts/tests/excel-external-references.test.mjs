import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { readExternalBooks, verifyExternalBooks } from "../../src/modules/workbook/excel-external-links.js";
import { column, openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ref = "#REF!", source = "'[1]Price List'!";
const path = n => "xl/externalLinks/externalLink" + n + ".xml";
const relPath = n => "xl/externalLinks/_rels/externalLink" + n + ".xml.rels";
const cell = (key, type, value) =>
  '<row r="' + key.slice(1) + '"><cell r="' + key + '" t="' + type + '"><v>' + value + "</v></cell></row>";
const data = [
  cell("B2", "str", "12"), cell("B3", "b", 1), cell("B4", "n", 5),
  cell("B5", "e", "#N/A"), cell("B6", "b", "bad"), cell("B7", "n", ""),
  cell("b8", "n", 14),
].join("");

async function fixture(formulas, links = [{ data }]) {
  const w = new Excel.Workbook(), sheet = w.addWorksheet("Sales");
  // A bad sheet ID must never resolve to a local namesake.
  w.addWorksheet("Price List").addRows(Array.from({ length: 10 }, () => [888, 999, 777]));
  for (const [addr, formula] of Object.entries(formulas)) sheet.getCell(addr).value = { formula, result: 175 };
  const zip = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const insert = async (file, token, contents) =>
    zip.file(file, (await zip.file(file).async("text")).replace(token, contents + token));
  const ids = links.map((_, i) => "ext" + (links.length - i));
  const book = "xl/workbook.xml";
  zip.file(book, (await zip.file(book).async("text")).replace("</sheets>", "</sheets><externalReferences>" +
    ids.map(id => '<externalReference r:id="' + id + '"/>').join("") + "</externalReferences>"));
  for (const [i, { data, extra = "", names = "", name = "prices.xlsx" }] of links.entries()) {
    const n = i + 1;
    await insert("xl/_rels/workbook.xml.rels", "</Relationships>",
      '<Relationship Id="' + ids[i] + '" Type="' + ns + '/externalLink" Target="' + path(n).slice(3) + '"/>');
    await insert("[Content_Types].xml", "</Types>", '<Override PartName="/' + path(n) +
      '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>');
    zip.file(path(n), '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' +
      ns + '"><externalBook r:id="rId1"><sheetNames><sheetName val="Price List"/>' + names +
      '</sheetNames><sheetDataSet><sheetData sheetId="0">' + data + "</sheetData>" + extra +
      "</sheetDataSet></externalBook></externalLink>");
    zip.file(relPath(n), '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="' + ns + '/externalLinkPath" Target="file:///__cws_fixture__/' +
      n + "/" + name + '" TargetMode="External"/></Relationships>');
  }
  return zip.generateAsync({ type: "nodebuffer" });
}

async function unchanged(zip, original, count) {
  const input = await JSZip.loadAsync(original);
  for (let n = 1; n <= count; n++) {
    for (const part of [path(n), relPath(n)])
      assert.equal(await zip.file(part).async("text"), await input.file(part).async("text"), part);
  }
}

function results(cells, formulas, expected) {
  for (const [key, value] of Object.entries(expected)) {
    saved(cells, key, value);
    assert.equal(cells[key].f, formulas[key], key);
  }
}

test("External references / typed aggregates, address consumers, range endpoints and stale records", async t => {
  const formulas = {}, expected = {}, calc = {};
  const div = "#DIV/0!", na = "#N/A";
  const functions = ["?", "SUM(?)", "COUNT(?)", "COUNTA(?)", "MAX(?)", "MIN(?)", "AVERAGE(?)", "PRODUCT(?)",
    "ISREF(?)", "ROW(?)", "COLUMN(?)", "ROWS(?)", "COLUMNS(?)", 'CELL("contents",?)'];
  const text = ["12", 0, 0, 1, 0, 0, div, 0, true, 2, 2, 1, 1, "12"];
  const missing = row => [ref, ref, 0, 1, ref, ref, ref, ref, true, row, 2, 1, 1, ref];
  const numeric = (n, row) => [n, n, 1, 1, n, n, n, n, true, row, 2, 1, 1, n];
  for (const [col, area, values] of [
    ["A", "B2", text],
    ["B", "B3", [true, 0, 0, 1, 0, 0, div, 0, true, 3, 2, 1, 1, true]],
    ["C", "B4", numeric(5, 4)],
    ["D", "B5", [na, na, 0, 1, na, na, na, na, true, 5, 2, 1, 1, na]],
    ["E", "B6", missing(6)],
    ["F", "B2:B4", [null, 5, 1, 3, 5, 5, 5, 5, true, 2, 2, 3, 1, "12"]],
    ["G", "B2:B2", text], ["H", "B8", numeric(14, 8)], ["I", "B9", missing(9)],
  ]) {
    for (const [j, value] of values.entries()) {
      if (value === null) continue;
      const key = col + (j + 1);
      formulas[key] = functions[j].replace("?", source + area);
      expected[key] = value;
      // Calc converts linked logical values to numbers. Force a real
      // external-link recalculation on the shared text and numeric cases.
      // CELL("contents") also writes numbers as strings in Calc. Test
      // its returned value separately from the Excel cache type above.
      if ("ACGH".includes(col) && j < 13) calc[key] = value;
    }
  }
  for (const [i, [formula, value]] of [
    ["INDEX(?B2:B4,3)", 5], ["ISREF(INDEX(?B2:B4,3))", true],
    ["ROW(INDEX(?B2:B4,2))", 3], ["COLUMN(INDEX(?B2:B4,1))", 2],
    ["SUM(INDEX(?B2:B4,1))", 0], ["COUNT(INDEX(?B2:B4,2))", 0],
    ["SUM(?B2:?B4)", 5], ["SUM(?$b$2:$b$4)", 5],
    ["SUM(?XFE1)", ref], ["SUM(?A1048577)", ref],
    ["SUM(_xlfn.ANCHORARRAY(?B4))", ref], ["SUM('[1]Bad'!B4)", ref],
    ["SUM('[1]stale'!B4)", ref], ["OFFSET(?B3,1,0)", 5],
  ].entries()) {
    const key = "J" + (i + 1);
    formulas[key] = formula.replaceAll("?", source);
    expected[key] = value;
  }
  const link = { data, names: '<sheetName val="stale"/>',
    extra: '<sheetData sheetId="1" refreshError="true">' + cell("B4", "n", 123) + "</sheetData>" };
  const e = await openEditor(t, () => fixture(formulas, [link]), "typed-links");
  const checks = [];
  await e.cycle(expected, async (cells, { zip }) => {
    results(cells, formulas, expected);
    await unchanged(zip, e.original, 1);
    checks.push({ zip, values: calc, verify(recalculated) {
      for (const key of ["A14", "C14", "H14"]) assert.equal(recalculated[key].v, String(expected[key]), key);
    } });
  });
  await recalculate(checks);
});

test("External references / reject ambiguous identities, malformed records and cross-book ranges", async t => {
  const item = cell("B4", "n", 67);
  const links = [
    { data, names: '<sheetName val="Old"/><sheetName val="Doubled"/><sheetName val="O&apos;Neil"/>',
      extra: "<sheetData>" + item + "</sheetData>" +
        '<sheetData sheetId="1" refreshError="1">' + item + "</sheetData>" +
        '<sheetData sheetId="2">' + item + item + "</sheetData>" +
        '<sheetData sheetId="3" refreshError="false">' + item + "</sheetData>" +
        '<sheetData sheetId="7">' + item + "</sheetData>" },
    { data: cell("B4", "n", 29), name: "PRICES.xlsx" },
  ];
  const definitions = {
    A1: [source + "B4", 5], A2: ["'[2]price list'!$B$4", 29], A3: ["'[prices.xlsx]Price List'!B4", ref],
    A4: ["'[1]Old'!B4", ref], A5: ["'[1]Doubled'!B4", ref], A6: ["'[1]O''Neil'!B4", 67],
    A7: [source + "B7", ref], A8: [source + "B0", ref], A9: [source + "B01", ref],
    A10: ["'[0]Price List'!B4", ref], A11: ["ISREF('[7]Price List'!B4)", false],
    A12: ["SUM(" + source + "B4:'[2]Price List'!B4)", ref],
    A13: ["SUM(" + source + "B4:'[1]O''Neil'!B4)", ref],
    A14: ['INDIRECT("' + source + 'B4")', ref],
    B1: ["SUM(" + source + "B2,12,TRUE)", 13], B2: ["PRODUCT(" + source + "B2,1)", 1],
    B3: ["PRODUCT(" + source + "B3,0)", 0], B4: ["PRODUCT(" + source + "B3,3)", 3],
    B5: ["SUM(" + source + "B4,'Price List'!B4)", 1004],
    B6: ['CELL("row",INDEX(' + source + "B2:B4,2))", 3],
    B7: ['CELL("col",OFFSET(' + source + "B4,-1,0))", 2],
    B8: ['CELL("contents",INDEX(' + source + "B2:B4,2))", true],
    B9: ["PRODUCT(1,1)", 1], B10: ["PRODUCT(C1:C5)", 0],
    B11: ["PRODUCT(C1:C5,7)", 7], B12: ["PRODUCT(C1:C6,6)", 6],
    B13: ["SUM(" + source + "B4:B2)", 5], B14: ["PRODUCT(" + source + "B5)", "#N/A"],
    D1: ["ROWS(INDEX(" + source + "B4:B5,2))", 1],
    D2: ["COLUMNS(OFFSET(" + source + "B4,1,0))", 1],
    D3: ["ROWS(" + source + "B5:" + source + "B5)", 1],
    D4: ["ISREF(" + source + "XFE1)", false], D5: ["ROW(" + source + "XFD1048576)", 1048576],
    D6: ["COLUMN(" + source + "XFD1048576)", 16384],
    D7: ["IFERROR(" + source + "B6,99)", 99],
    D8: ["SUM(" + source + "B2:'Price List'!B4)", ref],
  };
  const formulas = {}, expected = {};
  for (const [k, [formula, value]] of Object.entries(definitions)) {
    formulas[k] = formula;
    expected[k] = value;
  }
  const e = await openEditor(t, () => fixture(formulas, links), "link-identities");
  await e.cycle(expected, async (cells, { zip }) => {
    results(cells, formulas, expected);
    await unchanged(zip, e.original, 2);
  });
});

async function refresh(p, valid) {
  const w = new Excel.Workbook();
  const source = w.addWorksheet("PRICE LIST");
  source.getCell("B2").value = { text: "15", hyperlink: "https://example.invalid/" };
  source.getCell("B3").value = false;
  source.getCell("B4").value = 19;
  source.getCell("B5").value = valid ? { error: "#DIV/0!" } : { formula: "1+1" };
  source.getCell("B8").value = 23;
  await selectSource(p, await w.xlsx.writeBuffer(), valid && ["A1", "19"]);
}

async function selectSource(p, buffer, ready) {
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-refresh-menu"]');
  await p.click('[data-data-menu-action="workbook-links"]');
  const choose = p.waitForEvent("filechooser");
  await p.click('[data-data-dialog-action="workbook-link-update"]');
  await (await choose).setFiles({
    name: "prices.xlsx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer,
  });
  if (!ready) {
    await p.locator("#messageBox").waitFor({ state: "visible" });
    assert.match(await p.locator("#messageBoxText").innerText(), /保存済みの値は変更されていません/);
    await p.locator("#messageBox [data-message-box-close]").first().click();
  } else {
    await p.waitForFunction(([key, value]) =>
      document.querySelector('.sheet-cell[data-address="' + key + '"] .cell-content')?.textContent === value, ready);
  }
  await p.keyboard.press("Escape");
}

test("External references / atomic refresh, failed source, undo, redo and reimport", async t => {
  const formulas = { A1: source + "B4", A2: source + "B2", A3: source + "B3", A4: source + "B5",
    A5: source + "B8", A6: "SUM(" + source + "B2:B4)", A7: "SUM(INDEX(" + source + "B2:B4,1))",
    A8: "OFFSET(" + source + "B3,1,0)" };
  const before = { A1: 5, A2: "12", A3: true, A4: "#N/A", A5: 14, A6: 5, A7: 0, A8: 5 };
  const after = { A1: 19, A2: "15", A3: false, A4: "#DIV/0!", A5: 23, A6: 19, A7: 0, A8: 19 };
  const e = await openEditor(t, () => fixture(formulas), "refresh");
  await e.display(before);
  await refresh(e.p, false);
  await e.cycle(before, async (cells, { zip }) => {
    results(cells, formulas, before);
    await unchanged(zip, e.original, 1);
  });
  await refresh(e.p, true);
  await e.display(after);
  await e.p.keyboard.press("Control+z");
  await e.tick();
  await e.display(before);
  await e.p.keyboard.press("Control+y");
  await e.cycle(after, async (cells, { zip }) => {
    results(cells, formulas, after);
    const input = await JSZip.loadAsync(e.original);
    assert.equal(await zip.file(relPath(1)).async("text"), await input.file(relPath(1)).async("text"));
    assert.match(await zip.file(path(1)).async("text"), /<v>19<\/v>/);
  });
});

test("External references / link swaps and lost content types allow cancellation before download", async t => {
  const formulas = { A1: source + "B4", A2: "'[2]Price List'!B4" }, expected = { A1: 5, A2: 29 };
  const links = [{ data }, { data: cell("B4", "n", 29), name: "other.xlsx" }];
  const e = await openEditor(t, () => fixture(formulas, links), "guard-links");
  for (const reason of ["link order", "content type"]) {
    await e.p.evaluate(reason => {
      const original = XMLSerializer.prototype.serializeToString;
      window.undoFault = () => { XMLSerializer.prototype.serializeToString = original; };
      XMLSerializer.prototype.serializeToString = function (node) {
        const copy = node.cloneNode(true);
        if (reason === "link order") {
          const refs = copy.querySelector("externalReferences");
          if (refs?.childElementCount === 2) refs.append(refs.firstElementChild);
        } else {
          copy.querySelector('Override[PartName="/xl/externalLinks/externalLink1.xml"]')?.remove();
        }
        return original.call(this, copy);
      };
    }, reason);
    await e.save("xlsx", false);
    await e.p.evaluate(() => window.undoFault());
    assert.equal(e.downloads.length, 0);
    assert.ok(e.prompts.shift()?.includes("externalReferences [1] / " + reason), reason);
    await e.display(expected);
  }
  await e.cycle(expected, async (cells, { zip }) => {
    results(cells, formulas, expected);
    await unchanged(zip, e.original, 2);
  });
});

test("External references / final archive audit detects cache changes, link substitution and missing parts", async t => {
  const dom = new JSDOM(), original = globalThis.DOMParser;
  globalThis.DOMParser = dom.window.DOMParser;
  t.after(() => {
    if (original) globalThis.DOMParser = original;
    else delete globalThis.DOMParser;
    dom.window.close();
  });
  const originalBytes = await fixture({ A1: source + "B4" });
  const zip = await JSZip.loadAsync(originalBytes), model = {};
  const xml = await zip.file("xl/workbook.xml").async("text");
  assert.ok(await readExternalBooks(zip, model, xml));
  for (const [file, from, to, reason] of [
    [path(1), "<v>5</v>", "<v>99</v>", "externalReferences [1] / cache"],
    [relPath(1), "prices.xlsx", "different.xlsx", "externalReferences [1] / target"],
    [relPath(1), null, null, "externalReferences"],
    ["xl/_rels/workbook.xml.rels", 'Id="ext1"', 'Id="other"', "externalReferences"],
    ["xl/workbook.xml", "</sheets>", "</sheets>", null],
  ]) {
    const altered = await JSZip.loadAsync(originalBytes);
    if (from) altered.file(file, (await altered.file(file).async("text")).replace(from, to));
    else altered.remove(file);
    const issues = [];
    await verifyExternalBooks(altered, model, (...args) => issues.push(args));
    assert.deepEqual(issues, reason ? [["loss", reason]] : []);
  }
});

function typedFormulas() {
  const singles = ["?", "ISBLANK(?)", "COUNT(?)", "COUNTA(?)", "COUNTBLANK(?)", "SUM(?)", "AVERAGE(?)",
    "TYPE(?)", "LEN(?)", "ISNUMBER(?)", "ISTEXT(?)", "IFERROR(?,91)", '?&"!"', "ISREF(?)"];
  const index = "INDEX(?B2:B5,1)";
  const columns = Object.fromEntries([..."ABCDEFGH"].map((c, i) =>
    [c, singles.map(f => f.replace("?", source + "B" + (i + 2)))]));
  columns.I = ["ISBLANK(" + index + ")", "ISBLANK(OFFSET(?B4,-2,0))", "COUNT(?B2:B8)", "COUNTA(?B2:B8)",
    "COUNTBLANK(?B2:B8)", "SUM(?B2:B8)", "AVERAGE(?B2:B8)", "COUNTBLANK(" + index + ")",
    "COUNTA(" + index + ")", "COUNT(" + index + ")", "SUM(" + index + ")", "ISBLANK(?B2:B2)",
    "ISBLANK(?B4)", "ISREF(?B2:B8)"];
  columns.J = ["ISBLANK(?B5)", "ISBLANK(?B3)", "COUNT(?B2:B5)", "COUNTA(?B2:B5)", "COUNTBLANK(?B2:B5)",
    "SUM(?B2:B5)", "AVERAGE(?B2:B5)", "ISLOGICAL(?B6)", "ISLOGICAL(?B7)", "ISERROR(?B9)",
    "COUNTBLANK(?B4:B5)", 'IF(?B2="","Y","N")', 'IF(?B3="","Y","N")', "ISREF(?B2:B5)"];
  return Object.assign({}, ...Object.entries(columns).map(([c, list]) =>
    column(c, list.map(f => f.replaceAll("?", source)))));
}

function typedExpected(n, text) {
  const div = "#DIV/0!", na = "#N/A";
  return {
    ...column("A", [0, true, 0, 0, 1, 0, div, 1, 0, false, false, 0, "!", true]),
    ...column("B", [0, false, 1, 1, 0, 0, 0, 1, 1, true, false, 0, "0!", true]),
    ...column("C", ["", false, 0, 1, 1, 0, div, 2, 0, false, true, "", "!", true]),
    ...column("D", [n, false, 1, 1, 0, n, n, 1, 2, true, false, n, n + "!", true]),
    ...column("E", [false, false, 0, 1, 0, 0, div, 4, 5, false, false, false, "FALSE!", true]),
    ...column("F", [true, false, 0, 1, 0, 0, div, 4, 4, false, false, true, "TRUE!", true]),
    ...column("G", [text, false, 0, 1, 0, 0, div, 2, 2, false, true, text, text + "!", true]),
    ...column("H", [na, false, 0, 1, 0, na, na, 16, na, false, false, 91, na, true]),
    ...column("I", [true, true, 2, 6, 2, n, n / 2, 1, 0, 0, 0, true, false, true]),
    ...column("J", [false, false, 2, 3, 2, n, n / 2, true, true, true, 1, "Y", "N", true]),
  };
}

async function priceSource(useFormulas) {
  const w = new Excel.Workbook(), s = w.addWorksheet("Price List");
  for (const [i, value] of [null, 0, "", 17, false, true, "23", { error: "#N/A" }].entries())
    s.getCell("B" + (i + 2)).value = value;
  const bytes = await w.xlsx.writeBuffer();
  if (!useFormulas) return bytes;
  const zip = await JSZip.loadAsync(bytes), file = "xl/worksheets/sheet1.xml";
  const raw = await zip.file(file).async("text");
  zip.file(file, raw.replace(/<c r="B4".*?<\/c>/, '<c r="B4" t="str"><f>""</f><v/></c>')
    .replace('r="B6" t="b"><v>0', 'r="B6" t="b"><v>false'));
  return zip.generateAsync({ type: "nodebuffer" });
}

test("External references / 420 checks distinguish known blanks, zero, cached empty strings and errors", async t => {
  const link = '<row r="2"><cell r="B2"/></row>' + cell("B3", "n", "0") + cell("B4", "str", "") +
    cell("B5", "n", "12") + cell("B6", "b", "false") + cell("B7", "b", 1) +
    cell("B8", "str", "12") + cell("B9", "e", "#N/A");
  const formulas = typedFormulas(), checks = [];
  const e = await openEditor(t, () => fixture(formulas, [{ data: link }]), "linked-blank");
  for (const mode of ["original", "values", "formulas"]) {
    const initial = mode === "original";
    if (!initial) {
      await e.open(mode + ".xlsx", e.original);
      await selectSource(e.p, await priceSource(mode === "formulas"), ["D1", "17"]);
    }
    const expected = initial ? typedExpected(12, "12") : typedExpected(17, "23");
    assert.equal(Object.keys(expected).length, 140);
    await e.cycle(expected, async (cells, { zip }) => {
      results(cells, formulas, expected);
      if (initial) await unchanged(zip, e.original, 1);
      const doc = new JSDOM(await zip.file(path(1)).async("text"), { contentType: "text/xml" });
      const record = k => doc.window.document.querySelector('cell[r="' + k + '"]');
      assert.ok(record("B2"));
      assert.equal(record("B2").querySelector("v"), null);
      assert.equal(record("B3").querySelector("v").textContent, "0");
      assert.equal(record("B4").getAttribute("t"), "str");
      assert.equal(record("B4").querySelector("v").textContent, "");
      doc.window.close();
      // Calc collapses some text and logical types in its external cache.
      // Force a fresh independent result for all blank and numeric columns.
      const values = Object.fromEntries(Object.entries(expected).filter(([key]) => /^[ABD]/.test(key)));
      checks.push({ zip, values });
    });
  }
  await recalculate(checks);
});

test("COUNTBLANK / valid error cells remain occupied, unavailable references propagate", async t => {
  const defs = [
    ["COUNTBLANK(" + source + "B5)", 0],
    ["COUNTBLANK(OFFSET(" + source + "B4,1,0))", 0],
    ["COUNTBLANK(INDEX(" + source + "B4:B5,2))", 0],
    ["COUNTBLANK(" + source + "B9)", ref],
    ["COUNTBLANK(" + source + "B6)", ref],
    ["COUNTBLANK('[2]Price List'!B4)", ref],
    ['COUNTBLANK(INDIRECT("' + source + 'B4"))', ref],
    ["COUNTBLANK(B1)", 0], ["COUNTBLANK(B2)", 0], ["COUNTBLANK(B1:B2)", 0],
    ["COUNTBLANK(INDEX(B1:B3,1))", 0], ["COUNTBLANK(OFFSET(B1,1,0))", 0],
    ["COUNTBLANK(OFFSET(B1,-1,0))", ref], ["COUNTBLANK(B3)", 1],
  ];
  const formulas = { ...column("A", defs.map(d => d[0])), B1: "NA()", B2: "1/0" };
  const expected = { ...column("A", defs.map(d => d[1])), B1: "#N/A", B2: "#DIV/0!" };
  const e = await openEditor(t, () => fixture(formulas), "blank-errors");
  await e.cycle(expected, cells => results(cells, formulas, expected));
});

test("External refresh / serial precision, date epoch, rich text and atomic rejection of corrupt source records", async t => {
  const defs = ["B2", "B3", "B4", "B5", "B6", "B7", "B8"];
  const formulas = column("A", defs.map(k => source + k));
  const addresses = defs.map(k => cell(k, "n", 50)).join("");
  const e = await openEditor(t, () => fixture(formulas, [{ data: addresses }]), "external-sources");
  const zip = await JSZip.loadAsync(await priceSource(false));
  const file = "xl/worksheets/sheet1.xml";
  const template = await zip.file(file).async("text");
  const body = [
    '<c r="B2"><v>3.125000000001</v></c>',
    '<c r="B3" t="inlineStr"><is><r><t>東</t></r><r><t>京</t></r><rPh sb="0" eb="2"><t>とうきょう</t></rPh></is></c>',
    '<c r="B4" t="d"><v>1904-01-02T12:00:00Z</v></c>',
    '<c r="B5" t="b"><f>1=2</f><v>false</v></c>',
    '<c r="B6" t="str"><f>""</f><v/></c>',
    '<c r="B7" s="0"/>',
    '<c r="B8" t="s"><v>1</v></c>',
  ];
  const input = last => {
    const rows = [...body.slice(0, -1), last].map((v, i) => '<row r="' + (i + 2) + '">' + v + "</row>").join("");
    zip.file(file, template.replace(/<sheetData>.*?<\/sheetData>/, "<sheetData>" + rows + "</sheetData>"));
    return zip.generateAsync({ type: "nodebuffer" });
  };
  const untouched = column("A", defs.map(() => 50));
  for (const bad of [
    '<c r="B8"><v>1e10bad</v></c>', '<c r="B8" t="s"><v>99</v></c>',
    '<c r="B8"><f>1+1</f></c>', '<c r="B8" t="b"><v>bad</v></c>',
    '<c r="B8"><v>2</v><v>3</v></c>', '<c r="B8"><v>2</v></c><c r="B8"><v>3</v></c>',
  ]) {
    await selectSource(e.p, await input(bad), false);
    await e.display(untouched);
  }
  await e.cycle(untouched, async (cells, { zip }) => {
    results(cells, formulas, untouched);
    await unchanged(zip, e.original, 1);
  });
  for (const mac of [false, true]) {
    const book = await zip.file("xl/workbook.xml").async("text");
    if (mac) zip.file("xl/workbook.xml", book.replace("<workbookPr ", '<workbookPr date1904="1" '));
    const serial = mac ? 1.5 : 1463.5;
    const expected = column("A", [3.125000000001, "東京", serial, false, "", 0, "23"]);
    await selectSource(e.p, await input(body.at(-1)), ["A3", mac ? "1.5" : "1,463.5"]);
    await e.cycle(expected, async (cells, { zip }) => {
      results(cells, formulas, expected);
      const link = await zip.file(path(1)).async("text");
      assert.match(link, /<v>3\.125000000001<\/v>/);
      assert.doesNotMatch(link, /とうきょう/);
    });
  }
});

test("External references / decode text once and protect refreshed external caches", async t => {
  const formulas = { A1: source + "B2", A2: source + "B3", B1: "LEN(A1)", B2: "LEN(A2)" };
  const initial = cell("B2", "str", "A_x000D_B") + cell("B3", "str", "_x005F_x000D_");
  const e = await openEditor(t, () => fixture(formulas, [{ data: initial }]), "external-text");
  await e.display({ A1: "A\nB", A2: "_x000D_", B1: 3, B2: 7 });
  const w = new Excel.Workbook(), sheet = w.addWorksheet("Price List");
  sheet.getCell("B2").value = "_x005F_x0041_";
  sheet.getCell("B3").value = { formula: '"X"&CHAR(13)&"Y"', result: "X_x000D_Y" };
  await selectSource(e.p, await w.xlsx.writeBuffer(), ["B1", "7"]);
  await e.cycle({ A1: "_x0041_", A2: "X\nY", B1: 7, B2: 3 }, async (cells, { zip }) => {
    saved(cells, "A1", "_x005F_x0041_");
    saved(cells, "A2", "X_x000D_Y");
    const part = await zip.file(path(1)).async("text");
    assert.match(part, /<v>_x005F_x0041_<\/v>/);
    assert.match(part, /<v>X_x000D_Y<\/v>/);
  });
});
