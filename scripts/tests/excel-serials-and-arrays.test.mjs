import test from "node:test";
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import { assertWorkbookCases } from "./helpers/excel-cases.mjs";

const fixture = (name) => readFile(new URL("./fixtures/excel-13c5f53/" + name, import.meta.url));
const expected = JSON.parse(await fixture("expected.json"));
const changes = {
  labels: ["A2", "A"],
  returns: ["A1", "w"],
  codes: ["B2", "27"],
  stock: ["A1", "gone"],
  calendar1900: ["A1", "45352"],
  calendar1904: ["A1", "43890"],
  batch: ["C1", "4"],
};
async function emit(name, bytes) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/serials-" + name + ".xlsx", bytes);
}
const cases = Object.values(expected).flatMap(Object.values);
assert.equal(cases.length, 258);
assert.equal(
  cases.reduce((n, row) => n + row.length - 1, 0),
  386,
);
assertWorkbookCases({ expected, changes, fixture, emit, prefix: "Serials, criteria and array evaluation" });

const parse = async (z, path) =>
  new JSDOM(await z.file("xl/" + path + ".xml").async("string"), { contentType: "text/xml" }).window.document;
async function inspect(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const sheet = await parse(zip, "worksheets/sheet1");
  const cell = (a) => sheet.querySelector('c[r="' + a + '"]');
  const value = (a) => cell(a)?.querySelector("v")?.textContent;
  const strings = zip.file("xl/sharedStrings.xml")
    ? (await parse(zip, "sharedStrings")).querySelectorAll("si")
    : [];
  return { zip, sheet, cell, value, rich: (a) => strings[+value(a)] };
}
async function opened(t, name) {
  const ui = await session(t);
  await ui.open(name + ".xlsx", await fixture(name + ".xlsx"));
  t.after(() => assert.deepEqual([...ui.errors, ...ui.prompts], []));
  return {
    ...ui,
    async cycle(round) {
      const bytes = await ui.save();
      await emit(name + "-" + round, bytes);
      await ui.open(name + "-saved.xlsx", bytes);
      return inspect(bytes);
    },
  };
}

for (const epoch of [1900, 1904]) {
  const serial = epoch === 1904 ? 43889 : 45351;
  test("Calendar serials remain stable across three unedited saves / " + epoch, async (t) => {
    const name = "serial" + epoch,
      { grid, cycle } = await opened(t, name);
    const labels = [
      "20240229",
      "2024-02-29",
      "2024/02/29",
      "202402",
      "0229",
      "29022024",
      "2024",
      "02",
      "29",
      "2024-02",
      "2024.02.29",
      "2024年2月29日",
    ];
    for (let pass = 0; pass <= 3; pass++) {
      if (pass) {
        const saved = await cycle(pass);
        const old = await inspect(await fixture(name + "-" + (pass - 1) + ".xlsx"));
        assert.equal(+old.value("A1"), serial + (epoch === 1904 ? 1462 * pass : 0));
        for (let i = 1; i <= 13; i++) {
          assert.equal(+saved.value("A" + i), serial);
          assert.equal(+saved.value("C" + i), 2024);
          assert.equal(saved.value("D" + i), "1");
        }
        assert.equal(+saved.value("A14"), 1.5);
      }
      for (const [i, want] of labels.entries()) assert.equal(await grid("A" + (i + 1)), want, "row " + (i + 1));
      assert.equal(await grid("A14"), "36:00");
      assert.equal(await grid("A15"), "1.50");
    }
  });
  test("Elapsed time and single calendar tokens use the unformatted value / " + epoch, async (t) => {
    const name = "duration" + epoch,
      { grid, cycle } = await opened(t, name);
    const old = await inspect(await fixture(name + "-0.xlsx"));
    const shown = ["36:00", "36:00:00", "2160:00", "129600", "12:00:00", "2024", "02", "29"];
    for (let i = 1; i <= 8; i++) assert.equal(await grid("A" + i), shown[i - 1]);
    const saved = await cycle(1);
    for (let i = 1; i <= 8; i++) {
      assert.equal(await grid("A" + i), shown[i - 1]);
      assert.equal(await grid("C" + i), shown[i - 1]);
      assert.equal(+saved.value("A" + i), i <= 4 ? 1.5 : i === 5 ? 0.5 : serial);
      assert.equal(+saved.value("A" + i), +old.value("A" + i));
      assert.equal(+saved.value("D" + i), i <= 4 ? 36 : i === 5 ? 12 : 2024);
      assert.equal(saved.value("E" + i), "1");
    }
  });
}
test("1904 formatted cells and unformatted numbers agree after input", async (t) => {
  const { edit, cycle, grid } = await opened(t, "stamp");
  for (const [i, want] of ["20240229", "20240301"].entries()) {
    if (i) await edit("A1", "43890");
    const saved = await cycle(i);
    const previous = await inspect(await fixture("stamp-" + i + ".xlsx"));
    assert.equal(+previous.value("A4"), 43889 + 1462 * (i + 1));
    assert.equal(+saved.value("A1"), 43889 + i);
    assert.equal(+saved.value("A4"), 43889);
    assert.equal(saved.value("C1"), want);
    assert.equal(await grid("A1"), want);
    assert.equal(await grid("C1"), want);
    assert.equal(+saved.value("D1"), 2024);
  }
});
test("XLOOKUP vectors retain all array masters, members, metadata and totals", async (t) => {
  const { cycle, grid } = await opened(t, "arrays");
  for (let pass = 0; pass < 3; pass++) {
    const old = await inspect(await fixture("arrays-" + pass + ".xlsx"));
    assert.equal(old.cell("D2"), null);
    const saved = await cycle(pass);
    assert.ok(saved.zip.file("xl/metadata.xml"));
    for (const [col, [first, last]] of Object.entries({
      D: [20, 10],
      E: [10, 20],
      F: [1, 2],
      G: [1, 2],
      H: [2, 1],
      I: [10, 20],
      J: [20, 1],
    })) {
      const start = col + 1,
        end = col === "J" ? "K1" : col + 2;
      assert.equal(saved.cell(start).getAttribute("cm"), "1");
      assert.equal(saved.cell(start).querySelector("f").getAttribute("ref"), start + ":" + end);
      for (const [a, w] of [
        [start, first],
        [end, last],
        [col + 4, first + last],
      ]) {
        assert.equal(+saved.value(a), w, a);
        assert.equal(await grid(a), String(w), a);
      }
    }
  }
});
test("Dynamic array imports avoid implicit intersection and do not evaluate unused errors", async (t) => {
  const { cycle, edit, grid } = await opened(t, "modern");
  for (let pass = 0; pass < 2; pass++) {
    if (pass) await edit("C1", "4");
    const k = pass ? 40 : 20;
    const old = await inspect(await fixture("modern-" + pass + ".xlsx"));
    assert.equal(+old.value("D7"), 0);
    const saved = await cycle(pass);
    for (const [i, w] of [k + 10, k + 10, k + 10, k + 10, 30, k, k, k, k, 20, 20, 20].entries()) {
      assert.equal(+saved.value("D" + (i + 1)), w, "D" + (i + 1));
      assert.equal(await grid("D" + (i + 1)), String(w));
    }
    assert.equal(+saved.value("E1"), k);
    assert.equal(+saved.value("E2"), 10);
  }
});
for (const name of ["formats", "runstyle"])
  test("Run-level effects survive save, unrelated edit and HTML / " + name, async (t) => {
    const { cycle, open, edit, save } = await opened(t, name);
    for (let pass = 0; pass < 2; pass++) {
      if (pass) {
        await open("archive.html", await save("html"));
        await edit("B1", "7");
      }
      const old = await inspect(await fixture(name + "-" + pass + ".xlsx"));
      assert.equal(old.rich("A1").querySelector("strike"), null);
      const saved = await cycle(pass);
      assert.ok(saved.rich("A1").querySelector("r:first-child rPr strike"));
      assert.equal(
        saved.rich("A2").querySelector("r:last-child vertAlign")?.getAttribute("val"),
        "superscript",
      );
      assert.equal(
        saved
          .rich(name === "formats" ? "A4" : "A3")
          .querySelector("r:last-child vertAlign")
          ?.getAttribute("val"),
        "subscript",
      );
      assert.equal(+saved.value("B1"), pass ? 7 : 5);
      if (name === "formats") {
        assert.equal(saved.rich("A3").querySelector("color").getAttribute("theme"), "4");
        assert.equal(saved.rich("A3").querySelector("u").getAttribute("val"), "double");
        assert.equal(saved.sheet.querySelector("hyperlink").getAttribute("tooltip"), "Go here");
        for (const [i, w] of ["=1+2", "00123", "01-02", "#REF!", "  foo  "].entries())
          assert.equal(saved.rich("A" + (10 + i)).textContent, w);
      } else assert.ok(saved.rich("A4").querySelector("b"));
    }
  });

test("Original protected cells and formula visibility survive XLSX and HTML", async (t) => {
  const { p, edit, save, open, cycle } = await opened(t, "guard0");
  for (const pass of [1, 2]) {
    if (pass === 2) await open("guard.html", await save("html"));
    for (const a of ["B1", "B2", "C4"]) {
      await p.click('.sheet-cell[data-address="' + a + '"]');
      assert.equal(await p.inputValue("#formulaInput"), "");
    }
    for (const a of ["A1", "C1", "C2", "C3", "C4", "C22"]) await edit(a, String(69 + pass));
    const saved = await cycle(pass),
      archived = await inspect(await fixture("guard" + pass + ".xlsx"));
    for (const a of ["A1", "C1", "C2", "C3", "C4", "C22", "B1", "B2"]) {
      const content = (d) => d.cell(a).querySelector("f")?.textContent ?? d.value(a);
      // Compare editable percentage cells in the same units as the
      // percentage the user entered. Keep all protected values unchanged.
      if (a === "C1" || a === "C22") {
        assert.equal(content(archived), String(69 + pass));
        assert.equal(content(saved), String((69 + pass) / 100));
        if (a === "C1") assert.equal(await p.locator('.sheet-cell[data-address="C1"] .cell-content').textContent(), (69 + pass) + ".00%");
      } else assert.equal(content(saved), content(archived), a);
    }
    for (const a of ["F1", "F2", "F3"]) assert.equal(saved.value(a), "#N/A");
  }
});
test("XLSB save still warns before flattening a formula", async (t) => {
  const { open, grid, save, edit, prompts, errors, downloads } = await session(t);
  const XLSX = await import("@e965/xlsx");
  const parse = (bytes) => XLSX.read(bytes, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
  const orig = await fixture("binary.xlsb");
  assert.equal(parse(orig).f, "$A$1");
  await open("binary.xlsb", orig);
  await edit("A1", "19");
  assert.equal(await grid("A2"), "19");
  await save("xlsb", false);
  assert.equal(downloads.length, 0);
  assert.match(prompts.at(-1), /XLSB/);
  const saved = parse(await save("xlsb"));
  if (!saved.f) assert.equal(prompts.length, 2);
  assert.equal(saved.v, parse(await fixture("binary-0.xlsb")).v);
  assert.deepEqual(errors, []);
});
test("Removing run properties during serialization can be declined without losing the current edit", async (t) => {
  const { open, p, save, edit, grid, prompts, downloads, errors } = await session(t);
  await open("formats.xlsx", await fixture("formats.xlsx"));
  await edit("B1", "87");
  await p.evaluate(() => {
    const original = XMLSerializer.prototype.serializeToString;
    window.undoDamage = () => (XMLSerializer.prototype.serializeToString = original);
    XMLSerializer.prototype.serializeToString = function (node) {
      const text = original.call(this, node);
      return (node.documentElement || node).localName === "sst"
        ? text.replace(/<(?:strike|vertAlign)\b[^>]*\/>/g, "")
        : text;
    };
  });
  await save("xlsx", false);
  assert.equal(downloads.length, 0);
  for (const a of ["A1", "A2", "A4"]) assert.match(prompts.at(-1), new RegExp("Sales!" + a + ".*rich text"));
  await p.evaluate(() => window.undoDamage());
  assert.equal(await grid("B1"), "87");
  const clean = await inspect(await save());
  assert.ok(clean.rich("A1").querySelector("strike"));
  assert.equal(+clean.value("B1"), 87);
  assert.equal(prompts.length, 1);
  assert.deepEqual(errors, []);
});

test("Saved-part audit reports changed serials, missing spill children, range and metadata, but accepts a deliberate resize", async () => {
  const { verifyValueSemantics } = await import("../../src/modules/workbook/excel-value-audit.js");
  const xml = (s) => new JSDOM(s, { contentType: "text/xml" }).window.document.documentElement;
  const serial = {
    row: 1,
    col: 1,
    raw: 45351,
    numFmt: "yyyymmdd",
    excelSerial: { raw: 45351, value: 43889, format: "yyyymmdd", mac: true },
  };
  const anchor = {
    row: 1,
    col: 2,
    formula: "=SEQUENCE(2)",
    excelArray: { formula: "=SEQUENCE(2)", ref: "B1:B2" },
  };
  const model = { sheets: [{ name: "Test", cells: { "1:1": serial, "1:2": anchor } }] };
  let data = [[1], [2]];
  async function check({
    value = 43889,
    ref = "B1:B2",
    member = '<c r="B2"><v>2</v></c>',
    meta = true,
    epoch = 1,
  } = {}) {
    const z = new JSZip(),
      loss = [];
    z.file("xl/workbook.xml", '<workbook><workbookPr date1904="' + epoch + '"/></workbook>');
    if (meta) z.file("xl/metadata.xml", '<metadata><dynamicArrayProperties fDynamic="1"/></metadata>');
    z.file(
      "xl/worksheets/sheet1.xml",
      '<worksheet><sheetData><row><c r="A1"><v>' +
        value +
        '</v></c><c r="B1" cm="1"><f t="array" ref="' +
        ref +
        '">_xlfn.SEQUENCE(2)</f><v>1</v></c></row><row>' +
        member +
        "</row></sheetData></worksheet>",
    );
    await verifyValueSemantics(
      z,
      model,
      (kind, msg) => {
        assert.equal(kind, "loss");
        loss.push(msg);
      },
      {
        columnName: (i) => String.fromCharCode(64 + i),
        mac: true,
        expectedSerial: (c) => c.raw - 1462,
        spillFor: () => data,
        errorCode: () => null,
      },
      xml,
    );
    return loss;
  }
  assert.deepEqual(await check(), []);
  assert.deepEqual(await check({ value: 45351, ref: "B1", member: "" }), [
    "Test!A1 / date/time serial",
    "Test!B1 / array B1:B2",
    "Test!B2 / array member",
  ]);
  assert.deepEqual(await check({ epoch: 0, meta: false }), [
    "Test!A1 / date/time serial",
    "Test!B1 / array B1:B2",
  ]);
  assert.deepEqual(await check({ member: '<c r="B2" t="b"><v>1</v></c>' }), ["Test!B2 / array value"]);
  serial.raw++;
  data = [[1]];
  assert.deepEqual(await check({ value: 43890, ref: "B1:B1", member: "" }), []);
  data = null;
  assert.deepEqual(await check({ value: 43890 }), ["Test!B1 / array B1:B2"]);
});
