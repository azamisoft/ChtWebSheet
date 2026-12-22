import assert from "node:assert/strict";
import test from "node:test";
import { readFile } from "node:fs/promises";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import * as XLSX from "@e965/xlsx";
import { openEditor, press, saved, inspect } from "./helpers/excel-editor.mjs";
import { session } from "./helpers/excel-session.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { records } from "../../src/modules/workbook/binary-text.js";
import { patchBinary } from "../../src/modules/workbook/binary-records.js";
import { enteredPercentFormat } from "../../src/modules/formula/numeric-text.js";

const fixture = (name) => readFile(new URL("./fixtures/excel-1192677/" + name, import.meta.url));
const binaryCell = (bytes) => XLSX.read(bytes, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
async function tokens(bytes) {
  const book = await JSZip.loadAsync(bytes);
  const data = await book.file("xl/worksheets/sheet1.bin").async("uint8array");
  const r = [...records(data)].find((r) => r.id >= 8 && r.id <= 11);
  const scalarSize = r.id === 8 ? 4 + 2 * r.d.getUint32(r.pos + 8, true) : r.id === 9 ? 8 : 1;
  return data.slice(r.pos + 8 + scalarSize, r.end);
}

test("XLSB / typed result records retain flags, formula tokens and opaque streams", async (t) => {
  const dom = new JSDOM("");
  const parser = globalThis.DOMParser;
  globalThis.DOMParser = dom.window.DOMParser;
  t.after(() => {
    if (parser) globalThis.DOMParser = parser;
    else delete globalThis.DOMParser;
    dom.window.close();
  });
  const original = await fixture("binary.xlsb");
  const expected = await tokens(original);
  assert.ok(expected.length > 10);
  const z = await JSZip.loadAsync(original);
  z.file("customXml/opaque.bin", "unchanged");
  let bytes = await z.generateAsync({ type: "uint8array" });
  const patch = (changes, caches) =>
    patchBinary(
      XLSX,
      new Blob([bytes]),
      "xlsb",
      { sheets: [{ name: "Sales" }] },
      [new Map(changes)],
      [new Map(caches)],
    );
  for (const [value, type, want] of [
    [false, "b", false],
    ["金額".repeat(50), "s", "金額".repeat(50)],
    [{ error: "#DIV/0!" }, "e", 7],
    [0, "n", 0],
  ]) {
    bytes = await patch([], [["2:1", value]]);
    assert.ok(bytes, type);
    const cell = binaryCell(bytes);
    assert.equal(cell.f, "$A$1");
    assert.equal(cell.t, type);
    assert.equal(cell.v, want);
    assert.deepEqual(await tokens(bytes), expected);
    assert.equal(
      await (await JSZip.loadAsync(bytes)).file("customXml/opaque.bin").async("string"),
      "unchanged",
    );
  }
  for (const result of [
    [],
    [["2:1", NaN]],
    [
      ["2:1", 1],
      ["3:1", 2],
    ],
    [["2:1", { error: "#UNKNOWN!" }]],
  ])
    assert.equal(await patch([], result), undefined);
});

test("XLSB / successive edits recalculate the original expression, unsupported changes stop before download", async (t) => {
  const e = await session(t);
  const source = await fixture("binary.xlsb");
  await e.open("source.xlsb", source);
  for (const n of [19, 12.34567, -3.25]) {
    await e.edit("A1", String(n));
    assert.equal(await e.grid("A2"), String(n));
    const bytes = await e.save("xlsb");
    assert.deepEqual(await tokens(bytes), await tokens(source));
    assert.equal(binaryCell(bytes).v, n);
    await e.open("round" + n + ".xlsb", bytes);
    assert.equal(await e.grid("A2"), String(n));
  }
  await e.edit("A2", "=A1*4");
  const downloads = e.downloads.length;
  await e.save("xlsb", false);
  assert.equal(e.downloads.length, downloads);
  assert.match(e.prompts.at(-1), /XLSX/);
  assert.match(e.prompts.at(-1), /!A2/);
  const { cells } = await inspect(await e.save("xlsx"));
  saved(cells, "A2", -13);
  assert.equal(cells.A2.f, "A1*4");
  assert.deepEqual(e.errors, []);
});

test("Headers / three-way rename binds each old field once and survives independent recalculation", async (t) => {
  const e = await openEditor(t, fixture, "fields-swap");
  await e.external("A1", "Fee\tOther\tID");
  const values = { E6: 600, E7: 24, E8: 600 };
  const headers = { A1: "Fee", B1: "Other", C1: "ID" };
  await e.display({ ...values, ...headers });
  await press(e, "Control+z");
  await e.display({ ...values, A1: "ID", B1: "Fee", C1: "Other" });
  await press(e, "Control+y");
  const runs = [];
  await e.cycle({ ...values, ...headers }, async (cells, { xml, zip }) => {
    assert.deepEqual(
      [...(await xml("tables/table1")).querySelectorAll("tableColumn")].map((n) => n.getAttribute("name")),
      Object.values(headers),
    );
    assert.match(cells.E6.f, /\[Other\]/);
    assert.match(cells.E7.f, /\[ID\]/);
    runs.push({ zip, values: { E6: 600, E7: 24 } });
  });
  await recalculate(runs);
});

test("Headers / ribbon clear updates field references and undo restores them", async (t) => {
  const e = await openEditor(t, fixture, "fields-swap");
  await e.sel("B1");
  await e.p.locator('[data-ribbon-command="clear-menu"]').click();
  await e.p.locator('[data-home-clear-action="contents"]').click();
  await e.tick();
  await e.display({ B1: "Column2", C1: "Other", E6: 600 });
  await press(e, "Control+z");
  await e.display({ B1: "Fee", C1: "Other", E6: 600 });
  await press(e, "Control+y");
  await e.cycle({ B1: "Column2", C1: "Other", E6: 600 }, async (cells) => {
    assert.match(cells.E6.f, /\[Column2\]/);
    assert.match(cells.E7.f, /\[Other\]/);
  });
});

test("Theme / deliberate direct colors replace only the edited theme slots", async (t) => {
  const e = await openEditor(t, fixture, "theme");
  for (const [addr, field, value] of [
    ["A6", "fillColor", "#123456"],
    ["A7", "fontColor", "#654321"],
  ]) {
    await e.sel(addr);
    await e.p.locator('[data-ribbon-style="' + field + '"]').evaluate((el, v) => {
      el.value = v;
      el.dispatchEvent(new Event("input", { bubbles: true }));
    }, value);
    await e.tick();
  }
  await press(e, "Control+z");
  await press(e, "Control+y");
  for (let i = 0; i < 2; i++)
    await e.cycle({ A6: "Filled", A7: "Price" }, async (cells, { xml }) => {
      const styles = await xml("styles");
      function node(addr, kind, selector) {
        const xf = styles.querySelector("cellXfs").children[+cells[addr].style];
        return styles
          .querySelector(kind + "s")
          .children[+xf.getAttribute(kind + "Id")].querySelector(selector);
      }
      for (const [color, rgb] of [
        [node("A6", "fill", "fgColor"), "123456"],
        [node("A7", "font", "color"), "654321"],
      ]) {
        assert.equal(color.getAttribute("rgb")?.slice(-6), rgb);
        assert.ok(!color.hasAttribute("theme") && !color.hasAttribute("tint"));
      }
      const edge = node("A7", "border", "top color");
      assert.equal(edge.getAttribute("theme"), "6");
      assert.equal(+edge.getAttribute("tint"), 0.2);
    });
});

test("Percent / precision is inferred from the mantissa only for percent input", () => {
  for (const [text, fmt] of [
    ["12.50%", "0.00%"],
    ["-0.050%", "0.000%"],
    ["1.20e-2%", "0.0000%"],
    ["(5.0%)", "0.0%"],
    ["1e3%", "0%"],
    ["0.05", undefined],
  ])
    assert.equal(enteredPercentFormat(text), fmt);
});

test("Headers / workbook names follow a swap, undo and redo without renaming quoted text", async (t) => {
  const z = await JSZip.loadAsync(await fixture("fields-swap.xlsx"));
  const part = "xl/workbook.xml";
  const names =
    '<definedNames><definedName name="FieldPrice">SalesData[Fee]</definedName><definedName name="LabelText">"SalesData[Fee]"</definedName></definedNames>';
  z.file(part, (await z.file(part).async("string")).replace("<calcPr", names + "<calcPr"));
  const e = await openEditor(t, () => z.generateAsync({ type: "nodebuffer" }), "bindings");
  async function check(field) {
    await e.display({ B1: field, E6: 600 });
    const { xml } = await inspect(await e.save());
    const book = await xml("workbook");
    const value = (name) => book.querySelector('definedName[name="' + name + '"]')?.textContent;
    // Excel export may expand the short structured reference to nested brackets.
    assert.ok(
      ["SalesData[" + field + "]", "SalesData[[" + field + "]]"].includes(value("FieldPrice")),
      value("FieldPrice"),
    );
    assert.equal(value("LabelText"), '"SalesData[Fee]"');
  }
  await e.external("B1", "Other\tFee");
  await check("Other");
  await press(e, "Control+z");
  await check("Fee");
  await press(e, "Control+y");
  await check("Other");
});
