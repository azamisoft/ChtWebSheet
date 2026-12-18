import test from "node:test";
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";
import { assertWorkbookCases } from "./helpers/excel-cases.mjs";

const fixture = (name) => readFile(new URL("./fixtures/excel-25adeb0/" + name, import.meta.url));
const expected = JSON.parse(await fixture("expected.json"));
const changes = {
  ratios: ["A2", "0.1"],
  criteriaList: ["A4", "west"],
  partialKeys: ["C2", "4"],
};
async function emit(name, bytes) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/typed-" + name + ".xlsx", bytes);
}
const cases = Object.values(expected).flatMap(Object.values);
assert.equal(cases.length, 103);
assert.equal(
  cases.reduce((n, row) => n + row.length - 1, 0),
  147,
);
assertWorkbookCases({
  expected,
  changes,
  fixture,
  emit,
  prefix: "Percentage criteria, array sizes and time precision",
});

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

async function interactive(t, name) {
  const ui = await opened(t, name);
  const { p } = ui;
  await p.context().grantPermissions(["clipboard-read", "clipboard-write"]);
  const cell = (a) => p.locator('.sheet-cell[data-address="' + a + '"]');
  const tick = () =>
    p.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  async function format(a, fmt) {
    await cell(a).click();
    await p.locator('[data-ribbon-style="numberFormat"]').selectOption(fmt);
    await tick();
  }
  async function paste(start, to, mode, end) {
    if (end) {
      const a = await cell(start).boundingBox(),
        b = await cell(end).boundingBox();
      await p.mouse.move(a.x + 22, a.y + 8);
      await p.mouse.down();
      await p.mouse.move(b.x + 22, b.y + 8, { steps: 12 });
      await p.mouse.up();
    } else await cell(start).click();
    await p.keyboard.press("Control+c");
    await tick();
    await cell(to).click();
    if (!mode) {
      await p.keyboard.press("Control+v");
      await p.waitForFunction(() =>
        document.querySelector("#statusText").textContent.includes("貼り付けました"),
      );
    } else {
      await p.keyboard.press("Control+Alt+V");
      const dlg = p.locator('[data-data-dialog="paste-special"]');
      await dlg.locator('input[value="' + mode + '"]').check();
      await dlg.locator('[data-data-dialog-action="ok"]').click();
    }
    await tick();
  }
  const rows = (n, cols) =>
    p.evaluate(
      ([n, cols]) =>
        Array.from({ length: n }, (_, i) =>
          [...cols].map(
            (k) =>
              document.querySelector('.sheet-cell[data-address="' + k + (i + 1) + '"] .cell-content')
                ?.textContent,
          ),
        ),
      [n, cols],
    );
  return { ...ui, cell, tick, format, paste, rows };
}

function checkValue(doc, a, want, type = "n") {
  const cell = doc.cell(a);
  assert.equal(cell?.getAttribute("t") || "n", type, a + " type");
  const raw = doc.value(a);
  if (type === "n") assert.ok(raw && Math.abs(+raw - want) < 1e-10, a + " expected " + want + " got " + raw);
  else assert.equal(type === "s" ? doc.rich(a).textContent : raw, want, a);
}

for (const name of ["values1900", "values1904", "verify-all", "verify-values", "verify-valuesNumberFormats"]) {
  const mode = name.split("-")[1] || "values";
  test("Clipboard typed results, formats and downstream formulas / " + name, async (t) => {
    const { rows, paste, cycle } = await interactive(t, name);
    const original = await rows(9, "A");
    const serial = name.endsWith("1904") ? 43889 : 45351;
    const archive = await inspect(await fixture(name + "-0.xlsx"));
    assert.equal(archive.cell("B1").getAttribute("t") || "n", mode === "all" ? "n" : "s");
    await paste("A1", "B1", mode, "A9");
    const check = async () => {
      const view = await rows(9, "BCDE");
      for (const [index, [shown, same, left, right]] of view.entries()) {
        assert.deepEqual([same, right], ["TRUE", left], "B" + (index + 1) + " " + shown);
        if (mode !== "values") assert.equal(shown, original[index][0]);
      }
      if (mode === "values")
        assert.deepEqual(
          [0, 1, 2, 4, 6, 7, 8].map((i) => view[i][0]),
          ["1234.567", "0.12789", String(serial), "00123", "#DIV/0!", "1.5", "=1+2"],
        );
      if (name.startsWith("verify")) for (const [a, b] of (await rows(13, "AB")).slice(9)) assert.equal(b, a);
    };
    await check();
    const doc = await cycle(0);
    for (const [i, [v, ty]] of [
      [1234.567],
      [0.12789],
      [serial],
      ["1", "b"],
      ["00123", "s"],
      [10 / 3],
      ["#DIV/0!", "e"],
      [1.5],
      ["=1+2", "s"],
    ].entries()) {
      const a = "B" + (i + 1);
      checkValue(doc, a, v, ty);
      assert.equal(!!doc.cell(a).querySelector("f"), mode === "all" && [5, 6].includes(i), a + " formula");
    }
    if (name.startsWith("verify"))
      [1234.69489, 10 / 3, 5, 999].forEach((v, i) => checkValue(doc, "B" + (10 + i), v));
    await check();
  });
}
for (const epoch of [1900, 1904]) {
  const serial = epoch === 1904 ? 43889 : 45351;
  test("Calendar and general masks retain serials and dependent caches / " + epoch, async (t) => {
    const name = "styles" + epoch;
    const { format, rows, cycle } = await interactive(t, name);
    for (const [a, f] of [
      ["A1", "general"],
      ["A2", "date"],
      ["A3", "general"],
      ["A5", "number"],
    ])
      await format(a, f);
    const check = async () => {
      const view = await rows(6, "ABCD");
      for (const [i, [a, b, c, d]] of view.entries()) {
        const n = i === 2 ? 1.5 : serial;
        assert.deepEqual(
          [a, b, c, d].map((s) => s.replaceAll(",", "")),
          [
            [String(serial), "2024/02/29", "1.5", String(serial), String(serial), "2024-02-29"][i],
            String(n),
            i === 2 ? "FALSE" : "TRUE",
            i === 2 ? String(epoch) : "2024",
          ],
        );
      }
    };
    await check();
    for (const round of [0, 1]) {
      const archive = await inspect(await fixture(name + "-" + round + ".xlsx"));
      assert.equal(+archive.value("A1"), 45351);
      const doc = await cycle(round);
      for (let i = 1; i <= 6; i++) {
        checkValue(doc, "A" + i, i === 3 ? 1.5 : serial);
        checkValue(doc, "B" + i, i === 3 ? 1.5 : serial);
        checkValue(doc, "C" + i, i === 3 ? "0" : "1", "b");
        checkValue(doc, "D" + i, i === 3 ? epoch : 2024);
      }
      await check();
    }
  });
  test("Undo, paste formats, values and literal date-like text / " + epoch, async (t) => {
    const name = "paste" + epoch;
    const { format, cell, p, tick, grid, paste, rows, cycle, open, save } = await interactive(t, name);
    await format("A8", "general");
    assert.equal((await grid("A8")).replaceAll(",", ""), String(serial));
    await cell("A8").click();
    await p.keyboard.press("Control+z");
    await tick();
    assert.equal(await grid("A8"), "2024-02-29");
    await paste("A1", "A2", "formats");
    await paste("A1", "A3", "values");
    await paste("A1", "A4");
    const texts = ["2024/02/29", "00123", "2024-02-29"];
    for (let i = 5; i <= 7; i++) await format("A" + i, "date");
    const check = async () => {
      for (const [i, [a, b, c]] of (await rows(9, "ABC")).entries()) {
        const str = texts[i - 4];
        assert.deepEqual(
          [a.replaceAll(",", ""), b, c],
          [
            str ?? ([2, 8].includes(i) ? String(serial) : "2024-02-29"),
            str ? "2" : "1",
            str ? "FALSE" : "TRUE",
          ],
        );
      }
    };
    await check();
    await open("typed.html", await save("html"));
    await check();
    const doc = await cycle(0);
    const archive = await inspect(await fixture(name + "-0.xlsx"));
    assert.equal(archive.cell("A3").getAttribute("t"), "s");
    for (let i = 1; i <= 9; i++) {
      const str = texts[i - 5];
      checkValue(doc, "A" + i, str ?? serial, str ? "s" : "n");
      checkValue(doc, "B" + i, str ? 2 : 1);
      checkValue(doc, "C" + i, str ? "0" : "1", "b");
    }
    await check();
  });
}
test("Typed text, rich text and hyperlink survive two exports and a nearby edit", async (t) => {
  const { cycle, edit, grid } = await opened(t, "formats");
  for (const round of [0, 1]) {
    if (round) await edit("B1", "7");
    const doc = await cycle(round);
    const previous = await inspect(await fixture("formats-" + round + ".xlsx"));
    checkValue(doc, "B1", round ? 7 : 5);
    assert.ok(doc.rich("A1").querySelector("strike"));
    assert.equal(doc.rich("A2").querySelector("vertAlign").getAttribute("val"), "superscript");
    assert.equal(doc.rich("A4").querySelector("vertAlign").getAttribute("val"), "subscript");
    assert.equal(doc.rich("A3").querySelector("color").getAttribute("theme"), "4");
    assert.equal(doc.sheet.querySelector("hyperlink").getAttribute("tooltip"), "Go here");
    for (const [i, text] of ["=1+2", "00123", "01-02", "#REF!", "  foo  "].entries()) {
      const key = "A" + (10 + i);
      checkValue(doc, key, text, "s");
      checkValue(previous, key, text, "s");
      assert.equal(await grid(key), text);
    }
  }
});

test("Delayed clipboard fallback uses the original cell even after another click", async (t) => {
  const { p, cell, grid, format, save } = await interactive(t, "paste1904");
  await cell("A1").click();
  await p.keyboard.press("Control+c");
  await p.evaluate(() => navigator.clipboard.readText());
  await cell("A3").click();
  // Suppress the OS event, pause the fallback at its scheduling boundary.
  await p.evaluate(() => {
    const original = window.setTimeout;
    const tasks = [];
    window.setTimeout = function (fn, ms, ...args) {
      if (ms === 80) {
        tasks.push(() => fn(...args));
        return 0;
      }
      return original(fn, ms, ...args);
    };
    window.releasePaste = () => {
      window.setTimeout = original;
      for (const task of tasks) task();
      return tasks.length;
    };
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "v", code: "KeyV", ctrlKey: true, bubbles: true, cancelable: true }),
    );
  });
  await cell("A5").click();
  assert.ok(await p.evaluate(() => window.releasePaste()));
  assert.equal(await grid("A3"), "2024-02-29");
  assert.equal(await grid("A5"), "2024/02/29");
  await format("A5", "date");
  const doc = await inspect(await save());
  checkValue(doc, "A3", 43889);
  checkValue(doc, "A5", "2024/02/29", "s");
});

test("Overlapping values paste uses the copy-time results, with error and formula text intact", async (t) => {
  const { paste, save, edit, grid, open } = await interactive(t, "verify-values");
  await edit("A2", "=A1*2");
  await paste("A1", "A2", "values", "A9");
  const bytes = await save();
  const doc = await inspect(bytes);
  checkValue(doc, "A2", 1234.567);
  checkValue(doc, "A3", 2469.134);
  checkValue(doc, "A8", "#DIV/0!", "e");
  checkValue(doc, "A10", "=1+2", "s");
  await open("overlap.xlsx", bytes);
  assert.equal(await grid("A10"), "=1+2");
});

test("Cancel a save with a stale or mistyped formula cache and retry without losing edits", async (t) => {
  const { open, save, edit, grid, p, prompts, errors, downloads } = await session(t);
  await open("styles1904.xlsx", await fixture("styles1904.xlsx"));
  await edit("E1", "=A1+2");
  await p.click('.sheet-cell[data-address="A1"]');
  await p.locator('[data-ribbon-style="numberFormat"]').selectOption("general");
  await p.evaluate(() => {
    // Inject faults where the audit parses the final OOXML batches. The
    // worksheet writer intentionally preserves sheetData without a DOM.
    const original = DOMParser.prototype.parseFromString;
    window.unpatch = () => (DOMParser.prototype.parseFromString = original);
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      if (doc.documentElement.localName === "row") {
        const stale = doc.querySelector('c[r="B1"] v');
        if (stale) stale.textContent = "1";
        doc.querySelector('c[r="C1"]')?.setAttribute("t", "n");
      }
      return doc;
    };
  });
  await save("xlsx", false);
  assert.equal(downloads.length, 0);
  for (const a of ["B1", "C1"]) assert.match(prompts.at(-1), new RegExp("Sales!" + a + ".*formula cache"));
  await p.evaluate(() => window.unpatch());
  assert.equal((await grid("E1")).replaceAll(",", ""), "43891");
  const doc = await inspect(await save());
  checkValue(doc, "A1", 43889);
  checkValue(doc, "E1", 43891);
  assert.equal(prompts.length, 1);
  assert.deepEqual(errors, []);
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
test("Audit detects the original format-only serial shift, lost typed clipboard cells and independent cache damage", async () => {
  const { verifyValueSemantics } = await import("../../src/modules/workbook/excel-value-audit.js");
  const parse = (s) => new JSDOM(s, { contentType: "text/xml" }).window.document.documentElement;
  async function check(zip, cells, mac) {
    const problems = [];
    await verifyValueSemantics(
      zip,
      { sheets: [{ name: "Sales", cells }] },
      (code, detail) => {
        assert.equal(code, "loss");
        problems.push(detail);
      },
      {
        columnName: (i) => String.fromCharCode(64 + i),
        mac,
        spillFor: () => null,
        expectedSerial: () => undefined,
        expectedCache: (_, c) => c.result,
      },
      parse,
    );
    return problems.sort();
  }
  const bad = await JSZip.loadAsync(await fixture("styles1904-0.xlsx"));
  const serial = {
    raw: 43889,
    numFmt: "",
    row: 1,
    col: 1,
    excelSerial: { value: 43889, raw: 43889, format: "", mac: true },
  };
  const formula = { row: 1, col: 2, formula: "=A1*1", result: 43889 };
  assert.deepEqual(await check(bad, [serial, formula], true), ["Sales!A1 / date/time serial"]);
  const part = "xl/worksheets/sheet1.xml";
  const { zip, sheet, cell } = await inspect(await fixture("styles1904-0.xlsx"));
  cell("A1").querySelector("v").textContent = "43889";
  cell("B1").querySelector("v").textContent = "45351";
  zip.file(part, sheet.documentElement.outerHTML);
  assert.deepEqual(await check(zip, [serial, formula], true), ["Sales!B1 / formula cache"]);
  const old = await JSZip.loadAsync(await fixture("verify-values-0.xlsx"));
  const cells = [1234.567, 0.12789, 45351, true, "00123", 10 / 3, "#DIV/0!", 1.5, "=1+2"].map((raw, i) => ({
    row: i + 1,
    col: 2,
    raw,
    cached: i === 6 ? { error: raw } : raw,
  }));
  assert.deepEqual(
    await check(old, cells, false),
    [1, 2, 3, 4, 6, 7, 8].map(
      (i) => "Sales!B" + i + " / " + ([4, 7].includes(i) ? "literal" : "numeric literal"),
    ),
  );
});

test("Time edits retain milliseconds, even across midnight display and a 1904 save", async (t) => {
  const { open, save, edit, grid, errors, prompts } = await session(t);
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = true;
  const sheet = book.addWorksheet("Sales");
  sheet.getColumn(1).width = 32;
  sheet.addRows([[0], [43889], [{ formula: '"00123"', result: "00123" }]]);
  sheet.getCell("A1").numFmt = "hh:mm:ss.000";
  sheet.getCell("A2").numFmt = "yyyy/mm/dd hh:mm:ss.000";
  sheet.getCell("A3").numFmt = "yyyy/mm/dd";
  await open("time.xlsx", await book.xlsx.writeBuffer());
  await edit("A1", "23:59:59.789");
  await edit("A2", "2024/02/29 12:34:56.125");
  const check = async () => {
    assert.equal(await grid("A1"), "23:59:59.789");
    assert.equal(await grid("A2"), "2024/02/29 12:34:56.125");
    assert.equal(await grid("A3"), "00123");
  };
  await check();
  const bytes = await save();
  const doc = await inspect(bytes);
  checkValue(doc, "A1", 86399.789 / 86400);
  checkValue(doc, "A2", 43889 + 45296.125 / 86400);
  checkValue(doc, "A3", "00123", "str");
  await open("time-reopened.xlsx", bytes);
  await check();
  assert.deepEqual([...errors, ...prompts], []);
});
