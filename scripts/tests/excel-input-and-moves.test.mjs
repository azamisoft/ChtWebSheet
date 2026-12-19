import ExcelJS from "exceljs";
import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import JSZip from "jszip";
import { assertWorkbookCases } from "./helpers/excel-cases.mjs";
import { column, doc, openEditor, saved } from "./helpers/excel-editor.mjs";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";
import { clipboardField, clipboardRows } from "../../src/modules/editing/clipboard-text.js";

const fixture = (name) => readFile(new URL("./fixtures/excel-ad9527a/" + name, import.meta.url));
const ui = (t, name) => openEditor(t, fixture, name);
const expected = JSON.parse(await fixture("formulas.json"));
const changes = { criteria1900: ["B4", "400"], criteria1904: ["B4", "400"], references: ["B4", "400"] };

test("ad9527a audit covers all 336 formula observations including the 14 adjudicated cases", () => {
  let count = 0;
  for (const [name, checks] of Object.entries(expected)) {
    assert.equal(Object.keys(checks).length, 42);
    for (const [, ...results] of Object.values(checks)) {
      assert.equal(results.length, changes[name] ? 2 : 1);
      count += results.length;
    }
  }
  assert.equal(count, 336);
  for (const epoch of [1900, 1904]) {
    for (const addr of ["F5", "F6", "F8"])
      assert.deepEqual(expected["criteria" + epoch][addr].slice(1), [1, 1]);
    assert.equal(expected["calendar" + epoch].D10[1], 44);
  }
});
assertWorkbookCases({
  expected,
  changes,
  fixture,
  emit: async () => {},
  prefix: "ad9527a typed criteria, date boundaries and references",
});

function literal(cells, a, value) {
  if (typeof value === "string") {
    assert.equal(cells[a]?.t, "s", a);
    assert.equal(cells[a]?.f, undefined, a);
    assert.equal(cells[a]?.v, value, a);
  } else saved(cells, a, value, false);
}
for (const mode of ["input", "paste", "native"])
  test("Approval amount remains numeric over two saves / " + mode, async (t) => {
    const { cycle, edit, external } = await ui(t, "totals-" + mode);
    const entries = ["1E3", "+200", "50", "12:00"];
    if (mode === "input") for (const [i, v] of entries.entries()) await edit("A" + (i + 1), v);
    if (mode === "paste") await external("A1", entries.join("\n"));
    const results = { B1: 1250, B2: 3, B3: 1250, B4: 12, C1: 1, C2: 1, C4: 1, D1: "review" };
    for (let round = 0; round < 2; round++)
      await cycle(
        { A1: 1000, A2: 200, A3: 50, A4: mode === "native" ? 0.5 : "12:00", ...results },
        (cells) => {
          [1000, 200, 50, 0.5].forEach((v, i) => literal(cells, "A" + (i + 1), v));
          for (const [a, v] of Object.entries(results)) saved(cells, a, v);
        },
      );
  });

for (const mode of ["general", "external", "explicitText", "escaped"])
  test(
    "Engine and file agree for error tokens, numbers, dates and literal overrides / " + mode,
    async (t) => {
      const { edit, cycle, external } = await ui(t, "entry-" + mode);
      const input = [
        "#N/A",
        "#DIV/0!",
        "#REF!",
        "#VALUE!",
        "#NUM!",
        "1E10",
        "-2E-3",
        "+42",
        "2024-01-01",
        "12:00",
        "ABC",
        "00123",
        "TRUE",
      ];
      const typed = mode === "general" || mode === "external";
      if (mode === "external") await external("A1", input.join("\n"));
      else for (const [i, v] of input.entries()) await edit("A" + (i + 1), mode === "escaped" ? "'" + v : v);
      const values = typed ? [...input.slice(0, 5), 1e10, -0.002, 42, 45292, 0.5, "ABC", 123, true] : input;
      const types = typed ? [16, 16, 16, 16, 16, 1, 1, 1, 1, 1, 2, 1, 4] : input.map(() => 2);
      const grid = typed
        ? [...input.slice(0, 5), 1e10, -0.002, 42, "2024-01-01", "12:00", "ABC", 123, "true"]
        : input;
      const result = {
        ...column("B", types),
        ...column(
          "C",
          types.map((v) => v === 2),
        ),
        ...column(
          "D",
          values.map((v, i) => (types[i] === 16 ? -1 : String(v).length)),
        ),
        ...column(
          "E",
          types.map((v) => (v === 16 ? 2 : v === 1 ? 1 : 0)),
        ),
        B14: typed ? 16 : 0,
        C14: typed ? 6 : 0,
        D14: typed ? 32 : 67,
      };
      for (let n = 0; n < 2; n++)
        await cycle({ ...column("A", grid), ...result }, (cells) => {
          values.forEach((v, i) =>
            types[i] === 16 ? saved(cells, "A" + (i + 1), v, false) : literal(cells, "A" + (i + 1), v),
          );
          for (const [a, v] of Object.entries(result)) saved(cells, a, v);
        });
    },
  );
for (const name of ["identityBranch", "identityLive"])
  test("Branch and equal-result formula identity / " + name, async (t) => {
    const { edit, cycle } = await ui(t, name);
    const branch = name === "identityBranch";
    if (branch) await edit("A3", "0");
    await edit("A1", "7");
    await edit("A2", "=1+5");
    const result = {
      B1: false,
      B2: 0,
      B3: "literal",
      B4: branch ? "off" : "#N/A",
      B5: branch ? "off" : "=1+5",
      B6: true,
      C1: branch ? 0 : 1,
      C2: 13,
    };
    await cycle({ A1: 7, A2: 6, A3: branch ? 0 : 1, ...result }, (cells) => {
      literal(cells, "A1", 7);
      assert.equal(cells.A2.f, "1+5");
      for (const [a, v] of Object.entries(result)) saved(cells, a, v);
    });
  });

for (const name of ["quotedControl", "quotedEdit", "quotedF2", "quotedEsc", "quotedValues", "quotedOrdinary"])
  test("Original text survives a no-op edit and clipboard / " + name, async (t) => {
    const { sel, p, tick, paste, cycle } = await ui(t, name);
    const list = ["00123", "12345678901234567", "=1+2", "TRUE", "#N/A", "'abc", "1E10", "  space  "];
    for (let i = 1; i <= list.length; i++) {
      await sel("A" + i);
      if (name === "quotedF2") {
        await p.keyboard.press("F2");
        await tick();
        await p.keyboard.press("Enter");
        await tick();
      }
      if (name === "quotedEsc" || name === "quotedEdit") {
        const bar = p.locator("#formulaInput");
        await bar.click();
        await bar.press(name === "quotedEsc" ? "Escape" : "Enter");
        await tick();
      }
    }
    const copied = name === "quotedValues" || name === "quotedOrdinary";
    if (copied) await paste("A1", "F1", name === "quotedValues" ? "values" : "ordinary", null, "A8");
    const result = {
      ...column(
        "B",
        list.map(() => 2),
      ),
      ...column(
        "C",
        list.map(() => false),
      ),
      ...column(
        "D",
        list.map((v) => v.length),
      ),
      ...column(
        "E",
        list.map(() => true),
      ),
    };
    await cycle({ ...column("A", list), ...result, ...(copied && column("F", list)) }, (cells) => {
      list.forEach((v, i) => {
        literal(cells, "A" + (i + 1), v);
        if (copied) literal(cells, "F" + (i + 1), v);
      });
      for (const [a, v] of Object.entries(result)) saved(cells, a, v);
    });
  });

for (const mac of [false, true])
  test("Editing and pasting dates share the worksheet epoch / " + (mac ? 1904 : 1900), async (t) => {
    const { edit, external, cycle } = await ui(t, "dateInput" + (mac ? 1904 : 1900));
    const list = [
      "1900-01-01",
      "1900-02-28",
      "1900-02-29",
      "1900-03-01",
      "1904-01-01",
      "2024/02/29 06:00:00",
      "2024-02-29 12:00:00",
      "2024-02-29T12:00:00",
      "2024-02-30",
      "2024-04-31",
      "2024-12-31",
      "2024-01-31",
      "2024-02-29",
    ];
    const serials = [1, 59, 60, 61, 1462, 45351.25, 45351.5, 45351.5, -1, -1, 45657, 45322, 45351].map((n) =>
      Math.max(-1, n - (mac ? 1462 : 0)),
    );
    const labels = list.map((x, i) =>
      serials[i] < 0 ? x : x.replaceAll("-", "/").replace("T", " ") + (x.length === 10 ? " 00:00:00" : ""),
    );
    for (const [i, x] of list.entries()) await edit("A" + (i + 1), x);
    await external("B1", list.join("\n"));
    const formulas = {
      ...column("C", serials),
      ...column("D", serials),
      ...column("E", serials.map(Math.floor)),
    };
    await cycle(
      { ...column("A", labels), ...column("B", labels), ...formulas, ...column("F", list) },
      (cells) => {
        for (const letter of ["A", "B"])
          serials.forEach((v, i) => literal(cells, letter + (i + 1), v < 0 ? list[i] : v));
        for (const [a, v] of Object.entries(formulas)) saved(cells, a, v);
      },
    );
  });
test("TSV distinguishes escaped fields, explicit empty cells and a record terminator", () => {
  const fields = ["a\tb", '"xyz"', "a\nb", "", "", "02", 'a""b'];
  assert.deepEqual(clipboardRows(fields.map(clipboardField).join("\t") + "\r\n"), [fields]);
  assert.deepEqual(clipboardRows("1\t\r\n\r\n2\t"), [["1", ""], [""], ["2", ""]]);
  assert.deepEqual(clipboardRows('"unterminated\txyz'), [['"unterminated', "xyz"]]);
  assert.deepEqual(clipboardRows(""), [[""]]);
});
for (const [name, tsv, value] of [
  ["tsvEnd", "101\t102\r\n201\t202\r\n", 101],
  ["tsvLine", '"blue\nred"\t102\r\n201\t202', "blue\nred"],
  ["tsvTab", '"blue\tred"\t102\n201\t202', "blue\tred"],
  ["tsvQuoted", '"a""b"\t102\n201\t202', 'a"b'],
  ["tsvPlain", "101\t102\r\n201\t202", 101],
])
  test("Plain clipboard cannot clear the next row / " + name, async (t) => {
    const { external, cycle } = await ui(t, name);
    await external("A1", tsv);
    const values = { A1: value, A2: 201, A3: 13, B1: 102, B2: 202, B3: 23, C1: 31, C2: 32, C3: 33 };
    await cycle({ ...values, D1: 69, D2: 96 }, (cells) => {
      for (const [a, v] of Object.entries(values)) literal(cells, a, v);
      saved(cells, "D1", 69);
      saved(cells, "D2", 96);
    });
  });
for (const [mode, value] of [
  ["plain", "abc"],
  ["quoted", "one\ntwo"],
  ["tab", "a\tb"],
  ["quote", '"abc"'],
])
  test("Plain-text round trip outside the internal clipboard / " + mode, async (t) => {
    const { selectRange, p, external, cycle } = await ui(t, "plain-" + mode);
    await selectRange("A1", "B2");
    await p.keyboard.press("Control+c");
    await p.waitForFunction(async () => (await navigator.clipboard.readText()).includes("blue"));
    const plain = await p.evaluate(() => navigator.clipboard.readText());
    assert.deepEqual(clipboardRows(plain), [
      [value, "99"],
      ["blue", "88"],
    ]);
    await external("C1", plain.replace("blue", "green"));
    const fields = {
      A1: value,
      A2: "blue",
      B1: 99,
      B2: 88,
      C1: value,
      C2: "green",
      C3: 113,
      D1: 99,
      D2: 88,
      D3: 123,
      E1: 131,
      E2: 132,
      E3: 133,
    };
    await cycle({ ...fields, F1: 369, F2: 396 }, (cells) => {
      for (const [a, v] of Object.entries(fields)) literal(cells, a, v);
      saved(cells, "F1", 369);
      saved(cells, "F2", 396);
    });
  });

async function pasteSelection(p, sel, to) {
  await sel(to);
  await p.keyboard.press("Control+v");
  await p.waitForFunction(() =>
    document.querySelector("#statusText")?.textContent.includes("貼り付けました"),
  );
}
for (const mode of ["cut", "copy", "cutRange", "cutOverlap", "cutFormula", "cutEdit"])
  test("Move dependencies, undo, redo and serialized formula / " + mode, async (t) => {
    const { selectRange, sel, p, edit, display, cycle, tick } = await ui(t, mode);
    const overlap = mode === "cutOverlap",
      wide = overlap || mode === "cutRange",
      edited = mode === "cutEdit",
      formula = mode === "cutFormula",
      move = mode !== "copy" && !edited;
    const original = formula ? 40 : 10;
    const n = edited ? 77 : original;
    const total = wide ? 30 : move ? 20 : n + 20;
    const before = {
      A1: n,
      A2: 20,
      A3: 30,
      B1: 99,
      B2: 88,
      C1: n * 2,
      C2: n + 1,
      C3: 60,
      C4: n + 20,
      C5: n + 20,
      D1: 3 * n + 1,
      D2: n + 20,
      D3: true,
      D4: n,
      E1: n === 10,
    };
    await selectRange("A1", wide ? "A2" : null);
    await p.keyboard.press(mode === "copy" ? "Control+c" : "Control+x");
    await tick();
    if (edited) await edit("A1", "77");
    await display(before);
    const to = overlap ? "A2" : "B1";
    await pasteSelection(p, sel, to);
    const after = {
      ...before,
      B1: overlap ? 99 : original,
      B2: wide && !overlap ? 20 : 88,
      C4: total,
      C5: total,
      D2: total,
      D4: move ? 0 : n,
    };
    if (move) delete after.A1;
    if (wide) delete after.A2;
    if (overlap) Object.assign(after, { A2: 10, A3: 20 });
    await display(after);
    await p.keyboard.press("Control+z");
    await tick();
    await display(before);
    await p.keyboard.press("Control+y");
    await tick();
    await cycle(after, (cells) => {
      if (move) assert.equal(cells.A1, undefined);
      if (wide && !overlap) assert.equal(cells.A2, undefined);
      const first = move ? to : "A1",
        second = wide ? (overlap ? "A3" : "B2") : "A2";
      const abs = (a) => "$" + a[0] + "$" + a[1];
      const ref = wide ? first + ":" + second : "A1:A2";
      const formulas = {
        C1: first + "*2",
        C2: abs(first) + "+1",
        C3: second + "*3",
        C4: "SUM(" + ref + ")",
        C5: "SUM(" + ref.split(":").map(abs).join(":") + ")",
        D1: "C1+C2",
        D2: "IFERROR(C4,0)",
        D3: "ISNUMBER(" + first + ")",
        D4: 'INDIRECT("A1")',
        E1: "IF(" + first + "=10,TRUE,FALSE)",
      };
      if (formula) formulas.B1 = "A3+10";
      for (const [a, v] of Object.entries(after)) {
        if (a in formulas) {
          assert.equal(cells[a].f, formulas[a], a);
          saved(cells, a, v);
        } else literal(cells, a, v);
      }
    });
  });

for (const revision of ["ad9527a", "450d31e"])
for (const mode of ["move", "update", "copy"])
  test(revision + " cross-sheet cut, edited source and absolute dependency / " + mode, async (t) => {
    const source = (file) => readFile(new URL("./fixtures/excel-" + revision + "/" + file, import.meta.url));
    const { sel, p, edit, display, cycle, tick } = await openEditor(t, source, "cross-" + mode);
    const swap = async (name) => {
      await p.locator(".sheet-tab").filter({ hasText: name }).first().click();
      await p.waitForFunction((n) => document.querySelector(".sheet-tab.is-active")?.textContent === n, name);
      await tick();
    };
    await sel("A1");
    await p.keyboard.press(mode === "copy" ? "Control+c" : "Control+x");
    await tick();
    if (mode === "update") await edit("A1", "1750");
    const n = mode === "update" ? 1750 : 1500,
      move = mode === "move";
    const results = { A1: 1500, B1: n + 2300, B2: n };
    await swap("Costs");
    await pasteSelection(p, sel, "A1");
    await display(results);
    await swap("Sales");
    await cycle(
      { ...(move ? {} : { A1: n }), A2: 2300, B1: move ? 2300 : n + 2300, C1: n * 2, D1: n + 2300 },
      async (cells, { xml }) => {
        if (move) assert.equal(cells.A1, undefined);
        else literal(cells, "A1", n);
        assert.equal(cells.C1.f, (move ? "Costs!" : "") + "$A$1*2");
        const sheet = await xml("worksheets/sheet2");
        for (const [key, expression] of [
          ["B1", "A1+Sales!A2"],
          ["B2", "$A$1"],
        ]) {
          const c = sheet.querySelector('c[r="' + key + '"]');
          assert.equal(c.querySelector("f").textContent, (move ? "" : "Sales!") + expression);
          assert.equal(+c.querySelector("v").textContent, results[key]);
        }
      },
    );
    await swap("Costs");
    await display(results);
  });

test("Save audit rejects a graph parsing a text operand as a number, even with a matching cache", async () => {
  const zip = new JSZip();
  const sheet = {
    name: "Sales",
    cells: {
      "1:1": { row: 1, col: 1, raw: "1E3" },
      "1:2": { row: 1, col: 2, formula: "=SUM(A1:A1)" },
    },
  };
  async function audit(operand, body, cache) {
    zip.file(
      "xl/worksheets/sheet1.xml",
      "<worksheet><sheetData><row>" +
        body +
        '<c r="B1"><f>SUM(A1:A1)</f><v>' +
        cache +
        "</v></c></row></sheetData></worksheet>",
    );
    const problems = [];
    await verifyValueSemantics(
      zip,
      { sheets: [sheet] },
      (code, label) => problems.push([code, label]),
      {
        columnName: (i) => "AB"[i - 1],
        mac: false,
        spillFor: () => null,
        expectedSerial: () => undefined,
        readOperand: () => operand,
        expectedFormula: (c) => c.formula.slice(1),
        expectedCache: () => (typeof operand === "number" ? operand : 0),
      },
      (s) => doc(s).documentElement,
    );
    return problems;
  }
  const text = '<c r="A1" t="inlineStr"><is><t>1E3</t></is></c>';
  assert.deepEqual(await audit("1E3", text, 0), []);
  assert.deepEqual(await audit(1000, text, 1000), [["loss", "Sales!A1 / calculation input"]]);
  assert.deepEqual(await audit("1E3", '<c r="A1"><v>1000</v></c>', 1000), [
    ["loss", "Sales!A1 / literal"],
    ["loss", "Sales!B1 / formula cache"],
  ]);
});

test("A stale cut cannot overwrite a changed source even when pasted back onto itself", async (t) => {
  const { sel, p, edit, cycle } = await ui(t, "cutEdit");
  await sel("A1");
  await p.keyboard.press("Control+x");
  await edit("A1", "77");
  await sel("A1");
  await p.keyboard.press("Control+v");
  await p.waitForFunction(() =>
    document.querySelector("#statusText")?.textContent.includes("貼り付けを中止"),
  );
  await cycle({ A1: 77, B1: 99, C1: 154 }, (cells) => {
    literal(cells, "A1", 77);
    saved(cells, "C1", 154);
  });
});

test("A moved formula retains precedents outside the cut and updates names and other sheets", async (t) => {
  const book = new ExcelJS.Workbook();
  const s = book.addWorksheet("Sales");
  const dest = book.addWorksheet("Fees Q1");
  const summary = book.addWorksheet("Summary");
  for (const sheet of [s, dest, summary]) for (let col = 1; col <= 4; col++) sheet.getColumn(col).width = 18;
  s.getCell("A1").value = 10;
  s.getCell("A2").value = { formula: "$A1+A$3" };
  s.getCell("A3").value = 30;
  dest.getCell("A1").value = 5;
  dest.getCell("B2").value = 99;
  dest.getCell("B1").value = 75;
  dest.getCell("A3").value = 60;
  book.definedNames.add("Sales!$A$1", "FirstAmount");
  summary.getCell("A1").value = { formula: "Sales!$A$1+Sales!A2" };
  summary.getCell("A2").value = { formula: "FirstAmount*2" };
  summary.getCell("A3").value = { formula: 'IF(Sales!A1=10,"A1","B1")' };
  const { p, display, cycle, sel, tick, selectRange } = await openEditor(
    t,
    () => book.xlsx.writeBuffer(),
    "carried",
  );
  const swap = async (name) => {
    await p.locator(".sheet-tab").filter({ hasText: name }).first().click();
    await p.waitForFunction((n) => document.querySelector(".sheet-tab.is-active")?.textContent === n, name);
    await tick();
  };
  const total = { A1: 50, A2: 20, A3: "A1" };
  await swap("Summary");
  await display(total);
  await swap("Sales");
  await selectRange("A1", "A2");
  await p.keyboard.press("Control+x");
  await tick();
  await swap("Fees Q1");
  await sel("B1");
  await p.keyboard.press("Control+v");
  await p.waitForFunction(() =>
    document.querySelector("#statusText")?.textContent.includes("貼り付けました"),
  );
  await display({ B1: 10, B2: 40 });
  await swap("Summary");
  await display(total);
  await p.keyboard.press("Control+z");
  await tick();
  await swap("Sales");
  await display({ A1: 10, A2: 40 });
  await p.keyboard.press("Control+y");
  await tick();
  await swap("Summary");
  await display(total);
  await swap("Sales");
  await cycle({ A3: 30 }, async (cells, { xml }) => {
    const d = await xml("worksheets/sheet2"),
      other = await xml("worksheets/sheet3"),
      workbook = await xml("workbook");
    assert.equal(d.querySelector('c[r="B2"] f').textContent, "$B1+Sales!A$3");
    assert.equal(other.querySelector('c[r="A1"] f').textContent, "'Fees Q1'!$B$1+'Fees Q1'!B2");
    assert.equal(workbook.querySelector('definedName[name="FirstAmount"]').textContent, "'Fees Q1'!$B$1");
  });
  await swap("Fees Q1");
  await display({ B1: 10, B2: 40 });
  await swap("Summary");
  await display(total);
});

test("General learns input widths and clock steps without changing explicit calendar formats", async (t) => {
  const { edit, sel, p, display, tick, cycle } = await ui(t, "entry-general");
  async function drag(value, second, third) {
    await edit("A1", value);
    await sel("A1");
    await tick();
    const box = await p.locator(".sheet-selection-frame .sheet-fill-handle").boundingBox();
    const dest = await p.locator('.sheet-cell[data-address="A3"]').boundingBox();
    await p.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await p.mouse.down();
    await p.mouse.move(dest.x + dest.width / 2, dest.y + dest.height / 2, { steps: 12 });
    await p.mouse.up();
    await tick();
    await display({ A1: value, A2: second, A3: third });
  }
  await drag("2026/6/1", "2026/6/2", "2026/6/3");
  await drag("9:00", "10:00", "11:00");
  await drag("2026年6月1日", "2026年6月2日", "2026年6月3日");
  await cycle({ A1: "2026年6月1日", A2: "2026年6月2日", A3: "2026年6月3日" }, (cells) => {
    for (let i = 1; i <= 3; i++) literal(cells, "A" + i, Date.UTC(2026, 5, i) / 86400000 + 25569);
  });
});
