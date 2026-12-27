import ExcelJS from "exceljs";
import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { assertWorkbookCases } from "./helpers/excel-cases.mjs";
import JSZip from "jszip";
import {
  numericText,
  enteredAmount,
  parseAmount,
  separatedNumber,
} from "../../src/modules/formula/numeric-text.js";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";
import { openEditor, saved, doc } from "./helpers/excel-editor.mjs";
const fixture = (name) => readFile(new URL("./fixtures/excel-450d31e/" + name, import.meta.url));
const expected = JSON.parse(await fixture("formulas.json"));
const changes = { sales: ["A4", "-1500"] };
test("450d31e has all 294 conversion, criteria and pricing observations", () => {
  assert.equal(Object.keys(expected).length, 6);
  let count = 0;
  for (const [name, group] of Object.entries(expected)) {
    assert.equal(Object.keys(group).length, 42);
    for (const row of Object.values(group)) {
      assert.equal(row.length, changes[name] ? 3 : 2);
      count += row.length - 1;
    }
  }
  assert.equal(count, 294);
});
assertWorkbookCases({
  expected,
  changes,
  fixture,
  emit: async () => {},
  prefix: "450d31e monetary and calendar conversions",
});

const ui = (t, name, options) => openEditor(t, fixture, name, options);
const duration = [0.5, 1 / 48];
const cases = {
  pct: [["20", "5"], [0.2, 0.05], 250, ["20.00%", "5.00%"]],
  duration: [["12:00", "0:30:00"], duration, 12500, ["12:00:00", "0:30:00"]],
  timeDate: [["12:00", "0:30:00"], duration, 12500, ["1900/01/00", "1900/01/00"]],
  numberDate: [["1.25", "2.50"], [1.25, 2.5], 3750, ["1900/01/01", "1900/01/02"]],
  invalidMoney: [["1¥23", "12$34"], ["1¥23", "12$34"], 0],
  typedPercent: [["10%", "5%"], [0.1, 0.05], 150],
};
async function enter(editor, mode, inputs) {
  if (mode === "paste") await editor.external("A1", inputs.join("\n"));
  if (mode === "bar") for (const [i, v] of inputs.entries()) await editor.edit("A" + (i + 1), v);
}
for (const [scenario, [inputs, values, total, shown = values]] of Object.entries(cases)) {
  for (const mode of ["bar", "paste", "control"]) {
    const name = scenario + "-" + mode;
    test("Amounts, durations and stored numbers over two saves / " + name, async (t) => {
      const editor = await ui(t, name);
      await enter(editor, mode, inputs);
      const labels = scenario === "typedPercent" && mode !== "control" ? inputs : shown;
      const numeric = typeof values[0] === "number";
      const results = {
        C1: total,
        C2: numeric ? values[0] + values[1] : 0,
        C3: numeric ? 2 : 0,
        C4: numeric ? 1 : 2,
        C5: numeric ? 1 : 2,
        C6: false,
        C7: total > 5000 ? "over" : "OK",
        C8: numeric,
      };
      for (let round = 0; round < 2; round++)
        await editor.cycle({ A1: labels[0], A2: labels[1], ...results }, (cells) => {
          values.forEach((v, i) => saved(cells, "A" + (i + 1), v, false));
          for (const [a, v] of Object.entries(results)) saved(cells, a, v);
        });
    });
  }
}
for (const mode of ["bar", "paste", "control"]) {
  test("Long identifier control and numeric worksheet identity / " + mode, async (t) => {
    const editor = await ui(t, "longCode-" + mode);
    const codes = ["12345678901234567", "12345678901234568"];
    await enter(editor, mode, codes);
    const typed = mode === "control";
    for (let i = 0; i < 2; i++)
      await editor.cycle(
        {
          C3: typed ? 0 : 2,
          C4: typed ? 2 : 1,
          C5: typed ? 2 : 1,
          ...(typed ? { A1: codes[0], A2: codes[1], C1: false } : {}),
        },
        (cells) => {
          if (typed) codes.forEach((v, i) => saved(cells, "A" + (i + 1), v, false));
          else {
            assert.equal(cells.A1.t, "n");
            assert.equal(cells.A2.t, "n");
            saved(cells, "C1", Number(cells.A1.v) === Number(cells.A2.v));
          }
        },
      );
  });
}
for (const epoch of [1900, 1904])
  test("IFERROR must not hide a valid amount or date / " + epoch, async (t) => {
    const { cycle } = await ui(t, "impact" + epoch);
    const want = {
      C1: 1200,
      C2: -1250.5,
      C3: 100,
      C4: 49.5,
      C5: "OK",
      D1: 1,
      D2: 1,
      D3: (epoch === 1900 ? 45352 : 43890) + 12.5 / 24,
      E1: 1200,
      E2: -1250.5,
      E3: 100,
      E4: 49.5,
      E5: "OK",
    };
    for (let i = 0; i < 2; i++)
      await cycle(want, (cells) => {
        for (const [a, v] of Object.entries(want)) saved(cells, a, v);
        saved(cells, "A1", "1,200.00", false);
        saved(cells, "A2", "-1,250.50", false);
      });
  });

const sequences = JSON.parse(await fixture("input.json"));
const clock = (12 * 3600 + 45 * 60 + 9.25) / 86400;
const stamp = 45351 + (13 * 3600 + 35 * 60 + 27) / 86400;
const dates = (mac) => [
  ...(mac ? ["1900-02-29", "1900-03-01", "1903-12-31", 0] : [60, 61, 1461, 1462]),
  stamp - (mac ? 1462 : 0),
  "2024/02/31",
  clock,
  0.5,
  13 / 24,
  "24:00",
  "24:30:00",
  "30:15",
  1 / 48,
  45292 - (mac ? 1462 : 0),
];
const clocks = ["30:15:00", 1 / 48, "24:00", clock, stamp, "2024/02/31", 0.5, 1.25];
const entries = {
  ids: [...sequences.ids.slice(0, 9), 1, -900, "100円", 1200, 0.12],
  dates: dates(false),
  dates1904: dates(true),
  amounts: [
    0.15,
    0.12,
    1200.35,
    -0.15,
    Number(sequences.amounts[4]),
    1e17,
    1.2e-17,
    0.0005,
    "1/2",
    0.01,
    320,
    1234,
    -123,
    "10,00",
  ],
  fmtdurationhmmss: [30.25 / 24, 1 / 48, 1, clock, "2024-02-29 13:35:27", "2024/02/31", 0.5, 1.25],
  fmthhmmss: clocks,
  fmtyyyymmdd: clocks,
  fmtpercent: [0.2, 0.01, 0.5, 0.12, 0.2, 0.25, -0.08, 1],
};
const presentation = {
  ids: { ...entries.ids, 13: "12%" },
  amounts: { ...entries.amounts, 1: "12%", 3: "-15%", 7: "0.05%" },
  fmtdurationhmmss: [
    "30:15:00",
    "0:30:00",
    "24:00:00",
    "12:45:09",
    "2024-02-29 13:35:27",
    "2024/02/31",
    "12:00:00",
    "30:00:00",
  ],
  fmthhmmss: ["30:15:00", "00:30:00", "24:00", "12:45:09", "13:35:27", "2024/02/31", "12:00:00", "06:00:00"],
  fmtyyyymmdd: [
    "30:15:00",
    "1900/01/00",
    "24:00",
    "1900/01/00",
    "2024/02/29",
    "2024/02/31",
    "1900/01/00",
    "1900/01/01",
  ],
  fmtpercent: ["20.00%", "1.00%", "50.00%", "12.00%", "20.00%", "25.00%", "-8.00%", "100.00%"],
};
for (const [name, values] of Object.entries(entries))
  test("Manual entry and external TSV preserve types / " + name, async (t) => {
    const e = await ui(t, name);
    const source = sequences[name];
    assert.equal(source.length, values.length);
    await e.external("B1", source.join("\n"));
    await enter(e, "bar", source);
    const screen = {};
    const labels = name.startsWith("dates")
      ? { ...source, 6: "12:45:09", 8: "13:00" }
      : (presentation[name] ?? values);
    for (const [i, v] of values.entries()) {
      screen["A" + (i + 1)] = screen["B" + (i + 1)] = labels[i];
      screen["C" + (i + 1)] = typeof v === "number" ? 1 : 2;
      if (!name.startsWith("fmt")) {
        screen["D" + (i + 1)] = screen["C" + (i + 1)];
        screen["E" + (i + 1)] = true;
      }
    }
    await e.cycle(screen, (cells) => {
      for (const [i, v] of values.entries()) {
        for (const col of ["A", "B"]) {
          const key = col + (i + 1);
          saved(cells, key, v, false);
          if (name === "amounts" && i === 6) assert.equal(+cells[key].v, 1.2e-17);
        }
        saved(cells, "C" + (i + 1), screen["C" + (i + 1)]);
      }
    });
  });
for (const locale of ["en-US", "ja-JP"])
  test("Keyboard and explicit conversions / " + locale, async (t) => {
    const name = "focus-" + locale;
    const { p, jump, edit, tick, cycle } = await ui(t, name, { locale });
    assert.equal(await p.evaluate(() => navigator.language), locale);
    for (const [i, v] of sequences[name].entries()) {
      if (v.includes("¥")) await edit("A" + (i + 1), v);
      else {
        await jump("A" + (i + 1));
        await p.keyboard.type(v);
        await p.keyboard.press("Enter");
        await tick();
      }
    }
    const stamp = 45351 + 12.5 / 24;
    const results = {
      C8: 1,
      C9: 2,
      D1: 20,
      D2: 0.5,
      D3: 1 / 48,
      D4: 0.5,
      D5: 1.25,
      D6: "#VALUE!",
      D7: "#VALUE!",
      D10: 0.2,
      E1: 1000,
      E2: 1000,
      E3: 1200,
      E4: stamp,
      E5: stamp,
      E6: 1200,
      E7: 1200,
      E8: 45351,
      E9: stamp,
      E10: "#VALUE!",
    };
    await cycle(
      {
        A1: "20.00%",
        A2: "12:00:00",
        A3: "0:30:00",
        A4: "1900/01/00",
        A5: "1900/01/01",
        A6: "1¥23",
        A7: "12$34",
        A9: sequences[name][8],
        A10: "20%",
        ...results,
      },
      (cells) => {
        [
          0.2,
          0.5,
          1 / 48,
          0.5,
          1.25,
          "1¥23",
          "12$34",
          Number(sequences[name][7]),
          sequences[name][8],
          0.2,
        ].forEach((v, i) => saved(cells, "A" + (i + 1), v, false));
        for (const [k, v] of Object.entries(results)) saved(cells, k, v);
      },
    );
  });

test("Amount grammar validates the whole token and distinguishes format operators from literals", () => {
  for (const [v, w] of [
    ["-¥1,200.50", -1200.5],
    ["($2,000)", -2000],
    ["1,010€", 1010],
    ["￥-22", -22],
    ["10%", 0.1],
    ["1.02E+3", 1020],
    ["2,000.50%", 20.005],
  ]) {
    assert.equal(parseAmount(v)?.number, w, v);
  }
  for (const invalid of [
    "1¥23",
    "12$34",
    "1 23",
    "--5",
    "$$123",
    "1,20",
    "$123%",
    "-(-1)",
    "-￥-1",
    "1,2,3",
    "1.0.0",
    "1,000.0,0",
  ]) {
    assert.equal(parseAmount(invalid), null, invalid);
  }
  for (const fmt of ['0"%"', "0\\%", "0_%,", "0;0%;0", "0*%"])
    assert.equal(enteredAmount(parseAmount("20"), fmt), 20, fmt);
  for (const input of ["20%", "0.2", "20"])
    assert.equal(enteredAmount(parseAmount(input), "0.0%"), 0.2, input);
  assert.equal(enteredAmount(parseAmount("-5"), "0;[Red](0%)"), -0.05);
  assert.equal(separatedNumber("1.200,50", ",", "."), 1200.5);
  assert.equal(separatedNumber("1,0.00", ",", "."), null);
  assert.equal(separatedNumber("1,2,3", ",", "."), null);
  assert.equal(separatedNumber("5%%", ".", ","), 0.0005);
  assert.equal(numericText("30:15:00", true), 30.25 / 24);
  assert.equal(numericText("-1:30", false), -1.5 / 24);
  for (const invalid of ["1:60", "25:05:60", "2024/2/30 13:00"])
    assert.equal(numericText(invalid, false), null);
});

test("Save detects conversion drift underneath IFERROR even when XML agrees with the bad result", async () => {
  async function verify({
    input,
    converted,
    cache,
    xmlCache = cache,
    mac = false,
    formula = "IFERROR(VALUE(A1),0)",
    operand = input,
  }) {
    const zip = new JSZip();
    const string = typeof input === "string";
    const literal = string
      ? '<c r="A1" t="inlineStr"><is><t>' + input + "</t></is></c>"
      : '<c r="A1"><v>' + input + "</v></c>";
    zip.file(
      "xl/worksheets/sheet1.xml",
      "<worksheet><sheetData><row>" +
        literal +
        '<c r="B1"><f>' +
        formula +
        "</f><v>" +
        xmlCache +
        "</v></c></row></sheetData></worksheet>",
    );
    const sheet = {
      name: "Orders",
      cells: {
        "1:1": { row: 1, col: 1, raw: input },
        "1:2": { row: 1, col: 2, formula: "=IFERROR(VALUE(A1),0)" },
      },
    };
    const failures = [];
    await verifyValueSemantics(
      zip,
      { sheets: [sheet] },
      (severity, reason) => failures.push([severity, reason]),
      {
        columnName: (i) => "AB"[i - 1],
        mac,
        expectedSerial: () => undefined,
        spillFor: () => null,
        readOperand: () => operand,
        convertText: () => converted,
        expectedFormula: (c) => c.formula.slice(1),
        expectedCache: () => cache,
      },
      (s) => doc(s).documentElement,
    );
    return failures;
  }
  const mismatch = [["loss", "Orders!A1 / numeric text conversion"]];
  for (const [input, correct] of [
    ["1,250.00", 1250],
    ["20%", 0.2],
    ["12:00", 0.5],
    ["2024-02-29 12:00", 43889.5],
  ]) {
    assert.deepEqual(await verify({ input, converted: correct, mac: true, cache: correct }), []);
    assert.deepEqual(await verify({ input, converted: undefined, mac: true, cache: 0 }), mismatch);
  }
  assert.deepEqual(await verify({ input: "12$34", converted: undefined, cache: 0 }), []);
  assert.deepEqual(await verify({ input: 0.2, operand: 20, cache: 20 }), [
    ["loss", "Orders!A1 / calculation input"],
  ]);
  assert.deepEqual(await verify({ input: 16, cache: 16, xmlCache: "0x10" }), [
    ["loss", "Orders!B1 / formula cache"],
  ]);
  assert.deepEqual(await verify({ input: 16, cache: 16, formula: "IFERROR(VALUE(C1),0)" }), [
    ["loss", "Orders!B1 / formula source"],
  ]);
});

// A typed 20 in A1 means 20%. A native numeric 20 pasted as values
// into A2 must keep its original units despite the same destination style.
for (const mac of [false, true])
  test("Edited units, native numeric paste and original dates / " + (mac ? 1904 : 1900), async (t) => {
    const book = new ExcelJS.Workbook();
    book.properties.date1904 = mac;
    const s = book.addWorksheet("Sales");
    for (let i = 1; i <= 5; i++) s.getColumn(i).width = 23;
    for (const key of ["A1", "A2"]) s.getCell(key).numFmt = "0.00%";
    s.getCell("A2").value = 0.75;
    s.getCell("A3").numFmt = "yyyy/mm/dd hh:mm:ss";
    s.getCell("A4").numFmt = "yyyy/mm/dd hh:mm:ss";
    s.getCell("A4").value = (mac ? 43889 : 45351) + 0.25;
    s.getCell("A5").numFmt = "[h]:mm:ss";
    s.getCell("A6").numFmt = "@";
    s.getCell("B2").value = 20;
    for (let i = 1; i <= 6; i++)
      s.getCell("C" + i).value = { formula: "IF(ISNUMBER(A" + i + "),A" + i + ",-1)" };
    const e = await openEditor(t, () => book.xlsx.writeBuffer(), "units");
    await e.edit("A1", "20");
    await e.edit("A3", "12:00");
    await e.edit("A4", "12:00");
    await e.edit("A5", "26:30:00");
    await e.edit("A6", "1,000");
    await e.paste("B2", "A2", "values");
    const want = [0.2, 20, 0.5, (mac ? 43889 : 45351) + 0.5, 26.5 / 24, "1,000"];
    await e.cycle(
      {
        C1: 0.2,
        C2: 20,
        C3: 0.5,
        C4: want[3],
        C5: want[4],
        C6: -1,
        A4: "2024/02/29 12:00:00",
        A5: "26:30:00",
        A6: "1,000",
      },
      (cells) => {
        want.forEach((v, i) => saved(cells, "A" + (i + 1), v, false));
        saved(cells, "C2", 20);
        assert.equal(cells.A2.t, "n");
      },
    );
  });
