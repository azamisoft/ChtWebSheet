import { test } from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import {
  observeFormulaIdentity,
  formulaReadsCurrent,
  forgetCalculation,
} from "../../src/modules/formula/calculation-state.js";
import { verifyValueSemantics } from "../../src/modules/workbook/excel-value-audit.js";
const fixture = (name) => readFile(new URL("./fixtures/excel-5360b23/" + name, import.meta.url));
const checks = JSON.parse(await fixture("formulas.json"));
const doc = (xml) => new JSDOM(xml, { contentType: "text/xml" }).window.document;
const column = (c, vs) => Object.fromEntries(vs.map((v, i) => [c + (i + 1), v]));
function same(value, want, label) {
  if (typeof want === "number") {
    assert.ok(
      value != null &&
        String(value).trim() !== "" &&
        Math.abs(+String(value).replaceAll(",", "") - want) < 1e-8,
      label + " " + value + " != " + want,
    );
  } else assert.equal(value, typeof want === "boolean" ? String(want).toUpperCase() : want, label);
}
async function inspect(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = async (name) => doc(await zip.file("xl/" + name + ".xml").async("string"));
  const s = await xml("worksheets/sheet1");
  const strings = zip.file("xl/sharedStrings.xml") ? (await xml("sharedStrings")).querySelectorAll("si") : [];
  const cells = Object.fromEntries(
    [...s.querySelectorAll("sheetData c")].map((c) => {
      const t = c.getAttribute("t") || "n",
        v = c.querySelector("v")?.textContent;
      return [
        c.getAttribute("r"),
        {
          t,
          v: t === "s" ? strings[+v].textContent : v,
          f: c.querySelector("f")?.textContent,
          ref: c.querySelector("f")?.getAttribute("ref"),
          style: c.getAttribute("s"),
        },
      ];
    }),
  );
  return { cells, xml, zip };
}
function saved(cells, a, want, formula = true) {
  const c = cells[a],
    type =
      typeof want === "number"
        ? "n"
        : typeof want === "boolean"
          ? "b"
          : String(want).startsWith("#")
            ? "e"
            : formula
              ? "str"
              : "s";
  assert.ok(c, a);
  assert.equal(c.t, type, a + " XML type");
  assert.equal(!!c.f, formula, a + " formula");
  same(c.v, type === "b" ? String(+want) : want, a + " XML value");
}
async function ui(t, name, region) {
  const x = await session(t, undefined, region);
  const { p, open, save } = x;
  await p.context().grantPermissions(["clipboard-read", "clipboard-write"]);
  const tick = () =>
    p.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  const sel = (a) => p.locator('.sheet-cell[data-address="' + a + '"]').click();
  async function format(a, fmt) {
    await sel(a);
    await p.locator('[data-ribbon-style="numberFormat"]').selectOption(fmt);
    await tick();
  }
  async function paste(a, dest, mode, op, end) {
    if (end) {
      const pos = (k) => p.locator('.sheet-cell[data-address="' + k + '"]').boundingBox();
      const first = await pos(a),
        last = await pos(end);
      await p.mouse.move(first.x + 20, first.y + 7);
      await p.mouse.down();
      await p.mouse.move(last.x + 20, last.y + 7, { steps: 15 });
      await p.mouse.up();
    } else await sel(a);
    await p.keyboard.press("Control+c");
    await tick();
    await sel(dest);
    if (mode === "ordinary") {
      await p.keyboard.press("Control+v");
      // A headless browser may use the delayed keyboard fallback.
      await p.waitForFunction(() =>
        /貼り付けました|配列の一部/.test(document.querySelector("#statusText")?.textContent),
      );
      return;
    }
    await p.keyboard.press("Control+Alt+V");
    const dialog = p.locator('[data-data-dialog="paste-special"]');
    await dialog.locator('input[value="' + mode + '"]').check();
    if (op) await dialog.locator('input[value="' + op + '"]').check();
    await dialog.locator('[data-data-dialog-action="ok"]').click();
    await tick();
  }
  async function external(addr, text) {
    await sel(addr);
    assert.ok(
      await p.evaluate((text) => {
        const d = new DataTransfer();
        d.setData("text/plain", text);
        const e = new ClipboardEvent("paste", { clipboardData: d, cancelable: true, bubbles: true });
        document.dispatchEvent(e);
        return e.defaultPrevented;
      }, text),
    );
    await tick();
  }
  async function display(expected) {
    const values = await p.evaluate(
      (keys) =>
        keys.map(
          (k) => document.querySelector('.sheet-cell[data-address="' + k + '"] .cell-content')?.textContent,
        ),
      Object.keys(expected),
    );
    Object.entries(expected).forEach(([k, w], i) => same(values[i], w, name + "!" + k));
  }
  let round = 0;
  async function cycle(expected, verify) {
    await tick();
    await display(expected);
    const bytes = await save();
    assert.deepEqual(x.prompts, []);
    const data = await inspect(bytes);
    await verify(data.cells, data);
    await open(name + "-" + round++ + ".xlsx", bytes);
    await tick();
    await display(expected);
  }
  const original = await fixture(name + ".xlsx");
  await open(name + ".xlsx", original);
  await tick();
  t.after(() => assert.deepEqual([...x.errors, ...x.prompts], []));
  return { ...x, original, cycle, display, format, paste, external, tick, sel };
}
test("The 5360b23 audit manifest covers all 240 source checks", () => {
  assert.deepEqual(
    Object.values(checks).map((a) => a.length),
    [60, 60, 35, 35, 20, 30],
  );
  for (const group of Object.values(checks)) assert.equal(new Set(group.map(([a]) => a)).size, group.length);
});
for (const [name, cases] of Object.entries(checks))
  test("Formula display, XML and reopen / " + name, async (t) => {
    const { cycle, original } = await ui(t, name);
    const { cells: source } = await inspect(original);
    await cycle(Object.fromEntries(cases.map(([a, , v]) => [a, v])), (cells) => {
      for (const [a, f, v] of cases) {
        assert.equal(source[a].f, f, name + " source " + a);
        saved(cells, a, v);
      }
    });
  });
test("Equal-valued formula replacement invalidates metadata, including undo and redo", async (t) => {
  const { edit, cycle, p, display, tick, sel } = await ui(t, "formula-status");
  const changes = ["=3+4", "8", "=9*2", "=2+3", "3"];
  for (const [i, x] of changes.entries()) await edit("A" + (i + 1), x);
  for (const first of [true, false]) {
    if (!first) {
      await edit("A1", "7");
      await sel("E3");
      await p.keyboard.press("Control+z");
      await tick();
      await display({ B1: true, C1: "=3+4", D6: 300 });
      await p.keyboard.press("Control+y");
      await tick();
    }
    const flags = [first, false, true, true, false];
    const expected = {
      ...column("A", [7, 8, 18, 5, 3]),
      ...column("B", flags),
      ...column(
        "C",
        flags.map((v, i) => (v ? changes[i] : "literal")),
      ),
      ...column(
        "D",
        flags.map((v) => (v ? 100 : 0)),
      ),
      D6: first ? 300 : 200,
      ...column("E", [70, 80, 180, 50, 30]),
    };
    await cycle(expected, (cells) => {
      for (const [a, v] of Object.entries(expected)) saved(cells, a, v, a[0] !== "A" || flags[+a[1] - 1]);
    });
  }
});
test("Format as text through the ribbon before entry", async (t) => {
  const { edit, cycle, format } = await ui(t, "ribbonText");
  const input = ["0000123", "12345678901234567", "=1+2", "TRUE", "'0000123"];
  for (const [i, x] of input.entries()) {
    await format("A" + (i + 1), "text");
    await edit("A" + (i + 1), x);
  }
  const values = column(
    "A",
    input.map((x) => x.replace(/^'/, "")),
  );
  await cycle(
    {
      ...values,
      ...column(
        "B",
        input.map(() => 2),
      ),
    },
    (cells) => {
      for (const [a, v] of Object.entries(values)) saved(cells, a, v, false);
    },
  );
});
for (const [epoch, n] of [
  [1900, 45351],
  [1904, 43889],
]) {
  test("Keyboard and external paste use destination formats / " + epoch, async (t) => {
    const { edit, cycle, external } = await ui(t, "text" + epoch);
    const input = [
      "00123",
      "000000000000123456789",
      "TRUE",
      "=1+2",
      "'=2+3",
      "  space  ",
      String(n),
      "2024/02/29",
      "2024-02-29",
      "'=7+9",
    ];
    for (const [i, x] of input.entries()) await edit("A" + (i + 1), x);
    await external("B1", input.join("\n"));
    const types = input.map((_, i) => (i >= 6 && i < 9 ? 1 : 2));
    const output = input.map((v, i) => (types[i] === 1 ? "2024-02-29" : v.replace(/^'/, "")));
    await cycle(
      {
        ...column("A", output),
        ...column("B", output),
        ...column("C", types),
        ...column("D", types),
        ...column(
          "E",
          types.map(() => true),
        ),
      },
      (cells) => {
        for (const c of ["A", "B"])
          output.forEach((v, i) => saved(cells, c + (i + 1), types[i] === 1 ? n : v, false));
      },
    );
  });
  test("Date-only text, time and serial literals / " + epoch, async (t) => {
    const { edit, cycle } = await ui(t, "iso" + epoch);
    const inputs = [
      "2024-02-29",
      "2024/02/29",
      "2024年2月29日",
      "2024-02-29 00:00:00",
      "2024/02/29 23:01:01",
      "2024-02-29T00:00:00",
      String(n),
      "2024-03-01",
    ];
    for (const [i, x] of inputs.entries()) await edit("A" + (i + 1), x);
    const serials = inputs.map((_, i) => (i === 4 ? n + 82861 / 86400 : i === 7 ? n + 1 : n));
    const labels = serials.map((v, i) =>
      i === 4 ? "2024/02/29 23:01:01" : i === 7 ? "2024/03/01 00:00:00" : "2024/02/29 00:00:00",
    );
    await cycle(
      {
        ...column("A", labels),
        ...column("B", serials),
        ...column(
          "D",
          serials.map((v) => v === n),
        ),
      },
      (cells) =>
        serials.forEach((v, i) => {
          saved(cells, "A" + (i + 1), v, false);
          saved(cells, "B" + (i + 1), v);
          saved(cells, "C" + (i + 1), v % 1);
          saved(cells, "D" + (i + 1), v === n);
        }),
    );
  });
}
for (const mode of ["typer", "external"])
  test("1904 calendar milliseconds / " + mode, async (t) => {
    const { edit, external, cycle } = await ui(t, "calendar-" + mode);
    const list = [
      "1904-01-01",
      "2024/02/29",
      "2024-02-29",
      "2024/02/29 23:59:59",
      "2024/02/29 11:22:33.789",
      "43889",
      "43889.25",
    ];
    if (mode === "typer") for (const [i, v] of list.entries()) await edit("A" + (i + 1), v);
    else await external("A1", list.join("\n"));
    const values = [0, 43889, 43889, 43889 + 86399 / 86400, 43889 + 40953.789 / 86400, 43889, 43889.25];
    const labels = [
      "1904/01/01 00:00:00.000",
      ...["00:00:00.000", "00:00:00.000", "23:59:59.000", "11:22:33.789", "00:00:00.000", "06:00:00.000"].map(
        (v) => "2024/02/29 " + v,
      ),
    ];
    await cycle(
      {
        ...column("A", labels),
        ...column(
          "B",
          values.map(() => 1),
        ),
        ...column("C", values),
        ...column(
          "D",
          values.map((v) => (v ? 2024 : 1904)),
        ),
      },
      (cells) =>
        values.forEach((v, i) => {
          saved(cells, "A" + (i + 1), v, false);
          saved(cells, "C" + (i + 1), v);
        }),
    );
  });
for (const mode of ["values", "all", "valuesNumberFormats"])
  test("Paste arithmetic snapshots live results and propagates errors / " + mode, async (t) => {
    const { edit, paste, cycle, display } = await ui(t, "arithmetic-" + mode);
    await edit("D2", "2");
    await edit("B3", "=10*2");
    await display({ B1: 20, B2: 20, B3: 20, B4: "#DIV/0!" });
    await paste("A1", "B1", mode, "add", "A4");
    for (const [i, op] of ["divide", "subtract", "multiply", "divide"].entries())
      await paste("A" + (5 + i), "B" + (5 + i), mode, op);
    const b = [23, 23, 23, "#DIV/0!", "#DIV/0!", 17, 60, 20 / 3],
      c = b.map((v) => (typeof v === "string" ? -1 : v));
    await cycle({ ...column("B", b), ...column("C", c) }, (cells) =>
      b.forEach((v, i) => {
        saved(cells, "B" + (i + 1), v, false);
        saved(cells, "C" + (i + 1), c[i]);
      }),
    );
  });
test("Overlapping dependencies freeze both operands before any target changes", async (t) => {
  const { edit, paste, cycle } = await ui(t, "arithmetic-values");
  await edit("B2", "=B1+10");
  await edit("B3", "=B2+10");
  await edit("A2", "=B1/2");
  await paste("A1", "B1", "values", "add", "A3");
  await cycle({ B1: 23, B2: 40, B3: 43 }, (cells) =>
    [23, 40, 43].forEach((v, i) => saved(cells, "B" + (i + 1), v, false)),
  );
});
for (const mode of ["values", "valuesNumberFormats", "ordinary", "formulas", "formulasNumberFormats"])
  test("Whole and partial spill capture / " + mode, async (t) => {
    const keepFormula = mode === "ordinary" || mode.startsWith("formulas");
    const { paste, cycle } = await ui(t, "spill-" + (keepFormula ? "ordinary" : mode));
    await paste("A1", "B1", mode, null, "A4");
    await paste("A2", "D2", mode, null, "A3");
    const values = [10, 15, 20, 25];
    await cycle(
      { ...column("A", values), ...column("B", values), B5: 70, C1: 70, D2: 15, D3: 20 },
      (cells) => {
        values.forEach((v, i) => saved(cells, "B" + (i + 1), v, !i && keepFormula));
        if (keepFormula) assert.equal(cells.B1.ref, "B1:B4");
        saved(cells, "D2", 15, false);
        saved(cells, "D3", 20, false);
        saved(cells, "B5", 70);
      },
    );
  });
for (const mode of ["values", "ordinary", "external"])
  test("Reject a follower overwrite atomically / " + mode, async (t) => {
    const { paste, cycle, external } = await ui(t, "spillwrite-" + (mode === "external" ? "ordinary" : mode));
    if (mode === "external") await external("A2", "99\t22");
    else await paste("B1", "A2", mode);
    await cycle({ A1: 10, A2: 15, A3: 20, B1: 99, C1: 45, D1: 16, E1: 21 }, (cells) => {
      assert.equal(cells.A1.ref, "A1:A3");
      saved(cells, "A2", 15, false);
      saved(cells, "A3", 20, false);
      saved(cells, "C1", 45);
      assert.equal(cells.B2?.v, undefined);
    });
  });
for (const [tag, locale, timezoneId] of [
  ["jp", "ja-JP", "Asia/Tokyo"],
  ["cn", "zh-CN", "Asia/Shanghai"],
  ["us", "en-US", "America/Los_Angeles"],
])
  test("Local calendar criteria, incremental SUMIFS and text / " + locale, async (t) => {
    const { p, edit, cycle } = await ui(t, "local-" + tag, { locale, timezoneId });
    assert.deepEqual(
      await p.evaluate(() => [navigator.language, Intl.DateTimeFormat().resolvedOptions().timeZone]),
      [locale, timezoneId],
    );
    const input = ["2024-02-29", "2024/02/29", "00123", "12345678901234567", "=1+2"];
    for (const [i, v] of input.entries()) await edit("C" + (i + 3), v);
    for (const sum of [90, 450]) {
      if (sum === 450) await edit("B4", "400");
      const formulas = {
        ...column("D", [45351, 1, 1, 2, 2, 1, sum, sum, 29, 29, true, 1, 0, 0, "01:00:00"]),
        ...column("E", [2, 1, sum, 2024, 2, 2, 2, 2, 5, 17, false, sum, 50, 45351, 45351]),
      };
      await cycle(
        {
          ...formulas,
          C3: "2024/02/29 00:00:00",
          C4: "2024/02/29 00:00:00",
          C5: input[2],
          C6: input[3],
          C7: input[4],
          C8: "2024/02/29 01:00:00",
        },
        (cells) => {
          for (const [a, v] of Object.entries(formulas)) saved(cells, a, v);
          for (let i = 0; i < input.length; i++) saved(cells, "C" + (i + 3), i < 2 ? 45351 : input[i], false);
        },
      );
    }
  });
test("Absence, literal empty text, and formula empty text stay distinct", async (t) => {
  const { cycle } = await ui(t, "zero");
  const values = column("B", [7, 2, 7, 7, 2, 1, 2, false, false, 2, 2, 2, 5, 9, 0]);
  await cycle(values, (cells) => {
    assert.equal(cells.A8?.v, undefined);
    saved(cells, "A9", "", false);
    for (const [a, v] of Object.entries(values)) saved(cells, a, v);
  });
});
test("A simulated v8 HTML workbook cannot infer calendar type from formatting alone", async (t) => {
  const { save, open, cycle } = await ui(t, "legacytext");
  const html = (await save("html"))
    .toString()
    .replace(
      /(<script id="websheet-model"[^>]*data-cws-model[^>]*>)([\s\S]*?)(<\/script>)/,
      (_, o, j, end) => {
        const m = JSON.parse(j);
        (m.model || m).version = 8;
        return o + JSON.stringify(m) + end;
      },
    );
  assert.match(html, /"version":8\b/);
  await open("legacytext-v8.html", Buffer.from(html));
  const values = ["2024-02-29", "000123", "=1+2", "2024/02/29", "2024-02-29T00:00:00Z", "2024年2月29日"];
  await cycle(
    {
      ...column("A", values),
      ...column(
        "B",
        values.map(() => 2),
      ),
    },
    (cells) => values.forEach((v, i) => saved(cells, "A" + (i + 1), v, false)),
  );
});
test("Formatting controls survive an unrelated edit and two Excel saves", async (t) => {
  const { save, open, edit, prompts, errors } = await session(t);
  await open("theme.xlsx", await readFile(new URL("./fixtures/excel-25adeb0/formats.xlsx", import.meta.url)));
  for (let i = 0; i < 2; i++) {
    if (i) await edit("B1", "7");
    const bytes = await save(),
      { cells, xml } = await inspect(bytes),
      styles = await xml("styles");
    for (const [a, name, rgb, theme, tint] of [
      ["A6", "fill", "FF95B3D7", "4", 0.4],
      ["A7", "font", "FF903C3A", "5", -0.25],
      ["A7", "border", "FFAFC97A", "6", 0.2],
    ]) {
      const xf = styles.querySelector("cellXfs").children[+cells[a].style];
      const color = styles
        .querySelector(name + "s")
        .children[+xf.getAttribute(name + "Id")].querySelector("color,fgColor");
      assert.ok(
        color.getAttribute("rgb") === rgb ||
          (color.getAttribute("theme") === theme && +color.getAttribute("tint") === tint),
        a + " " + name,
      );
    }
    saved(cells, "B1", i ? 7 : 5, false);
    await open("theme-" + i + ".xlsx", bytes);
  }
  assert.deepEqual([...prompts, ...errors], []);
});
test("Save audit rejects equal-valued formula substitution, stale metadata reads and lost empty text", async () => {
  const sheet = {
    name: "Sales",
    cells: {
      "1:1": { row: 1, col: 1, raw: 7 },
      "1:2": { row: 1, col: 2, formula: "=ISFORMULA(A1)" },
      "1:3": { row: 1, col: 3, raw: "" },
    },
  };
  const hf = { dependencyGraph: {} },
    at = { sheet: 0, row: 0, col: 1 },
    ast = {};
  const read = (cell) =>
    observeFormulaIdentity(hf.dependencyGraph, at, ast, { sheet, row: 1, col: 1, cell }, false);
  read({ formula: "=3+4" });
  const audit = async (body) => {
    const zip = new JSZip();
    zip.file(
      "xl/worksheets/sheet1.xml",
      '<worksheet><sheetData><row><c r="A1"><v>7</v></c>' + body + "</row></sheetData></worksheet>",
    );
    const problems = [];
    await verifyValueSemantics(
      zip,
      { sheets: [sheet] },
      (code, v) => problems.push(v),
      {
        columnName: (i) => "ABC"[i - 1],
        mac: false,
        spillFor: () => null,
        expectedSerial: () => undefined,
        expectedFormula: (c) => c.formula.slice(1),
        expectedCache: () => false,
        currentReads: () => formulaReadsCurrent(hf, at),
      },
      (s) => doc(s).documentElement,
    );
    return problems.sort();
  };
  const good = '<c r="B1" t="b"><f>ISFORMULA(A1)</f><v>0</v></c><c r="C1" t="inlineStr"><is><t/></is></c>';
  assert.deepEqual(await audit(good), ["Sales!B1 / stale formula dependency"]);
  read(sheet.cells["1:1"]);
  assert.deepEqual(await audit(good), []);
  assert.deepEqual(await audit('<c r="B1" t="b"><f>FALSE()</f><v>1</v></c>'), [
    "Sales!B1 / formula cache",
    "Sales!B1 / formula source",
    "Sales!C1 / literal",
  ]);
  read({ formula: "=7" });
  forgetCalculation(hf, at);
  assert.equal(formulaReadsCurrent(hf, at), true);
});
test("Excel HTML paste respects explicit strings, number formats, formulas and workbook serials", async (t) => {
  const { sel, p, cycle } = await ui(t, "text1904");
  await sel("A1");
  await p.evaluate(() => {
    const d = new DataTransfer();
    d.setData(
      "text/html",
      '<table><tr><td x:str="">=3+7</td><td style="mso-number-format:@">00000123</td></tr><tr><td x:num="43889" style="mso-number-format:yyyy/mm/dd">2024/02/29</td><td x:fmla="=2+3">5</td></tr></table>',
    );
    const e = new ClipboardEvent("paste", { clipboardData: d, cancelable: true, bubbles: true });
    document.dispatchEvent(e);
  });
  await cycle(
    { A1: "=3+7", B1: "00000123", A2: "2024/02/29", B2: 5, C1: 2, D1: 2, C2: 1, D2: 1 },
    (cells) => {
      saved(cells, "A1", "=3+7", false);
      saved(cells, "B1", "00000123", false);
      saved(cells, "A2", 43889, false);
      saved(cells, "B2", 5);
    },
  );
});
test("A rejected save identifies equal-result formula damage, cancels and allows retry", async (t) => {
  const { open, save, edit, p, grid, errors, prompts, downloads } = await session(t);
  await open("formula-status.xlsx", await fixture("formula-status.xlsx"));
  await edit("A1", "=3+4");
  await p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.restoreParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      if (doc.documentElement.localName === "row") {
        const f = doc.querySelector('c[r="A1"] f');
        if (f) f.textContent = "7";
      }
      return doc;
    };
  });
  await save("xlsx", false);
  assert.deepEqual(downloads, []);
  assert.match(prompts.at(-1), /Sales!A1.*formula source/);
  await p.evaluate(() => window.restoreParser());
  assert.equal(await grid("A1"), "7");
  const { cells } = await inspect(await save());
  assert.equal(cells.A1.f, "3+4");
  saved(cells, "A1", 7);
  assert.deepEqual(errors, []);
  assert.equal(prompts.length, 1);
});
