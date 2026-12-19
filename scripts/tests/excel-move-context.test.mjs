import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { openEditor, saved } from "./helpers/excel-editor.mjs";
import { referenceContext } from "../../src/modules/formula/reference-context.js";

const fixture = (name) => readFile(new URL("./fixtures/excel-450d31e/" + name, import.meta.url));

test("String quotes, escaped table headers and external workbook boundaries keep source offsets", () => {
  for (const expression of [
    '="["&A1&"]"',
    '="x""["&A1',
    "=Table1[[#Headers],[B2]]+A1",
    "=Table1[Cost']total]+A1",
    "='O''Brien 2'!A1",
    '=IF("]"="[",A1,0)',
  ]) {
    const mask = referenceContext(expression);
    assert.equal(mask.length, expression.length);
    assert.equal(mask.indexOf("A1"), expression.indexOf("A1"));
    assert.ok(!mask.includes("B2"));
  }
  assert.ok(referenceContext("=[book.xlsx]Other!A1").endsWith("]Other!A1"));
});

async function sheet(e, name) {
  if ((await e.p.locator(".sheet-tab.is-active").textContent()) === name) return;
  await e.p.locator(".sheet-tab").filter({ hasText: name }).first().click();
  await e.p.waitForFunction((n) => document.querySelector(".sheet-tab.is-active")?.textContent === n, name);
  await e.tick();
}
async function press(e, key) {
  await e.p.keyboard.press(key);
  await e.tick();
}
const snapshot = (e) =>
  e.p.evaluate(() =>
    Object.fromEntries(
      [..."ABCDE"].flatMap((col) =>
        Array.from({ length: 10 }, (_, i) => {
          const key = col + (i + 1);
          return [
            key,
            document.querySelector('.sheet-cell[data-address="' + key + '"] .cell-content')?.textContent ??
              "",
          ];
        }),
      ),
    ),
  );
async function paste(e, dest) {
  if (await e.p.locator('.sheet-cell[data-address="' + dest + '"]').count()) await e.sel(dest);
  else await e.jump(dest);
  await press(e, "Control+v");
  await e.p.waitForFunction(() => /貼り付け/.test(document.querySelector("#statusText").textContent));
  await e.tick();
}

const moves = {
  refs: {
    want: {
      B1: 500,
      C1: "positive",
      C2: "[500]",
      C3: 500,
      C5: "500[500",
      C6: 1000,
      C7: 1000,
      C9: 0,
      C10: 500,
    },
    source: { C2: '"["&B1&"]"', C3: 'IF("[x"="[x",B1,0)', C5: 'B1&"["&B1', C9: 'INDIRECT("A1")' },
  },
  array: {
    want: { B1: 10, B2: 12, B3: 14, C1: 20, C2: 11, C7: 22 },
    source: { B1: "_xlfn.SEQUENCE(3,1,10,2)", C1: "B1*2" },
  },
  quote: {
    end: "A4",
    want: { B1: "00123", B2: "=2+3", B3: "FALSE", B4: "2024-05-01", C1: true, C2: false, C3: true, C4: true },
    source: { C2: "_xlfn.ISFORMULA(B2)" },
  },
  merge: { want: { B1: 500, C1: 1000, C3: 500 }, source: { C3: "SUM(B1:B2)" } },
  mergeDest: { from: "D1", to: "A2", want: { A1: 41, C1: 82, C2: 42 }, source: { C1: "A1*2" } },
  blank: { end: "A2", want: { B1: 500, C1: 1000, C3: 500, C5: 1 }, source: { C3: "SUM(B1:B2)" } },
  block: {
    end: "A2",
    want: { B1: 500, B2: 20, C1: 1000, C3: 520, C6: 60 },
    source: { C3: "SUM(B1:B2)", C6: "B2*3" },
  },
  rectangle: {
    end: "B2",
    to: "D1",
    want: { D1: 500, D2: 20, E1: 5, E2: 2, C1: 1000, C3: 520, C9: 527 },
    source: { C3: "SUM(D1:D2)", C9: "SUM(D1:E2)" },
  },
  overlap: {
    end: "A2",
    to: "A2",
    want: { A2: 500, A3: 20, C1: 1000, C3: 520 },
    source: { C3: "SUM(A2:A3)" },
  },
  stalePart: {
    end: "A2",
    to: "A2",
    want: { A1: 500, A2: 789, A3: 3, C1: 1000, C3: 1289 },
    source: { C3: "SUM(A1:A2)" },
  },
  dep: { end: "A2", want: { B1: 40, B2: 20, C1: 80, C3: 60 }, source: { B1: "B2*2", C3: "SUM(B1:B2)" } },
  outside: {
    other: "Other",
    want: { C1: 66, C2: 34, C4: 53 },
    source: { C1: "Other!B1*2" },
    target: ["SUM(Sales!A2:A4)", 33],
  },
  across: {
    other: "Costs",
    end: "A2",
    want: { C1: 2040, C2: 1021, C3: 1040 },
    source: { C3: "SUM(Costs!B1:B2)" },
    target: ["B2+1000", 1020],
  },
  spaced: {
    other: "O'Brien 2",
    end: "A2",
    want: { C1: 2040, C2: 1021, C3: 1040 },
    source: { C3: "SUM('O''Brien 2'!B1:B2)" },
    target: ["B2+1000", 1020],
  },
  brackets: {
    other: "Total",
    want: { C2: "[500]", C3: 500, C6: 1500 },
    source: { C2: "Total!B1" },
    target: ['"["&Sales!A2&"]"', "[500]"],
  },
};
for (const [mode, { end, from = "A1", to = "B1", other, want, source, target }] of Object.entries(moves)) {
  test("Cut reference context, undo, redo and serialized dependencies / " + mode, async (t) => {
    const e = await openEditor(t, fixture, "cut" + mode);
    const initial = await snapshot(e);
    if (mode === "blank") {
      await e.sel(from);
      await press(e, "Shift+ArrowDown");
    } else await e.selectRange(from, end);
    await press(e, "Control+x");
    if (mode === "stalePart") await e.edit("A2", "789");
    if (other) await sheet(e, other);
    await paste(e, to);
    if (other) {
      await e.display({ B1: target[1] });
      await sheet(e, "Sales");
    }
    await e.display(want);
    const moved = await snapshot(e);
    await press(e, "Control+z");
    await sheet(e, "Sales");
    assert.deepEqual(await snapshot(e), initial);
    await press(e, "Control+y");
    await sheet(e, "Sales");
    assert.deepEqual(await snapshot(e), moved);
    await e.cycle(want, async (cells, { xml }) => {
      if (mode !== "stalePart") assert.ok(!cells[from]?.f && cells[from]?.v == null);
      for (const [a, f] of Object.entries(source)) assert.equal(cells[a]?.f, f, a);
      for (const [a, v] of Object.entries(want)) saved(cells, a, v, a.startsWith("C") || !!source[a]);
      if (mode === "quote") assert.equal(cells.B2.f, undefined);
      if (other) {
        const c = (await xml("worksheets/sheet2")).querySelector('c[r="B1"]');
        assert.equal(c.querySelector("f").textContent, target[0]);
        assert.equal(c.querySelector("v").textContent, String(target[1]));
      }
    });
    assert.deepEqual(await snapshot(e), moved);
    if (other) {
      await sheet(e, other);
      await e.display({ B1: target[1] });
    }
  });
}
