import Excel from "exceljs";
import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { openEditor, saved, inspect, doc, snapshot, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import {
  tableIdentifier,
  uniqueTableIdentifier,
  explicitTableData,
  transformTableReferences,
} from "../../src/modules/workbook/table-identity.js";
import { verifySheetTables } from "../../src/modules/workbook/excel-table-audit.js";
const fixture = (name) => readFile(new URL("./fixtures/excel-cff7166/" + name, import.meta.url));
const matrix = JSON.parse(await fixture("matrix.json"));
test("cff7166 / 672 checkpoints, table names and lexical boundaries", () => {
  assert.equal(Object.keys(matrix).length, 8);
  for (const { manifest } of Object.values(matrix)) assert.equal(Object.keys(manifest).length, 42);
  const used = new Set(),
    long = "売".repeat(255);
  assert.equal(uniqueTableIdentifier(long, used), long);
  assert.equal(uniqueTableIdentifier(long, used), "売".repeat(253) + "_2");
  assert.equal(tableIdentifier("XFD1048576"), "Table_XFD1048576");
  assert.equal(tableIdentifier("XFE1048576"), "XFE1048576");
  const model = { sheets: [{ name: "Data", tables: [{ name: "売上", range: {} }] }] };
  const text = 'SUM(売上)+ROWS(売上[#All])+"売上"&Other[売上]&売上(1)&[Book]Data!売上';
  assert.equal(explicitTableData(text, model), text.replace("SUM(売上)", "SUM(売上[#Data])"));
  assert.equal(
    transformTableReferences('SUM(売上[金額])+"売上[金額]"&Other[金額]', (n) =>
      n === "売上" ? "#REF!" : null,
    ),
    'SUM(#REF!)+"売上[金額]"&Other[金額]',
  );
});
function verifyValues(cells, values) {
  for (const [a, want] of Object.entries(values)) saved(cells, a, want);
}
for (const [name, { change, manifest }] of Object.entries(matrix)) {
  test("Table and calendar forced recalculation / " + name, async (t) => {
    const e = await openEditor(t, fixture, name),
      runs = [];
    for (const phase of [0, 1]) {
      if (phase) await e.edit(...change);
      const values = Object.fromEntries(
        Object.entries(manifest).map(([k, v]) => [k, v.want[phase] ?? v.want[0]]),
      );
      await e.cycle(values, (cells, { zip }) => {
        verifyValues(cells, values);
        for (const [a, { f }] of Object.entries(manifest)) {
          // Excel's unqualified table reference excludes both headers and totals.
          const expected = f.replace(/^(SUM|ROWS)\(([\p{L}_]+)\)$/u, "$1($2[#Data])");
          assert.equal(cells[a].f, expected, a);
        }
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
}

async function command(e, tab, cmd) {
  await e.p.locator('[data-ribbon-tab="' + tab + '"]').click();
  await e.p.locator('[data-ribbon-command="' + cmd + '"]').click();
}
async function area(e, a, b) {
  await e.sel(a);
  if (b) await e.p.locator('.sheet-cell[data-address="' + b + '"]').click({ modifiers: ["Shift"] });
}
async function message(e) {
  await e.tick();
  if (!(await e.p.locator("#messageBox").isVisible())) return "";
  const text = await e.p.locator("#messageBoxText").innerText();
  await e.p.locator("#messageBox [data-message-box-close]").first().click();
  await e.tick();
  return text;
}
async function structure(e, a, kind, option, end) {
  await area(e, a, end);
  await command(e, "home", kind + "-cells");
  const dialog = e.p.locator("#cellStructureDialog");
  await dialog.locator('input[value="' + option + '"]').check();
  await dialog.locator('[data-cell-structure-action="ok"]').click();
  const msg = await message(e);
  if (await dialog.isVisible()) await dialog.locator('[data-cell-structure-action="cancel"]').click();
  return msg;
}
async function deduplicate(e, end, first = "A1", header = true) {
  await area(e, first, end);
  await command(e, "data", "data-remove-duplicates");
  const check = e.p.locator('[data-data-field="header"]');
  if (await check.isEnabled()) await check.setChecked(header);
  else assert.equal(await check.isChecked(), header);
  const boxes = e.p.locator("[data-data-duplicate-col]");
  for (let i = 0; i < (await boxes.count()); i++) await boxes.nth(i).setChecked(i === 0);
  await e.p.locator('[data-data-dialog-action="ok"]').click();
  return message(e);
}
async function tableBounds(xml, ref) {
  const table = (await xml("tables/table1")).documentElement;
  assert.equal(table.getAttribute("ref"), ref);
  assert.equal(table.querySelector("autoFilter")?.getAttribute("ref"), ref);
}
async function history(e, act, blocked = false) {
  const initial = await snapshot(e);
  await act();
  await e.tick();
  const changed = await snapshot(e);
  if (blocked) return assert.deepEqual(changed, initial, "rejected or no-op");
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), initial, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), changed, "redo");
}
// Calc 26.8 reads even a standalone SUM(#REF!) as #NAME?. Check
// CWS and its XML strictly above. In Calc a retired field must remain
// an error and IFERROR must still take the fallback, even after reuse.
function referenceRun(zip, values) {
  const broken = Object.keys(values).filter((a) => values[a] === "#REF!");
  return {
    zip,
    values: Object.fromEntries(Object.entries(values).filter(([, v]) => v !== "#REF!")),
    verify(cells) {
      for (const a of broken) {
        assert.equal(cells[a]?.t, "e", a);
        assert.match(cells[a].v, /^#(?:REF!|NAME\?)$/, a);
      }
    },
  };
}
const operations = {
  drop: ["B1", "delete", "entire-column"],
  recycle: ["B1", "delete", "entire-column"],
  headerRow: ["A1", "delete", "entire-row"],
  headerShift: ["A1", "delete", "shift-up", "C1"],
  all: ["A1", "delete", "shift-up", "C4"],
  colinsert: ["B1", "insert", "entire-column"],
  rowinsert: ["A3", "insert", "entire-row"],
  coldelete: ["A1", "delete", "entire-column"],
};
for (const op of [...Object.keys(operations), "rename", "reuse", "special", "control"]) {
  test("Table field ownership through " + op, async (t) => {
    const e = await openEditor(t, fixture, "identity-" + op);
    const blocked = op.startsWith("header"),
      all = op === "all",
      lost = all || op === "drop" || op === "recycle",
      noId = all || op === "coldelete";
    const dx = op === "colinsert" ? 1 : (lost && !all) || (noId && !all) ? -1 : 0,
      dy = op === "rowinsert" ? 1 : 0;
    const shift = (a) => String.fromCharCode(a.charCodeAt(0) + dx) + (+a.slice(1) + dy);
    if (op !== "control")
      await history(
        e,
        async () => {
          if (operations[op]) assert.equal(!!(await structure(e, ...operations[op])), blocked);
          else await e.edit("B1", op === "special" ? "Cost]Tax" : "NewFee");
        },
        blocked,
      );
    const runs = [];
    for (const second of [false, true]) {
      const newValue = second && ["control", "special", "rename"].includes(op);
      if (second) {
        if (newValue) await e.edit("B2", "550");
        else if (op === "reuse" || op === "recycle") await e.edit(op === "reuse" ? "C1" : "B1", "Fee");
        else break;
      }
      const value = lost ? "#REF!" : newValue ? 1050 : 600,
        wrapped = lost ? -1 : value;
      const expected = {
        E6: value,
        E7: wrapped,
        E8: noId ? "#REF!" : 6,
        E9: all ? "#REF!" : 24,
        E10: value,
        E11: lost || noId ? -1 : 200,
        F6: value,
        F7: wrapped,
        F8: wrapped,
        F9: lost ? "#REF!" : newValue ? "check" : "ok",
        G6: value,
        G7: wrapped,
      };
      const values = Object.fromEntries(Object.entries(expected).map(([a, w]) => [shift(a), w]));
      await e.cycle(values, async (cells, { xml, zip }) => {
        verifyValues(cells, values);
        const names = Object.fromEntries(
          [...(await xml("workbook")).querySelectorAll("definedName")].map((n) => [
            n.getAttribute("name"),
            n.textContent,
          ]),
        );
        const binding = lost
          ? "#REF!"
          : op === "special"
            ? "SalesData[[Cost']Tax]]"
            : ["rename", "reuse"].includes(op)
              ? "SalesData[[NewFee]]"
              : "SalesData[Fee]";
        assert.equal(names.FeeRange, binding);
        assert.equal(names.TotalFee, "SUM(" + binding + ")");
        assert.equal(cells[shift("E6")].f, names.TotalFee);
        assert.equal(
          (await xml("worksheets/sheet2")).querySelector('c[r="A1"] f').textContent,
          names.TotalFee,
        );
        if (all) assert.equal(zip.file("xl/tables/table1.xml"), null);
        runs.push(referenceRun(zip, values));
      });
    }
    if (runs.length) await recalculate(runs);
  });
}
const edgeActions = {
  outside: ["B8", "insert", "shift-down"],
  shift: ["B3", "insert", "shift-down"],
  "cut-header": ["A1", "delete", "shift-up", "C1"],
  "whole-header": ["A1", "delete", "entire-row"],
  "remove-first": ["A2", "delete", "shift-up", "C2"],
  "entire-table": ["A1", "delete", "shift-up", "C6"],
};
for (const kind of [...Object.keys(edgeActions), "narrow", "two", "full"]) {
  test("Table boundaries / " + kind, async (t) => {
    const e = await openEditor(t, fixture, "slice-" + kind);
    const blocked = kind === "shift" || kind.endsWith("header"),
      destroyed = kind === "entire-table",
      shrink = !edgeActions[kind] || kind === "remove-first";
    await history(
      e,
      async () => {
        if (edgeActions[kind]) assert.equal(Boolean(await structure(e, ...edgeActions[kind])), blocked);
        else assert.match(await deduplicate(e, { narrow: "A6", two: "B6", full: "C6" }[kind]), /1 個/);
      },
      blocked,
    );
    const sum = shrink ? 435 : 460,
      n = shrink ? 4 : 5;
    const values = destroyed
      ? { E8: "#REF!", E9: "#REF!", E10: -1, E11: 0, E12: "#REF!" }
      : { E8: sum, E9: 80, E10: sum, E11: n, E12: n };
    const runs = [];
    await e.cycle(
      {
        ...values,
        ...(shrink ? { A3: 102, B3: 80, C3: "b", A5: 104, B5: 120, C5: "d" } : {}),
        ...(kind === "outside" ? { B9: 15 } : {}),
      },
      async (cells, { xml, zip }) => {
        verifyValues(cells, values);
        if (!destroyed) await tableBounds(xml, "A1:C" + (n + 1));
        runs.push(referenceRun(zip, values));
      },
    );
    if (runs.length) await recalculate(runs);
  });
}

for (const kind of [
  "jp",
  "cn",
  "ascii",
  "jp2",
  "latin",
  "literal",
  "jpliteral",
  "long",
  "fallback",
  ...["quiet", "pair"].flatMap((a) => ["first", "last", "plain"].map((b) => a + "-" + b)),
]) {
  test("Table names / " + kind, async (t) => {
    const e = await openEditor(t, fixture, "names-" + kind),
      runs = [];
    const pair = kind.includes("-"),
      quiet = kind.startsWith("quiet"),
      literal = kind.endsWith("literal");
    const identity = async (xml) =>
      Promise.all(
        Array.from({ length: pair ? 2 : 1 }, async (_, i) => {
          const root = (await xml("tables/table" + (i + 1))).documentElement;
          return ["ref", "name", "displayName"].map((k) => root.getAttribute(k));
        }),
      ).then((rows) => rows.sort(([a], [b]) => a.localeCompare(b)));
    const original = await identity((await inspect(e.original)).xml);
    for (const second of [false, true]) {
      await e.edit(...(!second ? ["G1", "7"] : pair ? ["B8", "11"] : ["B3", "700"]));
      const v = second && !pair ? 1100 : 600,
        other = second ? 27 : 24;
      const values = {
        E1: v,
        ...(!quiet ? { D1: v + (literal ? 6 : 0) } : {}),
        ...(!pair ? { F1: "review" } : { D2: other, E2: other, F2: "ok" }),
      };
      await e.cycle({ ...values, G1: 7 }, async (cells, { xml, zip }) => {
        verifyValues(cells, values);
        assert.deepEqual(await identity(xml), original);
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
}
for (const name of [
  ...["ordinary", "mixed", "table", "static", "formula-key", "key-control"].map((a) => "dedupe-" + a),
  ...["edited", "valid", "absent", "unique", "style"].map((a) => "livekeys-" + a),
]) {
  test("Deduplicate complete records / " + name, async (t) => {
    const e = await openEditor(t, fixture, name),
      runs = [];
    const style = name === "livekeys-style",
      edited = name === "livekeys-edited",
      unique = name === "livekeys-unique";
    const fixed = name === "dedupe-static",
      key = name === "dedupe-key-control",
      formulaKey = name === "dedupe-formula-key" || (name.startsWith("livekeys") && !style);
    const untouched = unique || style;
    if (edited || unique) await e.edit("B3", "27");
    if (edited) await e.edit("B4", "105");
    await e.tick();
    await history(
      e,
      async () => assert.match(await deduplicate(e, "F6"), untouched ? /見つかりません/ : /1 個/),
      untouched,
    );
    const retained = untouched ? [0, 1, 2, 3, 4] : edited ? [0, 1, 2, 4] : [0, 2, 3, 4];
    for (const second of [false, true]) {
      if (second) await e.edit("B3", "62");
      const values = {},
        formulas = {},
        rows = retained.map((index, i) => {
          const id = [101, 101, 102, 103, 104][index],
            qty = [3, 3, 2, 1, 2][index],
            price = [25, 25, 40, 210, 60][index];
          const b =
            second && i === 1
              ? 62
              : edited && index === 2
                ? 105
                : (edited || unique) && index === 1
                  ? 27
                  : price;
          const amount = (fixed ? price : b) * qty;
          return { id, qty, b, amount, snapshot: price * qty, flag: amount >= 100 ? "review" : "ok" };
        });
      rows.forEach(({ id, qty, b, amount, snapshot, flag }, i) => {
        const n = i + 2;
        Object.assign(values, {
          ["A" + n]: formulaKey ? amount : key ? snapshot : style && i === 0 ? "000101" : id,
          ["B" + n]: b,
          ["C" + n]: qty,
          ["D" + n]: amount,
          ["E" + n]: flag,
          ["F" + n]: snapshot,
        });
        const f = "B" + n + "*C" + n;
        if (formulaKey) formulas["A" + n] = f;
        if (!fixed) {
          formulas["D" + n] = name === "dedupe-mixed" ? "$" + f + "*$C$8" : f;
          formulas["E" + n] = "IF(D" + n + '>=100,"review","ok")';
        }
      });
      const sum = (k) => rows.reduce((v, row) => v + row[k], 0);
      const match = key || formulaKey ? null : rows.find((r) => r.id === 102);
      const total = {
        D8: sum("amount"),
        E8: rows.filter((r) => r.flag === "review").length,
        F8: sum("snapshot"),
        D9: match?.amount ?? 0,
        F9: match?.snapshot ?? 0,
      };
      await e.cycle({ ...values, ...total }, async (cells, { xml, zip }) => {
        verifyValues(cells, total);
        const recalc = { ...total };
        for (const [k, v] of Object.entries(values)) {
          saved(cells, k, style && k === "A2" ? 101 : v, k in formulas);
          if (k in formulas) {
            assert.equal(cells[k].f, formulas[k]);
            recalc[k] = v;
          }
        }
        if (!untouched) for (const c of "ABCDEF") assert.equal(cells[c + 6]?.v, undefined);
        if (name === "dedupe-table") await tableBounds(xml, "A1:F5");
        runs.push({ zip, values: recalc });
      });
    }
    await recalculate(runs);
  });
}

for (const [kind, data] of Object.entries({
  rounded: [10.49, 10.01, 10.28],
  precise: [10.49, 10.01, 10.28],
  literal: [10.49, 10.01, 10.28],
  percent: [0.1049, 0.1001, 0.1028],
  currency: [-12, 35, -90],
  negative: [-12, 35, -90],
  mixed: [30, 10, 20],
  datetime: [45660.9, 45660.1, 45660.5],
  fulltime: [45660.9, 45660.1, 45660.5],
  text: ["X2", "X10", "X1"],
})) {
  test("Sort by live unformatted key / " + kind, async (t) => {
    const e = await openEditor(t, fixture, "sortkey-" + kind),
      runs = [];
    const rows = data.map((price, i) => ({
      vendor: ["West", "South", "East"][i],
      price,
      fixed: kind === "literal" || (kind === "mixed" && i !== 1) ? price : undefined,
    }));
    await history(e, async () => {
      await e.sel("A2");
      await command(e, "home", "sort-filter");
      await e.p.locator('[data-home-sort-filter-action="sort-asc"]').click();
      assert.equal(await message(e), "");
    });
    for (const second of [false, true]) {
      if (second) {
        if (kind === "text") break;
        await e.edit("C2", "60");
        await e.tick();
        rows[0].price = 60;
        await e.sel("A2");
        await command(e, "data", "data-reapply-filter");
        await e.tick();
      }
      const key = (r) => (kind === "text" ? Number(r.price.slice(1)) : (r.fixed ?? r.price));
      rows.sort((a, b) => key(a) - key(b));
      const best = kind === "text" ? 0 : Math.min(...rows.map((r) => r.price));
      const values = {
        E1: rows[0].vendor,
        E2: rows[0].price,
        E3: best,
        E4: rows[0].price === best,
        E5: rows[0].price === best ? "ok" : "wrong",
      };
      const grid = { ...values };
      rows.forEach((r, i) => {
        grid["B" + (i + 2)] = r.vendor;
        grid["C" + (i + 2)] = r.price;
      });
      await e.cycle(grid, (cells, { zip }) => {
        verifyValues(cells, values);
        rows.forEach(({ vendor, price, fixed }, i) => {
          const n = i + 2;
          saved(cells, "B" + n, vendor, false);
          saved(cells, "C" + n, price, false);
          saved(cells, "A" + n, fixed ?? price, fixed == null);
          if (fixed == null) {
            assert.equal(cells["A" + n].f, "C" + n);
            values["A" + n] = price;
          }
        });
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
}

test("Table bounds and names are checked against the original model", async () => {
  const { zip } = await inspect(await fixture("names-jp.xlsx"));
  const path = "xl/tables/table1.xml",
    original = await zip.file(path).async("text");
  const sheet = {
    tables: [
      {
        name: "売上一覧",
        columns: [{ name: "ID" }, { name: "Fee" }],
        range: { top: 1, bottom: 4, left: 1, right: 2 },
      },
    ],
    cells: { "1:1": { raw: "ID" }, "1:2": { raw: "Fee" } },
  };
  const source = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const audit = async (text, owners) => {
    zip.file(path, text);
    const issues = [];
    await verifySheetTables(
      zip,
      sheet,
      0,
      source,
      (a, b) => issues.push(a + " " + b),
      (c) => "AB"[c - 1],
      (s) => doc(s).documentElement,
      undefined,
      owners,
    );
    return issues;
  };
  assert.deepEqual(await audit(original), []);
  assert.deepEqual(await audit(original.replaceAll("売上一覧", "_上一覧")), ["A1 table name"]);
  assert.deepEqual(await audit(original.replace('displayName="売上一覧"', 'displayName="Other"')), [
    "A1 table name",
  ]);
  assert.deepEqual(await audit(original.replace('autoFilter ref="A1:B4"', 'autoFilter ref="A1:B5"')), [
    "A1 table filter bounds",
  ]);
  assert.deepEqual(await audit(original, new Set(["売上一覧"])), ["A1 ambiguous table identity"]);
});
test("A misbound defined name blocks silent export and permits a clean retry", async (t) => {
  const e = await openEditor(t, fixture, "identity-reuse");
  await e.edit("B1", "NewFee");
  await e.display({ E6: 600, F6: 600 });
  await e.p.evaluate(() => {
    const orig = DOMParser.prototype.parseFromString;
    window.resetTableTest = () => {
      DOMParser.prototype.parseFromString = orig;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const result = orig.call(this, text, type);
      const def = result.querySelector('definedName[name="FeeRange"]');
      if (def) def.textContent = "SalesData[Other]";
      return result;
    };
  });
  const before = e.downloads.length;
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, before);
  assert.match(e.prompts.shift(), /FeeRange.*defined name reference edit/);
  await e.p.evaluate(() => window.resetTableTest());
  await e.cycle({ E6: 600, F6: 600 }, (cells) => saved(cells, "F6", 600));
});
test("Bare table and #Data exclude totals, partial dedupe keeps the tail and its neighbours", async (t) => {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  s.addTable({
    name: "Items",
    ref: "A1",
    headerRow: true,
    totalsRow: true,
    columns: [
      { name: "ID", totalsRowLabel: "Total" },
      { name: "Fee", totalsRowFunction: "sum" },
    ],
    rows: [
      [1, 10],
      [1, 12],
      [2, 20],
      [2, 30],
    ],
  });
  const f = ["ROWS(Items)", "ROWS(Items[#Data])", "ROWS(Items[#All])", "SUM(Items[Fee])"];
  f.forEach((formula, i) => {
    s.getCell("D" + (i + 1)).value = { formula };
  });
  s.getCell("F5").value = "Outside";
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "totals");
  await e.display({ D1: 4, D2: 4, D3: 6, D4: 72 });
  await history(e, async () => assert.match(await deduplicate(e, "A4"), /1 個/));
  const values = { D1: 3, D2: 3, D3: 5, D4: 60 },
    runs = [];
  await e.cycle(
    { ...values, A2: 1, A3: 2, B3: 20, A4: 2, B4: 30, A5: "Total", B5: 60, F5: "Outside" },
    async (cells, { xml, zip }) => {
      verifyValues(cells, values);
      assert.equal(cells.D1.f, "ROWS(Items[#Data])");
      const table = (await xml("tables/table1")).documentElement;
      assert.equal(table.getAttribute("ref"), "A1:B5");
      assert.equal(table.querySelector("autoFilter").getAttribute("ref"), "A1:B4");
      runs.push({ zip, values: { ...values, B5: 60 } });
    },
  );
  await recalculate(runs);
});
