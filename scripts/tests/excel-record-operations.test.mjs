import { moveRecords, recordScope } from "../../src/modules/data/record-operations.js";
import { verifyRecordSort } from "../../src/modules/workbook/excel-table-audit.js";
import test from "node:test";
import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import JSZip from "jszip";
import Excel from "exceljs";
import { openEditor, saved, inspect, snapshot, press, doc } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const directory = new URL("./fixtures/excel-e3dfcda/", import.meta.url);
const fixture = (name) => readFile(new URL(name, directory));
const matrix = JSON.parse(await fixture("matrix.json"));
const names = (await readdir(directory)).filter((p) => p.endsWith(".xlsx")).map((p) => p.slice(0, -5));
const series = (tag) => names.filter((n) => n.startsWith(tag + "-")).map((n) => n.slice(tag.length + 1));
test("e3dfcda / 756 checks across nine sorts plus all interactive samples", () => {
  assert.equal(names.length, 90);
  assert.equal(Object.keys(matrix).length, 9);
  for (const manifest of Object.values(matrix)) {
    assert.equal(Object.keys(manifest).length, 42);
    for (const cell of Object.values(manifest)) assert.equal(cell.want.length, 2);
  }
});
async function quick(e, where = "A2", order = "asc", end) {
  await area(e, where, end);
  await command(e, "home", "sort-filter");
  await e.p.locator('[data-home-sort-filter-action="sort-' + order + '"]').click();
  return message(e);
}
async function checkHistory(e, act, blocked = false) {
  const initial = await snapshot(e);
  const msg = await act();
  await e.tick();
  const changed = await snapshot(e);
  if (blocked) {
    assert.deepEqual(changed, initial);
    return msg;
  }
  assert.ok(!msg, msg);
  if (JSON.stringify(initial) !== JSON.stringify(changed)) {
    await press(e, "Control+z");
    assert.deepEqual(await snapshot(e), initial, "undo");
    await press(e, "Control+y");
    assert.deepEqual(await snapshot(e), changed, "redo");
  }
  return msg;
}
function checkFormulas(cells, values) {
  for (const [a, w] of Object.entries(values)) saved(cells, a, w);
}
async function verifySort(xml, ref) {
  const sheet = await xml("worksheets/sheet1");
  const sort = sheet.querySelector("sortState");
  assert.equal(sort?.getAttribute("ref"), ref, "persisted sort body");
}
for (const [name, manifest] of Object.entries(matrix)) {
  test("Record calculation / " + name, async (t) => {
    const e = await openEditor(t, fixture, name),
      runs = [];
    const headerless = name === "matrix-headerless",
      gap = name === "matrix-gap";
    await checkHistory(e, () => quick(e, "A2", name === "matrix-total" ? "desc" : "asc"));
    for (const phase of [0, 1]) {
      if (phase) await e.edit(headerless ? "B2" : "B3", "75");
      const values = Object.fromEntries(Object.entries(manifest).map(([a, m]) => [a, m.want[phase]]));
      const outside =
        name === "matrix-beside"
          ? { D2: 70, D3: 50, D4: 60 }
          : name === "matrix-below"
            ? { A5: 0, B5: 700, C5: "outside" }
            : {};
      await e.cycle({ ...values, ...outside }, async (cells, { zip, xml }) => {
        checkFormulas(cells, values);
        for (const [a, { f }] of Object.entries(manifest))
          assert.equal(cells[a].f, f.replace("(Orders)", "(Orders[#Data])"), a);
        for (const [a, val] of Object.entries(outside)) saved(cells, a, val, false);
        await verifySort(xml, headerless ? "A1:C3" : gap ? "A2:C5" : "A2:C4");
        if (name === "matrix-total") {
          assert.equal(cells.A5.v, "Total");
          saved(cells, "B5", values.G8);
        }
        if (!headerless) {
          runs.push({ zip, values });
          return;
        }
        // Calc 26.8 assumes a header in structured references even for headerRowCount=0.
        // Recalculate the actual file (all regular references), then a second
        // cache-free copy using equivalent coordinates for all 42 formulas.
        const table = (await xml("tables/table1")).documentElement;
        assert.equal(table.getAttribute("headerRowCount"), "0");
        assert.equal(table.getAttribute("ref"), "A1:C3");
        const regular = Object.fromEntries(
          Object.entries(values).filter(([a]) => !manifest[a].f.includes("Orders")),
        );
        runs.push({ zip, values: regular });
        const coord = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }));
        const path = "xl/worksheets/sheet1.xml";
        const data = (await coord.file(path).async("text")).replace(
          /Orders\[(ID|Cost|Shop|#Data|#All)\]/g,
          (_, key) => ({ ID: "A1:A3", Cost: "B1:B3", Shop: "C1:C3" })[key] || "A1:C3",
        );
        coord.file(path, data);
        runs.push({ zip: coord, values });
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

const rows = (col, start, values) => Object.fromEntries(values.map((v, i) => [col + (start + i), v]));
function savedValues(cells, values) {
  for (const [a, v] of Object.entries(values)) {
    if (v === null) assert.equal(cells[a]?.v, undefined, a);
    else saved(cells, a, v, false);
  }
}
async function hiddenRows(xml, expected) {
  const sheet = await xml("worksheets/sheet1");
  assert.deepEqual(
    [...sheet.querySelectorAll('row[hidden="1"]')].map((r) => Number(r.getAttribute("r"))),
    expected,
  );
}
for (const k of series("region"))
  test("Owner and boundaries / " + k, async (t) => {
    const e = await openEditor(t, fixture, "region-" + k);
    const desc = k === "totalDesc",
      first = k === "headerless" ? 1 : 2,
      total = k.startsWith("total"),
      text = k === "text";
    await checkHistory(e, () => quick(e, "A2", desc ? "desc" : "asc"));
    const ids = desc ? [3, 2, 1] : k === "mixedTypes" ? [2, 3, 1] : [1, 2, 3];
    const prices = ids.map((n) => (text ? "P" + n * 10 : n * 10));
    const shops = ids.map((n) => "yzx"[n - 1]);
    const key = ids.map((n) =>
      text
        ? "K" + n
        : k === "textNumber" || (k === "mixedTypes" && n === 1)
          ? String(n)
          : n === 3 && ["formulaText", "valuesText"].includes(k)
            ? "-1"
            : n,
    );
    const outside =
      {
        below: { A5: 0, B5: 700, C5: "outside" },
        adjacent: { D2: 70, D3: 50, D4: 60 },
        side: { D2: 70, D3: 50, D4: 60 },
        spacer: { E2: 70, E3: 50, E4: 60 },
        otherTable: { D2: 9, D3: 7, D4: 8, E2: 400, E3: 300, E4: 500 },
        otherBelow: { A5: "ID", A6: 9, A7: 7, A8: 8, B6: 400, B7: 300, B8: 500 },
      }[k] || {};
    const again = [
      "adjacent",
      "otherTable",
      "otherBelow",
      "below",
      "normal",
      "totalDesc",
      "headerless",
    ].includes(k);
    for (let phase = 0; phase <= (again ? 1 : 0); phase++) {
      if (phase) {
        await e.edit("B3", "75");
        prices[3 - first] = 75;
      }
      const sum = text ? 0 : prices.reduce((s, n) => s + n, 0);
      const values = { F8: sum, F9: k === "blank" ? 4 : 3, F10: shops[0], F11: prices[0] };
      if (k.startsWith("other")) Object.assign(values, { G8: 1200, G9: 400 });
      if (["adjacent", "side"].includes(k)) Object.assign(values, { G8: 70, G9: "ok" });
      if (total) values.B5 = sum;
      const data = {
        ...outside,
        ...rows("A", first, key),
        ...rows("B", first, prices),
        ...rows("C", first, shops),
      };
      if (total) data.A5 = "TOTAL";
      await e.cycle({ ...data, ...values }, async (cells, { xml }) => {
        if (k === "formulaText") {
          saved(cells, "A4", "-1");
          delete data.A4;
        }
        savedValues(cells, data);
        checkFormulas(cells, values);
        if (k === "blank") savedValues(cells, { A5: null, B5: null, C5: null });
        await verifySort(xml, "A" + first + ":C" + (first + values.F9 - 1));
      });
    }
  });

for (const k of series("guard"))
  test("Record preflight and reapply / " + k, async (t) => {
    const e = await openEditor(t, fixture, "guard-" + k);
    const spill = k.startsWith("spill"),
      blocked = spill || ["protect", "mixedLock", "lockDedupe", "noSort"].includes(k);
    const headless = k.startsWith("headless"),
      hidden = k === "hidden",
      gap = /gap/i.test(k);
    const msg = await checkHistory(
      e,
      async () => {
        if (k === "lockDedupe") {
          await area(e, "A1", "C5");
          await e.p.locator('[data-ribbon-tab="data"]').click();
          assert.ok(await e.p.locator('[data-ribbon-command="data-remove-duplicates"]').isDisabled());
          return "";
        }
        if (k === "spillDedup") {
          await area(e, "A1", "C5");
          await command(e, "data", "data-remove-duplicates");
          await e.p.locator('[data-data-field="header"]').check();
          await e.p.locator('[data-data-dialog-action="ok"]').click();
          return message(e);
        }
        return quick(
          e,
          k === "underGap" ? "A5" : k === "gapWhole" ? "A1" : "A2",
          "asc",
          k === "gapWhole" ? "C6" : undefined,
        );
      },
      blocked,
    );
    if (spill) assert.match(msg, /配列/);
    if (["protect", "mixedLock"].includes(k)) assert.match(msg, /保護/);
    const first = headless ? 1 : 2;
    const ids = blocked
      ? [4, ["spillDedup", "lockDedupe"].includes(k) ? 4 : 3, 1, 2]
      : hidden
        ? [1, 3, 2, 4]
        : [1, 2, 3, 4];
    const costs = spill && !["spillKey", "spillSide"].includes(k) ? [5, 10, 15, 20] : ids.map((n) => 10 * n);
    const data = rows("B", first, costs);
    if (k !== "date") Object.assign(data, rows("A", first, k === "spillKey" ? [5, 10, 15, 20] : ids));
    if (k.startsWith("adjacent")) Object.assign(data, rows("D", 2, [700, 500, 400, 600]));
    if (k === "otherTable") Object.assign(data, rows("D", 2, [8, 9, 1, 5]));
    const sum = costs.slice(headless ? 1 : 0).reduce((a, b) => a + b, 0);
    const values = { F9: sum, F10: data.B2, F11: data.B3, G9: sum - (hidden ? 30 : 0) };
    if (!spill)
      Object.assign(values, { F8: costs[0], G8: k === "headlessNumbers" ? 3 : blocked ? "W" : "Y" });
    if (hidden) {
      delete data.A3;
      delete data.B3;
    }
    await e.cycle({ ...data, ...values }, async (cells, { xml, zip }) => {
      checkFormulas(cells, values);
      await hiddenRows(xml, hidden ? [3] : []);
      if (hidden) savedValues(cells, { A3: 3, B3: 30 });
      if (k === "date")
        for (const [i, serial] of [46001.4, 46001.5, 46001.6, 46001.7].entries())
          saved(cells, "A" + (i + 2), serial, false);
      if (gap) savedValues(cells, { A6: null, B6: null, C6: null });
      if (!blocked) await verifySort(xml, "A" + first + ":C" + (first + (gap ? 4 : 3)));
      if (k === "mixedLock") {
        const book = new Excel.Workbook();
        await book.xlsx.load(await zip.generateAsync({ type: "nodebuffer" }));
        assert.equal(book.worksheets[0].getCell("C4").protection?.locked ?? true, true);
        assert.equal(book.worksheets[0].getCell("C2").protection.locked, false);
      }
    });
    if (k === "adjacentReapply" || k === "postappend") {
      const side = k === "adjacentReapply";
      if (side) await e.edit("A2", "9");
      else for (const [a, v] of Object.entries({ A6: "0", B6: "500", C6: "Other" })) await e.edit(a, v);
      await e.sel("A2");
      await command(e, "data", "data-reapply-filter");
      assert.equal(await message(e), "");
      const after = side
        ? { ...rows("A", 2, [2, 3, 4, 9]), ...rows("D", 2, [700, 500, 400, 600]), F8: 20, G11: 700 }
        : { A2: 0, A5: 3, A6: 4, B2: 500, C2: "Other", F8: 500, F9: 600 };
      await e.cycle(after, async (cells, { xml }) => {
        await verifySort(xml, side ? "A2:C5" : "A2:C6");
        saved(cells, "F8", after.F8);
      });
    }
  });

for (const k of series("array"))
  test("Spill ownership / " + k, async (t) => {
    const e = await openEditor(t, fixture, "array-" + k);
    const blocked = !["outside", "scalar", "values"].includes(k),
      dedup = k.startsWith("dedup");
    const values = {
      F9: 50,
      F10: 50,
      F11: 4,
      F12: "ok",
      G9: k === "key" ? 10 : dedup ? 11 : 10,
      G10: 4,
      G11: k === "outside" ? 50 : 0,
    };
    const col = k === "key" ? "A" : k === "outside" ? "E" : "B";
    const runs = [];
    for (let phase = 0; phase < 2; phase++) {
      if (phase) {
        const msg = await checkHistory(
          e,
          () => (dedup ? deduplicate(e, "C5", k === "dedupTail" ? "A2" : "A1", k !== "dedupTail") : quick(e)),
          blocked,
        );
        if (blocked) assert.match(msg, /配列/);
      }
      const ids =
        phase && !blocked
          ? [1, 2, 3, 4]
          : dedup
            ? [4, 4, 1, 2]
            : [4, 3, k === "key" ? 2 : 1, k === "key" ? 1 : 2];
      const quantities = phase && !blocked ? [15, 20, 10, 5] : [5, 10, 15, 20];
      await e.cycle(
        { ...values, ...rows("A", 2, ids), ...rows("B", 2, quantities) },
        async (cells, { zip }) => {
          checkFormulas(cells, values);
          if (!["scalar", "values"].includes(k)) {
            assert.equal(cells[col + "2"].ref, col + "2:" + col + "5");
            assert.match(cells[col + "2"].f, /SEQUENCE/);
          }
          if (phase) runs.push({ zip, values });
        },
      );
    }
    await recalculate(runs);
  });

for (const k of series("move"))
  test("Preserve record metadata / " + k, async (t) => {
    const e = await openEditor(t, fixture, "move-" + k);
    const dedup = k.startsWith("dedup"),
      blocked = ["lock", "deny", "half"].includes(k),
      hidden = k.endsWith("hidden");
    const distinct = k === "dedup-id" || k === "dedup-none";
    await checkHistory(
      e,
      async () => {
        if (!dedup) return quick(e);
        const msg = await deduplicate(e, k === "dedup-narrow" ? "A5" : "C5");
        assert.match(msg, distinct ? /見つかりません/ : /1 個/);
        return "";
      },
      blocked || distinct,
    );
    const costs = blocked
      ? [300, 100, 200]
      : distinct
        ? [100, 100, 200, 300]
        : k === "sort-hidden"
          ? [200, 100, 300]
          : [100, 200, 300];
    const ids = costs.map((n) => n / 100),
      labels = ids.map((n) => "XYZ"[n - 1]);
    if (distinct) ids[1] = k === "dedup-none" ? 4 : "001";
    if (k === "dedup-blank") ids[0] = null;
    const data = { ...rows("A", 2, ids), ...rows("B", 2, costs), ...rows("C", 2, labels) };
    const visible = Object.fromEntries(
      Object.entries(data).filter(([a, v]) => v != null && (!hidden || !a.endsWith("3"))),
    );
    const values = { E7: distinct ? 700 : 600, E8: costs[0], E9: costs[1], E10: labels[1] };
    if (hidden) Object.assign(values, { E11: 600 - costs[1], F11: 40 });
    const runs = [];
    await e.cycle({ ...values, ...visible }, async (cells, { xml, zip }) => {
      checkFormulas(cells, values);
      savedValues(cells, data);
      if (dedup && !distinct) savedValues(cells, { A5: null, B5: null, C5: null });
      await hiddenRows(xml, hidden ? [3] : []);
      if (/note|link|rule/.test(k)) {
        const book = new Excel.Workbook();
        await book.xlsx.load(await zip.generateAsync({ type: "nodebuffer" }));
        for (const [i, label] of labels.entries()) {
          const c = book.worksheets[0].getCell("C" + (i + 2));
          if (k.endsWith("note"))
            assert.equal(
              typeof c.note === "string" ? c.note : c.note?.texts?.map((x) => x.text).join(""),
              "Note-" + label,
            );
          if (k.endsWith("link")) assert.equal(c.hyperlink, "https://example.org/" + label);
          if (k.endsWith("rule")) assert.deepEqual(c.dataValidation.formulae, ['"' + label + ',Other"']);
        }
      }
      if (hidden) runs.push({ zip, values });
    });
    if (runs.length) await recalculate(runs);
  });

for (const k of series("fields"))
  test("Field operations / " + k, async (t) => {
    const e = await openEditor(t, fixture, "fields-" + k);
    const labels = {
      quoted: "NewFee",
      duplicate: "Other",
      space: "Net Fee",
      withhash: "#Data",
      at: "@Value",
      bracket: "New]Fee",
      dot: "Cost.Total",
    };
    const fill = ["fill", "copy", "fillAbsolute", "formula"].includes(k),
      rename = ["withhash", "at", "bracket", "dot", "space"].includes(k);
    await checkHistory(e, async () => {
      if (k === "copy") await e.paste("D1", "E1", "ordinary", undefined, "D4");
      else if (fill) {
        await area(e, "D1", "E4");
        await press(e, "Control+R");
      } else if (k === "swap" || k === "multi") await e.paste("D12", "B1", "ordinary", undefined, "E12");
      else if (k === "drop") return structure(e, "B1", "delete", "entire-column");
      else await e.edit("B1", labels[k]);
      return message(e);
    });
    if (k === "drop") {
      await e.cycle({ B1: "Other", A7: "#REF!", D6: "#REF!", A8: 24 }, async (cells) =>
        checkFormulas(cells, { A7: "#REF!", D6: "#REF!", A8: 24 }),
      );
      return;
    }
    for (const phase of [0, 1]) {
      if (phase) {
        if (rename) await e.edit("B1", "Amount");
        else await e.edit("C3", "11");
      }
      const other = phase && !rename ? 27 : 24;
      const values = {
        A7: 600,
        A8: other,
        A9: 606 + other,
        A10: 600 + other,
        E6: 600,
        E7: other,
        E8: 600,
        E9: "high",
      };
      if (fill)
        Object.assign(values, {
          E1: k === "copy" || k === "fillAbsolute" ? 600 : other,
          E2: k === "copy" ? 600 : other,
          E3: 600,
          E4: other,
        });
      if (k === "quoted") Object.assign(values, { D7: "SalesData[Fee]", D8: 600 });
      const expected = {
        ...values,
        B1: phase && rename ? "Amount" : (labels[k] ?? { swap: "Other", multi: "NewFee" }[k] ?? "Fee"),
        C1: { swap: "Fee", multi: "NewOther" }[k] ?? "Other",
      };
      if (k === "swap" || k === "duplicate") {
        // A separate P1 issue. Retain the loss guard for conflicting header
        // names; acknowledging the warning must not change the amounts.
        await e.display(expected);
        const bytes = await e.save();
        assert.match(e.prompts.shift() || "", /B1 \/ table header/);
        checkFormulas((await inspect(bytes)).cells, values);
        await e.open(k + phase + ".xlsx", bytes);
        await e.tick();
        await e.display(expected);
      } else
        await e.cycle(expected, async (cells) => {
          checkFormulas(cells, values);
          if (k === "quoted") assert.equal(cells.D7.f, '"SalesData[Fee]"');
        });
    }
  });

test("A move cannot change an unrelated cell, a record type, an axis or a table boundary", () => {
  const range = { top: 1, left: 1, bottom: 3, right: 1 };
  const before = {
    tables: [{ name: "Data", range }],
    rows: [{}, {}, {}],
    columns: [{}, {}],
    cells: { "1:1": { raw: "Key" }, "2:1": { raw: 3 }, "3:1": { raw: "2" }, "3:2": { raw: 55 } },
  };
  const shift = (f) => f;
  const apply = (tamper, slots = [3, 2]) => {
    const sheet = structuredClone(before);
    const scope = recordScope(sheet, { ...range, top: 2, bottom: 2 });
    const write = (s, row, col, source) => (s.cells[row + ":" + col] = { ...source, row, col });
    moveRecords(sheet, before, scope, slots, write, shift, () => tamper?.(sheet));
    return sheet;
  };
  assert.equal(apply().cells["2:1"].raw, "2");
  for (const tamper of [
    (s) => (s.cells["2:1"].raw = 2),
    (s) => (s.cells["3:2"].raw = 4),
    (s) => (s.rows[2].hidden = true),
    (s) => (s.columns[0].width = 70),
    (s) => (s.tables[0].range.bottom = 4),
    (s) => (s.cells["3:1"].formula = "=A3"),
    (s) => (s.cells["2:1"].protection = { locked: true }),
  ]) {
    assert.throws(() => apply(tamper), /移動計画/);
  }
  for (const slots of [[2, 2], [1, 2], [2]]) assert.throws(() => apply(null, slots), /移動計画/);
  assert.ok(recordScope(before, { ...range, right: 2 }).error);
  assert.ok(recordScope(before, range, false, { columns: true }).error);
});
test("Saved sort keys, direction, orientation and body are checked independently", () => {
  const sheet = {
    sortState: {
      range: { top: 1, left: 1, bottom: 4, right: 3 },
      hasHeader: true,
      keys: [{ col: 2, direction: "desc" }],
    },
  };
  const good = '<sortState ref="A2:C4"><sortCondition ref="B2:B4" descending="1"/></sortState>';
  const audit = (source) => {
    const issues = [];
    verifyRecordSort(
      sheet,
      source,
      (_, issue) => issues.push(issue),
      (col) => String.fromCharCode(64 + col),
      (s) => doc(s).documentElement,
    );
    return issues;
  };
  assert.deepEqual(audit(good), []);
  for (const bad of [
    "",
    good.replace("C4", "D4"),
    good.replace("A2", "A1"),
    good.replace("<sortState ", '<sortState columnSort="1" '),
  ])
    assert.deepEqual(audit(bad), ["sort bounds"]);
  for (const bad of [good.replace("B2", "A2"), good.replace('="1"', '="0"')])
    assert.deepEqual(audit(bad), ["sort keys"]);
});
test("Custom table sort fixes the header and rejects a crossing selection", async (t) => {
  const e = await openEditor(t, fixture, "region-otherTable");
  const msg = await checkHistory(e, () => quick(e, "A1", "asc", "D4"), true);
  assert.match(msg, /テーブル/);
  await area(e, "B2", "C3");
  await command(e, "data", "data-sort-dialog");
  const header = e.p.locator('[data-data-field="header"]');
  assert.ok(await header.isChecked());
  assert.ok(await header.isDisabled());
  assert.ok(await e.p.locator('[data-data-field="sortOrientation"][value="columns"]').isDisabled());
  await e.p.selectOption('[data-data-sort-key="0"]', "1");
  await e.p.selectOption('[data-data-sort-order="0"]', "asc");
  await e.p.locator('[data-data-dialog-action="ok"]').click();
  assert.equal(await message(e), "");
  await e.cycle({ A2: 1, A3: 2, A4: 3, D2: 9, F8: 60, G8: 1200 }, async (cells, { xml }) => {
    await verifySort(xml, "A2:C4");
    savedValues(cells, { D2: 9, D3: 7, D4: 8 });
  });
});

test("New sheets with no table collection and their normalized history snapshots are equivalent", () => {
  const sheet = { rows: [{}, {}], columns: [{}], cells: { "1:1": { raw: 9 }, "2:1": { raw: 4 } } };
  const before = { ...structuredClone(sheet), tables: [] };
  const scope = recordScope(sheet, { top: 1, bottom: 2, left: 1, right: 1 }, false);
  moveRecords(sheet, before, scope, [2, 1], (s, row, col, source) => {
    s.cells[row + ":" + col] = { ...source, row, col };
  });
  assert.deepEqual([sheet.cells["1:1"].raw, sheet.cells["2:1"].raw], [4, 9]);
});
