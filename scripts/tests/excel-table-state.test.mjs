import test from "node:test";
import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import { openEditor, inspect, saved, press, snapshot, doc } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import {
  verifySheetTables,
  tableBlankCheck,
  verifyTableRules,
} from "../../src/modules/workbook/excel-table-audit.js";
import { deleteTableRows } from "../../src/modules/workbook/table-state.js";
import { planTableMove, rebindMovedTables } from "../../src/modules/editing/table-move.js";

const base = new URL("./fixtures/excel-e3479dd/", import.meta.url);
const fixture = (name) => readFile(new URL(name, base));
const files = (await readdir(base)).filter((n) => n.endsWith(".xlsx"));
const matrix = JSON.parse(await fixture("matrix.json"));
const registered = new Set();
const series = (tag) => files.filter((n) => n.startsWith(tag + "-")).map((n) => n.slice(tag.length + 1, -5));
function scenario(name, body) {
  assert.ok(!registered.has(name + ".xlsx"));
  registered.add(name + ".xlsx");
  test("e3479dd / " + name, async (t) => body(await openEditor(t, fixture, name)));
}
async function message(e) {
  await e.tick();
  if (!(await e.p.locator("#messageBox").isVisible())) return "";
  const msg = await e.p.locator("#messageBoxText").innerText();
  await e.p.locator("#messageBox [data-message-box-close]").first().click();
  await e.tick();
  return msg;
}
async function history(e, prior) {
  const result = await snapshot(e);
  assert.notDeepEqual(result, prior);
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), prior, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), result, "redo");
}
async function deleteRow(e, a) {
  await e.sel(a);
  await e.p.locator('[data-ribbon-tab="home"]').click();
  await e.p.locator('[data-ribbon-command="delete-cells"]').click();
  const d = e.p.locator("#cellStructureDialog");
  await d.locator('input[value="entire-row"]').check();
  await d.locator('[data-cell-structure-action="ok"]').click();
  const msg = await message(e);
  if (await d.isVisible()) await d.locator('[data-cell-structure-action="cancel"]').click();
  return msg;
}
function checkCells(cells, values) {
  for (const [a, w] of Object.entries(values)) saved(cells, a, w);
}
async function totalOperation(e, type, op) {
  const a = type === "label" ? "A5" : "B5";
  if (op === "clear") {
    await e.sel(a);
    await press(e, "Delete");
  } else if (op === "paste") await e.paste("E2", a, "ordinary");
  else if (!["keep", "untouched"].includes(op))
    await e.edit(
      a,
      { edit: type === "label" ? "Subtotal" : "777", zero: "0", text: "pending", replace: "=SUM(B2:B4)+9" }[
        op
      ],
    );
  assert.equal(await message(e), "");
}
function totalValue(type, op, phase) {
  const n = phase ? 130 : 60;
  if (op === "replace") return n + 9;
  if (op === "clear") return null;
  if (op === "zero") return 0;
  if (op === "paste") return 777;
  if (op === "edit") return type === "label" ? "Subtotal" : 777;
  if (op === "text") return "pending";
  if (type === "label") return "Total";
  if (type === "native") return n;
  if (type === "custom") return n + 5;
  return 65;
}
async function checkTotal(cells, xml, type, op, phase) {
  const a = type === "label" ? "A5" : "B5";
  const value = totalValue(type, op, phase),
    table = await xml("tables/table1");
  const field = table.querySelector('tableColumn[name="' + (a === "A5" ? "ID" : "Fee") + '"]');
  const original = ["keep", "untouched"].includes(op);
  const native = original && type === "native";
  const custom = op === "replace" ? "SUM(B2:B4)+9" : original && type === "custom" ? "SUM(B2:B4)+5" : null;
  assert.equal(field.getAttribute("totalsRowLabel") || "", typeof value === "string" ? value : "");
  assert.equal(
    field.getAttribute("totalsRowFunction") || "none",
    custom ? "custom" : native ? "sum" : "none",
  );
  assert.equal(field.querySelector("totalsRowFormula")?.textContent, custom ?? undefined);
  assert.equal(cells[a]?.f, native ? "SUBTOTAL(109,Orders[Fee])" : (custom ?? undefined));
  if (value === null) assert.equal(cells[a]?.v, undefined);
  else saved(cells, a, value, !!custom || native);
}

// 3 kinds of totals x 7 operations x 2 saves x 24 independent expected
// results. Neither the CWS cache nor the secondary engine supplies the oracle.
for (const [key, expected] of Object.entries(matrix.cases))
  scenario("matrix-" + key, async (e) => {
    const [type, op] = key.split("-");
    await totalOperation(e, type, op);
    const runs = [];
    for (const phase of [0, 1]) {
      if (phase) await e.edit("B3", "90");
      const values = Object.fromEntries(Object.entries(expected).map(([a, pair]) => [a, pair[phase]]));
      await e.cycle(values, async (cells, { xml, zip }) => {
        checkCells(cells, values);
        for (const [a, f] of Object.entries(matrix.formulas)) assert.equal(cells[a].f, f, a);
        await checkTotal(cells, xml, type, op, phase);
        runs.push({ zip, values });
      });
    }
    await recalculate(runs);
  });
for (const key of series("totals"))
  scenario("totals-" + key, async (e) => {
    const [type, op] = key.split("-"),
      before = await snapshot(e);
    await totalOperation(e, type, op);
    if (op !== "untouched") await history(e, before);
    for (const phase of ["edit", "clear", "replace"].includes(op) ? [0, 1] : [0]) {
      if (phase) await e.edit("B3", "90");
      const v = totalValue(type, op, phase),
        total = type === "label" ? 0 : (v ?? 0);
      const values = {
        F8: phase ? 130 : 60,
        F9: total,
        F10: total,
        F11: total > 100 ? "review" : "ok",
        F12: v === null,
      };
      await e.cycle(values, async (cells, { xml }) => {
        checkCells(cells, values);
        await checkTotal(cells, xml, type, op, phase);
      });
    }
  });
for (const key of series("edge"))
  scenario("edge-" + key, async (e) => {
    const [type, str] = key.split("-"),
      row = Number(str),
      prior = await snapshot(e);
    const total = type === "total",
      calc = ["relative", "structured"].includes(type);
    const msg = await deleteRow(e, "A" + row);
    if (row === 4) {
      assert.match(msg, /見出し/);
      assert.deepEqual(await snapshot(e), prior);
    } else {
      assert.equal(msg, "");
      await history(e, prior);
    }
    const amount = [10, 20, total ? 37 : 30].filter((_, i) => i + 5 !== row).reduce((a, b) => a + b, 0);
    const size = row >= 5 && row <= 7 ? 2 : 3;
    const runs = [];
    for (const phase of calc && row >= 5 ? [0, 1] : [0]) {
      const next = size + 5;
      if (phase) await e.edit("B" + next, "40");
      const values = {
        F1: amount + 40 * phase,
        F2: amount * 2 + 80 * phase,
        F3: size + phase,
        // Only B is entered on append. ROWS grows but COUNT(ID) does not.
        G1: size,
        G2: amount,
        G3: 2 * amount,
      };
      if (phase) values["C" + next] = 80;
      await e.cycle(values, async (cells, { xml, zip }) => {
        checkCells(cells, values);
        const tab = (await xml("tables/table1")).documentElement;
        const end = 4 + size + phase,
          hasTotal = total && row !== 8;
        assert.equal(tab.getAttribute("ref"), "A4:C" + (end + Number(hasTotal)));
        assert.equal(tab.getAttribute("totalsRowCount") === "1", hasTotal);
        assert.equal(tab.querySelector("autoFilter").getAttribute("ref"), "A4:C" + end);
        if (total && row === 8) {
          saved(cells, "B7", 37, false);
          assert.equal(tab.querySelector('[totalsRowFunction="sum"]'), null);
        }
        if (calc) {
          assert.equal(
            tab.querySelector("calculatedColumnFormula").textContent,
            type === "relative" ? "B5*2" : "Orders[[#This Row],[Fee]]*2",
          );
          if (phase && type === "relative") assert.equal(cells["C" + next].f, "B" + next + "*2");
        }
        if (type === "relative" || (total && row === 8)) runs.push({ zip, values });
      });
    }
    if (runs.length) await recalculate(runs);
  });

async function ordinaryPaste(e, a, b, target, cut = false) {
  await e.sel(a);
  if (b) await e.p.locator('.sheet-cell[data-address="' + b + '"]').click({ modifiers: ["Shift"] });
  await press(e, cut ? "Control+x" : "Control+c");
  if (await e.p.locator('.sheet-cell[data-address="' + target + '"]').count()) await e.sel(target);
  else await e.jump(target);
  await press(e, "Control+v");
  await e.p.waitForFunction(
    () =>
      document.querySelector("#messageBox")?.getBoundingClientRect().height > 0 ||
      /貼り付けました|貼り付け完了/.test(document.querySelector("#statusText")?.textContent),
  );
  return message(e);
}
for (const key of series("move"))
  scenario("move-" + key, async (e) => {
    const [op, kind] = key.split("-"),
      cut = op === "cut",
      prior = await snapshot(e);
    const start = { part: "A2", row: "A2" }[kind] || "A1",
      end = { whole: "D5", header: "C1", row: "C2", withTotal: "C5" }[kind] || "C4";
    const target = { overlap: "B2", below: "A5" }[kind] || "D6";
    const blocked = cut && ["header", "toTable"].includes(kind);
    const msg = await ordinaryPaste(e, start, end, target, cut);
    if (blocked) {
      assert.match(msg, /テーブル/);
      await press(e, "Escape");
      assert.deepEqual(await snapshot(e), prior);
    } else {
      assert.equal(msg, "");
      await history(e, prior);
    }
    const full = cut && !blocked && !["row", "part"].includes(kind);
    const ref = full
      ? { overlap: "B2:D5", below: "A5:C8", withTotal: "D6:F10" }[kind] || "D6:F9"
      : !cut && kind === "overlap"
        ? "A1:D5"
        : !cut && kind === "below"
          ? "A1:C8"
          : kind === "withTotal"
            ? "A1:C5"
            : "A1:C4";
    const values = { F1: 60, F2: 120, F3: 3, G1: 3, G2: 60, G3: 120, G4: 10 };
    if (cut && kind === "part") Object.assign(values, { F1: 0, F2: 0, G1: 0 });
    if (cut && kind === "row") Object.assign(values, { F1: 50, F2: 100, G1: 2, G2: 50, G3: 100 });
    if (!cut && kind === "overlap") Object.assign(values, { F1: 6, F2: 60, F3: 4, G2: 3, G3: 30, G4: "ID" });
    if (!cut && kind === "below") Object.assign(values, { F1: 120, F2: 240, F3: 7, G1: 6 });
    if (full && kind === "withTotal") values.E10 = 60;
    await e.cycle(values, async (cells, { xml, zip }) => {
      checkCells(cells, values);
      const table = (await xml("tables/table1")).documentElement;
      assert.equal(table.getAttribute("name"), "Orders");
      assert.equal(table.getAttribute("ref"), ref);
      assert.equal(zip.file(/^xl\/tables\/table\d+\.xml$/).length, kind === "toTable" ? 2 : 1);
      const b2 = full
        ? { overlap: "C3", below: "B6" }[kind] || "E7"
        : cut && ["part", "row"].includes(kind)
          ? "E6"
          : "B2";
      assert.equal(cells.G4.f, b2);
      if (full) {
        assert.equal(cells.A1?.v, undefined);
        assert.equal(cells.B1?.v, undefined);
        assert.equal(cells.G2.f, "SUM(" + b2 + ":" + b2[0] + (+b2[1] + 2) + ")");
        saved(cells, target, "ID", false);
        assert.equal(
          table.querySelector("autoFilter").getAttribute("ref"),
          kind === "withTotal" ? "D6:F9" : ref,
        );
        await recalculate([{ zip, values }]);
      } else if (!blocked && target === "D6") saved(cells, target, start === "A1" ? "ID" : 1, false);
      if (blocked && kind === "toTable") {
        saved(cells, "D6", "A", false);
        saved(cells, "E7", 2, false);
      }
    });
  });
function ruleAt(sheet, a, low, high) {
  const rule = [...sheet.querySelectorAll("dataValidation")].find((r) =>
    r.getAttribute("sqref")?.split(/\s+/).includes(a),
  );
  assert.ok(rule, a + " retains distinct validation");
  assert.equal(rule.getAttribute("type"), "whole");
  assert.equal(rule.getAttribute("showErrorMessage"), "1");
  assert.equal(rule.querySelector("formula1").textContent, String(low));
  assert.equal(rule.querySelector("formula2").textContent, String(high));
}
for (const key of series("growth"))
  scenario("growth-" + key, async (e) => {
    const [direction, k] = key.split("-"),
      down = direction === "down",
      a = down ? "C5" : "D4",
      target = down ? "B5" : "D2";
    const prior = await snapshot(e),
      extend = k !== "control";
    if (k === "paste") assert.equal(await ordinaryPaste(e, "G12", null, target), "");
    else if (extend) await e.edit(target, "40");
    assert.equal(await message(e), "");
    if (extend) await history(e, prior);
    const value = ["zero", "empty"].includes(k) ? 0 : 50;
    const values = {
      F1: extend && down ? 100 : 60,
      F2: 0.6 + (extend && down ? value : 0),
      F3: extend && down ? 4 : 3,
      G4: value,
    };
    const display = { ...values };
    if (k !== "empty") display[a] = k === "money" ? "$50.00" : k === "zero" ? "0.0" : "50.0";
    await e.cycle(display, async (cells, { xml }) => {
      checkCells(cells, values);
      if (k === "empty") assert.equal(cells[a]?.v, undefined);
      else saved(cells, a, value, k === "formula");
      ruleAt(await xml("worksheets/sheet1"), a, 1, 99);
      assert.equal(
        (await xml("tables/table1")).documentElement.getAttribute("ref"),
        extend ? (down ? "A1:C5" : "A1:D4") : "A1:C4",
      );
      const styles = await xml("styles");
      const id = styles.querySelector("cellXfs").children[+cells[a].style].getAttribute("numFmtId");
      assert.equal(
        styles.querySelector('numFmt[numFmtId="' + id + '"]')?.getAttribute("formatCode"),
        k === "money" ? "$#,##0.00" : "0.0",
      );
    });
  });
for (const key of series("checkrule"))
  scenario("checkrule-" + key, async (e) => {
    const [mode, s] = key.split("-"),
      n = Number(s),
      extend = mode !== "keep";
    if (extend) await e.edit("B5", "40");
    for (const phase of [0, 1]) {
      if (phase) {
        await e.edit("C5", s);
        const msg = await message(e);
        if (n > 99) {
          assert.match(msg, /Allowed 1 to 99/);
          await press(e, "Escape");
        } else assert.equal(msg, "");
      }
      const value = phase && n <= 99 ? n : 50;
      // An accepted direct C5 write also expands the table in the control.
      const expected = { F1: 360 + (extend || (phase && n <= 99) ? value : 0), F2: 2 * value };
      await e.cycle({ ...expected, C5: value }, async (cells, { xml }) => {
        checkCells(cells, expected);
        saved(cells, "C5", value, false);
        ruleAt(await xml("worksheets/sheet1"), "C5", 1, 99);
      });
    }
  });
for (const name of [
  ...series("writer").map((k) => "writer-" + k),
  ...series("isolate").map((k) => "isolate-" + k),
])
  scenario(name, async (e) => {
    let values;
    if (name === "writer-edit") await e.edit("B5", "777");
    if (name === "writer-delete") assert.equal(await deleteRow(e, "A5"), "");
    if (name === "writer-extend") await e.edit("B5", "40");
    if (name === "writer-move") assert.equal(await ordinaryPaste(e, "A1", "C4", "D6", true), "");
    const writer = name.startsWith("writer");
    if (writer) values = name === "writer-extend" ? { F1: 107, F2: 67, F3: 4 } : { F1: 67, F2: 67, F3: 3 };
    else
      values = {
        "isolate-strip": { F1: 777, G6: "review" },
        "isolate-qualified": { F1: 130, G6: "review" },
        "isolate-boundary": { F1: 67, F2: 134, F3: 3 },
      }[name];
    const literals =
      {
        "writer-edit": { B5: 777 },
        "writer-delete": { B4: 37 },
        "writer-extend": { C5: 50 },
        "writer-move": { D6: "ID" },
        "isolate-boundary": { B7: 37 },
        "isolate-strip": { B5: 777 },
      }[name] || {};
    await e.cycle({ ...values, ...literals }, async (cells, { xml, zip }) => {
      checkCells(cells, values);
      for (const [a, v] of Object.entries(literals)) saved(cells, a, v, false);
      if (name === "writer-extend") ruleAt(await xml("worksheets/sheet1"), "C5", 1, 99);
      await recalculate([{ zip, values }]);
    });
  });

test("e3479dd / save and reopen reject conflicting totals, restored blanks, stale bounds and rules", async () => {
  const { zip } = await inspect(await fixture("matrix-custom-edit.xlsx"));
  const path = "xl/tables/table1.xml",
    source = await zip.file("xl/worksheets/sheet1.xml").async("text"),
    original = await zip.file(path).async("text");
  const columns = [
    { name: "ID", totalsRowLabel: "Total" },
    { name: "Fee", totalsRowFunction: "custom", totalsRowFormula: "SUM(B2:B4)+5" },
    { name: "Note" },
  ];
  const sheet = {
    tables: [
      { name: "Orders", columns, range: { top: 1, bottom: 5, left: 1, right: 3 }, showTotalsRow: true },
    ],
    cells: {
      "1:1": { raw: "ID" },
      "1:2": { raw: "Fee" },
      "1:3": { raw: "Note" },
      "5:1": { raw: "Total" },
      "5:2": { formula: "=SUM(B2:B4)+5" },
    },
  };
  const issues = [],
    loss = (a, msg) => issues.push([a, msg]),
    letter = (i) => "ABC"[i - 1],
    parse = (s) => doc(s).documentElement;
  async function audit(text) {
    issues.length = 0;
    zip.file(path, text);
    await verifySheetTables(zip, sheet, 0, source, loss, letter, parse);
    return issues.map((x) => x[1]);
  }
  assert.deepEqual(await audit(original), []);
  assert.ok((await audit(original.replace('ref="A1:C5"', 'ref="D6:F10"'))).includes("table bounds"));
  assert.ok(
    (await audit(original.replace('totalsRowLabel="Total"', 'totalsRowLabel="stale"'))).includes(
      "table total binding",
    ),
  );
  sheet.cells["5:2"] = { formula: "=SUM(B2:B4)+9" };
  assert.ok((await audit(original)).includes("table totalsRowFormula"));
  for (const raw of [777, 0, "pending", null]) {
    sheet.cells["5:2"] = { raw };
    const conflicts = await audit(original);
    assert.ok(conflicts.includes("table total binding"));
    assert.ok(conflicts.includes("table totalsRowFormula"));
  }
  issues.length = 0;
  const blank = tableBlankCheck(sheet, letter, loss);
  blank("B5", "<f>SUM(B2:B4)</f><v>60</v>");
  assert.deepEqual(issues, [["B5", "table blank exception"]]);
  const rule =
    '<dataValidations count="1"><dataValidation sqref="C5" type="whole" showErrorMessage="1"><formula1>1</formula1><formula2>99</formula2></dataValidation></dataValidations>';
  for (const updated of [
    rule,
    "",
    rule.replace("C5", "C4:C5"),
    rule.replace("99", "200"),
    rule.replace('Message="1"', 'Message="0"'),
  ]) {
    issues.length = 0;
    verifyTableRules(
      sheet,
      "<worksheet>" + updated + "</worksheet>",
      (_, ext) => (ext ? "" : rule),
      loss,
      parse,
    );
    assert.equal(issues.length, updated === rule ? 0 : 1);
  }
});
test("e3479dd / a cross-sheet move translates filter and sort state, checks inherited locks and rebinds only its own fields", () => {
  const range = { top: 4, left: 2, bottom: 9, right: 5, sheetIndex: 0 },
    target = { top: 2, left: 5, bottom: 7, right: 8, sheetIndex: 1 };
  const sortState = { range, keys: [{ col: 3, direction: "desc" }] },
    autoFilterState = { range, criteria: { 3: { values: ["A"] } }, hiddenButtons: { 4: true }, sortState };
  const orders = { name: "Orders", range, sortState, autoFilterState };
  const from = { tables: [orders], cells: {}, autoFilter: autoFilterState, sortState };
  const to = {
    tables: [],
    cells: {},
    protection: { enabled: true },
    columns: Array.from({ length: 8 }, () => ({ excelStyle: { native: { protection: { locked: false } } } })),
  };
  const plan = (s) => planTableMove(from, to, range, target, s, () => false);
  to.columns[6].excelStyle.native.protection.locked = true;
  assert.equal(plan(), false);
  to.columns[6].excelStyle.native.protection.locked = false;
  assert.equal(plan({ mode: "values" }), false);
  assert.equal(plan({ mode: "all", transpose: true }), false);
  assert.equal(from.tables[0], orders);
  const move = plan();
  move.apply(() => "E2:H7");
  assert.equal(from.tables.length, 0);
  assert.equal(to.tables[0], orders);
  assert.deepEqual(orders.range, target);
  assert.deepEqual(to.autoFilter.criteria, { 6: { values: ["A"] } });
  assert.deepEqual(orders.autoFilterState.hiddenButtons, { 7: true });
  assert.equal(to.sortState.keys[0].col, 6);
  assert.equal(orders.autoFilterState.sortState.keys[0].col, 6);
  assert.equal(from.autoFilter, undefined);
  const expr = "=SUM(Sales!Orders[Fee],Sales!Other[Fee],'External'!Orders[Fee])+N(\"Sales!Orders\")";
  assert.equal(
    rebindMovedTables(expr, { tables: move.names, from: range, to: target, sourceName: "Sales" }),
    expr.replace("Sales!Orders[Fee]", "Orders[Fee]"),
  );
});
test("e3479dd / deleting multiple rows rebases relative templates and preserves absolute references and original history", () => {
  const table = {
    range: { top: 4, left: 1, bottom: 9, right: 3 },
    showTotalsRow: true,
    columns: [
      { name: "ID" },
      { name: "Fee", totalsRowFunction: "sum" },
      { name: "Due", calculatedColumnFormula: "B5*$F$1" },
    ],
  };
  const next = deleteTableRows(table, 5, 2, (f, dy, dx) => {
    assert.deepEqual([f, dy, dx], ["=B5*$F$1", 2, 0]);
    return "=B7*$F$1";
  });
  assert.equal(next.columns[2].calculatedColumnFormula, "B7*$F$1");
  assert.equal(table.columns[2].calculatedColumnFormula, "B5*$F$1");
  const cleared = deleteTableRows(table, 8, 2);
  assert.equal(cleared.columns[1].totalsRowFunction, "none");
  assert.equal(cleared.showTotalsRow, false);
  assert.equal(table.showTotalsRow, true);
});
test("e3479dd / real cross-sheet cut keeps table ownership, calculated cells and third-party references", async (t) => {
  const { default: Excel } = await import("exceljs");
  const b = new Excel.Workbook(),
    s = b.addWorksheet("Sales"),
    d = b.addWorksheet("New Page"),
    third = b.addWorksheet("Review");
  s.addTable({
    name: "Orders",
    ref: "A1",
    columns: ["ID", "Fee", "Due"].map((name) => ({ name })),
    rows: [1, 2, 3].map((n) => [n, n * 10, { formula: "B" + (n + 1) + "*2", result: n * 20 }]),
  });
  s.getCell("F1").value = { formula: "SUM(Orders[Due])", result: 120 };
  s.getCell("F2").value = { formula: "SUM(B2:B4)", result: 60 };
  d.getCell("E6").value = "Target";
  third.getCell("A1").value = { formula: "SUM(Sales!B2:B4)", result: 60 };
  const e = await openEditor(t, async () => b.xlsx.writeBuffer(), "cross-sheet-table");
  async function swap(name) {
    await e.p.locator(".sheet-tab").filter({ hasText: name }).first().click();
    await e.p.waitForFunction((n) => document.querySelector(".sheet-tab.is-active")?.textContent === n, name);
    await e.tick();
  }
  await e.sel("A1");
  await e.p.locator('.sheet-cell[data-address="C4"]').click({ modifiers: ["Shift"] });
  await press(e, "Control+x");
  await swap("New Page");
  await e.sel("E6");
  await press(e, "Control+v");
  await e.p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="E6"] .cell-content')?.textContent === "ID",
  );
  await e.display({ F7: 10, G7: 20, G9: 60 });
  await swap("Sales");
  for (const phase of [0, 1]) {
    if (phase) {
      await swap("New Page");
      await e.edit("F7", "40");
      await swap("Sales");
    }
    const total = phase ? 90 : 60,
      values = { F1: 2 * total, F2: total };
    await e.cycle(values, async (cells, { xml, zip }) => {
      checkCells(cells, values);
      assert.equal((await xml("worksheets/sheet1")).querySelector("tablePart"), null);
      const second = await xml("worksheets/sheet2");
      assert.ok(second.querySelector("tablePart"));
      assert.equal(second.querySelector('c[r="G7"] f').textContent, "F7*2");
      assert.equal((await xml("tables/table1")).documentElement.getAttribute("ref"), "E6:G9");
      const ref = (await xml("worksheets/sheet3")).querySelector('c[r="A1"]');
      assert.match(ref.querySelector("f").textContent, /'New Page'!F7:F9/);
      assert.equal(+ref.querySelector("v").textContent, total);
      await recalculate([{ zip, values }]);
    });
  }
});
test("e3479dd / coverage includes all 135 XLSX inputs, XLSB cancellation and 1,008 formula checkpoints", async () => {
  assert.deepEqual([...registered].sort(), files.sort());
  assert.equal(files.length, 116);
  const shared = (await readdir(new URL("../excel-1192677/", base))).filter((f) =>
    /^(fields-|cross-|theme\.|percent\.|binary\.)/.test(f),
  );
  assert.equal(shared.filter((f) => f.endsWith(".xlsx")).length, 19);
  assert.ok(shared.includes("binary.xlsb"));
  assert.equal(Object.keys(matrix.cases).length, 21);
  assert.equal(Object.keys(matrix.formulas).length, 24);
  let n = 0;
  for (const expected of Object.values(matrix.cases)) {
    assert.deepEqual(Object.keys(expected), Object.keys(matrix.formulas));
    for (const pair of Object.values(expected)) {
      assert.equal(pair.length, 2);
      n += pair.length;
    }
  }
  assert.equal(n, 1008);
});
