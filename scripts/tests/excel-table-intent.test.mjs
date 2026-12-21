import assert from "node:assert/strict";
import test from "node:test";
import { readFile, readdir } from "node:fs/promises";
import { openEditor, inspect, saved, press, snapshot, doc } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { verifySheetTables, tableBlankCheck } from "../../src/modules/workbook/excel-table-audit.js";
import { compactTableReference } from "../../src/modules/formula/reference-transform.js";

const directory = new URL("./fixtures/excel-1192677/", import.meta.url);
const fixture = (name) => readFile(new URL(name, directory));
const matrix = JSON.parse(await fixture("matrix.json"));
const inputs = (await readdir(directory)).filter((n) => /\.xls[xb]$/.test(n));
const series = (tag) => inputs.filter((n) => n.startsWith(tag + "-")).map((n) => n.slice(tag.length + 1, -5));
const registered = new Set();
function scenario(name, body) {
  registered.add(name + ".xlsx");
  test("1192677 / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    await body(e);
  });
}

async function command(e, tab, op) {
  await e.p.locator('[data-ribbon-tab="' + tab + '"]').click();
  await e.p.locator('[data-ribbon-command="' + op + '"]').click();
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
async function verifyHistory(e, before) {
  const result = await snapshot(e);
  assert.notDeepEqual(result, before);
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), before, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), result, "redo");
}
async function duplicates(e) {
  await command(e, "data", "data-remove-duplicates");
  const boxes = e.p.locator("[data-data-duplicate-col]");
  if (await boxes.count()) {
    for (let i = 0; i < (await boxes.count()); i++) await boxes.nth(i).setChecked(i === 0);
    const ok = e.p.locator('[data-data-dialog-action="ok"]');
    if (await ok.isEnabled()) await ok.click();
    else await press(e, "Escape");
  }
  return message(e);
}

// Reference results are frozen from the independent inputs, never read from
// an application export. The second phase changes a precedent after reopen.
const formulas = {
  control: [],
  empty: [3, 3, 3],
  uniform: [3, 3, 3],
  vary: [3, 4, 5],
  literal: [3, null, 5],
  middle: [null, 4],
  pair: [3, 4],
  single: [3],
  fixed: [3, "$B$2*3+5", 5],
  exception: [3, 2],
  override: [2, null, 2],
  clear: [2, null, 2],
};
const sources = { uniform: 3, vary: 3, literal: 3, middle: 3, pair: 2, single: 1, fixed: 3 };
for (const [k, manifest] of Object.entries(matrix.cases))
  scenario("matrix-" + k, async (e) => {
    const n = sources[k];
    if (n) await e.paste("E2", "C2", "ordinary", undefined, n === 1 ? undefined : "E" + (n + 1));
    if (k === "empty" || k === "exception") await e.edit("C2", "=B2*3");
    if (k === "clear") {
      await e.sel("C3");
      await press(e, "Delete");
    }
    if (k === "override") await e.edit("C3", "999");
    const runs = [];
    for (const phase of [0, 1]) {
      if (phase) await e.edit("B3", "90");
      const expected = Object.fromEntries(Object.entries(manifest).map(([a, pair]) => [a, pair[phase]]));
      await e.cycle(expected, async (cells, { zip, xml }) => {
        for (const [a, want] of Object.entries(expected)) {
          saved(cells, a, want);
          assert.equal(cells[a].f, matrix.formulas[a], a + " formula");
        }
        for (let i = 0; i < 3; i++) {
          const spec = formulas[k][i],
            a = "C" + (i + 2);
          assert.equal(
            cells[a]?.f,
            typeof spec === "number" ? "B" + (i + 2) + "*" + spec : (spec ?? undefined),
            a,
          );
          if (k === "clear" && i === 1) assert.equal(cells[a]?.v, undefined);
          else saved(cells, a, expected["H" + (i * 3 + 1)], !!spec);
        }
        const table = await xml("tables/table1");
        const template = table.querySelector('tableColumn[name="Due"] calculatedColumnFormula')?.textContent;
        assert.equal(
          template,
          ["empty", "uniform"].includes(k)
            ? "B2*3"
            : ["exception", "override", "clear"].includes(k)
              ? "B2*2"
              : undefined,
        );
        runs.push({ zip, values: expected });
      });
    }
    await recalculate(runs);
  });

async function resolvedHeaders(e, name, expected) {
  let names = ["ID", "Fee", "Fee2"];
  if (name === "blankName") names[2] = "Column3";
  if (name === "swap") names = ["ID", "Other", "Fee"];
  if (name === "duplicate") names = ["ID", "Other2", "Other"];
  const headers = { A1: names[0], B1: names[1], C1: names[2] };
  await e.cycle({ ...expected, ...headers }, async (cells, { xml }) => {
    assert.deepEqual(tableInfo(await xml("tables/table1")).names, names);
    for (const [address, text] of Object.entries(headers)) saved(cells, address, text, false);
    for (const [address, value] of Object.entries(expected))
      if (cells[address]?.f) saved(cells, address, value);
  });
}

const oldColumn = [901, 902, 903];
const columnCases = {
  ordinary: [30, 902, 903],
  values: [30, 902, 903],
  empty: [30, 60, 90],
  bottom: [901, 902, 90],
  replace: [30, 60, 90],
  protected: [30, 902, 903],
  lockHeader: [30, 902, 903],
  lockBlank: [30, null, null],
  hidden: [30, 902, 903],
  append: [20, 40, 60, 80],
  appendLocked: [20, 40, 60, null],
  fill: [20, 40, 903],
  paste: [30, 902, 903],
  pasteLocked: [30, 902, 903],
  differ: [30, 80, 150],
  pastePair: [30, 80, 903],
  exception: [30, 40, 903],
  override: [20, 999, 903],
  overrideTail: [20, 40, 210, 80],
  cut: [901, 32, 903],
  remove: [20, null, 60],
  blankName: oldColumn,
  renameLocked: oldColumn,
  collide: oldColumn,
  collideNext: oldColumn,
};
for (const k of series("column"))
  scenario("column-" + k, async (e) => {
    const before = await snapshot(e);
    if (["paste", "pasteLocked", "pastePair", "differ"].includes(k))
      await e.paste(
        "E1",
        "C2",
        "ordinary",
        undefined,
        k === "differ" ? "E3" : k === "pastePair" ? "E2" : undefined,
      );
    else if (k === "cut") {
      await e.sel("E2");
      await press(e, "Control+x");
      await e.sel("C3");
      await press(e, "Control+v");
      await e.p.waitForFunction(
        () => document.querySelector('.sheet-cell[data-address="C3"] .cell-content')?.textContent === "32",
      );
    } else if (k === "fill") {
      await area(e, "C2", "C3");
      await press(e, "Control+d");
    } else if (k === "blankName" || k === "remove") {
      await e.sel(k === "blankName" ? "C1" : "C3");
      await press(e, "Delete");
    } else if (k.startsWith("collide")) await e.edit("C1", "Fee");
    else if (k === "renameLocked") await e.edit("A1", "OrderNo");
    else if (["append", "appendLocked", "overrideTail"].includes(k)) await e.edit("B5", "40");
    else if (k === "override") await e.edit("C3", "999");
    else if (k === "bottom") await e.edit("C4", "=B4*3");
    else await e.edit("C2", "=B2*3");
    assert.equal(await message(e), "");
    await verifyHistory(e, before);
    const rows = [...columnCases[k]];
    async function check(phase) {
      const sum = rows.slice(0, 3).reduce((n, v) => n + (v ?? 0), 0);
      const values = { F8: sum, F12: sum > 800 ? "review" : "ok" };
      rows.forEach((n, i) => {
        if (n !== null) values["C" + (i + 2)] = n;
      });
      if (k !== "ordinary") values.G8 = sum + (rows[3] ?? 0);
      if (k === "appendLocked") values.B5 = 40;
      if (k === "renameLocked") Object.assign(values, { A1: "OrderNo", B1: "Fee" });
      if (!phase && (k.startsWith("collide") || k === "blankName")) return resolvedHeaders(e, k, values);
      await e.cycle(values, async (cells, { xml }) => {
        saved(cells, "F8", sum);
        rows.forEach((n, i) => {
          const a = "C" + (i + 2);
          if (n === null) {
            assert.equal(cells[a]?.v, undefined);
            assert.equal(cells[a]?.f, undefined);
          } else saved(cells, a, n, !!cells[a].f);
        });
        if (k === "ordinary") return;
        const table = (await xml("tables/table1")).documentElement;
        assert.equal(table.getAttribute("ref"), rows[3] ? "A1:C5" : "A1:C4");
        if (["protected", "pasteLocked", "appendLocked", "lockBlank"].includes(k)) {
          const sheet = await xml("worksheets/sheet1");
          assert.ok(sheet.querySelector("sheetProtection"));
          const a = k === "appendLocked" ? "C5" : "C4";
          const xf = (await xml("styles")).querySelector("cellXfs").children[+(cells[a]?.style || 0)];
          assert.notEqual(xf.querySelector("protection")?.getAttribute("locked"), "0");
        }
        if (["overrideTail", "exception", "override", "remove"].includes(k))
          assert.equal(table.querySelector("calculatedColumnFormula").textContent, "B2*2");
        if (k === "overrideTail") assert.equal(cells.C5.f, "B5*2");
        if (k === "cut") assert.equal(cells.E2?.f, undefined);
      });
    }
    await check(0);
    if (["values", "empty", "replace", "override", "exception", "remove", "collideNext"].includes(k)) {
      if (k === "collideNext") await e.edit("C1", "Final");
      else await e.edit("B3", "90");
      if (["empty", "replace"].includes(k)) rows[1] = 270;
      if (k === "exception") rows[1] = 180;
      await check(1);
    }
  });

function tableInfo(root) {
  return {
    names: [...root.querySelectorAll("tableColumn")].map((c) => c.getAttribute("name")),
    hidden: [...root.querySelectorAll("filterColumn")]
      .filter((c) => c.getAttribute("hiddenButton") === "1" || c.getAttribute("showButton") === "0")
      .map((c) => +c.getAttribute("colId")),
    filter: !!root.querySelector("autoFilter"),
    formulas: [...root.querySelectorAll("calculatedColumnFormula")].map((c) => c.textContent),
  };
}
for (const k of series("round"))
  scenario("round-" + k, async (e) => {
    const col = k === "first" ? "A" : k === "last" ? "C" : "B";
    if (k !== "middleUnchanged")
      await e.edit(
        col + "2",
        k === "middleText" ? "10" : k === "last" ? "=A2*B2" : k === "first" ? "=C2/B2" : "=C2/2",
      );
    if (k === "middleTwo") await e.edit("A2", "=C2/10");
    if (k === "middleRows") await e.edit("A5", "4");
    const expected = { F8: 60, F9: k === "last" ? 140 : 120 };
    await e.cycle(expected, async (cells, { xml }) => {
      const table = (await xml("tables/table1")).documentElement;
      assert.equal(table.getAttribute("ref"), k === "middleRows" ? "A1:C5" : "A1:C4");
      assert.deepEqual(tableInfo(table), {
        names: ["ID", "Qty", "Cost"],
        filter: true,
        hidden: k === "middleVisible" ? [] : k === "middlePartial" ? [2] : [0, 1, 2],
        formulas: {
          middleUnchanged: [],
          middleText: [],
          last: ["A2*B2"],
          first: ["C2/B2"],
          middleTwo: ["C2/2"],
        }[k] ?? ["C2/2"],
      });
      if (k === "middleRows") assert.equal(cells.B5.f, "C5/2");
      if (k === "middleTwo") {
        assert.equal(cells.A2.f, "C2/10");
        saved(cells, "A3", 2, false);
        saved(cells, "A4", 3, false);
      }
      saved(cells, "F8", 60);
      saved(cells, "F9", expected.F9);
    });
  });

for (const k of series("native"))
  scenario("native-" + k, async (e) => {
    const ref = await inspect(e.original);
    if (k === "locked" || k === "exception") await e.edit("C2", "=B2*3");
    if (k === "paste") await e.paste("E2", "C2", "ordinary", undefined, "E4");
    if (k === "growth") {
      await e.edit("A5", "4");
      await e.edit("B5", "40");
    }
    if (k === "blank") await e.edit("B3", "90");
    // XlsxWriter writes exactly B2*2 to each row of the A1 samples.
    // Imported formulas are real row values, not missing placeholders.
    const sum =
      {
        formulaClean: 60,
        exception: 953,
        exceptionTail: 943,
        blank: 40,
        paste: 260,
        locked: 130,
        growth: 200,
      }[k] ?? 120;
    const expected = {
      F8: sum,
      F9: k === "growth" ? 100 : k === "blank" ? 130 : 60,
      F10: k === "growth" ? 4 : 3,
    };
    if (k === "ordinarySum") Object.assign(expected, { C5: 120, F12: 120 });
    if (k.startsWith("custom") || k === "mix") expected.F12 = 121;
    if (k === "growth") expected.C5 = 80;
    await e.cycle(expected, async (cells, { xml }) => {
      for (const [a, v] of Object.entries(expected)) saved(cells, a, v);
      for (const i of k === "multi" ? [1, 2] : [1]) {
        const path = "tables/table" + i;
        assert.deepEqual(tableInfo(await xml(path)), tableInfo(await ref.xml(path)));
      }
      if (k === "blank") {
        assert.equal(cells.C3?.v, undefined);
        assert.equal(cells.C3?.f, undefined);
      }
      if (k.startsWith("exception")) saved(cells, "C4", 903, false);
      if (k === "ordinarySum") assert.equal(cells.C5.f, "SUBTOTAL(109,[Due])");
      if (k === "locked") saved(cells, "C4", 60, false);
    });
  });

for (const k of series("recheck"))
  scenario("recheck-" + k, async (e) => {
    const ref = await inspect(e.original);
    if (["direct", "appendDirect", "followup", "unlockedControl"].includes(k)) {
      await e.sel("C4");
      if (k === "appendDirect") await press(e, "ArrowDown");
      await press(e, "Delete");
      const msg = await message(e);
      if (k === "unlockedControl") assert.equal(msg, "");
      else assert.match(msg, /保護|ロック/);
    }
    const total = { direct: 2706, followup: 180, unlockedControl: 1803, hidden: 110 }[k] ?? 120;
    const expected = { F8: total };
    if (k === "explicit" || k === "bare") Object.assign(expected, { C5: 120, F12: 120 });
    await e.cycle(expected, async (cells, { xml }) => {
      for (const [a, value] of Object.entries(expected)) saved(cells, a, value);
      if (k === "direct") saved(cells, "C4", 903, false);
      if (k === "followup") saved(cells, "C4", 90);
      if (k === "unlockedControl") assert.equal(cells.C4?.v, undefined);
      if (k === "appendDirect") assert.equal(cells.C5?.v, undefined);
      if (k.startsWith("hidden") || k === "bare" || k === "explicit") {
        const table = "tables/table1";
        assert.deepEqual(tableInfo(await xml(table)), tableInfo(await ref.xml(table)));
      }
    });
  });

for (const k of series("scope"))
  scenario("scope-" + k, async (e) => {
    if (["reapply", "later"].includes(k)) {
      await e.sel("A2");
      await command(e, "home", "sort-filter");
      await e.p.locator('[data-home-sort-filter-action="sort-asc"]').click();
      assert.equal(await message(e), "");
    }
    const locked = ["lock", "tailLock"].includes(k),
      blocked = locked || k === "array",
      gap = k.startsWith("gap");
    if (k === "gapExplicit") await area(e, "A1", "C6");
    else if (locked) await area(e, "A1", k === "tailLock" ? "A4" : "A5");
    else await e.sel({ gapBottom: "A5", singleBlank: "A3", headerOnly: "A1" }[k] || "A2");
    const before = await snapshot(e);
    const msg = await duplicates(e);
    if (blocked || k === "singleBlank") {
      assert.match(msg, locked ? /保護|ロック/ : blocked ? /配列/ : /見つかりません/);
      assert.deepEqual(await snapshot(e), before);
    } else assert.match(msg, k === "mask" ? /3 個/ : /1 個/);
    const sum = blocked ? 140 : k === "mask" ? 10 : k === "singleBlank" ? 130 : 60;
    const rows = gap || blocked || k === "singleBlank" ? 4 : k === "mask" ? 1 : 3;
    const values = { F8: sum, F9: rows };
    if (k.startsWith("totals")) values.F12 = sum;
    if (k === "otherTable") Object.assign(values, { D5: 8, E5: 10 });
    if (k === "adjacent") values.D5 = 114;
    if (k === "below") values.B6 = 600;
    const verifyScope = async (cells, { xml }) => {
      saved(cells, "F8", sum);
      saved(cells, "F9", rows);
      const end = rows + (k === "headless" ? 0 : 1) + (k.startsWith("totals") ? 1 : 0);
      assert.equal((await xml("tables/table1")).documentElement.getAttribute("ref"), "A1:C" + end);
      if (gap) {
        assert.equal(cells.A4?.v, undefined);
        saved(cells, "A5", 3, false);
      }
    };
    if (k === "array") {
      // The formula starts inside Orders. Keep the refusal to move records
      // and also require the exact cache-omission warning for its anchor.
      values.C2 = "#SPILL!";
      await e.display(values);
      const bytes = await e.save();
      assert.equal(e.prompts.length, 1);
      const warnings = e.prompts.shift().split("\n").filter((line) => line.startsWith("•"));
      assert.equal(warnings.length, 1);
      assert.match(warnings[0], /未計算の数式.*Sales!C2$/);
      const data = await inspect(bytes);
      await verifyScope(data.cells, data);
      assert.equal(data.cells.C2.f, "_xlfn.SEQUENCE(4)");
      assert.equal(data.cells.C2.ref, "C2:C2");
      for (const a of ["C2", "C3", "C4", "C5"]) assert.equal(data.cells[a]?.v, undefined, a);
      await e.open("blocked-table.xlsx", bytes);
      await e.tick();
      await e.display(values);
    } else await e.cycle(values, verifyScope);
    if (["reapply", "later", "totalsA1", "totalsShift"].includes(k)) {
      if (k === "reapply") {
        await e.edit("A2", "7");
        await e.sel("A2");
        await command(e, "data", "data-reapply-filter");
      } else await e.edit("B2", "55");
      values.F8 = k === "reapply" ? 60 : 105;
      if (k.startsWith("totals")) values.F12 = 105;
      await e.cycle(values, async (cells) => saved(cells, "F8", values.F8));
    }
  });

for (const k of series("totals"))
  scenario("totals-" + k, async (e) => {
    const offset = k.startsWith("offset") ? 2 : 0;
    const control = k === "control" || k === "offsetClean";
    const before = await snapshot(e);
    if (offset) await area(e, "A3", "C7");
    else await e.sel("A2");
    const msg = await duplicates(e);
    assert.match(msg, control ? /見つかりません/ : /2 個/);
    if (!control) await verifyHistory(e, before);
    const runs = [];
    for (
      let phase = 0;
      phase <= (["native", "offset", "anchored", "offsetNative"].includes(k) ? 1 : 0);
      phase++
    ) {
      if (phase) await e.edit("B" + (2 + offset), "55");
      const total = control ? 110 : k === "counta" ? 2 : phase ? 85 : 40;
      const values = { F8: total, F9: control ? 4 : 2, F10: total, F11: "ok", F12: total };
      const a = "B" + (control ? 6 + offset : 4 + offset);
      await e.cycle({ ...values, [a]: total }, async (cells, { xml, zip }) => {
        for (const [key, want] of Object.entries(values)) saved(cells, key, want);
        saved(cells, a, total);
        const table = await xml("tables/table1");
        const body = offset ? "B4:B5" : k === "anchored" ? "$B$2:$B$3" : k === "mixed" ? "B$2:B3" : "B2:B3";
        if (!control && !["native", "offsetNative"].includes(k)) {
          const formula =
            k === "counta"
              ? "COUNTA(" + body + ")"
              : k === "subtotal"
                ? "SUBTOTAL(109," + body + ")"
                : "SUM(" + body + ")";
          assert.equal(cells[a].f, formula);
          assert.equal(table.querySelector("totalsRowFormula").textContent, formula);
          runs.push({ zip, values: { [a]: total } });
        }
        if (offset) saved(cells, "B2", 900, false);
      });
    }
    if (runs.length) await recalculate(runs);
  });

for (const k of series("fields"))
  scenario("fields-" + k, async (e) => {
    const before = await snapshot(e);
    const rename = {
      quoted: "NewFee",
      duplicate: "Other",
      space: "Net Fee",
      withhash: "#Data",
      at: "@Value",
      bracket: "New]Fee",
      dot: "Cost.Total",
    };
    if (k === "copy") await e.paste("D1", "E1", "ordinary", undefined, "D4");
    else if (["fill", "fillAbsolute", "formula"].includes(k)) {
      await area(e, "D1", "E4");
      await press(e, "Control+r");
    } else if (["swap", "multi"].includes(k)) await e.paste("D12", "B1", "ordinary", undefined, "E12");
    else if (k === "drop") {
      await area(e, "B1");
      await command(e, "home", "delete-cells");
      const dialog = e.p.locator("#cellStructureDialog");
      await dialog.locator('input[value="entire-column"]').check();
      await dialog.locator('[data-cell-structure-action="ok"]').click();
    } else await e.edit("B1", rename[k]);
    assert.equal(await message(e), "");
    await verifyHistory(e, before);
    if (k === "drop")
      return e.cycle({ B1: "Other", D7: 24, A11: "#REF!" }, async (cells) => saved(cells, "D7", 24));
    const secondRename = ["space", "withhash", "at", "bracket", "dot"].includes(k);
    for (const phase of [0, 1]) {
      if (phase) await e.edit(secondRename ? "B1" : "C3", secondRename ? "Amount" : "11");
      const total = phase && !secondRename ? 27 : 24;
      const expected = { E6: 600, E7: total, E8: 600 };
      if (k === "multi") Object.assign(expected, { B1: "NewFee", C1: "NewOther" });
      if (k === "quoted") expected.D7 = "SalesData[Fee]";
      if (secondRename) expected.B1 = phase ? "Amount" : rename[k];
      if (["copy", "fill", "formula", "fillAbsolute"].includes(k))
        Object.assign(expected, {
          E1: ["copy", "fillAbsolute"].includes(k) ? 600 : total,
          E2: k === "copy" ? 600 : total,
          E3: 600,
          E4: total,
        });
      if (k === "duplicate" || k === "swap") await resolvedHeaders(e, k, expected);
      else
        await e.cycle(expected, async (cells) => {
          saved(cells, "E6", 600);
          saved(cells, "E7", total);
        });
    }
  });

for (const k of series("filter"))
  scenario("filter-" + k, async (e) => {
    const reapply = ["refresh", "reapply"].includes(k);
    const manual = ["manual", "hideSort"].includes(k);
    const sort = k.toLowerCase().includes("sort"),
      dedup = k.startsWith("dedup");
    if (k.startsWith("copy")) await e.paste("A1", "E1", "ordinary", undefined, "C4");
    if (k === "paste") await e.paste("E1", "B2", "ordinary", undefined, "E2");
    if (sort) {
      await e.sel("A2");
      await command(e, "home", "sort-filter");
      await e.p.locator('[data-home-sort-filter-action="sort-asc"]').click();
    }
    if (dedup) {
      await area(e, "A1", "C4");
      assert.match(await duplicates(e), /見つかりません/);
    }
    if (reapply) await e.edit("C2", "N");
    for (const phase of [0, 1]) {
      if (phase || reapply) {
        await e.sel("A1");
        await command(e, "data", "data-reapply-filter");
      }
      assert.equal(await message(e), "");
      const [total, filtered, visible, n, m] = manual
        ? [100, 100, 90, 3, 4]
        : reapply
          ? [100, 10, 10, 1, 1]
          : ({
              both: [100, 50, 40, 1, 2],
              two: [100, 40, 40, 1, 1],
              paste: [233, 111, 111, 2, 2],
              noFilter: [100, 100, 100, 4, 4],
            }[k] ?? [dedup ? 130 : 100, 50, 50, 2, 2]);
      const expected = { A8: total, A9: filtered, A10: visible, A11: n, A12: m, C9: filtered, C10: visible };
      if (sort)
        Object.assign(
          expected,
          k === "hideSort" ? { A2: 2, A3: 3, A4: 1, A5: 4 } : { A2: 1, A3: 3, A4: 4, A5: 2 },
        );
      if (k.startsWith("copy")) expected.B8 = 8;
      if (k === "paste") expected.B8 = 309;
      const rows = await e.p.evaluate(() =>
        [1, 2, 3, 4, 5].filter(
          (i) =>
            document
              .querySelector('.sheet-cell[data-address="A' + i + '"] .cell-content')
              ?.getBoundingClientRect().height > 0,
        ),
      );
      assert.deepEqual(
        rows,
        manual
          ? [1, 2, 3, 5]
          : reapply
            ? [1, 4]
            : k === "noFilter"
              ? [1, 2, 3, 4, 5]
              : ["both", "two"].includes(k)
                ? [1, 2]
                : [1, 2, 4],
      );
      await e.cycle(expected, async (cells) => {
        for (const a of ["A8", "A9", "A10", "A11", "A12"]) saved(cells, a, expected[a]);
      });
      if (!["table", "sheet", "both", "two", "refresh", "reapply"].includes(k)) break;
    }
  });

for (const k of series("cross"))
  scenario("cross-" + k, async (e) => {
    await e.sel("A1");
    await press(e, k === "copy" ? "Control+c" : "Control+x");
    if (k === "update") await e.edit("A1", "1750");
    async function swap(name) {
      await e.p.locator(".sheet-tab").filter({ hasText: name }).first().click();
      await e.p.waitForFunction(
        (n) => document.querySelector(".sheet-tab.is-active")?.textContent === n,
        name,
      );
      await e.tick();
    }
    await swap("Costs");
    await e.sel("A1");
    await press(e, "Control+v");
    await e.p.waitForFunction(
      () => document.querySelector('.sheet-cell[data-address="A1"] .cell-content')?.textContent === "1500",
    );
    const current = k === "update" ? 1750 : 1500;
    await e.display({ A1: 1500, B1: current + 2300, B2: current });
    await swap("Sales");
    const total = k === "move" ? 2300 : current + 2300;
    await e.cycle({ A2: 2300, B1: total, C1: 2 * current, D1: current + 2300 }, async (cells, { xml }) => {
      saved(cells, "B1", total);
      if (k === "move") assert.equal(cells.A1?.v, undefined);
      else saved(cells, "A1", current, false);
      const second = await xml("worksheets/sheet2");
      assert.equal(+second.querySelector('c[r="B2"] v').textContent, current);
    });
  });

scenario("theme", async (e) => {
  for (const phase of [0, 1]) {
    if (phase) await e.edit("B1", "7");
    await e.cycle(
      { A6: "Filled", A7: "Price", A8: "Hatch", A9: "Grad", B1: phase ? 7 : 5 },
      async (cells, { xml }) => {
        const styles = await xml("styles");
        const xf = (a) => styles.querySelector("cellXfs").children[+cells[a].style];
        for (const [address, kind, selector, theme, tint] of [
          ["A6", "fill", "fgColor", 4, 0.4],
          ["A7", "font", "color", 5, -0.25],
          ["A7", "border", "top color", 6, 0.2],
        ]) {
          const id = +xf(address).getAttribute(kind + "Id");
          const color = styles.querySelector(kind + "s").children[id].querySelector(selector);
          assert.equal(color.getAttribute("theme"), String(theme));
          assert.equal(+color.getAttribute("tint"), tint);
          assert.equal(color.hasAttribute("rgb"), false);
        }
      },
    );
  }
});
scenario("percent", async (e) => {
  const inputs = ["20%", "12.50%", "-1.2%", "0.05%", "100%", "200%", "0%"];
  for (const c of "AB") for (const [i, text] of inputs.entries()) await e.edit(c + (i + 1), text);
  const values = {};
  const labels = {};
  inputs.forEach((text, i) => {
    labels["A" + (i + 1)] = text;
    labels["B" + (i + 1)] = parseFloat(text).toFixed(2) + "%";
    values["C" + (i + 1)] = true;
    values["D" + (i + 1)] = parseFloat(text);
  });
  await e.cycle({ ...values, ...labels }, async (cells) => {
    for (const [a, n] of Object.entries(values)) saved(cells, a, n);
    for (const c of "AB") inputs.forEach((s, i) => saved(cells, c + (i + 1), parseFloat(s) / 100, false));
  });
});

registered.add("binary.xlsb");
test("1192677 / binary warning and cancellation", async (t) => {
  const { session } = await import("./helpers/excel-session.mjs");
  const XLSX = await import("@e965/xlsx");
  const e = await session(t);
  await e.open("binary.xlsb", await fixture("binary.xlsb"));
  await e.edit("A1", "19");
  assert.equal(await e.grid("A2"), "19");
  await e.save("xlsb", false);
  assert.equal(e.downloads.length, 0);
  const output = await e.save("xlsb");
  assert.equal(e.prompts.length, 2);
  for (const msg of e.prompts) assert.match(msg, /XLSB.*数式/);
  const formula = XLSX.read(output, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
  assert.equal(formula.f, "$A$1");
  assert.equal(formula.v, 19);
  assert.deepEqual(e.errors, []);
});
test("1192677 / every interaction and all 864 formula checkpoints are registered", () => {
  assert.equal(inputs.length, 145);
  assert.deepEqual([...registered].sort(), inputs.slice().sort());
  assert.equal(Object.keys(matrix.cases).length, 12);
  assert.equal(Object.keys(matrix.formulas).length, 36);
  for (const [k, cells] of Object.entries(matrix.cases)) {
    assert.ok(k in formulas);
    assert.deepEqual(Object.keys(cells), Object.keys(matrix.formulas));
    for (const pair of Object.values(cells)) assert.equal(pair.length, 2);
  }
});

for (const name of ["round-first", "round-middle", "round-middleTwo", "round-middleRows"]) {
  test("1192677 / rescue previous export " + name, async (t) => {
    const e = await openEditor(t, (n) => fixture("previous-exports/" + n), name);
    const source = await inspect(e.original);
    const path = "tables/table1";
    const metadata = tableInfo(await source.xml(path));
    assert.equal(metadata.formulas.length, name === "round-middleTwo" ? 2 : 1);
    await e.cycle({ F8: 60, F9: 120 }, async (cells, { xml }) => {
      assert.deepEqual(tableInfo(await xml(path)), metadata);
      saved(cells, "F8", 60);
      saved(cells, "F9", 120);
    });
  });
}

test("1192677 / table audit rejects changed field bindings, revived blanks and hidden buttons", async () => {
  const { zip } = await inspect(await fixture("recheck-hiddenMid.xlsx"));
  const path = "xl/tables/table1.xml",
    text = await zip.file(path).async("text");
  const source = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const columns = [
    { name: "ID" },
    { name: "Due", calculatedColumnFormula: "[[#This Row],Fee]*2" },
    { name: "Fee" },
  ];
  const sheet = {
    tables: [
      {
        name: "Orders",
        columns,
        range: { top: 1, left: 1, bottom: 4, right: 3 },
        showFilterButton: true,
        autoFilterState: { hiddenButtons: { 1: true, 2: true, 3: true } },
      },
    ],
    cells: {
      "1:1": { raw: "ID" },
      "1:2": { raw: "Due" },
      "1:3": { raw: "Fee" },
      "2:2": { formula: "=C2*2" },
    },
  };
  const issues = [];
  const loss = (a, k) => issues.push(a + " " + k);
  const column = (i) => "ABC"[i - 1];
  async function audit(data) {
    issues.length = 0;
    zip.file(path, data);
    await verifySheetTables(zip, sheet, 0, source, loss, column, (s) => doc(s).documentElement);
    return issues;
  }
  assert.deepEqual(await audit(text), []);
  assert.deepEqual(await audit(text.replace(/<filterColumn colId="1"[^>]*\/>/, "")), [
    "B1 table filter button",
  ]);
  assert.ok((await audit(text.replace('colId="1"', 'colId="0"'))).includes("A1 table filter field"));
  assert.deepEqual(await audit(text.replace("Fee]*2", "Fee]*3")), ["B1 table calculatedColumnFormula"]);
  assert.deepEqual(await audit(text.replace(/<calculatedColumnFormula>.*?<\/calculatedColumnFormula>/, "")), [
    "B1 table calculatedColumnFormula",
  ]);
  issues.length = 0;
  const blank = tableBlankCheck(sheet, column, loss);
  blank("B2", "<f>C2*2</f>");
  blank("B5", "<v>1</v>");
  blank("B3", "");
  blank("C3", "<v>1</v>");
  assert.deepEqual(issues, []);
  blank("B3", "<f>C3*2</f><v>0</v>");
  blank("B4", "<v>0</v>");
  assert.deepEqual(issues, ["B3 table blank exception", "B4 table blank exception"]);
});
test("1192677 / compaction honors anchors, retained ranges, deleted points and unrelated cells", () => {
  const compact = (body) =>
    compactTableReference(
      body,
      { area: { top: 3, left: 2, bottom: 10, right: 4 }, sources: [5, 7, 9, 10], first: 5 },
      (s) => s.charCodeAt(0) - 64,
    );
  assert.equal(compact("$B$4:D$9"), "$B$4:D$7");
  assert.equal(compact("D9:$B4"), "D7:$B4");
  assert.equal(compact("B6:B9"), "B6:B7");
  assert.equal(compact("B6"), "#REF!");
  assert.equal(compact("B10"), "B8");
  for (const a of ["A4:A9", "B11:B12", "C:C", "$B$2", "B4:E9"]) assert.equal(compact(a), a);
});

test("1192677 / table insert keeps a relative formula on the new record exactly once", async (t) => {
  const e = await openEditor(t, fixture, "matrix-clear");
  const before = await snapshot(e);
  await e.sel("A3");
  await command(e, "home", "insert-cells");
  const dialog = e.p.locator("#cellStructureDialog");
  await dialog.locator('input[value="entire-row"]').check();
  await dialog.locator('[data-cell-structure-action="ok"]').click();
  assert.equal(await message(e), "");
  await verifyHistory(e, before);
  await e.edit("B3", "7");
  await e.cycle({ C2: 20, C3: 14, C4: 40, C5: 60, F1: 134 }, async (cells, { zip }) => {
    for (let i = 2; i <= 5; i++) assert.equal(cells["C" + i].f, "B" + i + "*2");
    await recalculate([{ zip, values: { C3: 14, F1: 134 } }]);
  });
});

test("1192677 / full clear survives two saves without recreating the calculated column", async (t) => {
  const e = await openEditor(t, fixture, "matrix-clear");
  await area(e, "C2", "C4");
  await press(e, "Delete");
  for (let i = 0; i < 2; i++) {
    if (i) await e.edit("B2", "45");
    await e.cycle({ F1: 0, H2: true, H5: true, H8: true }, async (cells) => {
      for (const a of ["C2", "C3", "C4"]) {
        assert.equal(cells[a]?.f, undefined);
        assert.equal(cells[a]?.v, undefined);
      }
    });
  }
});
