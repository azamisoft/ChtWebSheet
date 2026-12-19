import test from "node:test";
import assert from "node:assert/strict";
import { readFile, readdir } from "node:fs/promises";
import { openEditor, press, saved, snapshot } from "./helpers/excel-editor.mjs";

const dir = new URL("./fixtures/excel-4f88758/", import.meta.url);
const fixture = (name) => readFile(new URL(name, dir));
const registered = new Set();
function scenario(name, body, file = name) {
  registered.add(file + ".xlsx");
  test("4f88758 / " + name, async (t) => body(await openEditor(t, fixture, file)));
}
async function verifyHeaders(cells, xml, labels) {
  const root = await xml("tables/table1");
  assert.deepEqual(
    [...root.querySelectorAll("tableColumn")].map((el) => el.getAttribute("name")),
    labels,
  );
  for (const [i, name] of labels.entries()) {
    const c = cells["ABC"[i] + "1"];
    assert.equal(c.t, "s");
    assert.equal(c.v, name);
    assert.equal(c.f, undefined);
  }
}
const examples = {
  number: "2026",
  code: "0012",
  percent: "20%",
  decimal: "12.50",
  slash: "2026/1/2",
  date: "2026-11-30",
  clock: "12:30",
  currency: "$1,000",
  formula: "=1+2",
  literal: "'2026/1/2",
  label: "Label",
  jname: "金額",
  textbool: "TRUE",
  scientific: "1e3",
  error: "#N/A",
  escaped: "A]#B",
};
for (const [name, text] of Object.entries(examples)) {
  scenario("label-" + name, async (e) => {
    const first = text.replace(/^'/, ""),
      second = first + "2";
    await e.edit("B1", text);
    await e.external("C1", text);
    const expected = {
      B1: first,
      C1: second,
      A7: first,
      A8: second,
      B7: true,
      B8: true,
      C7: 60,
      C8: 9,
      D7: 60,
      D8: 9,
    };
    await e.cycle(expected, async (cells, { xml }) => {
      await verifyHeaders(cells, xml, ["ID", first, second]);
      for (const address of ["B7", "B8", "C7", "C8", "D7", "D8"]) saved(cells, address, expected[address]);
      assert.equal(cells.A7.t, "str");
      assert.equal(cells.A7.v, first);
    });
  });
}

const uiCases = [
  "header-cut",
  "header-cut-two",
  "header-overlap",
  "header-clear",
  "header-collision",
  "header-cycle",
  "row-clear",
  "fee-clear",
  "fee-delete",
  "fee-all",
  "fee-paste",
  "fee-empty",
  "fee-paste-empty",
  "fee-comments",
  "fee-format",
  "fee-hyperlink",
  "format-percent",
  "header-numeric",
  "header-formula",
  "name-change",
  "header-fill",
  "header-undo",
];
async function area(e, from, to) {
  await e.sel(from);
  if (to) await e.p.locator('.sheet-cell[data-address="' + to + '"]').click({ modifiers: ["Shift"] });
}
async function message(e) {
  await e.tick();
  if (!(await e.p.locator("#messageBox").isVisible())) return "";
  const text = await e.p.locator("#messageBoxText").innerText();
  await e.p.locator("[data-message-box-close]:visible").first().click();
  await e.tick();
  return text;
}
for (const k of [...uiCases, "ribbon-fill"]) {
  scenario(
    "ui-" + k,
    async (e) => {
      const initial = await snapshot(e);
      const menu = async (command, action) => {
        await e.p.locator('[data-ribbon-tab="home"]').click();
        await e.p.locator('[data-ribbon-command="' + command + '-menu"]').click();
        await e.p.locator("[data-home-" + command + '-action="' + action + '"]').click();
      };
      const blocked = ["header-cut", "header-cut-two", "header-overlap"].includes(k);
      if (blocked) {
        await area(e, "B1", k === "header-cut" ? null : "C1");
        await press(e, "Control+x");
        await e.jump(k === "header-overlap" ? "C1" : "E3");
        await press(e, "Control+v");
        await e.p.locator("#messageBox").waitFor({ state: "visible" });
      } else if (k === "header-fill" || k === "ribbon-fill") {
        await area(e, "A1", "C1");
        if (k === "header-fill") await press(e, "Control+r");
        else await menu("fill", "right");
      } else if (k === "header-collision") await e.external("A1", "Price\tPrice2\tPrice");
      else if (k === "header-cycle") await e.external("A1", "Units\tID\tPrice");
      else if (k === "header-undo") {
        await e.external("B1", "Units\tPrice");
        await press(e, "Control+z");
      } else if (k === "header-numeric") await e.edit("B1", "2026");
      else if (k === "header-formula") await e.edit("B1", "=1+2");
      else if (k === "name-change") await e.edit("B1", "Total Cost");
      else if (k === "fee-delete") {
        await e.sel("B3");
        await press(e, "Delete");
      } else if (k === "fee-empty") await e.edit("B3", "");
      else if (k === "fee-paste") await e.paste("B6", "B3", "ordinary");
      else if (k === "fee-paste-empty") await e.external("B2", "71\n\n73");
      else if (k === "format-percent") {
        await e.edit("B2", "20%");
        await e.edit("B3", "12.50%");
      } else {
        if (k === "header-clear") await area(e, "B1", "C1");
        else if (k === "row-clear") await area(e, "A3", "C3");
        else await e.sel("B3");
        await menu(
          "clear",
          {
            "fee-all": "all",
            "fee-comments": "comments",
            "fee-format": "formats",
            "fee-hyperlink": "hyperlinks",
          }[k] ?? "contents",
        );
      }
      const msg = await message(e);
      if (blocked) assert.match(msg, /テーブル/);
      else if (k === "format-percent") {
        assert.match(msg, /入力/);
        await press(e, "Escape");
      } else assert.equal(msg, "");
      const labels = {
        "header-clear": ["ID", "Column2", "Column3"],
        "header-collision": ["Price", "Price2", "Price3"],
        "header-cycle": ["Units", "ID", "Price"],
        "header-numeric": ["ID", "2026", "Units"],
        "header-formula": ["ID", "=1+2", "Units"],
        "name-change": ["ID", "Total Cost", "Units"],
        "header-fill": ["ID", "ID2", "ID3"],
        "ribbon-fill": ["ID", "ID2", "ID3"],
      }[k] ?? ["ID", "Price", "Units"];
      const removed = [
        "row-clear",
        "fee-clear",
        "fee-all",
        "fee-delete",
        "fee-empty",
        "fee-paste-empty",
      ].includes(k);
      const link = k === "fee-hyperlink";
      const price =
        { "fee-paste": 48, "fee-paste-empty": 144, "format-percent": 50.2 }[k] ?? (removed || link ? 40 : 60);
      const qty = k === "row-clear" ? 6 : 9;
      const values = {
        D7: price,
        D8: qty,
        D9: price,
        D10: qty,
        D11: link ? "#VALUE!" : removed ? 0 : k === "fee-paste" ? 16 : 40,
        A7: k === "row-clear" ? 4 : 6,
        A8: removed ? 2 : 3,
        A9: removed || link ? 2 : 3,
        E8: "yes",
        A11: labels[1],
        A12: labels[2],
      };
      const expected = { ...values, A1: labels[0], B1: labels[1], C1: labels[2] };
      if (k === "format-percent") Object.assign(expected, { B2: "20%", B3: "20.00" });
      if (k === "fee-format") expected.B3 = "20";
      if (k === "fee-paste-empty") Object.assign(expected, { B2: 71, B4: 73 });
      if (blocked || k === "header-undo") assert.deepEqual(await snapshot(e), initial);
      else if (k !== "format-percent") {
        const result = await snapshot(e);
        await press(e, "Control+z");
        assert.deepEqual(await snapshot(e), initial, "undo");
        await press(e, "Control+y");
        assert.deepEqual(await snapshot(e), result, "redo");
      }
      await e.cycle(expected, async (cells, { xml, zip }) => {
        await verifyHeaders(cells, xml, labels);
        for (const [a, v] of Object.entries(values)) saved(cells, a, v);
        if (removed) assert.equal(cells.B3?.v, undefined);
        if (k === "fee-comments") assert.equal(zip.file(/^xl\/comments\d+.xml$/).length, 0);
        if (link) assert.equal((await xml("worksheets/sheet1")).querySelector('hyperlink[ref="B3"]'), null);
      });
    },
    k === "ribbon-fill" ? "ui-header-fill" : "ui-" + k,
  );
}

const pad = (n) => String(n).padStart(2, "0");
scenario("every-minute", async (e) => {
  await e.p.setViewportSize({ width: 3020, height: 2400 });
  await e.open("minutes-wide.xlsx", e.original);
  await e.tick();
  const labels = {},
    numbers = {};
  for (let hour = 0; hour < 24; hour++)
    for (let min = 0; min < 60; min++) {
      const addr = String.fromCharCode(65 + hour) + (min + 1);
      labels[addr] = pad(hour) + ":" + pad(min);
      numbers[addr] = (hour * 60 + min) / 1440;
    }
  assert.equal(Object.keys(labels).length, 1440);
  await e.cycle(labels, async (cells) => {
    for (const [key, n] of Object.entries(numbers)) {
      saved(cells, key, n, false);
      assert.equal(+cells[key].v, n, key + " serial");
    }
  });
});
const times = [
  "00:01",
  "00:15",
  "00:30",
  "00:59",
  "01:00",
  "01:01",
  "02:10",
  "07:45",
  "08:20",
  "09:15",
  "10:10",
  "11:59",
  "12:01",
  "12:30",
  "12:45",
  "13:01",
  "13:30",
  "14:45",
  "15:59",
  "16:10",
  "17:30",
  "18:00",
  "18:30",
  "19:30",
  "20:30",
  "21:10",
  "22:30",
  "23:59",
];
for (const [tag, base] of [
  ["plain", 0],
  ["dated", 46356],
  ["mac", 44894],
]) {
  for (const part of [0, 1])
    scenario("times-" + tag + part, async (e) => {
      const list = times.slice(part * 14, part * 14 + 14);
      const inputs = list.map((t) => (base ? "2026/11/30 " : "") + t);
      await e.external("A1", inputs.join("\n"));
      const expected = {},
        numeric = {};
      for (const [i, time] of list.entries()) {
        const [h, m] = time.split(":").map(Number);
        const off = (60 * h + m) / 1440;
        const row = i + 1;
        expected["A" + row] = inputs[i];
        expected["B" + row] = time;
        numeric["A" + row] = base + off;
        numeric["B" + row] = off;
        for (const [col, v] of Object.entries({ C: h, D: m, E: 0, F: time, G: 60 * h + m }))
          expected[col + row] = v;
      }
      for (let pass = 0; pass < 2; pass++)
        await e.cycle(expected, async (cells) => {
          for (const [addr, v] of Object.entries(expected)) {
            if (addr in numeric) saved(cells, addr, numeric[addr], false);
            else saved(cells, addr, v);
          }
        });
    });
}
scenario("manual", async (e) => {
  await e.edit("A1", "12:30");
  const expected = { A1: "12:30", B1: 12, C1: 30, D1: "12:30", E1: 0 };
  for (let i = 0; i < 2; i++)
    await e.cycle(expected, async (cells) => {
      assert.equal(+cells.A1.v, 750 / 1440);
      for (const k of ["B1", "C1", "D1", "E1"]) saved(cells, k, expected[k]);
    });
});
for (const k of ["enter", "confirm", "copy", "values", "external", "edit"]) {
  scenario("clock-" + k, async (e) => {
    await e.sel("A1");
    const bar = e.p.locator("#formulaInput");
    assert.equal(await bar.inputValue(), "12:30");
    const copy = ["copy", "values", "external"].includes(k);
    if (k === "enter") {
      await press(e, "F2");
      await press(e, "Enter");
    } else if (k === "confirm") {
      await bar.click();
      await bar.press("Enter");
    } else if (k === "edit") await e.edit("A1", "12:30");
    else {
      await press(e, "Control+c");
      await e.p.waitForFunction(async () => (await navigator.clipboard.readText()) === "12:30");
      if (k === "external") await e.external("A2", await e.p.evaluate(() => navigator.clipboard.readText()));
      else await e.paste("A1", "A2", k === "copy" ? "ordinary" : "values");
    }
    const expected = {
      A1: "12:30",
      B1: 30,
      C1: "12:30",
      D1: 750,
      E1: true,
      A2: copy ? "12:30" : "00:00",
      B2: copy ? 30 : 0,
      C2: copy ? "12:30" : "00:00",
      D2: copy ? 750 : 0,
    };
    await e.cycle(expected, async (cells) => {
      for (const [a, v] of Object.entries(expected)) if (!a.startsWith("A")) saved(cells, a, v);
      assert.equal(+cells.A1.v, 750 / 1440);
      assert.equal(+cells.A2.v, copy ? 750 / 1440 : 0);
    });
  });
}
test("All 52 interaction inputs from 4f88758 have a browser test", async () => {
  const original = (await readdir(dir)).filter(
    (name) =>
      name.endsWith(".xlsx") && !/^(db-|summary-|one-|invoice\.|ranges\.|references\.|lookups\.)/.test(name),
  );
  assert.equal(registered.size, 52);
  assert.deepEqual([...registered].sort(), original.sort());
});
