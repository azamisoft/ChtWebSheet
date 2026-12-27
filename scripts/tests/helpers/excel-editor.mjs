import assert from "node:assert/strict";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import { session } from "./excel-session.mjs";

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
async function openEditor(t, fixture, name, region) {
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
  async function selectRange(a, end) {
    if (end) {
      const pos = (k) => p.locator('.sheet-cell[data-address="' + k + '"]').boundingBox();
      const first = await pos(a),
        last = await pos(end);
      await p.mouse.move(first.x + 20, first.y + 7);
      await p.mouse.down();
      await p.mouse.move(last.x + 20, last.y + 7, { steps: 15 });
      await p.mouse.up();
    } else await sel(a);
  }
  async function paste(a, dest, mode, op, end) {
    await selectRange(a, end);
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
  async function jump(addr) {
    const box = p.locator("#selectedCellLabel");
    await box.click();
    await box.fill(addr);
    await box.press("Enter");
    await tick();
  }
  async function external(addr, text) {
    // A completely empty cell can be painted on the grid with no DOM node.
    if (await p.locator('.sheet-cell[data-address="' + addr + '"]').count()) await sel(addr);
    else await jump(addr);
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
  return { ...x, original, cycle, display, format, paste, external, tick, sel, jump, selectRange };
}

export { doc, column, same, inspect, saved, openEditor };

const snapshot = (e) =>
  e.p.evaluate(() =>
    Object.fromEntries(
      [..."ABCDEFG"].flatMap((c) =>
        Array.from({ length: 13 }, (_, i) => {
          const a = c + (i + 1);
          return [
            a,
            document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent ?? "",
          ];
        }),
      ),
    ),
  );
async function press(e, key) {
  await e.p.keyboard.press(key);
  await e.tick();
}
async function roundTrip(e, action, expected, formulas = {}, verify = () => {}) {
  const initial = await snapshot(e);
  await action();
  await e.tick();
  await e.display(expected);
  const changed = await snapshot(e);
  await press(e, "Control+z");
  assert.deepEqual(await snapshot(e), initial, "undo");
  await press(e, "Control+y");
  assert.deepEqual(await snapshot(e), changed, "redo");
  await e.cycle(expected, async (cells, data) => {
    for (const [a, f] of Object.entries(formulas)) {
      if (f !== null) assert.equal(cells[a]?.f, f, a + " reference");
      saved(cells, a, expected[a], f !== null);
    }
    await verify(cells, data);
  });
}
export { snapshot, press, roundTrip };
