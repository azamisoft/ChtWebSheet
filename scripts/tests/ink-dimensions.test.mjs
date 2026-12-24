import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import { cell, nodes, parse, structure, tick } from "./helpers/excel-object-scenarios.mjs";
import { draw, offset } from "./helpers/ink.mjs";

async function setup(t, { rtl = false, grouped = false } = {}) {
  const x = await session(t);
  const book = new ExcelJS.Workbook();
  for (const name of grouped ? ["Sales", "Archive"] : ["Sales"]) {
    const sheet = book.addWorksheet(name);
    if (rtl) sheet.views = [{ rightToLeft: true }];
    sheet.getCell("A1").value = "fixed";
    sheet.getCell("B2").value = "Long content for column auto-fit";
    sheet.getCell("A2").value = "one\ntwo\nthree";
    sheet.getCell("A2").alignment = { wrapText: true };
    sheet.getCell("F9").value = "target";
    sheet.getCell("G10").value = "fragment";
    sheet.getCell("K18").value = "end";
  }
  await x.open("notes.xlsx", await book.xlsx.writeBuffer());
  return x;
}

function track(p, kind, n) {
  return p.locator("." + kind + "-header[data-" + (kind === "row" ? "row" : "col") + '="' + n + '"]');
}

async function menu(p, kind, n, action, size) {
  await track(p, kind, n).click({ button: "right" });
  await p.click('#cellContextMenu [data-cell-menu-action="' + action + '"]');
  if (size != null) {
    const input = p.locator("#headerSizeDialog [data-header-size-input]");
    await input.fill(String(size));
    await input.press("Enter");
  }
  await tick(p);
}

async function drag(p, kind, n, delta) {
  const handle = track(p, kind, n).locator("." + kind + "-resize-handle");
  const rect = await handle.boundingBox();
  const x = Math.floor(rect.x + rect.width / 2);
  const y = Math.floor(rect.y + rect.height / 2);
  await p.mouse.move(x, y);
  await p.mouse.down();
  await p.mouse.move(x + (kind === "column" ? delta : 0), y + (kind === "row" ? delta : 0), { steps: 4 });
  await tick(p);
}

// Check every SVG vertex relative to the cell, not just the bounding rectangle.
async function pathAt(p, address, index = 0) {
  await tick(p);
  const box = await p.locator(cell(address)).first().boundingBox();
  return p
    .locator(".sheet-ink-stroke")
    .nth(index)
    .evaluate((path, box) => {
      const matrix = path.getScreenCTM();
      const points = path
        .getAttribute("d")
        .match(/-?[\d.]+/g)
        .map(Number);
      const result = [];
      for (let i = 0; i < points.length; i += 2) {
        const point = new DOMPoint(points[i], points[i + 1]).matrixTransform(matrix);
        result.push([Math.round(point.x - box.x), Math.round(point.y - box.y)]);
      }
      return result;
    }, box);
}

async function excelMarkers(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const drawing = parse(await zip.file(/^xl\/drawings\/drawing\d+\.xml$/)[0].async("text"));
  return nodes(drawing, "from").map((from) =>
    ["col", "row", "colOff", "rowOff"].map((k) => +nodes(from, k)[0].textContent),
  );
}

const savedModel = (bytes) =>
  JSON.parse(
    bytes.toString().match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );

for (const kind of ["row", "column"]) {
  const row = kind === "row";
  const axis = row ? "y" : "x";
  const sizeAction = row ? "row-height" : "column-width";
  const position = async (p) => {
    await tick(p);
    const target = await p.locator(cell("F9")).first().boundingBox();
    const origin = await p.locator(cell("A1")).first().boundingBox();
    return Math.round(target[axis] - origin[axis]);
  };

  test("Ink follows single and multi-" + kind + " previews, cancel, release and history", async (t) => {
    const { p, errors, open, save } = await setup(t);
    await draw(p, "A1", "highlighter");
    await draw(p, "F9", "pen", true);
    const fixed = await pathAt(p, "A1");
    const path = await pathAt(p, "F9", 1);
    const start = await position(p);
    const inkPoint = () =>
      p.evaluate(
        (axis) =>
          window.ChtWebSheetAgentRuntime.operations.captureTaskWorkbook().sheets[0].inkStrokes[1].points[0][
            axis
          ],
        axis,
      );
    const initialPoint = await inkPoint();
    const check = async (delta) => {
      assert.equal(await position(p), start + delta);
      assert.equal(await inkPoint(), initialPoint + delta);
      assert.deepEqual(await pathAt(p, "F9", 1), path);
      assert.deepEqual(await pathAt(p, "A1"), fixed);
    };
    await track(p, kind, 2).click();
    await drag(p, kind, 2, 11);
    await check(11);
    await p.mouse.up();
    await check(11);
    await p.keyboard.press("Control+z");
    await check(0);
    await track(p, kind, 2).click();
    await track(p, kind, 4).click({ modifiers: ["Shift"] });
    await drag(p, kind, 4, 20);
    await check(20);
    await p.keyboard.press("Escape");
    await p.mouse.up();
    await check(0);
    await drag(p, kind, 4, 20);
    await check(20);
    await p.mouse.up();
    await check(60);
    await p.keyboard.press("Control+z");
    await check(0);
    await p.keyboard.press("Control+y");
    await check(60);
    await open("again.html", await save("html"));
    await check(60);
    await structure(p, "B2", "insert", "entire-" + kind);
    assert.deepEqual(await pathAt(p, row ? "F10" : "G9", 1), path);
    assert.deepEqual(errors, []);
  });

  test("Ink follows " + kind + " size dialog, auto-fit, hide and unhide without drift", async (t) => {
    const { p, errors, open, save } = await setup(t);
    await draw(p, "F9", "pencil", true);
    const path = await pathAt(p, "F9");
    const marker = await excelMarkers(await save());
    assert.deepEqual(marker[0].slice(0, 2), [5, 8]);
    await p.click('[data-ribbon-tab="home"]');
    await track(p, kind, 2).click();
    await menu(p, kind, 2, sizeAction, row ? 90 : 120);
    const manual = await position(p);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await track(p, kind, 2)
      .locator("." + kind + "-resize-handle")
      .dblclick();
    const fitted = await position(p);
    assert.notEqual(fitted, manual);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await p.keyboard.press("Control+z");
    assert.equal(await position(p), manual);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await p.keyboard.press("Control+y");
    assert.equal(await position(p), fitted);
    await track(p, kind, 2).click();
    await menu(p, kind, 2, "hide-" + kind);
    const hidden = await position(p);
    assert.ok(hidden < fitted);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await p.keyboard.press("Control+z");
    assert.equal(await position(p), fitted);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await p.keyboard.press("Control+y");
    assert.equal(await position(p), hidden);
    const html = await save("html");
    await open("hidden.html", html);
    assert.deepEqual(await pathAt(p, "F9"), path);
    await track(p, kind, 1).click();
    await track(p, kind, 3).click({ modifiers: ["Shift"] });
    await menu(p, kind, 3, "unhide-" + kind);
    assert.equal(await position(p), fitted);
    assert.deepEqual(await pathAt(p, "F9"), path);
    assert.deepEqual(await excelMarkers(await save()), marker);
    assert.deepEqual(errors, []);
  });

  test("Ink keeps a hidden anchor " + kind + " across save, insert and restore", async (t) => {
    const { p, errors, open, save } = await setup(t);
    await draw(p, "F9");
    const path = await pathAt(p, "F9");
    const n = row ? 9 : 6;
    const marker = await excelMarkers(await save());
    await p.click('[data-ribbon-tab="home"]');
    await track(p, kind, n).click();
    await menu(p, kind, n, "hide-" + kind);
    assert.deepEqual(await excelMarkers(await save()), marker);
    await open("hidden-anchor.html", await save("html"));
    await structure(p, "B2", "insert", "entire-" + kind);
    await track(p, kind, n).click();
    await track(p, kind, n + 2).click({ modifiers: ["Shift"] });
    await menu(p, kind, n + 2, "unhide-" + kind);
    assert.deepEqual(await pathAt(p, row ? "F10" : "G9"), path);
    assert.deepEqual(errors, []);
  });
}

test("Legacy pixel paths acquire cell anchors and stay rigid when their own cell shrinks", async (t) => {
  const { p, open, save, errors } = await setup(t);
  await draw(p, "F9", "pen", true);
  const path = await pathAt(p, "F9");
  const model = savedModel(await save("html"));
  const stroke = model.sheets[0].inkStrokes[0];
  delete stroke.cellAnchor;
  await open(
    "legacy.html",
    Buffer.from('<script id="websheet-model" type="application/json">' + JSON.stringify(model) + "</script>"),
  );
  for (const [kind, n, size] of [
    ["column", 6, 16],
    ["row", 9, 8],
    ["column", 2, 95],
    ["row", 2, 52],
  ]) {
    await track(p, kind, n).click();
    await menu(p, kind, n, kind === "column" ? "column-width" : "row-height", size);
    assert.deepEqual(await pathAt(p, "F9"), path);
  }
  const bytes = await save("html");
  const saved = savedModel(bytes).sheets[0].inkStrokes[0];
  assert.deepEqual([saved.cellAnchor.row, saved.cellAnchor.col], [9, 6]);
  assert.notDeepEqual(saved.points, stroke.points);
  await open("new.html", bytes);
  assert.deepEqual(await pathAt(p, "F9"), path);
  assert.deepEqual(errors, []);
});

test("Ink on grouped sheets follows each sheet's own geometry on resize and undo", async (t) => {
  const { p, errors } = await setup(t, { grouped: true });
  const second = '.sheet-tab[data-sheet-index="1"]';
  await draw(p, "F9");
  const a = await pathAt(p, "F9");
  await p.click(second);
  await track(p, "column", 2).click();
  await menu(p, "column", 2, "column-width", 119);
  await draw(p, "F9", "pencil");
  const b = await pathAt(p, "F9");
  await p.click('.sheet-tab[data-sheet-index="0"]');
  await p.click(second, { modifiers: ["Meta"] });
  await track(p, "column", 2).click();
  await drag(p, "column", 2, 17);
  await p.mouse.up();
  assert.deepEqual(await pathAt(p, "F9"), a);
  await p.click(second);
  assert.deepEqual(await pathAt(p, "F9"), b);
  await p.keyboard.press("Control+z");
  await p.click(second);
  assert.deepEqual(await pathAt(p, "F9"), b);
  assert.deepEqual(errors, []);
});

test("Ink uses the logical leading edge on a right-to-left worksheet", async (t) => {
  const { p, errors, save, open } = await setup(t, { rtl: true });
  await draw(p, "F9");
  const before = await offset(p, "F9");
  await track(p, "column", 2).click();
  await menu(p, "column", 2, "column-width", 150);
  assert.deepEqual(await offset(p, "F9"), before);
  const html = await save("html");
  const anchor = savedModel(html).sheets[0].inkStrokes[0].cellAnchor;
  assert.deepEqual([anchor.row, anchor.col], [9, 6]);
  await open("rtl.html", html);
  assert.deepEqual(await offset(p, "F9"), before);
  assert.deepEqual(errors, []);
});

test("Excel reopens the moved path as an anchored freeform with its size intact", async (t) => {
  const { p, errors, save, open } = await setup(t);
  await draw(p, "F9", "pen", true);
  const before = await offset(p, "F9");
  for (const [kind, size] of [
    ["column", 118],
    ["row", 49],
  ]) {
    await track(p, kind, 2).click();
    await menu(p, kind, 2, kind === "column" ? "column-width" : "row-height", size);
  }
  const xlsx = await save();
  assert.deepEqual((await excelMarkers(xlsx))[0].slice(0, 2), [5, 8]);
  await open("reopened.xlsx", xlsx);
  const check = async () => {
    await tick(p);
    const target = await p.locator(cell("F9")).first().boundingBox();
    const shape = await p.locator(".sheet-image.sheet-shape").first().boundingBox();
    const actual = [shape.x - target.x, shape.y - target.y, shape.width, shape.height];
    // Excel's freeform box also contains the line's half-width on each side.
    assert.ok(
      actual.every((v, i) => Math.abs(v - before[i]) <= 3),
      JSON.stringify({ actual, before }),
    );
  };
  await check();
  await track(p, "row", 2).click();
  await menu(p, "row", 2, "row-height", 25);
  await check();
  assert.deepEqual(errors, []);
});

test("The point eraser hits the translated path and reanchors both fragments", async (t) => {
  const { p, save, open, errors } = await setup(t);
  await draw(p, "F9", "pen", true);
  await track(p, "row", 2).click();
  await menu(p, "row", 2, "row-height", 70);
  await p.click('[data-ribbon-tab="draw"]');
  await p
    .locator('[data-ribbon-command="draw-eraser"] :is(.ribbon-inline-chevron,.ribbon-command-caret)')
    .first()
    .click();
  await p.click('[data-ribbon-ink-eraser-choice="small"]');
  const point = await p.locator(".sheet-ink-stroke").evaluate((path) => {
    const point = path.getPointAtLength(path.getTotalLength() * 0.55).matrixTransform(path.getScreenCTM());
    return [point.x, point.y];
  });
  await p.mouse.click(...point);
  await p.click('[data-ribbon-command="draw-select"]');
  await p.click('[data-ribbon-tab="home"]');
  await tick(p);
  assert.equal(await p.locator(".sheet-ink-stroke").count(), 2);
  const a = await pathAt(p, "F9");
  const b = await pathAt(p, "G10", 1);
  await track(p, "column", 6).click();
  await menu(p, "column", 6, "column-width", 133);
  assert.deepEqual(await pathAt(p, "F9"), a);
  assert.deepEqual(await pathAt(p, "G10", 1), b);
  await open("split.html", await save("html"));
  assert.deepEqual(await pathAt(p, "F9"), a);
  assert.deepEqual(await pathAt(p, "G10", 1), b);
  assert.deepEqual(errors, []);
});
