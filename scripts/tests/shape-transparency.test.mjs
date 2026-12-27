import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { session } from "./helpers/excel-session.mjs";
import { parse, nodes, tick } from "./helpers/excel-object-scenarios.mjs";
const shape = (id, col, fillColor, outlineColor, extra = {}) => ({
  id,
  name: id,
  tl: { col, row: 4 },
  ext: { width: 130, height: 90 },
  src: "data:image/svg+xml,%3Csvg/%3E",
  shape: { type: "rect", text: id, fillColor, outlineColor, outlineWidth: 5, ...extra },
});
const modelOf = (bytes) =>
  JSON.parse(
    bytes.toString().match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
const drawing = (z) => z.file(/^xl\/drawings\/drawing\d+\.xml$/)[0];
const path = (id) => '.sheet-image[data-image-id="' + id + '"]';
async function setup(t, images) {
  const x = await session(t);
  const book = new ExcelJS.Workbook();
  book.addWorksheet("Sales").getCell("A1").value = "transparency";
  await x.open("start.xlsx", await book.xlsx.writeBuffer());
  const model = modelOf(await x.save("html"));
  model.sheets[0].images = images || [
    shape("Blue", 1, "#0033FF", "#FF0000"),
    shape("Green", 4, "rgba(0,165,30,0.25)", "#EE4400"),
  ];
  await x.open(
    "shapes.html",
    Buffer.from(
      '<script id="websheet-model" type="application/json">' +
        JSON.stringify(model).replace(/</g, "\\u003c") +
        "</script>",
    ),
  );
  x.p.setDefaultTimeout(5000);
  return x;
}
async function select(p, index = 0, multi = false) {
  await p
    .locator(".sheet-image")
    .nth(index)
    .click({ position: { x: 22, y: 22 }, modifiers: multi ? ["Control"] : [] });
  await tick(p);
}
async function pane(p) {
  await p
    .locator(".sheet-image-selection-frame")
    .first()
    .click({ button: "right", position: { x: 22, y: 22 } });
  await p.click('#cellContextMenu [data-cell-menu-action="object-format"]');
  await p.waitForSelector("#fillTransparencyRange");
  await tick(p);
}
async function value(p, id, v) {
  const el = p.locator("#" + id + "Transparency");
  await el.fill(String(v));
  await el.press("Enter");
  await tick(p);
}
async function pixel(p, index = 0) {
  return p
    .locator(".sheet-image img")
    .nth(index)
    .evaluate(async (img) => {
      await img.decode();
      const canvas = document.createElement("canvas");
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      const ctx = canvas.getContext("2d");
      ctx.drawImage(img, 0, 0);
      return [15, 0].map((x) => [...ctx.getImageData(x, 20, 1, 1).data]);
    });
}
async function alpha(p, index, fill, line) {
  const pixels = await pixel(p, index);
  for (const [k, v] of [fill, line].entries())
    assert.ok(
      Math.abs(pixels[k][3] - Math.round((255 * (100 - v)) / 100)) <= 2,
      JSON.stringify({ fill, line, pixels }),
    );
}
async function undo(p, redo = false) {
  await p.keyboard.press(redo ? "Control+y" : "Control+z");
  await tick(p);
}
test("Shape transparency • preview, cancel, range drag, one-step undo, numeric percent and independent channel", async (t) => {
  const { p, errors } = await setup(t);
  await select(p);
  await pane(p);
  await alpha(p, 0, 0, 0);
  await p.fill("#fillTransparency", "40");
  await alpha(p, 0, 40, 0);
  assert.equal(await p.inputValue("#fillTransparencyRange"), "40");
  await p.keyboard.press("Escape");
  await alpha(p, 0, 0, 0);
  const slider = p.locator("#fillTransparencyRange");
  const { x, y, width, height } = await slider.boundingBox();
  await p.mouse.move(x + 7, y + height / 2);
  await p.mouse.down();
  await p.mouse.move(x + width * 0.65, y + height / 2, { steps: 9 });
  const actual = Number(await p.inputValue("#fillTransparency"));
  assert.ok(actual >= 55 && actual < 76, actual);
  await alpha(p, 0, actual, 0);
  await p.mouse.up();
  await tick(p);
  await slider.blur();
  await undo(p);
  await alpha(p, 0, 0, 0);
  await undo(p, true);
  await alpha(p, 0, actual, 0);
  if (!(await p.locator("#fillTransparency").isVisible())) {
    await select(p);
    await pane(p);
  }
  await value(p, "outline", 23.5);
  await alpha(p, 0, actual, 23.5);
  await value(p, "fill", 100);
  await alpha(p, 0, 100, 23.5);
  await value(p, "fill", 0);
  await alpha(p, 0, 0, 23.5);
  await value(p, "outline", 101);
  await alpha(p, 0, 0, 23.5);
  assert.equal(await p.inputValue("#outlineTransparency"), "23.5");
  assert.deepEqual(errors, []);
});
test("Shape transparency • multi-select keeps pigments and history, HTML and Excel survive two saves", async (t) => {
  const x = await setup(t),
    p = x.p;
  await select(p);
  await select(p, 1, true);
  assert.equal(await p.locator(".sheet-image.is-selected").count(), 2);
  await pane(p);
  assert.equal(await p.inputValue("#fillTransparency"), "");
  await value(p, "fill", 60);
  await alpha(p, 0, 60, 0);
  await alpha(p, 1, 60, 0);
  await undo(p);
  await alpha(p, 0, 0, 0);
  await alpha(p, 1, 75, 0);
  await undo(p, true);
  await alpha(p, 0, 60, 0);
  await alpha(p, 1, 60, 0);
  if (await p.locator("#shapeFormatPane").count()) await p.click('[data-shape-format-pane-action="close"]');
  await select(p);
  await pane(p);
  await value(p, "outline", 15);
  await p.click('[data-shape-format-pane-action="close"]');
  for (const ext of ["html", "xlsx", "xlsx", "html"]) {
    const bytes = await x.save(ext);
    if (ext === "xlsx") {
      const z = await JSZip.loadAsync(bytes),
        doc = parse(await drawing(z).async("string"));
      const shapes = nodes(doc, "sp");
      assert.equal(shapes.length, 2);
      assert.deepEqual(
        nodes(shapes[0], "alpha").map((n) => n.getAttribute("val")),
        ["40000", "85000"],
      );
      assert.deepEqual(
        nodes(shapes[1], "alpha").map((n) => n.getAttribute("val")),
        ["40000"],
      );
      assert.deepEqual(
        shapes.map((s) => nodes(s, "srgbClr")[0].getAttribute("val").toUpperCase()),
        ["0033FF", "00A51E"],
      );
    }
    await x.open("again." + ext, bytes);
    await tick(p);
    await alpha(p, 0, 60, 15);
    await alpha(p, 1, 60, 0);
  }
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("Shape transparency • retain native theme and line details, recolor without resetting alpha", async (t) => {
  const x = await setup(t, [shape("Theme", 1, "#0033FF", "#FF0000")]),
    p = x.p;
  const z = await JSZip.loadAsync(await x.save());
  const orig = await drawing(z).async("text");
  const xml = orig
    .replace(
      /<a:srgbClr val="0033ff"[^>]*><\/a:srgbClr>|<a:srgbClr val="0033ff"\s*\/>/i,
      '<a:schemeClr val="accent1"><a:tint val="75000"/><a:alpha val="62000"/></a:schemeClr>',
    )
    .replace("<a:ln ", '<a:ln cap="sq" ');
  assert.match(xml, /accent1/);
  z.file(drawing(z).name, xml);
  await x.open("theme.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await select(p);
  await pane(p);
  assert.equal(await p.inputValue("#fillTransparency"), "38");
  await value(p, "fill", 25);
  await value(p, "outline", 100);
  await alpha(p, 0, 25, 100);
  await p.click('[data-shape-format-pane-action="close"]');
  const bytes = await x.save();
  const out = await JSZip.loadAsync(bytes),
    root = parse(await drawing(out).async("text"));
  assert.equal(nodes(root, "schemeClr")[0]?.getAttribute("val"), "accent1");
  assert.equal(nodes(root, "tint")[0]?.getAttribute("val"), "75000");
  assert.equal(nodes(root, "ln")[0]?.getAttribute("cap"), "sq");
  assert.deepEqual(
    nodes(root, "alpha").map((a) => a.getAttribute("val")),
    ["75000", "0"],
  );
  await x.open("edited.xlsx", bytes);
  await select(p);
  await pane(p);
  await alpha(p, 0, 25, 100);
  assert.equal(await p.inputValue('[data-shape-format-pane-field="outlineColor"]'), "#ff0000");
  await p.locator('[data-shape-format-pane-field="outlineColor"]').evaluate((c) => {
    c.value = "#228866";
    c.dispatchEvent(new Event("input", { bubbles: true }));
    c.dispatchEvent(new Event("change", { bubbles: true }));
  });
  await value(p, "outline", 0);
  await alpha(p, 0, 25, 0);
  assert.deepEqual((await pixel(p))[1], [34, 136, 102, 255]);
  await p.click('[data-shape-format-pane-action="close"]');
  const updated = await JSZip.loadAsync(await x.save());
  const line = nodes(parse(await drawing(updated).async("text")), "ln")[0];
  assert.equal(line.getAttribute("cap"), "sq");
  assert.equal(nodes(line, "alpha").length, 0);
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("Shape transparency • no fill, gradient stops, patterns and independent line connectors", async (t) => {
  const x = await setup(t, [
      shape("Empty", 1, "none", "#770000"),
      shape("Gradient", 3, "#0033FF", "#770000", {
        fillGradient: {
          type: "linear",
          angle: 30,
          stops: [
            { pos: 0, color: "#DD4400" },
            { pos: 1, color: "#334455" },
          ],
        },
      }),
      shape("Pattern", 5, "#FFFFFF", "none", {
        fillPattern: { preset: "pct20", foreground: "#114488", background: "#FFFFFF" },
      }),
      shape("Line", 7, "none", "#CC3300", {
        type: "line",
        text: "",
        lineEndArrow: true,
        points: { x1: 0, y1: 0.5, x2: 1, y2: 0.5 },
      }),
    ]),
    p = x.p;
  await select(p);
  await pane(p);
  assert.ok(await p.isDisabled("#fillTransparency"));
  assert.ok(await p.isDisabled("#fillTransparencyRange"));
  await p.click('[data-shape-format-pane-action="close"]');
  await select(p, 1);
  await pane(p);
  await value(p, "fill", 35);
  await alpha(p, 1, 35, 0);
  await p.click('[data-shape-format-pane-action="close"]');
  await select(p, 2);
  await pane(p);
  assert.ok(await p.isDisabled("#outlineTransparency"));
  await value(p, "fill", 55);
  await p.click('[data-shape-format-pane-action="close"]');
  const box = await p.locator(".sheet-image").nth(3).boundingBox();
  await p.mouse.click(box.x + box.width * 0.4, box.y + box.height * 0.5, { button: "right" });
  await p.click('#cellContextMenu [data-cell-menu-action="object-format"]');
  assert.ok(await p.isDisabled("#fillTransparency"));
  await value(p, "outline", 80);
  await p.click('[data-shape-format-pane-action="close"]');
  for (const n of [0, 1]) {
    const bytes = await x.save(),
      z = await JSZip.loadAsync(bytes);
    const root = parse(await drawing(z).async("text"));
    const alphas = (name) => nodes(nodes(root, name)[0], "alpha").map((a) => a.getAttribute("val"));
    assert.deepEqual(alphas("gradFill"), ["65000", "65000"]);
    assert.deepEqual(alphas("pattFill"), ["45000", "45000"]);
    assert.deepEqual(alphas("cxnSp"), ["20000"]);
    await x.open("layers" + n + ".xlsx", bytes);
    await alpha(p, 1, 35, 0);
  }
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
