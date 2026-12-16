import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { preview } from "vite";

// Synthetic, XlsxWriter-authored workbook. Independent of the CWS writer.
// Contains one column chart, one textbox, 4 conditional rules, a custom footer,
// fit-to-one-page with implicit 1x1 dimensions, a comment and dropdown.
const fixture = new URL("./fixtures/excel-native-source.xlsx", import.meta.url);
const all = (node, name) => Array.from(node.getElementsByTagNameNS("*", name));
const first = (node, name) => all(node, name)[0];
const parse = (text) => new JSDOM(text, { contentType: "text/xml" }).window.document;
const part = async (z, path) => parse(await z.file(path).async("string"));
const cell = (sheet, addr) => all(sheet, "c").find((el) => el.getAttribute("r") === addr);
const value = (sheet, addr) => first(cell(sheet, addr), "v")?.textContent;
const standalone = (model) =>
  Buffer.from(
    '<script id="websheet-model" type="application/json">' +
      JSON.stringify(model).replace(/</g, "\\u003c") +
      "</script>",
  );

async function session(t) {
  const server = await preview({
    logLevel: "error",
    preview: { host: "127.0.0.1", port: 0 },
    build: { outDir: process.env.CWS_DIST_DIR || "dist" },
  });
  t.after(() => server.close());
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const p = await browser.newPage({ acceptDownloads: true, viewport: { width: 1420, height: 900 } });
  p.setDefaultTimeout(12000);
  const origin = "http://127.0.0.1:" + server.httpServer.address().port;
  const errors = [],
    prompts = [],
    downloads = [];
  let allow = true;
  p.on("pageerror", (e) => errors.push(e.message));
  p.on("dialog", async (d) => {
    prompts.push(d.message());
    await (allow ? d.accept() : d.dismiss());
  });
  p.on("download", (d) => downloads.push(d));
  await p.route(/^https?:/, (r) =>
    new URL(r.request().url()).origin === origin && r.request().method() === "GET" ? r.continue() : r.abort(),
  );
  await p.goto(origin);
  async function open(name, buffer) {
    await p.setInputFiles("#fileInput", {
      name,
      mimeType: name.endsWith(".html")
        ? "text/html"
        : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer,
    });
    await p.waitForFunction(
      (n) => document.title === n && document.querySelector(".sheet-tab.is-active")?.textContent === "Sales",
      name,
    );
  }
  async function edit(addr, text) {
    const box = p.locator("#selectedCellLabel");
    await box.click();
    await box.fill(addr);
    await box.press("Enter");
    await p.waitForFunction((a) => document.querySelector("#selectedCellLabel")?.textContent === a, addr);
    const input = p.locator("#formulaInput");
    await input.click();
    await input.fill(text);
    await input.press("Enter");
  }
  async function save(type = "xlsx", accept = true) {
    allow = accept;
    await p.click('[data-ribbon-tab="file"]');
    await p.click('#fileSideMenu [data-ribbon-command="save-as"]');
    await p.selectOption('[data-data-field="saveAsType"]', type);
    const done = accept ? p.waitForEvent("download") : p.waitForEvent("dialog");
    await p.click('[data-data-dialog-action="save-as-ok"]');
    const event = await done;
    if (accept) return readFile(await event.path());
    await p.waitForFunction(() => document.querySelector("#statusText")?.textContent.includes("キャンセル"));
  }
  const grid = (a) => p.locator('.sheet-cell[data-address="' + a + '"] .cell-content').textContent();
  return { p, open, edit, save, errors, prompts, downloads, grid };
}

async function inspect(bytes) {
  const z = await JSZip.loadAsync(bytes);
  const sheet = await part(z, "xl/worksheets/sheet1.xml");
  const styles = await part(z, "xl/styles.xml");
  const drawingPath = Object.keys(z.files).find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n));
  assert.ok(drawingPath, "Missing drawing");
  const drawing = await part(z, drawingPath);
  const charts = await Promise.all(
    Object.keys(z.files)
      .filter((n) => /^xl\/charts\/[^/]+\.xml$/.test(n))
      .map((n) => part(z, n)),
  );
  for (const name of Object.keys(z.files).filter((n) => n.endsWith(".rels"))) {
    const rels = await part(z, name);
    for (const rel of all(rels, "Relationship")) {
      if (rel.getAttribute("TargetMode") === "External") continue;
      const target = new URL(
        rel.getAttribute("Target"),
        "https://workbook/" + name.replace("_rels/", ""),
      ).pathname.slice(1);
      assert.ok(z.file(target), name + " -> " + target);
    }
  }
  assert.equal(first(sheet, "pageSetUpPr").getAttribute("fitToPage"), "1");
  assert.equal(first(sheet, "oddFooter").textContent, "&R&P");
  assert.equal(first(sheet, "pageSetup").getAttribute("orientation"), "landscape");
  assert.equal(all(sheet, "dataValidation").length, 1);
  assert.equal(all(sheet, "mergeCell").length, 1);
  const rules = all(sheet, "cfRule");
  assert.deepEqual(rules.map((r) => r.getAttribute("type")).sort(), [
    "cellIs",
    "colorScale",
    "dataBar",
    "iconSet",
  ]);
  const style = all(styles, "dxf")[
    +rules.find((r) => r.getAttribute("type") === "cellIs").getAttribute("dxfId")
  ];
  assert.ok(first(style, "fill"));
  assert.equal(all(drawing, "pic").length, 0);
  assert.equal(first(drawing, "t").textContent, "Review");
  return { sheet, drawing, charts, z };
}

test("XLSX → edit → HTML → XLSX → reopen keeps formulas, rules, editable objects and print settings", async (t) => {
  const { p, open, edit, save, prompts, errors, grid } = await session(t);
  await open("sample.xlsx", await readFile(fixture));
  assert.equal(await grid("B6"), "100");
  await p.keyboard.press("Control+p");
  await p.waitForSelector(".print-dialog-preview-paper");
  assert.equal(await p.locator('[data-print-margin="Footer"]').textContent(), "1");
  assert.equal(await p.locator('[data-print-margin="Header"]').textContent(), "Audit");
  await p.click('.print-dialog [data-data-dialog-action="cancel"]');
  const painted = async () =>
    p.evaluate(async () => {
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      const box = document.querySelector('.sheet-cell[data-address="B3"]').getBoundingClientRect();
      const colors = [];
      for (const canvas of document.querySelectorAll("#sheetHost canvas")) {
        const b = canvas.getBoundingClientRect();
        if (!b.width || !b.height) continue;
        const x = ((box.right - 10 - b.left) * canvas.width) / b.width;
        const y = ((box.top + 5 - b.top) * canvas.height) / b.height;
        const pixel = canvas.getContext("2d").getImageData(x, y, 1, 1).data;
        if (pixel[3]) colors.push([...pixel].slice(0, 3).join(","));
      }
      return colors;
    });
  const before = await painted();
  await edit("B3", "80");
  assert.equal(await grid("B6"), "160");
  const after = await painted();
  assert.ok(before.length && after.length);
  assert.notDeepEqual(before, after, "a data bar and cell color must update on the canvas");
  const html = await save("html");
  const model = JSON.parse(
    html.toString().match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
  const sheet = model.sheets[0];
  assert.equal(sheet.excelConditions[0].rules.length, 4);
  assert.equal(sheet.pageLayout.fitToWidth, "1");
  assert.equal(sheet.pageLayout.fitToHeight, "1");
  assert.ok(sheet.excelAnchors.length);
  await open("intermediate.html", html);
  const out = await save();
  const firstPass = await inspect(out);
  assert.equal(firstPass.charts.length, 1);
  assert.equal(value(firstPass.sheet, "B6"), "160");
  assert.equal(first(cell(firstPass.sheet, "B6"), "f").textContent, "SUM(B2:B5)");
  assert.deepEqual(
    all(first(firstPass.charts[0], "numCache"), "v").map((v) => v.textContent),
    ["10", "80", "30", "40"],
  );
  await open("reopened.xlsx", out);
  assert.equal(await grid("B6"), "160");
  const repeat = await inspect(await save());
  assert.equal(repeat.charts.length, 1);
  assert.equal(all(repeat.drawing, "sp").length, 1);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("CWS authored shapes, connector endpoints and live chart references survive repeated saves", async (t) => {
  const { open, save, edit, errors, prompts } = await session(t);
  await open("source.xlsx", await readFile(fixture));
  const html = await save("html");
  const model = JSON.parse(
    html.toString().match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
  const sheet = model.sheets[0];
  const shape = (id, type, text, row) => ({
    id,
    name: id,
    tl: { col: 3, row },
    ext: { width: 130, height: 45 },
    shape: { type, text, fillColor: "#AABBCC", outlineColor: "#113355", outlineWidth: 1 },
    src: "data:image/svg+xml,%3Csvg/%3E",
  });
  const connector = shape("route", "arrow", "", 19);
  connector.shape.connections = {
    start: { imageId: "start", site: "right" },
    end: { imageId: "finish", site: "left" },
  };
  connector.shape.lineEndArrow = true;
  connector.shape.points = { x1: 0, y1: 0.5, x2: 1, y2: 0.5 };
  const chart = {
    id: "chart",
    name: "CWS Chart",
    tl: { col: 8, row: 5 },
    ext: { width: 310, height: 200 },
    chart: {
      type: "line",
      title: "A & B",
      labels: ["A", "B", "A", "C"],
      labelsRef: "Sales!$A$2:$A$5",
      series: [{ name: "Amount", values: [10, 20, 30, 40], valuesRef: "Sales!$B$2:$B$5" }],
    },
  };
  sheet.inkStrokes = [
    {
      id: "ink1",
      tool: "pen",
      color: "#2563eb",
      width: 2,
      points: [
        { x: 100, y: 150 },
        { x: 185, y: 173 },
        { x: 205, y: 140 },
      ],
    },
  ];
  sheet.images.push(
    shape("start", "roundRect", "開始", 16),
    shape("finish", "diamond", "確認 & 完了", 22),
    connector,
    chart,
  );
  await open("new.html", standalone(model));
  await edit("B3", "60");
  for (const step of [1, 2]) {
    const bytes = await save();
    const { drawing, charts } = await inspect(bytes);
    const nv = all(drawing, "cNvPr");
    assert.equal(nv.length, new Set(nv.map((n) => n.getAttribute("id"))).size);
    assert.equal(all(drawing, "cxnSp").length, 1);
    assert.ok(first(drawing, "tailEnd"));
    assert.equal(all(first(drawing, "custGeom"), "lnTo").length, 2);
    for (const [tag, name] of [
      ["stCxn", "start"],
      ["endCxn", "finish"],
    ]) {
      assert.equal(
        first(drawing, tag).getAttribute("id"),
        nv.find((n) => n.getAttribute("name") === name).getAttribute("id"),
      );
    }
    assert.ok(all(drawing, "t").some((n) => n.textContent === "確認 & 完了"));
    assert.equal(charts.length, 2);
    const line = charts.find((c) => first(c, "lineChart"));
    assert.ok(all(line, "f").some((n) => n.textContent === "Sales!$B$2:$B$5"));
    assert.equal(all(first(line, "numCache"), "v")[1].textContent, "60");
    if (step === 1) await open("again.xlsx", bytes);
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("loss preflight cancels before download and never republishes a stale formula cache", async (t) => {
  const { open, edit, save, downloads, prompts, grid, errors } = await session(t);
  const z = await JSZip.loadAsync(await readFile(fixture));
  const key = "xl/worksheets/sheet1.xml";
  const text = await z.file(key).async("text");
  z.file(key, text.replace("<f>SUM(B2:B5)</f>", "<f>UNAVAILABLEFUNC(B2:B5)</f>"));
  await open("warning.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await edit("B3", "80");
  await save("xlsx", false);
  assert.equal(downloads.length, 0);
  assert.equal(await grid("B3"), "80");
  const { sheet } = await inspect(await save());
  assert.equal(prompts.length, 2);
  assert.match(prompts[0], /Sales!B6/);
  assert.equal(value(sheet, "B6"), undefined);
  assert.equal(first(cell(sheet, "B6"), "f").textContent, "UNAVAILABLEFUNC(B2:B5)");
  assert.deepEqual(errors, []);
});

test("unqualified totals use the formula owner, not the active tab, and unedited chart XML survives", async (t) => {
  const { open, save, errors, prompts } = await session(t);
  const source = await readFile(fixture);
  await open("chart.xlsx", source);
  const original = await JSZip.loadAsync(source);
  const saved = await JSZip.loadAsync(await save());
  const chart = Object.keys(saved.files).find((n) => /^xl\/charts\/chart.*xml$/.test(n));
  assert.equal(
    await saved.file(chart).async("string"),
    await original.file("xl/charts/chart1.xml").async("string"),
  );
  const tab = (name, value) => ({
    name,
    rowCount: 12,
    colCount: 6,
    images: [],
    cells: {
      "1:1": { row: 1, col: 1, raw: value },
      "2:1": { row: 2, col: 1, raw: 10 },
      "3:1": { row: 3, col: 1, formula: "=SUM(A1:A2)", cached: 0 },
      "4:1": { row: 4, col: 1, formula: "=SUM(Sales!A1:A2)", cached: 0 },
    },
  });
  await open("sheets.html", standalone({ sheets: [tab("Sales", 50), tab("Other", 80)] }));
  const out = await JSZip.loadAsync(await save());
  for (const [i, total] of [
    [1, "60"],
    [2, "90"],
  ]) {
    const body = await part(out, "xl/worksheets/sheet" + i + ".xml");
    assert.equal(value(body, "A3"), total);
    assert.equal(value(body, "A4"), "60");
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("manual breaks on both axes, original partial breaks and print names survive; clearing is respected", async (t) => {
  const { open, save, errors, prompts } = await session(t);
  const input = await JSZip.loadAsync(await readFile(fixture));
  const path = "xl/worksheets/sheet1.xml";
  const original = await input.file(path).async("string");
  const breaks =
    '<rowBreaks count="2" manualBreakCount="1"><brk id="6" min="1" max="5" man="1"/><brk id="13" max="16383"/></rowBreaks>' +
    '<colBreaks count="1" manualBreakCount="1"><brk id="4" max="1048575" man="1"/></colBreaks>';
  input.file(path, original.replace("</headerFooter>", "</headerFooter>" + breaks));
  await open("print.xlsx", await input.generateAsync({ type: "nodebuffer" }));
  const text = (await save("html")).toString();
  const model = JSON.parse(
    text.match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
  assert.deepEqual(model.sheets[0].pageLayout.pageBreaks, { rows: [7], cols: [5] });
  await open("same.html", standalone(model));
  const exported = await JSZip.loadAsync(await save());
  const sheet = await part(exported, path);
  assert.deepEqual(
    all(sheet, "brk").map((b) => b.getAttribute("id")),
    ["6", "13", "4"],
  );
  assert.equal(first(sheet, "brk").getAttribute("min"), "1");
  const names = all(await part(exported, "xl/workbook.xml"), "definedName");
  for (const [name, formula] of [
    ["_xlnm.Print_Area", "Sales!$A$1:$F$20"],
    ["_xlnm.Print_Titles", "Sales!$1:$1"],
  ]) {
    const found = names.filter((n) => n.getAttribute("name") === name);
    assert.deepEqual(
      found.map((n) => n.textContent),
      [formula],
    );
  }
  model.sheets[0].pageLayout.pageBreaks = { rows: [], cols: [] };
  await open("cleared.html", standalone(model));
  assert.equal(all(await part(await JSZip.loadAsync(await save()), path), "brk").length, 0);
  assert.deepEqual(prompts, []);
  assert.deepEqual(errors, []);
});

test("an unrelated edit preserves a picture crop, alt text and a usable media relationship", async (t) => {
  const { default: ExcelJS } = await import("exceljs");
  const { open, edit, save, errors, prompts } = await session(t);
  const book = new ExcelJS.Workbook();
  const worksheet = book.addWorksheet("Sales");
  worksheet.getCell("A1").value = "before";
  const png = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXgAAAABJRU5ErkJggg==",
    "base64",
  );
  const id = book.addImage({ buffer: png, extension: "png" });
  worksheet.addImage(id, { tl: { col: 3, row: 2 }, ext: { width: 120, height: 75 } });
  const input = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const path = "xl/drawings/drawing1.xml";
  const anchor = await input.file(path).async("string");
  input.file(
    path,
    anchor
      .replace("<xdr:cNvPr ", '<xdr:cNvPr descr="Portrait" ')
      .replace("<a:stretch>", '<a:srcRect l="5000" r="2000"/><a:stretch>'),
  );
  await open("original-picture.xlsx", await input.generateAsync({ type: "nodebuffer" }));
  await edit("A1", "after");
  for (let round = 0; round < 2; round++) {
    const data = await save();
    const output = await JSZip.loadAsync(data);
    const drawing = await part(output, path);
    assert.equal(all(drawing, "pic").length, 1);
    assert.equal(first(drawing, "cNvPr").getAttribute("descr"), "Portrait");
    assert.equal(first(drawing, "srcRect").getAttribute("l"), "5000");
    const rels = await part(output, "xl/drawings/_rels/drawing1.xml.rels");
    const rid = first(drawing, "blip").getAttributeNS(
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "embed",
    );
    const media = all(rels, "Relationship").find((n) => n.getAttribute("Id") === rid);
    const target = new URL(media.getAttribute("Target"), "https://book/" + path).pathname.slice(1);
    assert.deepEqual(await output.file(target).async("nodebuffer"), png);
    if (!round) await open("second-picture.xlsx", data);
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("an immediate paste uses the new range while the OS write is pending", async (t) => {
  const { p, open, grid, errors } = await session(t);
  await open("clipboard.xlsx", await readFile(fixture));
  await p.evaluate(() => {
    const defer = () => new Promise(resolve => { window.finishRangeWrite = resolve; });
    Object.defineProperty(navigator.clipboard, "write", { value: defer });
    Object.defineProperty(navigator.clipboard, "writeText", { value: defer });
  });
  const click = a => p.locator(`.sheet-cell[data-address="${a}"]`).click();
  await click("B2");
  await p.keyboard.press("ControlOrMeta+C");
  await p.waitForFunction(() => typeof window.finishRangeWrite === "function");
  await click("B3");
  await p.keyboard.press("ControlOrMeta+V");
  await p.evaluate(() => window.finishRangeWrite());
  assert.equal(await grid("B3"), "10");
  assert.equal(await grid("B6"), "90");
  await p.keyboard.press("ControlOrMeta+Z");
  assert.equal(await grid("B3"), "20");
  assert.equal(await grid("B6"), "100");
  assert.deepEqual(errors, []);
});
