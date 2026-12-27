import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";

const parser = new new JSDOM("").window.DOMParser();
export const parse = (text) => {
  const document = parser.parseFromString(text, "application/xml");
  assert.ok(!document.querySelector("parsererror"));
  return document;
};
export const nodes = (root, name) => [...root.getElementsByTagNameNS("*", name)];
export const fixture = (name) =>
  readFile(new URL("../fixtures/excel-objects/" + name + ".xlsx", import.meta.url));
export const cell = (a) => '.sheet-cell[data-address="' + a + '"]';
export const tick = (p) =>
  p.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));

export async function structure(p, address, how, axis) {
  await p.locator(cell(address)).first().click();
  await p.click('[data-ribbon-tab="home"]');
  await p.click('[data-ribbon-command="' + how + '-cells"]');
  const dialog = p.locator("#cellStructureDialog");
  await dialog.locator('input[value="' + axis + '"]').check();
  await dialog.locator('[data-cell-structure-action="ok"]').click();
  await dialog.waitFor({ state: "hidden" });
  await tick(p);
}

export async function action(x, file, op) {
  const { p, edit, open, save } = x;
  const click = (s) => p.locator(s).first().click();
  if (op === "html") await open(file + "-saved.html", await save("html"));
  if (op === "edit") await edit("K15", "hello");
  if (op === "price") await edit("B5", "123");
  if (op === "unlock") await edit("B2", "77");
  if (["row", "post", "cvalid", "valrow", "undo"].includes(op))
    await structure(p, file === "filters" ? "A5" : "A4", "insert", "entire-row");
  if (op === "col") await structure(p, "B2", "insert", "entire-column");
  if (op === "del") await structure(p, "A3", "delete", "entire-row");
  if (op === "delcol") await structure(p, "B2", "delete", "entire-column");
  if (op === "undo") await p.keyboard.press("Control+z");
  if (op === "name" || op === "dup") {
    await p.locator(".sheet-tab.is-active").click({ button: "right" });
    if (op === "name") {
      await click('#sheetTabContextMenu [data-sheet-menu-action="rename"]');
      const input = p.locator(".sheet-tab-rename-input");
      await input.fill("Q4 Sales");
      await input.press("Enter");
    } else {
      await click('#sheetTabContextMenu [data-sheet-menu-action="move-copy"]');
      await p.locator('[data-data-field="sheetMoveBeforeIndex"]').selectOption("__end");
      await p.locator('[data-data-field="sheetMoveCreateCopy"]').check();
      await click('[data-data-dialog="sheet-move-copy"] [data-data-dialog-action="ok"]');
    }
  }
  if (op === "cut") {
    await p.context().grantPermissions(["clipboard-read", "clipboard-write"]);
    await click(cell("E9"));
    await p.keyboard.press("Control+x");
    const box = p.locator("#selectedCellLabel");
    await box.click();
    await box.fill("F10");
    await box.press("Enter");
    await tick(p);
    await p.keyboard.press("Control+v");
    await p.waitForFunction((s) => document.querySelector(s)?.textContent?.match(/123|9,100/), cell("F10"));
  }
  const invalid = { invalid: "C3", bad: "B4", post: "C4", cvalid: "C5", list: "D3" }[op];
  if (invalid) {
    await edit(invalid, op === "list" ? "XX" : "-11");
    await rejectInput(
      p,
      file === "customval"
        ? "Quantity too small"
        : { bad: "Positive", list: "Region required" }[op] || "Invalid",
    );
  }
  if (op === "abort") {
    // A normal save now retains the chart sheet. Corrupt just one outgoing
    // relationship to keep testing the real pre-download loss guard.
    if (file === "chartonly") await p.evaluate(() => {
      const serialize = XMLSerializer.prototype.serializeToString;
      XMLSerializer.prototype.serializeToString = function (node) {
        const text = serialize.call(this, node);
        if (node.localName !== "chartsheet") return text;
        XMLSerializer.prototype.serializeToString = serialize;
        return text.replace(/(<drawing[^>]*r:id=")[^"]+/, "$1missing");
      };
    });
    await save("xlsx", false);
    assert.equal(x.downloads.length, 0);
  }
  await tick(p);
}

export async function rejectInput(p, reason) {
  const button = p.locator('[data-message-box-result="cancel"]');
  await button.waitFor({ timeout: 4000 });
  assert.ok((await p.locator("#messageBoxText").innerText()).includes(reason));
  await button.click();
  await tick(p);
}

export async function screen(p) {
  return p.evaluate(() =>
    Object.fromEntries(
      ["C3", "C4", "B4", "D3", "F10", "A5", "B2", "B5", "C2", "C5", "D5", "E5", "E9", "E10", "F9", "A12"].map(
        (a) => [
          a,
          document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent,
        ],
      ),
    ),
  );
}

export async function printPDF(p, file, op) {
  const plate = file === "plate",
    multi = file === "areas";
  const report = ["core", "areas", "print"].includes(file);
  await p.keyboard.press("Control+p");
  const preview = p.locator(".print-dialog-preview-paper").first();
  await preview.waitFor();
  if (plate) await checkPicture(preview, ".print-dialog-preview-printable");
  await p.evaluate(() => {
    window.printCalled = false;
    window.print = () => {
      window.printCalled = true;
    };
  });
  await p.click('[data-data-dialog-action="print-now"]');
  await p.waitForFunction(() => window.printCalled);
  const paper = p.locator("#workbookPrintSurface .workbook-print-page");
  const pages = await paper.evaluateAll((els) =>
    els.map((el) => {
      const d = el.querySelector("[data-print-range-top]").dataset;
      return {
        left: +d.printRangeLeft,
        right: +d.printRangeRight,
        bottom: +d.printRangeBottom,
        header: el.querySelector('[data-print-margin="Header"]')?.textContent,
      };
    }),
  );
  if (report) {
    assert.equal(pages.length, multi ? 7 : 6);
    assert.equal(Math.max(...pages.map((pg) => pg.bottom)), op === "row" ? 13 : 12);
    assert.equal(Math.max(...pages.map((pg) => pg.right)), op === "col" ? 11 : 10);
    if (multi)
      assert.deepEqual(
        pages.map((pg) => pg.left),
        [1, 5, 1, 5, 8, 8, 8],
      );
    for (const [i, pg] of pages.entries()) assert.ok(pg.header.endsWith(i + 1 + " / " + pages.length));
  }
  if (plate) {
    assert.equal(pages.length, 1);
    await p.emulateMedia({ media: "print" });
    try {
      await checkPicture(paper, ".workbook-print-page-printable");
    } finally {
      await p.emulateMedia({ media: null });
    }
  }
  const pdf = await p.pdf({ printBackground: true, preferCSSPageSize: true });
  const job = getDocument({ data: new Uint8Array(pdf), useSystemFonts: true, isEvalSupported: false });
  try {
    const doc = await job.promise;
    assert.equal(doc.numPages, pages.length);
    if (plate) await checkLogo(doc);
    const texts = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      const content = await page.getTextContent();
      texts.push(
        content.items
          .map((item) => item.str)
          .join("")
          .replace(/\s/g, ""),
      );
    }
    const text = texts.join("");
    const required = report
      ? ["end-row", "end-col", "350", "9,100"]
      : file === "foot"
        ? ["signature", "Tail"]
        : plate
          ? ["Report", "Tail", "456"]
          : ["Tail", "SKU6", "456"];
    for (const word of required) assert.ok(text.includes(word), file + " PDF missing " + word);
    if (multi) {
      assert.ok(texts.slice(0, 4).join("").includes("9,100"));
      assert.ok(texts.slice(4).join("").includes("350"));
      assert.ok(texts.at(-1).includes("end-col"));
    }
    if (plate) assert.match(pdf.toString("latin1"), /\/Subtype\s*\/Image\b/);
  } finally {
    await job.destroy();
    await p.evaluate(() => window.dispatchEvent(new Event("afterprint")));
  }
}

export async function verifyPackage(data, file, op) {
  const zip = await JSZip.loadAsync(data);
  const part = (name) => zip.file(name).async("string");
  const read = async (name) => parse(await part(name));
  const book = await read("xl/workbook.xml");
  const main = await read("xl/worksheets/sheet1.xml");
  const review = await read("xl/worksheets/sheet3.xml");
  const name = op === "name" ? "Q4 Sales" : "Sales";
  const shifted = ["row", "post", "valrow", "cvalid"].includes(op);
  const delta = shifted ? 1 : op === "del" ? -1 : 0;
  const col = op === "col";
  const names = nodes(book, "sheet").map((n) => n.getAttribute("name"));
  assert.deepEqual(names, [name, "Rates", "Review", ...(file === "chartonly" ? ["Report"] : []), ...(op === "dup" ? ["Sales (2)"] : [])]);
  if (file === "chartonly") {
    const rels = await read("xl/_rels/workbook.xml.rels");
    const link = nodes(rels, "Relationship").find(n => n.getAttribute("Type").endsWith("/chartsheet"));
    assert.equal(link.getAttribute("Id"), nodes(book, "sheet")[3].getAttribute("r:id"));
    const chart = await read("xl/" + link.getAttribute("Target"));
    assert.equal(chart.documentElement.localName, "chartsheet");
    assert.equal(nodes(chart, "drawing").length, 1);
  }
  const raw = (ref) => main.querySelector('c[r="' + ref + '"] v')?.textContent;
  const simple = (ref) => ref.replaceAll("$", "").replaceAll("'", "");
  const defined = (key, owner = "0") =>
    nodes(book, "definedName").find(
      (n) => n.getAttribute("localSheetId") === owner && n.getAttribute("name") === key,
    )?.textContent;
  if (op === "price") assert.equal(+raw("B5"), 123);
  if (op === "unlock") assert.equal(+raw("B2"), 77);
  if (op === "edit" && file !== "security") assert.ok(main.querySelector('c[r="K15"]'));
  const report = ["areas", "core", "print", "all", "local"].includes(file);
  const area = defined("_xlnm.Print_Area");
  if (report) {
    const expected =
      file === "areas"
        ? name + "!A1:E" + (9 + delta) + "," + name + "!H2:J" + (12 + delta)
        : name + "!A1:" + (col ? "K" : "J") + (12 + delta);
    assert.equal(simple(area), expected);
    assert.deepEqual(simple(defined("_xlnm.Print_Titles")).split(",").sort(), [name + "!1:1", name + "!A:A"]);
    const breaks = (tag) => nodes(main.querySelector(tag), "brk").map((n) => +n.getAttribute("id"));
    assert.deepEqual(breaks("rowBreaks"), [5 + delta, 10 + delta]);
    assert.deepEqual(breaks("colBreaks"), [col ? 5 : 4]);
    if (op === "dup") assert.equal(simple(defined("_xlnm.Print_Area", "3")), "Sales (2)!A1:J12");
  }
  if (["all", "core", "objects", "local"].includes(file)) {
    const targets = nodes(review, "hyperlink").map((n) => [
      n.getAttribute("ref"),
      simple(n.getAttribute("location")),
    ]);
    const total = op === "cut" ? "F10" : (col ? "F" : "E") + (9 + delta);
    assert.deepEqual(targets, [
      ["A8", name + "!A" + (5 + delta)],
      ["B8", name + "!" + total],
    ]);
    assert.equal(+raw(total), op === "del" ? 5500 : 9100);
    assert.match(await part("xl/worksheets/_rels/sheet1.xml.rels"), /https:\/\/example.org\//);
    assert.ok(nodes(main, "hyperlink").some((n) => n.getAttribute("tooltip") === "See source"));
  }
  if (["all", "objects", "chart"].includes(file)) {
    const line = nodes(main, "sparkline")[0];
    const c = col ? "C" : "B";
    assert.equal(nodes(line, "sqref")[0].textContent, (col ? "H" : "G") + (9 + delta));
    assert.equal(simple(nodes(line, "f")[0].textContent), name + "!" + c + "2:" + c + (7 + delta));
    const chart = await zip.file(/^xl\/charts\/chart\d+(?:_\d+)?\.xml$/)[0].async("string");
    const series = col ? "F" : "E";
    assert.ok(
      nodes(parse(chart), "f")
        .map((n) => simple(n.textContent))
        .includes(name + "!" + series + "2:" + series + (7 + delta)),
    );
    assert.ok(zip.file(/^xl\/media\/.*png$/i).length);
  }
  if (["valid", "customval", "core", "rules", "local", "all"].includes(file)) {
    const letters = file === "valid" ? "BCD" : col ? "DE" : op === "delcol" ? "BC" : "CD";
    const rules = nodes(main, "dataValidation");
    assert.deepEqual(
      rules.map((n) => n.getAttribute("sqref")).sort(),
      [...letters].map((c) => c + "2:" + c + (7 + delta)),
    );
    if (file === "customval")
      assert.equal(main.querySelector("dataValidation[type=custom] formula1").textContent, "C2>=$J$2");
    if (op === "post") assert.equal(raw("C4"), undefined);
    assert.notEqual(raw("C5"), "-11");
  }
  if (file === "props") {
    const core = await read("docProps/core.xml"),
      app = await read("docProps/app.xml");
    for (const [key, value] of Object.entries({
      title: "Travel summary",
      subject: "Sales Q4",
      creator: "Demo writer",
      keywords: "Sales",
      description: "Not published",
      category: "Expense",
      Company: "Acme",
      Manager: "Manager",
    }))
      assert.equal(nodes(core, key)[0]?.textContent ?? nodes(app, key)[0]?.textContent, value, key);
    const custom = await read("docProps/custom.xml");
    assert.equal(custom.querySelector('[name="Classification"]').textContent, "Approved");
    assert.equal(custom.querySelector('[name="Limit"]').textContent, "990");
  }
  if (file === "plate") {
    assert.equal(simple(area), "Sales!A1:J" + (10 + delta));
    assert.equal(simple(defined("_xlnm.Print_Titles")), "Sales!1:2");
    assert.equal(main.querySelector("oddHeader").textContent, "&L&G&CReport&R&P");
    const original = await JSZip.loadAsync(await fixture(file));
    const image = zip.file(/^xl\/media\/.*png$/i);
    assert.equal(image.length, 1);
    assert.deepEqual(
      await image[0].async("nodebuffer"),
      await original.file("xl/media/image1.png").async("nodebuffer"),
    );
    assert.ok(nodes(main, "legacyDrawingHF")[0]);
    assert.equal(zip.file(/^xl\/drawings\/_rels\/.*\.vml\.rels$/).length, 1);
  }
  if (file === "security") assert.ok(main.querySelector("sheetProtection"));
  if (file === "view") assert.equal(review.querySelector("sheetView").getAttribute("rightToLeft"), "1");
  if (file === "table") assert.equal(zip.file(/^xl\/tables\/table\d+\.xml$/).length, op === "dup" ? 2 : 1);
  if (file === "images") assert.ok(zip.file(/^xl\/media\//).length);
  if (file === "dates")
    assert.deepEqual(
      ["F2", "G2", "H2"].map((a) => +raw(a)),
      [45351, 45351, 2.5],
    );
  if (file === "cells") assert.ok(main.querySelector('c[r="D16"][s]'));
  if (file === "rich") assert.ok((await part("xl/sharedStrings.xml")).includes("001234567890123456"));
  if (file === "combo" || file === "charts")
    assert.ok(zip.file(/^xl\/charts\/chart\d+(?:_\d+)?\.xml$/).length);
  if (file === "filters") assert.ok(main.querySelector("autoFilter filterColumn"));
  if (file === "merged") assert.ok(main.querySelector('mergeCell[ref="B9:D11"]'));
  if (file === "span") assert.match(main.querySelector('c[r="E5"] f').textContent, /Sales:Review/);
  if (file === "widget" || file === "foot") assert.ok(nodes(main, "legacyDrawing")[0]);
  if (file === "color" || file === "format") assert.ok(nodes(main, "conditionalFormatting").length);
  if (file === "plain") assert.equal(+raw("F10"), 123);
}

async function checkPicture(container, body) {
  const box = await container.evaluate(async (node, body) => {
    const image = node.querySelector('img[data-print-picture="LH"]');
    await image.decode();
    const rect = image.getBoundingClientRect();
    return [rect.width / rect.height, rect.bottom - node.querySelector(body).getBoundingClientRect().top];
  }, body);
  assert.ok(Math.abs(box[0] - 2) < 0.03 && box[1] <= 0.5, "header overlaps body or is stretched " + box);
}

// An image resource can be present but painted over by the printable grid.
// Measure the visible green rectangle in the final PDF at 96 dpi.
export async function checkLogo(doc) {
  const page = await doc.getPage(1);
  const viewport = page.getViewport({ scale: 96 / 72 });
  const surface = doc.canvasFactory.create(Math.ceil(viewport.width), Math.ceil(viewport.height));
  try {
    await page.render({ canvasContext: surface.context, viewport }).promise;
    const { data, width, height } = surface.context.getImageData(0, 0, 300, 125);
    let x0 = width,
      y0 = height,
      x1 = -1,
      y1 = -1;
    for (let y = 0; y < height; y++)
      for (let x = 0; x < width; x++) {
        const i = (y * width + x) * 4;
        if (data[i] > 12 || Math.abs(data[i + 1] - 92) > 12 || Math.abs(data[i + 2] - 79) > 12) continue;
        x0 = Math.min(x0, x);
        y0 = Math.min(y0, y);
        x1 = Math.max(x1, x);
        y1 = Math.max(y1, y);
      }
    const w = x1 - x0 + 1,
      h = y1 - y0 + 1;
    assert.ok(w >= 75 && Math.abs(w / h - 2) < 0.08, "PDF logo clipped or missing " + w + "x" + h);
  } finally {
    doc.canvasFactory.destroy(surface);
  }
}
