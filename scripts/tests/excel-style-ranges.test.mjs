import assert from "node:assert/strict";
import { test } from "node:test";
import { readFile } from "node:fs/promises";
import { chromium } from "@playwright/test";
import ExcelJS from "exceljs";
import { preview } from "vite";

test("Excel Save As preserves formatted blanks, merged borders and cell overrides from HTML", async (t) => {
  const server = await preview({
    logLevel: "error",
    preview: { host: "127.0.0.1", port: 0 },
    build: { outDir: process.env.CWS_DIST_DIR || "dist" },
  });
  t.after(() => server.close());
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
  await page.route(/^https?:/, (route) =>
    new URL(route.request().url()).origin === origin ? route.continue() : route.abort());
  await page.goto(origin);

  const thin = { style: "solid", width: 1, weight: 2, color: "#224466" };
  const medium = { style: "solid", width: 2, weight: 3, color: "#123456" };
  const model = {
    sheets: [{
      name: "Expenses", rowCount: 12, colCount: 8,
      cells: {
        "2:3": { row: 2, col: 3, raw: 20, borders: { right: medium } },
        "3:3": { row: 3, col: 3, formula: "=C2*2", cached: 40, numFmt: "#,##0" },
      },
      styleTable: {
        grid: { borders: { top: thin, left: thin, bottom: thin, right: thin } },
      },
      styleRanges: [
        { top: 2, left: 2, bottom: 6, right: 3, styleId: "grid" },
        { top: 6, left: 2, bottom: 6, right: 3, borders: { bottom: medium }, css: { backgroundColor: "#ABCDEF" } },
        { top: 2, left: 5, bottom: 2, right: 5, styleId: "grid" },
        { top: 9, left: 2, bottom: 9, right: 2, borders: { left: { ...thin, style: "dashed" } } },
      ],
      merges: [{ top: 2, left: 5, bottom: 4, right: 5 }],
    }],
  };
  const html = `<script id="websheet-model" type="application/json">${JSON.stringify(model)}</script>`;
  await page.setInputFiles("#fileInput", { name: "expenses.html", mimeType: "text/html", buffer: Buffer.from(html) });
  await page.waitForFunction(() => document.querySelector("#fileInput").files.length === 0 &&
    document.querySelector(".sheet-tab.is-active")?.textContent === "Expenses");
  await page.click('[data-ribbon-tab="file"]');
  await page.click('#fileSideMenu [data-ribbon-command="save-as"]');
  await page.selectOption('[data-data-field="saveAsType"]', "xlsx");
  const download = page.waitForEvent("download");
  await page.click('[data-data-dialog-action="save-as-ok"]');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await readFile(await (await download).path()));
  const sheet = workbook.getWorksheet("Expenses");
  for (const address of ["B2", "C4", "B5", "C6", "E2", "E4"]) {
    const cell = sheet.getCell(address);
    assert.equal(cell.value, null, address);
    assert.equal(cell.border.left.style, "thin", address);
    assert.equal(cell.border.left.color.argb, "FF224466", address);
  }
  assert.equal(sheet.getCell("E4").master.address, "E2");
  assert.equal(sheet.getCell("C2").value, 20);
  assert.equal(sheet.getCell("C2").border.right.style, "medium");
  assert.equal(sheet.getCell("C2").border.left.style, "thin");
  assert.equal(sheet.getCell("C3").formula, "C2*2");
  assert.equal(sheet.getCell("C3").numFmt, "#,##0");
  assert.equal(sheet.getCell("C6").border.bottom.style, "medium");
  assert.equal(sheet.getCell("C6").fill.fgColor.argb, "FFABCDEF");
  assert.equal(sheet.getCell("B9").border.left.style, "dashed");
  assert.equal(sheet.getCell("D5").border?.left, undefined);
});
