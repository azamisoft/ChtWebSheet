import { readFile } from "node:fs/promises";
import { chromium } from "@playwright/test";
import { preview } from "vite";

export async function session(t, peer, region = {}) {
  const start = async () => {
    const server = await preview({
      logLevel: "error",
      preview: { host: "127.0.0.1", port: 0 },
      build: { outDir: process.env.CWS_DIST_DIR || "dist" },
    });
    t.after(() => server.close());
    const browser = await chromium.launch();
    t.after(() => browser.close());
    return {
      context: await browser.newContext({ ...region, acceptDownloads: true, viewport: { width: 1420, height: 900 } }),
      origin: "http://127.0.0.1:" + server.httpServer.address().port,
    };
  };
  const { context, origin } = peer || (await start());
  const p = await context.newPage();
  p.setDefaultTimeout(12000);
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
  async function open(name, buffer, sheetName = "Sales") {
    // Save As can already have set the target title. Require the previous
    // grid to be replaced before interacting with a reopened file.
    const previous = await p.locator(".sheet-cell[data-address]").first().elementHandles();
    await p.setInputFiles("#fileInput", {
      name,
      mimeType: name.endsWith(".html")
        ? "text/html"
        : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer,
    });
    await p.waitForFunction(
      ([n, old, active]) =>
        !old?.isConnected &&
        document.title === n &&
        document.querySelector(".sheet-tab.is-active")?.textContent === active,
      [name, previous[0] || null, sheetName],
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
  return { context, origin, p, open, edit, save, errors, prompts, downloads, grid };
}
