import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { session } from "./helpers/excel-session.mjs";
import { action, cell, fixture, nodes, parse, structure, tick } from "./helpers/excel-object-scenarios.mjs";
import { analyzeSeries, trend } from "../../src/modules/drawing/chart-analysis.js";

async function variant(file, path, transform) {
  const z = await JSZip.loadAsync(await fixture(file));
  const src = await z.file(path).async("text");
  const next = transform(src);
  assert.notEqual(next, src);
  z.file(path, next);
  return z.generateAsync({ type: "nodebuffer" });
}
const one = (node, key) => nodes(node, key)[0];
async function tab(p, index) {
  await p.click('.sheet-tab[data-sheet-index="' + index + '"]');
  await tick(p);
}
async function checkNotes(bytes, refs) {
  const z = await JSZip.loadAsync(bytes);
  const read = async (pattern) => parse(await z.file(pattern)[0].async("text"));
  const vml = await read(/^xl\/drawings\/.*\.vml$/),
    comments = await read(/^xl\/comments\d+\.xml$/);
  const shapes = nodes(vml, "shape").filter(
    (s) => one(s, "ClientData")?.getAttribute("ObjectType") === "Note",
  );
  const authors = nodes(comments, "author").map((n) => n.textContent);
  assert.equal(shapes.length, refs.filter(Boolean).length);
  assert.equal(new Set(shapes.map((s) => s.id)).size, shapes.length);
  assert.equal(nodes(comments, "comment").length, shapes.length);
  for (const [i, ref] of refs.entries()) {
    if (!ref) continue;
    const row = +ref.slice(1) - 1,
      col = ref.charCodeAt(0) - 65;
    const c = nodes(comments, "comment").find((n) => n.getAttribute("ref") === ref);
    assert.equal(authors[c.getAttribute("authorId")], i ? "Admin" : "Guest");
    assert.equal(one(c, "t").textContent, i ? "Private" : "Keep me");
    assert.equal(one(c, "rFont").getAttribute("val"), "Tahoma");
    const shape = shapes.find(
      (s) => +one(s, "Row").textContent === row && +one(s, "Column").textContent === col,
    );
    assert.ok(shape, ref);
    assert.equal(!!one(shape, "Visible"), !i);
    assert.equal(shape.id, "_x0000_s" + (1025 + i));
    assert.match(shape.getAttribute("style"), i ? /visibility:hidden/ : /visibility:visible/);
    assert.deepEqual(one(shape, "Anchor").textContent.split(",").map(Number), [
      col + 1,
      15,
      row - 1,
      10,
      col + 2,
      47,
      row + 3,
      4,
    ]);
    assert.equal(+shape.getAttribute("style").match(/margin-top:([\d.]+)pt/)[1], row * 15 - 7.5);
  }
}
test("Legacy notes carry the original rich text, author, shape, offsets and visibility through structural edits", async (t) => {
  const x = await session(t);
  for (const [op, refs] of Object.entries({
    del: ["C3", "C4"],
    row: ["C5", "C6"],
    col: ["D4", "D5"],
    delcol: ["B4", "B5"],
    undo: ["C4", "C5"],
    remove: [null, "C4"],
  })) {
    await x.open(op + ".xlsx", await fixture("foot"));
    if (op === "remove") await structure(x.p, "A4", "delete", "entire-row");
    else await action(x, "foot", op);
    if (op === "del") await x.open("shift.html", await x.save("html"));
    const saved = await x.save();
    await checkNotes(saved, refs);
    if (op === "del") {
      await x.open("again.xlsx", saved);
      await checkNotes(await x.save(), refs);
    }
  }
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("A missing visibility flag in a final VML part is a cancellable loss", async (t) => {
  const x = await session(t);
  await x.open("corrupt.xlsx", await fixture("foot"));
  await x.p.evaluate(() => {
    const serialize = XMLSerializer.prototype.serializeToString;
    XMLSerializer.prototype.serializeToString = function (n) {
      const xml = serialize.call(this, n);
      return n.localName === "xml" ? xml.replace(/<x:Visible[^>]*\/>/, "") : xml;
    };
  });
  await x.save("xlsx", false);
  assert.match(x.prompts.at(-1), /VML note/);
  assert.equal(x.downloads.length, 0);
  assert.deepEqual(x.errors, []);
});

async function pdfText(p) {
  await p.keyboard.press("Control+p");
  await p.locator(".print-dialog-preview-paper").first().waitFor();
  await p.evaluate(() => {
    window.printCalled = false;
    window.print = () => {
      window.printCalled = true;
    };
  });
  await p.click('[data-data-dialog-action="print-now"]');
  await p.waitForFunction(() => window.printCalled);
  const pdf = await p.pdf({ printBackground: true, preferCSSPageSize: true });
  const job = getDocument({ data: new Uint8Array(pdf), useSystemFonts: true, isEvalSupported: false });
  try {
    const doc = await job.promise,
      items = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      items.push(...(await page.getTextContent()).items.map((n) => n.str.trim()).filter(Boolean));
    }
    return items;
  } finally {
    await job.destroy();
    await p.evaluate(() => window.dispatchEvent(new Event("afterprint")));
  }
}
// Inspect the actual canvas. Hidden DOM text is intentionally kept for editing.
async function ink(p, addr) {
  await tick(p);
  return p
    .locator(cell(addr))
    .first()
    .evaluate((el) => {
      const canvas = document.querySelector(".sheet-canvas"),
        origin = canvas.getBoundingClientRect(),
        rect = el.getBoundingClientRect(),
        d = +canvas.dataset.dpr;
      const ctx = canvas.getContext("2d");
      const data = ctx.getImageData(
        (rect.x - origin.x + 2) * d,
        (rect.y - origin.y + 2) * d,
        (rect.width - 4) * d,
        (rect.height - 4) * d,
      ).data;
      let text = 0,
        bar = 0;
      for (let i = 0; i < data.length; i += 4) {
        const [r, g, b, a] = [data[i], data[i + 1], data[i + 2], data[i + 3]];
        if (a > 100 && Math.max(r, g, b) < 110) text++;
        if (a > 100 && g - r > 35 && b > r) bar++;
      }
      return { text, bar };
    });
}
test("x14 data bars inherit showValue when omitted, explicit values win on screen, in PDF and after reopening", async (t) => {
  const x = await session(t),
    path = "xl/worksheets/sheet1.xml";
  for (const [base, extended, want] of [
    [0, null, false],
    [1, "false", false],
    [0, "1", true],
    [1, null, true],
  ]) {
    const src =
      base === 0 && extended === null
        ? await fixture("color")
        : await variant("color", path, (s) =>
            s
              .replace('dataBar showValue="0"', 'dataBar showValue="' + base + '"')
              .replace(
                "<x14:dataBar ",
                extended == null ? "<x14:dataBar " : '<x14:dataBar showValue="' + extended + '" ',
              ),
          );
    await x.open("color-" + base + "-" + extended + ".xlsx", src);
    const check = async () => {
      const pix = await ink(x.p, "C3");
      assert.ok(pix.bar > 70, JSON.stringify(pix));
      assert.equal(pix.text > 2, want, JSON.stringify({ base, extended, pix }));
      assert.equal(await x.grid("C3"), "2");
    };
    await check();
    const saved = await x.save();
    const root = parse(await (await JSZip.loadAsync(saved)).file(path).async("text"));
    assert.deepEqual(
      nodes(root, "dataBar").map((n) => n.getAttribute("showValue")),
      [String(base), extended],
    );
    await x.open("reopen.xlsx", saved);
    await check();
    const text = await pdfText(x.p);
    assert.ok(text.includes("SKU2"));
    assert.equal(text.includes("2"), want);
  }
  assert.deepEqual(x.errors, []);
  assert.deepEqual(x.prompts, []);
});

async function chart(p, price) {
  const image = p.locator(".sheet-image img").first();
  const svg = await image.evaluate(async (el) => {
    await el.decode();
    return (await fetch(el.src)).text();
  });
  const root = parse(svg);
  assert.doesNotMatch(svg, /NaN|Infinity|unavailable/);
  assert.equal(root.querySelectorAll("[data-axis]").length, 2);
  assert.equal(root.querySelectorAll("[data-trendline=linear]").length, 1);
  const bars = root.querySelectorAll("[data-error-index]");
  assert.equal(bars.length, 6);
  const table = root.querySelector("[data-chart-table]");
  assert.equal(table.querySelectorAll("[data-table-key]").length, 2);
  assert.deepEqual(
    nodes(table, "text").map((n) => n.textContent),
    [
      "SKU1",
      "SKU2",
      "SKU3",
      "SKU4",
      "SKU5",
      "SKU6",
      "Cost",
      "25",
      "50",
      "75",
      price,
      "125",
      "150",
      "Rate",
      "1",
      "2",
      "3",
      "4",
      "5",
      "6",
    ],
  );
  const stem = (i) => {
    const m = bars[i].getAttribute("d").match(/^M\S+ ([\d.]+)V([\d.]+)/);
    return +m[1] - Number(m[2]);
  };
  assert.ok(Math.abs(stem(3) / stem(0) - Number(price) / 25) < 1e-6);
  assert.match(svg, price === "100" ? /y = 25x\s+R² = 1/ : /y = 25\.6571x \+ 1\.53333\s+R² = 0\.963753/);
}
test("Combination chart analysis follows edits on the original axes, in print and in native caches", async (t) => {
  const x = await session(t),
    { p } = x;
  await x.open("chart.xlsx", await fixture("combo"));
  await tab(p, 2);
  await chart(p, "100");
  await tab(p, 0);
  await x.edit("B5", "123");
  await tab(p, 2);
  await chart(p, "123");
  const saved = await x.save();
  const root = parse(
    await (await JSZip.loadAsync(saved)).file(/^xl\/charts\/chart\d+(?:_\d+)?\.xml$/)[0].async("text"),
  );
  for (const tag of ["dTable", "errBars", "trendline"]) assert.equal(nodes(root, tag).length, 1);
  assert.equal(nodes(one(one(root, "ser"), "numCache"), "v")[3].textContent, "123");
  await x.open("edited.xlsx", saved, "Review");
  await chart(p, "123");
  const texts = (await pdfText(p)).join("").replaceAll(" ", "");
  assert.match(texts, /y=25\.6571x\+1\.53333R²=0\.963753/);
  assert.match(texts, /Cost255075123125150Rate123456/);
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});

test("Trend fits and error magnitudes handle non-unit x, asymmetric ranges, signs and degenerate samples", () => {
  const pts = [
    [1, 1],
    [2, 4],
    [3, 9],
    [4, 16],
  ];
  for (const type of ["poly", "power"]) {
    const fit = trend(pts, { type, order: 2 });
    assert.ok(Math.abs(fit.samples[40][1] - 6.25) < 1e-8);
  }
  assert.deepEqual(trend(pts, { type: "movingAvg", period: 2 }).samples, [
    [2, 2.5],
    [3, 6.5],
    [4, 12.5],
  ]);
  assert.equal(
    trend(
      [
        [1, 0],
        [2, 3],
      ],
      { type: "exp" },
    ),
    undefined,
  );
  assert.equal(
    trend(
      [
        [1, 1],
        [1, 3],
      ],
      { type: "linear" },
    ),
    undefined,
  );
  const a = analyzeSeries({
    points: [{ i: 0, v: -12, to: -12 }],
    errorBars: [
      { axis: "y", direction: "both", type: "percentage", value: 25 },
      { axis: "y", direction: "both", type: "cust", plus: [3], minus: [1] },
      { axis: "x" },
    ],
  });
  assert.deepEqual(
    a.errors.map((b) => [b.low, b.high]),
    [
      [-15, -9],
      [-13, -9],
    ],
  );
  assert.ok(a.warnings.has("Error bars"));
});

async function rightEdge(p) {
  await p.waitForFunction(() => {
    const a = document.querySelector('.sheet-cell[data-address="A4"]')?.getBoundingClientRect();
    const h = document.querySelector("#sheetHost");
    return a && Math.abs(h.getBoundingClientRect().left + h.clientWidth - a.right) < 2;
  });
  await tick(p);
  const a = await p.locator(cell("A4")).boundingBox(),
    b = await p.locator(cell("B4")).boundingBox();
  assert.ok(Math.abs(a.x - b.x - b.width) < 2);
  assert.ok((await ink(p, "A4")).text > 6);
  assert.ok((await ink(p, "B4")).text > 6);
  assert.ok(await p.locator(".sheet-canvas").evaluate((n) => n.width > 500));
}
test("RTL first activation, resize, keyboard, zoom, scroll and saved active tab stay aligned", async (t) => {
  const x = await session(t),
    { p } = x;
  await p.setViewportSize({ width: 1410, height: 900 });
  await x.open("view.xlsx", await fixture("view"));
  await tab(p, 2);
  await rightEdge(p);
  await p.setViewportSize({ width: 820, height: 800 });
  await rightEdge(p);
  // Let the initial scroll and delayed viewport trim finish before another resize.
  await p.waitForTimeout(450);
  await p.setViewportSize({ width: 760, height: 800 });
  await rightEdge(p);
  await p.setViewportSize({ width: 820, height: 800 });
  await rightEdge(p);
  await p.click(cell("A4"));
  await p.keyboard.press("ArrowLeft");
  assert.equal(await p.locator("#selectedCellLabel").textContent(), "B4");
  await p.keyboard.press("ArrowRight");
  assert.equal(await p.locator("#selectedCellLabel").textContent(), "A4");
  await p.click("#zoomInButton");
  await rightEdge(p);
  await x.edit("X4", "far");
  await tick(p);
  assert.ok(await p.locator(cell("X4")).evaluate((n) => n.getBoundingClientRect().left >= 25));
  await tab(p, 0);
  assert.equal(await p.locator("#sheetHost").evaluate((h) => h.scrollLeft), 0);
  await tab(p, 2);
  await rightEdge(p);
  await x.open("rtl.xlsx", await x.save(), "Review");
  await rightEdge(p);
  assert.equal(await x.grid("A4"), "SKU");
  await x.open("rtl.html", await x.save("html"), "Review");
  await rightEdge(p);
  await p.click('[data-ribbon-tab="view"]');
  await p.click('[data-ribbon-command="view-right-to-left"]');
  await tick(p);
  assert.ok((await p.locator(cell("A4")).boundingBox()).x < 50);
  await p.click('[data-ribbon-command="view-right-to-left"]');
  await rightEdge(p);
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("RTL freeze panes pin logical column A on the right without obscuring the other cells", async (t) => {
  const x = await session(t),
    { p } = x;
  await p.setViewportSize({ width: 820, height: 800 });
  const src = await variant("view", "xl/worksheets/sheet3.xml", (s) =>
    s.replace(
      'rightToLeft="1" workbookViewId="0"/>',
      'rightToLeft="1" workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView>',
    ),
  );
  await x.open("frozen.xlsx", src);
  await tab(p, 2);
  const host = p.locator("#sheetHost");
  await host.evaluate((n) => {
    n.scrollLeft -= 210;
  });
  await tick(p);
  // Lazy column extension replaces the grid after a scroll. Read the
  // three rectangles in one frame so the test never mixes DOM generations.
  const { a, b, bg } = await p.evaluate(() => {
    const rect = (selector) => document.querySelector(selector).getBoundingClientRect().toJSON();
    return {
      a: rect('.sheet-cell[data-address="A4"]'),
      b: rect('.sheet-cell[data-address="B4"]'),
      bg: rect(".sheet-frozen-pane-background.is-frozen-columns"),
    };
  });
  assert.ok(Math.abs(a.x + a.width - 820) < 2 && b.x > 820);
  assert.ok(Math.abs(bg.x - a.x) < 2 && Math.abs(bg.width - a.width) < 2);
  await p.mouse.click(a.x + a.width / 2, a.y + a.height / 2);
  assert.equal(await p.locator("#selectedCellLabel").textContent(), "A4");
  const frame = await p
    .locator(".sheet-selection-frame")
    .first()
    .evaluate((el) => el.getBoundingClientRect().toJSON());
  assert.ok(Math.abs(frame.x - a.x) < 2 && Math.abs(frame.width - a.width) < 2, JSON.stringify({ a, frame }));
  await x.open("frozen-again.xlsx", await x.save(), "Review");
  await p.locator(".sheet-frozen-pane-background.is-frozen-columns").waitFor();
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});

test("Frozen DOM cells inherit the same data bar visibility as the canvas", async (t) => {
  const x = await session(t);
  const src = await variant("color", "xl/worksheets/sheet1.xml", (s) =>
    s.replace(
      'tabSelected="1" workbookViewId="0"/>',
      'tabSelected="1" workbookViewId="0"><pane xSplit="3" topLeftCell="D1" activePane="topRight" state="frozen"/></sheetView>',
    ),
  );
  await x.open("bar.xlsx", src);
  const target = x.p.locator(cell("C3") + ".is-frozen-pane");
  assert.equal(await target.locator(".cell-content").textContent(), "");
  const bar = await target.locator("span > span").first().boundingBox();
  assert.ok(bar.width > 5 && bar.height > 2);
  await target.click();
  assert.equal(await x.p.locator("#formulaInput").inputValue(), "2");
  assert.deepEqual(x.errors, []);
});

test("Custom error ranges refresh independently and unavailable analysis is identified", async (t) => {
  const x = await session(t),
    { p } = x;
  const src = await variant("combo", "xl/charts/chart1.xml", (s) =>
    s
      .replace('<c:trendlineType val="linear"/>', '<c:trendlineType val="poly"/><c:order val="6"/>')
      .replace(
        '<c:errBarType val="both"/><c:errValType val="percentage"/><c:val val="5"/>',
        '<c:errBarType val="plus"/><c:errValType val="cust"/><c:plus><c:numRef><c:f>Sales!$H$2:$H$7</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="6"/>' +
          Array.from({ length: 6 }, (_, i) => '<c:pt idx="' + i + '"><c:v>0</c:v></c:pt>').join("") +
          "</c:numCache></c:numRef></c:plus>",
      ),
  );
  await x.open("custom.xlsx", src);
  await x.edit("H5", "35");
  await tab(p, 2);
  const svg = await p
    .locator(".sheet-image img")
    .first()
    .evaluate(async (el) => (await fetch(el.src)).text());
  assert.match(svg, /Preview unavailable: Trendline/);
  const bar = parse(svg).querySelector('[data-error-index="3"]');
  assert.ok(bar);
  const m = bar.getAttribute("d").match(/^M\S+ ([\d.]+)V([\d.]+)/);
  assert.ok(+m[1] - Number(m[2]) > 10);
  const part = (await JSZip.loadAsync(await x.save())).file(/^xl\/charts\/chart\d+(?:_\d+)?\.xml$/)[0];
  const root = parse(await part.async("text"));
  const cache = one(root, "plus");
  assert.equal(one(cache, "f").textContent, "Sales!$H$2:$H$7");
  assert.equal(
    one(
      nodes(cache, "pt").find((n) => n.getAttribute("idx") === "3"),
      "v",
    ).textContent,
    "35",
  );
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
