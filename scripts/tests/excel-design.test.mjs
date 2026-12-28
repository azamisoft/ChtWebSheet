import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { test } from "node:test";
import { session } from "./helpers/excel-session.mjs";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { JSDOM } from "jsdom";
import { measuredLineRanges } from "../../src/modules/rendering/text-wrap.js";
import { languageFallback } from "../../src/modules/rendering/office-text.js";
import { groupAxes, localGroupAngle } from "../../src/modules/drawing/drawing-geometry.js";
import { detour, rotatedBounds, routeFrame } from "../../src/modules/drawing/orthogonal-route.js";

const all = (doc, k) => Array.from(doc.getElementsByTagNameNS("*", k));
const one = (doc, k) => all(doc, k)[0];
const part = async (z, path) =>
  new JSDOM(await z.file(path).async("string"), { contentType: "text/xml" }).window.document;
const sheetPath = "xl/worksheets/sheet1.xml",
  drawingPath = "xl/drawings/drawing1.xml";
const modelOf = async (save) =>
  JSON.parse(
    (await save("html"))
      .toString()
      .match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
const standalone = (model) =>
  Buffer.from(
    '<script id="websheet-model" type="application/json">' +
      JSON.stringify(model).replace(/</g, "\\u003c") +
      "</script>",
  );
async function emit(name, data) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/design-" + name + ".xlsx", data);
  return JSZip.loadAsync(data);
}
function sample() {
  const book = new ExcelJS.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.addRows([
    ["場所", "金額", "達成率"],
    ["東京", 15, 0.3],
    ["北京", -5, 0.7],
    ["大阪", 25, 0.9],
  ]);
  return { book, sheet };
}
const png = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXgAAAABJRU5ErkJggg==",
  "base64",
);
const shape = (id, col, row) => ({
  id,
  name: id,
  tl: { col, row },
  ext: { width: 90, height: 65 },
  src: "data:image/svg+xml,%3Csvg/%3E",
  shape: { type: "rect", text: id, fillColor: "#335577", outlineColor: "#333333", outlineWidth: 1 },
});
test("CJK wrap shares source offsets and keeps punctuation attached at a full line boundary", () => {
  for (const cluster of ["👩‍💻", "🇯🇵", "👍🏾", "か\u3099"]) {
    const s = "甲" + cluster + "乙";
    const lines = measuredLineRanges(s, 1, (a, b) => b - a).map(([a, b]) => s.slice(a, b));
    assert.deepEqual(lines, ["甲", cluster, "乙"]);
  }
  for (const text of ["東京（新宿）駅前", "北京上海，香港。", "通貨「円」単位"]) {
    const ranges = measuredLineRanges(text, 3, (a, b) => b - a);
    const lines = ranges.map(([a, b]) => text.slice(a, b));
    assert.equal(lines.join(""), text);
    for (const line of lines) {
      assert.ok(line.length <= 3);
      assert.doesNotMatch(line, /^[），。」]|[（「]$/u);
    }
  }
  assert.ok(languageFallback("微软雅黑").includes("PingFang SC"));
  assert.ok(languageFallback("ＭＳ 明朝").includes("Yu Mincho"));
});

test("a connector detours around multiple obstructions and clears when the lane is free", () => {
  const a = { x: 0, y: 50 },
    b = { x: 200, y: 50 },
    boxes = [
      { left: 25, top: 25, width: 40, height: 55 },
      { left: 96, top: 0, width: 22, height: 100 },
    ];
  const route = detour(a, b, boxes, [a, b]);
  assert.ok(route.length >= 4);
  assert.deepEqual(route[0], a);
  assert.deepEqual(route.at(-1), b);
  for (let i = 1; i < route.length; i++) {
    const p = route[i - 1],
      q = route[i];
    assert.ok(p.x === q.x || p.y === q.y);
    for (const box of boxes)
      assert.ok(
        Math.max(p.x, q.x) < box.left ||
          Math.min(p.x, q.x) > box.left + box.width ||
          Math.max(p.y, q.y) < box.top ||
          Math.min(p.y, q.y) > box.top + box.height,
      );
  }
  assert.equal(detour(a, b, [], [a, b]), null);
  const obstacle = { left: 40, top: 10, width: 100, height: 10 };
  assert.equal(detour(a, b, [obstacle], [a, b]), null);
  assert.ok(detour(a, b, [rotatedBounds(obstacle, 90)], [a, b]));
  assert.equal(routeFrame(route).route.length, route.length);

  // Down from a decision and into the side of the next box, with the label of the
  // branch 4 px beside the line: the label is not in the way. On the line it is.
  const from = { x: 438, y: 1259 }, to = { x: 298, y: 1319 }, lane = [from, { x: 438, y: 1319 }, to];
  const label = { left: 442, top: 1266, width: 64, height: 28 };
  assert.equal(detour(from, to, [label], lane), null);
  const around = detour(from, to, [{ ...label, left: 410 }], lane);
  assert.ok(around);
  for (let i = 1; i < around.length; i++) {
    const [p, q] = [around[i - 1], around[i]];
    assert.ok(Math.max(p.x, q.x) <= 404 || Math.min(p.x, q.x) >= 480 || Math.max(p.y, q.y) <= 1260 || Math.min(p.y, q.y) >= 1300, "a new way keeps the margin");
  }
});

test("native groups, styled vertical text and editable mixed and ChartEx plots survive two Excel saves", async (t) => {
  const { open, save, errors, prompts, p, edit } = await session(t);
  const { book } = sample();
  await open("sales.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save),
    sheet = model.sheets[0];
  const a = shape("Plan", 0, 5),
    b = shape("Finish", 3, 6);
  a.groupId = b.groupId = "design";
  Object.assign(a.shape, {
    text: "第一段\n計画",
    textFontSize: 14,
    textMargin: { left: 6, right: 4, top: 3, bottom: 2 },
    textLayout: {
      vertical: "eaVert",
      fit: "shrink",
      scale: 0.9,
      paragraphs: [{ after: { pt: 4 }, line: { em: 1.2 } }, { before: { pt: 2 } }],
    },
    customDash: [2, 1, 4, 1],
    shadow: { dx: 3, dy: 2, blur: 3, color: "rgba(20,40,80,0.4)" },
    glow: { radius: 2, color: "#ffaa33" },
    fillGradient: {
      angle: 45,
      stops: [
        { pos: 0, color: "#aaddee" },
        { pos: 1, color: "#556699", theme: "accent1" },
      ],
    },
  });
  const charts = ["combo", "waterfall", "treemap"].map((type, i) => ({
    id: type,
    name: type,
    tl: { col: i * 5, row: 11 },
    ext: { width: 295, height: 184 },
    chart: {
      type,
      title: type,
      labels: ["東京", "北京", "大阪"],
      labelsRef: "Sales!$A$2:$A$4",
      series: [
        { name: "金額", values: [15, -5, 25], valuesRef: "Sales!$B$2:$B$4", plotType: "column" },
        ...(i
          ? []
          : [
              {
                name: "率",
                values: [0.3, 0.7, 0.9],
                valuesRef: "Sales!$C$2:$C$4",
                plotType: "line",
                secondary: true,
              },
            ]),
      ],
    },
  }));
  sheet.images = [a, b, ...charts];
  await open("design.html", standalone(model));
  let data = await save();
  for (let round = 0; round < 2; round++) {
    const z = await emit(round ? "edited" : "plots", data),
      drawing = await part(
        z,
        Object.keys(z.files).find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)),
      );
    for (const k of ["grpSp", "gradFill", "outerShdw", "glow", "custDash", "schemeClr", "normAutofit"])
      assert.equal(all(drawing, k).length, 1, k);
    assert.equal(all(drawing, "graphicFrame").length, 3);
    assert.equal(one(drawing, "bodyPr").getAttribute("vert"), "eaVert");
    assert.equal(one(drawing, "spcPts").getAttribute("val"), "400");
    const chartFiles = Object.keys(z.files).filter((path) => /^xl\/charts\/[^/]+\.xml$/.test(path));
    assert.equal(chartFiles.length, 3);
    const parts = await Promise.all(chartFiles.map((n) => part(z, n)));
    const mixed = parts.find((c) => one(c, "barChart"));
    assert.ok(one(mixed, "lineChart"));
    assert.equal(all(mixed, "valAx").length, 2);
    assert.ok(all(mixed, "axPos").some((n) => n.getAttribute("val") === "r"));
    for (const name of ["waterfall", "treemap"]) {
      const ex = parts.find((d) => one(d, "series")?.getAttribute("layoutId") === name);
      assert.ok(ex, name);
      assert.equal(one(one(ex, "numDim"), "pt").textContent, round ? "85" : "15");
    }
    await open("reopen" + round + ".xlsx", data);
    const ss = (await modelOf(save)).sheets[0],
      next = ss.images;

    assert.deepEqual(
      next
        .filter((i) => i.chart)
        .map((i) => i.chart.type)
        .sort(),
      ["combo", "treemap", "waterfall"],
    );
    assert.equal(next.find((i) => i.chart?.type === "combo").chart.series[1].secondary, true);
    const box = next.find((i) => i.name === "Plan");
    assert.ok(box.groupId);
    assert.deepEqual(box.shape.customDash, [2, 1, 4, 1]);
    const shown = p.locator(".sheet-shape-text-block").filter({ hasText: "計画" }).first();
    assert.equal(await shown.evaluate((n) => getComputedStyle(n).writingMode), "vertical-rl");
    for (const chart of next.filter((i) => i.chart)) {
      const svg = await p
        .locator('.sheet-image[data-image-id="' + chart.id + '"] img')
        .first()
        .evaluate(async (n) => {
          await n.decode();
          return (await fetch(n.src)).text();
        });
      assert.match(svg, /東京/);
      assert.doesNotMatch(svg, /NaN|undefined/);
    }
    if (!round) {
      await edit("B2", "85");
      data = await save();
    }
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});
test("two-cell pictures preserve both endpoints, crop, rotation and opacity after edits", async (t) => {
  const { open, save, errors, prompts, p } = await session(t);
  const { book, sheet } = sample();
  sheet.addImage(book.addImage({ buffer: png, extension: "png" }), {
    tl: { col: 1, row: 4 },
    br: { col: 4, row: 9 },
    editAs: "twoCell",
  });
  await open("image.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save),
    s = model.sheets[0],
    pic = s.images[0];
  assert.ok(pic.br && !pic.ext);
  const width = async () =>
    p
      .locator(".sheet-image")
      .first()
      .evaluate((n) => n.offsetWidth);
  const w = await width();
  s.columns[2] = { ...s.columns[2], width: 210 };
  Object.assign(pic, { rotation: 30, opacity: 0.65, crop: { left: 0.1, right: 0.2, top: 0, bottom: 0.05 } });
  await open("pic.html", standalone(model));
  assert.ok((await width()) > w + 50);
  const bytes = await save(),
    out = await emit("picture", bytes),
    drawing = await part(out, drawingPath);
  assert.equal(one(drawing, "twoCellAnchor").getAttribute("editAs"), "twoCell");
  assert.equal(one(drawing, "srcRect").getAttribute("r"), "20000");
  assert.equal(one(drawing, "alphaModFix").getAttribute("amt"), "65000");
  assert.equal(one(drawing, "xfrm").getAttribute("rot"), "1800000");
  await open("edited-pic.xlsx", bytes);
  const second = (await modelOf(save)).sheets[0].images[0];
  assert.equal(second.opacity, 0.65);
  assert.equal(second.crop.left, 0.1);
  assert.equal(second.rotation, 30);
  assert.equal(second.br.nativeCol, 4);
  assert.ok((await width()) > w + 50);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("manual breaks coexist with automatic pagination and styled print headers across PDF pages", async (t) => {
  const { open, save, errors, prompts, p } = await session(t);
  const { book, sheet } = sample();
  sheet.getColumn(1).width = 12;
  sheet.getCell("A2").value = "商品企画（東京・上海）2026年度";
  sheet.getCell("A2").font = { name: "Microsoft YaHei", size: 13 };
  sheet.getCell("A2").alignment = { shrinkToFit: true };
  for (let i = 5; i <= 125; i++) {
    sheet.getCell("A" + i).value = "row " + i;
    sheet.getRow(i).height = 18;
  }
  sheet.getRow(82).addPageBreak();
  Object.assign(sheet.pageSetup, {
    paperSize: 9,
    orientation: "portrait",
    scale: 90,
    fitToPage: false,
    printArea: "A1:C125",
    printTitlesRow: "1:1",
  });
  sheet.headerFooter.oddHeader = "&LA&X指数&X&Y添字&Y&U&S取消&S&U&C&B&14&K0055AB請求一覧";
  sheet.headerFooter.oddFooter = "&R&P / &N";
  await open("pages.xlsx", await book.xlsx.writeBuffer());
  const out = await emit("layout", await save());
  assert.ok(one(await part(out, sheetPath), "rowBreaks"));
  assert.ok(
    all(await part(out, "xl/styles.xml"), "alignment").some((n) => n.getAttribute("shrinkToFit") === "1"),
  );
  await p.keyboard.press("Control+p");
  await p.waitForSelector(".print-dialog-preview-paper");
  const title = p.locator('[data-print-margin="Header"] span span').filter({ hasText: "請求一覧" }).first();
  assert.equal(await title.evaluate((el) => getComputedStyle(el).color), "rgb(0, 85, 171)");
  assert.equal(await title.evaluate((el) => getComputedStyle(el).fontWeight), "700");
  const headerCode = (text, key) =>
    p
      .locator('[data-print-margin="Header"] span span')
      .filter({ hasText: text })
      .last()
      .evaluate((el, k) => getComputedStyle(el)[k], key);
  assert.equal(await headerCode("指数", "verticalAlign"), "super");
  assert.equal(await headerCode("添字", "verticalAlign"), "sub");
  assert.equal(await headerCode("取消", "textDecorationLine"), "underline line-through");
  const shrunk = p.locator(".workbook-print-cell-text").filter({ hasText: "商品企画" }).first();
  assert.ok(
    await shrunk.evaluate(
      (n) =>
        Number.parseFloat(n.style.fontSize) < 1 &&
        n.getBoundingClientRect().width <= n.closest("td").getBoundingClientRect().width + 1,
    ),
  );
  const previewScale = await p
    .locator(".print-dialog-preview-paper [data-print-sheet]")
    .evaluate((n) => n.style.getPropertyValue("--print-effective-scale"));
  await p.evaluate(() => {
    window.print = () => {
      window.printStarted = true;
    };
  });
  await p.click('[data-data-dialog-action="print-now"]');
  await p.waitForFunction(() => window.printStarted);
  const pages = await p.locator("#workbookPrintSurface .workbook-print-page").evaluateAll((els) =>
    els.map((el) => ({
      top: Number(el.querySelector("[data-print-range-top]").dataset.printRangeTop),
      bottom: Number(el.querySelector("[data-print-range-bottom]").dataset.printRangeBottom),
      scale: el.querySelector("[data-print-sheet]").style.getPropertyValue("--print-effective-scale"),
      title: el.querySelector("tr[data-print-row]")?.textContent,
      footer: el.querySelector('[data-print-margin="Footer"]').textContent.trim(),
    })),
  );
  assert.ok(pages.length >= 3, JSON.stringify(pages));
  assert.ok(pages.some((n) => n.bottom === 82));
  assert.equal(pages.at(-1).bottom, 125);
  pages.forEach((n, i) => {
    assert.equal(n.top, i ? pages[i - 1].bottom + 1 : 1);
    assert.match(n.title, /場所/);
    assert.equal(n.scale, previewScale);
    assert.equal(n.footer, i + 1 + " / " + pages.length);
  });
  const pdf = await p.pdf({ printBackground: true, preferCSSPageSize: true });
  assert.equal((pdf.toString("latin1").match(/\/Type\s*\/Page\b/g) || []).length, pages.length);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});
test("extended formatting overrides its fallback, evaluates relative expressions, and survives Excel reopen", async (t) => {
  const { open, save, p, errors, prompts } = await session(t);
  const { book, sheet } = sample();
  sheet.addConditionalFormatting({
    ref: "A2:A4",
    rules: [
      {
        priority: 1,
        type: "expression",
        formulae: ['AND($B2<0,COUNTIF($B$2:$B$4,">0")=2)'],
        style: {
          fill: {
            type: "pattern",
            pattern: "solid",
            bgColor: { argb: "FF11CC66" },
            fgColor: { argb: "FF11CC66" },
          },
        },
      },
    ],
  });
  const z = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const id = "{A0000000-0000-0000-0000-000000000001}";
  const x14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
  const legacy =
    '<conditionalFormatting sqref="B2:B4"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF0000CC"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' +
    x14 +
    "><x14:id>" +
    id +
    "</x14:id></ext></extLst></cfRule></conditionalFormatting>";
  const extra =
    '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ' +
    x14 +
    '><x14:conditionalFormattings xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
    '<x14:conditionalFormatting><x14:cfRule type="dataBar" id="' +
    id +
    '"><x14:dataBar minLength="0" maxLength="100" gradient="0" border="1" axisPosition="middle"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:fillColor rgb="FF0055CC"/><x14:borderColor rgb="FF111111"/><x14:negativeFillColor rgb="FFDD2244"/><x14:axisColor rgb="FF222222"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B4</xm:sqref></x14:conditionalFormatting>' +
    '<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="3" id="' +
    id.replace("1}", "2}") +
    '"><x14:iconSet iconSet="3Arrows" custom="1" showValue="0"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>0.5</xm:f></x14:cfvo><x14:cfvo type="formula"><xm:f>MAX($C$2:$C$4)</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="0"/><x14:cfIcon iconSet="3Arrows" iconId="1"/><x14:cfIcon iconSet="3Symbols" iconId="2"/></x14:iconSet></x14:cfRule><xm:sqref>C2:C4</xm:sqref></x14:conditionalFormatting>' +
    "</x14:conditionalFormattings></ext></extLst>";
  z.file(
    sheetPath,
    (await z.file(sheetPath).async("string"))
      .replace("</conditionalFormatting>", "</conditionalFormatting>" + legacy)
      .replace("</worksheet>", extra + "</worksheet>"),
  );
  let bytes = await z.generateAsync({ type: "nodebuffer" });
  for (let i = 0; i < 2; i++) {
    await open("format" + i + ".xlsx", bytes);
    const s = (await modelOf(save)).sheets[0],
      rules = s.excelConditions.flatMap((g) => g.rules);
    assert.equal(rules.filter((r) => r.fallbackOnly).length, 1);
    assert.equal(rules.find((r) => r.type === "iconSet").icons[2].set, "3Symbols");
    const colors = await p.evaluate(async () => {
      await new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done)));
      return ["A2", "A3", "B3", "B4"].map((addr) => {
        const box = document
            .querySelector('.sheet-cell[data-address="' + addr + '"]')
            .getBoundingClientRect(),
          set = new Set();
        for (const canvas of document.querySelectorAll("#sheetHost canvas")) {
          const r = canvas.getBoundingClientRect();
          if (!r.width || !r.height) continue;
          const pixels = canvas
            .getContext("2d")
            .getImageData(
              ((box.left + 3 - r.left) * canvas.width) / r.width,
              ((box.top + 5 - r.top) * canvas.height) / r.height,
              ((box.width - 6) * canvas.width) / r.width,
              2,
            ).data;
          for (let j = 0; j < pixels.length; j += 4)
            if (pixels[j + 3]) set.add(Array.from(pixels.slice(j, j + 3)).join(","));
        }
        return [...set];
      });
    });
    bytes = await save();
    const out = await emit("format", bytes),
      doc = await part(out, sheetPath);
    assert.ok(!colors[0].includes("17,204,102"));
    assert.ok(colors[1].includes("17,204,102"), colors[1].join("/"));
    assert.ok(colors[2].includes("221,34,68"));
    assert.equal(rules.find((r) => r.bar?.negative === "#DD2244").bar.fill, "#0055CC");
    // Allow one level of raster rounding under antialiased text.
    assert.ok(colors[3].some((rgb) => rgb.split(",").every((v, j) => Math.abs(+v - [0, 85, 204][j]) <= 1)));
    assert.equal(all(doc, "cfIcon").length, 3);
    assert.equal(all(doc, "dataBar").length, 2);
    assert.equal(all(doc, "sqref").length, 2);
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});
test("independent group scales follow local axes and invert mirrored rotations", () => {
  const frames = [
    { sx: 1, sy: 0.5, hFlip: true, deg: 90 },
    { sx: 3, sy: 2, vFlip: true, deg: 35 },
  ];
  const axes = groupAxes(frames, 0);
  assert.ok(Math.abs(axes.sx - 2) < 1e-8 && Math.abs(axes.sy - 1.5) < 1e-8);
  for (const angle of [-135, -15, 0, 45, 90, 175]) {
    const output = groupAxes(frames, angle);
    assert.ok(Math.abs(localGroupAngle(frames, output.angle) - angle) < 1e-8);
  }
});

test("nested coordinate frames, flipped rotation and SmartArt relationship graphs stay editable", async (t) => {
  const { open, save, errors, prompts, p } = await session(t);
  const { book, sheet } = sample();
  sheet.addImage(book.addImage({ buffer: png, extension: "png" }), {
    tl: { col: 5, row: 0 },
    ext: { width: 32, height: 32 },
  });
  const z = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const main = "http://schemas.openxmlformats.org/drawingml/2006",
    r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    d = main + "/diagram";
  const anchor = (row, content) =>
    '<xdr:oneCellAnchor xmlns:xdr="' +
    main +
    '/spreadsheetDrawing" xmlns:a="' +
    main +
    '/main" xmlns:dgm="' +
    d +
    '" xmlns:r="' +
    r +
    '"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' +
    row +
    '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="952500"/>' +
    content +
    "<xdr:clientData/></xdr:oneCellAnchor>";
  const group = (i, attrs, offset, size, body) =>
    '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="' +
    i +
    '" name="G' +
    i +
    '"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm ' +
    attrs +
    '><a:off x="' +
    offset +
    '" y="0"/><a:ext cx="' +
    size +
    '" cy="' +
    size / 2 +
    '"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr>' +
    body +
    "</xdr:grpSp>";
  const nested = group(
    2,
    'rot="5400000"',
    0,
    1905000,
    group(
      3,
      'flipH="1"',
      30,
      100,
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="6" name="Sibling"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="110" y="50"/><a:ext cx="40" cy="20"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>' +
        '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Nested"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="20" y="10"/><a:ext cx="80" cy="40"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>',
    ),
  );
  const smart =
    '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Process"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></xdr:xfrm><a:graphic><a:graphicData uri="' +
    d +
    '"><dgm:relIds r:dm="rDm" r:lo="rLo" r:qs="rQs" r:cs="rCs"/></a:graphicData></a:graphic></xdr:graphicFrame>';
  z.file(
    drawingPath,
    (await z.file(drawingPath).async("string")).replace(
      /<\/(?:xdr:)?wsDr>/,
      (m) => anchor(5, nested) + anchor(12, smart) + m,
    ),
  );
  const relPath = "xl/drawings/_rels/drawing1.xml.rels",
    typePath = "[Content_Types].xml";
  let rel = await z.file(relPath).async("text"),
    types = await z.file(typePath).async("text");
  const nodes = ["受付", "審査"]
    .map(
      (x, i) =>
        '<dgm:pt modelId="' +
        (i + 1) +
        '"><dgm:t><a:bodyPr/><a:p><a:r><a:t>' +
        x +
        "</a:t></a:r></a:p></dgm:t></dgm:pt>",
    )
    .join("");
  const input = [
    ["Dm", "data", "Data", "dataModel", "<dgm:ptLst>" + nodes + "</dgm:ptLst><dgm:cxnLst/>"],
    [
      "Lo",
      "layout",
      "Layout",
      "layoutDef",
      '<dgm:title val="Process"/><dgm:desc val="Flow"/><dgm:layoutNode name="root"/>',
    ],
    [
      "Qs",
      "quickStyle",
      "QuickStyle",
      "styleDef",
      '<dgm:title val="Style"/><dgm:desc val="Style"/><dgm:styleLbl name="node0"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/></dgm:styleLbl>',
    ],
    ["Cs", "colors", "Colors", "colorsDef", '<dgm:title val="Color"/><dgm:desc val="Color"/>'],
  ];
  for (const [id, name, kind, tag, content] of input) {
    rel = rel.replace(
      "</Relationships>",
      '<Relationship Id="r' +
        id +
        '" Type="' +
        r +
        "/diagram" +
        kind +
        '" Target="../diagrams/' +
        name +
        '1.xml"/></Relationships>',
    );
    types = types.replace(
      "</Types>",
      '<Override PartName="/xl/diagrams/' +
        name +
        '1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagram' +
        (kind === "QuickStyle" ? "Style" : kind) +
        '+xml"/></Types>',
    );
    z.file(
      "xl/diagrams/" + name + "1.xml",
      "<dgm:" + tag + ' xmlns:dgm="' + d + '" xmlns:a="' + main + '/main">' + content + "</dgm:" + tag + ">",
    );
  }
  z.file(relPath, rel);
  z.file(typePath, types);
  const layoutPath = "xl/diagrams/layout1.xml",
    originalLayout = await z.file(layoutPath).async("string");
  const drawingBefore = await z.file(drawingPath).async("string");
  // Rotate the inner frame before stretching its parent horizontally.
  z.file(
    drawingPath,
    drawingBefore
      .replace('cx="200" cy="100"', 'cx="100" cy="100"')
      .replace('flipH="1"', 'flipH="1" rot="5400000"'),
  );
  z.file(
    layoutPath,
    originalLayout.replace(
      '<dgm:layoutNode name="root"/>',
      '<dgm:layoutNode name="root"><dgm:alg type="cycle"/></dgm:layoutNode>',
    ),
  );
  await open("cycle.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  const stretched = await modelOf(save),
    parts = stretched.sheets[0].images;
  const member = parts.find((i) => i.name === "Nested");
  assert.ok(
    Math.abs(member.ext.width - 40) < 0.01 && Math.abs(member.ext.height - 40) < 0.01,
    JSON.stringify(member.ext),
  );
  member.ext.width = 48;
  const smartItem = parts.find((i) => i.smartArt);
  assert.equal(smartItem.smartArt.layout, "cycle");
  assert.equal(await p.locator('[data-smart-layout="cycle"] [data-smart-node]').count(), 2);
  smartItem.shape.text = "審査\n受付";
  await open("edit-cycle.html", standalone(stretched));
  const cycleBytes = await save();
  const cycleZip = await emit("cycle", cycleBytes);
  const cycleData = await part(cycleZip, "xl/diagrams/data1.xml");
  assert.equal(all(cycleData, "pt").find((n) => n.getAttribute("modelId") === "2").textContent, "審査");
  assert.equal(
    all(cycleData, "cxn")
      .find((n) => n.getAttribute("destId") === "2")
      .getAttribute("srcOrd"),
    "0",
  );
  assert.equal(await cycleZip.file(layoutPath).async("string"), await z.file(layoutPath).async("string"));
  await open("reopen-cycle.xlsx", cycleBytes);
  const reopened = (await modelOf(save)).sheets[0].images;
  assert.equal(reopened.find((i) => i.smartArt).shape.text, smartItem.shape.text);
  assert.ok(Math.abs(reopened.find((i) => i.name === "Nested").ext.width - 48) < 0.01);
  z.file(layoutPath, originalLayout);
  z.file(drawingPath, drawingBefore);
  await open("process.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  const model = await modelOf(save),
    images = model.sheets[0].images;
  const obj = images.find((i) => i.name === "Nested");
  assert.equal(obj.groupPath.length, 2);
  assert.equal(obj.ext.width, 40);
  assert.equal(obj.ext.height, 20);
  assert.equal(obj.tl.nativeColOff, 115 * 9525);
  assert.equal(obj.tl.nativeRowOff, 40 * 9525);
  assert.equal(obj.shape.rotation ?? obj.rotation, 90);
  const diagram = images.find((i) => i.smartArt);
  assert.equal(diagram.shape.text, "受付\n審査");
  assert.ok(await p.locator(".sheet-shape-text-block").filter({ hasText: "審査" }).count());
  const original = await emit("diagram", await save());
  for (const [, name] of input) {
    const path = "xl/diagrams/" + name + "1.xml";
    assert.equal(await original.file(path).async("string"), await z.file(path).async("string"));
  }
  diagram.shape.text = "受付\n承認";
  const sibling = images.find((i) => i.name === "Sibling");
  obj.tl.nativeColOff += 5 * 9525;
  obj.tl.nativeRowOff -= 4 * 9525;
  obj.ext.width += 2;
  obj.shape.rotation = 60;
  await open("diagram.html", standalone(model));
  const updated = await save(),
    newZip = await emit("diagram-edited", updated);
  const drawing = await part(newZip, drawingPath);
  assert.equal(all(drawing, "grpSp").length, 2);
  assert.equal(all(drawing, "relIds").length, 1);
  assert.equal(all(await part(newZip, "xl/diagrams/data1.xml"), "pt")[1].textContent, "承認");
  await open("smart-art.xlsx", updated);
  const after = (await modelOf(save)).sheets[0].images;
  assert.equal(after.find((i) => i.smartArt).shape.text, "受付\n承認");
  const moved = after.find((i) => i.name === "Nested");
  assert.deepEqual(moved.tl, obj.tl);
  assert.deepEqual(moved.ext, obj.ext);
  assert.equal(moved.shape.rotation, 60);
  assert.deepEqual(after.find((i) => i.name === "Sibling").tl, sibling.tl);
  const smartShape = p
    .locator(".sheet-image")
    .filter({ has: p.locator("[data-smart-layout]") })
    .first();
  await smartShape.dblclick();
  const editor = p.locator("#shapeTextEditor");
  await editor.waitFor({ timeout: 2500 });
  await editor.fill("受付\n承認");
  await editor.press("End");
  await editor.press("Enter");
  const cursor = await editor.evaluate(async (field) => {
    const selection = field.selectionStart;
    document.querySelector("#sheetHost").dispatchEvent(new Event("scroll"));
    await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    return field.isConnected && document.activeElement === field && field.selectionStart === selection;
  });
  assert.equal(cursor, true, "The SmartArt editor lost its caret on viewport refresh");
  await editor.press("Tab");
  await p.keyboard.insertText("承認");
  assert.equal(await editor.inputValue(), "受付\n承認\n\t承認");
  await p.locator('.sheet-cell[data-address="A1"]').first().click({ timeout: 2500 });
  await p.locator('[data-smart-layout="hierarchy"] [data-depth="1"]').first().waitFor();
  const nestedBytes = await save(),
    hierarchy = await emit("hierarchy", nestedBytes);
  const data = await part(hierarchy, "xl/diagrams/data1.xml");
  assert.equal(all(data, "pt").length, 4);
  const edges = all(data, "cxn");
  assert.equal(edges.length, 3);
  assert.equal(edges[2].getAttribute("srcId"), "2");
  await open("hierarchy.xlsx", nestedBytes);
  assert.equal(
    (await modelOf(save)).sheets[0].images.find((i) => i.smartArt).shape.text,
    "受付\n承認\n\t承認",
  );
  assert.equal(await p.locator("[data-smart-node]").count(), 3);
  await smartShape.dblclick();
  await editor.fill("受付\n承認\n\t確認");
  await p.locator('.sheet-cell[data-address="A1"]').first().click();
  const renamed = await JSZip.loadAsync(await save());
  const renamedData = await part(renamed, "xl/diagrams/data1.xml");
  const labels = new Map(all(renamedData, "pt").map((n) => [n.getAttribute("modelId"), n.textContent]));
  assert.equal(labels.get("2"), "承認");
  assert.equal(labels.get(edges[2].getAttribute("destId")), "確認");
  await smartShape.dblclick();
  await editor.fill("受付\n確認");
  await p.locator('.sheet-cell[data-address="A1"]').first().click();
  const removed = await save();
  const reduced = await part(await JSZip.loadAsync(removed), "xl/diagrams/data1.xml");
  const remaining = all(reduced, "pt").map((n) => n.getAttribute("modelId"));
  assert.ok(!remaining.includes("2"));
  assert.ok(
    all(reduced, "cxn").every(
      (e) => remaining.includes(e.getAttribute("srcId")) && remaining.includes(e.getAttribute("destId")),
    ),
  );
  await open("reduced.xlsx", removed);
  assert.equal((await modelOf(save)).sheets[0].images.find((i) => i.smartArt).shape.text, "受付\n確認");
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});
test("moving an obstacle reroutes an attached elbow, preserving both sites, then clears the detour", async (t) => {
  const { open, save, p, errors, prompts } = await session(t);
  const { book } = sample();
  await open("routes.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save);
  const start = shape("start", 1, 6),
    end = shape("end", 9, 6),
    block = shape("block", 5, 14),
    line = shape("line", 2.4, 7);
  Object.assign(line.shape, {
    type: "elbowConnector",
    text: "",
    lineEndArrow: true,
    points: { x1: 0, y1: 0.5, x2: 1, y2: 0.5 },
    connections: { start: { imageId: "start", site: "right" }, end: { imageId: "end", site: "left" } },
  });
  line.ext = { width: 420, height: 20 };
  model.sheets[0].images = [line, start, end, block];
  await open("connected.html", standalone(model));
  const node = (name) => p.locator(".sheet-image").filter({ hasText: name }).first();
  async function moveTo(y) {
    const b = await node("block").boundingBox();
    const x = b.x + b.width / 2;
    await p.mouse.move(x, b.y + 10);
    await p.mouse.down();
    await p.mouse.move(x, y + 10, { steps: 8 });
    await p.mouse.up();
  }
  const a = await node("start").boundingBox(),
    b = await node("block").boundingBox();
  await moveTo(a.y);
  const changed = (await modelOf(save)).sheets[0].images.find((i) => i.name === "line");
  assert.ok(changed.shape.route?.length >= 4, JSON.stringify(changed.shape.points));
  const bytes = await save(),
    z = await emit("connector", bytes),
    doc = await part(
      z,
      Object.keys(z.files).find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)),
    );
  assert.equal(one(doc, "stCxn").getAttribute("idx"), "3");
  assert.equal(one(doc, "endCxn").getAttribute("idx"), "1");
  assert.ok(all(doc, "lnTo").length >= 3);
  await open("bent.xlsx", bytes);
  const read = async () => (await modelOf(save)).sheets[0].images.find((i) => i.name === "line").shape;
  const reopened = await read();
  assert.equal(reopened.route.length, changed.shape.route.length);
  assert.equal(reopened.connections.start.site, "connection-3");
  await moveTo(b.y);
  assert.ok(!(await read()).route?.length);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("two-cell rich paragraphs follow their anchors and respect drawing print flags and repeated columns", async (t) => {
  const { open, save, p, errors, prompts } = await session(t);
  const { book, sheet } = sample();
  Object.assign(sheet.pageSetup, {
    printTitlesColumn: "A:A",
    printTitlesRow: "1:1",
    printArea: "A1:AC12",
    orientation: "portrait",
    fitToPage: false,
  });
  sheet.getCell("AC12").value = "last";
  await open("wide.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save);
  const a = shape("review", 1, 3),
    b = shape("private", 1, 8);
  const text = "部署確認\n重点项目";
  Object.assign(a.shape, {
    text,
    textFontSize: 10,
    textRuns: [
      { text: "部署", fontSize: 24, bold: true },
      { text: "確認\n重点项目", fontSize: 12, italic: true },
    ],
    textMargin: { left: 1, right: 1, top: 1, bottom: 1 },
    textLayout: {
      fit: "shrink",
      paragraphs: [
        { bullet: "•", indent: -12, left: 12 },
        { numbering: "arabicPeriod", startAt: 3, left: 12, indent: -12 },
      ],
    },
  });
  model.sheets[0].images = [a, b];
  await open("rich.html", standalone(model));
  const native = await JSZip.loadAsync(await save());
  const drawingPath = Object.keys(native.files).find((f) => /^xl\/drawings\/drawing\d+\.xml$/.test(f));
  assert.ok(native.file(drawingPath), JSON.stringify({ prompts, errors, files: Object.keys(native.files) }));
  const doc = await part(native, drawingPath);
  const [first, second] = all(doc, "oneCellAnchor");
  one(second, "clientData").setAttribute("fPrintsWithSheet", "0");
  const tag = (n) => doc.createElementNS(first.namespaceURI, "xdr:" + n);
  const anchor = tag("twoCellAnchor");
  for (const c of Array.from(first.children)) {
    if (c.localName !== "ext") anchor.append(c);
    else {
      const to = tag("to");
      for (const [k, v] of Object.entries({ col: 3, colOff: 0, row: 5, rowOff: 0 })) {
        const item = tag(k);
        item.textContent = v;
        to.append(item);
      }
      anchor.append(to);
    }
  }
  first.replaceWith(anchor);
  native.file(drawingPath, doc.documentElement.outerHTML);
  await open("anchors.xlsx", await native.generateAsync({ type: "nodebuffer" }));
  const before = await modelOf(save),
    s = before.sheets[0],
    image = s.images.find((i) => i.name === "review");
  assert.equal(image.br.nativeCol, 3);
  assert.equal(image.ext, null);
  assert.equal(image.shape.textLayout.paragraphs[0].indent, -12);
  const block = p.locator(".sheet-shape-text-block").filter({ hasText: "部署" }).first();
  assert.deepEqual(await block.locator(".sheet-shape-bullet").allTextContents(), ["•", "3."]);
  const size = await block.evaluate((n) => [
    n.closest(".sheet-image").offsetWidth,
    +n.style.zoom,
    n.getBoundingClientRect().height,
    n.closest(".sheet-image").offsetHeight,
  ]);
  assert.ok(size[1] > 0 && size[1] < 1 && size[2] <= size[3] + 1, JSON.stringify(size));
  s.columns[1] = { ...s.columns[1], width: 195 };
  image.shape.textColor = "#009966";
  await open("resize.html", standalone(before));
  const bytes = await save(),
    out = await emit("paragraphs", bytes),
    x = await part(
      out,
      Object.keys(out.files).find((f) => /^xl\/drawings\/drawing\d+\.xml$/.test(f)),
    );
  assert.ok(one(x, "buChar") && one(x, "buAutoNum"));
  assert.ok(all(x, "rPr").some((r) => r.getAttribute("sz") === "2400"));
  assert.equal(one(one(x, "twoCellAnchor"), "to").firstElementChild.textContent, "3");
  await open("resized.xlsx", bytes);
  assert.ok((await block.evaluate((n) => n.closest(".sheet-image").offsetWidth)) > size[0] + 50);
  await p.evaluate(() => {
    window.print = () => (window.didPrint = true);
  });
  await p.keyboard.press("Control+p");
  await p.waitForSelector(".print-dialog-preview-paper");
  await p.click('[data-data-dialog-action="print-now"]');
  await p.waitForFunction(() => window.didPrint);
  const pages = p.locator("#workbookPrintSurface .workbook-print-page");
  assert.ok((await pages.count()) >= 2);
  for (const page of await pages.all()) {
    assert.equal(await page.locator('col[data-print-col="1"]').count(), 1);
    assert.equal(await page.locator('tr[data-print-row="1"]').count(), 1);
    assert.match(await page.innerText(), /場所/);
    assert.equal(await page.locator('[aria-label="private"]').count(), 0);
  }
  assert.equal(await pages.locator('[aria-label="review"]').count(), 1);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("native stacked area combo and hierarchical ChartEx retain axes, gaps and refreshed category levels", async (t) => {
  const { open, save, p, edit, errors, prompts } = await session(t);
  const { book, sheet } = sample();
  for (const [i, v] of ["地区", "東", "東", "西"].entries()) sheet.getCell("D" + (i + 1)).value = v;
  for (const [i, v] of ["都市", "東京", "埼玉", "大阪"].entries()) sheet.getCell("E" + (i + 1)).value = v;
  await open("cities.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save);
  const types = ["combo", "sunburst", "boxWhisker", "funnel"];
  model.sheets[0].images = types.map((type, i) => ({
    id: type,
    name: type,
    tl: { col: (i % 2) * 5, row: 5 + Math.floor(i / 2) * 10 },
    ext: { width: 290, height: 185 },
    chart: {
      type,
      title: type,
      labels: ["東京", "埼玉", "大阪"],
      legend: { visible: false },
      axes: { value: { min: -10, max: 100 }, secondary: { min: 0, max: 1, reversed: true } },
      blankMode: "gap",
      ...(type === "sunburst" ? { labelsRef: "Sales!$D$2:$E$4" } : {}),
      series:
        type === "combo"
          ? [
              { name: "Plan", plotType: "area", grouping: "stacked", secondary: false, values: [10, 12, 14] },
              { name: "Extra", plotType: "area", grouping: "stacked", secondary: false, values: [5, 10, 12] },
              { name: "Ratio", plotType: "line", secondary: true, values: [0.3, null, 0.9] },
            ]
          : [
              {
                name: "Orders",
                values: [15, 5, 25],
                ...(type === "sunburst"
                  ? {
                      levels: [
                        ["東京", "埼玉", "大阪"],
                        ["東", "東", "西"],
                      ],
                    }
                  : {}),
              },
            ],
    },
  }));
  await open("advanced.html", standalone(model));
  const original = await save();
  await open("advanced.xlsx", original);
  const images = (await modelOf(save)).sheets[0].images;
  assert.deepEqual(images.map((i) => i.chart?.type).sort(), types.slice().sort());
  const combo = images.find((i) => i.chart.type === "combo").chart;
  assert.deepEqual(
    combo.series.map((s) => s.plotType),
    ["area", "area", "line"],
  );
  assert.deepEqual(combo.series[2].values, [0.3, null, 0.9]);
  assert.equal(combo.axes.secondary.reversed, true);
  assert.equal(combo.axes.value.min, -10);
  assert.equal(combo.series[1].grouping, "stacked");
  for (const image of images) {
    const svg = await p
      .locator('.sheet-image[data-image-id="' + image.id + '"] img')
      .first()
      .evaluate(async (el) => {
        await el.decode();
        return (await fetch(el.src)).text();
      });
    assert.ok(svg.includes('data-plot="' + image.chart.type + '"'), image.name);
    assert.doesNotMatch(svg, /NaN|undefined|Infinity/);
    if (image.chart.type === "combo") {
      assert.equal((svg.match(/<polygon/g) || []).length, 2);
      assert.equal((svg.match(/<polyline/g) || []).length, 2);
    }
    if (image.chart.type === "sunburst") assert.match(svg, /東 20/);
  }
  await edit("D2", "首都圏");
  await edit("E2", "横浜");
  const bytes = await save(),
    out = await emit("advanced", bytes);
  const charts = await Promise.all(
    Object.keys(out.files)
      .filter((f) => /^xl\/charts\/[^/]+\.xml$/.test(f))
      .map((f) => part(out, f)),
  );
  const tree = charts.find((doc) => one(doc, "series")?.getAttribute("layoutId") === "sunburst");
  const levels = all(one(tree, "strDim"), "lvl");
  assert.deepEqual(
    levels.map((l) => one(l, "pt").textContent),
    ["横浜", "首都圏"],
  );
  const area = charts.find((doc) => one(doc, "areaChart"));
  assert.equal(all(one(area, "areaChart"), "ser").length, 2);
  await open("updated.xlsx", bytes);
  const after = (await modelOf(save)).sheets[0].images.find((i) => i.chart.type === "sunburst").chart;
  assert.deepEqual(after.series[0].levels, [
    ["横浜", "埼玉", "大阪"],
    ["首都圏", "東", "西"],
  ]);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("column insertion and dragging keep fixed, move-only and resize-with-cells objects distinct", async (t) => {
  const { open, save, p, errors, prompts } = await session(t);
  const { book, sheet } = sample();
  sheet.getColumn(1).width = 21;
  const picture = book.addImage({ buffer: png, extension: "png" });
  for (const [index, editAs] of ["absolute", "oneCell", "twoCell"].entries()) {
    const row = 4 + index * 4;
    sheet.addImage(picture, { tl: { col: 1, row }, br: { col: 4, row: row + 2 }, editAs });
  }
  await open("modes.xlsx", await book.xlsx.writeBuffer());
  const positions = () =>
    p.locator(".sheet-image").evaluateAll((els) => els.map((el) => [el.offsetLeft, el.offsetWidth]));
  const before = await positions();
  assert.equal(before.length, 3);
  const insert = async (col) => {
    await p
      .locator('.column-header[data-col="' + col + '"]')
      .first()
      .click({ button: "right" });
    await p.click('[data-cell-menu-action="insert-entire-column"]');
  };
  await insert(1);
  const moved = await positions();
  assert.deepEqual(moved[0], before[0]);
  assert.ok(moved[1][0] > before[1][0] && moved[2][0] > before[2][0]);
  await insert(4);
  const widened = await positions();
  assert.deepEqual(widened[0], before[0]);
  assert.deepEqual(widened[1], moved[1]);
  assert.ok(widened[2][1] > moved[2][1]);
  const target = await p.locator(".sheet-image").nth(2).boundingBox();
  await p.mouse.move(target.x + 18, target.y + 12);
  await p.mouse.down();
  await p.mouse.move(target.x + 48, target.y + 20, { steps: 8 });
  await p.mouse.up();
  const final = await positions();
  assert.ok(final[2][0] > widened[2][0]);
  const bytes = await save();
  await open("modes-after.xlsx", bytes);
  const reopened = await positions();
  assert.deepEqual(reopened, final);
  const images = (await modelOf(save)).sheets[0].images;
  assert.deepEqual(
    images.map((i) => i.editAs),
    ["absolute", "oneCell", "twoCell"],
  );
  assert.ok(images[2].br && !images[2].ext);
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("specialized native plots update linked data and stay editable after Excel reopen", async (t) => {
  const { open, save, edit, p, prompts, errors } = await session(t);
  const book = new ExcelJS.Workbook(),
    sheet = book.addWorksheet("Sales");
  sheet.addRows([
    ["Day", "Open", "High", "Low", "Close", "Size"],
    ["M", 12, 25, 10, 18, 9],
    ["T", 14, 20, 11, 16, 15],
    ["W", 17, 24, 9, 13, 6],
  ]);
  await open("prices.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save);
  const cols = ["B", "C", "D", "E"].map((k, i) => ({
    name: sheet.getCell(k + "1").value,
    values: [2, 3, 4].map((n) => sheet.getCell(k + n).value),
    valuesRef: "Sales!$" + k + "$2:$" + k + "$4",
  }));
  const list = [
    ["doughnut", cols.slice(0, 2)],
    ["radar", cols.slice(1, 3)],
    ["stock", cols],
    [
      "bubble",
      [
        {
          ...cols[0],
          yValues: cols[1].values,
          yValuesRef: cols[1].valuesRef,
          bubbleSizes: [9, 15, 6],
          bubbleSizesRef: "Sales!$F$2:$F$4",
        },
      ],
    ],
  ];
  model.sheets[0].images = list.map(([type, series], i) => ({
    id: type,
    name: type,
    tl: { col: (i % 2) * 6, row: 5 + Math.floor(i / 2) * 11 },
    ext: { width: 310, height: 196 },
    chart: {
      type,
      series,
      title: type,
      labels: ["M", "T", "W"],
      ...(type !== "bubble" ? { labelsRef: "Sales!$A$2:$A$4" } : {}),
      holeSize: 65,
      firstSliceAng: 32,
      radarStyle: "filled",
      legend: { visible: false },
    },
  }));
  await open("plots.html", standalone(model));
  const first = await save();
  await open("native.xlsx", first);
  const inspect = async (changed) => {
    const images = (await modelOf(save)).sheets[0].images;
    assert.deepEqual(images.map((i) => i.chart?.type).sort(), list.map((x) => x[0]).sort());
    for (const { id, chart } of images) {
      const svg = await p
        .locator('.sheet-image[data-image-id="' + id + '"] img')
        .first()
        .evaluate(async (el) => {
          await el.decode();
          return (await fetch(el.src)).text();
        });
      assert.ok(svg.includes('data-native-plot="' + chart.type + '"'), chart.type);
      assert.doesNotMatch(svg, /NaN|Infinity|undefined/);
      if (chart.type === "bubble") {
        assert.deepEqual(chart.series[0].bubbleSizes, [changed ? 29 : 9, 15, 6]);
        assert.equal((svg.match(/<circle/g) || []).length, 3);
      } else {
        assert.ok(chart.series.some((s) => s.values[0] === (changed ? 34 : 25)));
        if (chart.type === "doughnut") assert.equal(chart.holeSize, 65);
        if (chart.type === "radar") assert.equal(chart.radarStyle, "filled");
      }
    }
  };
  await inspect(false);
  await edit("C2", "34");
  await edit("F2", "29");
  await inspect(true);
  const out = await save(),
    zip = await emit("native-plots", out);
  const parts = Object.keys(zip.files).filter((k) => /^xl\/charts\/chart[^/]+\.xml$/.test(k));
  assert.equal(parts.length, 4);
  for (const k of parts) {
    const doc = await part(zip, k);
    if (one(doc, "bubbleChart")) assert.equal(one(one(doc, "bubbleSize"), "v").textContent, "29");
    assert.ok(all(doc, "v").some((v) => v.textContent === "34"));
  }
  await open("updated.xlsx", out);
  await inspect(true);
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});
test("fractional fonts and rich runs survive save, print and fit-to-page pagination", async (t) => {
  const { open, save, p, prompts, errors } = await session(t);
  const { book, sheet } = sample();
  sheet.getColumn(1).width = 25;
  sheet.getRow(7).height = 28;
  sheet.getCell("A6").value = "単価";
  sheet.getCell("A6").font = { name: "Arial", size: 10.25 };
  sheet.getCell("A7").value = {
    richText: [
      { font: { name: "Arial", size: 9.75 }, text: "Alpha " },
      { font: { name: "Arial", size: 17.5, bold: true }, text: "東京都・大阪府" },
    ],
  };
  sheet.getCell("A7").alignment = { shrinkToFit: true };
  sheet.getRow(3).addPageBreak();
  Object.assign(sheet.pageSetup, { fitToPage: true, fitToWidth: 1, fitToHeight: 1, printArea: "A1:C9" });
  await open("fit.xlsx", await book.xlsx.writeBuffer());
  const model = await modelOf(save),
    runs = model.sheets[0].cells["7:1"].richText;
  assert.equal(runs[0].css.fontSize, "9.75pt");

  runs[1].css.fontFamily = '"Example Web Sans", "Noto Sans JP", sans-serif';
  await open("fit.html", standalone(model));
  const snapshot = () => p.locator("#sheetHost").screenshot({ animations: "disabled" });
  const before = await snapshot();
  const buffer = await save(),
    out = await emit("fractional", buffer);
  const styles = await part(out, "xl/styles.xml");
  assert.ok(all(styles, "sz").some((n) => n.getAttribute("val") === "10.25"));
  assert.ok(one(await part(out, sheetPath), "rowBreaks"));
  await open("reopen-fit.xlsx", buffer);
  assert.equal((await snapshot()).equals(before), true, "rendered worksheet changed");
  assert.deepEqual((await modelOf(save)).sheets[0].cells["7:1"].richText, runs);
  await p.evaluate(() => document.querySelector('[data-sheet-view="page-break"]').click());
  await p.waitForSelector('.sheet-view-guide.is-manual.is-suspended[data-page-break-axis="row"][data-page-break-index="4"]', {timeout:4000});
  assert.equal(await p.locator(".sheet-page-break-page").count(), 1);
  await p.keyboard.press("Control+p");
  await p.waitForSelector(".print-dialog-preview-paper");
  const rich = p.locator(".workbook-print-cell-text").filter({ hasText: "東京都" }).first().locator("span");
  const sizes = await rich.evaluateAll((ns) => ns.map((n) => parseFloat(getComputedStyle(n).fontSize)));
  assert.equal(sizes.length, 2);
  assert.ok(Math.abs(sizes[1] / sizes[0] - 17.5 / 9.75) < 0.01);
  await p.evaluate(() => {
    window.print = () => {
      window.printStarted = true;
    };
  });
  await p.click('[data-data-dialog-action="print-now"]');
  await p.waitForFunction(() => window.printStarted);
  assert.equal(await p.locator("#workbookPrintSurface .workbook-print-page").count(), 1);
  assert.equal(
    await p
      .locator("#workbookPrintSurface [data-print-range-bottom]")
      .getAttribute("data-print-range-bottom"),
    "9",
  );
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});

test("workbook alignment survives viewport replacement, editing and a native save", async (t) => {
  const { p, open, save, errors, prompts } = await session(t);
  const { book, sheet } = sample();
  sheet.getColumn(2).width = 30;
  sheet.getRow(14).height = 32;
  sheet.getCell("B14").value = "編集位置の確認";
  await open("align.xlsx", await book.xlsx.writeBuffer());
  const cell = p.locator('.sheet-cell[data-address="B14"]').first();
  await cell.click();
  for (const cmd of ["align-right", "valign-bottom"])
    await p.locator('[data-ribbon-command="' + cmd + '"]').first().click();

  async function checkAlignment() {
    await cell.dblclick({ position: { x: 8, y: 8 } });
    await p.locator("#sheetHost").evaluate((host) => host.dispatchEvent(new Event("scroll")));
    await cell.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    const fields = await cell.evaluate(el => {
      const style = getComputedStyle(el);
      return [el.isContentEditable, document.activeElement === el, style.textAlign, style.alignItems, parseFloat(style.paddingTop)];
    });
    assert.deepEqual(fields.slice(0, 3), [true, true, "right"]);
    assert.ok(["flex-end", "flow-end"].includes(fields[3]));
    assert.ok(fields[4] > 3);
    await p.keyboard.press("Escape");
  }
  await checkAlignment();
  await open("reopened-align.xlsx", await save());
  await checkAlignment();
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});
