// ExcelJS omits chartsheets. Give them their own slot before resolving local
// names and references. Reuse the existing DrawingML reader/editor/writer.
import {
  child,
  children,
  descendants,
  xml,
  serialize,
  relativePart,
  relsPath,
  relationships,
  relId,
  contentType,
  typesOf,
} from "./excel-xml.js";
const book = "xl/workbook.xml",
  typesPath = "[Content_Types].xml";
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";
const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const find = (links, element) =>
  children(links).find((n) => n.getAttribute("Id") === relId(element) && !n.hasAttribute("TargetMode"));
export async function prepareChartSheets(zip, workbook) {
  const result = new Map();
  if (!zip.file(/^xl\/chartsheets\/[^/]+\.xml$/i).length) return result;
  const root = xml(await zip.file(book).async("text")),
    links = await relationships(zip, book);
  for (const [i, item] of children(child(root, "sheets"), "sheet").entries()) {
    const name = item.getAttribute("name");
    let sheet = workbook.getWorksheet(name);
    const link = find(links, item);
    if (link?.getAttribute("Type")?.endsWith("/chartsheet")) {
      const path = relativePart(book, link.getAttribute("Target"));
      const source = await zip.file(path)?.async("text");
      if (!source || xml(source).localName !== "chartsheet") throw Error("Invalid chart sheet: " + name);
      sheet ??= workbook.addWorksheet(name);
      sheet.state = item.getAttribute("state") || "visible";
      result.set(name, { source, path });
    }
    if (sheet) sheet.orderNo = i;
  }
  return result;
}
export function bindChartSheets(model, originals) {
  for (const sheet of model.sheets) {
    const saved = originals.get(sheet.name);
    if (!saved) continue;
    sheet.chartSheet = true;
    sheet.showGridLines = false;
    sheet.showHeadings = false;
    sheet.nativeChartSheet = saved;
  }
}
async function checkDrawing(zip, owner, drawing) {
  const rel = find(await relationships(zip, owner), drawing);
  if (!rel?.getAttribute("Type")?.endsWith("/drawing")) throw Error("drawing link");
  const path = relativePart(owner, rel.getAttribute("Target"));
  const body = xml(await zip.file(path).async("text"));
  const charts = descendants(body, "chart"),
    links = await relationships(zip, path);
  if (!charts.length) throw Error("chart");
  for (const chart of charts) {
    const link = find(links, chart);
    if (!link?.getAttribute("Type")?.match(/\/chart(Ex)?$/)) throw Error("chart link");
    const source = await zip.file(relativePart(path, link.getAttribute("Target")))?.async("text");
    if (!source || xml(source).localName !== "chartSpace") throw Error("chart XML");
  }
  return charts.length;
}
// Run last, after the worksheet-indexed audits. Do not discard grid data
// if a user has converted the sheet into an ordinary worksheet.
export async function writeChartSheets(zip, model, report) {
  if (!model.sheets.some((s) => s.chartSheet)) return;
  const root = xml(await zip.file(book).async("text")),
    links = await relationships(zip, book);
  const types = xml(await zip.file(typesPath).async("text"));
  const converted = [];
  for (const [i, node] of children(child(root, "sheets"), "sheet").entries()) {
    const sheet = model.sheets[i];
    if (!sheet?.chartSheet) continue;
    try {
      const link = find(links, node),
        from = relativePart(book, link.getAttribute("Target"));
      const worksheet = xml(await zip.file(from).async("text"));
      if (descendants(worksheet, "c").length || sheet.tables?.length || sheet.merges?.length)
        throw Error("grid data");
      const drawing = child(worksheet, "drawing");
      const count = await checkDrawing(zip, from, drawing);
      const native = sheet.nativeChartSheet;
      const out = native
        ? xml(native.source)
        : xml(
            '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' +
              ns +
              '"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing/></chartsheet>',
          );
      if (out.localName !== "chartsheet" || !child(out, "drawing")) throw Error("chartsheet");
      const rels = await relationships(zip, from);
      if (children(rels).some((n) => n.getAttribute("Id") !== relId(drawing)))
        throw Error("additional worksheet links");
      const originalDrawing = child(out, "drawing");
      if (descendants(out, "*").some((n) => n !== originalDrawing && relId(n)))
        throw Error("additional chartsheet links");
      originalDrawing.setAttributeNS(ns, "r:id", relId(drawing));
      const view = child(child(out, "sheetViews"), "sheetView");
      if (view) {
        if (+child(child(root, "bookViews"), "workbookView")?.getAttribute("activeTab") === i)
          view.setAttribute("tabSelected", "1");
        else view.removeAttribute("tabSelected");
      }
      let next = i + 1;
      let target = /^xl\/chartsheets\/sheet\d+\.xml$/.test(native?.path)
        ? native.path
        : "xl/chartsheets/sheet" + next + ".xml";
      while (zip.file(target)) target = "xl/chartsheets/sheet" + ++next + ".xml";
      zip.file(target, serialize(out));
      zip.file(relsPath(target), serialize(rels));
      link.setAttribute("Type", ns + "/chartsheet");
      link.setAttribute("Target", target.slice(3));
      children(types, "Override")
        .find((n) => n.getAttribute("PartName") === "/" + from)
        ?.remove();
      contentType(types, target, mime);
      zip.remove(from);
      zip.remove(relsPath(from));
      converted.push({ target, count, name: sheet.name, index: i });
    } catch (error) {
      report?.("loss", sheet.name + " / chartsheet / " + error.message);
    }
  }
  if (!converted.length) return;
  zip.file(relsPath(book), serialize(links));
  zip.file(typesPath, serialize(types));
  const finalLinks = await relationships(zip, book),
    typeOf = typesOf(xml(await zip.file(typesPath).async("text")));
  for (const { target, count, name, index } of converted) {
    try {
      const entry = children(child(root, "sheets"), "sheet")[index],
        link = find(finalLinks, entry);
      const out = xml(await zip.file(target).async("text"));
      if (
        entry.getAttribute("name") !== name ||
        link?.getAttribute("Type") !== ns + "/chartsheet" ||
        relativePart(book, link.getAttribute("Target")) !== target ||
        typeOf(target) !== mime ||
        out.localName !== "chartsheet" ||
        (await checkDrawing(zip, target, child(out, "drawing"))) !== count
      )
        throw Error("invalid");
    } catch {
      report?.("loss", name + " / " + target);
    }
  }
}
