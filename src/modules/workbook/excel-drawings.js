import { positionedInk } from "../editing/ink-anchors.js";
import { errorBarDesign } from "./excel-chart-analysis.js";
import { sliceStyledLine } from "../rendering/text-wrap.js";
import { paint, surface, effects, dashXml, paragraph, textOptions } from "./excel-drawing-style.js";
import { extendedXml, extendedTypes } from "../drawing/advanced-charts.js";
import { readDiagram } from "./excel-smart-art.js";
import { drawingAssets, writeAssets } from "./excel-drawing-assets.js";
import { snapshot, patchAnchor, patchPicture, staleMarkers } from "./excel-drawing-edits.js";
import { connectChart } from "./excel-pivot-charts.js";
import {
  add,
  child,
  children,
  contentType,
  descendants,
  escapeXml as esc,
  relation,
  relationships,
  relativePart,
  relId,
  relsPath,
  serialize,
  signature,
  xml,
} from "./excel-xml.js";
import { nativeChart, refreshChartPart, chartBindings } from "./excel-charts.js";
import { nativeAnchorFromSheetPixel } from "../editing/pointers-and-formula-evaluation.js";
import { inkStrokeBoundingBox } from "../ui/printing-and-home-tools.js";
import { isLineShapeType, normalizeShapeCustomPath } from "../drawing/shape-rendering.js";
import {
  coordinateToPixels,
  sheetColumnsRightToLeft,
  imageBoxToPixels,
  shapeTextPlainValue,
} from "../editing/selection-and-cell-text.js";

import { isPivotAnchor } from "./excel-pivots.js";

function chartDesign(chart) {
  if (!chart) return null;
  return signature({
    ...chart,
    labels: chart.labelsRef ? null : chart.labels,
    title: chart.titleRef ? null : chart.title,
    series: chart.series?.map((s) => ({
      ...s,
      name: s.nameRef ? null : s.name,
      values: s.valuesRef ? null : s.values,
      xValues: s.xValuesRef ? null : s.xValues,
      yValues: s.yValuesRef ? null : s.yValues,
      bubbleSizes: s.bubbleSizesRef ? null : s.bubbleSizes,
      ...errorBarDesign(s),
    })),
  });
}
function drawingKey(image) {
  // The SVG preview and the live data caches are derived, never use either as
  // evidence that a user changed the original drawing or the chart design.
  const { name, shape, tl, br, ext, editAs, groupId, rotation, hidden, chart } = image;
  const info = chart && {
    ...chart,
    labels: chart.labelsRef ? null : chart.labels,
    series: chart.series?.map((s) => ({
      ...s,
      values: s.valuesRef ? null : s.values,
      name: s.nameRef ? null : s.name,
      xValues: s.xValuesRef ? null : s.xValues,
      yValues: s.yValuesRef ? null : s.yValues,
      bubbleSizes: s.bubbleSizesRef ? null : s.bubbleSizes,
      ...errorBarDesign(s),
    })),
  };
  return signature({
    name,
    shape: chart ? null : shape,
    tl,
    br,
    ext,
    editAs,
    groupId,
    rotation,
    flipH: image.flipH,
    flipV: image.flipV,
    opacity: image.opacity,
    hidden: !!hidden,
    chart: info,
    crop: image.crop,
    picture: image.picture,
    hyperlink: image.hyperlink,
  });
}

export function relationshipAttributes(node) {
  return [node, ...node.getElementsByTagName("*")].flatMap((el) =>
    Array.from(el.attributes).filter(
      (a) => a.namespaceURI === "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    ),
  );
}

export async function readDrawings(zip, sheet, root, path, warnings) {
  const drawing = child(root, "drawing");
  if (!drawing) return;
  const rels = await relationships(zip, path);
  const entry = children(rels).find((el) => el.getAttribute("Id") === relId(drawing));
  const file = entry && relativePart(path, entry.getAttribute("Target"));
  const source = file && (await zip.file(file)?.async("text"));
  if (!source) {
    warnings.push("drawing");
    return;
  }
  const parts = await relationships(zip, file);
  const anchors = children(xml(source)).filter((a) =>
    /^(?:(twoCell|oneCell|absolute)Anchor|AlternateContent)$/.test(a.localName),
  );
  const saved = [];
  for (const [index, anchor] of anchors.entries()) {
    const items = sheet.images.filter((i) => i.excelAnchor === index);
    if (isPivotAnchor(anchor) && !relationshipAttributes(anchor).length) {
      (sheet.excelSlicerAnchors ||= []).push(serialize(anchor));
      // A slicer's fallback drawing must not also be exported as a textbox.
      sheet.images = sheet.images.filter((i) => i.excelAnchor !== index);
      continue;
    }
    if (["false", "0"].includes(child(anchor, "clientData")?.getAttribute("fPrintsWithSheet")))
      for (const item of items) item.printWithSheet = false;
    // Even fixed objects can be encoded with cell markers. Decouple the
    // displayed origin from later row/column edits, retaining the XML in full.
    if (anchor.localName === "twoCellAnchor" && !child(anchor, "grpSp")) {
      for (const item of items) {
        if (item.editAs === "twoCell") continue;
        const box = imageBoxToPixels(sheet, item);
        if (!box) continue;
        item.ext = { width: box.width, height: box.height };
        item.br = null;
        if (item.editAs === "absolute") {
          const scale = sheet.displayScale || 1;
          item.tl = {
            col: 0,
            row: 0,
            nativeCol: 0,
            nativeRow: 0,
            nativeColOff: emu((box.left - coordinateToPixels(sheet, "col", 0)) / scale),
            nativeRowOff: emu((box.top - coordinateToPixels(sheet, "row", 0)) / scale),
          };
        }
      }
    }
    if (child(anchor, "pic") && items.length === 1) {
      const [picture] = items;
      const attrs = relationshipAttributes(anchor);
      if (attrs.length === 1 && attrs[0].localName === "embed") {
        picture.excelPicture = {
          key: drawingKey(picture),
          anchor: serialize(anchor),
          base: snapshot(picture, sheet),
        };
        continue;
      }
    }
    let chartXml = null,
      assets = null;
    const attrs = relationshipAttributes(anchor);
    if (attrs.length === 1 && attrs[0].ownerElement.localName === "chart") {
      const rel = children(parts).find((el) => el.getAttribute("Id") === attrs[0].value);
      const target = rel && relativePart(file, rel.getAttribute("Target"));
      if (
        !rel?.getAttribute("Type")?.endsWith("/chartEx") &&
        target &&
        /^xl\/charts\/[^/]+\.xml$/.test(target)
      )
        chartXml = await zip.file(target)?.async("text");
      if (chartXml && relationshipAttributes(xml(chartXml)).length) chartXml = null;
      if (chartXml && zip.file(relsPath(target))) chartXml = null;
    }
    if (attrs.length && !chartXml) {
      try {
        assets = await drawingAssets(zip, file, parts, attrs);
        for (const item of items.filter((i) => i.shape?.graphicFrameKind === "SmartArt")) {
          const nv = descendants(anchor, "cNvPr").find(
            (n) => n.getAttribute("id") === String(item.excelObjectId),
          );
          const refs = descendants(nv?.parentNode.parentNode, "relIds")[0];
          const smart = readDiagram(
            assets,
            refs?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "dm"),
            refs?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "lo"),
          );
          if (smart) {
            item.shape.text = smart.text;
            item.smartArt = smart;
          }
        }
      } catch {
        warnings.push("drawing");
        continue;
      }
    }
    const group = child(anchor, "grpSp");
    const from = child(anchor, "from");
    const left = Number(child(from, "colOff")?.textContent || child(anchor, "pos")?.getAttribute("x") || 0);
    const top = Number(child(from, "rowOff")?.textContent || child(anchor, "pos")?.getAttribute("y") || 0);
    saved.push({
      assets,
      anchor: serialize(anchor),
      chartXml,
      members: items.map((image) => ({
        id: image.id,
        key: drawingKey(image),
        nv: image.excelObjectId,
        base: { ...snapshot(image, sheet), chartDesign: chartDesign(image.chart) },
        bindings: chartBindings(image.chart),
        ...(group
          ? {
              relative: {
                x: (image.tl.nativeColOff - left) / 9525 + image.ext.width / 2,
                y: (image.tl.nativeRowOff - top) / 9525 + image.ext.height / 2,
              },
            }
          : {}),
      })),
    });
  }
  if (saved.length) sheet.excelAnchors = saved;
}

function emu(n) {
  return Math.round((Number(n) || 0) * 9525);
}

function marker(sheet, pos, name) {
  function axis(key) {
    const col = key === "col";
    const value = Number(pos[col ? "nativeCol" : "nativeRow"] ?? pos[key]) || 0;
    const i = Math.max(0, Math.floor(value));
    const item = col ? sheet.columns[i] : sheet.rows[i];
    const size =
      (col ? item?.width || sheet.defaultColumnWidth : item?.height || sheet.defaultRowHeight) || 0;
    const offset =
      pos[col ? "nativeColOff" : "nativeRowOff"] ?? emu((size * (value - i)) / (sheet.displayScale || 1));
    return `<xdr:${key}>${i}</xdr:${key}><xdr:${key}Off>${Math.round(Number(offset) || 0)}</xdr:${key}Off>`;
  }
  return `<xdr:${name}>${axis("col")}${axis("row")}</xdr:${name}>`;
}

function textBody(shape) {
  const text = shapeTextPlainValue(shape);
  if (!text && shape.type !== "textBox") return "";
  const align = { left: "l", right: "r", center: "ctr" }[shape.textAlign] || "ctr";
  const anchor = { top: "t", bottom: "b", middle: "ctr" }[shape.textVAlign] || "ctr";
  const margin = shape.textMargin || {};
  const family = esc((shape.textFontFamily || "").split(",")[0].replace(/['"]/g, "").trim());
  let start = 0;
  const styled = shape.textRuns?.map((r) => r.text).join("") === text;
  const paragraphs = String(text)
    .split(/\r?\n/)
    .map((line, i) => {
      const pieces = styled ? sliceStyledLine(shape.textRuns, start, start + line.length) : [];
      start += line.length + 1;
      const runs = (pieces.length ? pieces : [{ text: line }])
        .map((run) => {
          const size = Math.round((Number(run.fontSize ?? shape.textFontSize) || 11) * 100);
          const face = run.fontFamily
            ? esc(run.fontFamily.split(",")[0].replace(/['"]/g, "").trim())
            : family;
          const font = face ? `<a:latin typeface="${face}"/><a:ea typeface="${face}"/>` : "";
          return `<a:r><a:rPr sz="${size}" b="${+!!(run.bold ?? shape.textBold)}" i="${+!!(run.italic ?? shape.textItalic)}" u="${(run.underline ?? shape.textUnderline) ? "sng" : "none"}">${paint(run.color || shape.textColor || "#000000")}${font}</a:rPr><a:t>${esc(run.text)}</a:t></a:r>`;
        })
        .join("");
      return "<a:p>" + paragraph(shape.textLayout?.paragraphs?.[i], align) + runs + "</a:p>";
    })
    .join("");
  return `<xdr:txBody><a:bodyPr anchor="${anchor}" lIns="${emu(margin.left)}" tIns="${emu(margin.top)}" rIns="${emu(margin.right)}" bIns="${emu(margin.bottom)}"${textOptions(shape.textLayout)}<a:lstStyle/>${paragraphs}</xdr:txBody>`;
}

function connection(side, info, ids) {
  const id = ids.get(info?.imageId);
  if (!id) return "";
  const match = /^connection-(\d+)$/.exec(info.site);
  const idx = match
    ? +match[1]
    : ({ top: 0, left: 1, bottom: 2, right: 3, north: 0, west: 1, south: 2, east: 3 }[info.site] ?? 0);
  return `<a:${side}Cxn id="${id}" idx="${idx}"/>`;
}

function arrow(end, enabled, type) {
  const style = /^(triangle|stealth|diamond|oval|arrow)$/.test(type) ? type : "triangle";
  return enabled ? `<a:${end}End type="${style}"/>` : "";
}

function preset(shape) {
  const t = shape.type;
  const alias = {
    oval: "ellipse",
    textBox: "rect",
    rightTriangle: "rtTriangle",
    cross: "plus",
    snipRect: "snip1Rect",
    roundSnipRect: "round1Rect",
    elbowConnector: "bentConnector3",
    curvedConnector: "curvedConnector3",
    arrow: "straightConnector1",
    doubleArrow: "straightConnector1",
    line: "straightConnector1",
    star: "star5",
  };
  const raw = shape.sourcePreset || alias[t] || t;
  return /^[a-zA-Z][a-zA-Z0-9]*$/.test(raw) && !["custom", "graphicFrame", "customPath"].includes(raw)
    ? raw
    : "rect";
}

// A freeform is editable in Excel. Keep the original control points when
// converting pen strokes instead of rasterizing or sampling the SVG preview.
function freeformXml(shape) {
  const path = shape.route?.length
    ? { commands: shape.route.map((p, i) => ({ cmd: i ? "L" : "M", points: [p] })) }
    : shape[inkSource]
      ? shape.customPath
      : normalizeShapeCustomPath(shape.customPath);
  if (!path) return "";
  const tags = { M: "moveTo", L: "lnTo", C: "cubicBezTo", Q: "quadBezTo" };
  const units = (n) => Math.round(n * 100000);
  const parts = path.commands.map(({ cmd, points }) => {
    if (cmd === "Z") return "<a:close/>";
    const tag = tags[cmd];
    const pts = points.map((p) => '<a:pt x="' + units(p.x) + '" y="' + units(p.y) + '"/>').join("");
    return "<a:" + tag + ">" + pts + "</a:" + tag + ">";
  });
  return (
    '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="100000" h="100000">' +
    parts.join("") +
    "</a:path></a:pathLst></a:custGeom>"
  );
}

const inkSource = Symbol("inkSource");
function inkDrawing(sheet, stroke, index) {
  const box = inkStrokeBoundingBox(stroke);
  // Inverting the displayed point loses the original cell when its track
  // is hidden or narrower than the in-cell offset.
  function marker(axis, pixel) {
    const index = stroke.cellAnchor?.[axis] - 1;
    if (Number.isInteger(index)) {
      const edge = index + Number(axis === "col" && sheetColumnsRightToLeft(sheet));
      const offset = pixel - coordinateToPixels(sheet, axis, edge);
      if (offset >= 0) return { index, offsetEmu: emu(offset / (sheet.displayScale || 1)) };
    }
    return nativeAnchorFromSheetPixel(sheet, axis, pixel);
  }
  const col = marker("col", box.left);
  const row = marker("row", box.top);
  const commands = stroke.points.map(({ x, y }, i) => ({
    cmd: i ? "L" : "M",
    points: [{ x: (x - box.left) / box.width, y: (y - box.top) / box.height }],
  }));
  return {
    id: Symbol("ink"),
    name: stroke.name || "Ink " + (index + 1),
    tl: {
      col: col.index,
      row: row.index,
      nativeCol: col.index,
      nativeRow: row.index,
      nativeColOff: col.offsetEmu,
      nativeRowOff: row.offsetEmu,
    },
    ext: { width: box.width, height: box.height },
    shape: {
      type: "customPath",
      [inkSource]: true,
      customPath: { commands },
      outlineWidth: stroke.width,
      outlineColor: stroke.color,
      opacity: stroke.opacity,
      fillColor: "none",
    },
  };
}

function shapeXml(image, props, ids, transform) {
  const s = image.shape;
  const line = isLineShapeType(s.type);
  const sites = connection("st", s.connections?.start, ids) + connection("end", s.connections?.end, ids);
  const arrows =
    arrow("head", s.lineStartArrow, s.lineStartArrowType) + arrow("tail", s.lineEndArrow, s.lineEndArrowType);
  const edge = `<a:ln w="${Math.max(0, emu(s.outlineWidth))}">${paint(s.outlineWidth === 0 ? "none" : s.outlineColor, s.opacity)}${dashXml(s)}${arrows}</a:ln>`;
  const geometry = freeformXml(s) || `<a:prstGeom prst="${preset(s)}"><a:avLst/></a:prstGeom>`;
  const body = `<xdr:spPr>${transform}${geometry}${line ? "" : surface(s)}${edge}${effects(s)}</xdr:spPr>`;
  if (line)
    return `<xdr:cxnSp><xdr:nvCxnSpPr>${props}<xdr:cNvCxnSpPr>${sites}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr>${body}</xdr:cxnSp>`;
  return `<xdr:sp><xdr:nvSpPr>${props}<xdr:cNvSpPr${s.type === "textBox" ? ' txBox="1"' : ""}/></xdr:nvSpPr>${body}${textBody(s)}</xdr:sp>`;
}

function newAnchor(sheet, image, ids, rid) {
  const props = `<xdr:cNvPr id="${ids.get(image.id)}" name="${esc(image.name || image.id)}" hidden="${+!!image.hidden}"/>`;
  const s = image.shape || {},
    p = s.route ? null : s.points;
  const box = imageBoxToPixels(sheet, image) || {
    left: 0,
    top: 0,
    width: image.ext?.width || 1,
    height: image.ext?.height || 1,
  };
  const x = emu(box.left - coordinateToPixels(sheet, "col", 0)),
    y = emu(box.top - coordinateToPixels(sheet, "row", 0));
  const ext = `cx="${Math.max(1, emu(box.width))}" cy="${Math.max(1, emu(box.height))}"`;
  const flipH = p ? p.x1 > p.x2 : !!s.flipH,
    flipV = p ? p.y1 > p.y2 : !!s.flipV;
  const transform = `<a:xfrm flipH="${+flipH}" flipV="${+flipV}" rot="${Math.round(60000 * (Number(image.rotation ?? s.rotation) || 0))}"><a:off x="${x}" y="${y}"/><a:ext ${ext}/></a:xfrm>`;
  const chartElement = extendedTypes.includes(image.chart?.type)
    ? `<a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="${rid}"/></a:graphicData>`
    : `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${rid}"/></a:graphicData>`;
  const body = rid
    ? `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${props}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="${x}" y="${y}"/><a:ext ${ext}/></xdr:xfrm><a:graphic>${chartElement}</a:graphic></xdr:graphicFrame>`
    : shapeXml(image, props, ids, transform);
  const fixed = image.editAs === "absolute";
  const start = fixed ? '<xdr:pos x="' + x + '" y="' + y + '"/>' : marker(sheet, image.tl || {}, "from");
  const tag = fixed ? "absoluteAnchor" : image.br && !image.ext ? "twoCellAnchor" : "oneCellAnchor";
  const end = tag === "twoCellAnchor" ? marker(sheet, image.br, "to") : `<xdr:ext ${ext}/>`;
  return xml(
    `<xdr:${tag} xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${start}${end}${body}<xdr:clientData${image.printWithSheet === false ? ' fPrintsWithSheet="0"' : ""}/></xdr:${tag}>`,
  );
}

export function nativeObject(image) {
  return !!(image.chart?.series?.length || image.shape);
}

export async function drawingTarget(zip, sheetPath, root, types, index) {
  const links = await relationships(zip, sheetPath);
  const drawing = child(root, "drawing");
  if (drawing) {
    const rel = children(links).find((el) => el.getAttribute("Id") === relId(drawing));
    const path = relativePart(sheetPath, rel.getAttribute("Target"));
    return { path, doc: xml(await zip.file(path).async("text")) };
  }
  // ExcelJS numbers drawings independently of worksheets.
  const path = "xl/drawings/drawing" + (100000 + index) + ".xml";
  const rid = relation(links, "drawing", "../drawings/drawing" + (100000 + index) + ".xml");
  const next = children(root).find((el) =>
    /^(legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)$/.test(
      el.localName,
    ),
  );
  const ref = add(root, "drawing", {}, next);
  ref.setAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r:id", rid);
  zip.file(relsPath(sheetPath), serialize(links));
  contentType(types, path, "application/vnd.openxmlformats-officedocument.drawing+xml");
  return {
    path,
    doc: xml('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'),
  };
}

export async function writeDrawings(
  zip,
  sheet,
  sheetPath,
  root,
  types,
  index,
  warn,
  hasPivots = false,
  plans = [],
) {
  const slicers = hasPivots ? sheet.excelSlicerAnchors || [] : [];
  const objects = [...(sheet.images || [])];
  for (const [i, stroke] of positionedInk(sheet).entries()) {
    if (stroke.points?.length > 1) objects.push(inkDrawing(sheet, stroke, i));
  }
  const images = objects.filter(nativeObject);
  if (!sheet.excelAnchors?.length && !slicers.length && !images.length && !child(root, "drawing")) return;
  const { path, doc } = await drawingTarget(zip, sheetPath, root, types, index);
  const rels = await relationships(zip, path);
  const originals = new Map();
  const previousIds = new Map();
  const byId = new Map(objects.map((image) => [image.id, image]));
  const ids = new Map();
  let id = Math.max(0, ...descendants(doc, "cNvPr").map((el) => Number(el.getAttribute("id")) || 0));
  for (const source of slicers) {
    const anchor = xml(source);
    if (
      [...descendants(anchor, "slicer"), ...descendants(anchor, "timeslicer")].some((n) =>
        hasPivots.has?.(n.getAttribute("name")),
      )
    )
      continue;
    if (!isPivotAnchor(anchor) || relationshipAttributes(anchor).length) {
      warn("pivot", sheet.name);
      continue;
    }
    for (const nv of descendants(anchor, "cNvPr")) nv.setAttribute("id", String(++id));
    doc.appendChild(anchor);
  }
  for (const image of objects) ids.set(image.id, ++id);
  for (const saved of sheet.excelAnchors || []) {
    for (const item of saved.members)
      if (item.nv && ids.has(item.id)) previousIds.set(String(item.nv), ids.get(item.id));
    if (
      saved.members.every((item) => {
        const image = byId.get(item.id);
        if (!image) return false;
        if (item.key === drawingKey(image)) return true;
        return (
          item.base &&
          (item.base.groupId || "") === (image.groupId || "") &&
          (!image.chart ||
            image.chart.combo ||
            image.chart.extended ||
            saved.assets ||
            (saved.chartXml && item.base.style && item.base.chartDesign === chartDesign(image.chart))) &&
          (!image.shape ||
            !isLineShapeType(image.shape.type) ||
            !item.base.style ||
            item.base.style.connections === signature([image.shape.connections]))
        );
      })
    ) {
      for (const item of saved.members) originals.set(item.id, saved);
    }
  }
  for (const saved of sheet.excelAnchors || []) {
    if (saved.members.length) continue;
    const anchor = xml(saved.anchor);
    if (saved.assets)
      await writeAssets(zip, types, path, rels, relationshipAttributes(anchor), saved.assets, null, (src) =>
        refreshChartPart(src, index),
      );
    for (const nv of descendants(anchor, "cNvPr")) nv.setAttribute("id", String(++id));
    doc.appendChild(anchor);
  }
  const groups = new Map();
  function append(image, anchor) {
    doc.appendChild(anchor);
    if (!image.groupId) return;
    if (!groups.has(image.groupId)) groups.set(image.groupId, []);
    groups.get(image.groupId).push({ image, anchor, box: imageBoxToPixels(sheet, image) });
  }
  const refreshFor = (saved) => (src, path) => {
    const member = saved.members.find((m) => byId.get(m.id)?.chart?.sourcePath === path);
    return refreshChartPart(src, index, member?.bindings, byId.get(member?.id)?.chart);
  };
  const appended = new Set();
  const pictureNodes = children(doc).filter((n) => child(n, "pic"));
  let pic = 0;
  for (const image of objects) {
    const saved = originals.get(image.id);
    if (saved && !nativeObject(image) && image.src && pictureNodes[pic]) pictureNodes[pic++].remove();
    if (!saved && !nativeObject(image)) {
      if (!image.src || !pictureNodes[pic]) continue;
      const picNode = pictureNodes[pic++];
      const nv = descendants(picNode, "cNvPr")[0];
      if (nv) nv.setAttribute("id", String(ids.get(image.id)));
      if (image.excelPicture?.anchor) {
        // Reuse the original crop, effects and anchor. Bind to the actual media
        // part ExcelJS wrote, never to an old or dangling relationship.
        const original = xml(image.excelPicture.anchor);
        const attrs = relationshipAttributes(original);
        const embed = relationshipAttributes(picNode).find((a) => a.localName === "embed");
        if (embed && attrs.length === 1 && attrs[0].localName === "embed" && child(original, "pic")) {
          attrs[0].value = embed.value;
          descendants(original, "cNvPr")[0].setAttribute(
            "id",
            descendants(picNode, "cNvPr")[0].getAttribute("id"),
          );
          if (image.excelPicture.key !== drawingKey(image) || staleMarkers(sheet, original, image))
            patchPicture(original, image, sheet, image.excelPicture.base);
          picNode.remove();
          append(image, original);
          continue;
        }
      }
      patchPicture(picNode, image, sheet);
      append(image, picNode);
      continue;
    }
    if (saved && appended.has(saved)) continue;
    const anchor = saved ? xml(saved.anchor) : null;
    let rid = "";
    if (!saved?.assets && (saved?.chartXml || image.chart?.series?.length)) {
      const chartName = "chart" + (index + 1) + "_" + ids.get(image.id) + ".xml";
      const extended = extendedTypes.includes(image.chart?.type);
      if (
        !saved &&
        !extended &&
        !["bar", "column", "line", "area", "pie", "scatter", "combo", "stock", "bubble", "radar", "doughnut"].includes(image.chart.type)
      )
        warn("chartExtras", image.name);
      const rebuilt =
        image.chart?.pivotId && sheet.tables?.some((t) => t.id === image.chart.pivotId && t.pivotLayout);
      const source = extended
        ? extendedXml(image.chart)
        : connectChart(
            saved?.chartXml && !rebuilt
              ? refreshChartPart(saved.chartXml, index, saved.members[0]?.bindings, image.chart)
              : nativeChart(image.chart),
            sheet,
            image.chart,
            plans,
          );
      zip.file("xl/charts/" + chartName, source);
      contentType(
        types,
        "xl/charts/" + chartName,
        extended
          ? "application/vnd.ms-office.chartex+xml"
          : "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
      );
      rid = relation(rels, "chart", "../charts/" + chartName);
      if (extended)
        children(rels)
          .find((n) => n.getAttribute("Id") === rid)
          .setAttribute("Type", "http://schemas.microsoft.com/office/2014/relationships/chartEx");
    }
    if (anchor) {
      appended.add(saved);
      if (
        saved.members.some(
          (m) => m.key !== drawingKey(byId.get(m.id)) || staleMarkers(sheet, anchor, byId.get(m.id)),
        )
      )
        patchAnchor(anchor, saved, byId, sheet, (i) => newAnchor(sheet, i, ids, ""));
      if (saved.assets) {
        const edited = saved.members
          .map((m) => byId.get(m.id))
          .filter((i) => i.smartArt && i.shape.text !== i.smartArt.text)
          .map((i) => ({ text: i.shape.text, path: i.smartArt.path }));
        await writeAssets(
          zip,
          types,
          path,
          rels,
          relationshipAttributes(anchor),
          saved.assets,
          edited,
          refreshFor(saved),
        );
      } else
        for (const attr of relationshipAttributes(anchor)) {
          if (!rid || attr.ownerElement.localName !== "chart") throw new Error("Invalid drawing reference");
          attr.value = rid;
        }
      for (const nv of descendants(anchor, "cNvPr"))
        nv.setAttribute("id", previousIds.get(nv.getAttribute("id")) || ++id);
      for (const site of [...descendants(anchor, "stCxn"), ...descendants(anchor, "endCxn")]) {
        const mapped = previousIds.get(site.getAttribute("id"));
        if (mapped) site.setAttribute("id", mapped);
        else site.remove();
      }
      doc.appendChild(anchor);
    } else {
      if ((image.shape?.customPath && !freeformXml(image.shape)) || (image.shape?.graphicFrameKind && !rid))
        warn("drawing", image.name);
      append(image, newAnchor(sheet, image, ids, rid));
    }
  }
  for (const members of groups.values()) {
    if (members.length < 2 || members.some((m) => !m.box)) continue;
    const x = Math.min(...members.map((m) => m.box.left)),
      y = Math.min(...members.map((m) => m.box.top));
    const cx = emu(Math.max(...members.map((m) => m.box.left + m.box.width)) - x),
      cy = emu(Math.max(...members.map((m) => m.box.top + m.box.height)) - y);
    const off = `x="${emu(x - coordinateToPixels(sheet, "col", 0))}" y="${emu(y - coordinateToPixels(sheet, "row", 0))}"`;
    const ext = `cx="${cx}" cy="${cy}"`;
    const pos = (axis) => nativeAnchorFromSheetPixel(sheet, axis, axis === "col" ? x : y);
    const col = pos("col"),
      row = pos("row");
    const from = marker(
      sheet,
      {
        nativeCol: col.index,
        nativeRow: row.index,
        nativeColOff: col.offsetEmu,
        nativeRowOff: row.offsetEmu,
      },
      "from",
    );
    const name = esc(members[0].image.groupName || "Group");
    const anchor = xml(
      `<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${from}<xdr:ext ${ext}/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${++id}" name="${name}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off ${off}/><a:ext ${ext}/><a:chOff ${off}/><a:chExt ${ext}/></a:xfrm></xdr:grpSpPr></xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>`,
    );
    doc.insertBefore(anchor, members[0].anchor);
    for (const m of members) {
      const obj = children(m.anchor).find((n) =>
        ["sp", "cxnSp", "graphicFrame", "pic"].includes(n.localName),
      );
      if (!obj) throw Error("Cannot place group member");
      child(anchor, "grpSp").appendChild(obj);
      m.anchor.remove();
    }
  }
  // Some producers put editAs on single-cell anchors. Excel only permits it on two-cell anchors.
  for (const tag of ["oneCellAnchor", "absoluteAnchor"])
    for (const node of descendants(doc, tag)) node.removeAttribute("editAs");
  zip.file(path, serialize(doc));
  if (children(rels).length) zip.file(relsPath(path), serialize(rels));
}
