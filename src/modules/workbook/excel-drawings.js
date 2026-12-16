import {connectChart} from "./excel-pivot-charts.js";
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
import { nativeChart, refreshChartPart } from "./excel-charts.js";
import { nativeAnchorFromSheetPixel } from "../editing/pointers-and-formula-evaluation.js";
import { inkStrokeBoundingBox } from "../ui/printing-and-home-tools.js";
import { isLineShapeType, normalizeShapeCustomPath } from "../drawing/shape-rendering.js";
import {
  coordinateToPixels,
  imageBoxToPixels,
  shapeTextPlainValue,
} from "../editing/selection-and-cell-text.js";

import { isPivotAnchor } from "./excel-pivots.js";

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
  const anchors = children(xml(source)).filter((a) => /^(twoCell|oneCell|absolute)Anchor$/.test(a.localName));
  const saved = [];
  for (const [index, anchor] of anchors.entries()) {
    const items = sheet.images.filter((i) => i.excelAnchor === index);
    if (isPivotAnchor(anchor) && !relationshipAttributes(anchor).length) {
      (sheet.excelSlicerAnchors ||= []).push(serialize(anchor));
      // A slicer's fallback drawing must not also be exported as a textbox.
      sheet.images = sheet.images.filter(i=>i.excelAnchor!==index);
      continue;
    }
    if (!items.length) {
      warnings.push("drawing");
      continue;
    }
    if (child(anchor, "pic") && items.length === 1) {
      const [picture] = items;
      const attrs = relationshipAttributes(anchor);
      if (attrs.length === 1 && attrs[0].localName === "embed") {
        picture.excelPicture = { key: drawingKey(picture), anchor: serialize(anchor) };
      } else if (attrs.length > 1) warnings.push("drawing");
      continue;
    }
    let chartXml = null;
    const attrs = relationshipAttributes(anchor);
    if (attrs.length === 1 && attrs[0].ownerElement.localName === "chart") {
      const rel = children(parts).find((el) => el.getAttribute("Id") === attrs[0].value);
      const target = rel && relativePart(file, rel.getAttribute("Target"));
      if (target && /^xl\/charts\/[^/]+\.xml$/.test(target)) chartXml = await zip.file(target)?.async("text");
      if (chartXml && relationshipAttributes(xml(chartXml)).length) chartXml = null;
      if (chartXml && zip.file(relsPath(target))) warnings.push("chartExtras");
    }
    if (attrs.length && !chartXml) {
      warnings.push("drawing");
      continue;
    }
    saved.push({
      anchor: serialize(anchor),
      chartXml,
      members: items.map((image) => ({ id: image.id, key: drawingKey(image), nv: image.excelObjectId })),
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

function paint(color, opacity = 1) {
  if (!color || /^(none|transparent)$/.test(color)) return "<a:noFill/>";
  const rgb = color.match(/^#([a-f0-9]{6})$/i)?.[1] || "000000";
  const alpha = opacity >= 0 && opacity < 1 ? '<a:alpha val="' + Math.round(opacity * 100000) + '"/>' : "";
  return '<a:solidFill><a:srgbClr val="' + rgb + '">' + alpha + "</a:srgbClr></a:solidFill>";
}

function textBody(shape) {
  const text = shapeTextPlainValue(shape);
  if (!text && shape.type !== "textBox") return "";
  const align = { left: "l", right: "r", center: "ctr" }[shape.textAlign] || "ctr";
  const anchor = { top: "t", bottom: "b", middle: "ctr" }[shape.textVAlign] || "ctr";
  const margin = shape.textMargin || {};
  const family = esc((shape.textFontFamily || "").split(",")[0].replace(/['"]/g, "").trim());
  const paragraphs = String(text)
    .split(/\r?\n/)
    .map((line) => {
      const size = Math.round((Number(shape.textFontSize) || 11) * 100);
      const font = family ? `<a:latin typeface="${family}"/><a:ea typeface="${family}"/>` : "";
      return `<a:p><a:pPr algn="${align}"/><a:r><a:rPr sz="${size}" b="${+!!shape.textBold}" i="${+!!shape.textItalic}" u="${shape.textUnderline ? "sng" : "none"}">${paint(shape.textColor || "#000000")}${font}</a:rPr><a:t>${esc(line)}</a:t></a:r></a:p>`;
    })
    .join("");
  return `<xdr:txBody><a:bodyPr anchor="${anchor}" lIns="${emu(margin.left)}" tIns="${emu(margin.top)}" rIns="${emu(margin.right)}" bIns="${emu(margin.bottom)}"/><a:lstStyle/>${paragraphs}</xdr:txBody>`;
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
  const path = shape[inkSource] ? shape.customPath : normalizeShapeCustomPath(shape.customPath);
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
  const col = nativeAnchorFromSheetPixel(sheet, "col", box.left);
  const row = nativeAnchorFromSheetPixel(sheet, "row", box.top);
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
  const dash =
    { dash: "dash", dot: "dot", dashDot: "dashDot", longDash: "lgDash", dashed: "dash", dotted: "dot" }[
      s.lineDash
    ] || "solid";
  const arrows =
    arrow("head", s.lineStartArrow, s.lineStartArrowType) + arrow("tail", s.lineEndArrow, s.lineEndArrowType);
  const edge = `<a:ln w="${Math.max(0, emu(s.outlineWidth))}">${paint(s.outlineWidth === 0 ? "none" : s.outlineColor, s.opacity)}<a:prstDash val="${dash}"/>${arrows}</a:ln>`;
  const geometry = freeformXml(s) || `<a:prstGeom prst="${preset(s)}"><a:avLst/></a:prstGeom>`;
  const body = `<xdr:spPr>${transform}${geometry}${line ? "" : paint(s.fillColor)}${edge}</xdr:spPr>`;
  if (line)
    return `<xdr:cxnSp><xdr:nvCxnSpPr>${props}<xdr:cNvCxnSpPr>${sites}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr>${body}</xdr:cxnSp>`;
  return `<xdr:sp><xdr:nvSpPr>${props}<xdr:cNvSpPr${s.type === "textBox" ? ' txBox="1"' : ""}/></xdr:nvSpPr>${body}${textBody(s)}</xdr:sp>`;
}

function newAnchor(sheet, image, ids, rid) {
  const props = `<xdr:cNvPr id="${ids.get(image.id)}" name="${esc(image.name || image.id)}" hidden="${+!!image.hidden}"/>`;
  const s = image.shape || {},
    p = s.points;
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
  const body = rid
    ? `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${props}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="${x}" y="${y}"/><a:ext ${ext}/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
    : shapeXml(image, props, ids, transform);
  const start = marker(sheet, image.tl || {}, "from");
  const tag = image.br && !image.ext ? "twoCellAnchor" : "oneCellAnchor";
  const end = tag === "twoCellAnchor" ? marker(sheet, image.br, "to") : `<xdr:ext ${ext}/>`;
  return xml(
    `<xdr:${tag} xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${start}${end}${body}<xdr:clientData/></xdr:${tag}>`,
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

export async function writeDrawings(zip, sheet, sheetPath, root, types, index, warn, hasPivots = false,plans=[]) {
  const slicers = hasPivots ? sheet.excelSlicerAnchors || [] : [];
  const objects = [...(sheet.images || [])];
  for (const [i, stroke] of (sheet.inkStrokes || []).entries()) {
    if (stroke.points?.length > 1) objects.push(inkDrawing(sheet, stroke, i));
  }
  const images = objects.filter(nativeObject);
  if (!slicers.length && !images.length && (!child(root, "drawing") || !objects.some((i) => i.excelPicture))) return;
  const { path, doc } = await drawingTarget(zip, sheetPath, root, types, index);
  const rels = await relationships(zip, path);
  const originals = new Map();
  const previousIds = new Map();
  const byId = new Map(images.map((image) => [image.id, image]));
  const ids = new Map();
  let id = Math.max(0, ...descendants(doc, "cNvPr").map((el) => Number(el.getAttribute("id")) || 0));
  for (const source of slicers) {
    const anchor = xml(source);
    if ([...descendants(anchor,"slicer"),...descendants(anchor,"timeslicer")].some(n=>hasPivots.has?.(n.getAttribute("name")))) continue;
    if (!isPivotAnchor(anchor) || relationshipAttributes(anchor).length) {
      warn("pivot",sheet.name);
      continue;
    }
    for (const nv of descendants(anchor,"cNvPr")) nv.setAttribute("id",String(++id));
    doc.appendChild(anchor);
  }
  for (const image of images) ids.set(image.id, ++id);
  for (const saved of sheet.excelAnchors || []) {
    for (const item of saved.members)
      if (item.nv && ids.has(item.id)) previousIds.set(String(item.nv), ids.get(item.id));
    if (saved.members.every((item) => byId.has(item.id) && item.key === drawingKey(byId.get(item.id)))) {
      for (const item of saved.members) originals.set(item.id, saved);
    }
  }
  const appended = new Set();
  const pictureNodes = children(doc).filter((n) => child(n, "pic"));
  let pic = 0;
  for (const image of objects) {
    if (!nativeObject(image)) {
      if (!image.src || image.hidden || !pictureNodes[pic]) continue;
      const picNode = pictureNodes[pic++];
      if (image.excelPicture?.key === drawingKey(image)) {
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
          picNode.remove();
          doc.appendChild(original);
          continue;
        }
      }
      doc.appendChild(picNode);
      continue;
    }
    const saved = originals.get(image.id);
    if (saved && appended.has(saved)) continue;
    const anchor = saved ? xml(saved.anchor) : null;
    let rid = "";
    if (saved?.chartXml || image.chart?.series?.length) {
      const chartName = "chart" + (index + 1) + "_" + ids.get(image.id) + ".xml";
      if (!saved && !["bar", "column", "line", "pie", "scatter"].includes(image.chart.type))
        warn("chartExtras", image.name);
      const rebuilt = image.chart?.pivotId && sheet.tables?.some(t=>t.id===image.chart.pivotId&&t.pivotLayout)
      const source = connectChart(saved?.chartXml && !rebuilt ? refreshChartPart(saved.chartXml, index) : nativeChart(image.chart),sheet,image.chart,plans);
      zip.file("xl/charts/" + chartName, source);
      contentType(
        types,
        "xl/charts/" + chartName,
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
      );
      rid = relation(rels, "chart", "../charts/" + chartName);
    }
    if (anchor) {
      appended.add(saved);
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
      if (
        image.groupId ||
        (image.shape?.customPath && !freeformXml(image.shape)) ||
        (image.shape?.graphicFrameKind && !rid)
      )
        warn("drawing", image.name);
      doc.appendChild(newAnchor(sheet, image, ids, rid));
    }
  }
  zip.file(path, serialize(doc));
  if (children(rels).length) zip.file(relsPath(path), serialize(rels));
}
