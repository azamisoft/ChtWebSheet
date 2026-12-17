import { child, children, descendants, signature } from "./excel-xml.js";
import { coordinateToPixels, imageBoxToPixels } from "../editing/selection-and-cell-text.js";
import { turn } from "../drawing/drawing-geometry.js";
import { nativeAnchorFromSheetPixel } from "../editing/pointers-and-formula-evaluation.js";

const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
const emu = (n) => Math.round(n * 9525);
const rot = (i) => Number(i.rotation ?? i.shape?.rotation) || 0;
const geometry = (i) => signature([i.tl, i.br, i.ext, i.editAs]);
const fields = [
  "flipH",
  "flipV",
  "fillColor",
  "fillGradient",
  "outlineColor",
  "outlineWidth",
  "lineDash",
  "customDash",
  "glow",
  "shadow",
  "text",
  "textRuns",
  "points",
  "customPath",
  "adjust",
  "route",
  "connections",
  "lineStartArrow",
  "lineEndArrow",
  "textColor",
  "textBold",
  "textFontSize",
  "textFontFamily",
  "textMargin",
  "textLayout",
  "softEdges",
  "textVAlign",
  "textAlign",
  "textItalic",
  "textUnderline",
];
export function snapshot(image, sheet) {
  return {
    effects: signature([image.crop, image.opacity, image.flipH, image.flipV]),
    geometry: geometry(image),
    angle: rot(image),
    groupId: image.groupId,
    box: imageBoxToPixels(sheet, image),
    style: Object.fromEntries(fields.map((k) => [k, signature([image.shape?.[k]])])),
  };
}
function node(parent, name, ns = a, before = null) {
  const el = parent.ownerDocument.createElementNS(ns, "a:" + name);
  parent.insertBefore(el, before);
  return el;
}
function set(el, attrs) {
  if (el) for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(v));
}
function placement(sheet, anchor, xf, box) {
  const { left, top, width, height } = box;
  const pos = {
      x: emu(left - coordinateToPixels(sheet, "col", 0)),
      y: emu(top - coordinateToPixels(sheet, "row", 0)),
    },
    size = { cx: emu(width), cy: emu(height) };
  set(child(anchor, "pos"), pos);
  set(child(anchor, "ext"), size);
  if (xf) {
    set(child(xf, "off") || node(xf, "off", a, xf.firstChild), pos);
    set(child(xf, "ext") || node(xf, "ext"), size);
  }
  for (const tag of ["from", "to"]) {
    const marker = child(anchor, tag);
    if (!marker) continue;
    for (const [axis, pixel] of [
      ["row", top + (tag === "to" ? height : 0)],
      ["col", left + (tag === "to" ? width : 0)],
    ]) {
      const point = nativeAnchorFromSheetPixel(sheet, axis, pixel);
      child(marker, axis).textContent = String(point.index);
      child(marker, axis + "Off").textContent = String(point.offsetEmu);
    }
  }
}
function pictureProperties(pic, image) {
  const fill = child(pic, "blipFill"),
    blip = child(fill, "blip"),
    pr = child(pic, "spPr");
  if (!fill || !pr || !blip) return;
  const xf = child(pr, "xfrm") || node(pr, "xfrm", a, pr.firstChild);
  set(xf, { rot: Math.round(rot(image) * 60000), flipH: +!!image.flipH, flipV: +!!image.flipV });
  if (image.crop) {
    const src = child(fill, "srcRect") || node(fill, "srcRect", a, blip.nextSibling);
    const { left = 0, right = 0, top = 0, bottom = 0 } = image.crop;
    set(src, {
      l: Math.round(left * 1e5),
      r: Math.round(right * 1e5),
      t: Math.round(top * 1e5),
      b: Math.round(bottom * 1e5),
    });
  } else child(fill, "srcRect")?.remove();
  if (Number.isFinite(image.opacity))
    set(child(blip, "alphaModFix") || node(blip, "alphaModFix", a, child(blip, "extLst")), {
      amt: Math.round(Math.min(1, Math.max(0, image.opacity)) * 1e5),
    });
  return xf;
}
export function patchPicture(anchor, image, sheet, old) {
  const xf = pictureProperties(child(anchor, "pic"), image);
  if (old?.geometry !== geometry(image)) {
    const box = imageBoxToPixels(sheet, image);
    if (box && xf) placement(sheet, anchor, xf, box);
  }
  if (anchor.localName === "twoCellAnchor") set(anchor, { editAs: image.editAs || "twoCell" });
  set(descendants(anchor, "cNvPr")[0], { name: image.name || image.id, hidden: +!!image.hidden });
}
function replace(parent, source, tags) {
  const prev = children(parent).find((n) => tags.includes(n.localName));
  const next = children(source).find((n) => tags.includes(n.localName));
  if (prev && next) prev.replaceWith(next);
  else if (prev) prev.remove();
  else if (next) {
    const order = [
      "xfrm",
      "prstGeom",
      "custGeom",
      "noFill",
      "solidFill",
      "gradFill",
      "pattFill",
      "ln",
      "effectLst",
      "scene3d",
      "sp3d",
      "extLst",
    ];
    parent.insertBefore(
      next,
      children(parent).find((n) => order.indexOf(n.localName) > order.indexOf(next.localName)) || null,
    );
  }
}
// Retain nested transforms and unknown effects. A move of a group changes
// the outer coordinate system once, never the child offsets a second time.
export function patchAnchor(anchor, saved, byId, sheet, make) {
  const group = child(anchor, "grpSp");
  for (const [index, member] of saved.members.entries()) {
    const image = byId.get(member.id),
      base = member.base;
    if (!base) continue;
    const nv = descendants(anchor, "cNvPr").find((n) => n.getAttribute("id") === String(member.nv));
    const obj = nv?.parentNode.parentNode;
    if (!obj) continue;
    set(nv, { name: image.name || image.id, hidden: +!!image.hidden });
    const pr = child(obj, "spPr"),
      xf = child(pr, "xfrm") || child(obj, "xfrm");
    const delta = rot(image) - base.angle;
    if (group && index === 0 && (base.geometry !== geometry(image) || delta)) {
      const gx = child(child(group, "grpSpPr"), "xfrm"),
        ext = child(gx, "ext");
      const b = imageBoxToPixels(sheet, image),
        old = base.box;
      if (!old || !b || !ext) throw Error("Missing group geometry");
      const w = +ext.getAttribute("cx") / 9525,
        h = +ext.getAttribute("cy") / 9525;
      const sx = b.width / old.width,
        sy = b.height / old.height;
      const dx = turn((member.relative.x - w / 2) * sx, (member.relative.y - h / 2) * sy, delta);
      const next = {
        left: b.left + b.width / 2 - dx.x - (w * sx) / 2,
        top: b.top + b.height / 2 - dx.y - (h * sy) / 2,
        width: w * sx,
        height: h * sy,
      };
      placement(sheet, anchor, gx, next);
      set(gx, { rot: Math.round(Number(gx.getAttribute("rot")) + delta * 60000) });
    }
    if (!group && xf) {
      if (base.geometry !== geometry(image)) placement(sheet, anchor, xf, imageBoxToPixels(sheet, image));
      if (delta) set(xf, { rot: Math.round(rot(image) * 60000) });
    }
    if (obj.localName === "pic") {
      const previous = base.effects;
      if (previous && previous !== signature([image.crop, image.opacity, image.flipH, image.flipV])) {
        const oldAngle = xf?.getAttribute("rot");
        const next = pictureProperties(obj, image);
        if (group && next) set(next, { rot: oldAngle || 0 });
      }
      continue;
    }
    if (!pr || !image.shape || image.chart || image.shape.graphicFrameKind) continue;
    const changed = (...names) => names.some((k) => base.style[k] !== signature([image.shape[k]]));
    const output = make(image),
      fresh = child(output, obj.localName),
      style = child(fresh, "spPr");
    if (!style) continue;
    if (
      changed(
        "text",
        "textRuns",
        "textColor",
        "textFontSize",
        "textMargin",
        "textLayout",
        "textVAlign",
        "textAlign",
        "textBold",
        "textItalic",
        "textUnderline",
        "textFontFamily",
      )
    )
      replace(obj, fresh, ["txBody"]);
    if (changed("fillColor", "fillGradient"))
      replace(pr, style, ["noFill", "gradFill", "solidFill", "pattFill"]);
    if (changed("lineDash", "customDash", "outlineWidth", "outlineColor", "lineEndArrow", "lineStartArrow"))
      replace(pr, style, ["ln"]);
    if (changed("shadow", "glow", "softEdges")) replace(pr, style, ["effectLst", "effectDag"]);
    if (changed("customPath", "points", "adjust", "route")) replace(pr, style, ["prstGeom", "custGeom"]);
    if (!group && changed("points", "flipH", "flipV")) replace(pr, style, ["xfrm"]);
  }
  return anchor;
}
