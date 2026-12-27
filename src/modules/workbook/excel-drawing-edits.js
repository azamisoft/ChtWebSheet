import { svgColorParts } from "../drawing/shape-rendering.js";
import { child, children, descendants, signature } from "./excel-xml.js";
import { coordinateToPixels, imageBoxToPixels } from "../editing/selection-and-cell-text.js";
import { groupAxes, localGroupAngle, groupLeaves, turn } from "../drawing/drawing-geometry.js";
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
  "fillPattern",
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
// Compare pigments independently of opacity. For an alpha-only edit retain
// original theme references, transforms, geometry, arrows and vendor markup.
function pigmentSignature(shape, channel) {
  const rgb = (color) => !color || color === "none" ? color : svgColorParts(color).color.toUpperCase();
  if (channel === "outline") return signature([rgb(shape.outlineColor)]);
  const { fillGradient: gradient, fillPattern: pattern } = shape;
  return signature([
    rgb(shape.fillColor),
    gradient && { ...gradient, stops: gradient.stops.map(s => ({ ...s, color: rgb(s.color) })) },
    pattern && { ...pattern, foreground: rgb(pattern.foreground), background: rgb(pattern.background) },
  ]);
}

function patchAlpha(original, next) {
  const fills = ["solidFill", "gradFill", "pattFill"];
  const before = children(original).find(n => fills.includes(n.localName));
  const after = children(next).find(n => fills.includes(n.localName));
  if (!before || before.localName !== after?.localName) return false;
  const tones = (fill) => descendants(fill, "*").filter(n =>
    ["schemeClr", "srgbClr", "scrgbClr", "prstClr", "sysClr", "hslClr"].includes(n.localName));
  const target = tones(before), source = tones(after);
  if (!target.length || target.length !== source.length) return false;
  for (const [i, color] of target.entries()) {
    children(color).filter(n => ["alpha", "alphaMod", "alphaOff"].includes(n.localName)).forEach(n => n.remove());
    const value = child(source[i], "alpha");
    if (value) color.insertBefore(value.cloneNode(true), child(color, "extLst") || null);
  }
  return true;
}

export function snapshot(image, sheet) {
  return {
    effects: signature([image.crop, image.opacity, image.flipH, image.flipV]),
    geometry: geometry(image),
    angle: rot(image),
    groupId: image.groupId,
    box: imageBoxToPixels(sheet, image),
    pigments: image.shape && {
      fill: pigmentSignature(image.shape, "fill"),
      outline: pigmentSignature(image.shape, "outline"),
    },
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
// A fixed two-cell anchor still needs new XML markers if the grid under
// the object moved. An untouched grid must not rewrite the original XML.
export function staleMarkers(sheet, anchor, image) {
  if (anchor.localName !== "twoCellAnchor" || child(anchor, "grpSp") || image.editAs === "twoCell")
    return false;
  const box = imageBoxToPixels(sheet, image);
  if (!box) return false;
  for (const name of ["from", "to"]) {
    const marker = child(anchor, name);
    if (!marker) continue;
    const pixel = (axis) =>
      coordinateToPixels(
        sheet,
        axis,
        0,
        +child(marker, axis + "Off")?.textContent,
        +child(marker, axis)?.textContent,
      );
    if (
      Math.abs(pixel("col") - box.left - (name === "from" ? 0 : box.width)) > 1 ||
      Math.abs(pixel("row") - box.top - (name === "from" ? 0 : box.height)) > 1
    )
      return true;
  }
  return false;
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
  if (old?.geometry !== geometry(image) || staleMarkers(sheet, anchor, image)) {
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
// The group stays native only if a single transform describes every member.
// A local resize, including one on the first leaf, must not move siblings.
function coherentGroup(members, byId, sheet) {
  const [first] = members,
    a = first.base?.box;
  if (!a) return false;
  const image = byId.get(first.id),
    b = imageBoxToPixels(sheet, image);
  if (!b) return false;
  const sx = b.width / a.width,
    sy = b.height / a.height,
    angle = rot(image) - first.base.angle;
  // Nonuniform scaling of a rotated group does not commute with the
  // rotation. Invert each member separately when the group is stretched.
  if (Math.abs(sx - sy) > 1e-6 && members.some(m => m.base?.angle % 180)) return false;
  return members.slice(1).every((m) => {
    const item = byId.get(m.id),
      old = m.base?.box,
      box = imageBoxToPixels(sheet, item);
    if (!old || !box) return false;
    const diff = turn((m.relative.x - first.relative.x) * sx, (m.relative.y - first.relative.y) * sy, angle);
    return (
      Math.abs((rot(item) - m.base.angle - angle) % 360) < 0.001 &&
      Math.abs(box.width - old.width * sx) < 0.01 &&
      Math.abs(box.height - old.height * sy) < 0.01 &&
      Math.abs(box.left + box.width / 2 - b.left - b.width / 2 - diff.x) < 0.01 &&
      Math.abs(box.top + box.height / 2 - b.top - b.height / 2 - diff.y) < 0.01
    );
  });
}

function patchLeaf(xf, leaf, member, box, delta) {
  if (!leaf || !box || !xf) throw Error("Missing member geometry");
  const old = member.base.box;
  let x = emu(member.relative.x + box.left - old.left + (box.width - old.width) / 2);
  let y = emu(member.relative.y + box.top - old.top + (box.height - old.height) / 2);
  const original = Number(xf.getAttribute("rot")) / 60000;
  const angle = delta ? localGroupAngle(leaf.frames, groupAxes(leaf.frames, original).angle + delta) : original;
  const scale = groupAxes(leaf.frames, angle);
  const width = emu(box.width) / scale.sx, height = emu(box.height) / scale.sy;
  // Invert precisely the same frames as groupLeaves, from parent to child.
  for (const f of [...leaf.frames].reverse()) {
    const center = turn(x - f.x - f.w / 2, y - f.y - f.h / 2, -f.deg);
    x = f.ox + (f.w / 2 + (f.hFlip ? -center.x : center.x)) / f.sx;
    y = f.oy + (f.h / 2 + (f.vFlip ? -center.y : center.y)) / f.sy;
  }
  set(child(xf, "off"), { x: Math.round(x - width / 2), y: Math.round(y - height / 2) });
  set(child(xf, "ext"), { cx: Math.round(width), cy: Math.round(height) });
  if (delta) set(xf, { rot: Math.round(angle * 60000) });
}

// Retain nested transforms and unknown effects. A move of a group changes
// the outer coordinate system once, never the child offsets a second time.
export function patchAnchor(anchor, saved, byId, sheet, make) {
  const group = child(anchor, "grpSp");
  const frames =
    group &&
    new Map(groupLeaves(group, anchor, { nativeColOff: 0, nativeRowOff: 0 }).map((g) => [g.leaf, g]));
  const local = group && !coherentGroup(saved.members, byId, sheet) ? frames : null;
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
    if (local && (base.geometry !== geometry(image) || delta)) {
      patchLeaf(xf, local.get(obj), member, imageBoxToPixels(sheet, image), delta);
    } else if (!local && group && index === 0 && (base.geometry !== geometry(image) || delta)) {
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
    if (!group) {
      if (base.geometry !== geometry(image) || staleMarkers(sheet, anchor, image)) {
        const box = imageBoxToPixels(sheet, image);
        if (box) placement(sheet, anchor, xf, box);
      }
      if (delta) set(xf, { rot: Math.round(rot(image) * 60000) });
    }
    if (obj.localName === "pic") {
      const previous = base.effects;
      if (previous && previous !== signature([image.crop, image.opacity, image.flipH, image.flipV])) {
        const oldAngle = xf?.getAttribute("rot");
        const parent = frames?.get(obj)?.groupTransform;
        const next = pictureProperties(
          obj,
          parent
            ? { ...image, flipH: !!image.flipH !== parent.flipH, flipV: !!image.flipV !== parent.flipV }
            : image,
        );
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
    ) {
      const oldBody = child(obj, "txBody"),
        newBody = child(fresh, "txBody");
      if (oldBody && newBody) {
        // Preserve unsupported body and paragraph attributes on text-only edits.
        for (const tag of ["bodyPr", "lstStyle"]) {
          if (tag === "bodyPr" && changed("textMargin", "textLayout", "textVAlign")) continue;
          const original = child(oldBody, tag);
          if (original) child(newBody, tag)?.replaceWith(original.cloneNode(true));
        }
        if (!changed("textAlign", "textLayout")) {
          const previous = children(oldBody, "p");
          for (const [i, para] of children(newBody, "p").entries()) {
            const pp = child(previous[i], "pPr");
            if (pp) child(para, "pPr")?.replaceWith(pp.cloneNode(true));
          }
        }
      }
      replace(obj, fresh, ["txBody"]);
    }
    const paints = ["noFill", "gradFill", "solidFill", "pattFill"];
    const samePigments = (channel) => base.pigments?.[channel] === pigmentSignature(image.shape, channel);
    if (changed("fillColor", "fillGradient") ||
        (("fillPattern" in base.style || image.shape.fillPattern) && changed("fillPattern"))) {
      if (!samePigments("fill") || !patchAlpha(pr, style)) replace(pr, style, paints);
    }
    if (changed("lineDash", "customDash", "outlineWidth", "lineEndArrow", "lineStartArrow")) {
      replace(pr, style, ["ln"]);
    } else if (changed("outlineColor")) {
      const prev = child(pr, "ln"), next = child(style, "ln");
      if (!prev || !next) replace(pr, style, ["ln"]);
      else if (!samePigments("outline") || !patchAlpha(prev, next)) replace(prev, next, paints);
    }
    if (changed("shadow", "glow", "softEdges")) replace(pr, style, ["effectLst", "effectDag"]);
    if (changed("customPath", "points", "adjust", "route")) replace(pr, style, ["prstGeom", "custGeom"]);
    if (group && xf && changed("flipH", "flipV")) {
      const parent = frames.get(obj)?.groupTransform;
      if (parent)
        set(xf, {
          flipH: +(!!image.shape.flipH !== parent.flipH),
          flipV: +(!!image.shape.flipV !== parent.flipV),
        });
    }
    if (!group && changed("points", "flipH", "flipV")) replace(pr, style, ["xfrm"]);
  }
  return anchor;
}
