import { child, children, descendants } from "../workbook/excel-xml.js";
const num = (n, key) => Number(n?.getAttribute(key)) || 0;
const flip = (n, key) => ["1", "true"].includes(n?.getAttribute(key));
export const turn = (x, y, deg) => {
  const rad = (deg * Math.PI) / 180;
  return { x: x * Math.cos(rad) - y * Math.sin(rad), y: x * Math.sin(rad) + y * Math.cos(rad) };
};
// Carry both local axes through the full chain. An ancestor can stretch
// a rotated child's vertical axis horizontally and vice versa. Keep the
// original frames for export, including shear that a CSS box cannot encode.
export function groupAxes(frames, angle) {
  let u = turn(1, 0, angle),
    v = turn(0, 1, angle),
    sign = 1;
  for (const f of frames) {
    const map = (p) => turn(p.x * f.sx * (f.hFlip ? -1 : 1), p.y * f.sy * (f.vFlip ? -1 : 1), f.deg);
    u = map(u);
    v = map(v);
    if (f.hFlip) sign *= -1;
  }
  return {
    sx: Math.hypot(u.x, u.y),
    sy: Math.hypot(v.x, v.y),
    angle: (Math.atan2(u.y * sign, u.x * sign) * 180) / Math.PI,
  };
}

export function localGroupAngle(frames, angle) {
  let u = turn(1, 0, angle);
  for (const f of [...frames].reverse()) {
    const p = turn(u.x, u.y, -f.deg);
    u = { x: p.x / f.sx, y: (p.y / f.sy) * (f.hFlip !== f.vFlip ? -1 : 1) };
  }
  return (Math.atan2(u.y, u.x) * 180) / Math.PI;
}

// Map centres in each group's child coordinate system before applying its
// parent. Rotating an axis-aligned bounding box at each level grows it.
export function groupLeaves(group, anchor, from) {
  const out = [];
  function visit(node, ancestors) {
    const xf = child(child(node, "grpSpPr"), "xfrm");
    const ext = (!ancestors.length && child(anchor, "ext")) || child(xf, "ext") || child(xf, "chExt");
    const size = child(xf, "chExt"),
      origin = child(xf, "chOff") || child(xf, "off"),
      off = child(xf, "off");
    const w = num(ext, "cx"),
      h = num(ext, "cy");
    if (!w || !h) return;
    const frame = {
      x: ancestors.length ? num(off, "x") : 0,
      y: ancestors.length ? num(off, "y") : 0,
      w,
      h,
      ox: num(origin, "x"),
      oy: num(origin, "y"),
      sx: w / (num(size, "cx") || w),
      sy: h / (num(size, "cy") || h),
      hFlip: flip(xf, "flipH"),
      vFlip: flip(xf, "flipV"),
      deg: num(xf, "rot") / 60000,
      id: descendants(node, "cNvPr")[0]?.getAttribute("id"),
    };
    const chain = [frame, ...ancestors];
    for (const leaf of children(node)) {
      if (leaf.localName === "grpSp") {
        visit(leaf, chain);
        continue;
      }
      if (!["sp", "cxnSp", "pic", "graphicFrame"].includes(leaf.localName)) continue;
      const xfrm = child(child(leaf, "spPr"), "xfrm") || child(leaf, "xfrm"),
        pos = child(xfrm, "off"),
        sz = child(xfrm, "ext");
      if (!sz || !pos) continue;
      let width = num(sz, "cx"),
        height = num(sz, "cy"),
        x = num(pos, "x") + width / 2,
        y = num(pos, "y") + height / 2;
      let flipH = false,
        flipV = false;
      for (const a of chain) {
        const center = turn(
          ((x - a.ox) * a.sx - a.w / 2) * (a.hFlip ? -1 : 1),
          ((y - a.oy) * a.sy - a.h / 2) * (a.vFlip ? -1 : 1),
          a.deg,
        );
        x = a.x + a.w / 2 + center.x;
        y = a.y + a.h / 2 + center.y;
        flipH = flipH !== a.hFlip;
        flipV = flipV !== a.vFlip;
      }
      const angle = num(xfrm, "rot") / 60000;
      const axes = groupAxes(chain, angle);
      width *= axes.sx;
      height *= axes.sy;
      const rotation = axes.angle - (flipH !== flipV ? -angle : angle);
      const geometry = {
        editAs:
          anchor.localName === "absoluteAnchor" || anchor.getAttribute("editAs") === "absolute"
            ? "absolute"
            : "oneCell",
        tl: {
          ...from,
          nativeColOff: Math.round(from.nativeColOff + x - width / 2),
          nativeRowOff: Math.round(from.nativeRowOff + y - height / 2),
        },
        br: null,
        ext: { width: Math.max(1, width / 9525), height: Math.max(1, height / 9525) },
      };
      out.push({
        leaf,
        geometry,
        frames: chain,
        groupTransform: { rotation, flipH, flipV },
        path: chain.map((a) => a.id).reverse(),
      });
    }
  }
  visit(group, []);
  return out;
}
export function textLayout(node) {
  const body = child(node, "txBody"),
    pr = child(body, "bodyPr");
  if (!pr) return {};
  const fit = child(pr, "normAutofit");
  const mode = pr.getAttribute("vert");
  const paragraphs = children(body, "p").map((p) => {
    const pp = child(p, "pPr");
    function spacing(tag) {
      const el = child(pp, tag);
      if (child(el, "spcPts")) return { pt: num(child(el, "spcPts"), "val") / 100 };
      if (child(el, "spcPct")) return { em: num(child(el, "spcPct"), "val") / 100000 };
    }
    return {
      left: num(pp, "marL") / 9525,
      right: num(pp, "marR") / 9525,
      indent: num(pp, "indent") / 9525,
      level: num(pp, "lvl"),
      bullet: child(pp, "buChar")?.getAttribute("char"),
      numbering: child(pp, "buAutoNum")?.getAttribute("type"),
      startAt: num(child(pp, "buAutoNum"), "startAt") || undefined,
      before: spacing("spcBef"),
      after: spacing("spcAft"),
      line: spacing("lnSpc"),
      align: pp?.getAttribute("algn") || undefined,
    };
  });
  return {
    textLayout: {
      vertical: mode,
      wrap: pr.getAttribute("wrap") !== "none",
      fit: fit ? "shrink" : child(pr, "spAutoFit") ? "grow" : "none",
      scale: fit ? (num(fit, "fontScale") || 100000) / 100000 : 1,
      paragraphs,
    },
  };
}
export function lineLayout(node) {
  const pr = child(node, "spPr");
  const custom = children(child(child(pr, "ln"), "custDash"), "ds").flatMap((d) => [
    num(d, "d") / 100000,
    num(d, "sp") / 100000,
  ]);
  const geom = child(pr, "custGeom");
  const path = descendants(geom, "path")[0];
  const sites = children(child(geom, "cxnLst"), "cxn").map((n) => {
    const p = child(n, "pos");
    function frac(axis, extent) {
      const v = p?.getAttribute(axis);
      return (
        { t: 0, l: 0, hc: 0.5, vc: 0.5, b: 1, r: 1, w: 1, h: 1 }[v] ??
        Number(v) / (num(path, extent) || 21600)
      );
    }
    return { x: frac("x", "w"), y: frac("y", "h") };
  });
  return {
    ...(custom.length ? { customDash: custom } : {}),
    ...(sites.length && sites.every((s) => Number.isFinite(s.x + s.y)) ? { sites } : {}),
  };
}
