import { escapeXml } from "./excel-xml.js";
import { shapeShadowRenderModel, normalizeShapeGlow } from "../drawing/shape-rendering.js";
const clamp = (n) => Math.min(1, Math.max(0, n));
const emu = (n) => Math.round(Math.max(0, Number(n) || 0) * 9525);
const angle = (deg) => Math.round((((deg % 360) + 360) % 360) * 60000) % 21600000;
function pigment(color, opacity = 1, theme) {
  const channels = String(color).match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/);
  const rgb = channels
    ? channels
        .slice(1, 4)
        .map((n) => Math.min(255, +n).toString(16).padStart(2, "0"))
        .join("")
    : String(color).match(/^#([a-f\d]{6})$/i)?.[1] || "000000";
  const amount = clamp(Number(channels?.[4] ?? 1) * opacity);
  const alpha = amount < 1 ? '<a:alpha val="' + Math.round(amount * 1e5) + '"/>' : "";
  if (/^(accent[1-6]|dk[12]|lt[12]|tx[12]|bg[12]|hlink|folHlink)$/.test(theme))
    return '<a:schemeClr val="' + theme + '">' + alpha + "</a:schemeClr>";
  return '<a:srgbClr val="' + rgb + '">' + alpha + "</a:srgbClr>";
}
export function paint(color, opacity = 1, theme) {
  if (!color || /^(none|transparent)$/.test(color)) return "<a:noFill/>";
  return "<a:solidFill>" + pigment(color, opacity, theme) + "</a:solidFill>";
}
export function surface(shape) {
  const pattern = shape.fillPattern;
  if (pattern && /^[a-zA-Z][a-zA-Z0-9]*$/.test(pattern.preset)) {
    return '<a:pattFill prst="' + pattern.preset + '"><a:fgClr>' +
      pigment(pattern.foreground, shape.opacity) + '</a:fgClr><a:bgClr>' +
      pigment(pattern.background, shape.opacity) + '</a:bgClr></a:pattFill>';
  }
  const gradient = shape.fillGradient;
  if (!gradient?.stops?.length) return paint(shape.fillColor, shape.opacity, shape.fillTheme);
  const stops = gradient.stops
    .map(
      (s) =>
        '<a:gs pos="' +
        Math.round(clamp(s.pos) * 1e5) +
        '">' +
        pigment(s.color, shape.opacity, s.theme) +
        "</a:gs>",
    )
    .join("");
  return (
    "<a:gradFill><a:gsLst>" +
    stops +
    '</a:gsLst><a:lin ang="' +
    angle(Number(gradient.angle) || 0) +
    '" scaled="1"/></a:gradFill>'
  );
}
export function effects(shape) {
  const shadow = shapeShadowRenderModel(shape.shadow),
    glow = normalizeShapeGlow(shape.glow);
  let out = "";
  if (glow) out += '<a:glow rad="' + emu(glow.radius) + '">' + pigment(glow.color) + "</a:glow>";
  if (shadow)
    out +=
      '<a:outerShdw blurRad="' +
      emu(shadow.blur) +
      '" dist="' +
      emu(Math.hypot(shadow.dx, shadow.dy)) +
      '" dir="' +
      angle((Math.atan2(shadow.dy, shadow.dx) * 180) / Math.PI) +
      '">' +
      pigment(shadow.color) +
      "</a:outerShdw>";
  const soft = emu(shape.softEdges?.radius || shape.softEdges);
  if (soft) out += '<a:softEdge rad="' + soft + '"/>';
  return out ? "<a:effectLst>" + out + "</a:effectLst>" : "";
}
export function dashXml(s) {
  if (s.customDash?.length >= 2) {
    let parts = "";
    for (let i = 1; i < s.customDash.length; i += 2)
      parts +=
        '<a:ds d="' +
        Math.round(s.customDash[i - 1] * 1e5) +
        '" sp="' +
        Math.round(s.customDash[i] * 1e5) +
        '"/>';
    return "<a:custDash>" + parts + "</a:custDash>";
  }
  const dash =
    {
      shortDash: "sysDash",
      squareDot: "sysDot",
      dashed: "dash",
      dotted: "dot",
      longDash: "lgDash",
      longDashDot: "lgDashDot",
      longDashDotDot: "lgDashDotDot",
    }[s.lineDash] || s.lineDash;
  return (
    '<a:prstDash val="' +
    (/^(dash|dot|dashDot|lgDash(Dot(Dot)?)?|sys(Dash|Dot|DashDot|DashDotDot))$/.test(dash) ? dash : "solid") +
    '"/>'
  );
}
export function paragraph(p, align) {
  function gap(tag, q) {
    if (!q) return "";
    const s =
      q.pt != null
        ? '<a:spcPts val="' + Math.round(q.pt * 100) + '"/>'
        : '<a:spcPct val="' + Math.round(q.em * 1e5) + '"/>';
    return "<a:" + tag + ">" + s + "</a:" + tag + ">";
  }
  return (
    '<a:pPr algn="' +
    (/^(l|r|ctr|just|justLow|dist|thaiDist)$/.test(p?.align) ? p.align : align) +
    '"' +
    [
      ["left", "marL"],
      ["right", "marR"],
      ["indent", "indent"],
      ["level", "lvl"],
    ]
      .map(([key, name]) =>
        p?.[key] ? " " + name + '="' + Math.round(Number(p[key]) * (key === "level" ? 1 : 9525)) + '"' : "",
      )
      .join("") +
    ">" +
    gap("lnSpc", p?.line) +
    gap("spcBef", p?.before) +
    gap("spcAft", p?.after) +
    (p?.bullet
      ? '<a:buChar char="' + escapeXml(p.bullet) + '"/>'
      : p?.numbering
        ? '<a:buAutoNum type="' +
          escapeXml(p.numbering) +
          '"' +
          (p.startAt ? ' startAt="' + Number(p.startAt) + '"' : "") +
          "/>"
        : "") +
    "</a:pPr>"
  );
}
export function textOptions(layout = {}) {
  const vert = /^(vert|vert270|eaVert|mongolianVert|wordArtVert|wordArtVertRtl)$/.test(layout.vertical)
    ? layout.vertical
    : "horz";
  const fit =
    layout.fit === "grow"
      ? "<a:spAutoFit/>"
      : layout.fit === "shrink"
        ? '<a:normAutofit fontScale="' + Math.max(1000, Math.round(clamp(layout.scale || 1) * 1e5)) + '"/>'
        : "<a:noAutofit/>";
  return (
    ' vert="' + vert + '" wrap="' + (layout.wrap === false ? "none" : "square") + '">' + fit + "</a:bodyPr>"
  );
}
