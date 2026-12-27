import { child, children, descendants, add, xml } from "./excel-xml.js";
import { excelStyleColorNodeToCss } from "./ooxml-drawings.js";
export const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const id = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
export function extensionContainer(root) {
  const extLst = child(root, "extLst") || add(root, "extLst", {});
  const existing = descendants(extLst, "conditionalFormattings").find((n) => n.namespaceURI === x14);
  if (existing) return existing;
  const ext = add(extLst, "ext", { uri: id });
  const holder = xml('<x14:conditionalFormattings xmlns:x14="' + x14 + '"/>');
  ext.appendChild(holder);
  return holder;
}
export function readScale(scale, theme) {
  if (!scale) return {};
  const color = (name) => (child(scale, name) ? excelStyleColorNodeToCss(child(scale, name), theme) : null);
  const value = (name, d) => (scale.hasAttribute(name) ? Number(scale.getAttribute(name)) : d);
  const bool = (name) => /^(1|true)$/.test(scale.getAttribute(name));
  if (scale.localName === "iconSet")
    return {
      iconSet: scale.getAttribute("iconSet") || "3TrafficLights1",
      icons: children(scale, "cfIcon").map((n) => ({
        set: n.getAttribute("iconSet"),
        index: Number(n.getAttribute("iconId")),
      })),
    };
  if (scale.localName !== "dataBar") return {};
  const fill = color("fillColor") || color("color") || "#5b9bd5",
    border = bool("border") ? color("borderColor") || fill : null;
  return {
    bar: {
      fill,
      border,
      negative: bool("negativeBarColorSameAsPositive") ? fill : color("negativeFillColor") || "#cc3737",
      negativeBorder: /^(false|0)$/.test(scale.getAttribute("negativeBarBorderColorSameAsPositive"))
        ? color("negativeBorderColor")
        : border,
      axis: scale.getAttribute("axisPosition") || "automatic",
      axisColor: color("axisColor") || "#000000",
      right: scale.getAttribute("direction") === "rightToLeft",
      gradient: !/^(false|0)$/.test(scale.getAttribute("gradient")),
      min: value("minLength", 0) / 100,
      max: value("maxLength", 100) / 100,
    },
  };
}
export function dataBar(rule, value, cuts) {
  const b = rule.bar || { fill: rule.colors[0], min: 0, max: 1 };
  const lo = cuts[0],
    hi = cuts.at(-1);
  if (!Number.isFinite(lo) || !Number.isFinite(hi) || lo > hi) return null;
  const negative = value < 0 && b.axis !== "none",
    mixed = lo < 0 && hi > 0;
  const zero = b.axis === "none" ? 0 : b.axis === "middle" ? 0.5 : mixed ? -lo / (hi - lo) : hi <= 0 ? 1 : 0;
  const extent = negative ? zero : 1 - zero;
  const range = b.axis === "none" ? hi - lo : negative ? Math.min(hi, 0) - lo : hi - Math.max(lo, 0);
  const position =
    b.axis === "none" ? value - lo : negative ? Math.min(hi, 0) - value : value - Math.max(lo, 0);
  const norm = range ? Math.min(1, Math.max(0, position / range)) : value === 0 ? 0 : 1;
  const ratio = value === 0 && b.axis !== "none" ? 0 : extent * (b.min + norm * (b.max - b.min));
  const fromEnd = !!b.right !== negative,
    origin = b.right ? 1 - zero : zero;
  return {
    color: negative ? b.negative || b.fill : b.fill,
    offset: fromEnd ? origin - ratio : origin,
    ratio,
    border: negative ? b.negativeBorder : b.border,
    gradient: b.gradient,
    fromEnd,
    axis: origin > 0 && origin < 1 ? origin : null,
    axisColor: b.axisColor,
  };
}
export function conditionalIcon(rule, index, count) {
  const custom = rule.icons?.[index];
  const set = custom?.set || rule.iconSet || "3Arrows",
    i = custom?.index ?? index;
  if (set === "NoIcons") return null;
  const size = Number(set[0]) || count,
    ratio = i / (size - 1 || 1);
  const color = /Gray/.test(set)
    ? "#687584"
    : ratio < 0.34
      ? "#cc3737"
      : ratio > 0.66
        ? "#29934d"
        : "#edaa13";
  const glyph = /TrafficLights/.test(set)
    ? "●"
    : /Signs/.test(set)
      ? ["◆", "▲", "●"][i]
      : /RedToBlack/.test(set)
        ? "●"
        : /Arrows/.test(set)
          ? ["↓", "↘", "→", "↗", "↑"][Math.round(4 * ratio)]
          : /Flags/.test(set)
            ? "⚑"
            : /Symbols/.test(set)
              ? ["✕", "!", "✓"][i]
              : /Rating|Bars/.test(set)
                ? ["▁", "▂", "▄", "▆", "█"][Math.round(4 * ratio)]
                : /Quarters|Pie/.test(set)
                  ? ["○", "◔", "◑", "◕", "●"][i]
                  : /Stars/.test(set)
                    ? ["☆", "⯪", "★"][i]
                    : /Triangles/.test(set)
                      ? ["▼", "▬", "▲"][i]
                      : /Boxes/.test(set)
                        ? ["□", "◱", "◧", "◩", "■"][i]
                        : null;
  const tint =
    set === "4RedToBlack"
      ? ["#151515", "#676767", "#b65a57", "#cc3737"][i]
      : set === "4TrafficLights"
        ? ["#151515", "#cc3737", "#edaa13", "#29934d"][i]
        : color;
  return { color: tint || color, shape: "same", glyph };
}

// Print uses the same normalized measurements and palette as the canvas.
// Never interpolate an imported icon string or color into unrestricted markup.
export function printEffects(cell, escape) {
  const b = cell.quickAnalysisBar,
    icon = cell.quickAnalysisIcon;
  const color = (value) => (/^#[\da-f]{6}$/i.test(value) ? value : "#5b9bd5");
  const percent = (value) => Math.min(100, Math.max(0, Number(value) * 100 || 0)) + "%";
  let result = "";
  if (b) {
    const fill = color(b.color),
      border = b.border ? "border:1px solid " + color(b.border) + ";" : "";
    const bg = b.gradient
      ? "linear-gradient(to " + (b.fromEnd ? "left" : "right") + "," + fill + ",#fff)"
      : fill;
    result +=
      '<span style="position:absolute;inset:3px 2px"><span style="position:absolute;box-sizing:border-box;top:0;height:100%;left:' +
      percent(b.offset) +
      ";width:" +
      percent(b.ratio) +
      ";" +
      border +
      "background:" +
      bg +
      '"></span>';
    if (b.axis != null)
      result +=
        '<span style="position:absolute;top:0;height:100%;width:1px;left:' +
        percent(b.axis) +
        ";background:" +
        color(b.axisColor) +
        '"></span>';
    result += "</span>";
  }
  if (icon)
    result +=
      '<span style="position:absolute;left:3px;top:50%;transform:translateY(-50%);color:' +
      color(icon.color) +
      '">' +
      escape(icon.glyph || { down: "▼", up: "▲" }[icon.shape] || "●") +
      "</span>";
  return result;
}
