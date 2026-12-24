// Preserve the RGB even at 100% transparency. Only noFill has no pigment.
import { isLineShapeObject, svgColorParts } from "./shape-rendering.js";

const percent = (color) => Math.round((1 - svgColorParts(color).opacity) * 100000) / 1000;
function paint(color, opacity) {
  const hex = svgColorParts(color).color;
  if (opacity === 1) return hex;
  const rgb = hex
    .slice(1)
    .match(/../g)
    .map((s) => parseInt(s, 16));
  return "rgba(" + [...rgb, Math.round(opacity * 1e5) / 1e5].join(",") + ")";
}
export function recolor(shape, patch) {
  const result = { ...patch };
  for (const key of ["fillColor", "outlineColor"]) {
    if (/^#[\da-f]{6}$/i.test(patch[key])) result[key] = paint(patch[key], svgColorParts(shape[key]).opacity);
  }
  return result;
}
function colors(image, channel) {
  const s = image?.shape;
  if (!s || image.chart || s.graphicFrameKind) return [];
  if (channel === "fill") {
    if (isLineShapeObject(image)) return [];
    if (s.fillPattern) {
      const { foreground, background } = s.fillPattern;
      return svgColorParts(background).opacity === 0 ? [foreground] : [foreground, background];
    }
    if (s.fillGradient?.stops?.length) return s.fillGradient.stops.map((stop) => stop.color);
  }
  const color = s[channel + "Color"];
  return color && color !== "none" ? [color] : [];
}
export function transparencyState(objects, channel) {
  const targets = [],
    values = new Set();
  for (const image of objects) {
    const paints = colors(image, channel);
    if (!paints.length) continue;
    targets.push(image);
    for (const color of paints) values.add(percent(color));
  }
  return { targets, value: values.size === 1 ? [...values][0] : null };
}
export function transparentShape(image, channel, value) {
  const s = image.shape;
  if (!colors(image, channel).length) return s;
  const set = (color) => paint(color, 1 - value / 100);
  if (channel === "fill" && s.fillPattern) {
    const pattern = s.fillPattern;
    return {
      ...s,
      fillPattern: {
        ...pattern,
        foreground: set(pattern.foreground),
        background:
          svgColorParts(pattern.background).opacity === 0 ? pattern.background : set(pattern.background),
      },
    };
  }
  if (channel === "fill" && s.fillGradient?.stops?.length) {
    const gradient = s.fillGradient;
    return {
      ...s,
      fillGradient: {
        ...gradient,
        stops: gradient.stops.map((stop) => ({ ...stop, color: set(stop.color) })),
      },
    };
  }
  const key = channel + "Color";
  return { ...s, [key]: set(s[key]) };
}
