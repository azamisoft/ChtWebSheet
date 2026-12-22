import { child, children } from "./excel-xml.js";

const val = (n, key) => child(n, key)?.getAttribute("val");
const num = (n, key, fallback) => {
  const raw = val(n, key);
  return raw != null && Number.isFinite(+raw) ? +raw : fallback;
};
const flag = (n, key) => !!child(n, key) && !/^(0|false|off)$/i.test(val(n, key));

function customErrors(node, side) {
  const data = child(node, side);
  if (!data) return {};
  const source = child(data, "numRef");
  const ref = child(source, "f")?.textContent;
  const points = [];
  for (const pt of children(child(source, "numCache") || child(data, "numLit"), "pt")) {
    const i = +pt.getAttribute("idx"),
      v = child(pt, "v")?.textContent;
    if (Number.isInteger(i) && i >= 0 && i < 1048576 && v && Number.isFinite(+v)) points[i] = +v;
  }
  return { [side]: points, ...(ref ? { [side + "Ref"]: ref } : {}) };
}

export function readSeriesAnalysis(series, style) {
  const trends = children(series, "trendline").map((t) => ({
    type: val(t, "trendlineType"),
    order: num(t, "order", 2),
    period: num(t, "period", 2),
    intercept: num(t, "intercept"),
    forward: num(t, "forward", 0),
    backward: num(t, "backward", 0),
    equation: flag(t, "dispEq"),
    rSquared: flag(t, "dispRSqr"),
    ...style(child(t, "spPr")),
  }));
  const errorBars = children(series, "errBars").map((e) => ({
    axis: val(e, "errDir") || "y",
    direction: val(e, "errBarType") || "both",
    type: val(e, "errValType"),
    value: num(e, "val", 1),
    noCap: flag(e, "noEndCap"),
    ...customErrors(e, "plus"),
    ...customErrors(e, "minus"),
    ...style(child(e, "spPr")),
  }));
  return { ...(trends.length ? { trends } : {}), ...(errorBars.length ? { errorBars } : {}) };
}

export function readChartTable(plotArea) {
  const node = child(plotArea, "dTable");
  return node
    ? {
        dataTable: Object.fromEntries(
          ["showKeys", "showOutline", "showHorzBorder", "showVertBorder"].map((k) => [k, flag(node, k)]),
        ),
      }
    : {};
}

// Changing referenced values refreshes the preview and OOXML cache, not the design.
export function errorBarDesign(s) {
  if (!s.errorBars?.length) return {};
  return {
    errorBars: s.errorBars.map((b) => ({
      ...b,
      plus: b.plusRef ? null : b.plus,
      minus: b.minusRef ? null : b.minus,
    })),
  };
}
