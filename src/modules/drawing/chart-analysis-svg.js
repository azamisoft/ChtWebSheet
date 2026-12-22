import { escapeXml as esc } from "../workbook/excel-xml.js";

function fitted(x, y, value, width, fill = "#334155", anchor = "middle") {
  const squeeze =
    Array.from(String(value)).length * 6 > width
      ? ' textLength="' + width + '" lengthAdjust="spacingAndGlyphs"'
      : "";
  return (
    '<text font-size="11" x="' +
    x +
    '" y="' +
    y +
    '" text-anchor="' +
    anchor +
    '" fill="' +
    fill +
    '"' +
    squeeze +
    ">" +
    esc(value) +
    "</text>"
  );
}
export function chartTable(chart, plots, n, box, color) {
  const { left, right, bottom, step } = box,
    d = chart.dataTable;
  const start = left - 61,
    top = bottom + 9,
    h = 16;
  const rows = [chart.labels || [], ...plots.map((s) => s.values)];
  let out = '<g data-chart-table="true">';
  if (d.showOutline)
    out +=
      '<rect x="' +
      start +
      '" y="' +
      top +
      '" width="' +
      (right - start) +
      '" height="' +
      rows.length * h +
      '" fill="none" stroke="#94a3b8"/>';
  const grid = (x, y, path) => '<path d="M' + x + " " + y + path + '" stroke="#cbd5e1"/>';
  if (d.showVertBorder) for (let i = 0; i < n; i++) out += grid(left + step * i, top, "v" + rows.length * h);
  rows.forEach((row, k) => {
    const y = top + k * h;
    if (k) {
      if (d.showHorzBorder) out += grid(start, y, "h" + (right - start));
      const series = plots[k - 1];
      if (d.showKeys)
        out +=
          '<rect data-table-key="' +
          k +
          '" x="' +
          (start + 4) +
          '" y="' +
          (y + 5) +
          '" width="7" height="7" fill="' +
          color(series, k - 1) +
          '"/>';
      out += fitted(left - 4, y + 12, series.name || "", d.showKeys ? 44 : 52, "#334155", "end");
    }
    for (let i = 0; i < n; i++) {
      const x = left + (chart.axes?.category?.reversed ? n - i - 0.5 : i + 0.5) * step;
      out += fitted(x, y + 12, row[i] ?? (k ? "" : i + 1), Math.max(1, step - 4));
    }
  });
  return out + "</g>";
}
const ink = (spec, defaultColor) =>
  /^#[a-f0-9]{6}$/i.test(spec.outlineColor) ? spec.outlineColor : defaultColor;
const stroke = (spec) => Math.max(1, Math.min(8, +spec.outlineWidth || 1.5));

export function chartAnalysisSvg(plots, box) {
  const { left, right, captionTop } = box;
  let out = "",
    lineNo = 0;
  const warnings = new Set();
  for (const s of plots) {
    const { analysis, at, y, trendX } = s;
    if (!analysis) continue;
    for (const issue of analysis.warnings) warnings.add(issue);
    if (!y) continue;
    for (const { spec, samples, label } of analysis.trends) {
      const color = ink(spec, "#743593");
      const points = samples.map(([x, v]) => trendX(x) + "," + y(v)).join(" ");
      out +=
        '<polyline data-trendline="' +
        esc(spec.type) +
        '" points="' +
        points +
        '" fill="none" stroke="' +
        color +
        '" stroke-width="' +
        stroke(spec) +
        '" stroke-dasharray="5 3"/>';
      if (label) out += fitted((left + right) / 2, captionTop + lineNo++ * 14, label, right - left, color);
    }
    for (const { i, low, high, spec } of analysis.errors) {
      const x = at(i);
      if (!Number.isFinite(x)) continue;
      const cap = (value) => "M" + (x - 4) + " " + y(value) + "h8";
      let path = "M" + x + " " + y(low) + "V" + y(high);
      if (!spec.noCap)
        path += (spec.direction === "plus" ? "" : cap(low)) + (spec.direction === "minus" ? "" : cap(high));
      out +=
        '<path data-error-index="' +
        i +
        '" d="' +
        path +
        '" stroke="' +
        ink(spec, "#172033") +
        '" stroke-width="' +
        stroke(spec) +
        '" fill="none"/>';
    }
  }
  if (warnings.size)
    out += fitted(
      (left + right) / 2,
      captionTop + lineNo * 14,
      "Preview unavailable: " + [...warnings].join(", "),
      right - left,
      "#a33c18",
    );
  return out;
}
