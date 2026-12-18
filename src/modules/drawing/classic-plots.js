import { escapeXml } from "../workbook/excel-xml.js";

export const classicPlots = ["radar", "bubble", "doughnut", "stock"];
const colors = ["#326bc4", "#e58234", "#369373", "#7759b5", "#c34c68", "#4894af"];
const color = (v, i) => (/^#[a-f0-9]{6}$/i.test(v) ? v : colors[i % colors.length]);
const tau = Math.PI * 2;
const finite = (a) => a.filter(Number.isFinite);
function scale(values, axis = {}, baseline = false) {
  const min = axis.min ?? values.reduce((m, x) => Math.min(m, x), baseline ? 0 : Infinity);
  const max = axis.max ?? values.reduce((m, x) => Math.max(m, x), baseline ? 0 : -Infinity);
  return (v) => {
    const p = max === min ? 0.5 : Math.min(1, Math.max(0, (v - min) / (max - min)));
    return axis.reversed ? 1 - p : p;
  };
}
export function classicPlot(chart, type, box) {
  const { left, top } = box,
    w = box.right - left,
    h = box.bottom - top,
    cx = left + w / 2,
    cy = top + h / 2;
  const all = chart.series || [],
    labels = chart.labels || [],
    polar = (a, r) => [cx + Math.sin(a) * r, cy - Math.cos(a) * r];
  if (w <= 0 || h <= 0 || !all.length) return "";
  let out = "";
  const line = (x, y, X, Y, c = "#bdc8d5") =>
    '<path d="M' + x + " " + y + "L" + X + " " + Y + '" stroke="' + c + '"/>';
  if (type === "doughnut") {
    const hole = Math.min(0.9, Math.max(0.1, (chart.holeSize ?? 50) / 100));
    const radius = Math.min(w, h) * 0.48;
    all.forEach((s, k) => {
      const r = radius * (hole + ((1 - hole) * (k + 0.5)) / all.length),
        stroke = (radius * (1 - hole)) / all.length;
      const sum = finite(s.values).reduce((n, v) => n + Math.abs(v), 0);
      let angle = ((chart.firstSliceAng || 0) * Math.PI) / 180;
      s.values.forEach((v, i) => {
        if (!Number.isFinite(v) || !v || !sum) return;
        const arc = (tau * Math.abs(v)) / sum,
          c = color(s.pointColors?.[i], i);
        const a = polar(angle, r),
          b = polar(angle + arc, r);
        out +=
          (arc >= tau - 1e-10
            ? '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '"'
            : '<path d="M' + a + "A" + r + " " + r + " 0 " + (arc > Math.PI ? 1 : 0) + " 1 " + b + '"') +
          ' fill="none" stroke="' +
          c +
          '" stroke-width="' +
          stroke +
          '"><title>' +
          escapeXml((labels[i] ?? i + 1) + " " + v) +
          "</title>" +
          (arc >= tau - 1e-10 ? "</circle>" : "</path>");
        angle += arc;
      });
    });
  } else if (type === "radar") {
    const n = Math.max(3, ...all.map((s) => s.values.length)),
      radius = Math.min(w, h) * 0.38;
    const norm = scale(
      all.flatMap((s) => finite(s.values)),
      chart.axes?.value,
      true,
    );
    const point = (i, v) => polar((tau * i) / n, v * radius);
    for (let j = 1; j <= 4; j++)
      out +=
        '<polygon points="' +
        Array.from({ length: n }, (_, i) => point(i, j / 4)).join(" ") +
        '" fill="none" stroke="#d5dfeb"/>';
    for (let i = 0; i < n; i++) {
      out += line(cx, cy, ...point(i, 1));
      const [x, y] = point(i, 1.18);
      out +=
        '<text text-anchor="middle" x="' +
        x +
        '" y="' +
        (y + 3) +
        '" font-size="10">' +
        escapeXml(labels[i] ?? i + 1) +
        "</text>";
    }
    all.forEach((s, k) => {
      const c = color(s.color, k),
        pts = s.values.map((v, i) => point(i, Number.isFinite(v) ? norm(v) : 0));
      out +=
        '<polygon points="' +
        pts.join(" ") +
        '" fill="' +
        (chart.radarStyle === "filled" ? c : "none") +
        '" fill-opacity=".25" stroke="' +
        c +
        '" stroke-width="2"/>';
      if (chart.radarStyle === "marker")
        for (const [x, y] of pts) out += '<circle cx="' + x + '" cy="' + y + '" r="3" fill="' + c + '"/>';
    });
  } else if (type === "bubble") {
    const r = Math.min(w, h) * 0.12,
      data = [];
    all.forEach((s, k) =>
      s.values.forEach((x, i) => {
        const y = s.yValues?.[i],
          size = s.bubbleSizes?.[i];
        if ([x, y, size].every(Number.isFinite) && size > 0)
          data.push({ x, y, size, c: color(s.pointColors?.[i] || s.color, k) });
      }),
    );
    const X = scale(
        data.map((p) => p.x),
        chart.axes?.category,
      ),
      Y = scale(
        data.map((p) => p.y),
        chart.axes?.value,
      );
    data.sort((a, b) => b.size - a.size);
    for (const v of data)
      out +=
        '<circle cx="' +
        (left + r + (w - 2 * r) * X(v.x)) +
        '" cy="' +
        (top + r + (h - 2 * r) * (1 - Y(v.y))) +
        '" r="' +
        r * Math.sqrt(v.size / data[0].size) +
        '" fill="' +
        v.c +
        '" fill-opacity=".64"><title>' +
        [v.x, v.y, v.size].join(", ") +
        "</title></circle>";
  } else if (type === "stock") {
    const [close, low, high, open] = [...all].reverse();
    if (!high) return "";
    const n = close.values.length,
      norm = scale(
        all.flatMap((s) => finite(s.values)),
        chart.axes?.value,
      );
    const Y = (v) => top + 2 + (1 - norm(v)) * (h - 4);
    close.values.forEach((v, i) => {
      const lo = low.values[i],
        hi = high.values[i],
        o = open?.values[i];
      if (![v, lo, hi].every(Number.isFinite)) return;
      const x = left + (w * (i + 0.5)) / n,
        bar = Math.min(24, (w / n) * 0.58),
        c = v < o ? "#bd4246" : "#1f8066";
      out += line(x, Y(lo), x, Y(hi), c);
      if (Number.isFinite(o))
        out +=
          '<rect x="' +
          (x - bar / 2) +
          '" y="' +
          Math.min(Y(o), Y(v)) +
          '" width="' +
          bar +
          '" height="' +
          Math.max(1, Math.abs(Y(o) - Y(v))) +
          '" stroke="' +
          c +
          '" fill="' +
          (v < o ? c : "white") +
          '"/>';
      else out += line(x, Y(v), x + bar / 2, Y(v), c);
    });
  }
  return '<g data-native-plot="' + type + '">' + out + "</g>";
}
