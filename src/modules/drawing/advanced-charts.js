import { child, children, descendants, escapeXml as esc, xml } from "../workbook/excel-xml.js";
const palette = ["#326bc4", "#e58234", "#369373", "#7759b5", "#c34c68", "#4894af"];
const color = (s, i) => (/^#[\da-f]{6}$/i.test(s?.color) ? s.color : palette[i % palette.length]);
export function chartEx(xmlText) {
  const root = xml(xmlText),
    data = children(child(root, "chartData"), "data");
  const series = [];
  let labels = [],
    labelsRef,
    type;
  for (const item of descendants(child(root, "chart"), "series")) {
    const layout = item.getAttribute("layoutId");
    if (!["treemap", "waterfall"].includes(layout)) continue;
    const d = data.find((n) => n.getAttribute("id") === child(item, "dataId")?.getAttribute("val"));
    const val = child(d, "numDim"),
      cat = child(d, "strDim");
    const values = level(child(val, "lvl"), true);
    if (!values.length) continue;
    type = layout;
    const levels = children(cat, "lvl").map((l) => level(l, false));
    labels = levels[0] || values.map((_, i) => String(i + 1));
    labelsRef = child(cat, "f")?.textContent;
    const subtotals = descendants(item, "idx").map((n) => Number(n.getAttribute("val")));
    series.push({
      name: descendants(child(item, "tx"), "v")[0]?.textContent || layout,
      values,
      levels,
      subtotals,
      valuesRef: child(val, "f")?.textContent,
    });
  }
  if (!series.length) return null;
  const title = descendants(root, "title")[0];
  return {
    extended: true,
    type,
    title:
      descendants(title, "t")
        .map((n) => n.textContent)
        .join("") || descendants(title, "v")[0]?.textContent,
    labels,
    labelsRef,
    series,
    legend: { visible: false },
  };
  function level(node, numeric) {
    const a = [];
    for (const p of children(node, "pt"))
      a[Number(p.getAttribute("idx"))] = numeric ? Number(p.textContent) : p.textContent;
    return a;
  }
}
export function extendedXml(chart) {
  function dim(tag, type, values, ref) {
    const vals = values
      .map((v, i) => (v == null ? "" : '<cx:pt idx="' + i + '">' + esc(String(v)) + "</cx:pt>"))
      .join("");
    return (
      "<cx:" +
      tag +
      ' type="' +
      type +
      '">' +
      (ref ? "<cx:f>" + esc(ref) + "</cx:f>" : "") +
      '<cx:lvl ptCount="' +
      values.length +
      '">' +
      vals +
      "</cx:lvl></cx:" +
      tag +
      ">"
    );
  }
  const data = chart.series
    .map(
      (s, i) =>
        '<cx:data id="' +
        i +
        '">' +
        dim("strDim", "cat", chart.labels || [], chart.labelsRef) +
        dim("numDim", "val", s.values, s.valuesRef) +
        "</cx:data>",
    )
    .join("");
  const series = chart.series
    .map(
      (s, i) =>
        '<cx:series layoutId="' +
        chart.type +
        '"><cx:tx><cx:txData><cx:v>' +
        esc(s.name || chart.type) +
        '</cx:v></cx:txData></cx:tx><cx:dataId val="' +
        i +
        '"/></cx:series>',
    )
    .join("");
  const title = chart.title
    ? "<cx:title><cx:tx><cx:txData><cx:v>" + esc(chart.title) + "</cx:v></cx:txData></cx:tx></cx:title>"
    : "";
  return (
    '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData>' +
    data +
    "</cx:chartData><cx:chart>" +
    title +
    "<cx:plotArea><cx:plotAreaRegion>" +
    series +
    "</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"
  );
}
const text = (x, y, value, anchor = "middle", fill = "#334155") =>
  '<text x="' +
  x +
  '" y="' +
  y +
  '" text-anchor="' +
  anchor +
  '" fill="' +
  fill +
  '" font-size="11">' +
  esc(String(value)) +
  "</text>";
const rect = (x, y, w, h, c) =>
  '<rect x="' + x + '" y="' + y + '" width="' + w + '" height="' + h + '" fill="' + c + '"/>';
export function advancedPlot(chart, type, box) {
  const { left, top, bottom } = box;
  const right = box.right - 26,
    width = Math.max(1, right - left),
    height = Math.max(1, bottom - top);
  const series = chart.series,
    labels = chart.labels || [];
  if (!series.length) return "";
  if (type === "treemap") {
    const cells = series
      .flatMap((s, k) =>
        s.values.map((v, i) => ({
          size: Number(v),
          name: labels[i] ?? i + 1,
          group: s.levels?.[1]?.[i] ?? k,
          fill: color(null, series.length > 1 ? k : i),
        })),
      )
      .filter((v) => v?.size > 0);
    const items = new Map();
    for (const c of cells) {
      if (!items.has(c.group)) items.set(c.group, []);
      items.get(c.group).push(c);
    }
    const sum = (list) => list.reduce((a, b) => a + b.size, 0);
    function tile(nodes, x, y, w, h) {
      if (!nodes.length) return "";
      if (nodes.length === 1) {
        const n = nodes[0];
        if (n.children) return tile(n.children, x, y, w, h);
        const label = Array.from(String(n.name))
          .slice(0, Math.floor((w - 8) / 11))
          .join("");
        return (
          rect(x, y, Math.max(0, w - 1), Math.max(0, h - 1), n.fill) +
          (h > 16 && w > 20 ? text(x + w / 2, y + h / 2 + 3, label, "middle", "white") : "")
        );
      }
      const total = sum(nodes);
      let k = 1,
        cut = nodes[0].size;
      while (k < nodes.length - 1 && cut < total / 2) cut += nodes[k++].size;
      const first = nodes.slice(0, k),
        last = nodes.slice(k),
        f = cut / total;
      return w >= h
        ? tile(first, x, y, w * f, h) + tile(last, x + w * f, y, w * (1 - f), h)
        : tile(first, x, y, w, h * f) + tile(last, x, y + h * f, w, h * (1 - f));
    }
    return (
      '<g data-plot="treemap">' +
      tile(
        [...items.values()].map((children) => ({ children, size: sum(children) })),
        left,
        top,
        width,
        height,
      ) +
      "</g>"
    );
  }
  const n = Math.max(1, ...series.map((s) => s.values.length)),
    step = width / n;
  const plots = series.map((s, k) => {
    let sum = 0;
    return {
      ...s,
      kind: type === "waterfall" ? type : s.plotType || (k ? "line" : "column"),
      second: s.secondary ?? (type === "combo" && k > 0),
      points: s.values
        .map((v, i) => {
          if (!Number.isFinite(v)) return null;
          const total = s.subtotals?.includes(i);
          const from = type === "waterfall" && !total ? sum : 0;
          sum = from + v;
          return { i, from, to: sum, total };
        })
        .filter(Boolean),
    };
  });
  let markup = "";
  const scales = [false, true].map((second) => {
    const vals = plots
      .filter((p) => p.second === second)
      .flatMap((s) => s.points.flatMap((p) => [p.from, p.to]));
    if (!vals.length) return;
    const min = vals.reduce((a, b) => Math.min(a, b), 0),
      max = vals.reduce((a, b) => Math.max(a, b), 0),
      span = max - min || 1;
    const y = (v) => bottom - ((v - min) * height) / span;
    for (let i = 0; i <= 4; i++) {
      const value = min + (i * span) / 4;
      markup += text(
        second ? right + 4 : left - 5,
        y(value) + 3,
        Number(value.toPrecision(4)),
        second ? "start" : "end",
      );
    }
    markup +=
      '<path data-axis="' +
      (second ? "secondary" : "primary") +
      '" d="M' +
      (second ? right : left) +
      " " +
      top +
      "v" +
      height +
      '" stroke="#94a3b8"/>';
    return y;
  });
  const groups = plots.filter((p) => !["line", "scatter"].includes(p.kind));
  plots.forEach((s, k) => {
    const y = scales[+s.second];
    if (!y) return;
    const fill = color(s, k),
      x = (i) => left + (i + 0.5) * step;
    if (!groups.includes(s)) {
      if (s.kind === "line")
        markup +=
          '<polyline fill="none" stroke="' +
          fill +
          '" stroke-width="2" points="' +
          s.points.map((p) => x(p.i) + "," + y(p.to)).join(" ") +
          '"/>';
      for (const p of s.points)
        markup += '<circle cx="' + x(p.i) + '" cy="' + y(p.to) + '" r="3" fill="' + fill + '"/>';
    } else
      for (const p of s.points) {
        const bar = (step * 0.72) / groups.length,
          at = x(p.i) - step * 0.36 + groups.indexOf(s) * bar;
        const shade =
          type === "waterfall" ? (p.total ? "#64748b" : p.to < p.from ? "#c74c55" : "#207b74") : fill;
        if (type === "waterfall" && p.i && !p.total)
          markup +=
            '<path d="M' + (at - step * 0.28) + " " + y(p.from) + "h" + step * 0.28 + '" stroke="#9ca3af"/>';
        markup += rect(at, Math.min(y(p.from), y(p.to)), bar, Math.abs(y(p.from) - y(p.to)), shade);
      }
  });
  const gap = Math.max(1, Math.ceil(48 / step));
  labels.forEach((v, i) => {
    if (i % gap === 0)
      markup += text(left + (i + 0.5) * step, bottom + 14, Array.from(String(v)).slice(0, 7).join(""));
  });
  return '<g data-plot="' + type + '">' + markup + "</g>";
}
