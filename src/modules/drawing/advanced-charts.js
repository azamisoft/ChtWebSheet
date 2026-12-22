import { analyzeSeries } from "./chart-analysis.js";
import { chartTable, chartAnalysisSvg } from "./chart-analysis-svg.js";
import { child, children, descendants, escapeXml as esc, xml } from "../workbook/excel-xml.js";
const palette = ["#326bc4", "#e58234", "#369373", "#7759b5", "#c34c68", "#4894af"];
const color = (s, i) => (/^#[\da-f]{6}$/i.test(s?.color) ? s.color : palette[i % palette.length]);
export const extendedTypes = [
  "treemap",
  "waterfall",
  "funnel",
  "sunburst",
  "boxWhisker",
  "clusteredColumn",
  "paretoLine",
];
export function chartEx(xmlText) {
  const root = xml(xmlText),
    data = children(child(root, "chartData"), "data");
  const series = [];
  let labels = [],
    labelsRef,
    type;
  for (const item of descendants(child(root, "chart"), "series")) {
    const layout = item.getAttribute("layoutId");
    if (!extendedTypes.includes(layout)) continue;
    const d = data.find((n) => n.getAttribute("id") === child(item, "dataId")?.getAttribute("val"));
    const val = child(d, "numDim"),
      cat = child(d, "strDim");
    const values = level(child(val, "lvl"), true);
    if (!values.length) continue;
    type ||= layout;
    const levels = children(cat, "lvl").map((l) => level(l, false));
    labels = levels[0] || values.map((_, i) => String(i + 1));
    labelsRef = child(cat, "f")?.textContent;
    const subtotals = descendants(item, "idx").map((n) => Number(n.getAttribute("val")));
    series.push({
      name: descendants(child(item, "tx"), "v")[0]?.textContent || layout,
      values,
      levels,
      layout,
      subtotals,
      inclusive: descendants(item, "statistics")[0]?.getAttribute("quartileMethod") === "inclusive",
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
    for (const p of children(node, "pt")) {
      const index = Number(p.getAttribute("idx"));
      if (!Number.isInteger(index) || index < 0 || index >= 1048576) continue;
      a[index] = numeric
        ? p.textContent.trim() && Number.isFinite(+p.textContent)
          ? +p.textContent
          : null
        : p.textContent;
    }
    const count = Number(node?.getAttribute("ptCount"));
    if (count > a.length && count <= 1048576 && Number.isInteger(count)) a.length = count;
    return a;
  }
}
export function extendedXml(chart) {
  function dim(tag, type, values, ref, levels = []) {
    const body = [values, ...levels.slice(1)]
      .map((row) => {
        const pts = row
          .map((v, i) => (v == null ? "" : '<cx:pt idx="' + i + '">' + esc(String(v)) + "</cx:pt>"))
          .join("");
        return '<cx:lvl ptCount="' + row.length + '">' + pts + "</cx:lvl>";
      })
      .join("");
    return (
      "<cx:" +
      tag +
      ' type="' +
      type +
      '">' +
      (ref ? "<cx:f>" + esc(ref) + "</cx:f>" : "") +
      body +
      "</cx:" +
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
        dim("strDim", "cat", chart.labels || [], chart.labelsRef, s.levels) +
        dim("numDim", "val", s.values, s.valuesRef) +
        "</cx:data>",
    )
    .join("");
  const series = chart.series
    .map(
      (s, i) =>
        '<cx:series layoutId="' +
        (extendedTypes.includes(s.layout) ? s.layout : chart.type) +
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
  const left = chart.dataTable ? Math.max(box.left, 68) : box.left;
  let {top, bottom} = box;
  const right = box.right - 26,
    width = Math.max(1, right - left);
  let height = Math.max(1, bottom - top);
  const series = chart.series,
    labels = chart.labels || [];
  if (!series.length) return "";
  if (["funnel", "sunburst", "boxWhisker"].includes(type))
    return specialty(chart, type, { left, top, width, height });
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
  const totals = new Map(),
    stacks = new Map();
  const plots = series.map((s, k) => {
    const kind =
      type === "combo" ? s.plotType || (k ? "line" : "column") : s.layout === "paretoLine" ? "line" : type;
    const second = s.secondary ?? (type === "combo" && k > 0);
    const grouping = s.grouping || chart.grouping;
    const stacked = kind !== "waterfall" && ["stacked", "percentStacked"].includes(grouping);
    const key = kind + second + grouping;
    const values = kind === "scatter" && s.yValues ? s.yValues : s.values;
    if (grouping === "percentStacked")
      values.forEach((v, i) => {
        if (Number.isFinite(v)) totals.set(key + ":" + i, (totals.get(key + ":" + i) || 0) + Math.abs(v));
      });
    return { ...s, values, ...(kind === "scatter" ? {xValues: s.xValues || s.values} : {}), kind, second, stacked, grouping, key, slot: stacked ? key : k };
  });
  for (const s of plots) {
    let sum = 0;
    s.points = Array.from(s.values, (v, i) => {
      if (!Number.isFinite(v)) {
        if (chart.blankMode !== "zero") return null;
        v = 0;
      }
      const total = s.subtotals?.includes(i),
        id = s.key + ":" + i,
        stack = id + ":" + (v < 0);
      if (s.grouping === "percentStacked") v /= totals.get(id) || 1;
      const from = s.stacked ? stacks.get(stack) || 0 : type === "waterfall" && !total ? sum : 0;
      sum = from + v;
      if (s.stacked) stacks.set(stack, sum);
      return { i, from, to: sum, total, v };
    }).filter(Boolean);
    if (s.trends?.length || s.errorBars?.length) s.analysis = analyzeSeries(s);
  }
  const captions = plots.reduce((n,s) => n+(s.analysis?.trends.filter(t => t.label).length || 0),0);
  const warning = plots.some(s=>s.analysis?.warnings.size);
  const captionTop = top;
  top += (captions + Number(warning)) * 14 + (plots.some(s=>s.analysis) ? 10 : 0);
  if (chart.dataTable) bottom -= 16 * (series.length + 1) - 6;
  height = bottom - top;
  if ((height < 24 || width < 40 || (chart.dataTable && step < 8)) && (chart.dataTable || plots.some(s=>s.analysis)))
    return text((left + right)/2, box.top + 14, "Preview unavailable: enlarge chart");
  let markup = "";
  const scales = [false, true].map((second) => {
    const vals = plots
      .filter((p) => p.second === second)
      .flatMap((s) => s.points.flatMap((p) => [p.from, p.to]).concat(s.analysis?.extent || []));
    if (!vals.length) return;
    const axis = chart.axes?.[second ? "secondary" : "value"] || {};
    const log = axis.logBase >= 2 && vals.some((v) => v > 0);
    const min = axis.min ?? vals.reduce((a, b) => (log && b <= 0 ? a : Math.min(a, b)), log ? Infinity : 0);
    const max = axis.max ?? vals.reduce((a, b) => Math.max(a, b), 0);
    const start = log ? Math.log(Math.max(min, Number.MIN_VALUE)) : min;
    const span = (log ? Math.log(Math.max(max, Number.MIN_VALUE)) : max) - start || 1;
    const y = (v) => {
      const ratio = Math.min(
        1,
        Math.max(0, ((log ? Math.log(Math.max(v, Number.MIN_VALUE)) : v) - start) / span),
      );
      return axis.reversed ? top + ratio * height : bottom - ratio * height;
    };
    for (let i = 0; i <= 4; i++) {
      const value = log ? Math.exp(start + (i * span) / 4) : min + (i * span) / 4;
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
  const groups = [
    ...new Set(plots.filter((p) => !["area", "line", "scatter"].includes(p.kind)).map((p) => p.slot)),
  ];
  plots.forEach((s, k) => {
    const y = scales[+s.second];
    if (!y) return;
    const fill = color(s, k);
    const horizontal = s.kind === "scatter" ? (s.xValues || series[k].values).filter(Number.isFinite) : [];
    const minX = horizontal.reduce((a, b) => Math.min(a, b), Infinity),
      maxX = horizontal.reduce((a, b) => Math.max(a, b), -Infinity);
    const scatterX = (value) => left + width * (value - minX) / (maxX - minX || 1);
    const x = (i) => horizontal.length ? scatterX(s.xValues[i])
      : left + ((chart.axes?.category?.reversed ? n - i - 1 : i) + 0.5) * step;
    const offset = groups.includes(s.slot) && !["line","area","scatter"].includes(s.kind)
      ? step * 0.72 * ((groups.indexOf(s.slot)+0.5)/groups.length-0.5) : 0;
    s.at = i => x(i) + offset;
    s.trendX = horizontal.length ? scatterX : value => s.at(value-1);
    s.y = y;
    const caps = new Map();
    for (const e of s.analysis?.errors || [])
      caps.set(e.i, Math.min(y(e.low),y(e.high),caps.get(e.i) ?? Infinity));
    const labelsFor = s.dataLabels || chart.dataLabels;
    const points = s.points.filter((p) => Number.isFinite(x(p.i)));
    if (["line", "area", "scatter"].includes(s.kind)) {
      const sections = [];
      for (const p of points) {
        const prev = sections.at(-1)?.at(-1);
        if (!prev || (chart.blankMode !== "span" && p.i !== prev.i + 1)) sections.push([]);
        sections.at(-1).push(p);
      }
      for (const section of sections) {
        const upper = section.map((p) => x(p.i) + "," + y(p.to)).join(" ");
        if (s.kind === "area") {
          const lower = section
            .slice()
            .reverse()
            .map((p) => x(p.i) + "," + y(p.from))
            .join(" ");
          markup +=
            '<polygon data-grouping="' +
            esc(s.grouping || "standard") +
            '" fill="' +
            fill +
            '" fill-opacity=".78" points="' +
            upper +
            " " +
            lower +
            '"/>';
        } else if (s.kind === "line")
          markup += '<polyline fill="none" stroke="' + fill + '" stroke-width="2" points="' + upper + '"/>';
      }
      if (s.kind !== "area")
        for (const p of points)
          markup += '<circle cx="' + x(p.i) + '" cy="' + y(p.to) + '" r="3" fill="' + fill + '"/>';
    } else
      for (const p of points) {
        const bar = (step * 0.72) / groups.length,
          at = x(p.i) - step * 0.36 + groups.indexOf(s.slot) * bar;
        const shade =
          type === "waterfall" ? (p.total ? "#64748b" : p.to < p.from ? "#c74c55" : "#207b74") : fill;
        if (type === "waterfall" && p.i && !p.total)
          markup +=
            '<path d="M' + (at - step * 0.28) + " " + y(p.from) + "h" + step * 0.28 + '" stroke="#9ca3af"/>';
        markup += rect(at, Math.min(y(p.from), y(p.to)), bar, Math.abs(y(p.from) - y(p.to)), shade);
      }
    if (labelsFor)
      for (const p of points) {
        const label = [
          labelsFor.showSeriesName ? s.name : null,
          labelsFor.showCategoryName ? labels[p.i] : null,
          labelsFor.showValue ? s.values[p.i] : null,
          labelsFor.showPercent ? Math.round(p.v * 100) + "%" : null,
        ]
          .filter((v) => v != null)
          .join(labelsFor.separator || " ");
        if (label) markup += text(s.at(p.i), Math.min(y(p.to), caps.get(p.i) ?? Infinity) - 5, label);
      }
  });
  markup += chartAnalysisSvg(plots, {left,right,captionTop});
  const gap = Math.max(1, Math.ceil(48 / step));
  if (chart.dataTable) markup += chartTable(chart,plots,n,{left,right,bottom,step},color);
  else labels.forEach((v, i) => {
    if (i % gap === 0)
      markup += text(
        left + ((chart.axes?.category?.reversed ? n - i - 1 : i) + 0.5) * step,
        bottom + 14,
        Array.from(String(v)).slice(0, 7).join(""),
      );
  });
  return '<g data-plot="' + type + '">' + markup + "</g>";
}

function specialty(chart, type, { left, top, width, height }) {
  const { series, labels = [] } = chart;
  const rows = series
    .flatMap((s, k) => Array.from(s.values, (v, i) => ({ v, i, k, s })))
    .filter((r) => Number.isFinite(r.v));
  let out = "";
  if (type === "funnel") {
    const stages = rows.filter((p) => p.v >= 0);
    const max = stages.reduce((m, r) => Math.max(m, r.v), 1e-10);
    const dy = height / Math.max(1, stages.length);
    stages.forEach(({ v, i, k }, j) => {
      const w = (width * v) / max,
        y = top + dy * j;
      out += rect(left + (width - w) / 2, y, w, Math.max(0.5, dy - 2), color(null, j));
      if (dy >= 12)
        out += text(
          left + width / 2,
          y + dy / 2 + 3,
          (labels[i] ?? series[k].name) + " " + v,
          "middle",
          w > width * 0.6 ? "white" : "#192334",
        );
    });
  } else if (type === "boxWhisker") {
    const values = rows.map((r) => r.v);
    if (!values.length) return "";
    const min = values.reduce((a, b) => Math.min(a, b)),
      max = values.reduce((a, b) => Math.max(a, b));
    const y = (v) => top + height * (max === min ? 0.5 : (max - v) / (max - min));
    const step = width / series.length;
    series.forEach((s, i) => {
      const a = s.values.filter(Number.isFinite).sort((a, b) => a - b);
      if (!a.length) return;
      const median = (list) =>
        list.length ? (list[(list.length - 1) >> 1] + list[list.length >> 1]) / 2 : a[0];
      const mid = median(a),
        half = s.inclusive ? Math.ceil(a.length / 2) : Math.floor(a.length / 2);
      const lo = median(a.slice(0, half)),
        hi = median(a.slice(a.length - half));
      const inside = a.filter((v) => v >= lo - 1.5 * (hi - lo) && v <= hi + 1.5 * (hi - lo));
      const x = left + (i + 0.5) * step,
        w = step * 0.48;
      const low = y(inside[0]),
        high = y(inside.at(-1));
      out +=
        '<path d="M' +
        x +
        " " +
        low +
        "V" +
        high +
        "M" +
        (x - w / 3) +
        " " +
        low +
        "h" +
        (w * 2) / 3 +
        "M" +
        (x - w / 3) +
        " " +
        high +
        "h" +
        (w * 2) / 3 +
        '" stroke="#354254"/>';
      out += rect(x - w / 2, y(hi), w, Math.max(1, y(lo) - y(hi)), color(s, i));
      out += '<path d="M' + (x - w / 2) + " " + y(mid) + "h" + w + '" stroke="#172336" stroke-width="2"/>';
      for (const v of a)
        if (v < inside[0] || v > inside.at(-1))
          out += '<circle cx="' + x + '" cy="' + y(v) + '" r="2" fill="' + color(s, i) + '"/>';
      out += text(x, top + height + 13, s.name || i + 1);
    });
  } else {
    const root = { size: 0, children: new Map() },
      cx = left + width / 2,
      cy = top + height / 2;
    let depth = 1;
    for (const { v, i, s } of rows) {
      if (v <= 0) continue;
      const names = [labels[i] ?? i + 1, ...(s.levels?.slice(1) || []).map((l) => l[i])]
        .filter((n) => n != null && n !== "")
        .reverse();
      depth = Math.max(depth, names.length);
      let node = root;
      node.size += v;
      for (const name of names) {
        if (!node.children.has(name)) node.children.set(name, { size: 0, name, children: new Map() });
        node = node.children.get(name);
        node.size += v;
      }
    }
    const dr = Math.min(width, height) / 2 / depth;
    const point = (r, a) => [cx + Math.cos(a) * r, cy + Math.sin(a) * r].join(" ");
    function ring(parent, r, start, span, branch) {
      let angle = start,
        i = 0;
      for (const item of parent.children.values()) {
        const arc = (span * item.size) / parent.size;
        const end = angle + Math.min(2 * Math.PI - 0.00001, arc);
        const flags = arc > Math.PI ? " 0 1 " : " 0 0 ";
        const path =
          "M" +
          point(r, angle) +
          "L" +
          point(r + dr, angle) +
          "A" +
          (r + dr) +
          " " +
          (r + dr) +
          flags +
          "1 " +
          point(r + dr, end) +
          "L" +
          point(r, end) +
          (r ? "A" + r + " " + r + flags + "0 " + point(r, angle) : "") +
          "Z";
        const index = branch ?? i;
        out +=
          '<path d="' +
          path +
          '" fill="' +
          color(null, index) +
          '" opacity="' +
          (1 - (0.3 * r) / (dr * depth)) +
          '" stroke="white"><title>' +
          esc(item.name + " " + item.size) +
          "</title></path>";
        const mid = angle + arc / 2;
        if ((r + dr / 2) * arc > 27 && dr > 14)
          out += text(
            cx + Math.cos(mid) * (r + dr / 2),
            cy + Math.sin(mid) * (r + dr / 2) + 3,
            item.name,
            "middle",
            "white",
          );
        ring(item, r + dr, angle, arc, index);
        i++;
        angle += arc;
      }
    }
    ring(root, 0, -Math.PI / 2, 2 * Math.PI);
  }
  return '<g data-plot="' + type + '">' + out + "</g>";
}
