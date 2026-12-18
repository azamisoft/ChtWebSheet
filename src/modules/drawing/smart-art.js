import { child, children, descendants, escapeXml as esc } from "../workbook/excel-xml.js";

// The outline contains only semantic nodes. Presentation, transition and
// document points are kept in the original part, never exposed as labels.
const idOf = (n) => n.getAttribute("modelId");
export function diagramNodes(root) {
  const points = children(child(root, "ptLst"), "pt");
  const entry = points.find((p) => p.getAttribute("type") === "doc");
  const data = new Map(
    points
      .filter((p) => ["node", "asst"].includes(p.getAttribute("type") || "node"))
      .map((p) => [idOf(p), p]),
  );
  const edges = children(child(root, "cxnLst"), "cxn").filter(
    (e) => (e.getAttribute("type") || "parOf") === "parOf",
  );
  const branches = new Map(),
    nested = new Set();
  for (const edge of edges.sort((a, b) => +a.getAttribute("srcOrd") - b.getAttribute("srcOrd"))) {
    const from = edge.getAttribute("srcId"),
      to = edge.getAttribute("destId");
    if (!branches.has(from)) branches.set(from, []);
    branches.get(from).push(to);
    if (data.has(from)) nested.add(to);
  }
  const nodes = [],
    seen = new Set();
  function visit(from, depth) {
    const stack = [{ id: from, depth }];
    while (stack.length) {
      const { id, depth } = stack.pop();
      if (seen.has(id)) continue;
      seen.add(id);
      const point = data.get(id);
      if (point) {
        const label = children(child(point, "t"), "p")
          .map((p) =>
            descendants(p, "t")
              .map((t) => t.textContent)
              .join(""),
          )
          .join(" ");
        nodes.push({ id, point, depth, label });
      }
      for (const target of [...(branches.get(id) || [])].reverse())
        stack.push({ id: target, depth: point ? depth + 1 : depth });
    }
  }
  if (entry) visit(idOf(entry), 0);
  for (const id of data.keys()) if (!nested.has(id)) visit(id, 0);
  for (const id of data.keys()) visit(id, 0);
  return { nodes, entry, edges };
}

export function outline(value) {
  const stack = [];
  return String(value)
    .split(/\r?\n/)
    .map((line, i) => {
      const spaces = line.match(/^(?:\t|  )*/)[0];
      const depth = Math.min(stack.length, spaces.replaceAll("  ", "\t").length);
      stack.length = depth;
      const parent = stack.at(-1);
      stack.push(i);
      return { label: line.slice(spaces.length), parent, depth };
    });
}
export const outlineText = (rows) => rows.map((row) => "\t".repeat(row.depth) + row.label).join("\n");

// Layout in logical coordinates and convert only the final boxes to
// percentages so zoom, print and editor previews share one arrangement.
function positioned(kind, count, w, h) {
  const points = [];
  let edges = "";
  for (let i = 0; i < count; i++) {
    let x, y, bw, bh;
    if (kind === "cycle" || kind === "radial") {
      const radial = kind === "radial";
      const n = Math.max(1, count - Number(radial));
      const theta = (2 * Math.PI * (i - Number(radial))) / n - Math.PI / 2;
      const center = count === 1 || (radial && i === 0);
      x = w * (0.5 + (center ? 0 : 0.34 * Math.cos(theta)));
      y = h * (0.5 + (center ? 0 : 0.34 * Math.sin(theta)));
      const size = count === 1 ? 0.68 : Math.min(0.28, 1.26 / n);
      bw = w * size;
      bh = h * size;
    } else if (kind === "matrix") {
      const cols = Math.ceil(Math.sqrt(count)),
        levels = Math.ceil(count / cols);
      x = (((i % cols) + 0.5) * w) / cols;
      y = ((Math.floor(i / cols) + 0.5) * h) / levels;
      bw = (0.91 * w) / cols;
      bh = (0.91 * h) / levels;
    } else {
      x = w / 2;
      y = ((i + 0.5) * h) / count;
      bw = w * (kind === "pyramid" ? 0.32 + (0.62 * (i + 1)) / count : 0.86);
      bh = (h * (kind === "pyramid" ? 0.94 : 0.76)) / count;
    }
    points.push({ x, y, bw, bh });
  }
  if (count > 1 && ["cycle", "radial", "vertical"].includes(kind)) {
    for (const [i, p] of points.entries()) {
      if (i === 0 && kind !== "cycle") continue;
      const a = points[kind === "radial" ? 0 : (i + count - 1) % count];
      edges += '<path d="M' + a.x + " " + a.y + "L" + p.x + " " + p.y + '"/>';
    }
  }
  return { points, edges };
}

// Give each subtree a contiguous span of leaf slots. Parent centers
// follow child centers, avoiding line crossings and text collisions.
export function smartMarkup(image, box) {
  const rows = outline(image.shape.text);
  const requested = image.smartArt.layout;
  const tree = image.smartArt.hierarchy || (requested !== "radial" && rows.some((r) => r.depth));
  const kind = tree
    ? "hierarchy"
    : ["cycle", "radial", "matrix", "pyramid", "vertical"].includes(requested)
      ? requested
      : "process";
  const depth = rows.reduce((n, r) => Math.max(n, r.depth + 1), 1);
  for (const [i, row] of rows.entries()) {
    row.children = [];
    if (row.parent != null) rows[row.parent].children.push(i);
  }
  let leaves = 0;
  for (const row of rows) if (!row.children.length) row.slot = leaves++ + 0.5;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (r.children.length) r.slot = (rows[r.children[0]].slot + rows[r.children.at(-1)].slot) / 2;
  }
  const w = box?.width || 320,
    h = box?.height || 140,
    dx = w / leaves,
    dy = h / depth;
  const shapes = tree || kind === "process" ? null : positioned(kind, rows.length, w, h);
  let edges = shapes?.edges || "",
    blocks = "";
  for (const [i, row] of rows.entries()) {
    const { x, y, bw, bh } = shapes?.points[i] || {
      x: row.slot * dx,
      y: (row.depth + 0.5) * dy,
      bw: dx * 0.86,
      bh: dy * (tree ? 0.68 : 0.82),
    };
    if (!shapes && row.parent != null) {
      const up = rows[row.parent],
        middle = y - dy / 2;
      edges +=
        '<path d="M' +
        up.slot * dx +
        " " +
        (y - dy + bh / 2) +
        "V" +
        middle +
        "H" +
        x +
        "V" +
        (y - bh / 2) +
        '"/>';
    } else if (kind === "process" && i) {
      edges += '<path d="M' + (x - dx + bw / 2) + " " + y + "H" + (x - bw / 2) + 'm-3 -3l3 3l-3 3"/>';
    }
    const size = Math.min(
      18,
      bh * 0.54,
      Math.sqrt((bw * bh * 0.56) / Math.max(1, Array.from(row.label).length)),
    );
    blocks +=
      '<div data-smart-node="' +
      i +
      '" data-depth="' +
      row.depth +
      '" style="position:absolute;box-sizing:border-box;display:grid;place-items:center;overflow:hidden;overflow-wrap:anywhere;white-space:pre-wrap;font-weight:500;line-height:1.15;border-radius:5px;text-align:center;color:white;background:' +
      ["#1d647c", "#267b74", "#465785"][(shapes ? i : row.depth) % 3] +
      ";left:" +
      ((x - bw / 2) * 100) / w +
      "%;top:" +
      ((y - bh / 2) * 100) / h +
      "%;width:" +
      (bw * 100) / w +
      "%;height:" +
      (bh * 100) / h +
      "%;font-size:" +
      size +
      'px">' +
      esc(row.label) +
      "</div>";
  }
  return (
    '<div class="sheet-shape-text-layer sheet-shape-text-block" data-smart-layout="' +
    kind +
    '" style="position:absolute;inset:0;pointer-events:none;overflow:hidden"><svg width="100%" height="100%" viewBox="0 0 ' +
    w +
    " " +
    h +
    '" preserveAspectRatio="none" stroke="#537487" stroke-width="1.5" fill="none">' +
    edges +
    "</svg>" +
    blocks +
    "</div>"
  );
}
