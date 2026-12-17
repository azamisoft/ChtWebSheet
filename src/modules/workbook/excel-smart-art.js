import { add, child, children, descendants, serialize, xml } from "./excel-xml.js";
import { diagramNodes, outline, outlineText } from "../drawing/smart-art.js";

const diagramData = (p) =>
  /diagramData\+xml$/i.test(p.mime) || /^xl\/diagrams\/data[\w.-]*\.xml$/i.test(p.path);
export function readDiagram(assets, rel) {
  const file = assets.links.find((link) => link.id === rel)?.path;
  const data = assets.files.find((p) => diagramData(p) && (!file || p.path === file));
  if (!data) return;
  const { nodes } = diagramNodes(xml(data.source));
  if (!nodes.length) return;
  const layout = assets.files.find((p) => /diagramLayout\+xml$/i.test(p.mime));
  return {
    text: outlineText(nodes),
    path: data.path,
    hierarchy: /hierarchy|hierRoot|orgChart/i.test(layout?.source || ""),
  };
}
const idOf = (p) => p.getAttribute("modelId");
function run(parent, tag) {
  const node = parent.ownerDocument.createElementNS(
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a:" + tag,
  );
  parent.appendChild(node);
  return node;
}
function rename(container, label) {
  const items = descendants(container, "t").filter((n) => !n.children.length);
  if (!items.length) {
    if (!child(container, "bodyPr")) run(container, "bodyPr");
    const p = child(container, "p") || run(container, "p");
    items.push(run(run(p, "r"), "t"));
  }
  let start = 0;
  // Retain the run properties and boundaries of any existing rich label.
  for (const [i, item] of items.entries()) {
    const end = i === items.length - 1 ? label.length : start + item.textContent.length;
    item.textContent = label.slice(start, end);
    start = end;
  }
}
function updateGraph(root, text) {
  const { nodes, entry, edges } = diagramNodes(root);
  const rows = outline(text);
  const structural = nodes.length !== rows.length || nodes.some((n, i) => rows[i].depth !== n.depth);
  const changed = new Map(),
    used = new Set();
  const byLabel = new Map();
  for (const n of nodes) {
    if (!byLabel.has(n.label)) byLabel.set(n.label, []);
    byLabel.get(n.label).push(n);
  }
  const pts = child(root, "ptLst");
  const cxns = child(root, "cxnLst") || add(root, "cxnLst", {}, pts.nextSibling);
  const reserved = new Set([...children(pts), ...children(cxns)].map(idOf));
  let next = 0;
  function allocate() {
    while (reserved.has(String(++next))) {}
    return String(next);
  }
  // Match unchanged points before assigning replacements, so inserting a
  // sibling cannot silently transfer another point's style or identity.
  for (const [i, r] of rows.entries()) {
    const original = nodes[i];
    const match = !structural
      ? original
      : original?.label === r.label && !used.has(original.id)
        ? original
        : byLabel.get(r.label)?.find((n) => !used.has(n.id));
    if (match) {
      r.node = match;
      used.add(match.id);
    }
  }
  for (const [i, r] of rows.entries()) {
    if (!r.node) {
      const candidate = nodes[i];
      if (candidate && !used.has(candidate.id) && nodes.length === rows.length) r.node = candidate;
      else {
        const id = allocate();
        r.node = { id, point: add(pts, "pt", { modelId: id }) };
      }
      used.add(r.node.id);
    }
    const { id, point, label } = r.node;
    if (label !== r.label) {
      rename(child(point, "t") || add(point, "t", {}, child(point, "extLst")), r.label);
      changed.set(id, r.label);
    }
  }
  if (structural) {
    const doc = entry || add(pts, "pt", { modelId: allocate(), type: "doc" }, pts.firstChild);
    const stale = new Set(nodes.filter((n) => !used.has(n.id)).map((n) => n.id));
    const order = new Map();
    const existing = new Map(edges.map((e) => [e.getAttribute("destId"), e]));
    const keep = new Set();
    for (const r of rows) {
      const from = r.parent == null ? idOf(doc) : rows[r.parent].node.id;
      const index = order.get(from) || 0;
      order.set(from, index + 1);
      const edge =
        existing.get(r.node.id) ||
        add(cxns, "cxn", { modelId: allocate(), type: "parOf", destId: r.node.id, destOrd: 0 });
      keep.add(edge);
      edge.setAttribute("srcId", from);
      edge.setAttribute("srcOrd", index);
    }
    for (const e of edges)
      if (!keep.has(e)) {
        for (const attr of ["parTransId", "sibTransId"])
          if (e.hasAttribute(attr)) stale.add(e.getAttribute(attr));
        e.remove();
      }
    for (const p of children(pts, "pt"))
      if (stale.has(child(p, "prSet")?.getAttribute("presAssocID"))) stale.add(idOf(p));
    for (const p of children(pts, "pt")) if (stale.has(idOf(p))) p.remove();
    for (const e of children(cxns, "cxn"))
      if (stale.has(e.getAttribute("srcId")) || stale.has(e.getAttribute("destId"))) e.remove();
  }
  for (const e of children(cxns, "cxn")) {
    if (e.getAttribute("type") !== "presOf") continue;
    const id = e.getAttribute("srcId");
    if (changed.has(id)) changed.set(e.getAttribute("destId"), changed.get(id));
  }
  for (const p of children(pts, "pt")) {
    if (p.getAttribute("type") !== "pres") continue;
    const assoc = child(p, "prSet")?.getAttribute("presAssocID");
    if (changed.has(assoc)) changed.set(idOf(p), changed.get(assoc));
    if (changed.has(idOf(p)) && child(p, "t")) rename(child(p, "t"), changed.get(idOf(p)));
  }
  return { structural, changed };
}
export function editDiagram(files, { text, path }) {
  const data = files.find((p) => diagramData(p) && (!path || p.path === path));
  if (!data) throw Error("Missing SmartArt data");
  const root = xml(data.source);
  const { structural, changed } = updateGraph(root, text);
  // The cached drawing is generated by Office. Never use its labels as
  // identifiers, and invalidate only this diagram's obsolete layout cache.
  const cache = data.links.filter((link) => link.type.endsWith("/diagramDrawing"));
  const invalidate = new Set();
  for (const link of cache) {
    const part = files.find((p) => p.path === link.path);
    if (!part) continue;
    const drawing = xml(part.source);
    const matched = new Set();
    for (const shape of descendants(drawing, "sp")) {
      const id = idOf(shape);
      if (!changed.has(id) || !child(shape, "txBody")) continue;
      rename(child(shape, "txBody"), changed.get(id));
      matched.add(id);
    }
    if (structural || !matched.size) invalidate.add(link.id);
    else part.source = serialize(drawing);
  }
  if (invalidate.size) {
    for (const ext of descendants(root, "dataModelExt"))
      if (invalidate.has(ext.getAttribute("relId"))) ext.parentNode.remove();
    data.links = data.links.filter((link) => !invalidate.has(link.id));
    for (const { id, path } of cache)
      if (invalidate.has(id) && !files.some((f) => f.links.some((l) => l.path === path))) {
        const index = files.findIndex((f) => f.path === path);
        if (index >= 0) files.splice(index, 1);
      }
  }
  data.source = serialize(root);
}
