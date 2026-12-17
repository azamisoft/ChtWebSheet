import {
  add,
  child,
  children,
  contentType,
  descendants,
  relativePart,
  relationships,
  relsPath,
  serialize,
  uniqueRelId,
  xml,
} from "./excel-xml.js";

// Keep the whole part graph for compound objects. IDs are local to a
// relationship owner. Never follow network links or overwrite another part.
const allowed = (path) =>
  /^xl\/(?:media|diagrams|charts|drawings|embeddings|theme)\/[^/\\:]+$/i.test(path) && !path.includes("..");
const external = (link) => link.type.endsWith("/hyperlink") && /^(https?:|mailto:|#)/i.test(link.path);
export async function drawingAssets(zip, file, parts, attrs) {
  const types = xml(await zip.file("[Content_Types].xml").async("text"));
  const files = new Map();
  async function link(owner, rel) {
    if (!rel) throw Error("Unresolved drawing relationship");
    const id = rel.getAttribute("Id"),
      type = rel.getAttribute("Type"),
      target = rel.getAttribute("Target");
    if (rel.getAttribute("TargetMode") === "External") {
      const entry = { id, type, path: target, external: true };
      if (!external(entry)) throw Error("Unsupported external relationship");
      return entry;
    }
    const path = relativePart(owner, target);
    if (!allowed(path) || !zip.file(path)) throw Error("Unsupported drawing part");
    if (!files.has(path)) {
      const mime = (
        children(types, "Override").find((n) => n.getAttribute("PartName") === "/" + path) ||
        children(types, "Default").find(
          (n) => n.getAttribute("Extension")?.toLowerCase() === path.split(".").pop().toLowerCase(),
        )
      )?.getAttribute("ContentType");
      if (!mime) throw Error("Unknown drawing content type");
      const binary = !path.endsWith(".xml");
      const part = {
        path,
        mime,
        binary,
        source: await zip.file(path).async(binary ? "base64" : "text"),
        links: [],
      };
      files.set(path, part);
      if (zip.file(relsPath(path)))
        for (const el of children(await relationships(zip, path))) part.links.push(await link(path, el));
    }
    return { id, type, path };
  }
  const links = [];
  for (const id of new Set(attrs.map((a) => a.value)))
    links.push(
      await link(
        file,
        children(parts).find((n) => n.getAttribute("Id") === id),
      ),
    );
  return { links, files: [...files.values()] };
}

function textNodes(doc) {
  return descendants(doc, "pt")
    .filter((n) => !n.hasAttribute("type") || ["node", "asst"].includes(n.getAttribute("type")))
    .map((n) => descendants(child(n, "t"), "t"))
    .filter((list) => list.length);
}
export function diagramText(assets) {
  const data = assets?.files.find((f) => /^xl\/diagrams\/data\d*\.xml$/i.test(f.path));
  return (
    data &&
    textNodes(xml(data.source))
      .map((list) => list.map((n) => n.textContent).join(""))
      .join("\n")
  );
}
function editDiagram(files, text) {
  const replacements = new Map();
  for (const part of files.filter((p) => /^xl\/diagrams\/data\d*\.xml$/i.test(p.path))) {
    const root = xml(part.source),
      nodes = textNodes(root),
      lines = text.split(/\r?\n/);
    if (lines.length !== nodes.length) throw Error("SmartArt node count changed");
    nodes.forEach((list, i) => {
      const prior = list.map((n) => n.textContent).join("");
      if (lines[i] === prior) return;
      replacements.set(prior, lines[i]);
      list.forEach((n, j) => (n.textContent = j ? "" : lines[i]));
    });
    part.source = serialize(root);
  }
  for (const part of files.filter((p) => /^xl\/diagrams\/drawing\d*\.xml$/i.test(p.path))) {
    const root = xml(part.source);
    for (const n of descendants(root, "t"))
      if (!n.children.length && replacements.has(n.textContent))
        n.textContent = replacements.get(n.textContent);
    part.source = serialize(root);
  }
}
function relative(owner, path) {
  const here = owner.split("/").slice(0, -1),
    there = path.split("/");
  while (here.length && here[0] === there[0]) {
    here.shift();
    there.shift();
  }
  return "../".repeat(here.length) + there.join("/");
}
export async function writeAssets(zip, types, owner, rels, attrs, assets, edited, refresh) {
  const files = assets.files.map((f) => ({ ...f }));
  if (edited != null) editDiagram(files, edited);
  const paths = new Map(),
    used = new Set();
  for (const { path } of files) {
    if (!allowed(path)) throw Error("Invalid drawing part");
    let dest = path,
      i = 1;
    while (zip.file(dest) || used.has(dest)) dest = path.replace(/(\.[^.]+)$/, "_cws" + i++ + "$1");
    paths.set(path, dest);
    used.add(dest);
  }
  function bind(doc, from, link, id) {
    if (link.external ? !external(link) : !paths.has(link.path)) throw Error("Missing drawing part");
    add(doc, "Relationship", {
      Id: id,
      Type: link.type,
      Target: link.external ? link.path : relative(from, paths.get(link.path)),
      ...(link.external ? { TargetMode: "External" } : {}),
    });
  }
  for (const part of files) {
    const path = paths.get(part.path);
    const source = /\.(?:drawingml\.chart|chartex)\+xml$/i.test(part.mime)
      ? refresh(part.source, part.path)
      : part.source;
    zip.file(path, source, { base64: part.binary });
    contentType(types, path, part.mime);
    if (part.links.length) {
      const doc = await relationships(zip, path);
      for (const link of part.links) bind(doc, path, link, link.id);
      zip.file(relsPath(path), serialize(doc));
    }
  }
  const ids = new Map();
  for (const link of assets.links) {
    const id = uniqueRelId(rels);
    bind(rels, owner, link, id);
    ids.set(link.id, id);
  }
  for (const attr of attrs) {
    if (!ids.has(attr.value)) throw Error("Missing drawing ID");
    attr.value = ids.get(attr.value);
  }
}
