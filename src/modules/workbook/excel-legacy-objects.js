import {
  add,
  child,
  children,
  descendants,
  serialize,
  xml,
  relativePart,
  relationships,
  relId,
  relation,
  relsPath,
  contentType,
} from "./excel-xml.js";
import { addressOf, anchoredCell } from "./excel-cell-objects.js";
import { columnName } from "../ui/help-and-utilities.js";

const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const noteAddress = (shape) => {
  const data = child(shape, "ClientData");
  if (data?.getAttribute("ObjectType") !== "Note") return "";
  return (
    columnName(1 + Number(child(data, "Column")?.textContent)) + (1 + Number(child(data, "Row")?.textContent))
  );
};
const resolve = (path, link) => relativePart(path, link.getAttribute("Target"));
export async function readLegacy(zip, sheet, path, root, ctx) {
  const rels = children(await relationships(zip, path));
  const find = (id) => rels.find((n) => n.getAttribute("Id") === id && !n.hasAttribute("TargetMode"));
  const link = rels.find((r) => r.getAttribute("Type") === ns + "/comments");
  if (link) {
    const comments = xml(await zip.file(resolve(path, link)).async("text"));
    const authors = children(child(comments, "authors"), "author");
    for (const c of children(child(comments, "commentList"), "comment")) {
      const cell = anchoredCell(sheet, c.getAttribute("ref"));
      const text = descendants(child(c, "text"), "t")
        .map((n) => n.textContent)
        .join("");
      if (!text) {
        ctx.loss.push(sheet.name + "!" + c.getAttribute("ref") + " / note");
        continue;
      }
      cell.note = text;
      cell.excelNote = {
        author: authors[c.getAttribute("authorId")]?.textContent || "",
        source: serialize(c),
        text,
      };
    }
  }
  const legacy = child(root, "legacyDrawing");
  if (!legacy) return;
  const target = find(relId(legacy));
  if (!target) throw Error("Missing VML relationship");
  const file = resolve(path, target);
  const raw = await zip.file(file).async("text");
  const vml = xml(raw);
  const controls = children(vml, "shape").filter((n) => !noteAddress(n));
  const metadata = { raw, controls: controls.length, bindings: [] };
  for (const shape of children(vml, "shape")) {
    const ref = noteAddress(shape);
    if (!ref) continue;
    const cell = anchoredCell(sheet, ref);
    cell.noteVisible = !!child(child(shape, "ClientData"), "Visible");
    if (cell.excelNote) cell.excelNote.visible = cell.noteVisible;
  }
  for (const n of descendants(child(root, "controls"), "control")) {
    const item = find(relId(n));
    if (item && item.getAttribute("Type")?.endsWith("/ctrlProp")) {
      const key = resolve(path, item);
      if (!/^xl\/ctrlProps\/[\w.-]+\.xml$/i.test(key)) throw Error("Unexpected control part");
      metadata.bindings.push({
        id: relId(n),
        key,
        type: item.getAttribute("Type"),
        source: await zip.file(key).async("text"),
      });
    } else ctx.loss.push(sheet.name + " / control");
  }
  if (metadata.bindings.length) metadata.controlsXml = serialize(child(root, "controls"));
  if (zip.file(relsPath(file))) ctx.loss.push(sheet.name + " / " + relsPath(file));
  sheet.excelLegacy = metadata;
}
function unused(zip, dir, stem, ext) {
  let n = 1;
  while (zip.file(dir + stem + n + ext)) n++;
  return dir + stem + n + ext;
}
async function restoreNotes(zip, sheet, path, links, notes, report) {
  if (!notes.length) return;
  let rel = children(links).find((r) => r.getAttribute("Type") === ns + "/comments");
  if (!rel) {
    report?.("loss", sheet.name + " / notes");
    return;
  }
  const file = resolve(path, rel);
  const root = xml(await zip.file(file).async("text"));
  const authors = child(root, "authors"),
    list = child(root, "commentList");
  const existing = new Map(children(list, "comment").map((n) => [n.getAttribute("ref"), n]));
  for (const cell of notes) {
    const orig = cell.excelNote;
    const ref = addressOf(cell);
    const previous = existing.get(ref);
    if (!previous) {
      report?.("loss", sheet.name + "!" + ref + " / note");
      continue;
    }
    if (!orig || orig.text !== cell.note || cell.comment) continue;
    let id = children(authors).findIndex((n) => n.textContent === orig.author);
    if (id < 0) {
      id = children(authors).length;
      add(authors, "author").textContent = orig.author;
    }
    const restored = xml(orig.source);
    restored.setAttribute("ref", ref);
    restored.setAttribute("authorId", id);
    previous.replaceWith(restored);
  }
  zip.file(file, serialize(root));
}
export async function writeLegacy(zip, sheet, path, root, types, report) {
  const meta = sheet.excelLegacy;
  const notes = Object.values(sheet.cells).filter((c) => c.note || c.comment);
  if (!meta && !notes.some((c) => c.excelNote)) return;
  const links = await relationships(zip, path);
  await restoreNotes(zip, sheet, path, links, notes, report);
  if (!meta || (!meta.controls && !notes.length)) return;
  let tag = child(root, "legacyDrawing");
  let target = children(links).find((n) => n.getAttribute("Id") === relId(tag));
  if (!target) {
    const file = unused(zip, "xl/drawings/", "vmlDrawing", ".vml");
    const id = relation(links, "vmlDrawing", "../drawings/" + file.split("/").pop());
    target = children(links).find((n) => n.getAttribute("Id") === id);
    tag =
      tag ||
      add(
        root,
        "legacyDrawing",
        {},
        children(root).find((n) =>
          /^(legacyDrawingHF|picture|oleObjects|controls|tableParts|extLst)$/.test(n.localName),
        ),
      );
    tag.setAttributeNS(ns, "r:id", id);
  }
  const file = resolve(path, target);
  const result = xml(meta.raw);
  const sourceNotes = new Map(
    notes.filter((c) => c.excelNote && c.excelNote.visible === !!c.noteVisible).map((c) => [addressOf(c), c]),
  );
  const ids = new Set();
  for (const shape of children(result, "shape")) {
    const ref = noteAddress(shape);
    if (ref && !sourceNotes.has(ref)) {
      shape.remove();
      continue;
    }
    ids.add(shape.getAttribute("id"));
  }
  // A single VML layer contains both Excel notes and form buttons. Keep the
  // original shapes and append only newly created or relocated notes.
  const generated = zip.file(file);
  if (generated) {
    const other = xml(await generated.async("text"));
    for (const type of children(other, "shapetype")) {
      if (!children(result, "shapetype").some((t) => t.getAttribute("id") === type.getAttribute("id")))
        result.appendChild(type);
    }
    for (const shape of children(other, "shape")) {
      const ref = noteAddress(shape);
      if (!ref || sourceNotes.has(ref)) continue;
      let n = 1025;
      while (ids.has(shape.getAttribute("id"))) shape.setAttribute("id", "_x0000_s" + n++);
      ids.add(shape.getAttribute("id"));
      result.appendChild(shape);
    }
  }
  if (notes.some((c) => !children(result, "shape").some((shape) => noteAddress(shape) === addressOf(c))))
    report?.("loss", sheet.name + " / VML notes");
  zip.file(file, serialize(result));
  contentType(types, file, "application/vnd.openxmlformats-officedocument.vmlDrawing");
  if (meta.controlsXml) {
    const controls = xml(meta.controlsXml);
    const map = new Map();
    for (const item of meta.bindings) {
      const key = unused(zip, "xl/ctrlProps/", "ctrlProp", ".xml");
      zip.file(key, item.source);
      contentType(types, key, "application/vnd.ms-excel.controlproperties+xml");
      const id = relation(links, "ctrlProp", "../" + key.slice(3));
      children(links).at(-1).setAttribute("Type", item.type);
      map.set(item.id, id);
    }
    for (const c of descendants(controls, "control")) {
      const id = map.get(relId(c));
      if (id) c.setAttributeNS(ns, "r:id", id);
      else c.remove();
    }
    root.insertBefore(
      controls,
      children(root).find((n) => /^(webPublishItems|tableParts|extLst)$/.test(n.localName)) || null,
    );
  }
  zip.file(relsPath(path), serialize(links));
}
