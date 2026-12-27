// A note's VML shape is owned by the cell, not the address it occupied
// on import. A delete can move a different note into exactly that address.
import {
  child,
  children,
  descendants,
  xml,
  serialize,
  relationships,
  relativePart,
  relId,
} from "./excel-xml.js";
import { addressOf } from "./excel-cell-objects.js";
import { columnName } from "../ui/help-and-utilities.js";

const client = (shape) => child(shape, "ClientData");
export function noteAddress(shape) {
  const data = client(shape);
  if (data?.getAttribute("ObjectType") !== "Note") return "";
  return (
    columnName(1 + Number(child(data, "Column")?.textContent)) + (1 + Number(child(data, "Row")?.textContent))
  );
}

function position(sheet, row, col) {
  const sum = (items, end, key, fallback) => {
    let px = 0;
    for (let i = 0; i < Math.min(items.length, end); i++)
      if (!items[i]?.hidden) px += items[i]?.[key] ?? fallback;
    return px / (sheet.displayScale || 1);
  };
  return {
    left: sum(sheet.columns, col - 1, "width", sheet.defaultColumnWidth),
    top: sum(sheet.rows, row - 1, "height", sheet.defaultRowHeight),
  };
}

export function bindNote(sheet, cell, shape) {
  const visible = child(client(shape), "Visible");
  cell.noteVisible = visible
    ? !/^(false|0)$/i.test(visible.textContent.trim())
    : /(?:^|;)\s*visibility:\s*visible/i.test(shape.getAttribute("style"));
  if (cell.excelNote)
    Object.assign(cell.excelNote, {
      visible: cell.noteVisible,
      shape: serialize(shape),
      origin: position(sheet, cell.row, cell.col),
    });
}

function placeNote(sheet, cell, shape) {
  const data = client(shape);
  const row = child(data, "Row"),
    col = child(data, "Column");
  const dr = cell.row - 1 - Number(row.textContent),
    dc = cell.col - 1 - Number(col.textContent);
  if (dr || dc) {
    const anchor = child(data, "Anchor");
    if (anchor) {
      const n = anchor.textContent.split(",").map(Number);
      if (n.length !== 8 || n.some((v) => !Number.isFinite(v))) throw Error("Invalid VML note anchor");
      for (const [index, delta] of [
        [0, dc],
        [2, dr],
      ]) {
        const d = Math.max(-n[index], Math.min(delta, (index ? 1048575 : 16383) - n[index + 4]));
        n[index] += d;
        n[index + 4] += d;
      }
      anchor.textContent = n.join(", ");
    }
    const origin =
      cell.excelNote.origin || position(sheet, Number(row.textContent) + 1, Number(col.textContent) + 1);
    const dest = position(sheet, cell.row, cell.col);
    const style = shape.getAttribute("style") || "";
    shape.setAttribute(
      "style",
      style.replace(/(margin-(left|top):\s*)(-?[\d.]+)(pt|px)/gi, (_, prefix, key, value, unit) => {
        const delta = dest[key.toLowerCase()] - origin[key.toLowerCase()];
        return (
          prefix +
          Math.max(0, +(Number(value) + delta * (unit.toLowerCase() === "pt" ? 0.75 : 1)).toFixed(3)) +
          unit
        );
      }),
    );
    row.textContent = cell.row - 1;
    col.textContent = cell.col - 1;
  }
  if (!!cell.noteVisible !== !!cell.excelNote.visible) {
    child(data, "Visible")?.remove();
    if (cell.noteVisible) {
      const tag = (data.prefix ? data.prefix + ":" : "") + "Visible";
      data.appendChild(data.ownerDocument.createElementNS(data.namespaceURI, tag));
    }
    const style = (shape.getAttribute("style") || "").replace(/(^|;)\s*visibility:[^;]*/gi, "");
    shape.setAttribute("style", style + ";visibility:" + (cell.noteVisible ? "visible" : "hidden"));
  }
}

export function restoreNoteShapes(sheet, root, notes, report) {
  const originals = new Map(),
    ids = new Set(),
    placed = new Set();
  for (const shape of children(root, "shape")) {
    const ref = noteAddress(shape);
    if (ref) {
      originals.set(ref, shape);
      shape.remove();
    } else ids.add(shape.getAttribute("id"));
  }
  let next = 1025;
  for (const cell of notes) {
    const saved = cell.excelNote;
    if (!saved || cell.comment) continue;
    try {
      // Older standalone files retain the original ref in the comment XML.
      const template = saved.shape ? xml(saved.shape) : originals.get(xml(saved.source).getAttribute("ref"));
      if (!template) continue;
      const shape = template.cloneNode(true);
      placeNote(sheet, cell, shape);
      while (!shape.getAttribute("id") || ids.has(shape.getAttribute("id")))
        shape.setAttribute("id", "_x0000_s" + next++);
      ids.add(shape.getAttribute("id"));
      root.appendChild(shape);
      placed.add(addressOf(cell));
    } catch {
      report?.("loss", sheet.name + "!" + addressOf(cell) + " / VML note");
    }
  }
  return { ids, placed };
}

export async function verifyNoteShapes(zip, sheet, path, root, loss) {
  const notes = Object.values(sheet.cells).filter((c) => c?.note && c.excelNote?.shape && !c.comment);
  if (!notes.length) return;
  const links = children(await relationships(zip, path));
  const id = relId(child(root, "legacyDrawing"));
  const read = async (rel) =>
    xml(await zip.file(relativePart(path, rel.getAttribute("Target"))).async("text"));
  try {
    const vml = await read(
      links.find((n) => n.getAttribute("Id") === id && n.getAttribute("Type").endsWith("/vmlDrawing")),
    );
    const comments = await read(links.find((n) => n.getAttribute("Type").endsWith("/comments")));
    const authors = children(child(comments, "authors"), "author");
    const byRef = new Map(
      children(child(comments, "commentList"), "comment").map((n) => [n.getAttribute("ref"), n]),
    );
    const shapes = new Map(),
      ids = new Set();
    for (const shape of children(vml, "shape")) {
      const ref = noteAddress(shape);
      if (!ref) continue;
      const id = shape.getAttribute("id");
      if (shapes.has(ref) || (id && ids.has(id))) loss(ref + " / duplicate VML note");
      if (id) ids.add(id);
      shapes.set(ref, shape);
    }
    for (const cell of notes) {
      const ref = addressOf(cell),
        c = byRef.get(ref),
        s = shapes.get(ref);
      const expected = xml(cell.excelNote.shape);
      placeNote(sheet, cell, expected);
      const geometry = (n) => [
        child(client(n), "Anchor")?.textContent,
        child(client(n), "Visible")?.textContent,
        n.getAttribute("style"),
        n.getAttribute("fillcolor"),
      ];
      if (
        !c ||
        !s ||
        authors[c.getAttribute("authorId")]?.textContent !== cell.excelNote.author ||
        descendants(child(c, "text"), "t")
          .map((t) => t.textContent)
          .join("") !== cell.note ||
        JSON.stringify(geometry(s)) !== JSON.stringify(geometry(expected))
      )
        loss(ref + " / VML note");
    }
  } catch {
    loss("VML notes");
  }
}
