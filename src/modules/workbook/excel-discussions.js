import {
  add,
  child,
  children,
  xml,
  serialize,
  relativePart,
  relationships,
  relsPath,
  contentType,
  uniqueRelId,
} from "./excel-xml.js";
import { addressOf, anchoredCell } from "./excel-cell-objects.js";
import { normalizeCommentReplies } from "../ui/annotations-and-cell-format.js";

const ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const types = "http://schemas.microsoft.com/office/2017/10/relationships/";
const book = "xl/workbook.xml";
const guid = () => {
  const b = crypto.getRandomValues(new Uint8Array(16));
  b[6] = 64 | (b[6] & 15);
  b[8] = 128 | (b[8] & 63);
  return (
    "{" +
    [...b]
      .map((v, i) => ([4, 6, 8, 10].includes(i) ? "-" : "") + v.toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase() +
    "}"
  );
};
const root = (tag) => xml("<" + tag + ' xmlns="' + ns + '"/>');
async function linked(zip, path, kind) {
  const rels = await relationships(zip, path);
  const rel = children(rels).find(
    (n) => n.getAttribute("Type") === types + kind && !n.hasAttribute("TargetMode"),
  );
  if (!rel) return null;
  const file = relativePart(path, rel.getAttribute("Target"));
  return xml(await zip.file(file).async("text"));
}
export async function readDiscussions(zip, model, owners) {
  const people = await linked(zip, book, "person");
  if (people) model.excelPeople = serialize(people);
  const names = new Map(
    children(people, "person").map((n) => [n.getAttribute("id"), n.getAttribute("displayName")]),
  );
  for (const { path, name } of owners) {
    const sheet = model.sheets.find((s) => s.name === name);
    const doc = await linked(zip, path, "threadedComment");
    if (!doc) continue;
    const groups = new Map();
    for (const node of children(doc, "threadedComment")) {
      const attr = (k) => node.getAttribute(k),
        ref = attr("ref");
      if (!groups.has(ref)) groups.set(ref, []);
      groups.get(ref).push({
        id: attr("id"),
        parentId: attr("parentId"),
        personId: attr("personId"),
        author: names.get(attr("personId")) || "Unknown",
        text: child(node, "text")?.textContent || "",
        createdAt: attr("dT") || "",
        done: /^(1|true)$/.test(attr("done")),
        original: serialize(node),
      });
    }
    for (const [ref, replies] of groups) {
      const cell = anchoredCell(sheet, ref);
      if (!cell) throw Error("Invalid comment location");
      replies.sort((a, b) => Number(!!a.parentId) - Number(!!b.parentId));
      cell.comment = { replies, resolved: replies[0].done };
      // Excel and CWS put a compatibility note at the same address.
      if (
        cell.note &&
        (cell.excelNote?.author?.startsWith("tc=") ||
          /^\[Threaded comment\]/i.test(cell.note) ||
          cell.note.startsWith(replies[0].author + " (") ||
          cell.note.startsWith(replies[0].author + ":\n"))
      ) {
        delete cell.note;
        delete cell.excelNote;
        delete cell.noteVisible;
      }
    }
  }
}
async function put(zip, manifest, owner, path, kind, mime, doc) {
  const rels = await relationships(zip, owner);
  add(rels, "Relationship", {
    Id: uniqueRelId(rels),
    Type: types + kind,
    Target: (owner === book ? "" : "../") + path.slice(3),
  });
  zip.file(relsPath(owner), serialize(rels));
  zip.file(path, serialize(doc));
  contentType(manifest, path, "application/vnd.ms-excel." + mime + "+xml");
}
export async function writeDiscussions(zip, model, manifest) {
  const authors = model.excelPeople ? xml(model.excelPeople) : root("personList");
  const people = new Map(children(authors, "person").map((n) => [n.getAttribute("id"), n]));
  const byName = new Map([...people].map(([k, n]) => [n.getAttribute("displayName"), k]));
  const used = new Set();
  for (const [i, s] of model.sheets.entries()) {
    const doc = root("ThreadedComments");
    for (const cell of Object.values(s.cells)) {
      if (!cell.comment) continue;
      const replies = normalizeCommentReplies(cell.comment),
        mapping = new Map();
      for (const reply of replies) {
        const id = reply.id && !used.has(reply.id) ? reply.id : guid();
        used.add(id);
        mapping.set(reply, id);
        if (reply.id) mapping.set(reply.id, id);
      }
      for (const [j, reply] of replies.entries()) {
        let personId = people.has(reply.personId) ? reply.personId : byName.get(reply.author);
        if (!personId) {
          personId = guid();
          byName.set(reply.author, personId);
          people.set(
            personId,
            add(authors, "person", {
              displayName: reply.author,
              id: personId,
              userId: reply.author,
              providerId: "None",
            }),
          );
        }
        const node = reply.original ? xml(reply.original) : root("threadedComment");
        const attrs = { ref: addressOf(cell), id: mapping.get(reply), personId };
        if (reply.createdAt) attrs.dT = reply.createdAt;
        if (j) attrs.parentId = mapping.get(reply.parentId) || mapping.get(replies[0]);
        else if (cell.comment.resolved || node.hasAttribute("done"))
          attrs.done = cell.comment.resolved ? "1" : "0";
        for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v));
        const text = child(node, "text") || add(node, "text", {}, node.firstChild);
        if (text.textContent !== reply.text) {
          text.textContent = reply.text;
          child(node, "mentions")?.remove();
        }
        doc.appendChild(node);
      }
    }
    if (doc.children.length)
      await put(
        zip,
        manifest,
        "xl/worksheets/sheet" + (i + 1) + ".xml",
        "xl/threadedComments/threadedComment" + (i + 1) + ".xml",
        "threadedComment",
        "threadedcomments",
        doc,
      );
  }
  if (used.size) await put(zip, manifest, book, "xl/persons/person.xml", "person", "person", authors);
}
