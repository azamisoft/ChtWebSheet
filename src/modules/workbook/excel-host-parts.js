// Native dependencies are data only. Keep their internal package graph, never
// evaluate scripts, load add-ins or resolve a remote relationship.
import {
  xml,
  serialize,
  children,
  child,
  descendants,
  relativePart,
  relsPath,
  relationships,
  relId,
  contentType,
  uniqueRelId,
  add,
  typesOf,
} from "./excel-xml.js";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const book = "xl/workbook.xml";
const asset =
  /^xl\/(?:webextensions\/[\w.-]+\.xml|activeX\/[\w.-]+\.(?:bin|xml)|python\/[\w.-]+\.(?:bin|xml)|customData\/[\w.-]+\.(?:bin|xml)|model\/[\w.-]+\.(?:xml|data))$/i;
const supported = (name) => asset.test(name) && !name.includes("..");
const isRel = (type) =>
  /\/(?:webextension(?:taskpanes)?|python(?:Data|Code)?|customData(?:Props)?|control|activeXControlBinary|model)$/i.test(
    type,
  );
async function capture(zip, start, typeOf) {
  const parts = new Map();
  async function visit(key) {
    if (parts.has(key)) return;
    if (!supported(key) || !typeOf(key)) throw Error("unsupported dependency");
    const part = { key, mime: typeOf(key), bytes: await zip.file(key).async("base64") };
    parts.set(key, part);
    if (!zip.file(relsPath(key))) return;
    const rels = await relationships(zip, key);
    for (const link of children(rels)) {
      if (link.hasAttribute("TargetMode") || !isRel(link.getAttribute("Type")))
        throw Error("external dependency");
      await visit(relativePart(key, link.getAttribute("Target")));
    }
    part.rels = serialize(rels);
  }
  await visit(start);
  return [...parts.values()];
}

export async function captureHostParts(zip, model, owners) {
  const typeOf = typesOf(xml(await zip.file("[Content_Types].xml").async("text")));
  const saved = model.excelOriginal;
  for (const entry of [{ path: "" }, { path: book }, ...owners]) {
    const { path, root, name } = entry;
    const sheet = root && model.sheets.find((s) => s.name === name);
    const links = path ? await relationships(zip, path) : xml(await zip.file("_rels/.rels").async("text"));
    for (const link of children(links)) {
      const type = link.getAttribute("Type"),
        id = link.getAttribute("Id");
      if (!isRel(type) || link.hasAttribute("TargetMode")) continue;
      const key = relativePart(path, link.getAttribute("Target"));
      if (!supported(key) || saved.parts.some((p) => p.path === key)) continue;
      try {
        const graph = await capture(zip, key, typeOf);
        const record = { type, key, graph };
        if (sheet) {
          const c = descendants(root, "control").find((c) => relId(c) === id);
          if (!c || !/\/control$/i.test(type)) throw Error("missing control");
          record.control = serialize(c);
          record.label = c.getAttribute("name") || "ActiveX";
          record.shapeId = c.getAttribute("shapeId");
          (sheet.hostControls ??= []).push(record);
        } else {
          if (/\/control$/i.test(type)) throw Error("owner");
          (saved.dependencies ??= []).push({ ...record, owner: path });
        }
      } catch {
        saved.loss.push(key);
      }
    }
  }
}
async function restoreGraph(zip, types, record) {
  const parts = new Map(record.graph.map((p) => [p.key, p]));
  if (!isRel(record.type) || !parts.has(record.key)) throw Error("Invalid dependency");
  for (const part of parts.values()) {
    if (!supported(part.key) || !part.mime) throw Error("Invalid host part");
    const existing = zip.file(part.key);
    if (existing && (await existing.async("base64")) !== part.bytes) throw Error("Part conflict");
    if (part.rels) {
      const doc = xml(part.rels);
      if (
        children(doc).some(
          (l) =>
            l.hasAttribute("TargetMode") ||
            !isRel(l.getAttribute("Type")) ||
            !parts.has(relativePart(part.key, l.getAttribute("Target"))),
        )
      )
        throw Error("Unbound dependency");
      zip.file(relsPath(part.key), part.rels);
    }
    zip.file(part.key, part.bytes, { base64: true });
    contentType(types, part.key, part.mime);
  }
}
function hostTasks(model) {
  const tasks = (model.excelOriginal?.dependencies || []).map((record) => ({ record, owner: record.owner }));
  model.sheets.forEach((sheet, i) => {
    for (const record of sheet.hostControls || [])
      tasks.push({ record, owner: "xl/worksheets/sheet" + (i + 1) + ".xml", sheet });
  });
  return tasks;
}
export async function writeHostParts(zip, model, types, report) {
  for (const { record, owner, sheet } of hostTasks(model)) {
    try {
      if (!sheet && owner !== book && owner !== "") throw Error("owner");
      const path = owner ? relsPath(owner) : "_rels/.rels";
      const links = owner ? await relationships(zip, owner) : xml(await zip.file(path).async("text"));
      const id = uniqueRelId(links);
      if (sheet) {
        const originalXml = await zip.file(owner).async("text");
        const data = originalXml.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
        const root = xml(data ? originalXml.replace(data, "<sheetData/>") : originalXml);
        const original = xml(record.control);
        if (original.localName !== "control" || !/^xl\/activeX\//i.test(record.key)) throw Error("control");
        const controls =
          child(root, "controls") ||
          add(
            root,
            "controls",
            {},
            children(root).find((n) => ["webPublishItems", "tableParts", "extLst"].includes(n.localName)),
          );
        original.setAttributeNS(office, "r:id", id);
        controls.appendChild(original);
        await restoreGraph(zip, types, record);
        zip.file(owner, data ? serialize(root).replace(/<sheetData\s*\/>/, () => data) : serialize(root));
      } else await restoreGraph(zip, types, record);
      add(links, "Relationship", { Id: id, Type: record.type, Target: "/" + record.key });
      zip.file(path, serialize(links));
    } catch {
      report?.("loss", record.key);
    }
  }
}

export function readControls(shapes) {
  return shapes.flatMap((shape) => {
    const data = child(shape, "ClientData"),
      kind = data?.getAttribute("ObjectType");
    if (!kind || kind === "Note") return [];
    const anchor = child(data, "Anchor")?.textContent.split(",").map(Number);
    if (anchor?.length !== 8 || anchor.some((n) => !Number.isFinite(n) || n < 0)) return [];
    const binding = children(data)
      .filter((n) => ["FmlaMacro", "FmlaLink", "FmlaRange", "FmlaGroup"].includes(n.localName))
      .map((n) => n.textContent.trim())
      .filter(Boolean);
    return [
      {
        id: shape.getAttribute("id")?.replace(/^_x0000_s/, ""),
        kind,
        anchor,
        binding,
        label: child(shape, "textbox")?.textContent.trim() || kind,
        checked: child(data, "Checked")?.textContent === "1",
        hidden: /visibility\s*:\s*hidden/i.test(shape.getAttribute("style") || ""),
      },
    ];
  });
}

// Check the finished package, after the other sheet writers have merged their
// relationship lists. Keeping an unreferenced .bin alone is insufficient.
export async function verifyHostParts(zip, model, report) {
  const tasks = hostTasks(model);
  if (!tasks.length) return;
  const mime = typesOf(xml(await zip.file("[Content_Types].xml").async("text")));
  for (const { owner, record, sheet } of tasks) {
    try {
      const links = owner
        ? await relationships(zip, owner)
        : xml(await zip.file("_rels/.rels").async("text"));
      let id;
      if (sheet) {
        const body = xml(
          (await zip.file(owner).async("text")).replace(
            /<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/,
            "<sheetData/>",
          ),
        );
        const controls = descendants(body, "control").filter(
          (n) => n.getAttribute("shapeId") === record.shapeId,
        );
        if (controls.length !== 1 || !(id = relId(controls[0]))) throw Error("binding");
      }
      const valid = children(links).some(
        (n) =>
          (!id || id === n.getAttribute("Id")) &&
          !n.hasAttribute("TargetMode") &&
          n.getAttribute("Type") === record.type &&
          relativePart(owner, n.getAttribute("Target")) === record.key,
      );
      if (!valid) throw Error("link");
      for (const part of record.graph) {
        if (mime(part.key) !== part.mime || (await zip.file(part.key)?.async("base64")) !== part.bytes)
          throw Error("payload");
        if (part.rels && (await zip.file(relsPath(part.key))?.async("text")) !== part.rels)
          throw Error("relationship");
      }
    } catch {
      report?.("loss", record.key);
    }
  }
}
