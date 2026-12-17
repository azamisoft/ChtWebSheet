import {
  add,
  children,
  contentType,
  relationships,
  relsPath,
  relativePart,
  serialize,
  typesOf,
  uniqueRelId,
  xml,
} from "./excel-xml.js";

const book = "xl/workbook.xml";
const standard = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const isOffice = (type, role) => type === standard + role || type === strict + role;
const isWps = (type) => /^https?:\/\/www\.wps\.cn\/officeDocument\/\d+\/relationships\/woinfos$/.test(type);
const propsMime = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";
const customPath = /^customXml\/(?!.*\.\.)(?!.*_rels\/)(?:[\w.-]+\/)*[\w.-]+\.xml$/i;

// Resolve only internal OPC paths. In particular, never turn a URL or a
// path that escapes the package into a local part during an HTML reopen.
function internal(owner, node) {
  const target = node.getAttribute("Target");
  if ((node.getAttribute("TargetMode") || "Internal") !== "Internal" || !target || !/^[\w./-]+$/.test(target))
    throw Error("Invalid package target");
  const parts = target.startsWith("/") ? [] : owner.split("/").slice(0, -1);
  for (const part of target.replace(/^\//, "").split("/")) {
    if (!part) throw Error("Invalid package path");
    if (part === "..") {
      if (!parts.length) throw Error("Target leaves package");
      parts.pop();
    } else if (part !== ".") parts.push(part);
  }
  return parts.join("/");
}

function validRoot(path, type, mime) {
  if (isWps(type))
    return /^xl\/woinfos\d*\.xml$/i.test(path) && mime === "application/vnd.wps-officedocument.woinfos+xml";
  return (
    isOffice(type, "customXml") &&
    customPath.test(path) &&
    /^(application|text)\/(?:[\w.+-]+\+)?xml$/i.test(mime)
  );
}

// The property relationships belong to the item, not to the workbook.
// Keep their XML (including IDs) byte-for-byte, with the same targets.
function propertyPaths(path, rels) {
  if (!rels) return [];
  const root = xml(rels);
  if (
    root.localName !== "Relationships" ||
    root.namespaceURI !== "http://schemas.openxmlformats.org/package/2006/relationships"
  )
    throw Error("Invalid relationship part");
  const ids = new Set();
  return children(root).map((n) => {
    const target = internal(path, n),
      id = n.getAttribute("Id");
    if (
      !id ||
      ids.has(id) ||
      n.namespaceURI !== root.namespaceURI ||
      n.localName !== "Relationship" ||
      !isOffice(n.getAttribute("Type"), "customXmlProps") ||
      !customPath.test(target) ||
      target === path
    )
      throw Error("Invalid property link");
    ids.add(id);
    return target;
  });
}

export async function readPrivateXml(zip, model) {
  const saved = model.excelOriginal;
  const inventory = new Set(saved.inventory);
  // The query reader has already claimed DataMashup and removed CWS
  // expression recipes from the inventory. Never resurrect a deleted recipe.
  const queries = new Set(model.excelQueries?.map((q) => q.path));
  const links = children(await relationships(zip, book)).filter((link) => {
    const type = link.getAttribute("Type");
    return isOffice(type, "customXml") || isWps(type);
  });
  if (!links.length) return;
  const mime = typesOf(xml(await zip.file("[Content_Types].xml").async("text")));
  for (const link of links) {
    const type = link.getAttribute("Type");
    let path = link.getAttribute("Target");
    try {
      path = internal(book, link);
      if (queries.has(path)) continue;
      if (!validRoot(path, type, mime(path))) throw Error("Invalid XML part");
      if (!inventory.has(path) && zip.file(path)) continue;
      const bytes = await zip.file(path).async("base64");
      const rels = await zip.file(relsPath(path))?.async("base64");
      const properties = [];
      for (const prop of propertyPaths(path, rels && decodeRels(rels))) {
        if (!isOffice(type, "customXml") || mime(prop) !== propsMime || zip.file(relsPath(prop)))
          throw Error("Unsupported properties");
        properties.push({ path: prop, bytes: await zip.file(prop).async("base64") });
      }
      (saved.privateXml ??= []).push({
        path,
        type,
        id: link.getAttribute("Id"),
        mime: mime(path),
        bytes,
        rels,
        properties,
      });
    } catch {
      saved.loss.push(
        link.getAttribute("TargetMode") === "External" ? "customXml / external link" : path || "customXml",
      );
    }
  }
}

function decodeRels(bytes) {
  const data = Uint8Array.from(atob(bytes), (c) => c.charCodeAt(0));
  const encoding =
    data[0] === 0xfe || data[0] === 0 ? "utf-16be" : data[0] === 0xff || data[1] === 0 ? "utf-16le" : "utf-8";
  return new TextDecoder(encoding, { fatal: true }).decode(data);
}

function filesFor(entry) {
  const { path, type, mime, bytes, rels, properties } = entry;
  if (!validRoot(path, type, mime)) throw Error("Invalid XML part");
  const paths = propertyPaths(path, rels && decodeRels(rels));
  if (paths.length !== properties.length || (isWps(type) && paths.length))
    throw Error("Missing XML property");
  const files = [{ path, mime, bytes }];
  if (rels) files.push({ path: relsPath(path), bytes: rels });
  for (const [index, prop] of properties.entries()) {
    if (prop.path !== paths[index]) throw Error("Mismatched XML property");
    files.push({ ...prop, mime: propsMime });
  }
  return files;
}

// Multiple customXml relationships share a Type. Match the destination too,
// and leave all generated workbook IDs (sheets, tables, etc.) untouched.
function matches(root, { type, path }) {
  return children(root).filter(
    (n) =>
      n.getAttribute("Type") === type &&
      n.getAttribute("TargetMode") !== "External" &&
      relativePart(book, n.getAttribute("Target")) === path,
  );
}

export async function restorePrivateXml(zip, saved, types, report) {
  if (!saved.privateXml?.length) return;
  const links = await relationships(zip, book);
  const written = [];
  for (const entry of saved.privateXml) {
    try {
      const files = filesFor(entry);
      const existingTypes = typesOf(types);
      // Validate the whole group before adding anything, including when
      // the source model came from HTML rather than a workbook.
      for (const file of files) {
        if (typeof file.bytes !== "string" || !file.bytes || !atob(file.bytes).length)
          throw Error("Missing XML");
        const existing = zip.file(file.path);
        if (
          existing &&
          ((await existing.async("base64")) !== file.bytes ||
            (file.mime && existingTypes(file.path) !== file.mime))
        )
          throw Error("XML part collision");
      }
      for (const file of files) {
        zip.file(file.path, file.bytes, { base64: true });
        if (file.mime && existingTypes(file.path) !== file.mime) contentType(types, file.path, file.mime);
      }
      if (!matches(links, entry).length) {
        const keep =
          /^[A-Za-z_][\w.-]*$/.test(entry.id || "") &&
          !children(links).some((n) => n.getAttribute("Id") === entry.id);
        add(links, "Relationship", {
          Id: keep ? entry.id : uniqueRelId(links),
          Type: entry.type,
          Target: entry.path.startsWith("xl/") ? entry.path.slice(3) : "../" + entry.path,
        });
      }
      written.push({ entry, files });
    } catch {
      report?.("loss", entry.path);
    }
  }
  zip.file(relsPath(book), serialize(links));
  const output = await relationships(zip, book);
  const mime = typesOf(types);
  for (const { entry, files } of written) {
    if (matches(output, entry).length !== 1) report?.("loss", entry.path);
    for (const file of files) {
      if (
        (file.mime && mime(file.path) !== file.mime) ||
        (await zip.file(file.path)?.async("base64")) !== file.bytes
      )
        report?.("loss", file.path);
    }
  }
}
