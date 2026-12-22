import { children, serialize, xml } from "./excel-xml.js";

// Rebuild live application statistics and sheet lists. Keep document-owned
// values, including empty/absent fields and the creation date, independently
// of the current filename, writer and modification timestamp.
const parts = {
  core: [
    "title",
    "subject",
    "creator",
    "keywords",
    "description",
    "category",
    "contentStatus",
    "contentType",
    "identifier",
    "language",
    "version",
    "revision",
    "created",
    "lastPrinted",
  ],
  app: ["Manager", "Company", "Template", "HyperlinkBase", "PresentationFormat"],
};
const path = (key) => "docProps/" + key + ".xml";
const fields = (root, key) => children(root).filter((n) => parts[key].includes(n.localName));

export async function captureDocumentProperties(zip, saved) {
  saved.properties = {};
  for (const key of Object.keys(parts)) {
    const file = zip.file(path(key));
    if (!file) continue;
    try {
      const root = xml(await file.async("text"));
      saved.properties[key] = fields(root, key).map(serialize);
    } catch {
      saved.loss.push(path(key));
    }
  }
}

export async function documentProperties(zip, model, report, verify = false) {
  for (const key of Object.keys(parts)) {
    const source = model.excelOriginal?.properties?.[key];
    if (!source) continue;
    try {
      const root = xml(await zip.file(path(key)).async("text"));
      const personal = model.workbookProperties?.filterPrivacy === true;
      const original = source
        .map(xml)
        .filter((n) => !personal || !["creator", "Company", "Manager"].includes(n.localName));
      const live = fields(root, key);
      if (verify) {
        for (const name of parts[key]) {
          const values = (list) =>
            list.filter((n) => n.localName === name).map((n) => [n.namespaceURI, n.textContent]);
          if (JSON.stringify(values(original)) !== JSON.stringify(values(live)))
            report("loss", path(key) + " / " + name);
        }
      } else {
        for (const node of live) node.remove();
        for (const node of original) {
          if (!parts[key].includes(node.localName) || children(node).length) throw Error("Invalid property");
          root.appendChild(node);
        }
        zip.file(path(key), serialize(root));
      }
    } catch {
      report?.("loss", path(key));
    }
  }
}
