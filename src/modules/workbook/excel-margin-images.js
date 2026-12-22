import {
  add,
  child,
  children,
  contentType,
  descendants,
  relation,
  relationships,
  relativePart,
  relId,
  relsPath,
  serialize,
  xml,
} from "./excel-xml.js";

const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const vmlType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const raster = /^image\/(?:png|jpe?g|gif|bmp|webp)$/i;
const media = /^xl\/media\/[\w.-]+\.(?:png|jpe?g|gif|bmp|webp|tiff?|emf|wmf)$/i;

function resolve(rels, owner, id, type, allowed) {
  const link = children(rels).find((n) => n.getAttribute("Id") === id);
  if (
    !link ||
    link.getAttribute("Type") !== ns + "/" + type ||
    (link.hasAttribute("TargetMode") && link.getAttribute("TargetMode") !== "Internal")
  )
    throw Error("Missing internal " + type);
  const target = relativePart(owner, link.getAttribute("Target"));
  if (!allowed.test(target)) throw Error("Unexpected " + type + " path");
  return target;
}

function slots(vml) {
  return descendants(xml(vml), "shape").flatMap((shape) => {
    const data = child(shape, "imagedata");
    if (!data) return [];
    const id = data.getAttributeNS("urn:schemas-microsoft-com:office:office", "relid") || relId(data);
    const slot = shape.getAttribute("id");
    const size = (name) => {
      const style = shape.getAttribute("style") || "";
      const m = style.match(new RegExp("(?:^|;)\\s*" + name + ":\\s*([\\d.]+)(pt|px)", "i"));
      return m ? Number(m[1]) * (m[2] === "pt" ? 96 / 72 : 1) : 0;
    };
    return [{ id, slot, width: size("width"), height: size("height") }];
  });
}

async function readBundle(zip, path, root, mime) {
  const part = resolve(
    await relationships(zip, path),
    path,
    relId(child(root, "legacyDrawingHF")),
    "vmlDrawing",
    /^xl\/drawings\/[\w.-]+\.vml$/i,
  );
  const vml = await zip.file(part).async("text");
  const links = await relationships(zip, part);
  const images = [];
  for (const link of children(links)) {
    const id = link.getAttribute("Id");
    const file = resolve(links, part, id, "image", media);
    const type = mime(file);
    if (!/^image\/[\w.+-]+$/.test(type)) throw Error("Invalid image type");
    images.push({ id, file, type, bytes: await zip.file(file).async("base64") });
  }
  const shapes = slots(vml);
  if (!shapes.length || shapes.some((s) => !images.some((i) => i.id === s.id && i.bytes)))
    throw Error("Unbound margin image");
  return { vml, shapes, images, type: mime(part) };
}

export async function captureMargins(zip, sheet, path, root, mime) {
  if (!child(root, "legacyDrawingHF")) {
    const missing = children(child(root, "headerFooter")).some((n) =>
      /&G/.test(n.textContent.replace(/&&/g, "")),
    );
    if (missing) sheet.excelPrint.missingPictures = true;
    return;
  }
  try {
    sheet.excelPrint.pictures = await readBundle(zip, path, root, mime);
  } catch {
    sheet.excelPrint.missingPictures = true;
  }
}

function unused(zip, dir, suffix) {
  let i = 1;
  while (zip.file(dir + i + suffix)) i++;
  return dir + i + suffix;
}

// Allocate both part names and the worksheet relationship afresh. Comment
// VML and drawings for copied sheets can occupy the original locations.
export async function writeMargins(zip, sheet, path, root, types, report) {
  const bundle = sheet.excelPrint?.pictures;
  if (!bundle) return;
  try {
    const part = unused(zip, "xl/drawings/vmlDrawing", ".vml");
    const links = await relationships(zip, part);
    for (const image of bundle.images) {
      if (!media.test(image.file) || !/^image\/[\w.+-]+$/.test(image.type)) throw Error("Invalid image");
      const file = unused(zip, "xl/media/headerFooter", image.file.slice(image.file.lastIndexOf(".")));
      add(links, "Relationship", { Id: image.id, Type: ns + "/image", Target: "../" + file.slice(3) });
      zip.file(file, image.bytes, { base64: true });
      contentType(types, file, image.type);
    }
    zip.file(part, bundle.vml);
    zip.file(relsPath(part), serialize(links));
    contentType(types, part, vmlType);
    const rels = await relationships(zip, path);
    const id = relation(rels, "vmlDrawing", "../" + part.slice(3));
    zip.file(relsPath(path), serialize(rels));
    const before = children(root).find((n) =>
      /^(picture|oleObjects|controls|webPublishItems|tableParts|extLst)$/.test(n.localName),
    );
    add(root, "legacyDrawingHF", {}, before).setAttributeNS(ns, "r:id", id);
  } catch {
    report?.("loss", sheet.name + " / legacyDrawingHF");
  }
}

export function marginImage(sheet, variant, kind, align, availableHeight) {
  const bundle = sheet.excelPrint?.pictures;
  const name = (align[0] + kind[0]).toUpperCase() + (variant === "odd" ? "" : variant);
  const shape = bundle?.shapes.find((s) => s.slot?.toLowerCase() === name.toLowerCase());
  const img = shape && bundle.images.find((i) => i.id === shape.id);
  if (!img || !raster.test(img.type) || !/^[a-z0-9+/]+=*$/i.test(img.bytes)) return "";
  // The printable grid is opaque. Fit to the margin without changing
  // the VML dimensions used by Excel when the workbook is reopened.
  const max = Math.max(1, Math.floor(availableHeight));
  const scale = shape.height > max ? max / shape.height : 1;
  const width = Number(shape.width) > 0 ? "width:" + shape.width * scale + "px;" : "";
  const height = Number(shape.height) > 0 ? "height:" + shape.height * scale + "px;" : "";
  return (
    '<img alt="" data-print-picture="' +
    name +
    '" style="vertical-align:top;object-fit:contain;max-width:100%;max-height:' +
    max +
    "px;" +
    width +
    height +
    '" src="data:' +
    img.type +
    ";base64," +
    img.bytes +
    '">'
  );
}

export async function verifyMargins(zip, sheet, path, root, mime, loss) {
  const original = sheet.excelPrint?.pictures;
  if (sheet.excelPrint?.missingPictures) loss("legacyDrawingHF");
  if (!original) return;
  try {
    const output = await readBundle(zip, path, root, mime);
    if (output.vml !== original.vml || output.type !== vmlType) loss("legacyDrawingHF / VML");
    for (const image of original.images) {
      const result = output.images.find((i) => i.id === image.id);
      if (!result || result.type !== image.type || result.bytes !== image.bytes)
        loss("legacyDrawingHF / " + image.id);
    }
  } catch {
    loss("legacyDrawingHF / image relationship");
  }
}
