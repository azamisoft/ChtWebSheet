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
} from "./excel-xml.js";
import { ensureCellModel } from "../rendering/grid-and-canvas.js";
import { columnName, decodeCell, decodeRange } from "../ui/help-and-utilities.js";

export const addressOf = (cell) => columnName(cell.col) + cell.row;
export function anchoredCell(sheet, ref) {
  const p = decodeCell(ref);
  if (!p || p.row < 1 || p.col < 1 || p.row > 1048576 || p.col > 16384)
    throw Error("Invalid object coordinate");
  return ensureCellModel(sheet, p.row, p.col);
}

// Resolve all four indexes separately. A rich value can refer to the same
// image as another value, and the drawing layer uses unrelated relationship IDs.
export async function richPictures(zip, media) {
  const read = async (path) => xml(await zip.file(path).async("text"));
  const files = Object.keys(zip.files);
  const find = (name) => files.find((f) => f.toLowerCase() === "xl/richdata/" + name.toLowerCase() + ".xml");
  if (!find("richValueRel") || !zip.file("xl/metadata.xml")) return {};
  const meta = await read("xl/metadata.xml");
  const types = children(child(meta, "metadataTypes"));
  const future = children(
    children(meta, "futureMetadata").find((n) => n.getAttribute("name") === "XLRICHVALUE"),
    "bk",
  );
  const data = children(await read(find("rdrichvalue")), "rv");
  const structures = children(await read(find("rdrichvaluestructure")), "s");
  const path = find("richValueRel");
  const refs = children(await read(path), "rel");
  const links = new Map(
    children(await relationships(zip, path))
      .filter((r) => !r.hasAttribute("TargetMode"))
      .map((r) => [r.getAttribute("Id"), relativePart(path, r.getAttribute("Target"))]),
  );
  const result = {};
  children(child(meta, "valueMetadata"), "bk").forEach((bk, i) => {
    const rc = children(bk, "rc").find(
      (r) => types[+r.getAttribute("t") - 1]?.getAttribute("name") === "XLRICHVALUE",
    );
    if (!rc) return;
    const index = descendants(future[rc.getAttribute("v")], "rvb")[0]?.getAttribute("i");
    const rv = data[index],
      structure = structures[rv?.getAttribute("s")];
    if (structure?.getAttribute("t") !== "_localImage") return;
    const pos = children(structure, "k").findIndex(
      (k) => k.getAttribute("n") === "_rvRel:LocalImageIdentifier",
    );
    const ref = refs[children(rv, "v")[pos]?.textContent];
    const image = media.find((m) => m.path === links.get(relId(ref)));
    if (image) result[i + 1] = image.path;
  });
  return result;
}

export function featureStyles(styles, propertyBag) {
  const bags = propertyBag ? children(xml(propertyBag), "bag") : [];
  const xfIds = descendants(
    bags.find((b) => b.getAttribute("type") === "XFComplements"),
    "bagId",
  );
  const result = new Map();
  children(child(styles, "cellXfs"), "xf").forEach((xf, index) => {
    const feature = children(child(xf, "extLst"), "ext").find((e) => descendants(e, "xfComplement").length);
    if (!feature) return;
    const slot = descendants(feature, "xfComplement")[0].getAttribute("i");
    const control = child(bags[xfIds[slot]?.textContent], "bagId")?.textContent;
    const target = child(bags[control], "bagId")?.textContent;
    result.set(index, {
      source: serialize(feature),
      checkbox: bags[target]?.getAttribute("type") === "Checkbox",
    });
  });
  return result;
}

function points(model, sheet, formula) {
  const split = formula.lastIndexOf("!");
  const owner =
    split < 0
      ? sheet
      : model.sheets.find(
          (s) => s.name === formula.slice(0, split).replace(/^'|'$/g, "").replaceAll("''", "'"),
        );
  const r = decodeRange(formula.slice(split + 1));
  if (!r || !owner) return [];
  const result = [];
  if ((r.bottom - r.top + 1) * (r.right - r.left + 1) < 8192) {
    for (let y = r.top; y <= r.bottom; y++)
      for (let x = r.left; x <= r.right; x++) {
        const c = owner.cells[y + ":" + x];
        if (c) result.push(c);
      }
  } else
    for (const cell of Object.values(owner.cells)) {
      if (cell.row >= r.top && cell.row <= r.bottom && cell.col >= r.left && cell.col <= r.right)
        result.push(cell);
    }
  return result
    .sort((a, b) => a.row - b.row || a.col - b.col)
    .map((c) => Number(c.formula ? c.cached : c.raw))
    .filter(Number.isFinite);
}
export function sparklineForDisplay(model, sheet, line) {
  return line.excelSource ? { ...line, values: points(model, sheet, line.excelSource) } : line;
}
export function readCellObjects(sheet, root, source, ctx) {
  const { model, features, pictures } = ctx;
  // Preserve cell-scoped attributes on the editable cell. Structural moves
  // and undo then carry the binding rather than relying on the old address.
  if (features.size || source.includes(" vm=")) {
    for (const [tag] of source.matchAll(/<(?:[\w.-]+:)?c\s+[^>]*>/g)) {
      const attr = (name) => tag.match(new RegExp("\\s" + name + "=['\"]([^'\"]+)['\"]"))?.[1];
      const ref = attr("r"),
        vm = attr("vm"),
        feature = features.get(Number(attr("s")));
      if (!ref || (!vm && !feature)) continue;
      const cell = anchoredCell(sheet, ref);
      if (feature) {
        model.excelOriginal.hadFeatures = true;
        cell.excelFeature = feature.source;
        cell.excelCheckbox = feature.checkbox;
      }
      if (vm) {
        model.excelOriginal.hadValues = true;
        cell.excelValue = { vm, raw: cell.raw, picture: pictures[vm] };
        if (pictures[vm]) cell.display = "";
      }
    }
  }
  for (const group of descendants(child(root, "extLst"), "sparklineGroup")) {
    for (const line of descendants(group, "sparkline")) {
      const formula = child(line, "f")?.textContent,
        ref = child(line, "sqref")?.textContent;
      if (!formula || !ref) {
        ctx.loss.push(sheet.name + " / sparkline");
        continue;
      }
      const cell = anchoredCell(sheet, ref);
      const type = group.getAttribute("type");
      const template = group.cloneNode(true);
      child(template, "sparklines").replaceChildren();
      cell.sparkline = {
        type: type === "stacked" ? "winloss" : type || "line",
        values: points(model, sheet, formula),
        sourceRange: formula.slice(formula.lastIndexOf("!") + 1),
        excelGroup: serialize(template),
        excelSource: formula,
      };
    }
  }
}
export function writeSparkLines(sheet, root) {
  const groups = new Map();
  for (const cell of Object.values(sheet.cells || {})) {
    const line = cell.sparkline;
    if (!line?.sourceRange) continue;
    const key = line.excelGroup || line.type;
    if (!groups.has(key)) {
      const type = line.type === "column" ? "column" : /win/i.test(line.type) ? "stacked" : "line";
      const g = xml(
        line.excelGroup ||
          '<x14:sparklineGroup xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" type="' +
            type +
            '"><x14:sparklines/></x14:sparklineGroup>',
      );
      groups.set(key, g);
    }
    const group = groups.get(key);
    const spark = add(child(group, "sparklines"), "x14:sparkline");
    const name = "'" + sheet.name.replaceAll("'", "''") + "'!";
    const prefix = line.excelSource?.includes("!")
      ? line.excelSource.slice(0, line.excelSource.lastIndexOf("!") + 1)
      : name;
    for (const [tag, value] of [
      ["f", prefix + line.sourceRange],
      ["sqref", addressOf(cell)],
    ]) {
      const el = spark.ownerDocument.createElementNS(
        "http://schemas.microsoft.com/office/excel/2006/main",
        "xm:" + tag,
      );
      el.textContent = value;
      spark.appendChild(el);
    }
  }
  if (!groups.size) return;
  const ext = add(child(root, "extLst") || add(root, "extLst"), "ext", {
    uri: "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}",
  });
  const container = root.ownerDocument.createElementNS(
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "x14:sparklineGroups",
  );
  ext.appendChild(container);
  for (const group of groups.values()) container.appendChild(group);
}

// ExcelJS shares cell formats. Clone the final style before attaching a
// feature so the checkbox never leaks to other booleans using that style.
export function patchCellObjects(sheet, source, styles, report, formats) {
  const active = new Map();
  for (const cell of Object.values(sheet.cells || {})) {
    if (cell.excelFeature || (cell.excelValue && !cell.formula && cell.raw === cell.excelValue.raw))
      active.set(addressOf(cell), cell);
  }
  if (!active.size) return source;
  const list = child(styles, "cellXfs");
  const base = children(list, "xf");
  const result = source.replace(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g, (match) => {
    const ref = match.match(/\sr="([^"]+)"/)?.[1],
      cell = active.get(ref);
    if (!cell) return match;
    const node = xml(match);
    if (cell.excelFeature) {
      const id = Number(node.getAttribute("s") || 0);
      const key = id + "|" + cell.excelFeature;
      if (!formats.has(key)) {
        const clone = base[id].cloneNode(true);
        (child(clone, "extLst") || add(clone, "extLst")).appendChild(xml(cell.excelFeature));
        formats.set(key, list.children.length);
        list.appendChild(clone);
        list.setAttribute("count", list.children.length);
      }
      node.setAttribute("s", formats.get(key));
    }
    const value = cell.excelValue;
    if (value && !cell.formula && cell.raw === value.raw) {
      node.setAttribute("vm", value.vm);
      if (value.picture) {
        node.setAttribute("t", "e");
        node.replaceChildren();
        add(node, "v").textContent = "#VALUE!";
      }
    }
    active.delete(ref);
    return serialize(node);
  });
  for (const ref of active.keys()) report?.("loss", sheet.name + "!" + ref);
  return result;
}
