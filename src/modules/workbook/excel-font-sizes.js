import { child, children, descendants, xml } from "./excel-xml.js";

// ExcelJS uses IntegerXform for sz. Record only sizes it cannot represent
// while the original XML is already available to the workbook reader.
const fontNamespace = "urn:cht-websheet:font-fallbacks:1";
const compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const families = (value, primary) => {
  if (!value?.includes(",") || !/^[\p{L}\p{M}\p{N} ._'",\-]+$/u.test(value)) return;
  if (
    value
      .split(",")[0]
      .trim()
      .replace(/^['"]|['"]$/g, "") === primary
  )
    return value;
};
// A native rFont has one family. Retain a browser's ordered fallback
// stack as ignorable markup, tied to the primary face Excel actually saved.
export function saveFallbacks(root, item, stacks) {
  children(item, "r").forEach((run, i) => {
    const prop = child(run, "rPr");
    const list = families(stacks[i], child(prop, "rFont")?.getAttribute("val"));
    if (!list) return;
    root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:cwsf", fontNamespace);
    root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:mc", compatibility);
    const prefixes = new Set(
      (root.getAttributeNS(compatibility, "Ignorable") || "").split(/\s+/).filter(Boolean),
    );
    prefixes.add("cwsf");
    root.setAttributeNS(compatibility, "mc:Ignorable", [...prefixes].join(" "));
    prop.setAttributeNS(fontNamespace, "cwsf:families", list);
  });
}

const fractional = /<(?:[\w.-]+:)?sz\b[^>]*\bval\s*=\s*["']\d*\.\d*[1-9]/;
const size = (font) => {
  const n = Number(child(font, "sz")?.getAttribute("val"));
  return Number.isFinite(n) && n > 0 && !Number.isInteger(n) ? n : undefined;
};
function runSizes(item) {
  const sizes = children(item, "r").map((run) => {
    const prop = child(run, "rPr"),
      pt = size(prop);
    const stack = families(
      prop?.getAttributeNS(fontNamespace, "families"),
      child(prop, "rFont")?.getAttribute("val"),
    );
    return pt || stack ? { pt, stack } : null;
  });
  return sizes.some(Boolean) ? sizes : undefined;
}

export function fractionalFonts(styles, shared) {
  const byStyle = new Map(),
    byString = new Map();
  if (fractional.test(styles)) {
    const root = xml(styles);
    const fonts = children(child(root, "fonts"), "font").map(size);
    children(child(root, "cellXfs"), "xf").forEach((xf, i) => {
      const n = fonts[Number(xf.getAttribute("fontId"))];
      if (n) byStyle.set(i, n);
    });
  }
  if (fractional.test(shared) || shared?.includes(fontNamespace)) {
    children(xml(shared), "si").forEach((si, i) => {
      const sizes = runSizes(si);
      if (sizes) byString.set(i, sizes);
    });
  }
  return (text, existing) => {
    if (!byStyle.size && !byString.size && !fractional.test(text)) return;
    const root = existing || xml(text);
    const records = [];
    for (const node of descendants(root, "c")) {
      const address = node.getAttribute("r"),
        type = node.getAttribute("t");
      const ref = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(address || "");
      if (!ref || +ref[2] > 1048576 || (ref[1].length === 3 && ref[1] > "XFD")) continue;
      const pt = byStyle.get(Number(node.getAttribute("s")));
      const runs =
        type === "s"
          ? byString.get(Number(child(node, "v")?.textContent))
          : type === "inlineStr"
            ? runSizes(child(node, "is"))
            : undefined;
      if (pt || runs) records.push({ address, pt, runs });
    }
    for (const tag of ["row", "col"]) {
      for (const node of descendants(root, tag)) {
        const n = node.getAttribute(tag === "row" ? "s" : "style");
        const pt = n && byStyle.get(Number(n));
        if (pt) records.push({ tag, index: Number(node.getAttribute(tag === "row" ? "r" : "min")), pt });
      }
    }
    return records;
  };
}

export function restoreFontSizes(workbook, entries) {
  for (const [name, records] of entries || []) {
    const sheet = workbook.getWorksheet(name);
    if (!sheet) continue;
    for (const { tag, index, address, pt, runs } of records) {
      const target =
        tag === "row"
          ? sheet.findRow(index)
          : tag === "col"
            ? sheet.columns?.[index - 1]
            : sheet.findCell(address);
      if (!target) continue;
      if (pt && target.font) target.font.size = pt;
      if (runs)
        target.value?.richText?.forEach((run, i) => {
          if (!run.font || !runs[i]) return;
          if (runs[i].pt) run.font.size = runs[i].pt;
          if (runs[i].stack) run.font.fallbacks = runs[i].stack;
        });
    }
  }
}
