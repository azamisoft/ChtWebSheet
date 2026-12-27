import { marginImage } from "./excel-margin-images.js";
import { state } from "../../app-core.js";
import { normalizedHeaderFooterSettings } from "../drawing/shape-rendering.js";
import { escapeHtml } from "../ui/help-and-utilities.js";

export function excelMarginText(value, sheet, pageNumber, totalPages) {
  const today = new Date();
  return String(value || "").replace(
    /&(&|P[+-]\d+|K(?:[A-Fa-f0-9]{6}|\d\d[+-]\d\d\d)|[A-Z]|\d+|"[^"]*")/g,
    (raw, code) => {
      if (/^P[+-]/.test(code)) return String(pageNumber + Number(code.slice(1)));
      switch (code) {
        case "&":
          return "&";
        case "P":
          return String(pageNumber);
        case "N":
          return String(totalPages);
        case "A":
          return sheet.name;
        case "F":
          return state.model?.sourceName || "";
        case "D":
          return today.toLocaleDateString(document.documentElement.lang);
        case "T":
          return today.toLocaleTimeString(document.documentElement.lang);
        default:
          return /^(?:\d|"|K|[BIUSXYEOHGZ])/.test(code) ? "" : raw;
      }
    },
  );
}

export function printMargins(page, margins) {
  const { sheet, layout, pageNumber, totalPages } = page;
  const settings = normalizedHeaderFooterSettings(sheet.headerFooter, layout);
  const number = pageNumber;
  const variant =
    settings.differentFirst && number === (Number(layout.firstPageNumber) || 1)
      ? "first"
      : settings.differentOddEven && number % 2 === 0
        ? "even"
        : "odd";
  return ["Header", "Footer"]
    .map((kind) => {
      const section = settings[variant + kind];
      const edge = kind === "Header" ? "top" : "bottom";
      const dist = Math.max(0, Number(layout.margins?.[kind.toLowerCase()]) || 0) * 96;
      const offset = Math.min(dist, Math.max(0, margins[edge] - 16));
      const slots = ["left", "center", "right"].map((align) => {
        const text = marginMarkup(section?.[align], sheet, number, totalPages, () => marginImage(sheet, variant, kind, align, margins[edge] - offset));
        return '<span style="text-align:' + align + '">' + text + "</span>";
      });
      return (
        '<div class="workbook-print-margin" data-print-margin="' +
        kind +
        '" style="position:absolute;display:grid;grid-template-columns:repeat(3,minmax(0,1fr));white-space:pre-line;font-size:10pt;line-height:1.25;left:' +
        margins.left +
        "px;right:" +
        margins.right +
        "px;" +
        edge +
        ":" +
        offset +
        'px">' +
        slots.join("") +
        "</div>"
      );
    })
    .join("");
}

function marginMarkup(value, sheet, pageNumber, totalPages, picture) {
  const css = {};
  let underline = "", strike = false;
  function toggle(name, style) {
    if (css[name] === style) delete css[name];
    else css[name] = style;
  }
  let out = "";
  for (const token of String(value || "").match(
    /&(?:&|P[+-]\d+|K(?:[A-Fa-f0-9]{6}|\d\d[+-]\d\d\d)|[A-Z]|\d+|"[^"]*")|[^&]+|&/g,
  ) || []) {
    if (!token.startsWith("&") || token === "&") {
      out += span(token);
      continue;
    }
    const key = token.slice(1);
    if (/^\d+$/.test(key)) css["font-size"] = Math.min(409, Math.max(1, Number(key))) + "pt";
    else if (/^K[\da-f]{6}$/i.test(key)) css.color = "#" + key.slice(1);
    else if (key.startsWith('"')) {
      const [family, style] = key.slice(1, -1).split(",");
      if (/^[\p{L}\p{N} _.-]+$/u.test(family) && family !== "-") css["font-family"] = family;
      css["font-weight"] = /bold/i.test(style) ? "700" : "400";
      css["font-style"] = /italic/i.test(style) ? "italic" : "normal";
    } else if (key === "B") toggle("font-weight", "700");
    else if (key === "I") toggle("font-style", "italic");
    else if (key === "X" || key === "Y") toggle("vertical-align", key === "X" ? "super" : "sub");
    else if (key === "U" || key === "E") underline = underline === key ? "" : key;
    else if (key === "S") strike = !strike;
    else if (key === "G") out += picture();
    else out += span(excelMarginText(token, sheet, pageNumber, totalPages));
  }
  return out;
  function span(s) {
    const decorations = [underline && "underline", strike && "line-through", underline === "E" && "double"];
    const style = Object.entries({
      ...css,
      ...(underline || strike ? { "text-decoration": decorations.filter(Boolean).join(" ") } : {}),
    })
      .map(([k, v]) => k + ":" + v)
      .join(";");
    return style ? '<span style="' + escapeHtml(style) + '">' + escapeHtml(s) + "</span>" : escapeHtml(s);
  }
}
