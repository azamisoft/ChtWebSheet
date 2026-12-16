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
  const number = (Number(layout.firstPageNumber) || 1) + pageNumber - 1;
  const variant =
    settings.differentFirst && pageNumber === 1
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
        const text = excelMarginText(section?.[align], sheet, number, totalPages);
        return '<span style="text-align:' + align + '">' + escapeHtml(text) + "</span>";
      });
      return (
        '<div class="workbook-print-margin" data-print-margin="' +
        kind +
        '" style="position:absolute;display:grid;grid-template-columns:repeat(3,1fr);white-space:pre-line;font-size:10pt;line-height:1.25;left:' +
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
