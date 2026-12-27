import { escapeXml as escape } from "../workbook/excel-xml.js";
import { coordinateToPixels } from "../editing/selection-and-cell-text.js";
export function renderLegacyControls(sheet, visible) {
  const scale = sheet.displayScale || 1;
  const info =
    document.documentElement.lang === "en"
      ? "Read only · Macro and ActiveX execution unavailable"
      : document.documentElement.lang === "zh-CN"
        ? "只读 · 无法运行宏及 ActiveX"
        : "読み取り専用 · マクロと ActiveX は実行できません";
  return (sheet.excelLegacy?.previews || [])
    .map((c) => {
      const [c1, x1, r1, y1, c2, x2, r2, y2] = c.anchor;
      if (
        c.hidden ||
        r1 >= visible.bottom ||
        r2 < visible.top - 1 ||
        c1 >= visible.right ||
        c2 < visible.left - 1
      )
        return "";
      const x = coordinateToPixels(sheet, "col", c1) + x1 * scale,
        y = coordinateToPixels(sheet, "row", r1) + y1 * scale;
      const right = coordinateToPixels(sheet, "col", c2) + x2 * scale,
        bottom = coordinateToPixels(sheet, "row", r2) + y2 * scale;
      const rect = [Math.min(x, right), y, Math.abs(right - x), bottom - y];
      if (rect.some((v) => !Number.isFinite(v)) || rect[2] <= 0 || rect[3] <= 0) return "";
      const host = sheet.hostControls?.find((item) => item.shapeId === c.id);
      const label = host?.label || c.label;
      const detail = [label, host ? "ActiveX" : c.kind, ...c.binding, info].join(" · ");
      const mark =
        c.kind === "Checkbox"
          ? c.checked
            ? "☑ "
            : "☐ "
          : c.kind === "Radio"
            ? c.checked
              ? "◉ "
              : "○ "
            : "";
      return (
        '<span class="excel-form-control" role="button" aria-disabled="true" title="' +
        escape(detail) +
        '" aria-label="' +
        escape(detail) +
        '" style="left:' +
        rect[0] +
        "px;top:" +
        rect[1] +
        "px;width:" +
        rect[2] +
        "px;height:" +
        rect[3] +
        "px;font-size:" +
        12 * scale +
        'px">' +
        escape(mark + label) +
        "</span>"
      );
    })
    .join("");
}
