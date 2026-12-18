// Keep sparse defaults on the axis objects. They then follow inserted and
// deleted rows/columns and do not require expanding a styled column to 1M cells.
export function axisStyle(sheet, row, col) {
  return sheet?.rows?.[row - 1]?.excelStyle ?? sheet?.columns?.[col - 1]?.excelStyle;
}

export function protectionAt(sheet, row, col) {
  const cell = sheet?.cells?.[row + ":" + col];
  // An explicit cell style with default protection resets an axis unlock.
  if (cell && Object.hasOwn(cell, "protection")) return cell.protection;
  return axisStyle(sheet, row, col)?.native?.protection;
}

export function hiddenFormula(sheet, row, col) {
  if (!sheet?.protection?.enabled) return false;
  const cell = sheet.cells?.[row + ":" + col];
  return !!(cell?.formula || cell?.dataTableFormula) && protectionAt(sheet, row, col)?.hidden === true;
}

export function nativeDecoration(style, css) {
  const diagonal = style?.border?.diagonal,
    fill = style?.fill;
  if (
    !diagonal?.style &&
    fill?.type !== "gradient" &&
    !(fill?.pattern && !["none", "solid"].includes(fill.pattern))
  )
    return;
  return {
    ...(diagonal?.style ? { diagonal } : {}),
    ...(fill?.type === "gradient" || (fill?.pattern && !["none", "solid"].includes(fill.pattern))
      ? { fill, background: css?.backgroundColor ?? "" }
      : {}),
  };
}

export function inheritedCell(sheet, row, col) {
  const spec = axisStyle(sheet, row, col);
  if (!spec) return null;
  const { native, css, borders } = spec;
  const decoration = nativeDecoration(native, css);
  return {
    row,
    col,
    css,
    borders,
    numFmt: native.numFmt || "",
    protection: native.protection ? { ...native.protection } : null,
    hasFill: !!css?.backgroundColor,
    hasFontColor: spec.hasFontColor,
    ...(decoration ? { excelDecoration: decoration } : {}),
    excelNative: (sheet.rows?.[row - 1]?.excelStyle ? sheet.rows[row - 1] : sheet.columns?.[col - 1])?.excelNative,
  };
}

export function retainedFill(cell) {
  const native = cell?.excelDecoration;
  return native?.fill && native.background === (cell.css?.backgroundColor ?? "") ? native.fill : undefined;
}

export function retainedTooltip(cell) {
  const link = cell?.excelLink;
  return link && cell.hyperlink && String(cell.hyperlink) === link.target ? link.tooltip : undefined;
}
