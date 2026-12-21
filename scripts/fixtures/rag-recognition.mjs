// Synthetic structural fixtures; never copy customer documents into this file.
const border = { style: "solid", width: 1, color: "#000000" };
const box = { left: border, right: border, top: border, bottom: border };
const anchor = (x, y) => ({ col: 0, row: 0, nativeCol: 0, nativeRow: 0, nativeColOff: x * 9525, nativeRowOff: y * 9525 });
const shape = (id, x, y, w, h, text = "", extra = {}) => ({ id, name: id, tl: anchor(x, y), ext: { width: w, height: h }, shape: { type: "rect", text, fillColor: "#ffffff", outlineColor: "#000000", ...extra } });
const line = (id, x1, y1, x2, y2, arrow = false, extra = {}) => {
  const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.max(1, Math.abs(x2 - x1)), h = Math.max(1, Math.abs(y2 - y1));
  return shape(id, x, y, w, h, "", { type: "line", points: { x1: (x1 - x) / w, y1: (y1 - y) / h, x2: (x2 - x) / w, y2: (y2 - y) / h }, lineStartArrow: false, lineEndArrow: arrow, ...extra });
};
export function sequenceFixture({ headers = "cells", lifelines = "cells", labelCells = true, sharedBorders = false, compactStyles = false } = {}) {
  const sheet = { name: `${headers}-${lifelines}`, rowCount: 30, colCount: 15, defaultColumnWidth: 40, defaultRowHeight: 20, rows: [], columns: [], cells: {}, merges: [], images: [] };
  const cell = (row, col, raw, borders = {}) => sheet.cells[`${row}:${col}`] = { row, col, raw, borders };
  cell(1, 1, "Sequence example");
  const participants = [["client", "クライアント", 80, 2], ["server", "サーバー", 320, 8]];
  for (const [id, name, x, col] of participants) {
    if (headers === "shapes" || (headers === "mixed" && id === "server")) sheet.images.push(shape(id, x - 40, 20, 80, 40, name));
    else { cell(2, col, name, box); sheet.merges.push({ top: 2, bottom: 3, left: col, right: col + 1 }); }
    if (lifelines === "shapes" || (lifelines === "mixed" && id === "client")) sheet.images.push(line(`life-${id}`, x, 60, x, 300, false, { lineDash: "dash" }));
    else for (let row = 4; row <= 15; row++) {
      cell(row, col, "", { right: { ...border, style: "dash" } });
      if (sharedBorders) cell(row, col + 1, "", { left: { ...border, style: "dash" } });
    }
  }
  sheet.images.push(line("request", 80, 140, 320, 140, true));
  sheet.images.push(line("response", 320, 220, 80, 220, true, { lineDash: "dash" }));
  for (const [id, text, row] of [["request-label", "要求を送信", 6], ["response-label", "処理結果を返す", 10]]) {
    if (labelCells) { cell(row, 3, text); sheet.merges.push({ top: row, bottom: row, left: 3, right: 7 }); }
    else sheet.images.push(shape(id, 90, (row - 1) * 20, 200, 20, text, { type: "textBox", fillColor: "none", outlineColor: "none" }));
  }
  if (compactStyles) {
    sheet.styleTable = { 0: { borders: { right: { ...border, style: "dash" } } } };
    sheet.styleRanges = [2, 8].map((col) => ({ top: 4, bottom: 15, left: col, right: col, styleId: 0 }));
    for (const [key, c] of Object.entries(sheet.cells)) if (c.raw === "") delete sheet.cells[key];
  }
  return { version: 8, sourceName: "recognition.html", sheets: [sheet] };
}

export function borderlessFixture() {
  const sheet = { name: "Field definitions", rowCount: 20, colCount: 12, defaultColumnWidth: 64, defaultRowHeight: 20, rows: [], columns: [], merges: [], images: [], cells: {} };
  const data = [["字段名", "类型", "长度", "说明"], ["USER_ID", "varchar", 20, "用户标识"], ["NAME", "varchar", 80, "显示名称"], ["ENABLED", "boolean", 1, "是否启用"]];
  data.forEach((row, r) => row.forEach((raw, c) => { sheet.cells[`${r + 2}:${c + 2}`] = { row: r + 2, col: c + 2, raw }; }));
  return { version: 8, sourceName: "fields.html", sheets: [sheet] };
}
