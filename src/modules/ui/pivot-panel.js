import { state } from "../../app-core.js";
import { setActiveSheet } from "../workbook/formulas-and-sheet-tabs.js";
import { activeSheet } from "../workbook/saving-and-export.js";
import { readPivotSource, updateReport } from "../workbook/pivot-update.js";
import {
  zones,
  summaries,
  initialLayout,
  itemKey,
  moveField,
  validLayout,
} from "../workbook/pivot-layout.js";

const messages = {
  title: ["ピボットテーブル", "PivotTable", "数据透视表"],
  rows: ["行", "Rows", "行"],
  columns: ["列", "Columns", "列"],
  values: ["値", "Values", "值"],
  slicers: ["スライサー", "Slicers", "切片器"],
  blank: ["(空白)", "(blank)", "(空白)"],
  fields: ["フィールド", "Fields", "字段"],
  refresh: ["更新", "Refresh", "刷新"],
  hint: [
    "ドラッグ、または項目と追加先を選択",
    "Drag a field or select it and choose a zone",
    "拖动字段，或点选字段再选择目标区域",
  ],
  clear: ["解除", "Clear", "清除"],
  remove: ["削除", "Remove", "移除"],
  empty: ["該当なし", "No matches", "无匹配数据"],
  link: [
    "同じデータ範囲のレポートに連動",
    "Filters apply to reports with the same source range",
    "筛选联动同一数据范围的报表",
  ],
  invalid: [
    "元データと値の設定を確認してください。",
    "Check the source and include a value field.",
    "请检查源数据并保留至少一个值字段。",
  ],
  occupied: ["展開先にデータがあります。", "The destination is occupied.", "展开区域已有数据，无法更新。"],
  locked: ["シートは保護されています。", "A report is protected.", "关联的报表已受保护。"],
  changed: [
    "手動変更があるため更新できません。",
    "A report has manual edits. Restore them before refreshing.",
    "报表存在手工改动，请先还原再刷新。",
  ],
  close: ["折りたたむ", "Collapse", "收起"],
  SUM: ["合計", "Sum", "求和"],
  COUNT: ["数値の個数", "Count numbers", "数值计数"],
  COUNTA: ["データの個数", "Count", "计数"],
  AVERAGE: ["平均", "Average", "平均值"],
  MIN: ["最小", "Minimum", "最小值"],
  MAX: ["最大", "Maximum", "最大值"],
  PRODUCT: ["積", "Product", "乘积"],
  MEDIAN: ["中央値", "Median", "中位数"],
};
function label(key) {
  const lang = document.documentElement.lang;
  return messages[key]?.[lang.startsWith("zh") ? 2 : lang.startsWith("en") ? 1 : 0] ?? key;
}
function element(parent, tag, text, cls) {
  const el = document.createElement(tag);
  if (cls) el.className = cls;
  if (text != null) el.textContent = text;
  parent.append(el);
  return el;
}
function button(parent, text, action, cls) {
  const b = element(parent, "button", text, cls);
  b.type = "button";
  b.onclick = action;
  return b;
}

let panel,
  current,
  version,
  collapsed = false,
  chooser = false;
function mount() {
  const host = document.getElementById("sheetHost");
  panel = document.createElement("aside");
  panel.id = "pivotPanel";
  panel.dataset.cwsNoTranslate = "";
  host.after(panel);
  for (const ev of ["click", "pointerdown", "mousedown", "keydown", "keyup", "dragstart", "dragover", "drop"])
    panel.addEventListener(ev, (e) => e.stopPropagation());
  const position = () => {
    const rect = host.getBoundingClientRect();
    panel.style.top = rect.top + "px";
    panel.style.maxHeight = rect.height + "px";
    panel.style.right =
      Math.max(
        0,
        innerWidth - rect.right - (host.classList.contains("has-pivot-panel") ? panel.offsetWidth : 0),
      ) + "px";
  };
  new ResizeObserver(position).observe(host);
  new MutationObserver(() => {
    if (current) renderPivotPanel(true);
  }).observe(document.documentElement, { attributeFilter: ["lang"] });
  position();
}
function target() {
  const tables = activeSheet()?.tables;
  if (!tables?.length) return;
  const first = tables.find((t) => t.pivotSource);
  if (!first || !state.selected || tables.length === 1) return first;
  const { row, col } = state.selected;
  return (
    tables.find(
      ({ pivotSource, range: r }) =>
        pivotSource && row >= r.top && row <= r.bottom && col >= r.left && col <= r.right,
    ) || first
  );
}
export function openPivotSlicer() {
  if (!target() && state.selected) {
    const { row, col } = state.selected;
    const source = activeSheet();
    const index = state.model.sheets.findIndex((sheet) =>
      sheet.tables?.some((t) => {
        const r = t.pivotSource?.range;
        return (
          r &&
          t.pivotSource.sheet === source.name &&
          row >= r.top &&
          row <= r.bottom &&
          col >= r.left &&
          col <= r.right
        );
      }),
    );
    if (index >= 0) setActiveSheet(index);
  }
  if (!target()) return false;
  collapsed = false;
  chooser = true;
  renderPivotPanel(true);
  return true;
}
export function renderPivotPanel(force = false) {
  const table = target();
  if (!force && current === table && table?.pivotLayout === version) return;
  if (table !== current && !force) {
    collapsed = false;
    chooser = false;
  }
  current = table;
  version = table?.pivotLayout;
  const host = document.getElementById("sheetHost");
  if (!table) {
    if (panel) panel.hidden = true;
    host?.classList.remove("has-pivot-panel");
    return;
  }
  if (!panel) mount();
  host.classList.toggle("has-pivot-panel", !collapsed);
  panel.hidden = false;
  panel.classList.toggle("collapsed", collapsed);
  const top = force || !table.pivotLayout ? 0 : panel.scrollTop;
  panel.replaceChildren();
  if (collapsed) {
    button(panel, label("fields"), () => {
      collapsed = false;
      renderPivotPanel(true);
    });
    return;
  }
  const head = element(panel, "header");
  element(head, "strong", label("title"));
  const refresh = button(head, label("refresh"), () => commit(layout, true));
  refresh.dataset.pivotRefresh = "";
  const close = button(head, "×", () => {
    collapsed = true;
    renderPivotPanel(true);
  });
  close.title = label("close");
  const alert = element(panel, "div", null, "pivot-alert");
  alert.setAttribute("role", "alert");
  const layout = table.pivotLayout || initialLayout(table.pivotSource);
  const data = readPivotSource(table.pivotSource);
  if (!data || !validLayout(layout, data.headers.length)) {
    refresh.disabled = true;
    alert.textContent = label("invalid");
    return;
  }
  const { headers, records } = data;
  function commit(next, linked) {
    if (current !== table || table.pivotLayout !== version) return;
    if (!validLayout(next, headers.length)) {
      alert.textContent = label("invalid");
      return;
    }
    try {
      chooser = false;
      updateReport(table, next, linked, label);
      renderPivotPanel();
    } catch (error) {
      renderPivotPanel(true);
      panel.querySelector(".pivot-alert").textContent = error.message;
      panel.scrollTop = 0;
    }
  }
  let picked, drag;
  const pick = (spec) => {
    picked = spec;
    panel.querySelectorAll(".picked").forEach((el) => el.classList.remove("picked"));
    picked?.el.classList.add("picked");
  };
  const place = (spec, zone, at) => {
    if (!spec) return;
    const { from, index, field } = spec;
    const numeric = records.some((row) => typeof row[field] === "number");
    commit(
      moveField(layout, from, index, zone, at, field, numeric),
      zone === "slicers" || from === "slicers",
    );
  };
  function chip(parent, field, from, index) {
    const name = headers[field];
    const el = button(
      parent,
      name,
      () => {
        if (chooser && !from) return place(spec, "slicers", layout.slicers.length);
        pick(picked === spec ? null : spec);
      },
      "pivot-chip",
    );
    const spec = { field, from, index, el };
    el.title = name;
    el.dataset.field = field;
    el.draggable = true;
    el.ondragstart = (e) => {
      drag = spec;
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("application/x-cws-pivot-field", String(field));
      pick(spec);
    };
    el.ondragend = () => {
      drag = null;
      pick(null);
      panel.querySelectorAll(".drag-over").forEach((n) => n.classList.remove("drag-over"));
    };
  }
  element(panel, "p", chooser ? label("slicers") + " · " + label("fields") : label("hint"), "pivot-hint");
  const list = element(panel, "div", null, "pivot-fields");
  headers.forEach((_, i) => chip(list, i));
  for (const zone of zones) {
    const box = element(panel, "section");
    box.dataset.pivotZone = zone;
    const add = button(box, label(zone), () => place(picked, zone, layout[zone].length), "pivot-add");
    add.dataset.zoneAdd = zone;
    box.ondragover = (e) => {
      if (drag) {
        e.preventDefault();
        box.classList.add("drag-over");
      }
    };
    box.ondragleave = (e) => {
      if (!box.contains(e.relatedTarget)) box.classList.remove("drag-over");
    };
    box.ondrop = (e) => {
      if (!drag) return;
      e.preventDefault();
      box.classList.remove("drag-over");
      const row = e.target.closest("[data-slot]");
      const at = row
        ? Number(row.dataset.slot) +
          (e.clientY > row.getBoundingClientRect().top + row.offsetHeight / 2 ? 1 : 0)
        : layout[zone].length;
      place(drag, zone, at);
      drag = null;
    };
    layout[zone].forEach((v, index) => {
      const field = zone === "values" ? v.field : v;
      const row = element(box, "div", null, "pivot-row");
      row.dataset.slot = index;
      chip(row, field, zone, index);
      if (zone === "values") {
        const select = element(row, "select");
        select.setAttribute("aria-label", headers[field]);
        for (const op of summaries) select.add(new Option(label(op), op, false, v.op === op));
        select.onchange = () => {
          const next = structuredClone(layout);
          next.values[index].op = select.value;
          commit(next, false);
        };
      }
      const filter = (next) => commit(next, true);
      if (zone === "slicers") {
        button(
          row,
          label("clear"),
          () => {
            const next = structuredClone(layout);
            delete next.selections[field];
            filter(next);
          },
          "pivot-clear",
        );
      }
      button(row, "×", () => place({ from: zone, index, field }, null, 0), "pivot-remove").title =
        label("remove");
      if (zone !== "slicers") return;
      const options = element(box, "div", null, "pivot-options");
      options.dataset.slicer = field;
      const items = new Map(records.map((r) => [itemKey(r[field]), r[field]]));
      const active = new Set(layout.selections[field] || []);
      for (const [key, value] of items) {
        const b = button(options, String(value ?? label("blank")), () => {
          const next = structuredClone(layout);
          if (active.has(key)) active.delete(key);
          else active.add(key);
          if (active.size && active.size < items.size) next.selections[field] = [...active];
          else delete next.selections[field];
          filter(next);
        });
        b.setAttribute("aria-pressed", String(active.has(key)));
      }
    });
  }
  element(panel, "p", label("link"), "pivot-hint");
  panel.scrollTop = chooser ? 0 : top;
}
