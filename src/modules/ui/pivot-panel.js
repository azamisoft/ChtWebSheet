import { externalRows } from "../workbook/excel-pivot-layout.js";
import { renderOptions, optionsText, rememberOptions } from "./pivot-options.js";
import { editSlicer } from "./pivot-slicer.js";
import { styleTableSlicer } from "../workbook/pivot-update.js";
import { insertChartFromSelection } from "../drawing/charts-and-insertion.js";
import { isDateFormat } from "./help-and-utilities.js";
import { selectCellByKeyboard } from "../editing/selection-and-cell-text.js";
import { state } from "../../app-core.js";
import { setActiveSheet } from "../workbook/formulas-and-sheet-tabs.js";
import { activeSheet } from "../workbook/saving-and-export.js";
import { autoFilterCellValue, normalizeAutoFilterCriterion } from "../data/filter-and-text-tools.js";
import { tableAutoFilterRange } from "../workbook/tables-and-validation.js";
import { readPivotSource, updateReport, copyToSource, updateTableSlicer } from "../workbook/pivot-update.js";
import {
  reportMatrix,
  pivotLabels,
  sourceKey,
  zones,
  summaries,
  initialLayout,
  itemKey,
  moveField,
  validLayout,
} from "../workbook/pivot-layout.js";

const messages = {
  offline: [
    "外部キャッシュの分析（オフライン）",
    "External cache analysis (offline)",
    "外部缓存分析（离线）",
  ],
  noCache: [
    "利用可能な明細がありません。外部接続は更新されていません。",
    "No usable detail records. The connection was not refreshed.",
    "没有可用的明细记录，未刷新外部连接。",
  ],
  localOnly: [
    "保存済みの明細のみ。元のレポートには反映されません。",
    "Saved rows only. The original report is unchanged.",
    "仅分析已保存的明细，不修改原报表。",
  ],
  all: ["すべて", "All", "全部"],
  title: ["ピボットテーブル", "PivotTable", "数据透视表"],
  rows: ["行", "Rows", "行"],
  columns: ["列", "Columns", "列"],
  values: ["値", "Values", "值"],
  slicers: ["スライサー", "Slicers", "切片器"],
  ...pivotLabels,
  ...optionsText,
  fields: ["フィールド", "Fields", "字段"],
  refresh: ["更新", "Refresh", "刷新"],
  hint: [
    "ドラッグ、または項目と追加先を選択",
    "Drag a field or select it and choose a zone",
    "拖动字段，或点选字段再选择目标区域",
  ],
  bottom: ["下端に総計", "Grand total below", "底部总计"],
  right: ["右端に総計", "Grand total on right", "右侧总计"],
  subtotals: ["小計", "Subtotals", "分类汇总"],
  copy: ["元のシートにコピー", "Copy to source sheet", "复制到源工作表"],
  connections: ["レポート接続", "Report connections", "报表连接"],
  clear: ["解除", "Clear", "清除"],
  remove: ["削除", "Remove", "移除"],
  link: [
    "スライサーごとにレポート接続を設定",
    "Choose connected reports for each slicer",
    "可为每个切片器选择联动的报表",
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
  bindChartFields(host);
  panel = document.createElement("aside");
  panel.id = "pivotPanel";
  panel.dataset.cwsNoTranslate = "";
  host.after(panel);
  for (const ev of ["click", "pointerdown", "mousedown", "keydown", "keyup", "dragstart", "dragover", "drop"])
    panel.addEventListener(ev, (e) => e.stopPropagation());
  const position = () => {
    const rect = host.getBoundingClientRect();
    panel.querySelectorAll(".pivot-floating").forEach((c) => c.reposition?.());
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
  const { tables = [], externalPivotViews = [] } = activeSheet() || {};
  const selectedCache = selectedTable(externalPivotViews);
  if (selectedCache) return selectedCache;
  if (!tables.length) return externalPivotViews[0];
  const first =
    tables.find((t) => t.pivotSource) || tables.find((t) => t.tableSlicers?.length) || externalPivotViews[0];
  const selected = selectedTable(tables);
  if (selected && (selected.tableSlicers?.length || (chooser && !selected.pivotSource))) return selected;
  if (!first || !state.selected || tables.length === 1) return first;
  const { row, col } = state.selected;
  return (
    tables.find(
      ({ pivotSource, range: r }) =>
        pivotSource && row >= r.top && row <= r.bottom && col >= r.left && col <= r.right,
    ) || first
  );
}
function selectedTable(tables) {
  if (!state.selected) return;
  const { row, col } = state.selected;
  return tables?.find(
    ({ range: r }) => r && row >= r.top && row <= r.bottom && col >= r.left && col <= r.right,
  );
}

function renderTableSlicers(table, alert) {
  const sheet = activeSheet();
  const r = tableAutoFilterRange(table);
  const change = (field, selection) => {
    try {
      updateTableSlicer(table, field, selection, label);
      renderPivotPanel(true);
    } catch (error) {
      alert.textContent = error.message;
    }
  };
  const fields = element(panel, "div", null, "pivot-fields");
  const header = (i) =>
    autoFilterCellValue(sheet, r.top, r.left + i) || table.columns?.[i]?.name || String(i + 1);
  for (let i = 0; i <= r.right - r.left; i++) {
    const b = button(fields, header(i), () => change(i), "pivot-chip");
    b.dataset.tableField = i;
    b.disabled = table.tableSlicers?.some((s) => s.field === i) || table.showHeaderRow === false;
  }
  for (const { field, style } of table.tableSlicers || []) {
    const col = r.left + field;
    if (col > r.right) continue;
    const box = element(panel, "section");
    const row = element(box, "div", null, "pivot-row");
    element(row, "strong", header(field));
    button(row, label("clear"), () => change(field, []), "pivot-clear");
    const values = new Set();
    for (let i = r.top + 1; i <= r.bottom; i++) values.add(autoFilterCellValue(sheet, i, col));
    const filter = normalizeAutoFilterCriterion(table.autoFilterState?.criteria?.[col]);
    const active = new Set(filter.kind === "values" ? filter.values : []);
    const options = element(box, "div", null, "pivot-options");
    options.dataset.tableSlicer = field;
    for (const value of values) {
      const b = button(options, value || label("blank"), () => {
        const next = new Set(active);
        if (next.has(value)) next.delete(value);
        else next.add(value);
        change(field, next.size === values.size ? [] : [...next]);
      });
      b.setAttribute("aria-pressed", String(active.has(value)));
    }
    editSlicer({
      panel,
      head: row,
      options,
      field,
      title: header(field),
      style,
      element,
      button,
      label,
      save: (value) => {
        try {
          styleTableSlicer(table, field, value, label);
          renderPivotPanel(true);
        } catch (err) {
          alert.textContent = err.message;
        }
      },
    });
  }
}
export function openPivotTimeline() {
  if (!openPivotSlicer(true)) return false;
  const timeline = panel.querySelector('[data-pivot-tools="timeline"]');
  if (!timeline) return false;
  timeline.open = true;
  timeline.scrollIntoView({ block: "nearest" });
  return true;
}
export function openPivotSlicer(timeline = false) {
  const selected = selectedTable(activeSheet()?.tables);
  if (!timeline && selected && !selected.pivotSource) {
    collapsed = false;
    chooser = true;
    renderPivotPanel(true);
    return true;
  }
  if ((!target() || (timeline && !target()?.pivotSource)) && state.selected) {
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
  if (!target() || (timeline && !target().pivotSource)) return false;
  collapsed = false;
  chooser = !timeline;
  renderPivotPanel(true);
  return true;
}
export function renderPivotPanel(force = false) {
  const table = target();
  const revision = table?.pivotSource ? table.pivotLayout : table?.autoFilterState;
  if (!force && current === table && revision === version) return;
  if (table !== current && !force) {
    collapsed = false;
    chooser = false;
  }
  current = table;
  version = revision;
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
  element(head, "strong", label(table.pivotSource ? "title" : "slicers"));
  const refresh = button(head, label("refresh"), () => commit(layout, true));
  refresh.dataset.pivotRefresh = "";
  const close = button(head, "×", () => {
    collapsed = true;
    renderPivotPanel(true);
  });
  close.title = label("close");
  const alert = element(panel, "div", null, "pivot-alert");
  alert.setAttribute("role", "alert");
  if (table.externalCache) {
    head.querySelector("strong").textContent = label("offline");
    refresh.remove();
    renderCache(table, alert);
    return;
  }
  if (!table.pivotSource) {
    refresh.onclick = () => renderPivotPanel(true);
    renderTableSlicers(table, alert);
    return;
  }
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
      rememberOptions(panel, table);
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
      zone === "slicers" || from === "slicers" ? { field } : false,
    );
  };
  function chip(parent, field, from, index) {
    const name = (from === "values" && layout.values[index].caption) || headers[field];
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
      const filter = (next) => commit(next, { field });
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
      const related = state.model.sheets.flatMap((sheet) =>
        (sheet.tables || [])
          .filter((t) => t.pivotSource && sourceKey(t.pivotSource) === sourceKey(table.pivotSource))
          .map((t) => ({ sheet, t })),
      );
      if (related.length > 1) {
        const details = element(box, "details");
        details.dataset.connections = field;
        element(details, "summary", label("connections"));
        for (const { sheet, t } of related) {
          const el = element(details, "label", null, "pivot-row");
          const input = element(el, "input");
          input.type = "checkbox";
          input.checked = (t.pivotLayout || initialLayout(t.pivotSource)).slicers.includes(field);
          input.disabled = t === table;
          input.onchange = () =>
            commit(structuredClone(layout), { field, report: t, enabled: input.checked });
          element(el, "span", sheet.name + " · " + (t.displayName || t.name));
        }
      }
      const options = element(box, "div", null, "pivot-options");
      options.dataset.slicer = field;
      const items = new Map(records.map((r) => [itemKey(r[field]), r[field]]));
      const active = new Set((layout.selections[field] || []).filter((key) => items.has(key)));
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
      editSlicer({
        panel,
        head: row,
        options,
        field,
        title: headers[field],
        style: layout.slicerStyles?.[field],
        element,
        button,
        label,
        save: (style) => {
          const next = structuredClone(layout);
          if (style) (next.slicerStyles ??= {})[field] = style;
          else delete next.slicerStyles?.[field];
          commit(next, false);
        },
      });
    });
  }
  renderOptions({
    related: state.model.sheets.flatMap((sheet) =>
      (sheet.tables || [])
        .filter((t) => t.pivotSource && sourceKey(t.pivotSource) === sourceKey(table.pivotSource))
        .map((t) => ({
          sheet,
          t,
          layout: t === table ? layout : t.pivotLayout || initialLayout(t.pivotSource),
        })),
    ),
    panel,
    table,
    layout,
    headers,
    records,
    element,
    button,
    commit,
    label,
    alert,
    picked: () => picked,
    drag: () => drag,
    dateField: (i) =>
      isDateFormat(data.source.cells[data.range.top + 1 + ":" + (data.range.left + i)]?.numFmt || "") ||
      records.some((r) => typeof r[i] === "string" && /^\d{4}[-/年]/.test(r[i])),
    chart: () => insertChartFromSelection("column", { pivot: true, report: table, title: label("chart") }),
  });
  const settings = element(panel, "section");
  for (const key of ["bottom", "right", "subtotals"]) {
    const el = element(settings, "label", null, "pivot-row");
    const input = element(el, "input");
    input.type = "checkbox";
    input.dataset.pivotTotal = key;
    input.checked = !!layout.totals?.[key];
    input.onchange = () => commit({ ...layout, totals: { ...layout.totals, [key]: input.checked } }, false);
    element(el, "span", label(key));
  }
  const row = element(settings, "div", null, "pivot-row");
  const address = element(row, "input");
  address.dataset.pivotAddress = "";
  address.setAttribute("aria-label", label("copy"));
  address.placeholder = "G1";
  address.size = 6;
  button(
    row,
    label("copy"),
    () => {
      try {
        const { index, row, col } = copyToSource(table, address.value, label);
        setActiveSheet(index);
        if (state.activeSheetIndex === index) selectCellByKeyboard(row, col);
      } catch (error) {
        alert.textContent = error.message;
        panel.scrollTop = 0;
      }
    },
    "pivot-add",
  ).dataset.pivotCopy = "";
  element(panel, "p", label("link"), "pivot-hint");
  panel.scrollTop = chooser ? 0 : top;
}

// Chart controls address a report by identity, including when several
// reports share a sheet. Use the same validation and undo path as the panel.
export function chartFields(sheet, image, style) {
  const chart = image.chart;
  if (!chart?.pivotId || chart.pivotButtons?.dropZonesVisible === false) return "";
  const table = sheet.tables?.find((t) => t.pivotSource && t.id === chart.pivotId);
  if (!table) return "";
  const layout = table.pivotLayout || initialLayout(table.pivotSource);
  const data = readPivotSource(table.pivotSource);
  if (!data) return "";
  const layer = document.createElement("div");
  layer.className = "pivot-chart-fields";
  layer.setAttribute("style", style);
  layer.dataset.report = table.id;
  for (const [mode, flag, fields] of [
    [
      "filters",
      "dropZoneFilter",
      Object.keys(layout.filters || {})
        .map(Number)
        .filter((i) => !layout.rows.includes(i) && !layout.columns.includes(i)),
    ],
    ["values", "dropZoneData", layout.values.map((v, i) => i)],
    ["columns", "dropZoneSeries", layout.columns],
    ["rows", "dropZoneCategories", layout.rows],
  ]) {
    if (chart.pivotButtons?.[flag] === false) continue;
    const line = element(layer, "div", null, "pivot-chart-" + mode);
    for (const id of fields) {
      const measure = mode === "values" ? layout.values[id] : null;
      const field = measure ? measure.field : id;
      const title = measure?.caption || data.headers[field];
      const sel = element(line, "select");
      sel.dataset.pivotButton = mode;
      sel.dataset.index = id;
      sel.setAttribute("aria-label", label(mode) + " · " + title);
      if (measure) {
        for (const op of summaries) sel.add(new Option(label(op) + " / " + title, op, measure.op === op));
      } else {
        const selected = layout.filters?.[id] || [];
        const values = new Map(data.records.map((r) => [itemKey(r[id]), r[id] ?? label("blank")]));
        sel.add(new Option(title + " · " + label("all"), "", !selected.length));
        if (selected.length > 1) sel.add(new Option(title + " · " + selected.length, "multi", true));
        for (const [k, v] of values)
          sel.add(new Option(title + " · " + v, k, selected.length === 1 && selected.includes(k)));
      }
      sel.title = sel.querySelector("[selected]")?.textContent || title;
    }
  }
  return layer.outerHTML;
}
function bindChartFields(host) {
  for (const ev of ["mousedown", "pointerdown", "click", "keydown"])
    host.addEventListener(
      ev,
      (e) => {
        if (e.target.closest("[data-pivot-button]")) e.stopPropagation();
      },
      true,
    );
  host.addEventListener(
    "change",
    (e) => {
      const el = e.target.closest("[data-pivot-button]");
      if (!el) return;
      e.stopPropagation();
      const table = activeSheet()?.tables?.find(
        (t) => t.pivotSource && String(t.id) === el.closest("[data-report]").dataset.report,
      );
      if (!table || el.value === "multi") return;
      const next = structuredClone(table.pivotLayout || initialLayout(table.pivotSource)),
        id = Number(el.dataset.index);
      if (el.dataset.pivotButton === "values") next.values[id].op = el.value;
      else if (el.value) (next.filters ??= {})[id] = [el.value];
      else if (next.filters) {
        if (el.dataset.pivotButton === "filters") next.filters[id] = [];
        else delete next.filters[id];
      }
      try {
        updateReport(table, next, false, label);
        renderPivotPanel(true);
      } catch (error) {
        renderPivotPanel(true);
        panel.querySelector(".pivot-alert").textContent = error.message;
      }
    },
    true,
  );
}

function renderCache(view, alert) {
  let data;
  try {
    data = externalRows(state.model, view.externalCache);
  } catch {
    data = null;
  }
  if (!data) {
    alert.textContent = label("noCache");
    return;
  }
  const { headers, records } = data;
  element(panel, "strong", view.name);
  element(panel, "p", label("localOnly"));
  function choice(zone, names, selected) {
    const line = element(panel, "label", label(zone), "pivot-row");
    const sel = element(line, "select");
    sel.dataset.cacheField = zone;
    names.forEach((name, i) => sel.add(new Option(name, String(i))));
    sel.selectedIndex = Math.max(0, selected);
    sel.onchange = update;
    return sel;
  }
  const index = headers.findIndex((_, i) => records.some((r) => Number.isFinite(r[i])));
  const row = choice(
    "rows",
    headers,
    headers.findIndex((_, i) => i !== index),
  );
  const col = choice("columns", ["—", ...headers], 0);
  const dataField = choice("values", headers, index);
  const op = choice("values", summaries.map(label), index < 0 ? 2 : 0);
  const filter = choice("filters", ["—", ...headers], 0);
  const members = choice("slicers", [], 0);
  members.multiple = true;
  members.size = 4;
  members.parentElement.hidden = true;
  filter.onchange = () => {
    members.replaceChildren();
    members.parentElement.hidden = filter.value === "0";
    if (filter.value !== "0") {
      const items = new Map(records.map((r) => [itemKey(r[+filter.value - 1]), r[+filter.value - 1]]));
      for (const [key, value] of items) members.add(new Option(String(value ?? label("blank")), key));
    }
    update();
  };
  const results = element(panel, "div", null, "pivot-cache-body");
  function update() {
    results.replaceChildren();
    const layout = {
      ...initialLayout({}),
      rows: [+row.value],
      columns: col.value === "0" ? [] : [+col.value - 1],
      values: [{ field: +dataField.value, op: summaries[+op.value] }],
    };
    if (filter.value !== "0" && members.selectedOptions.length) {
      const field = +filter.value - 1;
      layout.slicers = [field];
      layout.selections[field] = Array.from(members.selectedOptions, (o) => o.value);
    }
    let matrix;
    try {
      if (validLayout(layout, headers.length)) matrix = reportMatrix(layout, headers, records, label);
    } catch {}
    alert.textContent = matrix ? "" : label("invalid");
    if (!matrix) return;
    const grid = element(results, "table");
    matrix.forEach((values, i) => {
      const line = element(grid, "tr");
      for (const value of values) element(line, i ? "td" : "th", value);
    });
  }
  update();
}
