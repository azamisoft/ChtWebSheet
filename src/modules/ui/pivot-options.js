import { summaries, itemKey } from "../workbook/pivot-layout.js";
import {
  axisIds,
  sourceId,
  groupValue,
  isoDay,
  period,
  periods,
  presentations,
} from "../workbook/pivot-analytics.js";
import { compileCalculation } from "../workbook/pivot-calculations.js";
export const optionsText = {
  filters: ["レポートフィルター", "Report filters", "报表筛选"],
  group: ["グループ化", "Grouping", "分组"],
  none: ["なし", "None", "无"],
  auto: ["自動", "Automatic", "自动"],
  year: ["年", "Year", "年"],
  quarter: ["四半期", "Quarter", "季度"],
  month: ["月", "Month", "月"],
  day: ["日", "Day", "日"],
  number: ["数値の範囲", "Number bins", "数值区间"],
  origin: ["開始値", "Origin", "起点"],
  step: ["間隔", "Interval", "间隔"],
  custom: ["ユーザー設定", "Custom group", "自定义分组"],
  name: ["名前", "Name", "名称"],
  apply: ["適用", "Apply", "应用"],
  timeline: ["タイムライン", "Timeline", "时间线"],
  start: ["開始日", "Start date", "起始日期"],
  end: ["終了日", "End date", "结束日期"],
  noDate: ["日付フィールドがありません", "No dates in this source", "数据源中没有日期"],
  normal: ["標準", "Normal", "常规"],
  index: ["指数", "Index", "指数"],
  parentRowPct: ["親行集計に対する比率", "% of parent row total", "父行汇总百分比"],
  parentColumnPct: ["親列集計に対する比率", "% of parent column total", "父列汇总百分比"],
  runningPct: ["累計比率", "% running total", "累计百分比"],
  totalPct: ["総計に対する比率", "% of grand total", "总计百分比"],
  rowPct: ["行集計に対する比率", "% of row total", "行总计百分比"],
  columnPct: ["列集計に対する比率", "% of column total", "列总计百分比"],
  running: ["累計", "Running total", "累计"],
  rank: ["降順の順位", "Rank descending", "降序排名"],
  rankAsc: ["昇順の順位", "Rank ascending", "升序排名"],
  difference: ["前項との差", "Difference from previous", "与前项差值"],
  changePct: ["前項比", "% change", "环比"],
  yoy: ["前年同期比", "Year-over-year %", "同比"],
  display: ["レイアウトと小計", "Layout and subtotals", "布局与分类汇总"],
  tabular: ["表形式", "Tabular", "表格形式"],
  compact: ["コンパクト", "Compact", "压缩形式"],
  outline: ["アウトライン", "Outline", "大纲形式"],
  above: ["上に表示", "Above", "顶部"],
  below: ["下に表示", "Below", "底部"],
  repeat: ["ラベルを繰り返す", "Repeat labels", "重复标签"],
  formulas: ["計算フィールドとアイテム", "Calculated fields and items", "计算字段与计算项"],
  calcField: ["集計フィールド", "Calculated field", "计算字段"],
  calcItem: ["集計アイテム", "Calculated item", "计算项"],
  formula: ["数式", "Formula", "公式"],
  badFormula: [
    "名前と式の参照を確認してください。",
    "Check the name and formula references.",
    "请检查名称和公式引用。",
  ],
  show: ["値の表示方法", "Show values as", "值显示方式"],
  base: ["基準フィールド", "Base field", "基准字段"],
  chart: ["ピボットグラフ", "PivotChart", "透视图"],
  style: ["シート上の表示", "Show on sheet", "在工作表上显示"],
  move: ["移動", "Move", "移动"],
  size: ["サイズ変更", "Resize", "调整大小"],
  blue: ["青", "Blue", "蓝色"],
  green: ["緑", "Green", "绿色"],
  gray: ["グレー", "Gray", "灰色"],
  orange: ["オレンジ", "Orange", "橙色"],
  purple: ["紫", "Purple", "紫色"],
  hide: ["パネルに戻す", "Dock in panel", "收回面板"],
};
export function calendarSpan(day, unit) {
  if (unit === "day") return { start: day, end: day };
  const year = Number(day.slice(0, 4)),
    month = Number(day.slice(5, 7)) - 1;
  const step = unit === "year" ? 12 : unit === "quarter" ? 3 : 1;
  const first = Math.floor(month / step) * step;
  return {
    start: new Date(Date.UTC(year, first, 1)).toISOString().slice(0, 10),
    end: new Date(Date.UTC(year, first + step, 0)).toISOString().slice(0, 10),
  };
}
const states = new WeakMap();
export function rememberOptions(panel, table) {
  const saved = states.get(table);
  if (saved)
    for (const d of panel.querySelectorAll("[data-pivot-tools]")) saved[d.dataset.pivotTools] = d.open;
}
export function renderOptions(ctx) {
  const { panel, layout: l, headers, records, table, label, element: el, button: btn, commit, alert } = ctx;
  if (!states.has(table)) states.set(table, {});
  const saved = states.get(table);
  const axes = [...l.rows, ...l.columns];
  function apply(change, link = false) {
    const n = structuredClone(l);
    change(n);
    commit(n, link);
  }
  const options = (parent, key, entries, value, change) => {
    const s = el(parent, "select");
    s.dataset.pivotOption = key;
    s.setAttribute("aria-label", label(key.split("-")[0]));
    for (const entry of entries) {
      const [k, text] = Array.isArray(entry) ? entry : [entry, label(entry)];
      el(s, "option", text).value = k;
    }
    if (value != null) s.value = value;
    if (change) s.onchange = () => change(s.value);
    return s;
  };
  const input = (box, key, type, value) => {
    const i = el(box, "input");
    i.placeholder = label(key);
    i.setAttribute("aria-label", i.placeholder);
    i.type = type;
    i.value = value ?? "";
    i.dataset.pivotInput = key;
    return i;
  };
  const section = (key) => {
    const d = el(panel, "details", null, "pivot-tools");
    d.dataset.pivotTools = key;
    d.open = !!saved[key];
    el(d, "summary", label(key));
    d.ontoggle = () => {
      if (d.isConnected) saved[key] = d.open;
    };
    return d;
  };
  const row = (p) => el(p, "div", null, "pivot-row");
  const remove = (p, act) => (btn(p, "×", act, "pivot-remove").title = label("remove"));
  const issue = (key) => {
    alert.textContent = label(key);
    alert.scrollIntoView({ block: "nearest" });
  };
  const members = (i) => new Map(records.map((r) => [itemKey(r[i]), r[i] ?? label("blank")]));
  const box = el(panel, "section");
  box.dataset.pivotZone = "filters";
  const add = (spec) => {
    if (spec)
      apply((n) => {
        (n.filters ??= {})[spec.field] ??= [];
      });
  };
  btn(box, label("filters"), () => add(ctx.picked()), "pivot-add").dataset.zoneAdd = "filters";
  box.ondragover = (e) => {
    if (ctx.drag()) {
      e.preventDefault();
      box.classList.add("drag-over");
    }
  };
  box.ondragleave = () => box.classList.remove("drag-over");
  box.ondrop = (e) => {
    e.preventDefault();
    box.classList.remove("drag-over");
    add(ctx.drag());
  };
  for (const [i, list] of Object.entries(l.filters || {})) {
    const head = row(box);
    el(head, "strong", headers[i]);
    btn(head, label("clear"), () => apply((n) => (n.filters[i] = [])));
    remove(head, () => apply((n) => delete n.filters[i]));
    const choices = el(box, "div", null, "pivot-options");
    choices.dataset.reportFilter = i;
    const values = members(i);
    for (const [key, name] of values) {
      btn(choices, name, () =>
        apply((n) => {
          const a = new Set(list);
          if (!a.delete(key)) a.add(key);
          n.filters[i] = a.size === values.size ? [] : [...a];
        }),
      ).setAttribute("aria-pressed", list.includes(key));
    }
  }
  const timeline = section("timeline");
  // A date-formatted serial or an ISO date is preferred. Serial columns
  // with general formatting can be selected explicitly as well.
  const dateIds = headers.map((_, i) => i).filter((i) => records.some((r) => isoDay(r[i])));
  const timelineFields = dateIds.filter(
    (i) => ctx.dateField(i) || records.some((r) => typeof r[i] === "number" && r[i] >= 10000 && isoDay(r[i])),
  );
  const available = timelineFields.filter((i) => !l.timelines?.[i]);
  if (available.length) {
    const line = row(timeline);
    const sel = options(
      line,
      "timeline",
      available.map((i) => [i, headers[i]]),
    );
    btn(line, "+", () =>
      apply(
        (n) => {
          (n.timelines ??= {})[sel.value] = { unit: "month", start: "", end: "" };
        },
        { timeline: Number(sel.value) },
      ),
    );
  } else if (!timelineFields.length) el(timeline, "p", label("noDate"));
  for (const [i, t] of Object.entries(l.timelines || {})) {
    const block = el(timeline, "section");
    block.dataset.timeline = i;
    const head = row(block);
    const link = { timeline: Number(i) };
    const set = (props) => apply((n) => Object.assign(n.timelines[i], props), link);
    if (ctx.related?.length > 1) {
      const details = el(block, "fieldset");
      details.dataset.timelineConnections = i;
      el(details, "legend", label("connections"));
      for (const { sheet, t: report, layout } of ctx.related) {
        const line = el(details, "label", null, "pivot-row");
        const box = el(line, "input");
        box.type = "checkbox";
        box.checked = !!layout.timelines?.[i];
        box.disabled = report === table;
        box.onchange = () => commit(structuredClone(l), { ...link, report, enabled: box.checked });
        el(line, "span", sheet.name + " · " + (report.displayName || report.name));
      }
    }
    el(head, "strong", headers[i]);
    options(head, "timeline-" + i, periods, t.unit, (unit) => set({ unit }));
    remove(head, () => apply((n) => delete n.timelines[i], link));
    const span = row(block);
    const a = input(span, "start", "date", t.start),
      b = input(span, "end", "date", t.end);
    const tools = row(block);
    btn(tools, label("apply"), () => set({ start: a.value, end: b.value }));
    btn(tools, label("clear"), () => set({ start: "", end: "" }));
    const days = [...new Set(records.map((r) => isoDay(r[i])).filter(Boolean))].sort();
    const ranges = new Map();
    for (const day of days) {
      const key = period(day, t.unit);
      if (!ranges.has(key)) ranges.set(key, calendarSpan(day, t.unit));
    }
    const strip = el(block, "div", null, "pivot-strip");
    for (const [key, range] of ranges) {
      const b = btn(strip, key, (e) => {
        if (e.shiftKey && (t.start || t.end))
          set({
            start: !t.start || range.start < t.start ? range.start : t.start,
            end: !t.end || range.end > t.end ? range.end : t.end,
          });
        else set(range);
      });
      b.setAttribute(
        "aria-pressed",
        !!(t.start || t.end) && (!t.end || t.end >= range.start) && (!t.start || t.start <= range.end),
      );
    }
  }
  const group = section("group");
  for (const i of axes) {
    const field = el(group, "section");
    field.dataset.groupField = i;
    const line = row(field);
    el(line, "strong", headers[i]);
    const g = l.groups?.[i];
    const cfg = el(field, "div");
    function configure(kind) {
      cfg.replaceChildren();
      if (kind === "number") {
        const pair = row(cfg);
        const start = input(pair, "origin", "number", g?.origin ?? 0),
          step = input(pair, "step", "number", g?.step ?? 10);
        btn(cfg, label("apply"), () => set({ kind, step: step.valueAsNumber, origin: start.valueAsNumber }));
      } else if (kind === "custom") {
        const sets = g?.sets || [];
        for (const s of sets) {
          const line = row(cfg);
          el(line, "span", s.name);
          remove(line, () => set(sets.length === 1 ? null : { kind, sets: sets.filter((x) => x !== s) }));
        }
        const options = el(cfg, "div", null, "pivot-options");
        const chosen = new Set();
        const source = members(i);
        for (const [key, text] of source) {
          if (sets.some((s) => s.keys.includes(key))) continue;
          const b = btn(options, text, () => {
            if (!chosen.delete(key)) chosen.add(key);
            b.setAttribute("aria-pressed", chosen.has(key));
          });
        }
        const add = row(cfg),
          name = input(add, "name", "text");
        btn(add, label("apply"), () => {
          const text = name.value.trim();
          if (
            !chosen.size ||
            !text ||
            source.has(itemKey(text)) ||
            sets.some((s) => itemKey(s.name) === itemKey(text))
          )
            return issue("invalid");
          set({ kind, sets: [...sets, { name: text, keys: [...chosen] }] });
        });
      }
    }
    const set = (value) =>
      apply((n) => {
        if (value) (n.groups ??= {})[i] = value;
        else delete n.groups?.[i];
      });
    options(line, "group-" + i, ["none", ...periods, "number", "custom"], g?.kind || "none", (kind) => {
      if (["custom", "number"].includes(kind)) return configure(kind);
      if (periods.includes(kind) && !dateIds.includes(i)) return issue("noDate");
      set(kind === "none" ? null : { kind });
    });
    configure(g?.kind);
    if (periods.includes(g?.kind)) {
      const levels = row(cfg);
      levels.dataset.periodLevels = i;
      for (const p of periods) {
        const item = el(levels, "label");
        const check = el(item, "input");
        check.type = "checkbox";
        check.value = p;
        check.checked = (g.levels || [g.kind]).includes(p);
        el(item, "span", label(p));
        check.onchange = () => {
          const chosen = [...levels.querySelectorAll("input:checked")].map((el) => el.value);
          set(
            !chosen.length
              ? null
              : chosen.length === 1
                ? { kind: chosen[0] }
                : { kind: chosen.at(-1), levels: chosen },
          );
        };
      }
    }
  }
  const show = section("show");
  l.values.forEach((v, i) => {
    el(show, "span", v.caption || label(v.op) + " / " + headers[v.field]);
    const line = row(show);
    options(line, "show-" + i, presentations, v.show || "normal", (show) =>
      apply((n) => (n.values[i].show = show)),
    );
    if (["running", "runningPct", "rank", "rankAsc", "difference", "changePct", "yoy"].includes(v.show))
      options(
        line,
        "base-" + i,
        [["", label("auto")], ...axes.map((f) => [f, headers[f]])],
        v.base ?? "",
        (id) =>
          apply((n) => {
            if (id === "") delete n.values[i].base;
            else n.values[i].base = Number(id);
          }),
      );
  });
  const display = section("display");
  const fmt = row(display);
  options(fmt, "display", ["tabular", "outline", "compact"], l.display || "tabular", (v) =>
    apply((n) => {
      n.display = v;
      n.repeat = v === "tabular";
    }),
  );
  const repeat = el(fmt, "label", label("repeat"));
  const cb = input(repeat, "repeat", "checkbox");
  cb.checked = l.repeat ?? true;
  cb.disabled = l.display === "compact";
  cb.onchange = () => apply((n) => (n.repeat = cb.checked));
  for (const i of new Set([l.rows, l.columns].flatMap((ids) => axisIds(ids, l).slice(0, -1).map(sourceId)))) {
    el(display, "span", headers[i]);
    const line = row(display);
    const config = l.subtotals?.[i];
    const position = options(
      line,
      "subtotals-" + i,
      ["auto", "none", "above", "below"],
      config?.position || "auto",
      (s) =>
        apply((n) => {
          if (s === "auto") delete n.subtotals?.[i];
          else (n.subtotals ??= {})[i] = { position: s, op: config?.op || "auto" };
        }),
    );
    const op = options(line, "op-" + i, ["auto", ...summaries], config?.op || "auto", (op) =>
      apply((n) => (n.subtotals[i].op = op)),
    );
    op.disabled = ["auto", "none"].includes(position.value);
  }
  const formulas = section("formulas");
  for (const [index, v] of (l.items || []).entries()) {
    const line = row(formulas);
    el(line, "span", headers[v.field] + " · " + v.caption);
    if (index)
      btn(line, "↑", () =>
        apply((n) => {
          [n.items[index - 1], n.items[index]] = [n.items[index], n.items[index - 1]];
        }),
      );
    remove(line, () => {
      if (
        l.items.some((it) => it.field === v.field && it.calc.some((t) => t?.ref === v.caption.toLowerCase()))
      )
        return issue("badFormula");
      apply((n) => n.items.splice(index, 1));
    });
  }
  const fields = row(formulas);
  const kind = options(fields, "formulas", ["calcField", ...(axes.length ? ["calcItem"] : [])]);
  const id = options(
    fields,
    "fields",
    axes.map((i) => [i, headers[i]]),
  );
  const name = input(formulas, "name", "text");
  const formula = input(formulas, "formula", "text");
  const list = el(formulas, "div", null, "pivot-options");
  let names;
  function suggest() {
    const item = kind.value === "calcItem";
    id.hidden = !item;
    const i = id.value;
    names = item
      ? [
          ...new Set(records.map((r) => String(groupValue(r[i], l.groups?.[i]) ?? label("blank")))),
          ...(l.items || []).filter((it) => it.field === Number(i)).map((it) => it.caption),
        ]
      : headers;
    list.replaceChildren();
    for (const n of names)
      btn(list, n, () => {
        formula.setRangeText(
          "[" + n.replaceAll("]", "]]") + "]",
          formula.selectionStart,
          formula.selectionEnd,
          "end",
        );
        formula.focus();
      });
  }
  kind.onchange = id.onchange = suggest;
  suggest();
  btn(formulas, label("apply"), () => {
    try {
      const item = kind.value === "calcItem";
      const caption = name.value.trim();
      const calc = compileCalculation(formula.value, names, item);
      if (
        !caption ||
        [...names, ...(item ? l.items || [] : l.values).map((v) => v.caption)].some(
          (s) => s && itemKey(s) === itemKey(caption),
        )
      )
        throw Error();
      apply((n) => {
        if (item) (n.items ??= []).push({ field: Number(id.value), caption, calc });
        else n.values.push({ field: calc.find((t) => typeof t === "object").ref, op: "SUM", caption, calc });
      });
    } catch {
      issue("badFormula");
    }
  });
  btn(panel, label("chart"), ctx.chart, "pivot-chart").dataset.pivotChart = "";
}
