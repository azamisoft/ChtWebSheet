import { queryCapabilities } from "../data/query-output.js";
import { cellRevisions } from "./cell-revisions.js";
import { columnName } from "./help-and-utilities.js";
import { macroRecords, offlineFormula } from "../workbook/excel-host-state.js";
import { binarySourceFormat } from "../workbook/excel-binary.js";
import { refreshSingleQuery } from "../data/connections-and-queries.js";
import { queryExpressionTable } from "../data/query-editor.js";
import { dataExpression } from "../data/query-expressions.js";

const tr = (ja, en, zh) =>
  document.documentElement.lang === "en" ? en : document.documentElement.lang === "zh-CN" ? zh : ja;
function element(parent, tag, text) {
  const el = document.createElement(tag);
  if (text != null) el.textContent = text;
  parent.append(el);
  return el;
}
function button(parent, text, action) {
  const el = element(parent, "button", text);
  el.type = "button";
  el.onclick = action;
  return el;
}
const title = () => tr("互換性", "Compatibility", "兼容性");
export function appendCompatibilityButton(parent, model) {
  if (!parent) return;
  button(parent, title(), () => openCapabilities(model)).id = "workbookCompatibility";
}
function openCapabilities(model) {
  const panel = element(document.body, "dialog");
  panel.id = "workbookCapabilities";
  panel.setAttribute("aria-labelledby", "workbookCapabilitiesTitle");
  panel.addEventListener("close", () => panel.remove(), { once: true });
  panel.addEventListener("keydown", (e) => e.stopPropagation());
  const top = element(panel, "header");
  element(top, "h2", title()).id = "workbookCapabilitiesTitle";
  button(top, tr("閉じる", "Close", "关闭"), () => panel.close());
  const table = element(panel, "table");
  const head = element(element(table, "thead"), "tr");
  for (const label of [
    tr("対象", "Object", "对象"),
    tr("読み取り", "Read", "读取"),
    tr("実行・更新", "Run / refresh", "执行或刷新"),
    tr("保存", "Save", "保存"),
    tr("詳細", "Details", "详情"),
  ])
    element(head, "th", label);
  const body = element(table, "tbody");
  function row(name, read, run, save, details) {
    const line = element(body, "tr");
    for (const value of [name, read, run, save, details]) element(line, "td", value || "—");
    return line.children[2];
  }
  const only = tr("原本保持のみ", "Preserve only", "仅保留原件"),
    no = tr("非対応", "Unavailable", "不支持"),
    cache = tr("保存値", "Cache", "缓存"),
    local = tr("ローカル", "Local", "本地"),
    edit = tr("編集可", "Editable", "可修改"),
    info = tr("定義", "Definition", "定义"),
    offline = tr("オフライン", "Offline", "离线"),
    view = tr("表示", "View", "显示");
  const format = binarySourceFormat(model);
  if (format)
    row(
      format.toUpperCase(),
      view,
      local,
      tr("一部の既存レコード", "Existing records only", "部分已有记录"),
      tr(
        "構造変更・新規数式は XLSX を推奨",
        "Use XLSX for structural edits or new formulas",
        "新公式或结构变更建议另存为 XLSX",
      ),
    );
  for (const [i, s] of model.sheets.entries()) {
    if (s.nativeChartSheet)
      row(s.name, view, local, "Excel", tr("グラフシート", "Chart sheet", "图表工作表"));
    for (const c of s.excelLegacy?.previews || [])
      row(s.name + " · " + c.label, view, no, only, [c.kind, ...c.binding].join(" · "));
    for (const c of s.hostControls || [])
      row(s.name + " · " + c.label, info, no, only, "ActiveX · " + c.shapeId);
    for (const [key, cell] of Object.entries(s.cells)) {
      const src = offlineFormula(cell, model);
      if (!src) continue;
      const [r, c] = key.split(":");
      row(
        s.name + "!" + columnName(+c) + r,
        src.value == null ? no : cache,
        offline,
        only,
        src.names.join(", "),
      );
    }
    for (const q of s.queries || []) {
      const capability = queryCapabilities(q);
      const lang = (q.transformSteps || []).filter((k) => k.type === "expression").map((k) => k.language);
      const details = [
        q.sourceType,
        capability.remote ? tr("外部接続", "Remote", "外部连接") : local,
        ...new Set(lang),
        q.lastRefreshStatus,
        q.lastRefreshed,
      ]
        .filter(Boolean)
        .join(" · ");
      const action = row(
        "CWS · " + q.name,
        info,
        capability.refresh ? null : no,
        capability.recipe ? "XLSX · CWS " + edit : "HTML · CWS " + edit,
        details,
      );
      if (!capability.refresh) continue;
      button(action, tr("更新", "Refresh", "刷新"), () => {
        panel.close();
        refreshSingleQuery(i, q.id);
      });
    }
  }
  for (const q of model.excelPrograms || []) {
    const action = row("M · " + q.name, info, null, only, "Power Query");
    button(action, tr("プレビュー", "Preview", "预览"), () => {
      const output = action.parentNode.lastElementChild;
      output.replaceChildren();
      try {
        const result = dataExpression(
          { language: "M", expression: q.expression },
          { columns: [], rows: [] },
          queryExpressionTable,
          model.excelPrograms,
        );
        element(output, "div", local + " · " + result.rows.length + " × " + result.columns.length);
        for (const r of [result.columns, ...result.rows.slice(0, 3)]) element(output, "div", r.join(" | "));
      } catch {
        element(output, "div", tr("ローカル評価不可", "Cannot evaluate locally", "无法在本地求值"));
      }
    });
  }
  for (const c of model.hostState?.connections || []) row(c.name, info, no, only, "Excel · " + c.provider);
  for (const c of model.hostState?.caches || [])
    row(
      c.name,
      cache,
      offline,
      only,
      ["OLAP", c.connection, c.date || tr("更新日不明", "Refresh date unknown", "刷新时间未知"), c.rows]
        .filter(Boolean)
        .join(" · "),
    );
  for (const part of model.excelOriginal?.parts || []) {
    if (/^xl\/model\//i.test(part.path))
      row(
        "Power Pivot",
        info,
        offline,
        only,
        tr("DAX はローカル表のみ", "DAX on local tables only", "DAX 仅支持本地表"),
      );
  }
  for (const record of model.excelOriginal?.dependencies || [])
    row(
      record.key,
      info,
      no,
      only,
      /webextensions/i.test(record.key) ? "Office.js" : record.type.split("/").pop(),
    );
  if (model.ooxmlPackage?.hasVbaProject) row("VBA", info, no, "XLSM / XLTM", only);
  const labels = {
    skipped: tr("スキップ", "Skipped", "已跳过"),
    rolledBack: tr("失敗・ロールバック", "Failed · rolled back", "失败并回退"),
    failed: tr("失敗", "Failed", "失败"),
    executed: tr("実行済み", "Executed", "已执行"),
  };
  const records = new Map(macroRecords(model).map((r) => [r.name, r]));
  for (const macro of model.macros || []) {
    const run = records.get(macro.name);
    row(
      "VBA · " + macro.name,
      info,
      local,
      "CWS",
      run
        ? [
            labels[run.status],
            run.at,
            tr("書込", "Writes", "写入") + " " + run.writes,
            tr("問題", "Issues", "问题") + " " + run.issues,
          ].join(" · ")
        : tr("未実行", "Not run", "未运行"),
    );
  }
  if (!body.children.length) table.remove();
  element(
    panel,
    "p",
    tr(
      "ファイルの暗号化・組織のアクセス制御・Office Scripts・Office.js・ActiveX・VBA イベントには対応していません。",
      "File encryption, organization rights management, Office Scripts, Office.js, ActiveX and VBA events are unavailable.",
      "不支持文件级加密、组织权限管理、Office Scripts、Office.js、ActiveX 和 VBA 事件。",
    ),
  );
  cellRevisions(panel, model, { tr, element, button });
  panel.showModal();
}
