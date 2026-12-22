import { state } from "../../app-core.js";
import { columnName, cellKey } from "./help-and-utilities.js";
import { commitCellValue } from "../editing/pointers-and-formula-evaluation.js";
import { assertWritable } from "../workbook/write-policy.js";

// A room identifies a workbook. Only the explicit literal at this coordinate
// may cross the network. A remote value is a proposal until locally accepted.
export function cellRevisions(panel, model, { tr, element, button }) {
  const at = state.selected,
    sheet = model.sheets[state.activeSheetIndex];
  if (!at || !sheet || sheet.chartSheet || at.sheetIndex !== state.activeSheetIndex) return;
  if (location.protocol !== "https:" && !["127.0.0.1", "localhost", "[::1]"].includes(location.hostname))
    return;
  const { row, col } = at,
    k = cellKey(row, col),
    name = sheet.name;
  const cell = () => sheet.cells[k];
  const section = element(panel, "details");
  section.id = "cellRevisions";
  element(
    section,
    "summary",
    tr("セルの共同編集", "Shared cell versions", "单元格协作版本") +
      " · " +
      name +
      "!" +
      columnName(col) +
      row,
  );
  element(
    section,
    "p",
    tr(
      "専用サーバーが必要です。接続時にルームとセル位置を送ります。値は共有時にのみ送信します。",
      "Requires a revision server. Connecting sends the room and cell address. Only Share sends the value.",
      "需要版本服务。连接会发送房间名和单元格位置，点击共享才会发送值。",
    ),
  );
  function input(label, type) {
    const el = element(section, "input");
    el.type = type;
    el.autocomplete = "off";
    el.placeholder = label;
    el.setAttribute("aria-label", label);
    return el;
  }
  const room = input(tr("ルーム", "Room", "房间"), "text"),
    secret = input(tr("アクセスキー", "Access key", "协作访问密钥"), "password");
  let timer,
    base = 0,
    busy = false,
    auth,
    current,
    first,
    role,
    remote,
    history = [],
    more = false,
    stale = false;
  const clean = () => {
    clearInterval(timer);
    auth = undefined;
    secret.value = "";
  };
  panel.addEventListener("close", clean, { once: true });
  function source() {
    const c = cell(),
      v = c?.raw ?? null;
    if (
      c?.formula ||
      c?.excelValue ||
      c?.dataTableFormula ||
      c?.excelArray ||
      !(v == null || typeof v === "string" || typeof v === "boolean" || Number.isFinite(v))
    )
      throw Error("literal");
    return v;
  }
  const connect = button(section, tr("接続", "Connect", "连接"), () =>
    run(async () => {
      if (!room.value || !secret.value) throw Error();
      auth = secret.value;
      secret.value = "";
      first = source();
      await load(true);
      connect.disabled = room.disabled = secret.disabled = true;
      timer = setInterval(() => {
        if (!busy && panel.open && section.open && !document.hidden) run(() => load(false));
      }, 2500);
    }),
  );
  const status = element(section, "output"),
    actions = element(section, "div");
  status.setAttribute("aria-live", "polite");
  const conflict = tr(
    "競合。最新バージョンを確認してください",
    "Conflict. Review the latest version.",
    "存在冲突，请先核对最新版本。",
  );
  const ready = tr("接続済み", "Connected", "已连接");
  const unavailable = tr(
    "接続または操作に失敗しました。変更は未確認です。",
    "Connection or operation failed. Changes unconfirmed.",
    "连接或操作失败，变更未确认。",
  );
  async function run(action) {
    if (busy) return;
    busy = true;
    try {
      await action();
    } catch (e) {
      if (e.status === 409) {
        stale = true;
        status.textContent = conflict;
      } else
        status.textContent =
          e.message === "literal" ? tr("単純な値のみ", "Literal values only", "仅支持普通值") : unavailable;
      if (!connect.disabled) auth = undefined;
    } finally {
      busy = false;
    }
  }
  async function request(body) {
    if (
      !panel.open ||
      !auth ||
      model !== state.model ||
      sheet !== model.sheets[state.activeSheetIndex] ||
      sheet.name !== name
    )
      throw Error();
    const r = await fetch("/cws-revisions", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: "Bearer " + auth },
      body: JSON.stringify({ room: current, sheet: name, row, col, ...body }),
      redirect: "error",
      cache: "no-store",
      credentials: "omit",
      signal: AbortSignal.timeout(9000),
    });
    if (!r.ok) throw Object.assign(Error(), { status: r.status });
    const data = await r.json();
    if (!panel.open || !auth) throw Error();
    return data;
  }
  async function load(review, before) {
    if (!connect.disabled) current = room.value;
    const next = await request({ action: "list", before });
    if (!Array.isArray(next.history) || !["owner", "read", "edit"].includes(next.role)) throw Error();
    role = next.role;
    if (before) {
      history.push(...next.history);
      more = next.more;
      render();
      return;
    }
    const head = next.history[0]?.version || 0;
    if (!review && head === remote && !stale) {
      status.textContent = ready + " · v" + head;
      return;
    }
    history = next.history;
    more = next.more;
    remote = head;
    if (review) {
      base = head;
      stale = false;
    } else if (head !== base) stale = true;
    status.textContent = stale ? conflict : ready + " · v" + head;
    render();
  }
  async function publish(data) {
    if (stale) throw Object.assign(Error(), { status: 409 });
    const saved = await request({ ...data, base, request: crypto.randomUUID() });
    if (saved.version !== base + 1) throw Error();
    base = saved.version;
    await load(false);
  }
  function render() {
    actions.replaceChildren();
    if (stale)
      button(actions, tr("最新版を確認", "Review latest", "核对最新版本"), () => run(() => load(true)));
    if (role !== "read" && !stale)
      button(actions, tr("この値を共有", "Share value", "共享当前值"), () =>
        run(() => publish({ action: "put", value: source() })),
      ).dataset.revision = "share";
    const list = element(actions, "ol");
    for (const [index, item] of history.entries()) {
      const li = element(
        list,
        "li",
        "v" + item.version + " · " + item.author + " · " + item.at + " · " + JSON.stringify(item.value),
      );
      if (!index && !stale)
        button(li, tr("セルに適用", "Apply to cell", "应用到单元格"), () =>
          run(async () => {
            await load(false);
            if (stale || model !== state.model || first !== source())
              throw Object.assign(Error(), { status: 409 });
            const v = item.value;
            if (v !== null && typeof v !== "boolean" && typeof v !== "string" && !Number.isFinite(v))
              throw Error();
            assertWritable(sheet, { top: row, left: col, bottom: row, right: col });
            // Use the normal validation, permission, history and recalc pipeline.
            panel.close();
            commitCellValue(row, col, v, { skipSheetGroup: true, literal: true, agentInput: { content: v } });
          }),
        ).dataset.revision = "apply";
      if (index && !stale && role === "owner")
        button(li, tr("この版を復元", "Restore version", "恢复此版本"), () =>
          run(() => publish({ action: "restore", restore: item.version })),
        ).dataset.revision = "restore";
    }
    if (more)
      button(actions, tr("以前の履歴", "Older versions", "更早版本"), () =>
        run(() => load(false, history.at(-1).version - 1)),
      );
  }
}
