import { assertWritable } from "../workbook/write-policy.js";

const intersects = (a, b) =>
  a && b && a.left <= b.right && a.right >= b.left && a.top <= b.bottom && a.bottom >= b.top;
const same = (a, b) => intersects(a, b) && ["top", "left", "bottom", "right"].every((k) => a[k] === b[k]);

// Resolve the durable binding before using coordinates. Old workbooks can
// have a query range without a table, but a lost binding is never legacy.
export function queryOutputRange(sheet, query) {
  const range = query?.range;
  if (!query || query.loadMode === "connectionOnly") return null;
  const bound = (sheet.tables || []).filter(
    (table) =>
      (query.outputTableId && table.id === query.outputTableId) || (query.id && table.queryId === query.id),
  );
  if (!bound.length && !query.outputTableId && !query.outputDetached) return range;
  const [table] = bound;
  if (
    query.outputDetached ||
    bound.length !== 1 ||
    !table?.range ||
    (query.outputTableId && table.id !== query.outputTableId) ||
    (table.queryId && table.queryId !== query.id)
  ) {
    throw Error("クエリの出力テーブルが見つからないか、接続が一致しません。読み込み先を再指定してください。");
  }
  return { ...range, ...table.range };
}

// Called inside the same structural history transaction as the table shift.
// A deleted output is not a license to write at its former coordinates.
export function shiftQueryOutputs(sheet, shift, start, amount, action) {
  for (const query of sheet.queries || []) {
    if (!query.range || query.loadMode === "connectionOnly" || query.outputDetached) continue;
    const next = shift(query.range, start, amount, action);
    if (next) query.range = next;
    else query.outputDetached = true;
  }
}

export function planQueryOutput(sheet, target, query, { rebind = false } = {}) {
  const previous = rebind ? null : queryOutputRange(sheet, query);
  const old = previous && previous.top === target.top && previous.left === target.left ? previous : null;
  if (!rebind && query?.outputTableId && !old) throw Error("クエリの更新先が移動しました。");
  const tables = sheet.tables || [];
  const owner =
    old &&
    tables.find(
      (t) =>
        same(t.range, old) &&
        (!t.queryId || t.queryId === query.id) &&
        (!query.outputTableId || query.outputTableId === t.id),
    );
  const overlaps = (r) => intersects(target, r) || intersects(old, r);
  for (const r of [target, old].filter(Boolean)) {
    if (
      !["top", "left", "bottom", "right"].every((k) => Number.isInteger(r[k])) ||
      r.top < 1 ||
      r.left < 1 ||
      r.bottom < r.top ||
      r.right < r.left ||
      r.bottom > 1048576 ||
      r.right > 16384
    )
      throw Error("クエリの出力範囲が無効です。");
    assertWritable(sheet, r);
  }
  if (
    tables.some((t) => t !== owner && overlaps(t.range)) ||
    sheet.queries?.some(
      (q) => q !== query && !q.outputDetached && q.loadMode !== "connectionOnly" && overlaps(q.range),
    ) ||
    sheet.merges?.some(overlaps)
  )
    throw Error("クエリの更新先に別のテーブル、クエリまたは結合セルがあります。");
  return { target, old, owner };
}

// Clear only the two disjoint strips abandoned on a vertical or horizontal shrink.
export function clearQueryTail({ old, target }, clear) {
  if (!old) return;
  for (let row = old.top; row <= old.bottom; row++) {
    for (let col = row > target.bottom ? old.left : target.right + 1; col <= old.right; col++)
      clear(row, col);
  }
}

// Applies to CWS-authored queries, never to opaque native connections.
export function queryCapabilities(query){
 const type=query.sourceType,steps=query.transformSteps||[];
 const expression=steps.length>0&&steps.every(s=>s.type==="expression"&&["M","DAX"].includes(s.language));
 const remote=["web","odata","json","xml"].includes(type)&&!!query.sourceUrl;
 const supported=["tableRange","textCsv","web","json","xml","odata","workbook","folder","queryReference","queryAppend","queryMerge"].includes(type)||type==="blankQuery"&&!!steps.length;
 return {refresh:supported&&(!remote||/^(?:https?:|data:)/i.test(query.sourceUrl)),remote,
  recipe:type==="blankQuery"&&expression&&!!query.range};
}
