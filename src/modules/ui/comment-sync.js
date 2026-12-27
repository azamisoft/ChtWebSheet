// Explicit, tab-local opt-in for an existing Excel discussion. Only newly
// posted replies and state changes are shared. Never send a sheet or an ACL.
import { guid, discussionId } from "../workbook/discussion-id.js";
const rooms = new Map();
export function syncLabel(key) {
  const lang = document.documentElement.lang;
  const labels = {
    on: ["同期中", "Sync on", "同步中"],
    off: ["タブ同期", "Sync tabs", "标签页同步"],
    title: [
      "同じブラウザのタブ間でこのスレッドの新しい返信と状態を共有",
      "Share new replies and status for this thread between tabs in this browser",
      "在本浏览器的标签页之间共享当前讨论的新回复和状态",
    ],
    post: [" に新しい返信があります。", " has a new reply.", " 有新回复。"],
    status: [" のコメントの状態が変わりました。", " comment status changed.", " 批注状态已改变。"],
  };
  return labels[key][lang.startsWith("zh") ? 2 : lang.startsWith("en") ? 1 : 0];
}
function channelKey(sheet, row, col, root) {
  if (typeof BroadcastChannel === "undefined" || !globalThis.isSecureContext || !discussionId(root)) return;
  return "cws:discussion:1:" + JSON.stringify([sheet.name, row, col, root]);
}
export function discussionState(model, sheet, row, col, root) {
  const key = channelKey(sheet, row, col, root);
  if (!key) return null;
  const room = rooms.get(key);
  return room?.model.deref() === model && room.sheet.deref() === sheet;
}
function close(room) {
  if (rooms.get(room.key) !== room) return;
  rooms.delete(room.key);
  room.channel.close();
}
function closeAll() {
  for (const room of rooms.values()) close(room);
}
export function toggleDiscussion(model, sheet, row, col, root, receive) {
  const key = channelKey(sheet, row, col, root);
  if (!key) return;
  for (const room of rooms.values()) {
    if (room.model.deref() !== model || !room.sheet.deref()) close(room);
  }
  if (rooms.has(key)) return close(rooms.get(key));
  const channel = new BroadcastChannel(key);
  const room = { model: new WeakRef(model), sheet: new WeakRef(sheet), key, channel, latest: "", clock: 0 };
  rooms.set(key, room);
  channel.onmessage = ({ data }) => {
    if (rooms.get(key) !== room) return;
    if (!room.model.deref() || !room.sheet.deref()) return close(room);
    const { id, seq, resolved, reply } = data || {};
    if (!discussionId(id) || typeof resolved !== "boolean" || !Number.isSafeInteger(seq) || seq <= 0) return;
    if (
      reply &&
      (resolved ||
        ![reply.author, reply.text, reply.createdAt].every((v) => typeof v === "string") ||
        !reply.text.trim() ||
        !Number.isFinite(Date.parse(reply.createdAt)))
    )
      return;
    const stamp = String(seq).padStart(16, "0") + id;
    const newer = stamp > room.latest;
    if (!reply && !newer) return;
    const incoming = reply
      ? { id, author: reply.author, text: reply.text, createdAt: reply.createdAt, parentId: root }
      : null;
    if (!receive(row, col, root, incoming, newer ? resolved : undefined, room.sheet.deref()))
      return close(room);
    room.clock = Math.max(room.clock, seq);
    if (newer) room.latest = stamp;
  };
}
export function publishDiscussion(model, sheet, row, col, comment, reply) {
  const root = comment.replies[0]?.id;
  if (!discussionState(model, sheet, row, col, root)) return;
  const active = rooms.get(channelKey(sheet, row, col, root));
  const id = reply?.id || guid();
  const seq = ++active.clock;
  active.latest = String(seq).padStart(16, "0") + id;
  active.channel.postMessage({ id, seq, resolved: !!comment.resolved, reply });
}
if (typeof window !== "undefined") window.addEventListener("pagehide", closeAll);
