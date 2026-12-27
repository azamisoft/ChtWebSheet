import { validStyle } from "../workbook/pivot-analytics.js";
export function editSlicer({ panel, head, options, field, title, style, element, button, label, save }) {
  const host = document.getElementById("sheetHost");
  const colors = { blue: "#215aa6", green: "#097764", orange: "#a54d15", purple: "#7246ab", gray: "#4b6077" };
  const toggle = button(head, style ? "↙" : "↗", () => {
    const count = panel.querySelectorAll(".pivot-floating").length;
    save(
      style
        ? null
        : {
            x: Math.max(0, host.clientWidth - 220 - count * 26),
            y: 45 + count * 38,
            width: 190,
            height: 176,
            color: "blue",
          },
    );
  });
  toggle.dataset.slicerDock = field;
  toggle.title = label(style ? "hide" : "style");
  if (!validStyle(style)) return;
  const card = element(panel, "div", null, "pivot-floating");
  card.dataset.floatingSlicer = field;
  const handle = element(card, "div", "⠿  " + title, "pivot-move");
  handle.title = label("move");
  const bar = element(card, "div", null, "pivot-palette");
  for (const [key, v] of Object.entries(colors)) {
    const b = button(bar, "", () => save({ ...style, color: key }));
    b.style.backgroundColor = v;
    b.title = label(key);
    b.dataset.slicerColor = key;
    b.setAttribute("aria-pressed", style.color === key);
  }
  button(bar, "↙", () => save(null)).title = label("hide");
  // Keep the same action handlers as the docked control, without cloning IDs.
  const items = element(card, "div", null, "pivot-options");
  for (const source of options.children) {
    const b = button(items, source.textContent, () => source.click());
    b.setAttribute("aria-pressed", source.getAttribute("aria-pressed"));
  }
  const grip = element(card, "div", "◢", "pivot-size");
  grip.title = label("size");
  card.style.setProperty("--slicer-accent", colors[style.color]);
  const clamp = (v, min, max) => Math.max(min, Math.min(max, Math.round(v)));
  function draw(s) {
    const r = host.getBoundingClientRect();
    const width = clamp(s.width, 96, Math.min(4096, r.width)),
      height = clamp(s.height, 90, Math.min(4096, r.height));
    const x = clamp(s.x, 0, Math.min(4096, r.width - width)),
      y = clamp(s.y, 0, Math.min(4096, r.height - height));
    Object.assign(card.style, {
      left: r.x + x + "px",
      top: r.y + y + "px",
      width: width + "px",
      height: height + "px",
    });
    return { ...s, x, y, width, height };
  }
  const start = draw(style);
  card.reposition = () => draw(style);
  for (const el of [handle, grip]) {
    el.onpointerdown = (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      el.setPointerCapture(e.pointerId);
      let next = start;
      el.onpointermove = (m) => {
        const dx = m.clientX - e.clientX,
          dy = m.clientY - e.clientY;
        next = draw(
          el === handle
            ? { ...start, x: start.x + dx, y: start.y + dy }
            : { ...start, width: start.width + dx, height: start.height + dy },
        );
      };
      el.onpointercancel = () => {
        draw(style);
        el.onpointermove = el.onpointerup = null;
      };
      el.onpointerup = () => {
        el.onpointermove = el.onpointerup = null;
        if (next !== start) save(next);
      };
    };
  }
}
