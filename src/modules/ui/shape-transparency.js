import {
  selectedImageObjects,
  worksheetImageRenderSource,
  setImageElementRenderSource,
} from "../editing/selection-and-cell-text.js";
import { mutateShapeObjects } from "../editing/pointers-and-formula-evaluation.js";
import { refreshShapeSource } from "../drawing/transforms-and-connectors.js";
import { transparencyState, transparentShape } from "../drawing/shape-transparency.js";

const previews = new WeakMap();
const label = (channel) => (channel === "fill" ? "塗りつぶしの透明度" : "線の透明度");
export function transparencyControls(channel) {
  const key = channel + "Transparency";
  return (
    '<div class="shape-transparency" data-transparency="' +
    channel +
    '">' +
    '<label for="' +
    key +
    'Range">透明度</label>' +
    '<input type="range" min="0" max="100" step="1" id="' +
    key +
    'Range" aria-label="' +
    label(channel) +
    '">' +
    '<span><input type="number" inputmode="decimal" min="0" max="100" step="any" id="' +
    key +
    '" aria-label="' +
    label(channel) +
    '">%</span></div>'
  );
}
function display(group, value, disabled, source) {
  const range = group.querySelector("[type=range]"),
    number = group.querySelector("[type=number]");
  range.disabled = number.disabled = disabled;
  group.classList.toggle("is-mixed", !disabled && value === null);
  if (source !== range) range.value = String(value ?? 50);
  if (source !== number) number.value = value === null ? "" : String(value);
  number.placeholder = disabled ? "" : "—";
  range.setAttribute("aria-valuetext", value === null ? "—" : value + "%");
}
function same(a, b) {
  return a.length === b.length && a.every((obj, i) => obj === b[i]);
}
function restore(pane) {
  const pending = previews.get(pane);
  if (!pending) return;
  previews.delete(pane);
  for (const [element, src] of pending.sources)
    if (element.isConnected) setImageElementRenderSource(element, src);
}
export function syncTransparency(pane, objects) {
  const pending = previews.get(pane);
  if (pending && !same(pending.selection, objects)) restore(pane);
  for (const group of pane.querySelectorAll("[data-transparency]")) {
    if (previews.get(pane)?.group === group) continue;
    const { value, targets } = transparencyState(objects, group.dataset.transparency);
    display(group, value, !targets.length);
  }
}
export function cancelTransparency(pane) {
  if (!pane) return;
  restore(pane);
  syncTransparency(pane, selectedImageObjects());
}
function percentage(input) {
  const value = input.valueAsNumber;
  return Number.isFinite(value) && value >= 0 && value <= 100 ? Math.round(value * 1000) / 1000 : null;
}
function preview(pane, control, group) {
  const percent = percentage(control);
  if (percent === null) {
    restore(pane);
    return;
  }
  const selection = selectedImageObjects(),
    channel = group.dataset.transparency;
  let pending = previews.get(pane);
  if (!pending || pending.group !== group || !same(selection, pending.selection)) {
    restore(pane);
    const { targets } = transparencyState(selection, channel);
    pending = { group, selection, targets, sources: new Map() };
    previews.set(pane, pending);
  }
  display(group, percent, false, control);
  // Swap only the displayed SVG. Do not mutate the workbook, history or autosave.
  for (const image of pending.targets) {
    const copy = { ...image, shape: transparentShape(image, channel, percent) };
    refreshShapeSource(copy);
    for (const node of document.querySelectorAll(
      '.sheet-image[data-image-id="' + CSS.escape(image.id) + '"]',
    )) {
      if (!pending.sources.has(node)) pending.sources.set(node, worksheetImageRenderSource(image));
      setImageElementRenderSource(node, copy.src);
    }
  }
}
function commit(pane, control, group) {
  const pending = previews.get(pane),
    selection = selectedImageObjects();
  const percent = percentage(control),
    channel = group.dataset.transparency;
  restore(pane);
  if (percent !== null && (!pending || same(pending.selection, selection))) {
    const { value, targets } = transparencyState(selection, channel);
    if (targets.length && value !== percent) {
      mutateShapeObjects(
        targets,
        (image) => {
          image.shape = transparentShape(image, channel, percent);
          refreshShapeSource(image);
        },
        label(channel),
      );
    }
  }
  syncTransparency(pane, selectedImageObjects());
}
export function bindTransparency(pane) {
  const handle = (event) => {
    const input = event.target,
      group = input.closest("[data-transparency]");
    if (!group || input.disabled || input.tagName !== "INPUT") return;
    if (event.type === "input") preview(pane, input, group);
    if (event.type === "change") commit(pane, input, group);
    if (event.type === "focusout" && previews.get(pane)?.group === group) commit(pane, input, group);
    if (event.type === "pointercancel") cancelTransparency(pane);
    if (event.type === "keydown" && ["Enter", "Escape"].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === "Escape") cancelTransparency(pane);
      else commit(pane, input, group);
      input.blur();
    }
  };
  for (const event of ["input", "change", "focusout", "keydown", "pointercancel"])
    pane.addEventListener(event, handle);
}
