// The grid only mounts DOM nodes for content, active editors and overlays.
// Use real header hit coordinates for empty canvas cells, including ranges.
export async function gridCellBox(page, address) {
  const [, letters, row] = address.match(/^([A-Z]+)(\d+)$/);
  const col = [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  // A scroll may remount both sets of headers. Resolve both within one
  // animation frame and wait for the actual point to be inside the host.
  const handle = await page.waitForFunction(({ col, row }) => {
    const host = document.querySelector("#sheetHost");
    const bounds = host.getBoundingClientRect();
    const x = document.querySelector(`.column-header[data-col="${col}"]`)?.getBoundingClientRect();
    const y = document.querySelector(`.row-header[data-row="${row}"]`)?.getBoundingClientRect();
    if (!x?.width || !y?.height) return null;
    const dx = Math.max(0, x.right - bounds.right + 12) + Math.min(0, x.left - bounds.left - 48);
    const dy = Math.max(0, y.bottom - bounds.bottom + 12) + Math.min(0, y.top - bounds.top - 24);
    const left = host.scrollLeft;
    const top = host.scrollTop;
    if (dx) host.scrollLeft += dx;
    if (dy) host.scrollTop += dy;
    if (host.scrollLeft !== left || host.scrollTop !== top) return null;
    return { x: x.x, y: y.y, width: x.width, height: y.height };
  }, { col, row }, { timeout: 5000 });
  const box = await handle.jsonValue();
  await handle.dispose();
  return box;
}

export async function clickSheetCell(page, address, options = {}) {
  const node = page.locator(`.sheet-cell[data-address="${address}"]`);
  if (await node.isVisible()) return node.click(options);
  const box = await gridCellBox(page, address);
  const { modifiers = [], ...click } = options;
  for (const key of modifiers) await page.keyboard.down(key);
  try {
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, click);
  } finally {
    for (const key of modifiers.slice().reverse()) await page.keyboard.up(key);
  }
}
