import { cell, tick } from "./excel-object-scenarios.mjs";

export async function draw(p, address, tool = "pen", span = false) {
  await p.click('[data-ribbon-tab="draw"]');
  await p.click('[data-ribbon-command="draw-' + tool + '"]');
  const { x, y } = await p.locator(cell(address)).first().boundingBox();
  await p.mouse.move(x + 8, y + 5);
  await p.mouse.down();
  await p.mouse.move(x + 26, y + 13, { steps: 5 });
  await p.mouse.move(x + (span ? 115 : 42), y + (span ? 39 : 6), { steps: 4 });
  await p.mouse.up();
  await p.click('[data-ribbon-command="draw-select"]');
  await p.click('[data-ribbon-tab="home"]');
  await tick(p);
}

export async function offset(p, address, index = 0) {
  const target = await p.locator(cell(address)).first().boundingBox();
  const ink = await p.locator(".sheet-ink-stroke").nth(index).boundingBox();
  return [ink.x - target.x, ink.y - target.y, ink.width, ink.height].map(Math.round);
}
