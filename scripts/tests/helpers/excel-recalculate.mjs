import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { access, mkdtemp, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { inspect, saved } from "./excel-editor.mjs";

async function executable() {
  if (process.env.SOFFICE) return process.env.SOFFICE;
  const mac = "/Applications/LibreOffice.app/Contents/MacOS/soffice";
  if (
    process.platform === "darwin" &&
    (await access(mac).then(
      () => true,
      () => false,
    ))
  )
    return mac;
  return "soffice";
}

// Use a separate process and user profile. Never open the original file,
// never rely on workbook calcMode or a cached result from CWS.
export async function recalculate(cases) {
  const dir = await mkdtemp(join(tmpdir(), "cws-recalc-"));
  const out = join(dir, "out");
  try {
    await mkdir(out);
    const files = [];
    for (const [i, { zip, values }] of cases.entries()) {
      // Clear every sheet. A cached precedent on a second sheet would
      // otherwise hide stale table bindings in a cross-sheet calculation.
      for (const part of zip.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
        const xml = await part.async("text");
        zip.file(part.name, xml.replace(/(<\/f>\s*)<v\b[^>]*>[^<]*<\/v>/g, "$1"));
      }
      // With manual calculation, Calc can write zeroes for every missing
      // result. Only the disposable copy should recalculate on opening.
      const workbook = await zip.file("xl/workbook.xml").async("text");
      zip.file("xl/workbook.xml", workbook.replace(
        /(<(?:[\w.-]+:)?calcPr\b[^>]*?\bcalcMode\s*=\s*)["']manual["']/g, '$1"auto"',
      ));
      const bytes = await zip.generateAsync({ type: "nodebuffer" });
      const { cells } = await inspect(bytes);
      for (const a of Object.keys(values)) {
        assert.ok(cells[a].f, a);
        assert.equal(cells[a].v, undefined, a + " should have no cached value");
      }
      const file = i + ".xlsx";
      files.push(file);
      await writeFile(join(dir, file), bytes);
    }
    await promisify(execFile)(
      await executable(),
      [
        "-env:UserInstallation=" + pathToFileURL(join(dir, "profile")).href,
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        out,
        ...files,
      ],
      { cwd: dir, timeout: 90000 },
    );
    for (const [i, { values, verify }] of cases.entries()) {
      const { cells } = await inspect(await readFile(join(out, files[i])));
      for (const [a, want] of Object.entries(values)) saved(cells, a, want);
      if (verify) await verify(cells);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}
