import { graphemes } from "../../workbook-runtime-state.js";
import { measuredLineRanges, sliceStyledLine } from "./text-wrap.js";

export function languageFallback(name) {
  const n = name.normalize("NFKC").toLowerCase().replaceAll(" ", "");
  if (/^(宋体|新宋体|simsun|nsimsun|仿宋|fangsong|楷体|kaiti|st宋体|stsong|华文宋体|songtisc)/.test(n))
    return [name, "SimSun", "Songti SC", "Noto Serif CJK SC", "STSong"];
  if (/^(微软雅黑|microsoftyahei|黑体|simhei|等线|dengxian|pingfangsc|思源黑体)/.test(n))
    return [name, "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Noto Sans SC"];
  if (/明朝|mincho/.test(n)) return [name, "Yu Mincho", "Hiragino Mincho ProN", "Noto Serif CJK JP"];
  if (/ゴシック|gothic|meiryo|メイリオ/.test(n))
    return [name, "Yu Gothic", "Meiryo", "Hiragino Sans", "Noto Sans CJK JP"];
  if (/mingliu|細明體|正黑體/.test(n)) return [name, "Microsoft JhengHei", "PingFang TC", "Noto Sans CJK TC"];
  return [name];
}
export function fitCell(context, text, css, cell, width, height, size, font) {
  if (!cell?.excelTextAlignment?.shrinkToFit || css.whiteSpace === "pre-wrap" || !text || css.textRotation)
    return 1;
  context.save();
  context.font = font;
  const lines = String(text).split(/\r?\n/);
  let extent = 0;
  let block = size * lines.length;
  const runs = cell.richText;
  if (runs?.length && runs.map(r => r.text).join("") === text) {
    let offset = 0;
    block = 0;
    for (const line of lines) {
      let lineSize = size, advance = 0;
      for (const part of sliceStyledLine(runs, offset, offset + line.length)) {
        const style = { ...css, ...part.css };
        const px = parseFloat(style.fontSize) * (/pt$/i.test(style.fontSize) ? 96/72 : 1) || size;
        lineSize = Math.max(lineSize, px);
        context.font = [style.fontStyle || "normal",style.fontWeight || "normal",px+"px",style.fontFamily || "sans-serif"].join(" ");
        advance += context.measureText(part.text).width;
      }
      extent = Math.max(extent,advance);
      block += lineSize;
      offset += line.length + 1;
    }
  } else for (const line of lines) extent = Math.max(extent, context.measureText(line).width);
  context.restore();
  return Math.min(
    1,
    Math.max(
      1 / size,
      Math.min((width - 6) / Math.max(1, extent), (height - 2) / Math.max(1, block * 1.2)),
    ),
  );
}
export const verticalText = (style) =>
  ["eaVert", "vert", "vert270", "mongolianVert", "wordArtVert", "wordArtVertRtl"].includes(style?.vertical);
const spacing = (sp, size) => (sp?.pt != null ? (sp.pt * 96) / 72 : (sp?.em || 0) * size);
export function textFit(shape, w, h) {
  const layout = shape.textLayout;
  if (!layout || !shape.text || !["grow", "shrink"].includes(layout.fit))
    return { width: w, height: h, scale: 1 };
  const vertical = verticalText(layout),
    margin = shape.textMargin || {};
  const mx = (margin.left || 0) + (margin.right || 0),
    my = (margin.top || 0) + (margin.bottom || 0);
  const ctx = document.createElement("canvas").getContext("2d");
  const runs = shape.textRuns?.length ? shape.textRuns : [{ text: shape.text }];
  const text = runs
    .map((r) => r.text)
    .join("")
    .replace(/\r\n?/g, "\n");
  let offset = 0;
  const lines = text.split("\n").map((line) => {
    const parts = sliceStyledLine(runs, offset, offset + line.length);
    offset += line.length + 1;
    return { line, parts };
  });
  const space = Math.max(1, vertical ? h - my : w - mx);
  const limit = Math.max(1, vertical ? w - mx : h - my);
  const sizeOf = (run) => Math.max(1, ((run.fontSize || shape.textFontSize || 11) * 96) / 72);
  const size = sizeOf({});
  function measure(scale) {
    let inline = 0,
      block = 0;
    lines.forEach(({ line, parts }, i) => {
      const p = layout.paragraphs?.[i] || {};
      const inset =
        Math.max(0, Number(p.left) || 0) +
        Math.max(0, Number(p.right) || 0) +
        Math.max(0, Number(p.indent) || 0);
      const width = (start, end) =>
        sliceStyledLine(parts, start, end).reduce((sum, run) => {
          const px = sizeOf(run);
          ctx.font =
            ((run.italic ?? shape.textItalic) ? "italic " : "") +
            ((run.bold ?? shape.textBold) ? "bold " : "") +
            px +
            "px " +
            (run.fontFamily || shape.textFontFamily || "sans-serif");
          return sum + (vertical ? Array.from(graphemes?.segment(run.text) ?? run.text).length * px : ctx.measureText(run.text).width);
        }, 0);
      const ranges =
        layout.wrap === false
          ? [[0, line.length]]
          : measuredLineRanges(line, Math.max(1, space / scale - inset), width);
      for (const [a, b] of ranges) {
        inline = Math.max(inline, inset + width(a, b));
        const lineSize = sliceStyledLine(parts, a, b).reduce((max, r) => Math.max(max, sizeOf(r)), size);
        block += spacing(p.line, lineSize) || lineSize * 1.22;
      }
      block += spacing(p.before, size) + spacing(p.after, size);
    });
    return { inline: inline * scale, block: block * scale };
  }
  if (layout.fit === "grow") {
    const { inline, block } = measure(1);
    return {
      width: Math.max(w, Math.ceil((vertical ? block : inline) + mx)),
      height: Math.max(h, Math.ceil((vertical ? inline : block) + my)),
      scale: 1,
    };
  }
  let lo = 0.05,
    hi = Math.min(1, layout.scale || 1);
  for (let i = 0; i < 12; i++) {
    const m = i === 0 ? hi : (lo + hi) / 2;
    const { inline, block } = measure(m);
    if (inline <= space + 0.01 && block <= limit + 0.01) {
      lo = m;
      if (i === 0) break;
    } else hi = m;
  }
  return { width: w, height: h, scale: lo };
}
export function paragraphHtml(content, layout) {
  if (!layout?.paragraphs?.length) return content;
  return content
    .split("<br>")
    .map((s, i) => {
      const p = layout.paragraphs[i] || {},
        styles = [];
      for (const [key, css] of [
        ["before", "margin-block-start"],
        ["after", "margin-block-end"],
        ["line", "line-height"],
      ]) {
        const v = p[key];
        if (v) styles.push(css + ":" + (v.pt != null ? Number(v.pt) + "pt" : Number(v.em) + "em"));
      }
      if (p.left) styles.push("padding-inline-start:" + Number(p.left) + "px");
      if (p.right) styles.push("padding-inline-end:" + Number(p.right) + "px");
      if (p.indent) styles.push("text-indent:" + Number(p.indent) + "px");
      const marker = bulletLabel(layout.paragraphs, i);
      if (marker)
        s =
          '<span class="sheet-shape-bullet" style="display:inline-block;text-indent:0;min-inline-size:' +
          Math.max(0, -Number(p.indent || 0)) +
          'px">' +
          marker.replaceAll("&", "&amp;").replaceAll("<", "&lt;") +
          "</span>" +
          s;
      const align = { ctr: "center", l: "left", r: "right", just: "justify" }[p.align];
      if (align) styles.push("text-align:" + align);
      return '<div style="' + styles.join(";") + '">' + (s || "&#8203;") + "</div>";
    })
    .join("");
}

function bulletLabel(paragraphs, index) {
  const { bullet, numbering, startAt, level } = paragraphs[index] || {};
  if (!numbering) return String(bullet || "");
  let count = Number(startAt) || 1;
  if (!startAt)
    for (let i = index - 1; i >= 0; i--) {
      const prev = paragraphs[i];
      if (prev.level > level) continue;
      if (prev.level !== level || prev.numbering !== numbering) break;
      count++;
      if (prev.startAt) {
        count += Number(prev.startAt) - 1;
        break;
      }
    }
  let label = String(count);
  if (/^alpha/.test(numbering)) {
    label = "";
    while (count > 0) {
      count--;
      label = String.fromCharCode(65 + (count % 26)) + label;
      count = Math.floor(count / 26);
    }
    if (numbering.includes("Lc")) label = label.toLowerCase();
  }
  return numbering.endsWith("ParenBoth")
    ? "(" + label + ")"
    : label + (numbering.endsWith("ParenR") ? ")" : numbering.endsWith("Plain") ? "" : ".");
}
