/* Canvas と SVG は同じ scene 座標、余白、書体、文字サイズの初期値を使う。 */
const graphemes = typeof Intl.Segmenter === "function"
  ? new Intl.Segmenter("ja", { granularity: "grapheme" })
  : null;

function characters(text) {
  return graphemes ? Array.from(graphemes.segment(text), (part) => part.segment) : Array.from(text);
}

function color(value, fallback) {
  return /^#[0-9a-f]{6}$/i.test(value) ? value : fallback;
}

function textRuns(el, textFor, fontFor) {
  const font = fontFor(el);
  const text = el.binding ? textFor(el.binding) : el.text;
  const paragraphs = el.binding || !el.paragraphs?.length
    ? [{ align: el.align, runs: [{ ...el, text }] }]
    : el.paragraphs;
  return {
    text,
    paragraphs: paragraphs.map(({ align, runs }) => ({
      align,
      runs: runs.map((run) => ({
        text: run.text,
        family: font?.family || run.fontFamily || el.fontFamily || "sans-serif",
        weight: font?.weight ?? (run.bold ? 700 : 400),
        size: run.fontSize || el.fontSize || 18,
        color: color(run.color, color(el.color, "#222")),
      })),
    })),
  };
}

const fontSpec = (run, size) => run.weight + " " + size + "px " + run.family;
const minFitSize = (size) => Math.min(10, size);

/* App の @font-face を実際の文字で読み込み、計測と各フレームで同じ書体を使う。 */
async function loadFonts(textBoxes) {
  if (!document.fonts) return;
  const samples = new Map();
  for (const { paragraphs } of textBoxes.values()) {
    for (const { runs } of paragraphs) {
      for (const run of runs) {
        const spec = fontSpec(run, 16);
        if (!samples.has(spec)) samples.set(spec, new Set());
        for (const ch of run.text) samples.get(spec).add(ch);
      }
    }
  }
  await Promise.allSettled(Array.from(samples, ([spec, sample]) =>
    document.fonts.load(spec, Array.from(sample).join("") || "あ")));
}

/* 欧文の単語をまとめ、和文は文字の間で折り返す。長い単語も枠内で分割する。 */
function wrapParagraph(ctx, paragraph, width, fitted, scale, lineHeight) {
  const lines = [];
  let pieces = [], lineWidth = 0;
  function finishLine() {
    const above = Math.max(fitted * lineHeight / 2, ...pieces.map((piece) => piece.above));
    const below = Math.max(fitted * lineHeight - above, ...pieces.map((piece) => piece.below));
    lines.push({ pieces, width: lineWidth, above, height: above + below });
    pieces = [];
    lineWidth = 0;
  }

  for (const run of paragraph.runs) {
    const size = Math.max(minFitSize(run.size), run.size * scale);
    const font = fontSpec(run, size);
    ctx.font = font;
    const metrics = ctx.measureText("あMg");
    const ascent = metrics.fontBoundingBoxAscent ?? size * 0.8;
    const descent = metrics.fontBoundingBoxDescent ?? size * 0.2;
    const leading = (size * lineHeight - ascent - descent) / 2;

    function append(text) {
      const last = pieces.at(-1);
      if (last?.run === run) {
        const combined = last.text + text;
        const combinedWidth = ctx.measureText(combined).width;
        if (lineWidth - last.width + combinedWidth > width) return false;
        lineWidth += combinedWidth - last.width;
        last.text = combined;
        last.width = combinedWidth;
        return true;
      }
      const measured = ctx.measureText(text).width;
      if (lineWidth + measured > width) return false;
      pieces.push({ text, width: measured, run, font, above: ascent + leading, below: descent + leading });
      lineWidth += measured;
      return true;
    }

    const tokens = run.text.match(/\r\n|[\r\n\v]|[\p{Script=Latin}\p{N}'’]+|[^\p{Script=Latin}\p{N}'’\r\n\v]+/gu) || [];
    for (const token of tokens) {
      if (/^[\r\n\v]/.test(token)) {
        finishLine();
        continue;
      }
      if (/^[\p{Script=Latin}\p{N}'’]/u.test(token)) {
        if (append(token)) continue;
        if (pieces.length) finishLine();
        if (append(token)) continue;
      }
      for (const ch of characters(token)) {
        if (append(ch)) continue;
        if (pieces.length) finishLine();
        // Keep even a glyph wider than the entire box.
        if (!append(ch)) {
          lineWidth = ctx.measureText(ch).width;
          pieces.push({ text: ch, width: lineWidth, run, font, above: ascent + leading, below: descent + leading });
        }
      }
    }
  }
  finishLine();
  return lines;
}

function layoutText(ctx, el, { text, paragraphs }, { fitSize, lineHeight }) {
  const m = el.margins || { l: 2, r: 2, t: 1, b: 1 };
  const width = Math.max(el.w - m.l - m.r, 1);
  const height = Math.max(el.h - m.t - m.b, 1);
  const base = el.fontSize || 18;
  const minBase = minFitSize(base);
  const minScale = Math.min(minBase / base, ...paragraphs.flatMap(({ runs }) =>
    runs.map(({ size }) => minFitSize(size) / size)));
  let scale = Math.max(minBase, fitSize(width, height, text, base, lineHeight)) / base;

  for (let pass = 0; ; pass++) {
    const fitted = Math.max(minBase, base * scale);
    let y = el.y + m.t;
    const lines = [];
    for (const para of paragraphs) {
      for (const line of wrapParagraph(ctx, para, width, fitted, scale, lineHeight)) {
        const remaining = width - line.width;
        const offset = para.align === "center" ? remaining / 2 : para.align === "right" ? remaining : 0;
        lines.push({ ...line, x: el.x + m.l + offset, y: y + line.above });
        y += line.height;
      }
    }
    if (y <= el.y + m.t + height + 1 || pass === 12 || scale <= minScale) return lines;
    scale = Math.max(minScale, scale * 0.96);
  }
}

function drawShape(ctx, el) {
  const { x, y, w, h } = el;
  ctx.beginPath();
  if (el.kind === "line") {
    ctx.moveTo(x, y);
    ctx.lineTo(x + w, y + h);
    ctx.strokeStyle = color(el.line, "#999999");
    ctx.lineWidth = el.lineWidth || 1.5;
    ctx.stroke();
    return;
  }
  if (el.kind === "ellipse") {
    ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, 2 * Math.PI);
  } else if (el.kind === "roundRect") {
    ctx.roundRect(x, y, Math.max(w, 0.5), Math.max(h, 0.5), 10);
  } else {
    ctx.rect(x, y, Math.max(w, 0.5), Math.max(h, 0.5));
  }
  if (color(el.fill)) {
    ctx.fillStyle = el.fill;
    ctx.fill();
  }
  if (color(el.line)) {
    ctx.strokeStyle = el.line;
    ctx.lineWidth = el.lineWidth || 1;
    ctx.stroke();
  }
}

function drawText(ctx, el, lines) {
  if (el.fill) drawShape(ctx, el);
  ctx.textAlign = "left";
  ctx.textBaseline = "alphabetic";
  for (const { pieces, x, y } of lines) {
    let left = x;
    for (const piece of pieces) {
      ctx.font = piece.font;
      ctx.fillStyle = piece.run.color;
      ctx.fillText(piece.text, left, y);
      left += piece.width;
    }
  }
}

export const IMAGE_DECODE_MESSAGE = "スライドの画像を読み込めなかったため、書き出しを中止しました。プレビューを更新してから、もう一度お試しください。";

/* requireImages: 1 枚でもデコードできない画像があれば、描かずに捨てるのではなく例外にする(PDF / PNG 書き出し用) */
export async function createCanvasRenderer(scene, options, { requireImages = false } = {}) {
  const textBoxes = new Map();
  const images = new Map();
  for (const slide of scene.slides) {
    for (const el of slide.elements) {
      if (el.kind === "image" && !images.has(el.src)) {
        const image = new Image();
        image.src = el.src;
        images.set(el.src, image);
      }
      if (el.kind === "text") textBoxes.set(el, textRuns(el, options.textFor, options.fontFor));
    }
  }
  // 既定(動画)では壊れた画像が 1 枚あっても書き出し全体は止めず、デコードできなかった画像は描かない。
  // requireImages のときは、画像の欠けたスライドを保存しないよう例外にする
  const sources = Array.from(images.keys());
  const [, decoded] = await Promise.all([
    loadFonts(textBoxes),
    Promise.allSettled(Array.from(images.values(), (image) => image.decode())),
  ]);
  const broken = sources.filter((src, i) => decoded[i].status === "rejected" || !(images.get(src).naturalWidth > 0));
  if (requireImages && broken.length) {
    const error = new Error("image decode failed: " + broken.length + " image(s)");
    error.userMessage = IMAGE_DECODE_MESSAGE;
    throw error;
  }
  decoded.forEach((result, i) => { if (result.status === "rejected") images.delete(sources[i]); });
  const measure = document.createElement("canvas").getContext("2d");
  const layouts = new Map();
  for (const [el, box] of textBoxes) layouts.set(el, layoutText(measure, el, box, options));

  return function drawSlide(ctx, index, opacities) {
    const slide = scene.slides[index];
    ctx.save();
    ctx.scale(ctx.canvas.width / scene.width, ctx.canvas.height / scene.height);
    ctx.fillStyle = color(slide.background, "#ffffff");
    ctx.fillRect(0, 0, scene.width, scene.height);
    for (const el of slide.elements) {
      const opacity = opacities[el.anim] ?? 1;
      if (!opacity) continue;
      ctx.save();
      ctx.globalAlpha = opacity;
      if (el.rotation && el.kind !== "line") {
        const cx = el.x + el.w / 2, cy = el.y + el.h / 2;
        ctx.translate(cx, cy);
        ctx.rotate(el.rotation * Math.PI / 180);
        ctx.translate(-cx, -cy);
      }
      if (el.kind === "text") drawText(ctx, el, layouts.get(el));
      else if (el.kind === "image") {
        const img = images.get(el.src);
        if (img && img.complete && img.naturalWidth > 0) ctx.drawImage(img, el.x, el.y, el.w, el.h);
      }
      else drawShape(ctx, el);
      ctx.restore();
    }
    ctx.restore();
  };
}
