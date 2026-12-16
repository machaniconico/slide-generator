/* PDF / PNG(ZIP) 書き出し用に、scene を PNG の data URL へ描く。描画は動画書き出しと同じ canvas_renderer.js。 */
import { createCanvasRenderer } from "./canvas_renderer.js";

const PREFIX = "data:image/png;base64,";
const SIZES = [[1920, 1080], [1600, 900], [1280, 720]];
/* web_app.py の MAX_EXPORT_SLIDE_BYTES / MAX_EXPORT_TOTAL_BYTES と同じ */
const MAX_SLIDE_BYTES = 4 * 1024 * 1024;
const MAX_TOTAL_BYTES = 20 * 1024 * 1024;
const decodedBytes = (url) => Math.ceil((url.length - PREFIX.length) * 3 / 4);

export const TOO_LARGE_MESSAGE = "画像が大きすぎて書き出せません。写真や装飾の少ないテンプレートでお試しください。";

/* サーバーの上限に収まる一番大きい寸法で、全ページを描く */
export async function renderSlideImages(scene, source, onProgress) {
  // 画像(3D の KPI 背景など)を 1 枚でも読めなければ、欠けたスライドを保存せずに中止する(err.userMessage を表示)
  const drawSlide = await createCanvasRenderer(scene, source, { requireImages: true });
  const count = Math.min(scene.slides.length, 10);
  const canvas = document.createElement("canvas");
  for (const [width, height] of SIZES) {
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext("2d", { alpha: false });
    const slides = [];
    let total = 0;
    for (let i = 0; i < count; i++) {
      if (onProgress) onProgress(i + 1, count);
      await new Promise((resolve) => setTimeout(resolve, 0));   // ページの間で画面を更新する
      drawSlide(context, i, []);   // 不透明度の指定なし = 登場効果が終わった状態
      const url = canvas.toDataURL("image/png");
      if (!url.startsWith(PREFIX)) throw new Error("png encode failed");
      total += decodedBytes(url);
      if (decodedBytes(url) > MAX_SLIDE_BYTES || total > MAX_TOTAL_BYTES) break;
      slides.push(url);
    }
    if (slides.length === count) return { slides, width, height };
  }
  throw new Error(TOO_LARGE_MESSAGE);
}

/* Content-Disposition の filename*(UTF-8)を読む */
export function downloadName(header, fallback) {
  const match = /filename\*=UTF-8''([^;]+)/i.exec(header || "");
  if (!match) return fallback;
  try { return decodeURIComponent(match[1].trim()); } catch (e) { return fallback; }
}
