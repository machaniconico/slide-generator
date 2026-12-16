import { createCanvasRenderer } from "./canvas_renderer.js";

const { autoSchedule, groupIds, opacitiesAt, scheduleEnd, scheduleFor, slideTransition } = globalThis.AnimTimeline;
const FPS = 30;
const WEBM_TYPES = ["video/webm;codecs=vp8", "video/webm;codecs=vp9", "video/webm"];
const UNSUPPORTED = "このブラウザーでは動画を書き出せません。最新版の Chrome または Edge でお試しください。";
// 発表モードの ease と上方向プッシュに合わせる。
const TRANSITION_CURVES = { fade: [0.25, 0.1, 0.25, 1], "push-up": [0.2, 0.7, 0.2, 1] };

function webmType() {
  if (!globalThis.MediaRecorder || !HTMLCanvasElement.prototype.captureStream) return null;
  return WEBM_TYPES.find((type) => MediaRecorder.isTypeSupported(type)) || null;
}

async function mp4Config(width, height) {
  if (!globalThis.VideoEncoder || !globalThis.VideoFrame) return null;
  const bitrate = Math.round(5_000_000 * width * height / (1280 * 720));
  const base = { codec: "avc1.42002a", width, height, bitrate, framerate: FPS, avc: { format: "avc" } };
  for (const hardwareAcceleration of ["prefer-software", "no-preference"]) {
    const config = { ...base, hardwareAcceleration };
    try {
      if ((await VideoEncoder.isConfigSupported(config)).supported) return config;
    } catch {
      // Try the next encoder preference, then the WebM recorder.
    }
  }
  return null;
}

function abortable(promise, signal) {
  signal.throwIfAborted();
  return new Promise((resolve, reject) => {
    const abort = () => reject(signal.reason);
    signal.addEventListener("abort", abort, { once: true });
    promise.then(resolve, reject).finally(() => signal.removeEventListener("abort", abort));
  });
}

function transitionProgress({ type, duration }, time) {
  if (time === 0) return 0;
  const [x1, y1, x2, y2] = TRANSITION_CURVES[type];
  const cubic = (t, a, b) => 3 * (1 - t) ** 2 * t * a + 3 * (1 - t) * t ** 2 * b + t ** 3;
  const x = time / duration;
  let low = 0, high = 1;
  for (let i = 0; i < 16; i++) {
    const mid = (low + high) / 2;
    if (cubic(mid, x1, x2) < x) low = mid;
    else high = mid;
  }
  return cubic((low + high) / 2, y1, y2);
}

function framePainter(canvas, scene, drawSlide, preset, slideMs, reduced) {
  const ctx = canvas.getContext("2d", { alpha: false });
  const { width, height } = canvas;
  const reveal = preset === "standard" || preset === "presenter";
  const slides = scene.slides.map((slide, i) => {
    const groups = reveal ? groupIds(slide) : [];
    const schedule = scheduleFor(groups, autoSchedule(groups, reduced));
    const transition = slideTransition(i === 0 ? "none" : preset, Boolean(slide.divider), reduced);
    return { schedule, end: scheduleEnd(schedule), transition };
  });
  // 直前のページと現在のページを保持し、静止中は描画済みの内容を再利用する。
  const layers = Array.from({ length: 2 }, () => {
    const buffer = document.createElement("canvas");
    buffer.width = width;
    buffer.height = height;
    return { ctx: buffer.getContext("2d", { alpha: false }), index: -1, time: -1 };
  });
  function layerAt(index, time) {
    const layer = layers[index % 2];
    const { schedule, end } = slides[index];
    const revealTime = Math.min(time, end);
    if (layer.index !== index || layer.time !== revealTime) {
      drawSlide(layer.ctx, index, opacitiesAt(schedule, revealTime));
      layer.index = index;
      layer.time = revealTime;
    }
    return layer.ctx.canvas;
  }
  return (ms) => {
    const index = Math.floor(ms / slideMs);
    const time = ms - index * slideMs;
    const current = layerAt(index, time);
    const tr = slides[index].transition;
    if (time >= tr.duration) {
      ctx.drawImage(current, 0, 0);
      return;
    }
    const old = layerAt(index - 1, slideMs);
    const progress = transitionProgress(tr, time);
    if (tr.type === "push-up") {
      const y = Math.round(height * progress);
      ctx.drawImage(old, 0, -y);
      ctx.drawImage(current, 0, height - y);
    } else {
      ctx.drawImage(old, 0, 0);
      ctx.globalAlpha = progress;
      ctx.drawImage(current, 0, 0);
      ctx.globalAlpha = 1;
    }
  };
}

async function encodeMp4(canvas, paint, config, totalMs, signal, onProgress) {
  const { ArrayBufferTarget, Muxer } = await abortable(import("./vendor/mp4-muxer-5.2.2.js"), signal);
  const target = new ArrayBufferTarget();
  const muxer = new Muxer({
    target,
    video: { codec: "avc", width: config.width, height: config.height, frameRate: FPS },
    fastStart: "in-memory",
  });
  let failure;
  const encoder = new VideoEncoder({
    output(chunk, metadata) {
      try { muxer.addVideoChunk(chunk, metadata); }
      catch (error) { failure = error; }
    },
    error(error) { failure = error; },
  });

  const totalFrames = Math.round(totalMs * FPS / 1000);
  const timestampAt = (i) => Math.round(i * 1_000_000 / FPS);
  try {
    encoder.configure(config);
    for (let i = 0; i < totalFrames; i++) {
      if (i % 4 === 0) {
        onProgress(i / totalFrames);
        await new Promise((resolve) => setTimeout(resolve, 0));
      }
      while (encoder.encodeQueueSize > 8 && !failure && !signal.aborted) {
        await new Promise((resolve) => setTimeout(resolve, 4));
      }
      signal.throwIfAborted();
      if (failure) throw failure;
      paint(i * 1000 / FPS);
      const timestamp = timestampAt(i);
      const frame = new VideoFrame(canvas, { timestamp, duration: timestampAt(i + 1) - timestamp });
      try { encoder.encode(frame, { keyFrame: i % (2 * FPS) === 0 }); }
      finally { frame.close(); }
    }
    await abortable(encoder.flush(), signal);
    if (failure) throw failure;
    muxer.finalize();
    return new Blob([target.buffer], { type: "video/mp4" });
  } finally {
    if (encoder.state !== "closed") encoder.close();
  }
}

async function recordWebm(canvas, paint, mimeType, totalMs, signal, onProgress) {
  signal.throwIfAborted();
  const stream = canvas.captureStream(FPS);
  let recorder;
  let raf;
  let abort;
  try {
    recorder = new MediaRecorder(stream, { mimeType });
    const chunks = [];
    const blob = await new Promise((resolve, reject) => {
      let reachedEnd = false;
      abort = () => reject(signal.reason);
      signal.addEventListener("abort", abort, { once: true });
      recorder.ondataavailable = ({ data }) => { if (data.size) chunks.push(data); };
      recorder.onstop = () => {
        if (reachedEnd) resolve(new Blob(chunks, { type: recorder.mimeType }));
        else reject(new Error("recording stopped early"));
      };
      recorder.onerror = (event) => reject(event.error);
      const tick = () => {
        try {
          const elapsed = performance.now() - start;
          if (elapsed >= totalMs) {
            reachedEnd = true;
            recorder.stop();
            return;
          }
          paint(elapsed);
          onProgress(elapsed / totalMs);
          raf = requestAnimationFrame(tick);
        } catch (error) { reject(error); }
      };
      recorder.start();
      paint(0);
      const start = performance.now();
      raf = requestAnimationFrame(tick);
    });
    if (!blob.size) throw new Error("empty recording");
    return blob;
  } finally {
    if (abort) signal.removeEventListener("abort", abort);
    cancelAnimationFrame(raf);
    try {
      if (recorder) {
        recorder.ondataavailable = recorder.onstop = recorder.onerror = null;
        if (recorder.state !== "inactive") recorder.stop();
      }
    } finally {
      stream.getTracks().forEach((track) => track.stop());
    }
  }
}

async function exportVideo(source, { width, height, seconds }, { signal, onFormat, onProgress }) {
  onFormat("準備中");
  const [scene, config] = await abortable(Promise.all([
    source.loadScene(source.templateId, source.design),
    mp4Config(width, height),
  ]), signal);
  const webm = webmType();
  if (!config && !webm) throw new Error(UNSUPPORTED);
  const slideMs = seconds * 1000;
  const totalMs = scene.slides.length * slideMs;
  const drawSlide = await abortable(createCanvasRenderer(scene, source), signal);
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const reduced = Boolean(window.matchMedia?.("(prefers-reduced-motion: reduce)").matches);
  const paint = framePainter(canvas, scene, drawSlide, source.design.animation, slideMs, reduced);

  if (config) {
    onFormat("MP4");
    try {
      return await encodeMp4(canvas, paint, config, totalMs, signal, onProgress);
    } catch (error) {
      signal.throwIfAborted();
      if (!webm) throw error;
      onProgress(0);
    }
  }
  onFormat("WebM");
  return recordWebm(canvas, paint, webm, totalMs, signal, onProgress);
}

function filename(title, blob) {
  const maxTitleBytes = 240;
  let safeTitle = title.replace(/[\p{Bidi_Control}\p{Cc}]/gu, "")
    .replace(/[<>:"/\\|?*]/g, "_").replace(/^[.\s]+|[.\s]+$/gu, "");
  const { read } = new TextEncoder().encodeInto(safeTitle, new Uint8Array(maxTitleBytes));
  safeTitle = safeTitle.slice(0, read).replace(/[.\s]+$/u, "");
  if (/^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|CONIN\$|CONOUT\$) *(?:\.|$)/i.test(safeTitle)) {
    safeTitle = "_" + safeTitle;
  }
  return (safeTitle || "スライド") + (blob.type === "video/mp4" ? ".mp4" : ".webm");
}

export function createVideoExporter({ dialog, getSource, download }) {
  const form = dialog.querySelector("form");
  const resolution = form.elements.resolution;
  const seconds = form.elements.seconds;
  const format = dialog.querySelector("#video-format");
  const progress = dialog.querySelector("#video-progress");
  const status = dialog.querySelector("#video-status");
  const start = dialog.querySelector("#video-start");
  const cancel = dialog.querySelector("#video-cancel");
  let active = null;
  let formatCheck = 0;

  async function showFormat() {
    const check = ++formatCheck;
    const [width, height] = resolution.value.split("x").map(Number);
    format.textContent = "確認中";
    start.disabled = true;
    const config = await mp4Config(width, height);
    if (check !== formatCheck || active || !dialog.open) return;
    const supportsWebm = webmType();
    format.textContent = config ? "MP4" : supportsWebm ? "WebM" : "利用できません";
    status.textContent = config || supportsWebm ? "" : UNSUPPORTED;
    start.disabled = !config && !supportsWebm;
  }

  function setBusy(busy) {
    resolution.disabled = seconds.disabled = start.disabled = busy;
    cancel.textContent = busy ? "中止" : "閉じる";
  }

  resolution.addEventListener("change", showFormat);
  cancel.addEventListener("click", () => {
    if (active) active.abort();
    else dialog.close();
  });
  dialog.addEventListener("cancel", (event) => {
    if (!active) return;
    event.preventDefault();
    active.abort();
  });
  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (active || start.disabled) return;
    const [width, height] = resolution.value.split("x").map(Number);
    const controller = new AbortController();
    const { signal } = controller;
    active = controller;
    setBusy(true);
    cancel.focus();
    progress.value = 0;
    status.textContent = "動画を準備しています…";

    try {
      const source = await abortable(getSource(), signal);
      if (!source) throw new Error("no slides to export");
      const blob = await exportVideo(source, { width, height, seconds: Number(seconds.value) }, {
        signal,
        onFormat(value) {
          format.textContent = value;
          if (value === "MP4") status.textContent = "MP4 を作成しています…";
          if (value === "WebM") status.textContent = "WebM を録画しています。このタブを前面に表示したままお待ちください。";
        },
        onProgress(value) { progress.value = value; },
      });
      signal.throwIfAborted();
      download(blob, filename(source.title, blob));
      progress.value = 1;
      status.textContent = "動画のダウンロードを開始しました。";
    } catch (error) {
      progress.value = 0;
      status.textContent = signal.aborted ? "動画の書き出しを中止しました。"
        : error.message === UNSUPPORTED ? UNSUPPORTED
        : error.userMessage ? error.userMessage
        : "動画を書き出せませんでした。少し待ってからもう一度お試しください。";
    } finally {
      active = null;
      setBusy(false);
    }
  });

  return function open() {
    if (dialog.open) return;
    progress.value = 0;
    status.textContent = "";
    dialog.showModal();
    showFormat();
  };
}
