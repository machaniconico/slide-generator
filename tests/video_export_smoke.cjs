// SLIDE_APP_URL=... PLAYWRIGHT_MODULE=... node tests/video_export_smoke.cjs
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const { once } = require('node:events');
const fs = require('node:fs/promises');
const net = require('node:net');
const os = require('node:os');
const path = require('node:path');
const { setTimeout: delay } = require('node:timers/promises');

const root = path.join(__dirname, '..');
const template = '07_luxury_charcoal';
const scenePath = '/api/templates/' + template + '/scene';
const width = 640, height = 360;
const colors = ['#202022', '#813047', '#9b663a', '#d9a846', '#617439',
  '#316f53', '#368a8d', '#376096', '#6a4c89', '#bf81a2'];
const mark = (label) => console.log('PASS ' + label);

async function startServer() {
  const socket = net.createServer().listen(0, '127.0.0.1');
  await once(socket, 'listening');
  const port = socket.address().port;
  await new Promise((resolve, reject) => socket.close((error) => error ? reject(error) : resolve()));
  const base = 'http://127.0.0.1:' + port;
  const server = spawn(process.env.SLIDE_PYTHON || 'python3', ['web_app.py', '--port', String(port)], {
    cwd: root, stdio: ['ignore', 'ignore', 'pipe'],
  });
  let log = '';
  server.stderr.on('data', (chunk) => { log += chunk; });
  const exited = new Promise((resolve) => {
    server.once('exit', resolve);
    server.once('error', (error) => { log += error.message; resolve(); });
  });
  const stop = async () => {
    server.kill();
    await exited;
  };
  try {
    for (let i = 0; i < 100; i++) {
      if (await fetch(base).then((r) => r.ok).catch(() => false)) return { base, stop };
      await delay(100);
      if (server.exitCode !== null || !server.pid) break;
    }
    throw new Error('Flask startup failed\n' + log);
  } catch (error) {
    await stop();
    throw error;
  }
}

async function openExport(browser, base, disableWebCodecs) {
  const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, acceptDownloads: true });
  const errors = [];
  page.on('pageerror', (error) => errors.push(error.message));
  if (disableWebCodecs) await page.addInitScript(() => { window.VideoEncoder = undefined; });
  let scene;
  // 実際の scene を使い、ページ順の入れ替わりも検出できるよう背景色だけ区別する。
  await page.route('**' + scenePath + '*', async (route) => {
    // 配色変更の検査ではサーバーが生成した配色をそのまま使う。
    if (new URL(route.request().url()).searchParams.has('variant')) return route.fallback();
    const response = await route.fetch();
    scene = await response.json();
    assert.equal(scene.slides.length, colors.length);
    scene.slides.forEach((slide, i) => { slide.background = colors[i]; });
    // 区切りの判定がページ番号に依存しないことを確かめる。
    scene.slides[1].divider = true;
    scene.slides[2].divider = false;
    await route.fulfill({ response, json: scene });
  });
  await page.goto(base);
  const catalog = await (await fetch(base + '/api/templates')).json();
  await page.locator('.card').nth(catalog.templates.findIndex((t) => t.id === template)).click();
  await page.locator('[data-path="title_top"]').fill('動画テスト');
  await page.locator('[data-design-animation="presenter"]').click();
  await page.locator('details.advanced > summary').click();
  await page.locator('#style-select').selectOption('上品');
  await page.locator('#video-export').click();
  const resolution = page.locator('#video-dialog select[name="resolution"]');
  const seconds = page.locator('#video-dialog select[name="seconds"]');
  assert.equal(await resolution.inputValue(), '1280x720');
  assert.equal(await seconds.inputValue(), '5');
  // テスト向けの値を DOM に足し、本番の書き出しボタンから実行する。
  await resolution.evaluate((select) => select.add(new Option('640 × 360', '640x360')));
  await seconds.evaluate((select) => select.add(new Option('1秒', '1')));
  await resolution.selectOption('640x360');
  await seconds.selectOption('1');
  await page.waitForFunction(() => !document.querySelector('#video-start').disabled);
  return { page, scene, errors };
}

async function saveExport(page, out, label, afterStart) {
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 45_000 }),
    page.locator('#video-start').click().then(afterStart),
  ]);
  const ext = path.extname(download.suggestedFilename());
  assert.match(download.suggestedFilename(), /^動画テスト.*\.(mp4|webm)$/);
  const file = path.join(out, label + ext);
  await download.saveAs(file);
  return { ext, file, bytes: await fs.readFile(file) };
}

function probes(scene) {
  return scene.slides.map(({ elements }) => {
    for (let y = 8; y < height - 8; y += 8) {
      for (let x = 8; x < width - 8; x += 8) {
        const sx = x * scene.width / width, sy = y * scene.height / height;
        if (elements.every((el) =>
          sx < el.x - 12 || sy < el.y - 12 || sx > el.x + el.w + 12 || sy > el.y + el.h + 12)) {
          return { x, y };
        }
      }
    }
    throw new Error('No clean area to sample the slide background');
  });
}

async function inspect(page, scene, { ext, bytes }) {
  return page.evaluate(async ({ data, type, points, width, height }) => {
    const video = document.createElement('video');
    video.muted = true;
    video.preload = 'auto';
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    const url = URL.createObjectURL(new Blob([Uint8Array.from(atob(data), (c) => c.charCodeAt(0))], { type }));
    function waitFor(event) {
      return new Promise((resolve, reject) => {
        video.addEventListener(event, resolve, { once: true });
        video.onerror = () => reject(new Error(video.error.message));
      });
    }
    async function seek(time) {
      const sought = waitFor('seeked');
      video.currentTime = time;
      await sought;
    }
    function sampleAt({ x, y }) {
      const pixels = ctx.getImageData(x - 2, y - 2, 5, 5).data;
      return [0, 1, 2].map((channel) => {
        let sum = 0;
        for (let j = channel; j < pixels.length; j += 4) sum += pixels[j];
        return sum / 25;
      });
    }
    try {
      const loaded = waitFor('loadeddata');
      video.src = url;
      await loaded;
      // MediaRecorder の WebM に duration メタデータがない場合は末尾を認識させる。
      if (!Number.isFinite(video.duration)) await seek(1e6);
      const pixels = [];
      for (let i = 0; i < points.length; i++) {
        await seek(i + 0.5);
        ctx.drawImage(video, 0, 0);
        pixels.push(sampleAt(points[i]));
      }
      let push;
      if (type === 'video/mp4') {
        await seek(1.1);
        ctx.drawImage(video, 0, 0);
        // 左端には図形がないため、上下で移動中の背景色を比較できる。
        push = [sampleAt({ x: 8, y: 12 }), sampleAt({ x: 8, y: height - 12 })];
      }
      return { width: video.videoWidth, height: video.videoHeight, duration: video.duration, pixels, push };
    } finally {
      video.removeAttribute('src');
      video.load();
      URL.revokeObjectURL(url);
    }
  }, { data: bytes.toString('base64'), type: ext === '.mp4' ? 'video/mp4' : 'video/webm',
    points: probes(scene), width, height });
}

function lab(rgb) {
  const [r, g, b] = rgb.map((value) => {
    const s = value / 255;
    return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  const [x, y, z] = [
    (0.4124564 * r + 0.3575761 * g + 0.1804375 * b) / 0.95047,
    0.2126729 * r + 0.7151522 * g + 0.0721750 * b,
    (0.0193339 * r + 0.1191920 * g + 0.9503041 * b) / 1.08883,
  ].map((v) => v > (6 / 29) ** 3 ? Math.cbrt(v) : v / (3 * (6 / 29) ** 2) + 4 / 29);
  return [116 * y - 16, 500 * (x - y), 200 * (y - z)];
}

function backgroundDistance(pixel, slide) {
  const expected = slide.background.slice(1).match(/../g).map((hex) => parseInt(hex, 16));
  const target = lab(expected);
  return Math.hypot(...lab(pixel).map((v, j) => v - target[j]));
}

function checkPlayback(video, scene) {
  assert.equal(video.width, width);
  assert.equal(video.height, height);
  assert(Math.abs(video.duration - scene.slides.length) <= 0.5, 'duration: ' + video.duration);
  mark('(b) ' + video.width + '×' + video.height + ', ' + video.duration.toFixed(3) + ' s');
  const distances = video.pixels.map((pixel, i) => backgroundDistance(pixel, scene.slides[i]));
  const worst = Math.max(...distances);
  assert(worst < 6, 'background ΔE76 by slide: ' + distances.join(', '));
  mark('(c) all middle-frame backgrounds, max ΔE76 ' + worst.toFixed(2));
  const pushDistances = video.push.map((pixel, i) => backgroundDistance(pixel, scene.slides[i]));
  assert(pushDistances.every((distance) => distance < 6), 'divider push ΔE76: ' + pushDistances.join(', '));
  mark('divider flag triggers upward push on slide 2');
}

async function checkCanvasText(page) {
  const result = await page.evaluate(async () => {
    const { createCanvasRenderer } = await import('/static/canvas_renderer.js');
    const text = { kind: 'text', text: 'A\nA', fontFamily: 'sans-serif', align: 'left',
      fontSize: 18, margins: { l: 0, r: 0, t: 0, b: 0 }, x: 10, y: 10, w: 1, h: 2 };
    const mixed = { ...text, x: 50, w: 100, paragraphs: [{ align: 'left', runs: [
      { text: 'L', fontSize: 18 }, { text: 'S', fontSize: 8 },
    ] }] };
    const rotated = { ...text, text: 'R', x: 120, y: 30, w: 40, h: 20,
      fontSize: 8, rotation: 90 };
    const drawSlide = await createCanvasRenderer({
      width: 200, height: 100, slides: [{ elements: [text, mixed, rotated] }],
    }, { fontFor: () => null, fitSize: (_w, _h, _text, base) => Math.min(10, base), lineHeight: 1.25 });
    const canvas = document.createElement('canvas');
    canvas.width = 200;
    canvas.height = 100;
    const ctx = canvas.getContext('2d');
    const glyphs = [];
    const draw = ctx.fillText.bind(ctx);
    ctx.fillText = (label, x, y) => {
      const matrix = ctx.getTransform();
      glyphs.push({ label, size: parseFloat(ctx.font.match(/[\d.]+px/)[0]),
        center: matrix.transformPoint(new DOMPoint(140, 40)).toJSON(),
        right: matrix.transformPoint(new DOMPoint(150, 40)).toJSON() });
      draw(label, x, y);
    };
    drawSlide(ctx, 0, {});
    const pixels = ctx.getImageData(11, 12, 20, 30).data;
    return { glyphs, overflow: pixels.some((value, i) => i % 4 === 0 && value < 255) };
  });
  assert.deepEqual(result.glyphs.map(({ label, size }) => [label, size]),
    [['A', 10], ['A', 10], ['L', 10], ['S', 8], ['R', 8]]);
  assert(result.overflow, 'text is painted outside its narrow, short box');
  const rotation = result.glyphs.at(-1);
  assert.deepEqual([rotation.center.x, rotation.center.y], [140, 40]);
  assert.deepEqual([rotation.right.x, rotation.right.y], [140, 50]);
}

async function checkFilenames(page) {
  const cases = [
    ['. .あ\u202e\u2067\u200e\u0001\u007f\u009f\\/:*?"<>|. ', 'あ' + '_'.repeat(9)],
    ['cOn', '_cOn'],
    ['PRN .案', '_PRN .案'],
    ['AUX', '_AUX'],
    ['NUL.doc', '_NUL.doc'],
    ['COM1', '_COM1'],
    ['LPT².txt', '_LPT².txt'],
    ['.. \u202e', 'スライド'],
    ['あ'.repeat(79) + '😀' + '終'.repeat(100), 'あ'.repeat(79)],
  ];
  const names = await page.evaluate(async (titles) => {
    const { createVideoExporter } = await import('/static/video_export.js');
    const dialog = document.querySelector('#video-dialog').cloneNode(true);
    document.body.append(dialog);
    try {
      const form = dialog.querySelector('form');
      form.elements.resolution.add(new Option('640 × 360', '640x360', true, true));
      form.elements.seconds.add(new Option('1 frame', '0.034', true, true));
      const scene = { width: 640, height: 360, slides: [{ elements: [] }] };
      let title, name;
      const open = createVideoExporter({ dialog,
        getSource: () => Promise.resolve({ title, design: { animation: 'none' }, loadScene: () => scene }),
        download: (_blob, filename) => { name = filename; },
      });
      open();
      const start = dialog.querySelector('#video-start');
      const ready = async () => {
        for (let i = 0; start.disabled && i < 500; i++) {
          await new Promise((resolve) => setTimeout(resolve, 10));
        }
        if (start.disabled) throw new Error('Video export stayed busy');
      };
      await ready();
      const names = [];
      for (title of titles) {
        name = undefined;
        form.requestSubmit(start);
        await ready();
        names.push(name);
      }
      return names;
    } finally {
      dialog.remove();
    }
  }, cases.map(([title]) => title));
  for (const [i, [, expected]] of cases.entries()) {
    assert.match(names[i], /\.(mp4|webm)$/);
    assert.equal(names[i].replace(/\.(mp4|webm)$/, ''), expected);
    assert(Buffer.byteLength(names[i]) <= 245);
  }
}

async function checkCancel(page, freezeFrames = false) {
  let downloads = 0;
  const counted = () => downloads++;
  page.on('download', counted);
  if (freezeFrames) {
    await page.evaluate(() => {
      const canvas = HTMLCanvasElement.prototype;
      const captureStream = canvas.captureStream;
      const requestFrame = window.requestAnimationFrame;
      const cancelFrame = window.cancelAnimationFrame;
      const recording = window.testRecording = {
        restore() {
          canvas.captureStream = captureStream;
          window.requestAnimationFrame = requestFrame;
          window.cancelAnimationFrame = cancelFrame;
          delete window.testRecording;
        },
      };
      canvas.captureStream = function (...args) {
        recording.stream = captureStream.apply(this, args);
        window.requestAnimationFrame = () => { recording.waiting = true; return -1; };
        window.cancelAnimationFrame = (id) => {
          if (id === -1) recording.cancelled = true;
          else cancelFrame.call(window, id);
        };
        return recording.stream;
      };
    });
  }
  try {
    await page.locator('#video-start').click();
    // Poll with a timer since the WebM case suspends animation frames.
    await page.waitForFunction((frozen) => frozen ? window.testRecording.waiting
      : document.querySelector('#video-progress').value > 0, freezeFrames, { polling: 50 });
    const cancel = page.locator('#video-cancel');
    if (freezeFrames) await cancel.evaluate((button) => button.click());
    else await cancel.click();
    await page.getByRole('status').filter({ hasText: '動画の書き出しを中止しました。' })
      .waitFor({ timeout: 5000 });
    assert.equal(await page.locator('#video-progress').evaluate((el) => el.value), 0);
    if (freezeFrames) {
      assert(await page.evaluate(() => window.testRecording.cancelled &&
        window.testRecording.stream.getTracks().every((track) => track.readyState === 'ended')));
    }
    await delay(250); // 非同期に届く途中ファイルのダウンロードも検出する。
    assert.equal(downloads, 0);
  } finally {
    if (freezeFrames) await page.evaluate(() => window.testRecording.restore());
    page.off('download', counted);
  }
}

async function checkRejectedPalette(page, out) {
  const committed = page.locator('[data-design-variant="alt3"]');
  const pending = page.locator('[data-design-variant="alt2"]');
  const loading = page.locator('.canvas-wrap.is-loading');
  const matchesVariant = (url, variant) =>
    url.pathname === scenePath && url.searchParams.get('variant') === variant;

  await page.locator('#video-cancel').click(); // 前の書き出しダイアログを閉じる。
  const [response] = await Promise.all([
    page.waitForResponse((res) => matchesVariant(new URL(res.url()), 'alt3')),
    committed.click(),
  ]);
  assert(response.ok());
  const scene = await response.json();
  assert.equal(scene.design.variant, 'alt3');
  await loading.waitFor({ state: 'hidden' });

  let release;
  const held = new Promise((resolve) => { release = resolve; });
  const rejectedRequest = (url) => matchesVariant(url, 'alt2');
  await page.route(rejectedRequest, async (route) => {
    await held;
    await route.fulfill({ status: 400, json: { error: '配色の変更を拒否しました。' } });
  }, { times: 1 });
  try {
    await Promise.all([
      page.waitForRequest((request) => rejectedRequest(new URL(request.url()))),
      pending.click(),
    ]);
    await loading.waitFor();
    assert.equal(await pending.getAttribute('aria-checked'), 'true');
    await page.locator('#video-export').click();
    await page.waitForFunction(() => !document.querySelector('#video-start').disabled);
    const format = await page.locator('#video-format').textContent();
    const exported = await saveExport(page, out, 'rejected-palette', async () => {
      // scene 応答の前に getSource() を抜けると、書き出し処理が形式表示を「準備中」に変える。
      assert.equal(await page.locator('#video-status').textContent(), '動画を準備しています…');
      assert.equal(await page.locator('#video-format').textContent(), format);
      release();
    });
    assert.equal(await committed.getAttribute('aria-checked'), 'true');
    const video = await inspect(page, scene, exported);
    const distances = video.pixels.map((pixel, i) => backgroundDistance(pixel, scene.slides[i]));
    assert(Math.max(...distances) < 6, 'committed palette ΔE76 by slide: ' + distances.join(', '));
    mark('(f) export waits for scene rejection and renders the committed palette');
  } finally {
    release();
  }
}

(async () => {
  const out = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-video-check-'));
  console.log('Browser artifacts: ' + out);
  const server = process.env.SLIDE_APP_URL
    ? { base: process.env.SLIDE_APP_URL, stop: async () => {} }
    : await startServer();
  let browser;
  try {
    const options = [{ headless: true }, { headless: true, channel: 'chromium' }];
    if (process.env.DISPLAY || process.platform !== 'linux') options.push({ headless: false });
    options.push({ headless: true, channel: 'chrome' });
    let run, exported;
    for (const [i, option] of options.entries()) {
      let candidate;
      try { candidate = await chromium.launch(option); }
      catch (error) {
        console.log('Chromium launch unavailable: ' + error.message.split('\n')[0]);
        continue;
      }
      try {
        const current = await openExport(candidate, server.base, false);
        const file = await saveExport(current.page, out, 'export-' + (i + 1));
        if (file.ext === '.mp4') {
          browser = candidate;
          run = current;
          exported = file;
          break;
        }
        console.log('H.264 unavailable for this Chromium: ' + JSON.stringify(option));
      } finally {
        if (candidate !== browser) await candidate.close();
      }
    }
    assert(exported, 'MP4 validation requires a Chromium build with WebCodecs H.264 encoding');
    assert.equal(exported.bytes.toString('ascii', 4, 8), 'ftyp');
    mark('(a) MP4 ftyp');
    checkPlayback(await inspect(run.page, run.scene, exported), run.scene);
    await checkCancel(run.page);
    await checkRejectedPalette(run.page, out);
    await checkCanvasText(run.page);
    await checkFilenames(run.page);
    assert.deepEqual(run.errors, []);

    const fallback = await openExport(browser, server.base, true);
    assert.equal(await fallback.page.locator('#video-format').textContent(), 'WebM');
    await checkCancel(fallback.page, true);
    mark('(d) text sizing, overflow, rotation, filenames, and cancellation with stalled WebM frames');
    const webm = await saveExport(fallback.page, out, 'webcodecs-disabled');
    assert.equal(webm.ext, '.webm');
    assert.equal(webm.bytes.readUInt32BE(0), 0x1a45dfa3);
    const measured = await inspect(fallback.page, fallback.scene, webm);
    assert.equal(measured.width, width);
    assert.equal(measured.height, height);
    assert(Math.abs(measured.duration - fallback.scene.slides.length) <= 0.5, 'WebM duration: ' + measured.duration);
    assert.deepEqual(fallback.errors, []);
    mark('(e) WebCodecs disabled: WebM ' + measured.width + '×' + measured.height + ', ' + measured.duration.toFixed(3) + ' s');
  } finally {
    try { if (browser) await browser.close(); }
    finally { await server.stop(); }
  }
})().catch((error) => { console.error(error); process.exitCode = 1; });
