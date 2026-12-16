// ブランドキットとロゴの単体テスト: node --test tests/brand_kit.test.cjs
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');

const ROOT = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(ROOT, 'web', 'static', 'brand_kit.js'), 'utf8');
const loaded = import('data:text/javascript,' + encodeURIComponent(source));

const SIGNATURE = Buffer.from('\x89PNG\r\n\x1a\n', 'latin1');
const toUrl = (...parts) => 'data:image/png;base64,' + Buffer.concat(parts).toString('base64');

function chunk(type, data = Buffer.alloc(0)) {
  const out = Buffer.alloc(12 + data.length);
  out.writeUInt32BE(data.length, 0);
  out.write(type, 4, 'latin1');
  data.copy(out, 8);
  out.writeUInt32BE(zlib.crc32(out.subarray(4, 8 + data.length)), 8 + data.length);
  return out;
}

function ihdr(width, height) {
  const data = Buffer.alloc(13);
  data.writeUInt32BE(width, 0);
  data.writeUInt32BE(height, 4);
  data.set([8, 6], 8);
  return chunk('IHDR', data);
}

const idat = () => chunk('IDAT', zlib.deflateSync(Buffer.alloc(5)));
const iend = () => chunk('IEND');

/* チャンク構造と CRC が正しい PNG の data URL(IDAT の画素数は寸法と合わせていない) */
const pngUrl = (width, height) => toUrl(SIGNATURE, ihdr(width, height), idat(), iend());

function memoryStorage(initial = {}) {
  const map = new Map(Object.entries(initial));
  return {
    getItem: (key) => (map.has(key) ? map.get(key) : null),
    setItem: (key, value) => { map.set(key, String(value)); },
  };
}

const svg = (inner, attrs = '') => `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10" ${attrs}>${inner}</svg>`;

test('安全な SVG は通り、XML 宣言は外す', async () => {
  const { sanitizeSvgText } = await loaded;
  const samples = [
    svg('<rect width="10" height="10" fill="#c34b28"/>'),
    '<?xml version="1.0" encoding="UTF-8"?>\n<!-- logo -->\n' + svg('<circle r="3"/>'),
    '﻿<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">' + svg('<path d="M0 0h1"/>'),
    svg('<defs><linearGradient id="g"/></defs><rect fill="url(#g)"/><use href="#g"/><use xlink:href="#g"/>',
      'xmlns:xlink="http://www.w3.org/1999/xlink"'),
    svg('<image href="data:image/png;base64,iVBORw0KGgo="/><style>@font-face{src:url(data:font/woff2;base64,AAAA)}</style>'),
    // Illustrator / Inkscape が書き出す形(CDATA の <style>、コメント、CSS コメント)
    svg('<!-- layer 1 --><style type="text/css"><![CDATA[ /* main */ .st0{fill:url(#g)} ]]></style><rect class="st0"/>'),
    // url( はそれぞれ別に調べる(1 つの <style> に内部参照が並んでも通す)
    svg('<style>.a{fill:url(#g)}.b{stroke:url( "#h" )}.c{fill:url(\'#i\')}</style>'),
  ];
  for (const text of samples) {
    const result = sanitizeSvgText(text);
    assert.equal(result.ok, true, result.error);
    assert.ok(!result.svg.includes('<?xml'));
    assert.ok(result.svg.includes('<svg'));
  }
});

test('危険な SVG は日本語の理由つきで拒否する', async () => {
  const { sanitizeSvgText } = await loaded;
  const bad = {
    script: svg('<script>alert(1)</script>'),
    prefixedScript: svg('<s:script xmlns:s="http://www.w3.org/2000/svg">alert(1)</s:script>'),
    onload: svg('<rect/>', 'onload="alert(1)"'),
    onloadSlash: '<svg/onload=alert(1)>',
    onclick: svg('<rect onClick = "x()"/>'),
    javascript: svg('<a href="javascript:alert(1)"><rect/></a>'),
    encodedJavascript: svg('<a href="&#106;ava&#x09;script:alert(1)"><rect/></a>'),
    vbscript: svg('<a href="vbscript:x"><rect/></a>'),
    dataHtml: svg('<a href="data:text/html,x"><rect/></a>'),
    entity: '<!DOCTYPE svg [<!ENTITY a "b">]>' + svg('<text>&a;</text>'),
    foreignObject: svg('<foreignObject><body/></foreignObject>'),
    iframe: svg('<iframe/>'),
    object: svg('<object/>'),
    embed: svg('<embed/>'),
    https: svg('<image href="https://example.com/a.png"/>'),
    xlinkHttp: svg('<image xlink:href="http://example.com/a.png"/>'),
    protocolRelative: svg('<image href="//example.com/a.png"/>'),
    encodedHttp: svg('<image href="&#104;ttps://example.com/a.png"/>'),
    src: svg('<image src="https://example.com/a.png"/>'),
    cssUrl: svg('<rect style="fill:url(https://example.com/a)"/>'),
    cssQuotedUrl: svg('<rect style="fill:url(&quot;//example.com/a&quot;)"/>'),
    cssEscapedUrl: svg('<style>rect{fill:u\\72l(https://example.com/a)}</style>'),
    // CSS では 16 進エスケープの後の CRLF は空白 1 つ(区切り)として消える
    cssEscapedUrlCrlf: svg('<style>rect{fill:u\\72\r\nl(https://example.org/a)}</style>'),
    // 閉じていない url(# が、後ろの url(...) まで飲み込んで素通りさせない
    unclosedUrlSwallowsNext: '<svg><title>url(#</title><style>rect{fill:u<!-- -->rl(https://example.org/a)}</style></svg>',
    cssImport: svg('<style>@import "https://example.com/a.css";</style>'),
    // XML のコメント・CDATA・処理命令は <style> の文字列から消えるので、url( を分けて隠せる
    xmlCommentSplitUrl: '<svg><style>rect{fill:u<!-- -->rl(https://example.org/a)}</style></svg>',
    xmlCommentSplitImport: svg('<style>@im<!-- x -->port "https://example.org/a.css";</style>'),
    cdataSplitUrl: svg('<style>rect{fill:u<![CDATA[]]>rl(https://example.org/a)}</style>'),
    piSplitUrl: svg('<style>rect{fill:u<?x y?>rl(https://example.org/a)}</style>'),
    commentSplitScript: svg('<scr<!-- -->ipt>alert(1)</script>'),
    cdataHidesScript: svg('<![CDATA[<!--]]><script>alert(1)</script><!-- -->'),
    cssCommentUrl: svg('<rect style="fill:url(/**/https://example.org/a)"/>'),
    cssCommentImport: svg('<style>@import/**/"https://example.org/a.css";</style>'),
    cssCommentEscapedUrl: svg('<style>rect{fill:/* a */u\\72l(https://example.org/a)}</style>'),
    cssExpression: svg('<rect style="width:expression(alert(1))"/>'),
    unclosedComment: svg('<!-- <rect/>'),
    unclosedCdata: svg('<style><![CDATA[ rect{} </style>'),
    unclosedPi: svg('<?x <rect/>'),
    nestedSvg: svg('<image href="data:image/svg+xml;base64,AAAA"/>'),
    notSvg: '<html><body>x</body></html>',
    svgInside: '<html><svg/></html>',
    empty: '',
  };
  for (const [name, text] of Object.entries(bad)) {
    const result = sanitizeSvgText(text);
    assert.equal(result.ok, false, name);
    assert.match(result.error, /[ぁ-んァ-ヶ一-龥]/, name);
  }
  assert.equal(sanitizeSvgText(null).ok, false);
});

test('normalizeBrandKit は欠けた値・不正な値を既定にする', async () => {
  const { normalizeBrandKit, MAX_NAME_CHARS } = await loaded;
  assert.equal(normalizeBrandKit(null), null);
  assert.equal(normalizeBrandKit([]), null);
  assert.deepEqual(normalizeBrandKit({ name: '  自社  ', variant: 'x', accent: 'red', density: 1, logoDataUrl: 'data:image/svg+xml;base64,AAAA', logoPosition: 'top' }),
    { name: '自社', variant: 'default', accent: null, style: '', density: 'standard', logoDataUrl: '', logoPosition: 'all_corners' });
  const long = normalizeBrandKit({ name: '𠮷'.repeat(MAX_NAME_CHARS + 5), accent: '#aabbcc', logoDataUrl: pngUrl(10, 10) });
  assert.equal(Array.from(long.name).length, MAX_NAME_CHARS);
  assert.equal(long.accent, '#AABBCC');
  assert.equal(long.logoDataUrl, pngUrl(10, 10));
});

test('readPngSize / normalizeLogoState は PNG だけを受け付ける', async () => {
  const { readPngSize, normalizeLogoState, MAX_LOGO_DATA_URL_CHARS } = await loaded;
  assert.deepEqual(readPngSize(pngUrl(512, 256)), { width: 512, height: 256 });
  for (const bad of ['', null, 'data:image/png;base64,AAAA', 'data:image/jpeg;base64,AAAA', pngUrl(0, 5), pngUrl(5000, 5),
    pngUrl(1, 1) + 'A'.repeat(MAX_LOGO_DATA_URL_CHARS)]) {
    assert.equal(readPngSize(bad), null);
  }
  assert.deepEqual(normalizeLogoState(undefined), { dataUrl: '', position: 'all_corners' });
  assert.deepEqual(normalizeLogoState({ dataUrl: pngUrl(4, 2), position: 'none' }), { dataUrl: pngUrl(4, 2), position: 'none' });
});

test('キットの保存・読み込み・削除', async () => {
  const { saveBrandKit, loadBrandKits, deleteBrandKit, STORAGE_KEY, MAX_KITS } = await loaded;
  const storage = memoryStorage();
  assert.equal(STORAGE_KEY, 'slide_studio_brand_kits_v1');
  assert.deepEqual(loadBrandKits(storage), []);
  assert.equal(saveBrandKit(storage, { name: '   ' }).ok, false);

  const first = saveBrandKit(storage, { name: 'A', variant: 'alt1' });
  assert.equal(first.ok, true);
  const again = saveBrandKit(storage, { name: 'A', variant: 'alt2' });   // 同じ名前は上書き
  assert.equal(again.kit.id, first.kit.id);
  assert.deepEqual(loadBrandKits(storage).map((k) => [k.name, k.variant]), [['A', 'alt2']]);

  for (let i = 1; i < MAX_KITS; i++) assert.equal(saveBrandKit(storage, { name: 'K' + i }).ok, true);
  const full = saveBrandKit(storage, { name: 'overflow' });
  assert.equal(full.ok, false);
  assert.match(full.error, /20件/);
  assert.equal(saveBrandKit(storage, { name: 'A' }).ok, true);           // 上限でも上書きはできる

  assert.equal(deleteBrandKit(storage, first.kit.id).ok, true);
  assert.equal(loadBrandKits(storage).length, MAX_KITS - 1);
  assert.equal(deleteBrandKit(storage, 'missing').ok, false);
});

test('壊れた保存値と保存容量の不足では例外を出さない', async () => {
  const { saveBrandKit, loadBrandKits, deleteBrandKit, STORAGE_KEY } = await loaded;
  assert.deepEqual(loadBrandKits(memoryStorage({ [STORAGE_KEY]: '{bad' })), []);
  assert.deepEqual(loadBrandKits(memoryStorage({ [STORAGE_KEY]: '[null,1,{"name":"no id"}]' })), []);
  assert.deepEqual(loadBrandKits(null), []);
  assert.equal(saveBrandKit(null, { name: 'A' }).ok, false);
  const full = {
    getItem: () => JSON.stringify([{ id: '1', name: 'A' }]),
    setItem: () => { throw new Error('QuotaExceededError'); },
  };
  assert.match(saveBrandKit(full, { name: 'B' }).error, /容量/);
  assert.equal(deleteBrandKit(full, '1').ok, false);
});

test('書き出した JSON は読み込める(id は持ち出さない)', async () => {
  const { exportBrandKitJson, validateBrandKitImport } = await loaded;
  const kit = { id: 'secret', name: '自社', variant: 'alt3', accent: '#112233', style: 'モダン', density: 'compact', logoDataUrl: pngUrl(100, 40), logoPosition: 'cover_top_right' };
  const text = exportBrandKitJson(kit);
  assert.ok(!text.includes('secret'));
  const { id, ...expected } = kit;
  assert.deepEqual(validateBrandKitImport(text), { ok: true, kit: expected });
});

test('不正な読み込みは日本語の理由つきで拒否する', async () => {
  const { validateBrandKitImport } = await loaded;
  const bad = [
    '{bad', '[]', 'null', '{"title_top":"x"}', '{"name":""}', '{"type":"other","name":"A"}',
    '{"name":"A","variant":"alt9"}', '{"name":"A","accent":"red"}', '{"name":"A","density":"big"}', '{"name":"A","style":1}',
    '{"name":"A","logoPosition":"left"}', '{"name":"A","logoDataUrl":"data:image/svg+xml;base64,AAAA"}',
    '{"name":"A","logoDataUrl":"https://example.com/a.png"}', ' '.repeat(1024 * 1024 + 1),
  ];
  for (const text of bad) {
    const result = validateBrandKitImport(text);
    assert.equal(result.ok, false, text.slice(0, 80));
    assert.match(result.error, /[ぁ-んァ-ヶ一-龥]/);
  }
  assert.equal(validateBrandKitImport('{"name":"A"}').ok, true);
});

test('computeLogoPlacement は表紙とそれ以外で枠と右端が決まる', async () => {
  const { computeLogoPlacement } = await loaded;
  // 512×256(2:1)は高さで決まる
  assert.deepEqual(computeLogoPlacement(0, 512, 256, 'all_corners'), { x: 960 - 40 - 90, y: 28, w: 90, h: 45 });
  assert.deepEqual(computeLogoPlacement(1, 512, 256, 'all_corners'), { x: 960 - 32 - 60, y: 498, w: 60, h: 30 });
  // 横長は幅で決まる
  assert.deepEqual(computeLogoPlacement(0, 460, 45, 'cover_top_right'), { x: 805, y: 28, w: 115, h: 11.25 });
  assert.equal(computeLogoPlacement(1, 512, 256, 'cover_top_right'), null);
  assert.equal(computeLogoPlacement(0, 512, 256, 'none'), null);
  assert.equal(computeLogoPlacement(0, 0, 256, 'all_corners'), null);
  assert.equal(computeLogoPlacement(0, 512, 0, 'all_corners'), null);
});

test('applyBrandLogoToScene は元の scene を変えずに deco:logo を末尾へ足す', async () => {
  const { applyBrandLogoToScene } = await loaded;
  const element = { kind: 'rect', x: 0, y: 0, w: 1, h: 1 };
  const scene = { width: 960, height: 540, slides: Array.from({ length: 10 }, () => ({ elements: [element] })) };
  const before = JSON.stringify(scene);
  const counts = (result) => result.slides.map((s) => s.elements.filter((e) => e.name === 'deco:logo').length);
  const logo = { dataUrl: pngUrl(200, 100), position: 'all_corners' };

  const all = applyBrandLogoToScene(scene, logo);
  assert.deepEqual(counts(all), Array(10).fill(1));
  const added = all.slides[0].elements.at(-1);
  assert.equal(added.kind, 'image');
  assert.equal(added.src, logo.dataUrl);
  assert.deepEqual([added.x, added.y, added.w, added.h], [830, 28, 90, 45]);

  assert.deepEqual(counts(applyBrandLogoToScene(scene, { ...logo, position: 'cover_top_right' })), [1, ...Array(9).fill(0)]);
  assert.equal(applyBrandLogoToScene(scene, { ...logo, position: 'none' }), scene);
  assert.equal(applyBrandLogoToScene(scene, null), scene);
  assert.equal(applyBrandLogoToScene(scene, { dataUrl: '', position: 'all_corners' }), scene);
  assert.equal(JSON.stringify(scene), before);
});

test('非 ASCII の名前空間接頭辞でも危険な要素と参照を拒否する', async () => {
  const { sanitizeSvgText } = await loaded;
  const ns = (prefix, uri, inner) => svg(inner, `xmlns:${prefix}="http://www.w3.org/${uri}"`);
  const bad = {
    script: '<svg xmlns:図="http://www.w3.org/2000/svg"><図:script/></svg>',
    href: '<svg xmlns:図="http://www.w3.org/1999/xlink"><image 図:href="https://evil.example/a.png"/></svg>',
    foreignObject: ns('é', '2000/svg', '<é:foreignObject/>'),
    src: ns('図', '1999/xlink', '<image 図:src="//evil.example/a.png"/>'),
    onload: ns('図', '2000/svg', '<rect 図:onload="x()"/>'),
    // JS の \s には入るが XML では名前に使える文字
    feffPrefix: ns('a\uFEFF', '2000/svg', '<a\uFEFF:script/>'),
    oghamPrefix: ns('a\u1680b', '1999/xlink', '<image a\u1680b:href="https://evil.example/a.png"/>'),
    astralPrefix: ns('𠮷', '2000/svg', '<𠮷:iframe/>'),
  };
  for (const [name, text] of Object.entries(bad)) assert.equal(sanitizeSvgText(text).ok, false, name);
  const safe = ns('図', '1999/xlink', '<g id="g"/><use 図:href="#g"/>');
  assert.equal(sanitizeSvgText(safe).ok, true);
  assert.equal(sanitizeSvgText(svg('<rect/>', 'xmlns:onix="http://example.com/ns"')).ok, true);
});

test('途中で切れた・壊れた PNG は読み込み・下書き・キットのすべてで捨てる', async () => {
  const { readPngSize, normalizeBrandKit, normalizeLogoState, validateBrandKitImport } = await loaded;
  const whole = Buffer.concat([SIGNATURE, ihdr(4, 2), idat(), iend()]);
  const badCrc = Buffer.from(whole);
  badCrc[badCrc.length - 13] ^= 1;   // IDAT の CRC の末尾
  const bad = {
    reported: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB',
    headerOnly: toUrl(SIGNATURE, ihdr(4, 2)),
    truncated: toUrl(whole.subarray(0, whole.length - 1)),
    noIend: toUrl(SIGNATURE, ihdr(4, 2), idat()),
    noIdat: toUrl(SIGNATURE, ihdr(4, 2), iend()),
    badCrc: toUrl(badCrc),
    trailing: toUrl(whole, Buffer.from([0])),
    duplicateIhdr: toUrl(SIGNATURE, ihdr(4, 2), ihdr(4, 2), idat(), iend()),
    ihdrNotFirst: toUrl(SIGNATURE, chunk('tEXt'), ihdr(4, 2), idat(), iend()),
    shortIhdr: toUrl(SIGNATURE, chunk('IHDR', Buffer.alloc(8, 1)), idat(), iend()),
    iendWithData: toUrl(SIGNATURE, ihdr(4, 2), idat(), chunk('IEND', Buffer.alloc(1))),
    hugeLength: toUrl(SIGNATURE, ihdr(4, 2), Buffer.from('ffffffff4944415400000000', 'hex')),
  };
  assert.deepEqual(readPngSize(toUrl(whole)), { width: 4, height: 2 });
  for (const [name, url] of Object.entries(bad)) {
    assert.equal(readPngSize(url), null, name);
    assert.equal(normalizeBrandKit({ name: 'A', logoDataUrl: url }).logoDataUrl, '', name);
    assert.equal(normalizeLogoState({ dataUrl: url }).dataUrl, '', name);
    assert.equal(validateBrandKitImport(JSON.stringify({ name: 'A', logoDataUrl: url })).ok, false, name);
  }
});

/* app.js の「brand kit / logo」の区間を、偽の DOM と依存を渡してそのまま実行する */
async function brandPanel({ decodes = true } = {}) {
  const kitModule = await loaded;
  const app = fs.readFileSync(path.join(ROOT, 'web', 'static', 'app.js'), 'utf8');
  const start = app.indexOf('/* ---------- brand kit / logo ---------- */');
  const end = app.indexOf('/* ---------- design panel ---------- */');
  assert.ok(start >= 0 && end > start);

  const elements = new Map();
  const element = () => ({
    value: '', textContent: '', disabled: false, hidden: false, handlers: {},
    classList: { toggle() {} }, appendChild() {}, focus() {}, click() {},
    getAttribute() { return null; }, removeAttribute() {},
    addEventListener(type, handler) { this.handlers[type] = handler; },
  });
  const $ = (selector) => {
    if (!elements.has(selector)) elements.set(selector, element());
    return elements.get(selector);
  };
  const storage = memoryStorage();
  const state = { content: {}, templateId: 't', styles: [], logo: { dataUrl: pngUrl(1, 1), position: 'all_corners' } };
  const uploads = [], exported = [];
  const gate = { settle: Promise.resolve() };
  const noop = () => {};
  const deps = {
    ...kitModule,
    BRAND_STORAGE_KEY: kitModule.STORAGE_KEY,
    rasterizeLogoFile: () => new Promise((resolve, reject) => uploads.push({ resolve, reject })),
    DS: { decodesAsImage: typeof decodes === 'function' ? decodes : async () => decodes },
    $, state, localStorage: storage, ownDraftKey: 'draft',
    document: { createElement: element }, window: { addEventListener: noop, confirm: () => true },
    settleDesign: () => gate.settle, currentDesign: () => ({ variant: 'default', accent: null, density: 'standard' }),
    syncDesignPanel: noop, updateRailThumbs: noop, renderPreview: noop, markDirty: noop,
    syncStyleSelects: noop, expireUndo: noop, changeDesign: noop, videoSource: noop,
    downloadBlob: (blob, name) => exported.push(name),
    console: { warn: noop },
  };
  new Function(...Object.keys(deps), app.slice(start, end) + '\nbindBrandPanel();')(...Object.values(deps));
  $('#brand-kit-name').value = 'A';
  const fire = (selector, type, target) => $(selector).handlers[type]({ target });
  return {
    $, state, uploads, gate, exported,
    save: () => fire('#btn-brand-save', 'click'),
    exportKit: () => fire('#btn-brand-export', 'click'),
    clear: () => fire('#btn-logo-clear', 'click'),
    upload: () => fire('#logo-file', 'change', { files: [{}], value: '' }),
    importKit: (body) => fire('#brand-kit-file', 'change', { files: [{ size: 1, text: async () => JSON.stringify(body) }], value: '' }),
    saved: () => kitModule.loadBrandKits(storage),
  };
}

test('ロゴの読み込み中はキットを保存しない', async () => {
  const panel = await brandPanel();
  const done = panel.upload();
  assert.equal(panel.$('#btn-brand-save').disabled, true);
  await panel.save();
  assert.deepEqual(panel.saved(), []);
  panel.uploads[0].resolve({ dataUrl: pngUrl(2, 2) });
  await done;
  assert.equal(panel.$('#btn-brand-save').disabled, false);
  await panel.save();
  assert.equal(panel.saved()[0].logoDataUrl, pngUrl(2, 2));
});

test('保存の確定待ちの間に始まったロゴの読み込みがあれば保存しない', async () => {
  const panel = await brandPanel();
  let release;
  panel.gate.settle = new Promise((resolve) => { release = resolve; });
  const saving = panel.save();
  const done = panel.upload();
  release();
  await saving;
  assert.deepEqual(panel.saved(), []);
  panel.uploads[0].resolve({ dataUrl: pngUrl(2, 2) });
  await done;
});

test('古いロゴの読み込みは後の読み込みや「外す」を上書きしない', async () => {
  const panel = await brandPanel();
  const older = panel.upload(), newer = panel.upload();
  panel.uploads[0].resolve({ dataUrl: pngUrl(2, 2) });
  await older;
  assert.equal(panel.$('#btn-brand-save').disabled, true);      // 新しい方はまだ読み込み中
  panel.uploads[1].resolve({ dataUrl: pngUrl(3, 3) });
  await newer;
  assert.equal(panel.state.logo.dataUrl, pngUrl(3, 3));

  const late = panel.upload();
  panel.clear();
  assert.equal(panel.$('#btn-brand-save').disabled, false);
  panel.uploads[2].resolve({ dataUrl: pngUrl(4, 4) });
  await late;
  assert.equal(panel.state.logo.dataUrl, '');
});

test('ロゴの読み込み中に利用者が選んだ「表示しない」は上書きしない', async () => {
  const panel = await brandPanel();
  const choose = (position) => panel.$('#logo-position').handlers.change({ target: { value: position } });
  choose('none');
  const shown = panel.upload();                       // 読み込み前からの「表示しない」は表示に戻す
  panel.uploads[0].resolve({ dataUrl: pngUrl(2, 2) });
  await shown;
  assert.equal(panel.state.logo.position, 'all_corners');

  const kept = panel.upload();
  choose('none');                                     // 読み込み中に選び直した
  panel.uploads[1].resolve({ dataUrl: pngUrl(3, 3) });
  await kept;
  assert.deepEqual(panel.state.logo, { dataUrl: pngUrl(3, 3), position: 'none' });
});

test('ロゴの読み込みに失敗したら保存ボタンを戻す', async () => {
  const panel = await brandPanel();
  const done = panel.upload();
  panel.uploads[0].reject(new Error('broken'));
  await done;
  assert.equal(panel.$('#btn-brand-save').disabled, false);
  assert.match(panel.$('#brand-status').textContent, /読み込めませんでした/);
});

test('画像として読み込めないロゴを持つキットは取り込まない', async () => {
  const body = { name: 'B', logoDataUrl: pngUrl(2, 2) };
  const broken = await brandPanel({ decodes: false });
  await broken.importKit(body);
  assert.deepEqual(broken.saved(), []);
  assert.match(broken.$('#brand-status').textContent, /ロゴの画像を読み込めない/);

  const fine = await brandPanel();
  await fine.importKit(body);
  assert.equal(fine.saved()[0].logoDataUrl, body.logoDataUrl);
});

/* 取り込んだキットのロゴを確かめている間に、別のロゴを読み込んだ場合は後の操作を残す */
test('キットの取り込み中に始めたロゴの読み込みが優先される', async () => {
  const decoding = [];
  const panel = await brandPanel({ decodes: () => new Promise((resolve) => decoding.push(resolve)) });
  const kitA = { name: 'A', logoDataUrl: pngUrl(2, 2) };
  const importing = panel.importKit(kitA);
  while (!decoding.length) await new Promise((resolve) => setImmediate(resolve));
  const uploading = panel.upload();
  decoding[0](true);
  await importing;
  assert.deepEqual(panel.saved(), [], '古い取り込みは保存しない');
  assert.equal(panel.$('#btn-brand-save').disabled, true, 'B はまだ読み込み中');
  panel.uploads[0].resolve({ dataUrl: pngUrl(3, 3) });
  await uploading;
  assert.equal(panel.state.logo.dataUrl, pngUrl(3, 3));
  assert.equal(panel.$('#btn-brand-save').disabled, false);
  assert.equal(panel.$('#brand-kit-name').value, 'A', 'キット A は適用されていない(名前は初期値のまま)');

  // 読み込みが後なら、取り込んだキットが優先される(後の操作が勝つ)
  const later = panel.upload();
  const imported = panel.importKit({ name: 'C', logoDataUrl: pngUrl(4, 4) });
  while (decoding.length < 2) await new Promise((resolve) => setImmediate(resolve));
  decoding[1](true);
  await imported;
  panel.uploads[1].resolve({ dataUrl: pngUrl(5, 5) });
  await later;
  assert.equal(panel.state.logo.dataUrl, pngUrl(4, 4));
  assert.equal(panel.saved()[0].name, 'C');
  assert.equal(panel.$('#btn-brand-save').disabled, false);
});

test('ロゴの読み込み中は画面の設定を書き出さない', async () => {
  const panel = await brandPanel();
  const done = panel.upload();
  await panel.exportKit();
  assert.deepEqual(panel.exported, []);
  assert.match(panel.$('#brand-status').textContent, /読み込みが終わってから/);
  panel.uploads[0].resolve({ dataUrl: pngUrl(2, 2) });
  await done;
  await panel.exportKit();
  assert.equal(panel.exported.length, 1);
});
