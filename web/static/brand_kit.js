/* ブランドキット(localStorage のプリセットと JSON の書き出し・読み込み)とブランドロゴ。
   rasterizeLogoFile 以外は DOM を使わない純関数で、node --test tests/brand_kit.test.cjs から読む。
   テストは data: URL で読み込むので、このファイルには import を書かない。 */

export const STORAGE_KEY = "slide_studio_brand_kits_v1";
export const MAX_KITS = 20;
export const MAX_NAME_CHARS = 40;
export const MAX_LOGO_FILE_BYTES = 2 * 1024 * 1024;
export const MAX_KIT_FILE_BYTES = 1024 * 1024;
/* /api/generate の上限(1MiB)に本文と一緒に収まる長さ */
export const MAX_LOGO_DATA_URL_CHARS = 360 * 1024;
export const LOGO_MAX_WIDTH = 512;
export const LOGO_MAX_HEIGHT = 256;
export const LOGO_POSITIONS = ["all_corners", "cover_top_right", "none"];
export const LOGO_ELEMENT_NAME = "deco:logo";

const KIT_TYPE = "slide-studio-brand-kit";
const VARIANTS = ["default", "alt1", "alt2", "alt3"];
const DENSITIES = ["relaxed", "standard", "compact"];
const PNG_PREFIX = "data:image/png;base64,";
const MAX_LOGO_SOURCE_SIDE = 4096;

/* スライドは 960×540pt。generate_from_template.py の _embed_brand_logo と同じ値にする */
const SLIDE_WIDTH = 960;
const SLIDE_HEIGHT = 540;
const COVER_BOX = { maxW: 115, maxH: 45, right: 40, top: 28 };
const PAGE_BOX = { maxW: 84, maxH: 30, right: 32, top: SLIDE_HEIGHT - 42 };

const isObject = (value) => !!value && typeof value === "object" && !Array.isArray(value);

/* ---------- SVG の検査 ---------- */

const NAMED_ENTITIES = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'" };

/* XML の実体参照を 1 回だけ解く(&#106;avascript: のような言い換えを検査の前に戻す) */
function decodeXmlEntities(text) {
  return text.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (whole, body) => {
    if (body[0] !== "#") return NAMED_ENTITIES[body.toLowerCase()];
    const code = /^#x/i.test(body) ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

/* CSS のエスケープ(u\72l( など)を解く。16 進の後の空白 1 つは区切りで、CRLF も 1 つと数える */
function decodeCssEscapes(text) {
  return text.replace(/\\(?:([0-9a-f]{1,6})(?:\r\n|[ \t\r\n\f])?|([^\r\n\f0-9a-f]))/gi, (whole, hex, ch) => {
    if (ch !== undefined) return ch;
    const code = parseInt(hex, 16);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

/* 参照先は、同じ文書内(#id)か埋め込みのラスター画像・フォントだけを許す */
function isSafeReference(value) {
  const url = value.replace(/[\u0000- ]+/g, "");
  if (url === "" || url.startsWith("#")) return true;
  return /^data:(?:image\/(?:png|jpe?g|gif|webp)|font\/[\w+.-]+|application\/(?:x-)?font[\w+.-]*)[;,]/i.test(url);
}

/* 先頭の XML 宣言・処理命令・コメント・DOCTYPE を飛ばした位置 */
function rootStart(text) {
  const skip = /^(?:\s+|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>[]*>)/i;
  let rest = text;
  for (let match = skip.exec(rest); match; match = skip.exec(rest)) rest = rest.slice(match[0].length);
  return text.length - rest.length;
}

/* XML の名前空間接頭辞は非 ASCII も使える(<図:script> など)。区切りは XML の空白だけにする
   (JS の \s は U+FEFF や U+1680 も含むが、XML ではこれらを名前に使える) */
const XML_PREFIX = "(?:[^ \\t\\r\\n<>/=:\"']+:)?";
const FORBIDDEN_TAG = new RegExp("<\\s*" + XML_PREFIX + "(script|foreignObject|iframe|object|embed)(?=[\\s/>]|$)", "iu");
const EVENT_ATTRIBUTE = new RegExp("[\\s/\"'](?!xmlns:)" + XML_PREFIX + "on[a-z]+\\s*=", "iu");
const REFERENCE_ATTRIBUTE = new RegExp("(?:^|[\\s\"'/])" + XML_PREFIX + "(?:href|src)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", "giu");

/* XML パーサーと同じ順(先に始まった方が優先)で、コメントと処理命令を消し、CDATA は中身だけにする。
   u<!-- -->rl( や u<![CDATA[]]>rl( は、パース後の <style> の文字列では url( になる */
const XML_MARKUP = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>/g;
function flattenXmlMarkup(svg) {
  return svg.replace(XML_MARKUP, (whole, cdata) => cdata ?? "");
}

/* CSS のコメント(/* *\/)を消す。コメントを挟んだ言い換えも検査に掛ける */
const stripCssComments = (text) => text.replace(/\/\*[\s\S]*?(?:\*\/|$)/g, "");

const EXTERNAL_REASON = "外部ファイルやURLを参照するSVGは使えません。画像や書体はSVGに埋め込んでください。";

/* 1 つの見え方(元の文字列・マークアップを解いた文字列)を検査する */
function unsafeSvgTextReason(svg) {
  const decoded = decodeXmlEntities(svg);
  for (const text of [svg, decoded]) {
    const tag = FORBIDDEN_TAG.exec(text);
    if (tag) return "<" + tag[1] + "> を含むSVGは使えません。";
    if (EVENT_ATTRIBUTE.test(text)) return "イベント属性(onload など)を含むSVGは使えません。";
  }
  const escaped = decodeCssEscapes(decoded);
  // エスケープとコメントの解く順で結果が変わるので、両方の順を調べる
  const cssViews = [escaped, stripCssComments(escaped), decodeCssEscapes(stripCssComments(decoded))];
  for (const text of [decoded, ...cssViews]) {
    const compact = text.replace(/[\u0000\t\r\n]+/g, "");
    if (/(?:javascript|vbscript)\s*:|data\s*:\s*text\/html/i.test(compact)) return "スクリプトを含むURLがあるSVGは使えません。";
    if (/expression\s*\(/i.test(compact)) return "スクリプトを含むCSSがあるSVGは使えません。";
  }
  // 属性値は切り出してから実体参照を解く(先に解くと &quot; で値の切れ目がずれる)
  for (const match of svg.matchAll(REFERENCE_ATTRIBUTE)) {
    if (!isSafeReference(decodeXmlEntities(match[1] ?? match[2]))) return EXTERNAL_REASON;
  }
  for (const css of cssViews) {
    // 先読みで引数を取り、消費は url( だけにする(閉じていない url(# が後ろの url(...) を飲み込まない)
    for (const match of css.matchAll(/url\((?=\s*(?:"([^"]*)"|'([^']*)'|([^)"']*)))/gi)) {
      if (!isSafeReference(match[1] ?? match[2] ?? match[3])) return EXTERNAL_REASON;
    }
    if (/@import/i.test(css)) return EXTERNAL_REASON;
  }
  return "";
}

function unsafeSvgReason(svg) {
  if (/<!ENTITY/i.test(svg) || /<!DOCTYPE[^>]*\[/i.test(svg)) return "実体宣言(DOCTYPE / ENTITY)を含むSVGは使えません。";
  // 閉じていないコメント・CDATA・処理命令は、検査とブラウザで読み方が分かれるので拒否する
  if (/<!--|<!\[CDATA\[|<\?/.test(svg.replace(XML_MARKUP, ""))) return "閉じていないコメント・CDATA・処理命令を含むSVGは使えません。";
  // 元の文字列とマークアップを解いた文字列の両方を調べる(どちらで通っても、片方で引っかかれば拒否)
  for (const text of [svg, flattenXmlMarkup(svg)]) {
    const reason = unsafeSvgTextReason(text);
    if (reason) return reason;
  }
  return "";
}

/* 安全でないSVGは直さずに拒否する。通った場合は XML 宣言を除いた本文を返す */
export function sanitizeSvgText(svgText) {
  const invalid = { ok: false, error: "SVGファイルとして読み取れません。" };
  if (typeof svgText !== "string") return invalid;
  const text = svgText.replace(/^﻿/, "");
  if (!/^<svg(?=[\s/>])/i.test(text.slice(rootStart(text)))) {
    const reason = /<!ENTITY|<!DOCTYPE[^>]*\[/i.test(text) ? unsafeSvgReason(text) : "";
    return reason ? { ok: false, error: reason } : invalid;
  }
  const reason = unsafeSvgReason(text);
  if (reason) return { ok: false, error: reason };
  return { ok: true, svg: text.replace(/^\s*<\?xml\s[\s\S]*?\?>\s*/i, "") };
}

/* ---------- ロゴとキットの形 ---------- */

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let bit = 0; bit < 8; bit++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const readUint32 = (bytes, at) => [0, 1, 2, 3].reduce((n, i) => n * 256 + bytes.charCodeAt(at + i), 0);

/* 署名から IEND まで、チャンクの境界と CRC を確かめる(bytes は atob の結果)。
   途中で切れた・壊れた PNG を保存すると、後の PPTX 生成が 400 になる */
function isCompletePng(bytes) {
  if (!bytes.startsWith("\x89PNG\r\n\x1a\n")) return false;
  let at = 8, hasData = false;
  while (at + 12 <= bytes.length) {
    const length = readUint32(bytes, at), type = bytes.slice(at + 4, at + 8), end = at + 12 + length;
    const first = at === 8;
    if (end > bytes.length || first !== (type === "IHDR") || (first && length !== 13)) return false;
    let crc = 0xffffffff;
    for (let i = at + 4; i < end - 4; i++) crc = CRC_TABLE[(crc ^ bytes.charCodeAt(i)) & 255] ^ (crc >>> 8);
    if ((crc ^ 0xffffffff) >>> 0 !== readUint32(bytes, end - 4)) return false;
    if (type === "IEND") return hasData && length === 0 && end === bytes.length;
    if (type === "IDAT") hasData = true;
    at = end;
  }
  return false;
}

/* PNG の data URL の寸法。PNG でない・途中で切れている・壊れている場合は null */
export function readPngSize(dataUrl) {
  if (typeof dataUrl !== "string" || !dataUrl.startsWith(PNG_PREFIX) || dataUrl.length > MAX_LOGO_DATA_URL_CHARS) return null;
  const payload = dataUrl.slice(PNG_PREFIX.length);
  if (payload.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(payload)) return null;
  const bytes = atob(payload);
  if (!isCompletePng(bytes)) return null;
  const width = readUint32(bytes, 16), height = readUint32(bytes, 20);
  if (!width || !height || width > MAX_LOGO_SOURCE_SIDE || height > MAX_LOGO_SOURCE_SIDE) return null;
  return { width, height };
}

/* 下書きに保存したロゴを戻す。使えない値は「ロゴなし」にする */
export function normalizeLogoState(raw) {
  const source = isObject(raw) ? raw : {};
  return {
    dataUrl: readPngSize(source.dataUrl) ? source.dataUrl : "",
    position: LOGO_POSITIONS.includes(source.position) ? source.position : "all_corners",
  };
}

function cleanName(value) {
  if (typeof value !== "string") return "";
  const text = value.replace(/\p{Cc}/gu, "").trim();
  return Array.from(text).slice(0, MAX_NAME_CHARS).join("").trim();
}

const isAccent = (value) => typeof value === "string" && /^#[0-9a-f]{6}$/i.test(value);

/* 欠けた値・不正な値は既定値にする。オブジェクトでなければ null */
export function normalizeBrandKit(raw) {
  if (!isObject(raw)) return null;
  const kit = {
    name: cleanName(raw.name),
    variant: VARIANTS.includes(raw.variant) ? raw.variant : "default",
    accent: isAccent(raw.accent) ? raw.accent.toUpperCase() : null,
    style: typeof raw.style === "string" && raw.style.length <= 80 ? raw.style : "",
    density: DENSITIES.includes(raw.density) ? raw.density : "standard",
    logoDataUrl: readPngSize(raw.logoDataUrl) ? raw.logoDataUrl : "",
    logoPosition: LOGO_POSITIONS.includes(raw.logoPosition) ? raw.logoPosition : "all_corners",
  };
  if (typeof raw.id === "string" && raw.id) kit.id = raw.id;
  return kit;
}

/* 読み込むファイルは利用者が中身を知らないので、不正な値を黙って直さず理由を返す */
export function validateBrandKitImport(jsonText) {
  const fail = (error) => ({ ok: false, error });
  if (typeof jsonText !== "string" || jsonText.length > MAX_KIT_FILE_BYTES) return fail("ファイルが大きすぎます（1MiBまで）。");
  let raw;
  try { raw = JSON.parse(jsonText.replace(/^﻿/, "")); } catch (e) { return fail("JSONの形式が正しくありません。"); }
  if (!isObject(raw) || (raw.type !== undefined && raw.type !== KIT_TYPE)) return fail("ブランドキットのファイルではありません。");
  if (!cleanName(raw.name)) return fail("キット名(name)がありません。ブランドキットのファイルを選んでください。");
  const given = (key) => raw[key] !== undefined && raw[key] !== null && raw[key] !== "";
  if (given("variant") && !VARIANTS.includes(raw.variant)) return fail("配色(variant)の指定が正しくありません。");
  if (given("accent") && !isAccent(raw.accent)) return fail("差し色(accent)は #RRGGBB で指定してください。");
  if (given("style") && (typeof raw.style !== "string" || raw.style.length > 80)) return fail("書体(style)の指定が正しくありません。");
  if (given("density") && !DENSITIES.includes(raw.density)) return fail("密度(density)の指定が正しくありません。");
  if (given("logoDataUrl") && !readPngSize(raw.logoDataUrl)) return fail("ロゴ(logoDataUrl)は壊れていない小さめのPNG画像にしてください。");
  if (given("logoPosition") && !LOGO_POSITIONS.includes(raw.logoPosition)) return fail("ロゴの位置(logoPosition)の指定が正しくありません。");
  const kit = normalizeBrandKit(raw);
  delete kit.id;      // 読み込んだ id で手元のキットを上書きしない
  return { ok: true, kit };
}

export function exportBrandKitJson(kit) {
  const { id, ...body } = normalizeBrandKit(kit) || normalizeBrandKit({});
  return JSON.stringify({ type: KIT_TYPE, version: 1, ...body }, null, 2);
}

/* ---------- 保存 ---------- */

export function loadBrandKits(storage) {
  try {
    const list = JSON.parse(storage.getItem(STORAGE_KEY));
    if (!Array.isArray(list)) return [];
    return list.map(normalizeBrandKit).filter((kit) => kit && kit.id && kit.name).slice(0, MAX_KITS);
  } catch (e) {
    return [];
  }
}

const newKitId = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 10);

function writeKits(storage, kits) {
  try {
    storage.setItem(STORAGE_KEY, JSON.stringify(kits));
    return true;
  } catch (e) {
    return false;
  }
}

/* 同じ id、次に同じ名前のキットを上書きし、どちらも無ければ追加する */
export function saveBrandKit(storage, input) {
  const kit = normalizeBrandKit(input);
  if (!kit || !kit.name) return { ok: false, error: "キット名を入力してください。" };
  const kits = loadBrandKits(storage);
  let at = kits.findIndex((other) => other.id === kit.id);
  if (at < 0) at = kits.findIndex((other) => other.name === kit.name);
  if (at < 0 && kits.length >= MAX_KITS) return { ok: false, error: "保存できるキットは" + MAX_KITS + "件までです。不要なキットを削除してください。" };
  kit.id = at < 0 ? newKitId() : kits[at].id;
  if (at < 0) kits.push(kit);
  else kits[at] = kit;
  if (!writeKits(storage, kits)) return { ok: false, error: "ブラウザの保存容量が不足しているため、キットを保存できませんでした。" };
  return { ok: true, kit, kits };
}

export function deleteBrandKit(storage, id) {
  const kits = loadBrandKits(storage);
  const rest = kits.filter((kit) => kit.id !== id);
  if (rest.length === kits.length) return { ok: false, error: "削除するキットが見つかりません。" };
  if (!writeKits(storage, rest)) return { ok: false, error: "キットを削除できませんでした。" };
  return { ok: true, kits: rest };
}

/* ---------- 配置 ---------- */

/* ロゴを置く位置と大きさ(pt)。縦横比を保って枠いっぱいに収め、右端をそろえる */
export function computeLogoPlacement(slideIndex, logoWidth, logoHeight, position) {
  if (position === "none" || !LOGO_POSITIONS.includes(position) || !(logoWidth > 0) || !(logoHeight > 0)) return null;
  if (slideIndex !== 0 && position !== "all_corners") return null;
  const box = slideIndex === 0 ? COVER_BOX : PAGE_BOX;
  const scale = Math.min(box.maxW / logoWidth, box.maxH / logoHeight);
  const w = logoWidth * scale, h = logoHeight * scale;
  return { x: SLIDE_WIDTH - box.right - w, y: box.top, w, h };
}

/* ロゴを載せた scene の写しを返す。キャッシュしている scene は書き換えない */
export function applyBrandLogoToScene(scene, logo) {
  if (!scene || !logo || !logo.dataUrl) return scene;
  const size = logo.width > 0 && logo.height > 0 ? logo : readPngSize(logo.dataUrl);
  if (!size || !computeLogoPlacement(0, size.width, size.height, logo.position)) return scene;
  return {
    ...scene,
    slides: scene.slides.map((slide, index) => {
      const place = computeLogoPlacement(index, size.width, size.height, logo.position);
      if (!place) return slide;
      return { ...slide, elements: [...slide.elements, { kind: "image", name: LOGO_ELEMENT_NAME, ...place, src: logo.dataUrl }] };
    }),
  };
}

/* ---------- 画像の取り込み(ブラウザ専用) ---------- */

const logoError = (message) => Object.assign(new Error(message), { userMessage: message });

function logoKind(file) {
  const name = String(file.name || "").toLowerCase();
  if (file.type === "image/svg+xml" || name.endsWith(".svg")) return "svg";
  if (file.type === "image/png" || name.endsWith(".png")) return "raster";
  if (file.type === "image/jpeg" || /\.jpe?g$/.test(name)) return "raster";
  return null;
}

/* width / height の無いSVGは大きさが決まらないので、viewBox の縦横比で描画寸法を書き込む */
function sizedSvg(svg) {
  const doc = new DOMParser().parseFromString(svg, "image/svg+xml");
  const root = doc.documentElement;
  if (doc.getElementsByTagName("parsererror").length || root.localName !== "svg") throw logoError("SVGファイルとして読み取れません。");
  const units = { "": 1, px: 1, pt: 4 / 3, pc: 16, mm: 96 / 25.4, cm: 96 / 2.54, in: 96 };
  const length = (name) => {
    const match = /^\s*([\d.]+(?:e[+-]?\d+)?)\s*(px|pt|pc|mm|cm|in)?\s*$/i.exec(root.getAttribute(name) || "");
    return match ? Number(match[1]) * units[(match[2] || "").toLowerCase()] : 0;
  };
  const box = (root.getAttribute("viewBox") || "").trim().split(/[\s,]+/).map(Number);
  let width = length("width"), height = length("height");
  if (box.length === 4 && box[2] > 0 && box[3] > 0) {
    width = box[2];
    height = box[3];
  } else if (width > 0 && height > 0) {
    root.setAttribute("viewBox", "0 0 " + width + " " + height);
  } else {
    throw logoError("SVGの大きさが分かりません。viewBox か width / height を指定してください。");
  }
  const scale = Math.min(LOGO_MAX_WIDTH / width, LOGO_MAX_HEIGHT / height);
  const target = { width: Math.max(1, Math.round(width * scale)), height: Math.max(1, Math.round(height * scale)) };
  root.setAttribute("width", String(target.width));
  root.setAttribute("height", String(target.height));
  return { markup: new XMLSerializer().serializeToString(doc), ...target };
}

/* PNG / JPEG / SVG を 512×256 以内の透過 PNG にする。失敗は userMessage 付きの例外 */
export async function rasterizeLogoFile(file) {
  const kind = file ? logoKind(file) : null;
  if (!kind) throw logoError("ロゴは PNG・JPEG・SVG のファイルを選んでください。");
  if (file.size > MAX_LOGO_FILE_BYTES) throw logoError("ロゴのファイルが大きすぎます（2MiBまで）。");
  let blob = file, target = null;
  if (kind === "svg") {
    const checked = sanitizeSvgText(await file.text());
    if (!checked.ok) throw logoError(checked.error);
    target = sizedSvg(checked.svg);
    blob = new Blob([target.markup], { type: "image/svg+xml;charset=utf-8" });
  }
  const url = URL.createObjectURL(blob);
  try {
    const image = new Image();
    image.src = url;
    try { await image.decode(); } catch (e) { throw logoError("画像を読み込めませんでした。ファイルが壊れていないか確認してください。"); }
    let { width, height } = target || {};
    if (!target) {
      const scale = Math.min(1, LOGO_MAX_WIDTH / image.naturalWidth, LOGO_MAX_HEIGHT / image.naturalHeight);
      width = Math.max(1, Math.round(image.naturalWidth * scale));
      height = Math.max(1, Math.round(image.naturalHeight * scale));
    }
    const canvas = document.createElement("canvas");
    for (;;) {
      canvas.width = width;
      canvas.height = height;
      canvas.getContext("2d").drawImage(image, 0, 0, width, height);
      const dataUrl = canvas.toDataURL("image/png");
      if (dataUrl.length <= MAX_LOGO_DATA_URL_CHARS && readPngSize(dataUrl)) return { dataUrl, width, height };
      if (width <= 16 || height <= 16) throw logoError("ロゴを小さな画像にできませんでした。別のファイルをお試しください。");
      // 写真のように圧縮しにくい画像は、上限に収まるまで寸法を下げる
      width = Math.round(width * 0.85);
      height = Math.round(height * 0.85);
    }
  } finally {
    URL.revokeObjectURL(url);
  }
}
