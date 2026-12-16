import { estWidth } from "./width_table.js";
// anim_timeline.js は通常の <script>(index.html)がグローバル AnimTimeline に置く。node からも読める形のため ESM にしていない
const { groupIds, slideMode, autoSchedule, clickSchedule, scheduleFor, runSchedule, SLIDE_FADE_MS } = globalThis.AnimTimeline;
import { createPresenter, createStageTilt } from "./present.js";
import { createVideoExporter } from "./video_export.js";
import { parseMarkdownToContent, SAMPLE_MARKDOWN } from "./markdown_import.js";
import { renderSlideImages, downloadName, TOO_LARGE_MESSAGE } from "./slide_export.js";
import { applyBrandLogoToScene, deleteBrandKit, exportBrandKitJson, loadBrandKits, MAX_KIT_FILE_BYTES,
  normalizeBrandKit, normalizeLogoState, rasterizeLogoFile, saveBrandKit, STORAGE_KEY as BRAND_STORAGE_KEY,
  validateBrandKitImport } from "./brand_kit.js";
import { NOTE_MAX_CHARS, assignNotes, isValidNotes, limitNoteInput, noteAt, setNote } from "./speaker_notes.js";
// design_state.js も通常の <script>(index.html)がグローバル DesignState に置く(node --test から require するため)
const DS = globalThis.DesignState;

const $ = (s) => document.querySelector(s);
const SVGNS = "http://www.w3.org/2000/svg";
const DRAFT_KEY = "slide-studio-draft-v1";   // 旧形式(移行元。読むだけで書かない・消さない)
const MAX_JSON_BYTES = 900 * 1024;
const charCount = (value) => Array.from(value).length;
const CAT_LABEL = { all: "すべて", business: "ビジネス", minimal: "シンプル", creative: "クリエイティブ", "3d": "3D・立体" };

const state = {
  templates: [], sample: null, styles: [], colors: [], fontStyles: [], fontRoles: {}, fontsReady: new Set(),
  templateId: null, content: null, activeSlide: 0,
  filter: { q: "", cat: "all" },
  scenes: new Map(), lastScene: new Map(),
  saveOk: true,
  starters: [], purposeId: null, undoSnapshot: null,
  logo: { dataUrl: "", position: "all_corners" },   // ブランドロゴ。content には入れず、下書きに別の項目で持つ
};

function toast(msg, isError) {
  const box = $("#toasts");
  const el = document.createElement("div");
  el.className = "toast" + (isError ? " is-error" : "");
  el.textContent = msg;
  box.appendChild(el);
  while (box.children.length > 3) box.firstChild.remove();
  setTimeout(() => el.remove(), 4200);
}

/* ---------- icons(飾りのインライン SVG。名前はボタンの文字が持つ) ---------- */
const ICON_ARROW = "M5 12h14M13 6l6 6-6 6";
function icon(d) {
  const svg = document.createElementNS(SVGNS, "svg");
  for (const [k, v] of Object.entries({ class: "icon", width: "16", height: "16", viewBox: "0 0 24 24", "aria-hidden": "true",
    focusable: "false", fill: "none", stroke: "currentColor", "stroke-width": "1.75", "stroke-linecap": "round", "stroke-linejoin": "round" })) svg.setAttribute(k, v);
  const path = document.createElementNS(SVGNS, "path");
  path.setAttribute("d", d);
  svg.appendChild(path);
  return svg;
}

/* ---------- path access ---------- */
function getPath(obj, path) {
  if (typeof path !== "string") return "";   // 不正な binding(数値など)で描画を止めない
  let cur = obj;
  for (const part of path.split(".")) {
    if (/^\d+$/.test(part)) {
      const i = Number(part);
      if (!Array.isArray(cur) || i >= cur.length) return "";
      cur = cur[i];
    } else {
      if (cur == null || typeof cur !== "object" || !(part in cur)) return "";
      cur = cur[part];
    }
  }
  return typeof cur === "string" ? cur : "";
}

function setPath(obj, path, value) {
  if (typeof path !== "string") return false;
  let cur = obj;
  const parts = path.split(".");
  for (let k = 0; k < parts.length - 1; k++) {
    if (cur == null || typeof cur !== "object") return false;
    const part = parts[k];
    if (/^\d+$/.test(part)) cur = cur[Number(part)];
    else cur = cur[part];
  }
  const last = parts[parts.length - 1];
  if (cur == null || typeof cur !== "object") return false;
  if (/^\d+$/.test(last)) cur[Number(last)] = value;
  else cur[last] = value;
  return true;
}

/* ---------- design(配色・密度・動き。既定値のキーは content に書かない) ---------- */
const DESIGN_DEFAULT = DS.DEFAULT;
const VARIANT_FALLBACK = [
  { id: "default", name: "標準" }, { id: "alt1", name: "配色A" }, { id: "alt2", name: "配色B" }, { id: "alt3", name: "配色C" },
];
const DENSITY_LABEL = { relaxed: "ゆったり", standard: "標準", compact: "詰め" };
const DENSITY_NOTE = {
  relaxed: "文字を大きめに。1つの欄に入る文字数は少なめです。",
  standard: "テンプレートの標準です。",
  compact: "文字を小さめに。たくさん入れられます。",
};
const ANIM_LABEL = { none: "なし", subtle: "控えめ", standard: "標準", presenter: "発表向け" };
const ANIM_NOTE = {
  none: "動きをつけません。",
  subtle: "ページの切り替えだけ、ふわっと変わります。",
  standard: "切り替えに加えて、内容が順番に自動で現れます。",
  presenter: "クリックするたびに内容が1つずつ現れます。区切りのページは上へスライドします。",
};
/* 推奨文字数は scene 応答の recommended(その密度の値)を使う。scene 到着前だけ標準値 */
const STANDARD_REC = { card_desc: 15, stat_label: 10, timeline_desc: 12 };
/* プレビューの行間(PowerPoint の行間 1.2 / 標準 / 1.0 に対応する近似) */
const LINE_HEIGHT = { relaxed: 1.43, standard: 1.25, compact: 1.19 };

const designOf = (content) => DS.normalize(content && content.design);
/* 画面に出す design は状態機械の desired(選択表示)。content.design は常に committed の写し(projectCommitted) */
const currentDesign = () => designStore.state.desired;
function recFor(role, fallback) {
  const scene = state.templateId ? state.scenes.get(sceneKey(state.templateId, currentDesign())) : null;
  const rec = scene && scene.recommended;
  if (rec && Number.isInteger(rec[role])) return rec[role];
  return STANDARD_REC[role] || fallback;
}

/* ---------- field definitions ---------- */
function fieldDefs(slide) {
  const F = (label, path, extra) => Object.assign({ label, path }, extra || {});
  switch (slide) {
    case 0: return [{ title: "表紙タイトル", fields: [
      F("上段", "title_top", { max: 6 }),
      F("中段", "title_mid", { max: 8 }),
      F("下段", "title_bottom", { max: 8 }) ] },
      { title: "サブタイトル", fields: [ F("サブタイトル", "subtitle", { max: 30, multiline: true }) ] }];
    case 1: return [0, 1, 2].map((i) => ({ title: "セクション" + (i + 1), fields: [
      F("番号", "sections." + i + ".number"),
      F("名前", "sections." + i + ".name", { max: 10 }) ] }));
    case 2: case 4: case 7: {
      const si = slide === 2 ? 0 : slide === 4 ? 1 : 2;
      const num = String(si + 1).padStart(2, "0");
      return [{ title: "区切り " + num, fields: [
        F("番号", "sections." + si + ".number"),
        F("名前", "sections." + si + ".name", { max: 10 }),
        F("サブタイトル（共通）", "subtitle", { max: 30 }),
        F("説明", "sections." + si + ".slides.0.body", { max: 40, multiline: true }) ] }];
    }
    case 3: return [{ title: "見出し", fields: [
      F("上段", "sections.0.slides.0.title_top", { max: 4 }),
      F("下段", "sections.0.slides.0.title_bottom", { max: 8 }),
      F("小見出し", "sections.0.slides.0.subtitle", { max: 15 }) ] },
      { title: "本文", fields: [
      F("詳細", "sections.0.slides.0.detail", { max: 50, multiline: true }),
      F("補足", "sections.0.slides.0.body", { max: 40, multiline: true }) ] }];
    case 5: {
      const groups = [{ title: "見出し", fields: [
        F("タイトル", "sections.1.slides.0.title", { max: 15 }),
        F("説明", "sections.1.slides.0.body", { max: 40, multiline: true }) ] }];
      for (let i = 0; i < 4; i++) groups.push({ title: "カード" + (i + 1), fields: [
        F("タイトル", "sections.1.slides.0.cards." + i + ".0", { rec: 6 }),
        F("説明", "sections.1.slides.0.cards." + i + ".1", { rec: recFor("card_desc", 15), multiline: true }) ] });
      return groups;
    }
    case 6: {
      const groups = [];
      for (let i = 0; i < 3; i++) groups.push({ title: "数値" + (i + 1), fields: [
        F("数値", "sections.1.slides.1.stats." + i + ".0", { rec: 5 }),
        F("ラベル", "sections.1.slides.1.stats." + i + ".1", { rec: recFor("stat_label", 10) }) ] });
      return groups;
    }
    case 8: {
      const groups = [{ title: "見出し", fields: [
        F("タイトル", "sections.2.slides.0.title", { max: 15 }),
        F("説明", "sections.2.slides.0.body", { max: 40, multiline: true }) ] }];
      for (let i = 0; i < 3; i++) groups.push({ title: "手順" + (i + 1), fields: [
        F("年号・番号", "sections.2.slides.0.timeline." + i + ".0", { rec: 4 }),
        F("見出し", "sections.2.slides.0.timeline." + i + ".1", { rec: 8 }),
        F("説明", "sections.2.slides.0.timeline." + i + ".2", { rec: recFor("timeline_desc", 12), multiline: true }) ] });
      return groups;
    }
    case 9: return [{ title: "締め", fields: [
      F("メッセージ", "closing_quote", { max: 30, multiline: true }) ] }];
    default: return [];
  }
}

/* ---------- draft ----------
   下書きはタブごとのキー slide-studio-draft-v2:<id> にだけ書く。他のタブのキー・旧 v1 キー・退避キー
   (slide-studio-draft-v1-recovered*)には書かない(旧キーは読むだけ)。下書きキーへの書き込みは writeDraft() だけ。
   出自の規則: あるキーに書いてよいのは、そのキーから読み込んだ内容(または新規)に由来する編集だけ。
   起動時・一覧から開いた時、表示する下書きの出自が自分のキーでなければ必ず新しいキーを割り当てる。
   自動の削除はしない(消すのは一覧の「削除」で利用者が確認した時だけ)。
   書き込みに失敗したら dirty のまま「未保存」と JSON 保存を出し、編集のたびと離脱時に再試行する。
   未保存の変更がある間は別の下書きへ切り替えない。 */
const DRAFT_V2_PREFIX = "slide-studio-draft-v2:";
const DRAFT_RECOVERY_PREFIX = "slide-studio-draft-v1-recovered";
const DRAFT_TIDY_THRESHOLD = 20;
const TAB_ID_KEY = "slide-studio-tab-id";
let saveTimer = null;
let contentRevision = 0;
let draftDirty = false;        // まだ下書きへ書けていない変更がある
const freshDraftKey = () => DRAFT_V2_PREFIX + (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + "-" + Math.random().toString(16).slice(2));
/* 再読み込みの時だけ、このタブが前に書いていたキー(出自が同じなら使い続ける候補) */
const reloadDraftKey = (() => {
  try {
    const nav = performance.getEntriesByType && performance.getEntriesByType("navigation")[0];
    const id = nav && nav.type === "reload" ? sessionStorage.getItem(TAB_ID_KEY) : null;
    return id ? DRAFT_V2_PREFIX + id : null;
  } catch (e) { return null; }
})();
let ownDraftKey = freshDraftKey();
function useDraftKey(key) {
  ownDraftKey = key;
  try { sessionStorage.setItem(TAB_ID_KEY, key.slice(DRAFT_V2_PREFIX.length)); } catch (e) { /* 次の読み込みで新しいキーになるだけ */ }
}
useDraftKey(ownDraftKey);

/* localStorage の下書き系キーを全て読む(読むだけ)。kind: own / v2 / v1 / recovered */
function listDrafts() {
  const out = [];
  let n = 0;
  try { n = localStorage.length; } catch (e) { return out; }
  for (let i = 0; i < n; i++) {
    const key = localStorage.key(i);
    if (!key) continue;
    let kind = null;
    if (key === ownDraftKey) kind = "own";
    else if (key.startsWith(DRAFT_V2_PREFIX)) kind = "v2";
    else if (key === DRAFT_KEY) kind = "v1";
    else if (key.startsWith(DRAFT_RECOVERY_PREFIX)) kind = "recovered";
    if (!kind) continue;
    const raw = localStorage.getItem(key);
    let draft = null;
    try {
      const d = JSON.parse(raw);
      if (d && (d.v === 1 || d.v === 2) && d.content && typeof d.content === "object" && !Array.isArray(d.content)) draft = d;
    } catch (e) { draft = null; }
    const savedAt = draft && Number.isFinite(draft.savedAt) ? draft.savedAt : 0;
    out.push({ key, kind, raw, draft, savedAt });
  }
  // 旧 v1 キー: 内容に保存時刻(savedAt)があればそれで比べる。無ければ、v2 の各下書きが「書いた瞬間の v1 の指紋」
  // (legacySeen)を持つので、最新の v2 が書いた時に見ていない v1(その後に旧版のタブ等が書いた物)だけを最新とみなす
  const v1 = out.find((d) => d.kind === "v1");
  if (v1 && !(v1.draft && Number.isFinite(v1.draft.savedAt))) {
    const newestV2 = out.filter((d) => d.kind === "v2" || d.kind === "own").sort((a, b) => b.savedAt - a.savedAt)[0];
    if (!newestV2 || !newestV2.draft || newestV2.draft.legacySeen !== hashText(v1.raw)) v1.savedAt = Date.now();
  }
  return out.sort((a, b) => b.savedAt - a.savedAt);
}

function hashText(text) {
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0;
  return text.length + ":" + h.toString(36);
}
/* 書き込む瞬間の v1 の指紋(下書きに入れる) */
function currentLegacySeen() {
  try { const raw = localStorage.getItem(DRAFT_KEY); return raw === null ? null : hashText(raw); } catch (e) { return null; }
}

function writeDraft(json) {
  try {
    localStorage.setItem(ownDraftKey, json);
  } catch (e) {
    return false;              // 何も消さない
  }
  purgeOldTrash();
  return true;
}

/* ---------- ごみ箱 ----------
   一覧の「削除」は本体キーを直接消さず、まず今の値を slide-studio-draft-trash:<元キー>:<時刻> に写す。
   写せた時だけ元キーを読み直し、写した値と同じなら元キーを消す(違えば元キーもごみ箱のコピーも残す)。
   本体キーの removeItem はこの経路だけ。ごみ箱は 30 日を過ぎた物だけ、自タブの書き込み成功後に空にする。 */
const DRAFT_TRASH_PREFIX = "slide-studio-draft-trash:";
const TRASH_KEEP_MS = 30 * 24 * 60 * 60 * 1000;

function listTrash() {
  const out = [];
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i);
      if (!key || !key.startsWith(DRAFT_TRASH_PREFIX)) continue;
      const rest = key.slice(DRAFT_TRASH_PREFIX.length);
      const at = rest.lastIndexOf(":");
      const trashedAt = Number(rest.slice(at + 1));
      out.push({ key, origin: rest.slice(0, at), trashedAt: Number.isFinite(trashedAt) ? trashedAt : 0, raw: localStorage.getItem(key) });
    }
  } catch (e) { /* 読めなければ空 */ }
  return out.sort((a, b) => b.trashedAt - a.trashedAt);
}

function purgeOldTrash() {
  try {
    for (const t of listTrash()) if (t.trashedAt < Date.now() - TRASH_KEEP_MS) localStorage.removeItem(t.key);
  } catch (e) { /* 空にできなくても保存は成功している */ }
}

function restoreFromTrash(t) {
  try {
    localStorage.setItem(freshDraftKey(), t.raw);   // 新しいキーへ書き戻す(元キーや他のキーには書かない)
  } catch (e) {
    toast("容量が不足しているため元に戻せませんでした。JSONとして保存してください。", true);
    return;
  }
  try { localStorage.removeItem(t.key); } catch (e) { /* ごみ箱に残るだけ */ }
  toast("下書きを元に戻しました。");
  renderDrafts();
}

function purgeTrashItem(t) {
  if (!window.confirm("ごみ箱からこの下書きを完全に削除します。元に戻せません。よろしいですか？")) return;
  try { localStorage.removeItem(t.key); } catch (e) { toast("削除できませんでした。", true); }
  renderDrafts();
}

function renderTrash(box) {
  const items = listTrash();
  if (!items.length) return;
  const sec = document.createElement("section");
  sec.className = "draft-card draft-trash";
  const h = document.createElement("h2");
  h.style.fontSize = "16px";
  h.textContent = "ごみ箱（" + items.length + "件）";
  const note = document.createElement("p");
  note.textContent = "削除した下書きは 30 日間ここに残ります。";
  const list = document.createElement("ul");
  list.style.cssText = "list-style:none;padding:0;margin:8px 0 0;display:grid;gap:8px";
  items.forEach((t, i) => {
    const li = document.createElement("li");
    li.style.cssText = "display:flex;flex-wrap:wrap;gap:8px;align-items:center";
    let title = "";
    try { const d = JSON.parse(t.raw); title = [d.content.title_top, d.content.title_mid, d.content.title_bottom].filter((x) => typeof x === "string" && x).join(" "); } catch (e) { title = ""; }
    const label = document.createElement("span");
    label.textContent = (title ? "「" + title + "」" : "下書き") + "（" + (t.trashedAt ? new Date(t.trashedAt).toLocaleString("ja-JP") : "日時不明") + "に削除）";
    const mk = (text, fn) => { const b = document.createElement("button"); b.type = "button"; b.className = "btn"; b.textContent = text; b.addEventListener("click", fn); return b; };
    li.append(label, mk("元に戻す", () => restoreFromTrash(t)), mk("JSONとして保存", () => downloadDraftRaw(t.raw, "trash-" + (i + 1) + ".json")),
      mk("完全に削除", () => purgeTrashItem(t)));
    list.appendChild(li);
  });
  sec.append(h, note, list);
  box.appendChild(sec);
}

/* 一覧の「削除」: 自分以外の v2 キーをごみ箱へ移す(旧 v1・退避キーは読むだけ)。上の ごみ箱 の手順だけで本体キーを消す */
function deleteDraft(entry) {
  if (entry.kind !== "v2" || entry.key === ownDraftKey) return;
  if (!window.confirm("この下書きをごみ箱へ移します（30 日間は元に戻せます）。よろしいですか？")) return;
  try {
    const current = localStorage.getItem(entry.key);
    // 一覧を出した後に別のタブが書き換えていたら移さない
    if (current !== entry.raw) { toast("この下書きは別のタブで更新されました。一覧を読み直しました。", true); renderDrafts(); return; }
    try {
      localStorage.setItem(DRAFT_TRASH_PREFIX + entry.key + ":" + Date.now(), current);
    } catch (e) {
      toast("容量が不足しているため削除できませんでした。不要な下書きをJSONとして保存してから、もう一度お試しください。", true);
      return;
    }
    // 写した後に元キーが変わっていたら(別のタブの新稿)元キーは残す。削除前の内容はごみ箱に残る
    if (localStorage.getItem(entry.key) === current) localStorage.removeItem(entry.key);
    else toast("この下書きは別のタブで更新されたため残しました。削除前の内容はごみ箱にあります。", true);
  } catch (e) { toast("削除できませんでした。", true); }
  renderDrafts();
}

function persistDraft() {
  clearTimeout(saveTimer);
  saveTimer = null;
  const el = $("#save-status");
  if (el) el.dataset.draftKey = ownDraftKey;
  if (!state.content) return;
  const draft = {
    v: 2, savedAt: Date.now(), legacySeen: currentLegacySeen(), templateId: state.templateId, content: state.content, activeSlide: state.activeSlide,
  };
  if (state.purposeId) draft.purposeId = state.purposeId;
  if (state.logo.dataUrl) draft.brandLogo = state.logo;
  let ok = false;
  try { ok = writeDraft(JSON.stringify(draft)); } catch (e) { ok = false; }
  if (!ok && draft.brandLogo) {       // 容量不足でも、文章の下書きはロゴを外して残す
    delete draft.brandLogo;
    try { ok = writeDraft(JSON.stringify(draft)); } catch (e) { ok = false; }
    if (ok) toast("容量が不足しているため、ロゴは下書きに保存できませんでした。再読み込み後はもう一度選んでください。", true);
  }
  state.saveOk = ok;
  if (ok) {
    draftDirty = false;
    if (el) { el.textContent = "保存済み"; el.className = "save-status is-saved"; }
    $("#draft-quota").classList.add("hidden");
  } else {
    if (el) { el.textContent = "未保存"; el.className = "save-status is-error"; }
    $("#draft-quota").classList.remove("hidden");
  }
}

function saveDraft() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(persistDraft, 300);
}

/* 下書きの文字列を JSON として保存する(content が読めればそれを、読めなければ元の文字列のまま) */
function downloadDraftRaw(raw, filename) {
  let text = raw, ok = false;
  try {
    const d = JSON.parse(raw);
    text = JSON.stringify(d && typeof d === "object" && d.content && typeof d.content === "object" ? d.content : d, null, 2);
    ok = true;
  } catch (e) { ok = false; }
  downloadBlob(new Blob([text], { type: ok ? "application/json" : "text/plain" }), filename || "recovered-draft.json");
}

/* 元どおりに戻せなかった下書きの通知(一度だけ)。元の内容はそのキーに残っており、JSON として保存できる */
let unrestoredRaw = null;
function showRecoveryNotice(raw) {
  if (unrestoredRaw !== null) return;
  unrestoredRaw = raw;
  $("#draft-recovery").classList.remove("hidden");
}
function saveCurrentAsJson() {
  if (!state.content) return;
  downloadBlob(new Blob([JSON.stringify(state.content, null, 2)], { type: "application/json" }), "slide-content.json");
}

/* 下書きを state に戻す。サーバ検証の成否に関わらず保存されている内容をそのまま戻し(上限超えの欄は入力チェックで示し、
   書き出しで止める)、欠けた構造だけ記入例で補う。元どおりに戻せない所がある時は通知する(元の下書きはそのキーに残る) */
function applyDraft(entry) {
  const draft = entry.draft;
  const { content, lossy } = restoreDraftContent(state.sample, draft.content);
  const knownTemplate = typeof draft.templateId === "string" && state.templates.some((t) => t.id === draft.templateId);
  const notesIntact = isValidNotes(draft.content.notes);
  assignNotes(content, content.notes);
  const designIntact = JSON.stringify(DS.toContent(designOf(content))) === JSON.stringify(draft.content.design === undefined ? null : draft.content.design);
  // 欠落の補完・型の補正・記入例での穴埋めなしに、保存されていた内容そのままを戻せたか
  const exact = knownTemplate && !lossy && designIntact && notesIntact && JSON.stringify(content) === JSON.stringify(draft.content);
  if (!(knownTemplate && !lossy && designIntact && notesIntact)) showRecoveryNotice(entry.raw);
  if (!designIntact) {            // 不正な design は使える値(既定を含む)に直して戻す
    const fixed = DS.toContent(designOf(content));
    if (fixed) content.design = fixed;
    else delete content.design;
  }
  state.templateId = knownTemplate ? draft.templateId : null;
  state.content = content;
  state.logo = normalizeLogoState(draft.brandLogo);
  designStore.dispatch({ type: "load", templateId: state.templateId, design: designOf(content) });
  state.activeSlide = Number.isInteger(draft.activeSlide) ? Math.min(Math.max(draft.activeSlide, 0), 9) : 0;
  state.purposeId = typeof draft.purposeId === "string" && draft.purposeId ? draft.purposeId : null;
  state.restoredDraft = true;
  // サーバ検証は案内のためだけに使う(結果で内容を捨てない)
  postJson("/api/validate", { content, draft: true }).then(({ res }) => {
    if (!res.ok || lengthErrors().length) toast("下書きを復元しました。文字数の上限を超えた欄があります。入力チェックから該当の欄へ移動して直してください。", true);
  }).catch(() => {});
  return exact;
}

/* 起動時: 自分以外も含めた下書き(v2 と旧 v1)のうち最新を戻す。読めない物は戻さず通知する。退避キーは一覧に出すだけ */
function restoreLatestDraft() {
  const latest = listDrafts().find((d) => d.kind !== "recovered");
  if (!latest) return;
  if (!latest.draft) { showRecoveryNotice(latest.raw); return; }   // 読めない下書きは新しいキーで始め、元のキーは触らない
  const exact = applyDraft(latest);
  // 出自の規則: このタブの前のキー(再読み込み)の内容をそのまま戻せた時だけ、そのキーを使い続ける。
  // 部分的にしか戻せなかった時は新しいキーに書き、元のキーは残す
  if (exact && reloadDraftKey && latest.key === reloadDraftKey) useDraftKey(reloadDraftKey);
}

/* 他の下書きを開く: このタブは新しいキーに書き始める(今のキーの内容はそのまま残る) */
function openOtherDraft(entry) {
  // 未保存のまま切り替えない: 保存待ちはここで書き込み、書けなければ開かない
  if (saveTimer || draftDirty) persistDraft();
  if (draftDirty) {
    toast("未保存の変更があります。JSON として保存するか、保存できる状態にしてから開いてください。", true);
    $("#draft-quota").classList.remove("hidden");
    return;
  }
  useDraftKey(freshDraftKey());
  applyDraft(entry);
  if (state.templateId) selectTemplate(state.templateId);
  else showView("gallery");
}

/* 下書きを記入例の形に重ねて戻す。下書きにある値は(文字数の上限を超えていても)そのまま使い、欠けた所だけ記入例で埋める。
   型が合わず捨てる値があった時は lossy(呼び出し側が元の下書きを退避する) */
function restoreDraftContent(base, draft) {
  let lossy = false;
  const merge = (b, d) => {
    if (d === undefined) return structuredClone(b);
    if (Array.isArray(b)) {
      if (!Array.isArray(d)) { lossy = true; return structuredClone(b); }
      const out = b.map((x, i) => (i < d.length ? merge(x, d[i]) : structuredClone(x)));
      return out.concat(structuredClone(d.slice(b.length)));
    }
    if (b && typeof b === "object") {
      if (!d || typeof d !== "object" || Array.isArray(d)) { lossy = true; return structuredClone(b); }
      const out = structuredClone(d);
      for (const k of Object.keys(b)) out[k] = merge(b[k], d[k]);
      return out;
    }
    if (typeof d !== typeof b) { lossy = true; return b; }
    return d;
  };
  const content = merge(base, draft);
  return { content, lossy };
}

function markDirty() {
  contentRevision++;
  draftDirty = true;
  const el = $("#save-status");
  if (el) { el.textContent = "保存中…"; el.className = "save-status"; }
  saveDraft();
}

/* ---------- views ---------- */
function showView(name) {
  if (name !== "editor") {
    cancelTemplateSelect();
    editorTilt.reset();
  }
  for (const v of ["gallery", "editor", "drafts"]) {
    $("#view-" + v).classList.toggle("hidden", v !== name);
  }
  document.querySelectorAll(".nav-item").forEach((b) => {
    const active = (name === "editor" && b.dataset.view === "gallery") || b.dataset.view === name;
    b.classList.toggle("is-active", active);
    if (active) b.setAttribute("aria-current", "page");
    else b.removeAttribute("aria-current");
  });
  $(".app").classList.toggle("is-editor", name === "editor");
  $("#crumb-top").textContent = name === "editor" ? "編集" : name === "drafts" ? "下書き" : "テンプレート";
  updateCrumbMeta(name);
  if (name === "drafts") renderDrafts();
  window.scrollTo(0, 0);
}

/* パンくずの 2 段目: 一覧の件数 / 編集中のテンプレート名 / 下書きの保存先 */
function updateCrumbMeta(view) {
  const el = $(".crumb-meta");
  if (!el) return;
  el.textContent = view === "editor" ? templateName(state.templateId)
    : view === "drafts" ? "このブラウザ" : "全" + state.templates.length + "種";
}

/* ---------- gallery ---------- */
function counts() {
  const c = { all: state.templates.length, business: 0, minimal: 0, creative: 0, "3d": 0 };
  for (const t of state.templates) if (c[t.category] != null) c[t.category]++;
  return c;
}

function renderPills() {
  const c = counts();
  const box = $("#pills");
  box.textContent = "";
  for (const key of Object.keys(CAT_LABEL)) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "pill" + (state.filter.cat === key ? " is-active" : "");
    b.textContent = CAT_LABEL[key] + "（" + (c[key] || 0) + "）";
    b.setAttribute("aria-pressed", state.filter.cat === key ? "true" : "false");
    b.addEventListener("click", () => { state.filter.cat = key; renderPills(); renderCards(); });
    box.appendChild(b);
  }
}

function filtered() {
  const q = state.filter.q.trim().toLowerCase();
  return state.templates.filter((t) => {
    if (state.filter.cat !== "all" && t.category !== state.filter.cat) return false;
    if (!q) return true;
    return (t.name + " " + t.description + " " + t.id.replaceAll("_", " ")).toLowerCase().includes(q);
  });
}

function renderCards() {
  const list = filtered();
  const box = $("#cards");
  box.textContent = "";
  $("#gallery-count").textContent = "全" + state.templates.length + "件中 " + list.length + "件を表示";
  $("#gallery-empty").classList.toggle("hidden", list.length !== 0);
  for (const t of list) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = "card";
    const thumb = document.createElement("span");
    thumb.className = "thumb";
    const img = document.createElement("img");
    img.alt = "";
    img.loading = "lazy";
    img.src = t.cover;
    img.addEventListener("error", () => {
      img.remove();
      const fb = document.createElement("span");
      fb.className = "thumb-fallback";
      fb.textContent = t.name;
      thumb.appendChild(fb);
    });
    thumb.appendChild(img);
    if (t.category === "3d") {
      const tag = document.createElement("span");
      tag.className = "tag-3d";
      tag.textContent = "3D";
      thumb.appendChild(tag);
    }
    const head = document.createElement("span");
    head.className = "card-head";
    const id = document.createElement("span");
    id.className = "card-id";
    id.textContent = "TEMPLATE " + t.id.split("_")[0];
    const name = document.createElement("span");
    name.className = "card-name";
    name.textContent = t.name;
    const desc = document.createElement("span");
    desc.className = "card-desc";
    desc.textContent = t.description;
    const meta = document.createElement("span");
    meta.className = "card-meta";
    const cat = document.createElement("span");
    cat.textContent = CAT_LABEL[t.category] || t.category;
    const pages = document.createElement("span");
    pages.textContent = "10枚";
    meta.appendChild(cat); meta.appendChild(pages);
    const use = document.createElement("span");
    use.className = "card-use";
    use.append("このテンプレートを使う", icon(ICON_ARROW));
    head.append(name, id);
    card.append(thumb, head, desc, meta, use);
    card.setAttribute("aria-label", t.name + "を使う");
    card.addEventListener("click", () => selectTemplate(t.id));
    box.appendChild(card);
  }
}

/* ---------- editor ---------- */
/* テンプレート切替は状態機械のイベント(templateSelect → templateRequest → templateResponse → templateApplied)。
   適用する design は応答時点の state で決まる(切替中に取り込んだ配色も消えない)。ギャラリーへ戻る・記入例を開くと打ち切る */
function selectTemplate(id) {
  if (!state.content) {
    state.content = structuredClone(state.sample);
    designStore.dispatch({ type: "load", templateId: state.templateId, design: designOf(state.content) });
  }
  $("#cards").setAttribute("aria-busy", "true");
  designStore.dispatch({ type: "templateSelect", templateId: id });
}
function cancelTemplateSelect() {
  designStore.dispatch({ type: "templateCancel" });
  $("#cards").removeAttribute("aria-busy");
}

function onTemplateApplied(e) {
  $("#cards").removeAttribute("aria-busy");
  state.templateId = e.templateId;
  if (e.fallback) toast("このテンプレートでは選んだ配色・密度を使えないため、標準に戻しました。");
  state.activeSlide = Number.isInteger(state.activeSlide) ? Math.min(Math.max(state.activeSlide, 0), 9) : 0;
  showView("editor");
  renderEditor();
  markDirty();
  // 復元した下書きに上限超えの欄があれば、その場で一覧を出して欄へ移動できるようにする
  const restored = state.restoredDraft;
  state.restoredDraft = false;
  const problems = restored ? lengthErrors() : [];
  if (problems.length) { showValidation(problems, "下書きに文字数の上限を超えた欄があります。直してから書き出してください。"); return; }
  $("#editor-title").setAttribute("tabindex", "-1");
  $("#editor-title").focus({ preventScroll: true });
}

function sceneUrl(id, d) {
  const q = new URLSearchParams();
  if (d.variant !== DESIGN_DEFAULT.variant) q.set("variant", d.variant);
  if (d.accent) q.set("accent", d.accent);
  if (d.density !== DESIGN_DEFAULT.density) q.set("density", d.density);
  if (d.animation !== DESIGN_DEFAULT.animation) q.set("animation", d.animation);
  const qs = q.toString();
  return "/api/templates/" + encodeURIComponent(id) + "/scene" + (qs ? "?" + qs : "");
}

/* 動きは scene の slides に影響しないので、キーに含めない(要求には付けて design.animation を返してもらう) */
function sceneKey(id, d) { return sceneUrl(id, { ...d, animation: DESIGN_DEFAULT.animation }); }

/* 同じキーの取得中の要求(key → Promise)。先読みと書き出しが並んでも取得は 1 本にし、
   後着の応答がキャッシュの scene を差し替えて KPI 画像の反映先が分かれるのを防ぐ */
const sceneInflight = new Map();

function ensureScene(id, design) {
  const key = sceneKey(id, design);
  if (state.scenes.has(key)) return Promise.resolve(state.scenes.get(key));
  if (sceneInflight.has(key)) return sceneInflight.get(key);
  const p = fetchScene(id, design, key);
  sceneInflight.set(key, p);
  const done = () => { if (sceneInflight.get(key) === p) sceneInflight.delete(key); };
  p.then(done, done);
  return p;
}

async function fetchScene(id, d, key) {
  const res = await fetch(sceneUrl(id, d));
  if (!res.ok) {
    let data = null;
    try { data = await res.json(); } catch (e) { data = null; }
    const err = new Error("scene failed");
    err.status = res.status;
    err.serverMessage = (data && ((data.details && data.details[0] && data.details[0].message) || data.error)) || "";
    throw err;
  }
  const scene = await res.json();
  if (!DS.isValidScene(scene)) {
    const err = new Error("invalid scene");
    err.status = res.status;
    err.serverMessage = DS.INVALID_SCENE_MESSAGE;
    throw err;
  }
  if (state.scenes.size >= 48) state.scenes.delete(state.scenes.keys().next().value);
  state.scenes.set(key, scene);
  state.lastScene.set(id, scene);
  return scene;
}

function currentScene() {
  if (!state.templateId) return null;
  return state.scenes.get(sceneKey(state.templateId, currentDesign())) || state.lastScene.get(state.templateId) || null;
}

function templateName(id) {
  const t = state.templates.find((x) => x.id === id);
  return t ? t.name : id || "";
}

const isArt3d = (id) => state.templates.some((t) => t.id === id && t.art3d === true);

/* ---------- 3D テンプレの KPI 背景(stats-art) ----------
   scene API の背景はテンプレート既定の数値で描かれているので、入力中の数値で作り直して画像だけ差し替える。
   きっかけは個々の操作ではなく描画のたびに呼ぶ syncStatsArt()。(テンプレート・配色/差し色/密度・数値)の組が変わった時だけ要求する。 */
const STATS_ART_DELAY_MS = 250;
const STATS_ART_CACHE_MAX = 16;
const statsArtTracker = DS.createStatsArtTracker();
const statsArtCache = new Map();   // 組 → PNG data URL
let statsArtPending = "";          // 待機中・要求中の組(要求が終われば成否を問わず空に戻し、失敗した組も次の同期で再要求する)
let statsArtTimer = null, statsArtAbort = null;
let statsArtQueued = null;         // 待機中(タイマー待ち)の要求 {key, templateId, body}
let statsArtRunning = null;        // 要求中の Promise(成否を問わず解決し、reject しない)
const STATS_ART_FLUSH_TIMEOUT_MS = 15000;
const STATS_ART_UNSYNCED_MESSAGE = "3Dグラフを現在の数値に合わせられなかったため、書き出しを中止しました。サーバーの起動を確認して、もう一度お試しください。";

/* (テンプレート・配色/差し色/密度・数値)の組 */
const statsOf = (content) => [0, 1, 2].map((i) => [0, 1].map((j) => getPath(content, "sections.1.slides.1.stats." + i + "." + j)));
const statsArtKey = (templateId, design, content) =>
  JSON.stringify([templateId, design.variant, design.accent, design.density, statsOf(content)]);

function cancelStatsArt() {
  clearTimeout(statsArtTimer);
  statsArtTimer = null;
  statsArtQueued = null;
  if (statsArtAbort) statsArtAbort.abort();
  statsArtAbort = null;
  statsArtPending = "";
  statsArtTracker.cancel();
}

function syncStatsArt() {
  const templateId = state.templateId;
  if (!state.content || !isArt3d(templateId)) { cancelStatsArt(); return; }
  const design = designStore.state.committed;
  const key = statsArtKey(templateId, design, state.content);
  const src = statsArtCache.get(key);
  if (src) {
    cancelStatsArt();
    DS.applyStatsArtToScene(state.scenes.get(sceneKey(templateId, design)), DS.STATS_SLIDE_INDEX, src);
    return;
  }
  if (key === statsArtPending) return;
  cancelStatsArt();
  statsArtPending = key;
  statsArtQueued = { key, templateId, body: { stats: statsOf(state.content), design } };
  statsArtTimer = setTimeout(startStatsArt, STATS_ART_DELAY_MS);
}

/* 待機中の要求を今すぐ送る(タイマー満了時と flushStatsArt から) */
function startStatsArt() {
  const q = statsArtQueued;
  clearTimeout(statsArtTimer);
  statsArtTimer = null;
  statsArtQueued = null;
  if (!q) return statsArtRunning || Promise.resolve();
  const p = requestStatsArt(q.key, q.templateId, q.body);
  statsArtRunning = p;
  const done = () => { if (statsArtRunning === p) statsArtRunning = null; };
  p.then(done, done);
  return p;
}

/* 書き出し用: 最新の(テンプレート・配色・数値)の KPI 画像を scene に反映し終えるまで待つ。
   デバウンス中なら即送信、要求中ならその応答を待ち、反映できていなければ 1 回だけ要求し直す。
   reject はせず、反映できた(または非 3D で不要)なら true、失敗・時間切れなら false。
   target({templateId, design, content})は書き出す内容の写し。入力中の内容と食い違った場合も false */
async function flushStatsArt(target) {
  let timer = null;
  try {
    const expired = new Promise((resolve) => { timer = setTimeout(() => resolve(true), STATS_ART_FLUSH_TIMEOUT_MS); });
    const currentKey = () => statsArtKey(state.templateId, designStore.state.committed, state.content);
    const synced = () => {
      if (!(target ? isArt3d(target.templateId) : state.content && isArt3d(state.templateId))) return true;
      const key = currentKey();
      return (!target || statsArtKey(target.templateId, target.design, target.content) === key) && statsArtCache.has(key);
    };
    for (let attempt = 0; attempt < 2; attempt++) {
      syncStatsArt();                  // 最新の組に合わせる(キャッシュ済みならここで scene に差し替わる)
      if (statsArtQueued) startStatsArt();
      let running;
      // 取り消された古い要求を待っていた場合は、後を継いだ要求も待つ
      while ((running = statsArtRunning)) {
        if (await Promise.race([running.then(() => false, () => false), expired])) {
          console.warn("3D KPI プレビューの更新が時間切れになりました");
          return false;
        }
        if (statsArtRunning === running) statsArtRunning = null;
      }
      if (synced()) return true;
    }
  } catch (err) {
    console.warn("3D KPI プレビューを更新できませんでした", err);
  } finally {
    clearTimeout(timer);
  }
  return false;
}

/* 失敗(通信・400 など)は画面に出さず、今のプレビューを残す */
async function requestStatsArt(key, templateId, body) {
  const ticket = statsArtTracker.begin(templateId);
  const abort = statsArtAbort = new AbortController();
  try {
    const { res, data } = await postJson("/api/templates/" + encodeURIComponent(templateId) + "/stats-art", body, abort.signal);
    if (!statsArtTracker.isCurrent(ticket, state.templateId)) return;
    if (!res.ok || !data || !DS.isPngDataUrl(data.src)) { console.warn("3D KPI プレビューを更新できませんでした(HTTP " + res.status + ")"); return; }
    // 200 でも画像として読めない PNG はキャッシュに入れない(入れると同期済み扱いになり、書き出しから 3D 画像が消える)
    if (!(await DS.decodesAsImage(data.src))) { console.warn("3D KPI プレビューの画像を読み込めませんでした"); return; }
    if (abort.signal.aborted || !statsArtTracker.isCurrent(ticket, state.templateId)) return;
    if (statsArtCache.size >= STATS_ART_CACHE_MAX) statsArtCache.delete(statsArtCache.keys().next().value);
    statsArtCache.set(key, data.src);
    showStatsArt();
  } catch (err) {
    if (err.name !== "AbortError") console.warn("3D KPI プレビューを更新できませんでした", err);
  } finally {
    // 取り消されて後の要求に替わっていたら、後の要求の待機状態には触らない
    if (statsArtAbort === abort) { statsArtAbort = null; statsArtPending = ""; }
  }
}

/* 届いた画像を今の画面へ。配色などの確定待ちの間は描き直さない(確定時の描画で反映される) */
function showStatsArt() {
  syncStatsArt();
  if (DS.isPending(designStore.state)) return;
  updateRailThumbs();
  if (state.activeSlide === DS.STATS_SLIDE_INDEX) renderPreview();
  if (presenter && presenter.isOpen() && $("#present-stage").dataset.slide === String(DS.STATS_SLIDE_INDEX)) refreshPresent();
}

const editorTilt = createStageTilt($(".canvas-wrap"));

function renderEditor() {
  $("#editor-title").textContent = templateName(state.templateId);
  updateEditorSubtitle();
  syncStyleSelects();
  syncDesignPanel();
  renderRail();
  renderFields();
  renderPreview();
  renderUndo();
  renderQuality();
}

function renderRail() {
  const rail = $("#page-rail");
  const keepTop = rail.scrollTop, keepLeft = rail.scrollLeft;   // 作り直しで一覧の位置が先頭に戻らないようにする
  rail.textContent = "";
  syncStatsArt();
  const scene = withLogo(currentScene());
  for (let i = 0; i < 10; i++) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "rail-btn" + (i === state.activeSlide ? " is-active" : "");
    if (i === state.activeSlide) b.setAttribute("aria-current", "true");
    const thumb = document.createElement("span");
    thumb.className = "rail-thumb";
    thumb.setAttribute("aria-hidden", "true");
    const svg = document.createElementNS(SVGNS, "svg");
    svg.setAttribute("focusable", "false");
    drawThumb(svg, scene, i);
    thumb.appendChild(svg);
    const cap = document.createElement("span");
    cap.className = "rail-cap";
    const num = document.createElement("span");
    num.className = "rail-num";
    num.textContent = String(i + 1).padStart(2, "0");
    const label = document.createElement("span");
    label.className = "rail-title";
    const title = scene && scene.slides[i] ? scene.slides[i].title : "";
    label.textContent = title || ("ページ" + (i + 1));
    cap.append(num, label);
    b.append(thumb, cap);
    b.addEventListener("click", () => {
      state.activeSlide = i;
      renderRail(); renderFields(); renderPreview(); markDirty();
      $("#page-rail").children[i].focus({ preventScroll: true });
    });
    rail.appendChild(b);
  }
  rail.scrollTop = keepTop; rail.scrollLeft = keepLeft;
  const active = rail.children[state.activeSlide];
  if (active && rail.scrollWidth > rail.clientWidth) {
    rail.scrollLeft += active.getBoundingClientRect().left - rail.getBoundingClientRect().left - (rail.clientWidth - active.offsetWidth) / 2;
  }
  if (active && rail.scrollHeight > rail.clientHeight) {      // 縦並び: 選択中が隠れた時だけ一覧内をずらす(ページは動かさない)
    const box = rail.getBoundingClientRect(), item = active.getBoundingClientRect();
    if (item.top < box.top + 4) rail.scrollTop -= box.top + 4 - item.top;
    else if (item.bottom > box.bottom - 4) rail.scrollTop += item.bottom - box.bottom + 4;
  }
  const title = scene && scene.slides[state.activeSlide] ? scene.slides[state.activeSlide].title : "";
  $("#slide-counter").textContent = (state.activeSlide + 1) + " / 10 ・ " + title;
}

/* 入力中はボタンを作り直さず、サムネイルの中身だけを描き直す */
function updateRailThumbs() {
  syncStatsArt();
  const scene = withLogo(currentScene());
  document.querySelectorAll("#page-rail .rail-thumb svg").forEach((svg, i) => drawThumb(svg, scene, i));
}

/* ページ一覧用の簡易描画: 背景・図形・画像はプレビューと同じ。小さい文字は横棒にする(foreignObject と文字計測を使わない) */
const THUMB_TEXT_MIN = 28;
const THUMB_TEXT_CAP = 240;   // サムネイルに使う文字数の上限(UTF-16 単位)。大量の結合文字が来ても描画時間を一定に保つ
function drawThumb(svg, scene, index) {
  while (svg.firstChild) svg.firstChild.remove();
  const slide = scene && scene.slides[index];
  if (!slide) return;
  svg.setAttribute("viewBox", "0 0 " + scene.width + " " + scene.height);
  const add = (tag, attrs) => {
    const node = document.createElementNS(SVGNS, tag);
    for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v));
    svg.appendChild(node);
    return node;
  };
  add("rect", { x: 0, y: 0, width: scene.width, height: scene.height, fill: escColor(slide.background) || "#ffffff" });
  for (const el of slide.elements) {
    if (el.kind !== "text") { svg.appendChild(shapeNode(el)); continue; }
    if (el.fill) add("rect", { x: el.x, y: el.y, width: el.w, height: el.h, fill: escColor(el.fill) || "none" });
    const paras = el.paragraphs && el.paragraphs.length ? el.paragraphs : null;
    const source = el.binding ? getPath(state.content, el.binding)
      : paras ? paras.map((p) => p.runs.map((r) => r.text).join("")).join("\n") : String(el.text || "");
    const value = source.slice(0, THUMB_TEXT_CAP).replace(/[\uD800-\uDBFF]$/, "");   // 切れ端の上位サロゲートは捨てる
    if (!value.trim()) continue;
    const m = el.margins || { l: 2, r: 2, t: 1, b: 1 };
    const width = Math.max(el.w - m.l - m.r, 10);
    const size = fitSize(width, Math.max(el.h - m.t - m.b, 10), value, el.fontSize || 18, 1.25);
    const align = el.binding || !paras ? el.align : paras[0].align;
    const fill = escColor(!el.binding && paras && paras[0].runs[0] && paras[0].runs[0].color) || escColor(el.color) || "#222222";
    const lines = [];
    for (const raw of value.split("\n")) {
      let line = "", lineWidth = 0;   // estWidth は文字ごとの和なので、行全体を測り直さず足していく
      for (const ch of raw) {
        const chWidth = estWidth(ch, size);
        if (line && lineWidth + chWidth > width) { lines.push(line); line = ""; lineWidth = 0; }
        line += ch;
        lineWidth += chWidth;
      }
      lines.push(line);
    }
    const max = Math.max(1, Math.floor((el.h - m.t) / (size * 1.25)));
    lines.slice(0, max).forEach((line, k) => {
      const w = Math.min(estWidth(line, size), width);
      if (!w) return;
      const x = el.x + m.l + (align === "center" ? (width - w) / 2 : align === "right" ? width - w : 0);
      const y = el.y + m.t + k * size * 1.25;
      if (size >= THUMB_TEXT_MIN) {
        const text = add("text", { x, y: y + size, "font-size": size, "font-weight": 700, fill, textLength: w, lengthAdjust: "spacingAndGlyphs" });
        text.textContent = line;
      } else {
        add("rect", { x, y: y + size * 0.3, width: w, height: size * 0.6, rx: size * 0.2, fill, opacity: 0.5 });
      }
    });
  }
}

function renderFields() {
  const form = $("#fields");
  form.textContent = "";
  const groups = fieldDefs(state.activeSlide);
  for (const g of groups) {
    const wrap = document.createElement("div");
    wrap.className = "field-group";
    const h = document.createElement("h3");
    h.textContent = g.title;
    wrap.appendChild(h);
    for (const f of g.fields) {
      const box = document.createElement("div");
      box.className = "field";
      const label = document.createElement("label");
      const inputId = "f-" + f.path.replace(/[^a-zA-Z0-9]+/g, "-");
      label.setAttribute("for", inputId);
      label.textContent = f.label;
      let input;
      if (f.multiline) {
        input = document.createElement("textarea");
        input.rows = 3;
      } else {
        input = document.createElement("input");
        input.type = "text";
      }
      input.id = inputId;
      input.value = getPath(state.content, f.path);
      input.dataset.path = f.path;
      const meta = document.createElement("div");
      meta.className = "field-meta";
      meta.id = inputId + "-hint";
      const hint = document.createElement("span");
      hint.textContent = f.max ? "上限" + f.max + "文字" : f.rec ? "目安" + f.rec + "文字" : "";
      const counter = document.createElement("span");
      const updateCounter = () => {
        const length = charCount(input.value);
        counter.textContent = length + (f.max ? " / " + f.max : f.rec ? " / " + f.rec : "");
        counter.className = "field-count" + (f.max && length > f.max ? " is-over" : f.rec && length > f.rec ? " is-warn" : "");
      };
      updateCounter();
      meta.appendChild(hint); meta.appendChild(counter);
      const err = document.createElement("p");
      err.className = "field-error";
      err.id = inputId + "-error";
      const warn = document.createElement("p");
      warn.className = "field-warn";
      warn.id = inputId + "-warn";
      warn.hidden = true;
      input.setAttribute("aria-describedby", meta.id + " " + err.id + " " + warn.id);
      err.hidden = true;
      const updateError = () => {
        const length = charCount(input.value);
        const invalid = Boolean(f.max && length > f.max);
        err.hidden = !invalid;
        err.textContent = invalid ? f.max + "文字以内で入力してください（現在" + length + "文字）" : "";
        input.setAttribute("aria-invalid", String(invalid));
      };
      const updateWarn = () => {
        const length = charCount(input.value);
        const invalid = Boolean(f.max && length > f.max);
        if (invalid) { warn.hidden = true; warn.textContent = ""; return; }
        if (input.value.trim() === "") {
          warn.hidden = false;
          warn.textContent = "空欄です。意図的な場合はそのままで構いません。";
        } else if (f.rec && length > f.rec) {
          warn.hidden = false;
          warn.textContent = "目安" + f.rec + "文字を超えています（現在" + length + "文字）。";
        } else {
          warn.hidden = true;
          warn.textContent = "";
        }
      };
      input.addEventListener("input", () => {
        if (!setPath(state.content, f.path, input.value)) {
          toast("編集データを読み込めません。JSONから復元してください。", true);
          return;
        }
        updateCounter();
        updateError();
        updateWarn();
        $("#validation-summary").classList.add("hidden");
        expireUndo();
        markDirty();
        renderPreview();
        renderQuality();
        updateRailThumbs();
      });
      updateError();
      updateWarn();
      const head = document.createElement("div");
      head.className = "field-head";
      head.append(label, meta);
      box.append(head, input, warn, err);
      wrap.appendChild(box);
    }
    form.appendChild(wrap);
  }
  syncSpeakerNote();
}

/* 発表者ノート欄(入力欄の下。作り直さないので開閉の状態はページを移っても保たれる) */
function syncSpeakerNote() {
  const input = $("#speaker-note-input");
  const value = noteAt(state.content && state.content.notes, state.activeSlide);
  if (input.value !== value) input.value = value;   // 同じ値は書き直さない(カーソル位置を保つ)
  $("#speaker-note-label").textContent = (state.activeSlide + 1) + "枚目のノート";
  updateSpeakerNoteMeta();
}

function updateSpeakerNoteMeta() {
  const value = $("#speaker-note-input").value;
  const length = charCount(value);
  const counter = $("#speaker-note-count");
  counter.textContent = length + " / " + NOTE_MAX_CHARS;
  counter.classList.toggle("is-over", length > NOTE_MAX_CHARS);
  $("#speaker-note-badge").hidden = value.trim() === "";
}

function bindSpeakerNote() {
  const commit = (e) => {
    if (!state.content) return;
    const input = e.target;
    const previous = noteAt(state.content.notes, state.activeSlide);
    const limited = limitNoteInput(previous, input.value, input.selectionEnd);
    if (limited.value !== input.value) {
      // 変換中に書き換えると IME が壊れるので、確定(compositionend)まで待つ
      if (e.isComposing) { updateSpeakerNoteMeta(); return; }
      input.value = limited.value;
      input.setSelectionRange(limited.caret, limited.caret);
    }
    updateSpeakerNoteMeta();
    if (limited.value === previous) return;
    setNote(state.content, state.activeSlide, limited.value);
    $("#validation-summary").classList.add("hidden");
    expireUndo();
    markDirty();
  };
  $("#speaker-note-input").addEventListener("input", commit);
  $("#speaker-note-input").addEventListener("compositionend", commit);
}

const STYLE_SOURCE_LABEL = {
  windows: "Windows 標準",
  mac_windows: "Windows 標準・Mac は条件あり",
  bundled: "同梱フォント・要インストール",
};
const STYLE_SOURCE_NOTE = {
  windows: "この書体は Windows に標準で入っています。Mac では未搭載の場合があり、別の書体に置き換わります。",
  mac_windows: "この書体は Windows に標準で入っています。Mac では Microsoft 365 のクラウドフォント（サインインとインターネット接続が必要）で利用できる場合があります。使えない時は別の書体に置き換わります。",
  bundled: "この書体は製品に同梱です。fonts フォルダーの TTF をインストールしてから PowerPoint で開いてください。受け取る人にも必要です（PDF にすれば埋め込まれます）。",
};

function fontStyleByName(name) {
  return state.fontStyles.find((f) => f.name === name) || null;
}

function syncStyleSelects() {
  const ss = $("#style-select"), cs = $("#color-select");
  if (ss.options.length <= 1) {
    for (const n of state.styles) {
      const fs = fontStyleByName(n);
      const o = document.createElement("option");
      o.value = n; o.textContent = fs ? n + "（" + (STYLE_SOURCE_LABEL[fs.source] || fs.source) + "）" : n;
      ss.appendChild(o);
    }
  }
  if (cs.options.length <= 1) {
    for (const n of state.colors) {
      const o = document.createElement("option");
      o.value = n; o.textContent = n;
      cs.appendChild(o);
    }
  }
  ss.value = (state.content && state.content.style) || "";
  cs.value = (state.content && state.content.color) || "";
  $("#style-note").classList.toggle("hidden", !(ss.value || cs.value));
  const cur = fontStyleByName(ss.value);
  $("#style-source-note").textContent = cur ? (STYLE_SOURCE_NOTE[cur.source] || "") : "";
  for (const b of document.querySelectorAll("#style-samples .style-sample")) {
    b.setAttribute("aria-checked", String(b.dataset.style === ss.value));
  }
}

/* 見本一覧は「見本から選ぶ」を開いた時に初めて作る(閉じている間は同梱書体を取得しない) */
function renderStyleSamples() {
  const box = $("#style-samples");
  if (box.childElementCount) return;
  const add = (name, fs) => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "style-sample"; b.dataset.style = name;
    b.setAttribute("role", "radio"); b.setAttribute("aria-checked", "false");
    const n = document.createElement("span");
    n.className = "style-sample-name"; n.textContent = name || "テンプレート既定";
    const t = document.createElement("span");
    t.className = "style-sample-text"; t.textContent = "スライドの見本 Aa 123";
    if (fs) {
      n.style.fontFamily = fs.css_heading; n.style.fontWeight = fs.heading_bold ? "700" : "400";
      t.style.fontFamily = fs.css_body; t.style.fontWeight = fs.body_bold ? "700" : "400";
    }
    b.append(n, t);
    if (fs) {
      const g = document.createElement("span");
      g.className = "badge badge-" + fs.source; g.textContent = STYLE_SOURCE_LABEL[fs.source] || fs.source;
      b.appendChild(g);
    }
    box.appendChild(b);
  };
  add("", null);
  for (const fs of state.fontStyles) add(fs.name, fs);
  syncStyleSelects();
}

/* PPTX に入る書体名(API が heading / body を返す時はそれを優先。返さない時の控え = 先頭 10 種)。
   名前の末尾(Light / Medium / Demibold ...)からプレビューの font-weight を導く。 */
const PPTX_NAME_FALLBACK = {
  "シンプル": ["游ゴシック Medium", "游ゴシック"], "アーティスティック": ["游明朝 Demibold", "游明朝"],
  "フォーマル": ["游明朝", "游ゴシック"], "テック": ["BIZ UDPGothic", "游ゴシック"],
  "ナチュラル": ["游ゴシック Light", "游ゴシック Light"], "ボールド": ["メイリオ", "游ゴシック Medium"],
  "ミニマル": ["游ゴシック", "游ゴシック"],
};
const WEIGHT_TOKENS = [
  ["extrabold", 800], ["extra bold", 800], ["ウルトラ", 900], ["semibold", 600], ["demibold", 600], ["semi bold", 600],
  ["デミボールド", 600], ["セミボールド", 600], ["bold", 700], ["ボールド", 700], ["black", 900], ["ブラック", 900],
  ["medium", 500], ["ミディアム", 500], ["regular", 400], ["レギュラー", 400], ["light", 300], ["ライト", 300],
];
const FAMILY_EN = { "游ゴシック": "Yu Gothic", "游明朝": "Yu Mincho" };
function weightFromName(name) {
  const n = String(name || "").toLowerCase();
  for (const [token, w] of WEIGHT_TOKENS) if (n.includes(token)) return w;
  return 400;
}
/* "Yu Gothic Light" のような Windows / Mac のローカル名を css スタックの先頭へ足す */
function localAliases(name) {
  const m = String(name || "").match(/^(游ゴシック|游明朝)\s+(.+)$/);
  if (!m) return [];
  const en = FAMILY_EN[m[1]];
  return [en + " " + m[2], en.replace(" ", "") + " " + m[2]];
}
function roleFont(fs, kind) {
  const css = kind === "heading" ? fs.css_heading : fs.css_body;
  const bold = kind === "heading" ? fs.heading_bold : fs.body_bold;
  const fb = PPTX_NAME_FALLBACK[fs.name];
  const pptx = fs[kind] || (fb ? fb[kind === "heading" ? 0 : 1] : "");
  const weight = bold ? 700 : weightFromName(pptx);
  const aliases = weight === 400 || weight === 700 ? [] : localAliases(pptx);
  const family = aliases.map((a) => '"' + a + '"').concat(css).join(", ");
  return { family, bold: weight >= 600, weight };
}

/* 選んだ書体をプレビューの要素へ当てる(生成側 _get_style_font と同じ割り当て: 見出し・アクセント=見出し書体、本文=本文書体) */
function previewFont(el, name = state.content?.style) {
  if (!name || !el.binding) return null;
  const fs = fontStyleByName(name);
  const kind = state.fontRoles[el.role];
  if (!fs || !kind) return null;
  return roleFont(fs, kind);
}

/* 同梱書体の読み込みが終わったら 1 回だけ描き直す(未取得のまま折り返しを決めない) */
function ensureStyleFonts() {
  const name = state.content && state.content.style;
  const fs = name && fontStyleByName(name);
  if (!fs || fs.source !== "bundled" || state.fontsReady.has(name) || !document.fonts) return;
  state.fontsReady.add(name);
  const fams = new Set();
  for (const css of [fs.css_heading, fs.css_body]) {
    const m = css.match(/^"([^"]+)"/);
    if (m) fams.add(m[1]);
  }
  const jobs = [];
  for (const f of fams) {
    jobs.push(document.fonts.load('400 16px "' + f + '"', "あ"), document.fonts.load('700 16px "' + f + '"', "あ"));
  }
  Promise.allSettled(jobs).then(() => {
    if (state.content && state.content.style === name) renderPreview();
  });
}

/* ---------- brand kit / logo ---------- */
const activeLogo = () => (state.logo.dataUrl && state.logo.position !== "none" ? { ...state.logo } : null);
/* 描画の直前にロゴを重ねる。キャッシュしている scene には書き込まない */
const withLogo = (scene) => applyBrandLogoToScene(scene, activeLogo());
/* PDF / PNG / 動画の書き出し元。KPI 画像を反映した scene の写しに、開始時点のロゴを重ねる */
async function exportSource() {
  const source = await videoSource();
  if (!source) return null;
  const logo = activeLogo(), load = source.loadScene;
  return { ...source, loadScene: async (id, d) => applyBrandLogoToScene(await load(id, d), logo) };
}
const brandStorage = () => { try { return localStorage; } catch (e) { return null; } };
let logoLoadSeq = 0;       // ロゴを差し替える操作の通し番号。古い読み込みの結果は捨てる
let logoLoading = false;   // ロゴの読み込み中。画面はまだ前のロゴなので、キットは保存しない

function setLogoLoading(loading) {
  logoLoading = loading;
  $("#btn-brand-save").disabled = loading;
}
/* 新しい操作を始める(読み込み中のロゴは取りやめる)。戻り値はその操作の番号 */
function nextLogoLoad() {
  setLogoLoading(false);
  return ++logoLoadSeq;
}

function brandStatus(message, isError) {
  const el = $("#brand-status");
  el.textContent = message;
  el.classList.toggle("is-error", Boolean(isError));
}

function renderBrandKits(selectedId) {
  const select = $("#brand-kit-select");
  const kits = loadBrandKits(brandStorage());
  const wanted = selectedId === undefined ? select.value : selectedId;
  select.textContent = "";
  const none = document.createElement("option");
  none.value = "";
  none.textContent = kits.length ? "選ぶと適用します" : "保存したキットはありません";
  select.appendChild(none);
  for (const kit of kits) {
    const option = document.createElement("option");
    option.value = kit.id;
    option.textContent = kit.name;
    select.appendChild(option);
  }
  select.value = kits.some((kit) => kit.id === wanted) ? wanted : "";
  $("#btn-brand-delete").disabled = !select.value;
}

const selectedBrandKit = () => loadBrandKits(brandStorage()).find((kit) => kit.id === $("#brand-kit-select").value) || null;

function currentBrandKit() {
  const d = currentDesign();
  return normalizeBrandKit({
    name: $("#brand-kit-name").value, variant: d.variant, accent: d.accent, density: d.density,
    style: (state.content && state.content.style) || "",
    logoDataUrl: state.logo.dataUrl, logoPosition: state.logo.position,
  });
}

function syncBrandPanel() {
  const { dataUrl, position } = state.logo;
  const preview = $("#logo-preview");
  if (!dataUrl) preview.removeAttribute("src");
  else if (preview.getAttribute("src") !== dataUrl) preview.src = dataUrl;
  preview.hidden = !dataUrl;
  $("#logo-empty").hidden = Boolean(dataUrl);
  $("#logo-position").value = position;
  $("#btn-logo-clear").disabled = !dataUrl;
}

/* ロゴか位置が変わった時: 画面と下書きを合わせる */
function setLogo(next) {
  state.logo = next;
  syncDesignPanel();
  updateRailThumbs();
  renderPreview();
  markDirty();
}

function applyBrandKit(kit) {
  if (!state.content || !state.templateId) return;
  nextLogoLoad();           // 読み込み中のロゴで上書きしない
  $("#brand-kit-name").value = kit.name;
  if (kit.style && state.styles.includes(kit.style)) state.content.style = kit.style;
  else delete state.content.style;
  syncStyleSelects();
  expireUndo();
  setLogo({ dataUrl: kit.logoDataUrl, position: kit.logoPosition });
  changeDesign({ variant: kit.variant, accent: kit.accent, density: kit.density });
  brandStatus("「" + kit.name + "」を適用しました。");
}

function bindBrandPanel() {
  let logoPositionEdits = 0;   // #logo-position を利用者が変えた回数。読み込み中の変更を見分ける
  renderBrandKits("");
  window.addEventListener("storage", (e) => { if (e.key === BRAND_STORAGE_KEY || e.key === null) renderBrandKits(); });
  $("#brand-kit-select").addEventListener("change", () => {
    const kit = selectedBrandKit();
    $("#btn-brand-delete").disabled = !kit;
    if (kit) applyBrandKit(kit);
  });
  $("#btn-brand-save").addEventListener("click", async () => {
    if (!state.content) return;
    await settleDesign();
    if (logoLoading) { brandStatus("ロゴの読み込みが終わってから保存してください。", true); return; }
    const result = saveBrandKit(brandStorage(), currentBrandKit());
    if (!result.ok) {
      brandStatus(result.error, true);
      if (!$("#brand-kit-name").value.trim()) $("#brand-kit-name").focus();
      return;
    }
    $("#brand-kit-name").value = result.kit.name;
    renderBrandKits(result.kit.id);
    brandStatus("「" + result.kit.name + "」を保存しました。");
  });
  $("#btn-brand-delete").addEventListener("click", () => {
    const kit = selectedBrandKit();
    if (!kit || !window.confirm("ブランドキット「" + kit.name + "」を削除します。元に戻せません。よろしいですか？")) return;
    const result = deleteBrandKit(brandStorage(), kit.id);
    renderBrandKits("");
    brandStatus(result.ok ? "「" + kit.name + "」を削除しました。画面の設定はそのままです。" : result.error, !result.ok);
  });
  $("#btn-brand-export").addEventListener("click", async () => {
    if (!state.content) return;
    await settleDesign();
    let kit = selectedBrandKit();
    if (!kit) {
      // 画面の設定を書き出す時は、読み込み中のロゴではなく前のロゴが入ってしまう
      if (logoLoading) { brandStatus("ロゴの読み込みが終わってから書き出してください。", true); return; }
      kit = currentBrandKit();
      kit.name = kit.name || "ブランドキット";
    }
    const filename = "brand-kit-" + kit.name.replace(/[\p{Cc}<>:"/\\|?*]/gu, "_") + ".json";
    downloadBlob(new Blob([exportBrandKitJson(kit)], { type: "application/json" }), filename);
    brandStatus("「" + kit.name + "」を書き出しました。");
  });
  // 属性セレクタを付けるのは、ID の末尾の「import + 引用符」を make_dist.py が import 文の参照と読むため
  $("#btn-brand-import[type=button]").addEventListener("click", () => $("#brand-kit-file").click());
  $("#brand-kit-file").addEventListener("change", async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    if (file.size > MAX_KIT_FILE_BYTES) { brandStatus("ファイルが大きすぎます（1MiBまで）。", true); return; }
    // 待つ前に番号を取る。待つ間に始まったロゴの操作(読み込み・外す・別のキット)があれば、そちらを優先する
    const request = nextLogoLoad(), draftKey = ownDraftKey;
    const stale = () => request !== logoLoadSeq || draftKey !== ownDraftKey;
    let parsed;
    try { parsed = validateBrandKitImport(await file.text()); }
    catch (err) { if (!stale()) brandStatus("ファイルを読み込めませんでした。", true); return; }
    if (stale()) return;
    if (!parsed.ok) { brandStatus(parsed.error, true); return; }
    // 構造が正しくても画素を展開できない PNG があるので、保存の前にブラウザでも読み込んで確かめる
    const decodes = !parsed.kit.logoDataUrl || (await DS.decodesAsImage(parsed.kit.logoDataUrl));
    if (stale()) return;
    if (!decodes) {
      brandStatus("ロゴの画像を読み込めないため、キットを読み込みませんでした。ファイルが壊れていないか確認してください。", true);
      return;
    }
    const exists = loadBrandKits(brandStorage()).some((kit) => kit.name === parsed.kit.name);
    if (exists && !window.confirm("同じ名前のキット「" + parsed.kit.name + "」があります。上書きしますか？")) return;
    const result = saveBrandKit(brandStorage(), parsed.kit);
    if (!result.ok) { brandStatus(result.error, true); return; }
    renderBrandKits(result.kit.id);
    applyBrandKit(result.kit);
    brandStatus("「" + result.kit.name + "」を読み込んで適用しました。");
  });
  $("#btn-logo-upload").addEventListener("click", () => $("#logo-file").click());
  $("#logo-file").addEventListener("change", async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file || !state.content) return;
    const request = nextLogoLoad(), draftKey = ownDraftKey, positionEdits = logoPositionEdits;
    setLogoLoading(true);
    brandStatus("ロゴを読み込んでいます…");
    try {
      const { dataUrl } = await rasterizeLogoFile(file);
      if (request !== logoLoadSeq || draftKey !== ownDraftKey) return;
      // 非表示のままだと追加したロゴが見えないので表示に戻す。読み込み中に利用者が選んだ位置はそのまま使う
      const promote = state.logo.position === "none" && positionEdits === logoPositionEdits;
      const position = promote ? "all_corners" : state.logo.position;
      setLogo({ dataUrl, position });
      brandStatus("ロゴを設定しました。");
    } catch (err) {
      console.warn("ロゴを読み込めませんでした", err);
      if (request === logoLoadSeq) brandStatus(err.userMessage || "ロゴを読み込めませんでした。別のファイルをお試しください。", true);
    } finally {
      if (request === logoLoadSeq) setLogoLoading(false);
    }
  });
  $("#logo-position").addEventListener("change", (e) => {
    logoPositionEdits++;
    setLogo({ ...state.logo, position: e.target.value });
  });
  $("#btn-logo-clear").addEventListener("click", () => {
    nextLogoLoad();
    setLogo({ ...state.logo, dataUrl: "" });
    brandStatus("ロゴを外しました。");
    $("#btn-logo-upload").focus();
  });
}

/* ---------- design panel ---------- */
const normHex = (c) => (typeof c === "string" && /^#?[0-9a-f]{6}$/i.test(c) ? (c[0] === "#" ? c : "#" + c).toUpperCase() : null);
let variantsFor = null;   // ボタンを作ったテンプレート
const EXPERIMENTAL_VARIANTS = ["alt1", "alt2", "alt3"];
const EXPERIMENTAL_VARIANT_NOTE = "配色は最終調整中です";
const EXPERIMENTAL_ANIMATIONS = ["standard", "presenter"];
const EXPERIMENTAL_ANIMATION_NOTE = "PowerPoint 実機での表示を検証中です";

/* 試験的の吹き出し(CSS の ::after)は、画面の端ではみ出す側と反対へ寄せる */
const TIP_MAX_W = 220, TIP_MARGIN = 8;
function placeExperimentalTip(e) {
  const el = e.target.closest && e.target.closest("[data-experimental]");
  if (!el) return;
  const r = el.getBoundingClientRect();
  const center = r.left + r.width / 2;
  const vw = document.documentElement.clientWidth;
  let align = "center";
  if (center + TIP_MAX_W / 2 > vw - TIP_MARGIN) align = "end";
  else if (center - TIP_MAX_W / 2 < TIP_MARGIN) align = "start";
  el.dataset.tipAlign = align;
}

function variantsOf() {
  const t = state.templates.find((x) => x.id === state.templateId);
  if (t && Array.isArray(t.variants) && t.variants.length) return t.variants;
  return VARIANT_FALLBACK;
}

function variantAccent(d) {
  const v = variantsOf().find((x) => x.id === d.variant);
  return (v && Array.isArray(v.swatch) && normHex(v.swatch[1])) || "#C34B28";
}

function renderVariantButtons() {
  const box = $("#design-variants");
  if (variantsFor === state.templateId && box.childElementCount) return;
  variantsFor = state.templateId;
  box.textContent = "";
  for (const v of variantsOf()) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "variant-btn";
    b.dataset.designVariant = v.id;
    b.setAttribute("role", "radio");
    b.setAttribute("aria-checked", "false");
    b.title = v.name + "の配色にします";
    const tile = document.createElement("span");
    tile.className = "variant-tile";
    tile.setAttribute("aria-hidden", "true");
    const sw = Array.isArray(v.swatch) ? v.swatch.map(normHex) : [];
    if (sw[0]) tile.style.setProperty("--sw-bg", sw[0]);
    if (sw[1]) tile.style.setProperty("--sw-accent", sw[1]);
    if (sw[2]) tile.style.setProperty("--sw-ink", sw[2]);
    const bar = document.createElement("i"); bar.className = "sw-ink";
    const bar2 = document.createElement("i"); bar2.className = "sw-ink sw-short";
    const dot = document.createElement("i"); dot.className = "sw-accent";
    tile.append(bar, bar2, dot);
    const name = document.createElement("span");
    name.className = "variant-name";
    name.textContent = v.name;
    b.append(tile, name);
    // alt1〜alt3 は配色の承認(M2)が済むまで試験的(SPEC §11)。選択・既定値・出力は変えない
    if (EXPERIMENTAL_VARIANTS.includes(v.id)) {
      const badge = document.createElement("span");
      badge.className = "exp-badge";
      badge.setAttribute("aria-hidden", "true");
      badge.textContent = "試験的";
      name.appendChild(badge);
      b.dataset.experimental = EXPERIMENTAL_VARIANT_NOTE;
      b.title += "（試験的：" + EXPERIMENTAL_VARIANT_NOTE + "）";
      b.setAttribute("aria-describedby", "exp-note-variant");
    }
    box.appendChild(b);
  }
}

function setRadios(selector, attr, value) {
  for (const b of document.querySelectorAll(selector)) {
    const on = b.dataset[attr] === value;
    b.setAttribute("aria-checked", String(on));
    b.tabIndex = on ? 0 : -1;
  }
}

function syncDesignPanel() {
  if (!$("#design-panel") || !state.content) return;
  const d = currentDesign();
  syncBrandPanel();
  renderVariantButtons();
  setRadios("[data-design-variant]", "designVariant", d.variant);
  setRadios("[data-design-density]", "designDensity", d.density);
  setRadios("[data-design-animation]", "designAnimation", d.animation);
  const acc = $("#design-accent");
  const shown = (d.accent || variantAccent(d)).toLowerCase();
  if (acc.value !== shown) acc.value = shown;
  $("#design-accent-hex").textContent = (d.accent || variantAccent(d)) + (d.accent ? "" : "（配色の標準）");
  $("#design-accent-clear").classList.toggle("hidden", !d.accent);
  const scene = state.scenes.get(sceneKey(state.templateId, d));
  const adj = scene && scene.adjusted && scene.adjusted.accent;
  const note = $("#design-adjusted");
  if (d.accent && adj && normHex(adj.to)) {
    note.textContent = "読みやすさのため " + normHex(adj.to) + " に調整しました";
    note.classList.remove("hidden");
  } else {
    note.textContent = "";
    note.classList.add("hidden");
  }
  $("#design-density-help").textContent = DENSITY_NOTE[d.density];
  // 試験的な選択肢は、選択中の説明文にも出す(SPEC §11)
  $("#design-anim-help").textContent = ANIM_NOTE[d.animation] + (EXPERIMENTAL_ANIMATIONS.includes(d.animation) ? "（試験的：" + EXPERIMENTAL_ANIMATION_NOTE + "）" : "");
  const vHelp = $("#design-variant-help");
  const vExp = EXPERIMENTAL_VARIANTS.includes(d.variant);
  vHelp.textContent = vExp ? "試験的：" + EXPERIMENTAL_VARIANT_NOTE : "";
  vHelp.classList.toggle("hidden", !vExp);
  $("#design-reset").disabled = DS.isDefault(d);
  $("#anim-play").disabled = d.animation === "none";
  const parts = [];
  if (d.variant !== "default") { const v = variantsOf().find((x) => x.id === d.variant); parts.push(v ? v.name : d.variant); }
  if (d.accent) parts.push("差し色 " + d.accent);
  if (d.density !== "standard") parts.push(DENSITY_LABEL[d.density]);
  if (d.animation !== "none") parts.push("動き：" + ANIM_LABEL[d.animation]);
  if (activeLogo()) parts.push("ロゴあり");
  $("#design-summary-state").textContent = parts.length ? "・ " + parts.join(" ・ ") : "・ 標準";
}

/* デザイン設定の状態は design_state.js の状態機械 1 か所だけに持つ。ここは effects を実行するだけ。
   選択表示 = desired、下書き・書き出し・発表 = committed(content.design はその写し)。
   書き出し・発表・動画は designStore.settle() で最新世代の確定(または拒否・置き換え)を待つ。 */
let presenter = null, presentScene = null;
const designStore = DS.createStore(DS.initial(null, {}), runDesignEffects);

/* content.design を committed の写しにする(下書き・書き出しは content をそのまま使う。値が同じなら元の表記を残す) */
function projectCommitted(committed) {
  if (!state.content || DS.same(designOf(state.content), committed)) return;
  const o = DS.toContent(committed);
  if (o) state.content.design = o;
  else delete state.content.design;
}

function runDesignEffects(effects, s) {
  projectCommitted(s.committed);
  const wrap = document.querySelector(".canvas-wrap");
  if (wrap) wrap.classList.toggle("is-loading", DS.isPending(s) && !state.scenes.has(sceneKey(s.templateId, s.desired)));
  for (const e of effects) {
    if (e.type === "request") {
      ensureScene(e.templateId, e.design).then(
        (scene) => designStore.dispatch({ type: "response", gen: e.gen, ok: true, scene }),
        (err) => designStore.dispatch({ type: "response", gen: e.gen, ok: false, error: { message: err.serverMessage || "" } }));
    } else if (e.type === "templateRequest") {
      ensureScene(e.templateId, e.design).then(
        (scene) => designStore.dispatch({ type: "templateResponse", seq: e.seq, ok: true, scene }),
        (err) => designStore.dispatch({ type: "templateResponse", seq: e.seq, ok: false, error: { status: err.status, message: err.serverMessage || "" } }));
    } else if (e.type === "templateApplied") {
      onTemplateApplied(e);
    } else if (e.type === "templateFailed") {
      $("#cards").removeAttribute("aria-busy");
      toast("プレビューを読み込めませんでした。サーバーの起動を確認して、もう一度選択してください。", true);
    } else if (e.type === "prefetch") {
      ensureScene(e.templateId, e.design).then(() => {
        if (designStore.state.templateId === e.templateId) { renderRail(); renderPreview(); syncDesignPanel(); renderFields(); renderQuality(); }
      }, () => {});
    } else if (e.type === "save") {
      markDirty(); persistDraft();     // 確定は 1 回きりの操作なので、遅延せずその場で下書きへ書く
    } else if (e.type === "rejected") {
      toast("この変更はできませんでした。" + (e.message || "サーバーの起動を確認して、もう一度お試しください。"), true);
    } else if (e.type === "render") {
      if (!state.templateId) continue;
      syncDesignPanel();
      if (DS.isPending(s)) continue;   // 応答待ちの間はプレビューを描き直さない(確定・巻き戻しで描く)
      renderRail(); renderPreview(); renderFields(); renderQuality();   // 推奨文字数は scene の recommended
      refreshPresent();
    }
  }
}

/* 書き出し・発表の前に、最新世代の design の確定を待つ。拒否されて巻き戻った時は知らせる */
async function settleDesign() {
  const { rejected } = await designStore.settle();
  if (rejected) toast(UNSETTLED_DESIGN_MESSAGE, true);
}
const UNSETTLED_DESIGN_MESSAGE = "配色などの変更を確定できなかったため、確定済みの設定で行います。";

/* 発表用の scene: design.animation は確定済みの設定(キャッシュ済み scene の値は古いことがある) */
function sceneForPresent(scene) {
  return { ...scene, design: { ...(scene.design || {}), animation: designStore.state.committed.animation } };
}

/* 発表中に確定済みの design が変わったら差し替える */
function refreshPresent() {
  if (!presenter || !presenter.isOpen()) return;
  const committed = designStore.state.committed;
  const scene = state.scenes.get(sceneKey(state.templateId, committed));
  if (!scene) return;
  presentScene = sceneForPresent(scene);
  presenter.replaceScene(presentScene, committed.animation);
}

function changeDesign(patch) {
  if (!state.content || !state.templateId) return;
  const next = DS.normalize({ ...currentDesign(), ...patch });
  if (DS.same(next, currentDesign())) return;
  contentRevision++;
  expireUndo();
  const { effects } = designStore.dispatch({ type: "select", design: next, cached: state.scenes.has(sceneKey(state.templateId, next)) });
  const status = $("#save-status");
  // 確定(200)するまで保存済みにしない
  if (status && effects.some((e) => e.type === "request")) { status.textContent = "保存中…"; status.className = "save-status"; }
}

/* 現在のページの登場効果をプレビュー上で再生する(時系列は anim_timeline.js) */
let playRun = null;
function playAnimPreview() {
  const scene = currentScene();
  const d = currentDesign();
  const svg = $("#canvas");
  const note = $("#anim-play-note");
  if (!scene || d.animation === "none") return;
  if (playRun) { playRun.skip(); playRun = null; }
  const reduced = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  const groups = groupIds(scene.slides[state.activeSlide]);
  const mode = slideMode(d.animation, groups);
  const byGroup = new Map();
  svg.querySelectorAll("[data-anim]").forEach((el) => {
    const g = Number(el.getAttribute("data-anim"));
    if (!byGroup.has(g)) byGroup.set(g, []);
    byGroup.get(g).push(el);
  });
  const set = (g, v) => { for (const el of byGroup.get(g) || []) el.style.opacity = String(v); };
  if (mode === "static") {
    svg.animate([{ opacity: 0 }, { opacity: 1 }], { duration: SLIDE_FADE_MS, easing: "ease" });
    note.textContent = d.animation === "subtle"
      ? "ページが切り替わる時の動きです。"
      : "このページは順に現れる項目がありません。切り替えの動きだけが入ります。";
    return;
  }
  const schedule = scheduleFor(groups, mode === "click" ? clickSchedule(groups, null, reduced) : autoSchedule(groups, reduced));
  note.textContent = mode === "click"
    ? "発表では、クリックするたびに1つずつ現れます（ここでは間隔をあけて再生しています）。"
    : "切り替え後、内容が順番に自動で現れます。";
  const run = runSchedule(schedule, set);
  playRun = run;
  run.finished.then(() => { if (playRun === run) playRun = null; });
}

function bindDesignPanel() {
  const panel = $("#design-panel");
  // 狭い画面では最初は閉じておく(プレビューを先に見せる)
  if (window.matchMedia && window.matchMedia("(max-width: 768px)").matches) panel.open = false;
  panel.addEventListener("mouseover", placeExperimentalTip);
  panel.addEventListener("focusin", placeExperimentalTip);
  panel.addEventListener("click", (e) => {
    const v = e.target.closest("[data-design-variant]");
    if (v) return changeDesign({ variant: v.dataset.designVariant });
    const dn = e.target.closest("[data-design-density]");
    if (dn) return changeDesign({ density: dn.dataset.designDensity });
    const an = e.target.closest("[data-design-animation]");
    if (an) return changeDesign({ animation: an.dataset.designAnimation });
  });
  // ラジオ群: 矢印キーで移動して選ぶ
  panel.addEventListener("keydown", (e) => {
    const radio = e.target.closest && e.target.closest('[role="radio"]');
    if (!radio || !["ArrowRight", "ArrowDown", "ArrowLeft", "ArrowUp"].includes(e.key)) return;
    const radios = [...radio.closest('[role="radiogroup"]').querySelectorAll('[role="radio"]')];
    const step = e.key === "ArrowRight" || e.key === "ArrowDown" ? 1 : -1;
    const target = radios[(radios.indexOf(radio) + step + radios.length) % radios.length];
    e.preventDefault();
    target.focus();
    target.click();
  });
  const acc = $("#design-accent");
  let accTimer = null;
  const applyAccent = () => {
    clearTimeout(accTimer);
    changeDesign({ accent: acc.value.toUpperCase() });
  };
  acc.addEventListener("input", () => { clearTimeout(accTimer); accTimer = setTimeout(applyAccent, 350); });
  acc.addEventListener("change", applyAccent);
  $("#design-accent-clear").addEventListener("click", () => changeDesign({ accent: null }));
  $("#design-reset").addEventListener("click", () => changeDesign({ ...DESIGN_DEFAULT }));
  $("#anim-play").addEventListener("click", playAnimPreview);
}

/* ---------- preview ---------- */
/* 文字幅の推定は width_table.js(生成側 char_width_factor から自動生成)の estWidth を使う */

const MIN_FIT_SIZE = 10;  // 生成側の下限(10pt)と揃える。下限は min(10pt, 密度適用後の元サイズ)。scene は pt 座標なので 1pt = 1 単位

const MAX_FIT_SIZE = 1000;  // design_state.js の isValidElement と同じ上限。巨大値で s -= 0.5 が進まず止まらなくなるのを防ぐ

function fitSize(boxW, boxH, text, base, lh) {
  const size = Number.isFinite(base) && base > 0 ? Math.min(Math.max(base, 1), MAX_FIT_SIZE) : 18;
  const w = Math.max(boxW, 10), h = Math.max(boxH, 10);
  for (let s = size; s > MIN_FIT_SIZE; s -= 0.5) {
    const lines = text.split("\n").reduce((n, line) =>
      n + Math.max(1, Math.ceil(estWidth(line || " ", s) / w)), 0);
    if (lines * s * (lh || 1.25) <= h) return Math.round(s * 2) / 2;
  }
  return Math.min(size, MIN_FIT_SIZE);
}

function escColor(c) { return typeof c === "string" && /^#[0-9a-f]{6}$/i.test(c) ? c : null; }

async function videoSource() {
  await designStore.settle();
  if (!state.content || !state.templateId) return null;
  const content = structuredClone(state.content);
  const design = designOf(content);
  return {
    templateId: state.templateId, design,
    // 待機中・要求中の KPI 画像を先に反映してから写しを取る(数値と 3D ゲージを揃える)。
    // 書き出し中に KPI 画像が届いても、事前ロードした画像と食い違わないよう写しを渡す
    loadScene: async (id, d) => {
      const scene = await ensureScene(id, d);
      // 3D ゲージが数値と揃わないまま保存しない
      if ((await flushStatsArt({ templateId: id, design: d, content })) === false) {
        const err = new Error(STATS_ART_UNSYNCED_MESSAGE);
        err.userMessage = err.message;
        throw err;
      }
      // 待つ間にキャッシュが別の scene へ替わっていたら、KPI 画像を反映した最新の方を写す
      const latest = state.scenes.get(sceneKey(id, d)) || scene;
      return DS.snapshotScene(latest);
    },
    title: [content.title_top, content.title_mid, content.title_bottom].filter(Boolean).join(" "),
    textFor: (binding) => getPath(content, binding),
    fontFor: (el) => previewFont(el, content.style || null),
    fitSize, lineHeight: LINE_HEIGHT[design.density] || 1.25,
  };
}

function renderPreview() {
  ensureStyleFonts();
  const svg = $("#canvas");
  while (svg.firstChild) svg.firstChild.remove();
  syncStatsArt();
  editorTilt.setEnabled(isArt3d(state.templateId));
  const scene = currentScene();
  if (scene && state.content) drawSlide(svg, scene, state.activeSlide);
  syncQualitySummary(qualityItems());
}

/* 1 枚を svg へ描く(エディタのプレビューと発表モードで共通)。登場グループは text の g に data-anim で持たせる */
function drawSlide(svg, scene, slideIndex) {
  while (svg.firstChild) svg.firstChild.remove();
  const lh = LINE_HEIGHT[currentDesign().density] || 1.25;
  svg.setAttribute("viewBox", "0 0 " + scene.width + " " + scene.height);
  const slide = withLogo(scene).slides[slideIndex];
  const bg = document.createElementNS(SVGNS, "rect");
  bg.setAttribute("x", "0"); bg.setAttribute("y", "0");
  bg.setAttribute("width", String(scene.width)); bg.setAttribute("height", String(scene.height));
  bg.setAttribute("fill", escColor(slide.background) || "#ffffff");
  svg.appendChild(bg);
  for (const el of slide.elements) {
    if (el.kind === "text") {
      const value = el.binding ? getPath(state.content, el.binding) : el.text;
      const g = document.createElementNS(SVGNS, "g");
      if (Number.isInteger(el.anim)) g.setAttribute("data-anim", String(el.anim));
      if (el.fill) {
        const r = document.createElementNS(SVGNS, "rect");
        r.setAttribute("x", el.x); r.setAttribute("y", el.y);
        r.setAttribute("width", el.w); r.setAttribute("height", el.h);
        r.setAttribute("fill", escColor(el.fill));
        if (el.line) { r.setAttribute("stroke", escColor(el.line)); r.setAttribute("stroke-width", el.lineWidth || 1); }
        g.appendChild(r);
      }
      const fo = document.createElementNS(SVGNS, "foreignObject");
      fo.setAttribute("x", el.x); fo.setAttribute("y", el.y);
      fo.setAttribute("width", Math.max(el.w, 1)); fo.setAttribute("height", Math.max(el.h, 1));
      const div = document.createElement("div");
      const m = el.margins || { l: 2, r: 2, t: 1, b: 1 };
      const innerW = Math.max(el.w - m.l - m.r, 10);
      const innerH = Math.max(el.h - m.t - m.b, 10);
      const base = el.fontSize || 18;
      const floorOf = (size) => Math.min(MIN_FIT_SIZE, size);
      const fitted = fitSize(innerW, innerH, String(value === "" ? " " : value), base, lh);
      const scale = base ? fitted / base : 1;
      div.setAttribute("xmlns", "http://www.w3.org/1999/xhtml");
      // Scene coordinates already use point-sized viewBox units. CSS px inside
      // foreignObject maps 1:1 to those units; CSS pt would enlarge text by 4/3.
      div.style.cssText = "box-sizing:border-box;width:100%;height:100%;overflow:hidden;line-height:" + lh + ";overflow-wrap:anywhere;white-space:pre-wrap;" +
        "padding:" + m.t + "px " + m.r + "px " + m.b + "px " + m.l + "px;";
      const paras = el.paragraphs && el.paragraphs.length ? el.paragraphs : [{ align: el.align, runs: [{ text: el.text }] }];
      const liveText = el.binding ? String(value) : null;
      const pf = previewFont(el);
      if (liveText !== null) {
        const p = document.createElement("div");
        p.style.textAlign = el.align || "left";
        p.style.fontFamily = (pf && pf.family) || el.fontFamily || "sans-serif";
        p.style.fontSize = fitted + "px";
        p.dataset.minSize = String(floorOf(base));
        p.style.fontWeight = pf ? String(pf.weight) : el.bold ? "700" : "400";
        p.style.color = escColor(el.color) || "#222";
        for (const line of liveText.split("\n")) {
          const span = document.createElement("span");
          span.textContent = line || " ";
          p.appendChild(span);
          p.appendChild(document.createElement("br"));
        }
        if (p.lastChild) p.lastChild.remove();
        div.appendChild(p);
      } else {
        for (const para of paras) {
          const p = document.createElement("div");
          p.style.textAlign = para.align || "left";
          p.style.fontSize = fitted + "px";
          p.dataset.minSize = String(floorOf(base));
          for (const run of para.runs) {
            const span = document.createElement("span");
            span.textContent = run.text;
            span.style.fontFamily = (pf && pf.family) || run.fontFamily || el.fontFamily || "sans-serif";
            const runFloor = floorOf(run.fontSize || base);
            span.style.fontSize = Math.max(runFloor, (run.fontSize || base) * scale) + "px";
            span.dataset.minSize = String(runFloor);
            span.style.fontWeight = pf ? String(pf.weight) : run.bold ? "700" : "400";
            span.style.color = escColor(run.color) || escColor(el.color) || "#222";
            p.appendChild(span);
          }
          if (!p.textContent) p.textContent = " ";
          div.appendChild(p);
        }
      }
      fo.appendChild(div);
      g.appendChild(fo);
      svg.appendChild(g);
      // Font metrics vary across operating systems. Refine the estimate against
      // the rendered box, but never below the generator's floor min(10pt, 元サイズ).
      for (let pass = 0; pass < 12 && div.scrollHeight > div.clientHeight + 1; pass++) {
        let shrunk = false;
        div.querySelectorAll("div, span").forEach((text) => {
          if (!text.style.fontSize) return;
          const cur = parseFloat(text.style.fontSize);
          const next = Math.max(Number(text.dataset.minSize) || 0, cur * 0.96);
          if (next < cur) { text.style.fontSize = next + "px"; shrunk = true; }
        });
        if (!shrunk) break;
      }
      // 下限でも収まらない時は切らずにはみ出して見せる(PPTX も下限サイズではみ出す)
      if (div.scrollHeight > div.clientHeight + 1) {
        div.style.overflow = "visible";
        fo.setAttribute("overflow", "visible");
        g.setAttribute("data-overflow", "true");
      }
      continue;
    }
    svg.appendChild(shapeNode(el));
  }
}

/* 文字以外の要素(線・画像・楕円・矩形) */
function shapeNode(el) {
  if (el.kind === "line") {
    const ln = document.createElementNS(SVGNS, "line");
    ln.setAttribute("x1", el.x); ln.setAttribute("y1", el.y);
    ln.setAttribute("x2", el.x + el.w); ln.setAttribute("y2", el.y + el.h);
    ln.setAttribute("stroke", escColor(el.line) || "#999999");
    ln.setAttribute("stroke-width", el.lineWidth || 1.5);
    return ln;
  }
  let node;
  if (el.kind === "image") {
    node = document.createElementNS(SVGNS, "image");
    node.setAttribute("href", el.src);
    node.setAttribute("x", el.x); node.setAttribute("y", el.y);
    node.setAttribute("width", el.w); node.setAttribute("height", el.h);
    node.setAttribute("preserveAspectRatio", "none");
  } else if (el.kind === "ellipse") {
    node = document.createElementNS(SVGNS, "ellipse");
    node.setAttribute("cx", el.x + el.w / 2); node.setAttribute("cy", el.y + el.h / 2);
    node.setAttribute("rx", el.w / 2); node.setAttribute("ry", el.h / 2);
  } else {
    node = document.createElementNS(SVGNS, "rect");
    node.setAttribute("x", el.x); node.setAttribute("y", el.y);
    node.setAttribute("width", Math.max(el.w, 0.5)); node.setAttribute("height", Math.max(el.h, 0.5));
    if (el.kind === "roundRect") { node.setAttribute("rx", "10"); node.setAttribute("ry", "10"); }
  }
  node.setAttribute("fill", escColor(el.fill) || "none");
  if (el.line) {
    node.setAttribute("stroke", escColor(el.line));
    node.setAttribute("stroke-width", el.lineWidth || 1);
  }
  if (el.rotation) node.setAttribute("transform", "rotate(" + el.rotation + " " + (el.x + el.w / 2) + " " + (el.y + el.h / 2) + ")");
  return node;
}

/* ---------- drafts view ---------- */
/* 他の下書き(他のタブ・以前の読み込み・旧形式・退避): 開く / JSON として保存 */
function renderOtherDrafts(box) {
  const others = listDrafts().filter((d) => d.kind !== "own");
  if (!others.length) return;
  const sec = document.createElement("section");
  sec.className = "draft-card other-drafts";
  if (others.length + 1 > DRAFT_TIDY_THRESHOLD) {
    const tidy = document.createElement("p");
    tidy.className = "draft-tidy";
    tidy.setAttribute("role", "status");
    tidy.textContent = "古い下書きを整理してください（" + (others.length + 1) + "件）。";
    sec.appendChild(tidy);
  }
  const h = document.createElement("h2");
  h.style.fontSize = "16px";
  h.textContent = "他の下書き " + others.length + "件";
  const list = document.createElement("ul");
  list.style.cssText = "list-style:none;padding:0;margin:8px 0 0;display:grid;gap:8px";
  others.forEach((d, i) => {
    const li = document.createElement("li");
    li.style.cssText = "display:flex;flex-wrap:wrap;gap:8px;align-items:center";
    const label = document.createElement("span");
    const when = d.savedAt ? new Date(d.savedAt).toLocaleString("ja-JP") : "保存日時不明";
    const name = d.draft ? (d.draft.templateId ? templateName(d.draft.templateId) : "テンプレート未選択") : "読み込めない下書き";
    const title = d.draft && d.draft.content ? [d.draft.content.title_top, d.draft.content.title_mid, d.draft.content.title_bottom].filter((x) => typeof x === "string" && x).join(" ") : "";
    label.textContent = name + (title ? "「" + title + "」" : "") + "（" + when + (d.kind === "recovered" ? "・退避" : d.kind === "v1" ? "・旧形式" : "") + "）";
    li.appendChild(label);
    if (d.draft) {
      const open = document.createElement("button");
      open.type = "button";
      open.className = "btn";
      open.textContent = "この下書きを開く";
      open.addEventListener("click", () => openOtherDraft(d));
      li.appendChild(open);
    }
    const save = document.createElement("button");
    save.type = "button";
    save.className = "btn";
    save.textContent = "JSONとして保存";
    save.addEventListener("click", () => downloadDraftRaw(d.raw, "draft-" + (i + 1) + ".json"));
    li.appendChild(save);
    if (d.kind === "v2") {
      const del = document.createElement("button");
      del.type = "button";
      del.className = "btn";
      del.textContent = "削除";
      del.addEventListener("click", () => deleteDraft(d));
      li.appendChild(del);
    }
    list.appendChild(li);
  });
  sec.append(h, list);
  box.appendChild(sec);
}

function renderDrafts() {
  const box = $("#draft-body");
  box.textContent = "";
  if (state.content && state.templateId) {
    const card = document.createElement("div");
    card.className = "draft-card";
    const h = document.createElement("h2");
    h.style.fontSize = "18px";
    h.textContent = templateName(state.templateId) + " の編集中データ";
    const p = document.createElement("p");
    p.textContent = "ページ " + (state.activeSlide + 1) + " / 10 を編集中です。" +
      (state.saveOk ? "このブラウザに自動保存されています。" : "自動保存できません。JSONを保存してバックアップしてください。");
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn btn-primary";
    btn.textContent = "編集を続ける";
    btn.addEventListener("click", () => selectTemplate(state.templateId));
    card.appendChild(h); card.appendChild(p); card.appendChild(btn);
    box.appendChild(card);
    renderOtherDrafts(box);
    renderTrash(box);
    return;
  }
  const card = document.createElement("div");
  card.className = "draft-card";
  const p = document.createElement("p");
  p.textContent = "まだ下書きがありません。テンプレートを選んで始めましょう。";
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "btn btn-primary";
  btn.textContent = "テンプレートを選ぶ";
  btn.addEventListener("click", () => showView("gallery"));
  card.appendChild(p); card.appendChild(btn);
  box.appendChild(card);
  renderOtherDrafts(box);
  renderTrash(box);
}

/* ---------- import / export ---------- */
async function postJson(url, body, signal) {
  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
    signal,
  });
  let data = null;
  let parseFailed = false;
  try { data = await res.json(); } catch (e) { parseFailed = true; }
  return { res, data, parseFailed };
}

/* 応答の状態別に日本語メッセージを作る(413 / 検証エラー / 500 / 解析不能を区別) */
function httpErrorMessage(res, data, fallback) {
  if (res.status === 413) return "送信する内容が大きすぎます。文字数やページ内容を減らしてください。";
  if (res.status >= 500) {
    const id = data && data.error_id;
    return "サーバー内部でエラーが発生しました。" + (id ? "（エラーID: " + id + "）サポートへ連絡する際にお伝えください。" : "もう一度お試しください。");
  }
  if (data && data.error) return data.error;
  if (!data) return "サーバーから想定外の応答がありました（HTTP " + res.status + "）。";
  return fallback;
}

const NETWORK_ERROR_MESSAGE = "サーバーに接続できません。アプリが起動しているか確認して、もう一度お試しください。";

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function fieldLocation(path) {
  for (let slide = 0; slide < 10; slide++) {
    for (const group of fieldDefs(slide)) {
      const field = group.fields.find((f) => f.path === path);
      if (field) return { slide, field, label: group.title + "・" + field.label };
    }
  }
  return null;
}

function lengthErrors() {
  const seen = new Set(), errors = [];
  for (let slide = 0; slide < 10; slide++) {
    for (const group of fieldDefs(slide)) {
      for (const field of group.fields) {
        if (seen.has(field.path)) continue;
        seen.add(field.path);
        if (field.max && charCount(getPath(state.content, field.path)) > field.max) {
          errors.push({ path: field.path, message: field.max + "文字以内で入力してください。" });
        }
      }
    }
  }
  return errors;
}

function showValidation(errors, heading = "入力内容を確認してください。") {
  const box = $("#validation-summary");
  box.textContent = "";
  const title = document.createElement("strong");
  title.textContent = heading;
  box.appendChild(title);
  const list = document.createElement("ul");
  for (const error of errors) {
    const li = document.createElement("li");
    const note = /^notes\.(\d)$/.exec(error.path || "");
    const location = note ? { slide: Number(note[1]), label: "発表者ノート" } : fieldLocation(error.path || "");
    if (location) {
      const link = document.createElement("button");
      link.type = "button";
      link.textContent = (location.slide + 1) + "枚目 " + location.label + "：" + error.message;
      link.addEventListener("click", () => {
        state.activeSlide = location.slide;
        renderRail(); renderFields(); renderPreview(); renderQuality();
        if (note) $("#speaker-notes-box").open = true;
        document.getElementById(note ? "speaker-note-input" : "f-" + error.path.replace(/[^a-zA-Z0-9]+/g, "-")).focus();
      });
      li.appendChild(link);
    } else li.textContent = error.message;
    list.appendChild(li);
  }
  box.appendChild(list);
  box.classList.remove("hidden");
  box.focus();
}

/* ---------- purpose starters / undo / quality ---------- */
let activeStarter = null;
let starterApplySeq = 0;
let undoApplySeq = 0;

function purposeById(id) {
  return state.starters.find((s) => s.id === id) || null;
}

function updateEditorSubtitle() {
  const t = state.templates.find((x) => x.id === state.templateId);
  const base = t ? t.description : "";
  const p = state.purposeId ? purposeById(state.purposeId) : null;
  $("#editor-sub").textContent = p ? base + " ・ 用途：" + p.name + "の記入例" : base;
}

function renderUndo() {
  const bar = $("#undo-bar");
  const snap = state.undoSnapshot;
  if (!snap || !snap.templateId || !state.content) {
    bar.classList.add("hidden");
    return;
  }
  const p = snap.appliedPurposeId ? purposeById(snap.appliedPurposeId) : null;
  $("#undo-text").textContent = snap.source === "markdown" ? "Markdownの内容を反映しました。"
    : p ? "「" + p.name + "」の記入例を適用しました。"
    : "用途の記入例を適用しました。";
  bar.classList.remove("hidden");
}

function clearUndo() {
  state.undoSnapshot = null;
  const bar = $("#undo-bar");
  if (bar) bar.classList.add("hidden");
}

function expireUndo() {
  if (state.undoSnapshot) clearUndo();
}

function qualityItems() {
  if (!state.content) return [];
  const seen = new Set();
  const items = [];
  for (let slide = 0; slide < 10; slide++) {
    for (const group of fieldDefs(slide)) {
      for (const field of group.fields) {
        if (seen.has(field.path)) continue;
        seen.add(field.path);
        const value = getPath(state.content, field.path);
        const len = charCount(value);
        const location = fieldLocation(field.path);
        const slideNo = location ? location.slide : slide;
        const label = location ? location.label : group.title + "・" + field.label;
        if (field.max && len > field.max) {
          items.push({ path: field.path, kind: "error", slide: slideNo, label,
            message: field.max + "文字以内で入力してください（現在" + len + "文字）。" });
        } else if (value.trim() === "") {
          items.push({ path: field.path, kind: "blank", slide: slideNo, label,
            message: "空欄です。意図的な場合はそのままで構いません。" });
        } else if (field.rec && len > field.rec) {
          items.push({ path: field.path, kind: "rec", slide: slideNo, label,
            message: "目安" + field.rec + "文字を超えています（現在" + len + "文字）。" });
        }
      }
    }
  }
  return items;
}

/* 入力チェックの見出し(aria-live)。プレビューで枠からはみ出した欄(data-overflow)もここで読み上げる */
function syncQualitySummary(items) {
  const summary = $("#quality-summary");
  if (!summary) return;
  const errors = items.filter((i) => i.kind === "error");
  const warns = items.filter((i) => i.kind !== "error");
  const overflow = document.querySelectorAll("#canvas [data-overflow]").length;
  let message = !state.content || items.length === 0
    ? "入力チェックで気になる点はありません"
    : "入力チェック：要修正 " + errors.length + "件・確認 " + warns.length + "件";
  if (state.content && overflow) message += "（このページで枠からはみ出す欄 " + overflow + "件）";
  if (summary.textContent !== message) summary.textContent = message;
}

function renderQuality() {
  const panel = $("#quality-panel");
  const summary = $("#quality-summary");
  const list = $("#quality-list");
  if (!panel || !summary || !list) return;
  const items = qualityItems();
  syncQualitySummary(items);
  list.textContent = "";
  for (const item of items) {
    const li = document.createElement("li");
    li.className = "quality-item is-" + item.kind;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "quality-link";
    const badge = item.kind === "error" ? "要修正" : "確認";
    btn.textContent = (item.slide + 1) + "枚目 " + item.label + "：" + item.message + "（" + badge + "）";
    const path = item.path, slide = item.slide;
    btn.addEventListener("click", () => {
      state.activeSlide = slide;
      renderRail(); renderFields(); renderPreview(); renderQuality();
      const el = document.getElementById("f-" + path.replace(/[^a-zA-Z0-9]+/g, "-"));
      if (el) el.focus();
    });
    li.appendChild(btn);
    list.appendChild(li);
  }
}

function renderStarters() {
  const box = $("#starter-list");
  const panel = $("#starter-panel");
  if (!box || !panel) return;
  box.textContent = "";
  if (!state.starters.length) {
    panel.classList.add("hidden");
    return;
  }
  panel.classList.remove("hidden");
  for (const s of state.starters) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "starter-card";
    const name = document.createElement("span");
    name.className = "starter-name";
    name.textContent = s.name;
    const desc = document.createElement("span");
    desc.className = "starter-desc";
    desc.textContent = s.description;
    b.append(name, desc, icon(ICON_ARROW));
    b.setAttribute("aria-label", s.name + "の記入例で始める：" + s.description);
    b.addEventListener("click", () => openStarter(s.id));
    box.appendChild(b);
  }
}

async function loadStarters() {
  const panel = $("#starter-panel");
  const errBox = $("#starter-error");
  let data;
  try {
    const res = await fetch("/static/starters.json");
    if (!res.ok) throw new Error("fetch failed");
    data = await res.json();
  } catch (e) {
    if (panel) panel.classList.add("hidden");
    return;
  }
  if (!Array.isArray(data)) {
    if (panel) panel.classList.add("hidden");
    return;
  }
  const valid = [];
  try {
    for (const s of data) {
      if (!s || typeof s.id !== "string" || !s.id || typeof s.name !== "string" || !s.name ||
          typeof s.description !== "string" || valid.some((item) => item.id === s.id) ||
          !state.templates.some((template) => template.id === s.templateId) ||
          typeof s.content !== "object" || !s.content) continue;
      try {
        const { res } = await postJson("/api/validate", { content: s.content });
        if (!res.ok) continue;
        valid.push(s);
      } catch (e) { continue; }
    }
  } catch (e) {
    if (panel) panel.classList.add("hidden");
    return;
  }
  if (!valid.length) {
    if (panel) panel.classList.add("hidden");
    if (errBox) {
      errBox.textContent = "用途別の記入例を読み込めませんでした。テンプレートから直接選べます。";
      errBox.classList.remove("hidden");
      if (panel) panel.classList.remove("hidden");
    }
    return;
  }
  state.starters = valid;
  if (errBox) errBox.classList.add("hidden");
  renderStarters();
  if (state.purposeId && !$("#view-editor").classList.contains("hidden")) updateEditorSubtitle();
}

function updateStarterCounters() {
  const pairs = [
    ["#starter-title-top", "#starter-count-top"],
    ["#starter-title-mid", "#starter-count-mid"],
    ["#starter-title-bottom", "#starter-count-bottom"],
  ];
  for (const [inputSel, countSel] of pairs) {
    const input = $(inputSel), count = $(countSel);
    if (input && count) count.textContent = charCount(input.value) + "文字";
  }
}

function openStarter(id) {
  const starter = state.starters.find((s) => s.id === id);
  if (!starter) return;
  // A pending design selection must not change the workspace under this dialog.
  cancelTemplateSelect();
  activeStarter = starter;
  const dialog = $("#starter-dialog");
  $("#starter-dialog-title").textContent = starter.name + "の記入例で始める";
  const outline = $("#starter-outline");
  outline.textContent = "";
  try {
    for (const sec of starter.content.sections) {
      const li = document.createElement("li");
      li.textContent = sec.number + " " + sec.name;
      outline.appendChild(li);
    }
  } catch (e) { /* keep outline empty on malformed data */ }
  $("#starter-title-top").value = starter.content.title_top || "";
  $("#starter-title-mid").value = starter.content.title_mid || "";
  $("#starter-title-bottom").value = starter.content.title_bottom || "";
  updateStarterCounters();
  const warn = $("#starter-replace-warning");
  if (warn) warn.classList.toggle("hidden", !state.templateId);
  const errBox = $("#starter-dialog-error");
  if (errBox) errBox.textContent = "";
  setStarterBusy(false);
  try {
    if (typeof dialog.showModal === "function") {
      if (!dialog.open) dialog.showModal();
    } else dialog.setAttribute("open", "");
  } catch (e) {
    dialog.setAttribute("open", "");
  }
  $("#starter-title-top").focus();
}

function closeStarter() {
  const dialog = $("#starter-dialog");
  if (!dialog) return;
  if (typeof dialog.close === "function" && dialog.open) dialog.close();
  else dialog.removeAttribute("open");
  activeStarter = null;
  starterApplySeq++;
  setStarterBusy(false);
}

function setStarterBusy(busy) {
  const button = $("#starter-apply");
  button.disabled = busy;
  button.textContent = busy ? "適用中…" : "この内容で始める";
  $("#starter-form").setAttribute("aria-busy", String(busy));
  $("#starter-dialog").querySelectorAll("input").forEach((input) => { input.disabled = busy; });
}

function focusEditorTitle() {
  $("#editor-title").setAttribute("tabindex", "-1");
  $("#editor-title").focus({ preventScroll: true });
}

async function applyStarter(event) {
  if (event) event.preventDefault();
  const dialog = $("#starter-dialog");
  const starter = activeStarter;
  if (!starter || !dialog.open || $("#starter-apply").disabled) return;
  const errBox = $("#starter-dialog-error");
  const top = $("#starter-title-top").value;
  const mid = $("#starter-title-mid").value;
  const bottom = $("#starter-title-bottom").value;
  if (charCount(top) > 6 || charCount(mid) > 8 || charCount(bottom) > 8) {
    if (errBox) errBox.textContent = "表紙タイトルは上段6文字・中段8文字・下段8文字以内で入力してください。";
    return;
  }
  const snapshot = {
    content: state.content ? structuredClone(state.content) : null,
    templateId: state.templateId,
    activeSlide: state.activeSlide,
    purposeId: state.purposeId,
    appliedPurposeId: starter.id,
  };
  const revision = contentRevision;
  const seq = ++starterApplySeq;
  const isCurrent = () => seq === starterApplySeq && dialog.open;
  setStarterBusy(true);
  if (errBox) errBox.textContent = "";
  const nextContent = structuredClone(starter.content);
  nextContent.title_top = top;
  nextContent.title_mid = mid;
  nextContent.title_bottom = bottom;
  const nextDesign = currentDesign();
  const contentDesign = DS.toContent(nextDesign);
  if (contentDesign) nextContent.design = contentDesign;
  else delete nextContent.design;
  const targetTemplate = state.templateId || starter.templateId;
  try {
    await ensureScene(targetTemplate, nextDesign);
    if (!isCurrent()) return;
    if (revision !== contentRevision) {
      errBox.textContent = "編集中のため適用を中止しました。もう一度お試しください。";
      return;
    }
    const { res, data } = await postJson("/api/validate", { content: nextContent });
    if (!isCurrent()) return;
    if (revision !== contentRevision) {
      errBox.textContent = "編集中のため適用を中止しました。もう一度お試しください。";
      return;
    }
    if (!res.ok) {
      const detail = data && data.details && data.details[0];
      if (errBox) errBox.textContent = "内容を確認してください。" + (detail ? detail.message : (data && data.error) || "");
      return;
    }
    state.content = nextContent;
    state.templateId = targetTemplate;
    designStore.dispatch({ type: "starterApply", templateId: targetTemplate, design: nextDesign });
    state.activeSlide = 0;
    state.purposeId = starter.id;
    if (snapshot.templateId) state.undoSnapshot = snapshot;
    else state.undoSnapshot = null;
    closeStarter();
    $("#validation-summary").classList.add("hidden");
    showView("editor");
    renderEditor();
    renderUndo();
    renderQuality();
    markDirty();
    persistDraft();
    focusEditorTitle();
  } catch (e) {
    if (isCurrent()) {
      if (errBox) errBox.textContent = "読み込めませんでした。サーバーの起動を確認してください。編集内容は保持されています。";
    }
  } finally {
    // An older response must not enable the controls of a newer apply request.
    if (isCurrent()) setStarterBusy(false);
  }
}

async function undoStarter() {
  const snap = state.undoSnapshot;
  if (!snap || !snap.templateId) return;
  const revision = contentRevision;
  const seq = ++undoApplySeq;
  try {
    await ensureScene(snap.templateId, designOf(snap.content));
    if (seq !== undoApplySeq || revision !== contentRevision) {
      toast("編集中のため元に戻せませんでした。", true);
      return;
    }
    state.content = structuredClone(snap.content);
    state.templateId = snap.templateId;
    designStore.dispatch({ type: "undo", templateId: snap.templateId, design: designOf(snap.content) });
    state.activeSlide = Number.isInteger(snap.activeSlide) ? Math.min(Math.max(snap.activeSlide, 0), 9) : 0;
    state.purposeId = snap.purposeId || null;
    clearUndo();
    $("#validation-summary").classList.add("hidden");
    renderEditor();
    renderQuality();
    markDirty();
    persistDraft();
    toast("前の内容に戻しました。");
    focusEditorTitle();
  } catch (e) {
    if (seq === undoApplySeq) toast("プレビューを読み込めませんでした。", true);
  }
}

/* ---------- Markdown 取込 ---------- */
let mdResult = null;
let mdTimer = null;

function renderMarkdownPreview() {
  clearTimeout(mdTimer);
  mdTimer = null;
  const text = $("#md-text").value;
  const summary = $("#md-summary"), warnings = $("#md-warnings"), status = $("#md-status");
  summary.textContent = "";
  warnings.textContent = "";
  mdResult = text.trim() && state.content ? parseMarkdownToContent(text, state.content) : null;
  const ready = Boolean(mdResult && mdResult.appliedCount);
  $("#md-apply").disabled = !ready;
  status.classList.toggle("is-empty", !ready);
  if (!mdResult) { status.textContent = "貼り付けると、ここに読み取り結果が出ます。"; return; }
  const { content, detected } = mdResult;
  const notes = mdResult.warnings.length;
  status.textContent = !ready ? "取り込める項目がありません。「#」「##」の見出しと箇条書きを確認してください。"
    : mdResult.appliedCount + "欄を読み取りました" + (notes ? "（確認してほしい点 " + notes + "件）。" : "。");
  const row = (label, value, found) => {
    const wrap = document.createElement("div");
    wrap.className = found ? "is-found" : "is-kept";
    const dt = document.createElement("dt");
    dt.textContent = label;
    const dd = document.createElement("dd");
    dd.textContent = value;
    wrap.append(dt, dd);
    summary.appendChild(wrap);
  };
  const title = [content.title_top, content.title_mid, content.title_bottom].filter(Boolean).join(" / ");
  row("表紙", detected.title ? title : "現在のまま", detected.title);
  content.sections.forEach((section, i) => {
    const found = detected.sectionNames[i];
    row("セクション" + (i + 1), found ? section.name : section.name + "（現在のまま）", found);
  });
  const count = (label, n, max) => row(label, n ? n + " / " + max + "件" : "現在のまま", n > 0);
  row("概要", detected.overview ? detected.overview + "項目" : "現在のまま", detected.overview > 0);
  count("カード", detected.cards, 4);
  count("数値", detected.stats, 3);
  count("流れ", detected.timeline, 3);
  row("締めの言葉", detected.closing ? content.closing_quote : "現在のまま", detected.closing);
  for (const message of mdResult.warnings) {
    const li = document.createElement("li");
    li.textContent = message;
    warnings.appendChild(li);
  }
}

function openMarkdownDialog() {
  if (!state.content || !state.templateId) return;
  // 切替待ちのテンプレートが、開いている間に画面を差し替えないようにする
  cancelTemplateSelect();
  renderMarkdownPreview();
  $("#md-dialog").showModal();
  $("#md-text").focus();
}

function applyMarkdown(event) {
  event.preventDefault();
  if (!state.content || !state.templateId) return;
  renderMarkdownPreview();           // 入力直後の送信でも、今の文章と今の内容を基に作る
  if (!mdResult || !mdResult.appliedCount) return;
  const snapshot = {
    content: structuredClone(state.content),
    templateId: state.templateId,
    activeSlide: state.activeSlide,
    purposeId: state.purposeId,
    source: "markdown",
  };
  const next = mdResult.content;
  // 配色などの設定は文章の取込では変えない
  if (state.content.design === undefined) delete next.design;
  else next.design = structuredClone(state.content.design);
  state.content = next;
  state.undoSnapshot = snapshot;
  state.activeSlide = 0;
  state.purposeId = null;
  $("#md-dialog").close("applied");
  $("#validation-summary").classList.add("hidden");
  renderEditor();
  markDirty();
  persistDraft();
}

function bindMarkdownImport() {
  const dialog = $("#md-dialog"), text = $("#md-text"), opener = $("#import-markdown");
  opener.addEventListener("click", openMarkdownDialog);
  text.addEventListener("input", () => {
    clearTimeout(mdTimer);
    mdTimer = setTimeout(renderMarkdownPreview, 150);
  });
  text.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || !(e.ctrlKey || e.metaKey) || e.isComposing) return;
    e.preventDefault();
    $("#md-form").requestSubmit();
  });
  $("#md-sample").addEventListener("click", () => {
    if (text.value.trim() && text.value !== SAMPLE_MARKDOWN &&
        !window.confirm("入力中の文章を記入例に置き換えます。よろしいですか？")) return;
    text.value = SAMPLE_MARKDOWN;
    renderMarkdownPreview();
    text.focus();
    text.setSelectionRange(0, 0);
    text.scrollTop = 0;
  });
  $("#md-cancel").addEventListener("click", () => dialog.close());
  $("#md-form").addEventListener("submit", applyMarkdown);
  // キャンセル・Escape は開いたボタンへ、反映した時は編集画面の見出しへ戻す。貼り付けた文章は残す
  dialog.addEventListener("close", () => {
    if (dialog.returnValue === "applied") focusEditorTitle();
    else opener.focus();
    dialog.returnValue = "";
  });
}

/* ---------- PDF / PNG(ZIP) 書き出し ---------- */
const SLIDE_EXPORTS = {
  pdf: { button: "#export-pdf", label: "PDF保存", busy: "PDF生成中…", extension: "pdf", done: "PDFを保存しました。" },
  png_zip: { button: "#export-png", label: "PNG(ZIP)", busy: "PNG生成中…", extension: "zip", done: "PNG画像をZIPで保存しました。" },
};
let slideExporting = false;

async function exportSlides(format) {
  if (slideExporting || !state.content || !state.templateId) return;
  slideExporting = true;
  const spec = SLIDE_EXPORTS[format];
  const button = $(spec.button), status = $("#export-status");
  // disabled にするとフォーカスが外れるので、aria-disabled と実行中フラグで二度押しを防ぐ
  for (const other of Object.values(SLIDE_EXPORTS)) $(other.button).setAttribute("aria-disabled", "true");
  button.setAttribute("aria-busy", "true");
  button.querySelector(".btn-label").textContent = spec.busy;
  status.textContent = spec.busy;
  try {
    await settleDesign();
    const source = await exportSource();
    if (!source) return;
    const scene = await source.loadScene(source.templateId, source.design);
    const { slides, width } = await renderSlideImages(scene, source);
    let res;
    try {
      res = await fetch("/api/export-slides", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ format, filename: source.title, slides }),
      });
    } catch (err) {
      toast(NETWORK_ERROR_MESSAGE, true);
      return;
    }
    if (!res.ok) {
      let data = null;
      try { data = await res.json(); } catch (e) { data = null; }
      toast(httpErrorMessage(res, data, "書き出しに失敗しました。"), true);
      return;
    }
    const name = downloadName(res.headers.get("Content-Disposition"), "slides." + spec.extension);
    downloadBlob(await res.blob(), name);
    toast(spec.done + (width < 1920 ? "（容量に収めるため横" + width + "pxで作成しました）" : ""));
  } catch (err) {
    console.warn("画像の書き出しに失敗しました", err);
    toast(err.userMessage || (err.message === TOO_LARGE_MESSAGE ? TOO_LARGE_MESSAGE
      : "スライドを画像にできませんでした。サーバーの起動を確認して、もう一度お試しください。"), true);
  } finally {
    slideExporting = false;
    for (const other of Object.values(SLIDE_EXPORTS)) $(other.button).removeAttribute("aria-disabled");
    button.removeAttribute("aria-busy");
    button.querySelector(".btn-label").textContent = spec.label;
    status.textContent = "";
  }
}

/* ---------- init ---------- */
async function init() {
  // 閉じる時は未保存の変更を 1 回保存してみる。保存できない時は離脱を確認する
  window.addEventListener("pagehide", () => { if (draftDirty) persistDraft(); });
  window.addEventListener("beforeunload", (e) => {
    if (!draftDirty) return;
    persistDraft();
    if (draftDirty) { e.preventDefault(); e.returnValue = ""; }
  });
  $("#draft-recovery-save").addEventListener("click", () => { if (unrestoredRaw !== null) downloadDraftRaw(unrestoredRaw); });
  $("#draft-recovery-close").addEventListener("click", () => $("#draft-recovery").classList.add("hidden"));
  $("#draft-quota-save").addEventListener("click", saveCurrentAsJson);
  $("#draft-quota-retry").addEventListener("click", persistDraft);
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden" && saveTimer) persistDraft();
  });
  $("#fields").addEventListener("submit", (event) => event.preventDefault());
  $("#import-json").addEventListener("click", () => $("#import-file").click());
  document.querySelectorAll(".nav-item").forEach((b) => {
    b.addEventListener("click", () => {
      if (b.dataset.view === "drafts") showView("drafts");
      else showView("gallery");
    });
  });
  $("#clear-filter").addEventListener("click", () => {
    state.filter.q = ""; state.filter.cat = "all";
    $("#search").value = "";
    renderPills(); renderCards();
  });
  $("#search").addEventListener("input", (e) => {
    state.filter.q = e.target.value;
    renderCards();
  });
  $("#back-gallery").addEventListener("click", () => showView("gallery"));
  $("#template-change").addEventListener("click", () => showView("gallery"));
  const restartBtn = $("#starter-restart");
  if (restartBtn) restartBtn.addEventListener("click", () => {
    showView("gallery");
    const first = document.querySelector(".starter-card");
    if (first) first.focus();
    else {
      const h = $("#starter-heading");
      if (h) {
        if (!h.hasAttribute("tabindex")) h.setAttribute("tabindex", "-1");
        h.focus();
      }
    }
  });
  const undoBtn = $("#undo-btn");
  if (undoBtn) undoBtn.addEventListener("click", undoStarter);
  const starterForm = $("#starter-form");
  if (starterForm) starterForm.addEventListener("submit", applyStarter);
  const starterCancel = $("#starter-cancel");
  if (starterCancel) starterCancel.addEventListener("click", closeStarter);
  const starterDialog = $("#starter-dialog");
  if (starterDialog) starterDialog.addEventListener("cancel", (event) => { event.preventDefault(); closeStarter(); });
  for (const sel of ["#starter-title-top", "#starter-title-mid", "#starter-title-bottom"]) {
    const el = $(sel);
    if (el) el.addEventListener("input", updateStarterCounters);
  }
  $("#prev-slide").addEventListener("click", () => {
    state.activeSlide = (state.activeSlide + 9) % 10;
    renderRail(); renderFields(); renderPreview(); markDirty();
  });
  $("#next-slide").addEventListener("click", () => {
    state.activeSlide = (state.activeSlide + 1) % 10;
    renderRail(); renderFields(); renderPreview(); markDirty();
  });
  $("#style-select").addEventListener("change", (e) => {
    if (!state.content) return;
    if (e.target.value) state.content.style = e.target.value;
    else delete state.content.style;
    $("#style-note").classList.toggle("hidden", !($("#style-select").value || $("#color-select").value));
    syncStyleSelects();
    renderPreview();
    expireUndo();
    markDirty();
  });
  $("#style-samples-wrap").addEventListener("toggle", (e) => { if (e.target.open) renderStyleSamples(); });
  $("#style-samples").addEventListener("click", (e) => {
    const b = e.target.closest(".style-sample");
    if (!b) return;
    const ss = $("#style-select");
    ss.value = b.dataset.style;
    ss.dispatchEvent(new Event("change"));
  });
  $("#color-select").addEventListener("change", (e) => {
    if (!state.content) return;
    if (e.target.value) state.content.color = e.target.value;
    else delete state.content.color;
    $("#style-note").classList.toggle("hidden", !($("#style-select").value || $("#color-select").value));
    expireUndo();
    markDirty();
  });
  bindDesignPanel();
  bindSpeakerNote();
  bindBrandPanel();
  bindMarkdownImport();
  for (const [format, spec] of Object.entries(SLIDE_EXPORTS)) $(spec.button).addEventListener("click", () => exportSlides(format));
  const stage = $("#present-stage");
  presenter = createPresenter({
    stage,
    drawSlide: (svg, i) => drawSlide(svg, presentScene, i),
    getNote: (i) => noteAt(state.content && state.content.notes, i),
  });
  let presentStarting = false;
  $("#present-start").addEventListener("click", async (e) => {
    const opener = e.currentTarget;
    if (presentStarting || presenter.isOpen()) return;
    presentStarting = true;
    try {
      // 配色などの変更が応答待ちなら、その確定(失敗なら巻き戻し)を待ってから確定済みの scene で始める
      await settleDesign();
      let scene = null;
      if (state.content && state.templateId) {
        try { scene = await ensureScene(state.templateId, designStore.state.committed); } catch (err) { scene = null; }
      }
      if (!scene) { toast("プレビューを読み込めていません。少し待ってからもう一度お試しください。", true); return; }
      presentScene = sceneForPresent(scene);
      ensureStyleFonts();
      presenter.open(presentScene, designStore.state.committed.animation, 0, opener, isArt3d(state.templateId));
    } finally { presentStarting = false; }
  });
  $("#video-export").addEventListener("click", createVideoExporter({
    dialog: $("#video-dialog"), getSource: exportSource, download: downloadBlob,
  }));
  $("#export-json").addEventListener("click", async () => {
    if (!state.content) return;
    await settleDesign();
    if (!state.content) return;
    const blob = new Blob([JSON.stringify(state.content, null, 2)], { type: "application/json" });
    downloadBlob(blob, "slide-content.json");
    toast("JSONを保存しました。");
  });
  let importRequest = 0;
  $("#import-file").addEventListener("change", async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    const request = ++importRequest;
    const revision = contentRevision;
    if (file.size > MAX_JSON_BYTES) { toast("ファイルが大きすぎます（上限900KiB）。", true); return; }
    let parsed;
    try { parsed = JSON.parse(await file.text()); }
    catch (err) { toast("JSONの形式が正しくありません。現在の内容は変更していません。", true); return; }
    if (new Blob([JSON.stringify({ content: parsed })]).size > MAX_JSON_BYTES) {
      toast("JSONデータが大きすぎます（上限900KiB）。", true); return;
    }
    try {
      const { res, data } = await postJson("/api/validate", { content: parsed });
      if (request !== importRequest) return;
      if (!res.ok) {
        const detail = data && data.details && data.details[0];
        toast("取り込めませんでした。" + (detail ? detail.message : httpErrorMessage(res, data, "内容を確認してください。")), true);
        return;
      }
      if (state.templateId) {
        try { await ensureScene(state.templateId, designOf(parsed)); }
        catch (sceneError) {
          if (request === importRequest) toast("取り込めませんでした。" + (sceneError.serverMessage || "プレビューを読み込めません。サーバーの起動を確認してください。"), true);
          return;
        }
        if (request !== importRequest) return;
      }
      if (revision !== contentRevision) {
        toast("読み込み中に編集があったため、取り込みを中止しました。もう一度JSONを選択してください。", true);
        return;
      }
      assignNotes(parsed, parsed.notes);
      state.content = parsed;
      designStore.dispatch({ type: "importContent", templateId: state.templateId, design: designOf(parsed) });
      state.purposeId = null;
      clearUndo();
      $("#validation-summary").classList.add("hidden");
      syncStyleSelects(); syncDesignPanel(); renderRail(); renderFields(); renderPreview();
      updateEditorSubtitle(); renderQuality();
      markDirty();
      const w = (data && data.warnings) ? data.warnings.length : 0;
      toast(w ? "取り込みました（推奨文字数の注意" + w + "件）。" : "取り込みました。");
    } catch (error) {
      if (request === importRequest) toast("読み込めませんでした。サーバーの起動を確認してください。編集内容は保持されています。", true);
    }
  });
  $("#export-pptx").addEventListener("click", async () => {
    const btn = $("#export-pptx");
    if (btn.disabled || !state.content || !state.templateId) return;
    const problems = lengthErrors();
    if (problems.length) { showValidation(problems); return; }
    $("#validation-summary").classList.add("hidden");
    const label = btn.querySelector(".btn-label");
    btn.disabled = true;
    label.textContent = "書き出し中…";
    try {
      // 応答待ちの design は確定を待ち、確定済み(失敗なら巻き戻し後)の設定で書き出す
      await settleDesign();
      const templateId = state.templateId;
      if (!state.content || !templateId) return;
      const request = { template_id: templateId, content: state.content };
      const logo = activeLogo();
      if (logo) request.brand_logo = { data_url: logo.dataUrl, position: logo.position };
      const res = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(request),
      });
      if (!res.ok) {
        let d = null;
        try { d = await res.json(); } catch (e) { d = null; }
        if (d && d.details && res.status < 500) showValidation(d.details);
        toast(httpErrorMessage(res, d, "書き出しに失敗しました。"), true);
        return;
      }
      const blob = await res.blob();
      downloadBlob(blob, "slides_" + templateId + ".pptx");
      toast("PPTXを書き出しました。");
    } catch (err) {
      toast(NETWORK_ERROR_MESSAGE, true);
    } finally {
      btn.disabled = false;
      label.textContent = "PPTXを書き出す";
    }
  });

  const helpBackdrop = $("#help-backdrop");
  const helpClose = $("#help-close");
  let lastFocus = null;
  const openHelp = () => {
    lastFocus = document.activeElement;
    helpBackdrop.classList.remove("hidden");
    $(".app").inert = true;
    helpClose.focus();
  };
  const closeHelp = () => {
    helpBackdrop.classList.add("hidden");
    $(".app").inert = false;
    if (lastFocus && lastFocus.focus) lastFocus.focus();
  };
  $("#help-open").addEventListener("click", openHelp);
  helpClose.addEventListener("click", closeHelp);
  helpBackdrop.addEventListener("click", (e) => { if (e.target === helpBackdrop) closeHelp(); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !helpBackdrop.classList.contains("hidden")) closeHelp();
    if (e.key === "Tab" && !helpBackdrop.classList.contains("hidden")) {
      e.preventDefault();
      helpClose.focus();
    }
  });

  fetch("/api/health").then((r) => r.json()).then((h) => {
    if (h && h.version) $("#app-version").textContent = "v" + h.version;
  }).catch(() => {});

  $("#gallery-loading").classList.remove("hidden");
  try {
    const res = await fetch("/api/templates");
    if (!res.ok) throw new Error("load failed");
    const data = await res.json();
    state.templates = data.templates || [];
    state.sample = data.sample;
    state.styles = data.styles || [];
    state.colors = data.colors || [];
    state.fontStyles = data.font_styles || [];
    state.fontRoles = data.font_roles || {};
    updateCrumbMeta("gallery");
    $("#gallery-loading").classList.add("hidden");
    state.content = structuredClone(state.sample);
    designStore.dispatch({ type: "load", templateId: null, design: designOf(state.content) });
    restoreLatestDraft();
    renderPills(); renderCards();
    try {
      await loadStarters();
    } catch (e) {
      const panel = $("#starter-panel");
      if (panel) panel.classList.add("hidden");
    }
  } catch (err) {
    $("#gallery-loading").classList.add("hidden");
    $("#gallery-error").classList.remove("hidden");
    state.content = null;
  }
  $("#gallery-retry").addEventListener("click", () => location.reload());
}

init();
