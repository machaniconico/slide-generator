/* アニメーションの時系列計算(描画を持たない)。
   発表モード・エディタの「動きを試す」、後続の動画書き出し(Canvas レンダラ)が同じ計算を使う。
   「どの時刻に、どのグループが、どの不透明度か」は opacityAt と各 schedule 関数だけで決まる。 */

const ANIMATIONS = ["none", "subtle", "standard", "presenter"];
const REVEAL_MS = 500;                // 1 グループのフェードイン
const AUTO_GAP_MS = 500;              // standard: グループ間の遅延(500 × k)
const SLIDE_FADE_MS = 400;            // ページ切替のフェード
const PUSH_MS = 500;
const REDUCED_MS = 200;               // prefers-reduced-motion: フェードのみ・短く
const PREVIEW_CLICK_GAP_MS = 900;            // エディタで「クリック 1 回ぶん」を並べて見せる間隔

/** scene の 1 スライドから登場グループ番号(昇順・重複なし)を返す。 */
function groupIds(slide) {
  const seen = new Set();
  for (const el of (slide && slide.elements) || []) {
    if (el.kind === "text" && Number.isInteger(el.anim)) seen.add(el.anim);
  }
  return [...seen].sort((a, b) => a - b);
}

/** そのスライドの進め方。click = 1 クリック 1 グループ / auto = 自動で順に / static = 登場効果なし。 */
function slideMode(preset, groups) {
  if (!groups.length) return "static";
  if (preset === "presenter") return "click";
  if (preset === "standard") return "auto";
  return "static";
}

/** スライドへ入る時の切替。isDivider は scene の slide.divider(区切りページか)。type: none | fade | push-up。 */
function slideTransition(preset, isDivider, reduced) {
  if (preset === "none") return { type: "none", duration: 0 };
  if (reduced) return { type: "fade", duration: REDUCED_MS };
  if (preset === "presenter" && isDivider) return { type: "push-up", duration: PUSH_MS };
  return { type: "fade", duration: SLIDE_FADE_MS };
}

/** standard: k 番目のグループは 500×k ms 遅れて 500ms でフェードイン(reduced は 200 ずつ)。groups と同じ順の [{delay, duration}]。 */
function autoSchedule(groups, reduced) {
  const dur = reduced ? REDUCED_MS : REVEAL_MS, gap = reduced ? REDUCED_MS : AUTO_GAP_MS;
  return groups.map((_, k) => ({ delay: gap * k, duration: dur }));
}

/** presenter: クリックごとは groups=[1 つ]・gap=0。エディタの試し再生は全グループを間隔つきで並べる。 */
function clickSchedule(groups, gap, reduced) {
  const dur = reduced ? REDUCED_MS : REVEAL_MS, g = gap == null ? PREVIEW_CLICK_GAP_MS : gap;
  return groups.map((_, k) => ({ delay: g * k, duration: dur }));
}

/** groups と schedule を組にする(runSchedule / opacitiesAt に渡す形)。 */
function scheduleFor(groups, schedule) {
  return schedule.map((s, k) => ({ group: groups[k], delay: s.delay, duration: s.duration }));
}

/** 時刻 t(ms)での不透明度 0..1。delay 前は 0、delay+duration 以降は 1。 */
function opacityAt(t, start, duration) {
  if (t <= start) return 0;
  if (duration <= 0 || t >= start + duration) return 1;
  const x = (t - start) / duration;
  return x * x * (3 - 2 * x);   // smoothstep
}

/** schedule 全体の不透明度 {group: 0..1}。Canvas レンダラはこれを t ごとに呼ぶだけで良い。 */
function opacitiesAt(schedule, t) {
  const out = {};
  for (const s of schedule) out[s.group] = opacityAt(t, s.delay, s.duration);
  return out;
}

function scheduleEnd(schedule) {
  return schedule.reduce((m, s) => Math.max(m, s.delay + s.duration), 0);
}

/** schedule を requestAnimationFrame で進め、setOpacity(group, value) を呼ぶ。DOM は知らない。 */
function runSchedule(schedule, setOpacity, env) {
  const raf = (env && env.raf) || ((f) => requestAnimationFrame(f));
  const now = (env && env.now) || (() => performance.now());
  const end = scheduleEnd(schedule);
  const t0 = now();
  let stopped = false;
  let resolveDone;
  const finished = new Promise((r) => { resolveDone = r; });
  const apply = (t) => { for (const s of schedule) setOpacity(s.group, opacityAt(t, s.delay, s.duration)); };
  const finish = () => { stopped = true; apply(end + 1); resolveDone(); };
  const frame = () => {
    if (stopped) return;
    const t = now() - t0;
    if (t >= end) { finish(); return; }
    apply(t);
    raf(frame);
  };
  if (!schedule.length) { stopped = true; resolveDone(); return { skip() {}, cancel() {}, finished }; }
  apply(0);
  raf(frame);
  return {
    skip() { if (!stopped) finish(); },      // 途中でも最終状態にして終える
    cancel() { stopped = true; resolveDone(); },
    finished,
  };
}

// 公開: ブラウザでは <script src="/static/anim_timeline.js"> がグローバル AnimTimeline に置き(app.js / present.js はそれを読む)、
// node(node --test や require / import)では module.exports から取れる。同じ 1 ファイルで両方に動く(ESM 構文は使わない)。
const _api = { ANIMATIONS, REVEAL_MS, AUTO_GAP_MS, SLIDE_FADE_MS, PUSH_MS, REDUCED_MS, groupIds, slideMode, slideTransition, autoSchedule, clickSchedule, scheduleFor, opacityAt, opacitiesAt, scheduleEnd, runSchedule };
if (typeof globalThis !== "undefined") globalThis.AnimTimeline = _api;
if (typeof module !== "undefined" && module.exports) {
  module.exports = { ANIMATIONS, REVEAL_MS, AUTO_GAP_MS, SLIDE_FADE_MS, PUSH_MS, REDUCED_MS, groupIds, slideMode, slideTransition, autoSchedule, clickSchedule, scheduleFor, opacityAt, opacitiesAt, scheduleEnd, runSchedule };
}
