/* 発表モード。描画は app.js の drawSlide(svg, i) に任せ、ここでは操作・切替・登場の進行だけを持つ。
   時系列の計算は anim_timeline.js(後で動画書き出しの Canvas レンダラからも使える)。 */
const { groupIds, slideMode, slideTransition, autoSchedule, clickSchedule, scheduleFor, runSchedule } = globalThis.AnimTimeline;

const SVGNS = "http://www.w3.org/2000/svg";
const EASE = "cubic-bezier(.23,1,.32,1)";

/* 3D テンプレ用のマイクロチルトと光沢(エディタと発表で共通)。host 上のポインター位置を target の CSS 変数にするだけで、
   見た目は styles.css が持つ。無効の間はリスナーを付けない。ignore に当たる要素の上では傾けない。 */
const TILT_MAX_DEG = 2.2;
const TILT_PROPS = ["--tilt-x", "--tilt-y", "--sheen-x", "--sheen-y"];

export function createStageTilt(host, { target = host, ignore = null } = {}) {
  const query = (q) => (window.matchMedia ? window.matchMedia(q) : null);
  const reducedQuery = query("(prefers-reduced-motion: reduce)");
  const fineQuery = query("(pointer: fine)");
  let enabled = false, tilted = false, frame = 0, point = null;

  const blocked = () => {
    const selection = document.getSelection ? document.getSelection() : null;
    return Boolean(reducedQuery && reducedQuery.matches) || !(fineQuery && fineQuery.matches) || Boolean(selection && String(selection));
  };

  function reset() {
    if (frame) cancelAnimationFrame(frame);
    frame = 0;
    if (!tilted) return;
    tilted = false;
    target.removeAttribute("data-tilting");
    for (const name of TILT_PROPS) target.style.removeProperty(name);
  }

  function paint() {
    frame = 0;
    const rect = host.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const ratio = (v) => Math.min(Math.max(v, 0), 1);
    const x = ratio((point.x - rect.left) / rect.width), y = ratio((point.y - rect.top) / rect.height);
    const round = (v) => Math.round(v * 100) / 100;
    const values = [round((0.5 - y) * 2 * TILT_MAX_DEG) + "deg", round((x - 0.5) * 2 * TILT_MAX_DEG) + "deg", round(x * 100) + "%", round(y * 100) + "%"];
    TILT_PROPS.forEach((name, i) => target.style.setProperty(name, values[i]));
    target.setAttribute("data-tilting", "true");
    tilted = true;
  }

  function onMove(e) {
    const ignored = ignore && e.target && e.target.closest && e.target.closest(ignore);
    if (e.pointerType === "touch" || e.buttons || ignored || blocked()) { reset(); return; }
    point = { x: e.clientX, y: e.clientY };
    if (!frame) frame = requestAnimationFrame(paint);
  }

  const onSelection = () => { if (blocked()) reset(); };
  const hostEvents = { pointermove: onMove, pointerdown: reset, pointerleave: reset, pointercancel: reset };

  function setEnabled(on) {
    if (Boolean(on) === enabled) return;
    enabled = Boolean(on);
    const method = enabled ? "addEventListener" : "removeEventListener";
    for (const [type, fn] of Object.entries(hostEvents)) host[method](type, fn);
    document[method]("selectionchange", onSelection);
    if (window[method]) window[method]("blur", reset);
    if (reducedQuery && reducedQuery[method]) reducedQuery[method]("change", reset);
    if (enabled) target.setAttribute("data-art3d", "true");
    else { reset(); target.removeAttribute("data-art3d"); }
  }

  return { setEnabled, reset };
}

/* 経過時間の表示。1 時間未満は MM:SS、以上は H:MM:SS。負の値・数でない値は 0 */
export function formatElapsed(ms) {
  const total = Number.isFinite(ms) && ms > 0 ? Math.floor(ms / 1000) : 0;
  const two = (n) => String(n).padStart(2, "0");
  const hours = Math.floor(total / 3600);
  const rest = two(Math.floor(total / 60) % 60) + ":" + two(total % 60);
  return hours ? hours + ":" + rest : rest;
}

/* 一時停止できる経過時間。描画の間隔ではなく時刻の差で数えるので、タブが背景でもずれない。時計は差し替えられる */
export function createStopwatch(now = () => performance.now()) {
  let banked = 0, since = null;   // banked: 停止までの合計 / since: 動き出した時刻(停止中は null)
  const elapsed = () => banked + (since === null ? 0 : Math.max(now() - since, 0));
  return {
    elapsed,
    isRunning: () => since !== null,
    start() { banked = 0; since = now(); },
    pause() { if (since === null) return; banked = elapsed(); since = null; },
    resume() { if (since === null) since = now(); },
    reset() { banked = 0; if (since !== null) since = now(); },   // 動作中はそのまま数え直し、停止中は停止のまま
  };
}

const TIMER_TICK_MS = 250;
const NOTES_EMPTY_TEXT = "このスライドのノートはありません。";
const NOTES_SCROLL_KEYS = ["ArrowUp", "ArrowDown", "Home", "End"];   // PageUp/Down はリモコンが送るのでページ送りのまま

export function createPresenter({ stage, drawSlide, onClose, getNote = () => "" }) {
  const viewport = stage.querySelector("#present-viewport");
  const counter = stage.querySelector("#present-counter");
  const progress = stage.querySelector("#present-progress");
  const timerText = stage.querySelector("#present-timer");
  const timerToggle = stage.querySelector("#present-timer-toggle");
  const notesToggle = stage.querySelector("#present-notes-toggle");
  const notesPanel = stage.querySelector("#present-notes-panel");
  const notesBody = stage.querySelector("#present-notes-body");
  const stopwatch = createStopwatch();
  let tickTimer = null;
  let S = null;              // 開いている間だけ持つ状態
  let idleTimer = null;
  const tilt = createStageTilt(stage, { target: viewport, ignore: ".present-bar, .present-notes-panel" });

  const reducedQuery = window.matchMedia ? window.matchMedia("(prefers-reduced-motion: reduce)") : null;
  const reduced = () => Boolean(reducedQuery && reducedQuery.matches);

  const groupsOf = (i) => groupIds(S.scene.slides[i]);
  const modeOf = (i) => slideMode(S.preset, groupsOf(i));

  function buildLayer(i) {
    const layer = document.createElement("div");
    layer.className = "present-layer";
    const svg = document.createElementNS(SVGNS, "svg");
    svg.setAttribute("class", "present-svg");
    svg.setAttribute("role", "img");
    svg.setAttribute("aria-label", (i + 1) + "枚目のスライド");
    layer.appendChild(svg);
    viewport.appendChild(layer);          // 文字の折り返し計測のため、描く前に文書へ入れる
    drawSlide(svg, i);
    svg.style.aspectRatio = S.scene.width + " / " + S.scene.height;
    svg.style.setProperty("--ratio", String(S.scene.width / S.scene.height));
    layer.style.setProperty("--ratio", String(S.scene.width / S.scene.height));   // 光沢(layer::after)も同じ枠に重ねる
    const byGroup = new Map();
    svg.querySelectorAll("[data-anim]").forEach((el) => {
      const g = Number(el.getAttribute("data-anim"));
      if (!byGroup.has(g)) byGroup.set(g, []);
      byGroup.get(g).push(el);
    });
    layer._byGroup = byGroup;
    return layer;
  }

  function setGroup(layer, group, value) {
    for (const el of layer._byGroup.get(group) || []) el.style.opacity = String(value);
  }

  function stopRuns() {
    for (const r of S.runs) r.cancel();
    S.runs = [];
  }

  function updateCounter() {
    counter.textContent = (S.slide + 1) + " / " + S.count;
    progress.style.transform = "scaleX(" + (S.slide + 1) / S.count + ")";
  }

  function renderTimer() {
    const text = formatElapsed(stopwatch.elapsed());
    if (timerText.textContent !== text) timerText.textContent = text;
  }

  function stopTick() {
    clearInterval(tickTimer);
    tickTimer = null;
  }

  /* 表示・ボタン・interval を時計の状態に合わせる。停止中は interval を持たない */
  function syncTimer() {
    const running = stopwatch.isRunning();
    stopTick();
    if (running) tickTimer = setInterval(renderTimer, TIMER_TICK_MS);
    timerToggle.textContent = running ? "一時停止" : "再開";
    timerToggle.setAttribute("aria-pressed", String(!running));
    timerText.classList[running ? "remove" : "add"]("is-paused");
    renderTimer();
  }

  function toggleTimer() {
    if (stopwatch.isRunning()) stopwatch.pause();
    else stopwatch.resume();
    syncTimer();
  }

  function updateNote() {
    const note = String(getNote(S.slide) || "");
    const blank = note.trim() === "";
    const text = blank ? NOTES_EMPTY_TEXT : note;
    if (notesBody.textContent !== text) notesBody.textContent = text;   // 同じ文なら読み上げ直さない
    notesBody.classList[blank ? "add" : "remove"]("is-empty");
    if (S.noteSlide !== S.slide) notesBody.scrollTop = 0;
    S.noteSlide = S.slide;
  }

  /* byKeyboard: キー操作の開閉は動かさない(繰り返す操作は即時に)。ボタンの時だけ短く現れる */
  function setNotesOpen(open, byKeyboard) {
    S.notesOpen = open;
    notesPanel.dataset.enter = byKeyboard ? "instant" : "pointer";
    notesPanel.classList[open ? "remove" : "add"]("hidden");
    notesToggle.setAttribute("aria-pressed", String(open));
    notesToggle.setAttribute("aria-expanded", String(open));
    if (!open && document.activeElement === notesBody) stage.focus({ preventScroll: true });
  }

  /* 切替の動き。奥行き(親の perspective)を少し使う。動きを減らす設定では不透明度だけにする */
  function playTransition(layer, old, tr, dir) {
    const timing = { duration: tr.duration, easing: EASE };
    const d = dir >= 0 ? 1 : -1;
    const rest = "translate3d(0, 0, 0) rotateX(0deg) rotateY(0deg)";
    if (reduced()) return [layer.animate([{ opacity: 0 }, { opacity: 1 }], { duration: tr.duration, easing: "ease" })];
    if (tr.type === "push-up") {
      return [
        layer.animate([{ transform: "translate3d(0, " + d * 100 + "%, -160px) rotateX(" + d * -6 + "deg) rotateY(0deg)" }, { transform: rest }], timing),
        old.animate([{ transform: rest }, { transform: "translate3d(0, " + d * -100 + "%, -160px) rotateX(" + d * 6 + "deg) rotateY(0deg)" }], timing),
      ];
    }
    return [
      layer.animate([{ opacity: 0, transform: "translate3d(" + d * 4 + "%, 0, -90px) rotateX(0deg) rotateY(" + d * -5 + "deg)" },
        { opacity: 1, transform: rest }], timing),
      old.animate([{ opacity: 1, transform: rest },
        { opacity: 0.35, transform: "translate3d(" + d * -3 + "%, 0, -120px) rotateX(0deg) rotateY(" + d * 4 + "deg)" }], timing),
    ];
  }

  /* reveal: "none"=最初は全部隠す(click)/"auto"=自動で順に出す/"full"=全部出した状態 */
  function showSlide(i, step, reveal, dir, instant) {
    if (S.finishTransition) S.finishTransition();
    stopRuns();
    const old = S.layer;
    const layer = buildLayer(i);
    const groups = groupsOf(i), mode = modeOf(i);
    if (mode === "click") {
      groups.forEach((g, k) => setGroup(layer, g, k < step ? 1 : 0));
    } else if (mode === "auto") {
      if (reveal === "auto") {
        groups.forEach((g) => setGroup(layer, g, 0));
        const run = runSchedule(scheduleFor(groups, autoSchedule(groups, reduced())), (g, v) => setGroup(layer, g, v));
        S.runs.push(run);
      }
    }
    S.slide = i; S.step = step; S.layer = layer;
    updateCounter();
    updateNote();
    stage.dataset.slide = String(i);
    stage.dataset.design = JSON.stringify(S.scene.design || {});
    stage.dataset.transition = "none";
    if (!old) return;
    const tr = instant ? { type: "none", duration: 0 } : slideTransition(S.preset, Boolean(S.scene.slides[i].divider), reduced());
    stage.dataset.transition = tr.type;
    if (tr.type === "none") { old.remove(); return; }
    layer.style.zIndex = "2";
    const anims = playTransition(layer, old, tr, dir);
    let done = false;
    const finish = () => {
      if (done) return;
      done = true;
      anims.forEach((a) => { try { a.cancel(); } catch (e) { /* 既に終了 */ } });
      old.remove();
      layer.style.zIndex = "";
      if (S && S.finishTransition === finish) S.finishTransition = null;
    };
    S.finishTransition = finish;
    Promise.all(anims.map((a) => a.finished)).then(finish).catch(() => {});
  }

  function next() {
    if (!S) return;
    const i = S.slide, mode = modeOf(i), groups = groupsOf(i);
    if (mode === "click" && S.step < groups.length) {
      const g = groups[S.step];
      S.step += 1;
      const layer = S.layer;
      const run = runSchedule(scheduleFor([g], clickSchedule([g], 0, reduced())), (gr, v) => setGroup(layer, gr, v));
      S.runs.push(run);
      return;
    }
    if (i < S.count - 1) showSlide(i + 1, 0, "auto", 1, false);
  }

  function prev() {
    if (!S) return;
    const i = S.slide, mode = modeOf(i), groups = groupsOf(i);
    if (mode === "click" && S.step > 0) {
      stopRuns();
      S.step -= 1;
      groups.forEach((g, k) => setGroup(S.layer, g, k < S.step ? 1 : 0));
      return;
    }
    if (i > 0) {
      const p = i - 1;
      showSlide(p, groupsOf(p).length, "full", -1, false);   // 戻る時は登場済みで表示
    }
  }

  function jump(i) {
    if (!S) return;
    const fullStep = i === 0 ? 0 : groupsOf(i).length;
    showSlide(i, fullStep, i === 0 ? "auto" : "full", i >= S.slide ? 1 : -1, false);
  }

  function onKey(e) {
    if (!S || e.ctrlKey || e.metaKey || e.altKey) return;
    const onButton = e.target && e.target.closest && e.target.closest("button");
    // 長いノートを選んでいる時の上下キーは、ノートのスクロールに任せる
    if (e.target === notesBody && notesBody.scrollHeight > notesBody.clientHeight && NOTES_SCROLL_KEYS.includes(e.key)) return;
    switch (e.key) {
      case "n": case "N":
        if (e.isComposing || (e.target && e.target.closest && e.target.closest("input, textarea, select, [contenteditable]"))) return;
        if (!e.repeat) setNotesOpen(!S.notesOpen, true);
        break;
      case "ArrowRight": case "PageDown": case "ArrowDown": next(); break;
      case " ": case "Enter":
        if (onButton) return;
        next(); break;
      case "ArrowLeft": case "PageUp": case "ArrowUp": prev(); break;
      case "Home": jump(0); break;
      case "End": jump(S.count - 1); break;
      case "Escape": close(); break;
      default: return;
    }
    e.preventDefault();
    e.stopPropagation();
  }

  function wake() {
    stage.classList.remove("is-idle");
    clearTimeout(idleTimer);
    // 操作が止まったら傾きも戻す(マウスを置いたまま話す間は、スライドを正面・原寸で見せる)
    idleTimer = setTimeout(() => { stage.classList.add("is-idle"); tilt.reset(); }, 2600);
  }

  function onStageKeydown(e) {
    if (e.key === "Tab") wake();
  }

  function onStageClick(e) {
    if (e.target.closest(".present-bar, .present-notes-panel")) return;
    next();
  }

  function onFullscreenChange() {
    // ブラウザ側の操作(Esc など)で全画面が解除されたら発表も終える
    if (S && S.fullscreen && !document.fullscreenElement) close();
  }

  function open(scene, preset, start, opener, art3d) {
    if (S) return;
    S = { scene, preset, count: scene.slides.length, slide: 0, step: 0, layer: null, runs: [], finishTransition: null, fullscreen: false, opener,
      notesOpen: false, noteSlide: -1 };
    // 描画などで失敗した時に、リスナー・interval・inert を残さない
    try {
      viewport.textContent = "";
      stage.dataset.mode = "overlay";
      stage.setAttribute("role", "dialog");   // 閉じている間は他のダイアログ検出に混ざらないよう付けない
      stage.setAttribute("aria-modal", "true");
      stage.classList.remove("hidden");
      document.body.classList.add("present-open");
      const app = document.querySelector(".app");
      if (app) app.inert = true;
      document.addEventListener("keydown", onKey, true);
      stage.addEventListener("click", onStageClick);
      stage.addEventListener("mousemove", wake);
      stage.addEventListener("focusin", wake);
      stage.addEventListener("keydown", onStageKeydown);
      document.addEventListener("fullscreenchange", onFullscreenChange);
      tilt.setEnabled(art3d);
      setNotesOpen(false, true);   // 投影中に不意に見えないよう、毎回閉じた状態で始める
      stopwatch.start();
      syncTimer();
      showSlide(Math.min(Math.max(start || 0, 0), S.count - 1), 0, "auto", 1, true);
      wake();
      stage.focus({ preventScroll: true });
      if (stage.requestFullscreen) {
        stage.requestFullscreen().then(() => {
          if (!S) { if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); return; }
          S.fullscreen = true;
          stage.dataset.mode = "fullscreen";
        }).catch(() => { /* 全画面にできない環境では画面いっぱいの表示のまま(data-mode=overlay) */ });
      }
    } catch (e) {
      close();
      throw e;
    }
  }

  function close() {
    if (!S) return;
    const opener = S.opener;
    stopRuns();
    if (S.finishTransition) S.finishTransition();
    const wasFs = S.fullscreen;
    S = null;
    clearTimeout(idleTimer);
    stopwatch.pause();
    stopTick();
    notesPanel.classList.add("hidden");
    notesBody.textContent = "";
    tilt.setEnabled(false);
    document.removeEventListener("keydown", onKey, true);
    stage.removeEventListener("click", onStageClick);
    stage.removeEventListener("mousemove", wake);
    stage.removeEventListener("focusin", wake);
    stage.removeEventListener("keydown", onStageKeydown);
    document.removeEventListener("fullscreenchange", onFullscreenChange);
    stage.classList.add("hidden");
    stage.removeAttribute("role");
    stage.removeAttribute("aria-modal");
    viewport.textContent = "";
    document.body.classList.remove("present-open");
    const app = document.querySelector(".app");
    if (app) app.inert = false;
    if (wasFs && document.fullscreenElement) document.exitFullscreen().catch(() => {});
    if (onClose) onClose();
    if (opener && opener.focus) opener.focus({ preventScroll: true });
  }

  stage.querySelector("#present-next").addEventListener("click", (e) => { e.stopPropagation(); next(); });
  stage.querySelector("#present-prev").addEventListener("click", (e) => { e.stopPropagation(); prev(); });
  stage.querySelector("#present-exit").addEventListener("click", (e) => { e.stopPropagation(); close(); });

  /* 時間とノートの操作。マウスで押した時は舞台へフォーカスを戻し、次の Space / Enter がページ送りになるようにする */
  const onTool = (button, run) => button.addEventListener("click", (e) => {
    e.stopPropagation();
    if (!S) return;
    run(e);
    if (e.detail) stage.focus({ preventScroll: true });
  });
  onTool(timerToggle, toggleTimer);
  onTool(stage.querySelector("#present-timer-reset"), () => { stopwatch.reset(); renderTimer(); });
  onTool(notesToggle, (e) => setNotesOpen(!S.notesOpen, !e.detail));

  /* 発表中に scene / 動きの設定が変わった時: 同じ位置のまま描き直す */
  function replaceScene(scene, preset) {
    if (!S) return;
    S.scene = scene; S.preset = preset; S.count = scene.slides.length;
    const i = Math.min(S.slide, S.count - 1);
    showSlide(i, Math.min(S.step, groupsOf(i).length), "full", 0, true);
  }

  return { open, close, replaceScene, isOpen: () => Boolean(S) };
}
