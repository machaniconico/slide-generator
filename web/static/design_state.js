/* デザイン設定(content.design)の状態機械。DOM・fetch を持たない純関数 reduce(state, event) → {state, effects}。
   通常の <script>(index.html)がグローバル DesignState に置き、node からは require で読む(tests/design_state.test.cjs)。

   状態: {templateId, committed, desired, generation, inflight, lastError, rejections}
     committed  最後に受理された design(下書き・書き出し・発表はこれだけを使う)
     desired    利用者が最後に選んだ design(画面の選択表示はこれ)
     generation desired を変えるたびに 1 進む世代
     inflight   応答待ちの要求 [{gen, design}](gen 昇順)
   不変条件:
     I1 応答待ちでなければ desired と committed は同じ値。選択表示(desired)と書き出し(settle 後の committed)は同じ値になる
     I2 inflight に無い世代の応答(取り込み・テンプレ変更・巻き戻し・より新しい受理で打ち切った要求)は state を変えない
     I3 templateId を変える置き換えは inflight を空にするので、以前のテンプレの応答は全て無視される
     I4 下書きに保存する design は常に committed(effect "save" は committed を運ぶ)
     I5 isPending は「最新世代の要求が未応答」だけを見る。既定・確定済み・キャッシュ済みの design は要求なしで即確定
     I6 最新世代が拒否されたら desired を committed に戻す */
(function (root) {
  "use strict";
  const DEFAULT = Object.freeze({ variant: "default", accent: null, density: "standard", animation: "none" });
  const KEYS = Object.keys(DEFAULT);
  const VARIANTS = ["default", "alt1", "alt2", "alt3"];
  const DENSITIES = ["relaxed", "standard", "compact"];
  const ANIMATIONS = ["none", "subtle", "standard", "presenter"];

  /* content.design(欠けたキー・不正値を含みうる)→ 全キーを持つ design */
  function normalize(d) {
    const out = { ...DEFAULT };
    if (!d || typeof d !== "object") return out;
    if (VARIANTS.includes(d.variant)) out.variant = d.variant;
    if (typeof d.accent === "string" && /^#[0-9a-f]{6}$/i.test(d.accent)) out.accent = d.accent.toUpperCase();
    if (DENSITIES.includes(d.density)) out.density = d.density;
    if (ANIMATIONS.includes(d.animation)) out.animation = d.animation;
    return out;
  }
  const same = (a, b) => KEYS.every((k) => a[k] === b[k]);
  const isDefault = (d) => same(d, DEFAULT);
  /* content に書く形(既定値のキーは書かない)。全て既定なら null */
  function toContent(d) {
    const o = {};
    for (const k of KEYS) if (d[k] !== DEFAULT[k]) o[k] = d[k];
    return Object.keys(o).length ? o : null;
  }

  function initial(templateId, design) {
    const d = normalize(design);
    return {
      templateId: templateId || null, committed: d, desired: d, generation: 0, inflight: [], lastError: null, rejections: 0,
      templateSeq: 0, pendingTemplate: null,
    };
  }

  /* scene 応答の形。200 でも形が不正なら拒否として扱う(描画で落ちて確定・保存だけが進むのを防ぐ) */
  function isValidScene(scene) {
    if (!scene || typeof scene !== "object" || !Array.isArray(scene.slides) || scene.slides.length < 10) return false;
    if (!Number.isFinite(scene.width) || !Number.isFinite(scene.height)) return false;
    return scene.slides.every((sl) => sl && typeof sl === "object" && Array.isArray(sl.elements) && sl.elements.every(isValidElement));
  }
  const ELEMENT_KINDS = ["text", "rect", "roundRect", "ellipse", "line", "image"];
  const isObj = (v) => !!v && typeof v === "object" && !Array.isArray(v);
  /* 埋め込み画像の data URL。本体は空でなく 4 文字単位(= は末尾に 2 個まで)。
     4 文字の繰り返しを正規表現の量指定子で書くと数 MB で RangeError になるため、長さは別に確かめる */
  function isImageDataUrl(src) {
    const head = /^data:image\/(?:png|jpeg|gif|webp);base64,/i.exec(src);
    if (!head) return false;
    const payload = src.slice(head[0].length);
    return payload.length % 4 === 0 && /^[A-Za-z0-9+/]+={0,2}$/.test(payload);
  }
  /* 文字サイズ(pt)の上限。fitSize の縮小ループ(0.5 刻み)が有限回で終わる範囲に限る(app.js の MAX_FIT_SIZE と同じ) */
  const MAX_FONT_SIZE = 1000;
  /* fontSize は省略可。指定するなら有限で 0 < size <= MAX_FONT_SIZE(1e16 等は 0.5 引いても値が変わらず止まらない) */
  const isValidFontSize = (v) => v === undefined || v === null || (Number.isFinite(v) && v > 0 && v <= MAX_FONT_SIZE);
  /* 描画(drawSlide)が読む形: kind・座標は必須、text の paragraphs[].runs[] は配列の中身まで */
  function isValidElement(el) {
    if (!isObj(el) || !ELEMENT_KINDS.includes(el.kind)) return false;
    if (!["x", "y", "w", "h"].every((k) => Number.isFinite(el[k]))) return false;
    if (!isValidFontSize(el.fontSize)) return false;
    // binding は content のパス("a.0.b")。数値・オブジェクト等はパス解決(split)で落ちるので拒否する
    if (el.binding !== undefined && el.binding !== null && typeof el.binding !== "string") return false;
    if (el.kind === "image") {
      return typeof el.src === "string" && isImageDataUrl(el.src);
    }
    // text は描画(canvas_renderer.js の for..of)で文字列として回すので、あるなら文字列に限る(null・数値は拒否)
    if (el.text !== undefined && typeof el.text !== "string") return false;
    const hasParagraphs = el.paragraphs !== undefined && el.paragraphs !== null;
    if (hasParagraphs && !(Array.isArray(el.paragraphs) && el.paragraphs.every((p) => isObj(p) && Array.isArray(p.runs) && p.runs.every((r) => isObj(r) && isValidFontSize(r.fontSize) && typeof r.text === "string")))) return false;
    // 段落が無い(空配列含む)text 要素は el.text を 1 run として描くため、binding が無ければ文字列必須
    if (el.kind === "text" && !el.binding && !(hasParagraphs && el.paragraphs.length) && typeof el.text !== "string") return false;
    return true;
  }
  const INVALID_SCENE_MESSAGE = "プレビューの形式が正しくありません。";

  const isPending = (s) => s.inflight.some((r) => r.gen === s.generation);

  /* 置き換え(取り込み・テンプレ変更・スターター適用・元に戻す・下書き復元): 受理済みとして丸ごと差し替え、応答待ちは全て捨てる */
  function replace(s, ev) {
    const d = normalize(ev.design);
    const templateId = ev.templateId !== undefined ? ev.templateId : s.templateId;
    return {
      state: { ...s, templateId, committed: d, desired: d, generation: s.generation + 1, inflight: [], lastError: null },
      effects: [],      // 置き換えた側(取り込み・テンプレ変更など)が画面全体を描き直す
    };
  }

  function select(s, patch, cached) {
    const next = normalize({ ...s.desired, ...patch });
    if (!s.templateId || same(next, s.desired)) return { state: s, effects: [] };
    const gen = s.generation + 1;
    // 既定は常に受理される。確定済み・キャッシュ済み(以前 200)も要求不要。古い要求の応答は待たずに即確定する
    if (isDefault(next) || same(next, s.committed) || cached) {
      const st = { ...s, committed: next, desired: next, generation: gen, inflight: [] };
      const effects = [{ type: "save", design: next }, { type: "render" }];
      if (!cached) effects.push({ type: "prefetch", templateId: s.templateId, design: next });
      return { state: st, effects };
    }
    return {
      state: { ...s, desired: next, generation: gen, inflight: [...s.inflight, { gen, design: next }] },
      effects: [{ type: "request", gen, templateId: s.templateId, design: next }, { type: "render" }],
    };
  }

  /* 200 でも scene の形が不正なら拒否に読み替える("scene" を持つ応答だけ検査する) */
  function asChecked(ev) {
    if (ev.ok && "scene" in ev && !isValidScene(ev.scene)) return { ...ev, ok: false, error: { message: INVALID_SCENE_MESSAGE } };
    return ev;
  }

  function response(s, ev0) {
    const req = s.inflight.find((r) => r.gen === ev0.gen);
    if (!req) return { state: s, effects: [] };                    // I2 / I3
    const ev = asChecked(ev0);
    const latest = req.gen === s.generation;
    if (ev.ok) {
      // 受理: それより古い要求は以後意味を持たないので打ち切る(古い成功が新しい受理を上書きしない)
      const st = { ...s, committed: req.design, inflight: s.inflight.filter((r) => r.gen > req.gen) };
      return { state: st, effects: [{ type: "save", design: req.design }, { type: "render" }] };
    }
    if (!latest) {
      // 古い世代の拒否: 新しい選択が控えているので、表示も確定値も変えない
      return { state: { ...s, inflight: s.inflight.filter((r) => r.gen !== req.gen) }, effects: [] };
    }
    const message = (ev.error && ev.error.message) || "";
    const st = {
      ...s, desired: s.committed, generation: s.generation + 1, inflight: [],
      lastError: { gen: req.gen, design: req.design, message }, rejections: s.rejections + 1,
    };
    return { state: st, effects: [{ type: "rejected", message }, { type: "save", design: s.committed }, { type: "render" }] };
  }

  /* テンプレート切替。要求には切替開始時の desired を付けるが、適用する design は応答時点の state で決める:
     応答までに desired が変わった(取り込み等)なら、その design で要求し直す。400 なら標準の配色・密度(動きは保つ)で再要求 */
  function templateRequest(s, templateId, wanted, design) {
    const seq = s.templateSeq + 1;
    return {
      state: { ...s, templateSeq: seq, pendingTemplate: { seq, templateId, wanted, design } },
      effects: [{ type: "templateRequest", seq, templateId, design }],
    };
  }

  function templateResponse(s, ev0) {
    const pt = s.pendingTemplate;
    if (!pt || pt.seq !== ev0.seq) return { state: s, effects: [] };   // 打ち切られた・古い切替の応答
    const ev = asChecked(ev0);
    if (!same(s.desired, pt.wanted)) return templateRequest(s, pt.templateId, s.desired, s.desired);
    if (ev.ok) {
      const fallback = !same(pt.design, pt.wanted);
      const st = {
        ...s, templateId: pt.templateId, committed: pt.design, desired: pt.design, generation: s.generation + 1,
        inflight: [], lastError: null, pendingTemplate: null,
      };
      return { state: st, effects: [{ type: "templateApplied", templateId: pt.templateId, fallback }] };
    }
    const status = ev.error && ev.error.status;
    const fallbackDesign = { ...DEFAULT, animation: pt.wanted.animation };
    if (status === 400 && same(pt.design, pt.wanted) && !same(fallbackDesign, pt.design)) {
      return templateRequest(s, pt.templateId, pt.wanted, fallbackDesign);
    }
    return {
      state: { ...s, pendingTemplate: null },
      effects: [{ type: "templateFailed", templateId: pt.templateId, message: (ev.error && ev.error.message) || "" }],
    };
  }

  function reduce(s, ev) {
    switch (ev.type) {
      case "select": return select(s, ev.design || {}, !!ev.cached);
      case "reset": return select(s, { ...DEFAULT }, !!ev.cached);
      case "response": return response(s, ev);
      case "templateSelect": return templateRequest(s, ev.templateId, s.desired, s.desired);
      case "templateResponse": return templateResponse(s, ev);
      case "templateCancel": return s.pendingTemplate ? { state: { ...s, pendingTemplate: null }, effects: [] } : { state: s, effects: [] };
      case "load": case "importContent": case "templateChange": case "starterApply": case "undo":
        return replace(s, ev);
      default: throw new Error("unknown design event: " + ev.type);
    }
  }

  /* 表示用の値。selected(選択表示)と committed(書き出し)は応答待ちでなければ同じ値(I1) */
  function view(s) {
    return { selected: s.desired, committed: s.committed, pending: isPending(s) };
  }

  /* 状態を 1 か所に持つ薄い入れ物。run(effects, state) は dispatch ごとに同期で呼ばれる。
     settle() → Promise<{design, rejected}>: 呼んだ時点で応答待ちの最新世代が確定・拒否・置き換えされたら解決する(古い要求は待たない)。
     design は committed、rejected は待っている間に最新世代の拒否があったか。 */
  function createStore(init, run) {
    let state = init;
    const waiters = [];
    function flush() {
      if (isPending(state)) return;
      for (const w of waiters.splice(0)) w({ design: state.committed, rejected: state.rejections > w.rejections });
    }
    return {
      get state() { return state; },
      dispatch(ev) {
        const r = reduce(state, ev);
        state = r.state;
        // effects の実行(描画など)が例外を投げても、待っている settle() は必ず解決する
        try { if (run) run(r.effects, state, ev); } finally { flush(); }
        return r;
      },
      settle() {
        if (!isPending(state)) return Promise.resolve({ design: state.committed, rejected: false });
        return new Promise((resolve) => {
          const w = (v) => resolve(v);
          w.rejections = state.rejections;
          waiters.push(w);
        });
      },
    };
  }

  /* 3D テンプレの KPI 背景。stats スライドの画像の src だけを差し替え、差し替えられなければ何も変えず false。
     scene API の image 要素には name が無いので、その場合は最初の image(背景)を対象にする。
     元の slide / elements / 要素は書き換えず複製に差し替える(掴んでいる側の画像 URL は変わらない) */
  const STATS_SLIDE_INDEX = 6;
  const isPngDataUrl = (src) => typeof src === "string" && /^data:image\/png;base64,/i.test(src) && isImageDataUrl(src);
  function applyStatsArtToScene(scene, slideIndex, src) {
    const slide = scene && Array.isArray(scene.slides) ? scene.slides[slideIndex] : null;
    if (!isPngDataUrl(src) || !slide || !Array.isArray(slide.elements)) return false;
    const images = slide.elements.filter((el) => isObj(el) && el.kind === "image");
    const art = images.find((el) => el.name === "deco:art3d") || images[0];
    if (!art) return false;
    if (art.src !== src) {   // 描画のたびに呼ばれるので、同じ画像なら複製しない
      scene.slides[slideIndex] = { ...slide, elements: slide.elements.map((el) => (el === art ? { ...el, src } : el)) };
    }
    return true;
  }

  /* PNG の data URL が画像として実際にデコードできるか。Image が無い環境(Node)では確かめられないので true。
     見出しだけ正しい壊れた PNG(例: data:image/png;base64,AAAA)を 3D KPI 背景として受け取らないために使う */
  async function decodesAsImage(src, ImageCtor) {
    const Ctor = ImageCtor === undefined ? root.Image : ImageCtor;
    if (!isPngDataUrl(src)) return false;
    if (typeof Ctor !== "function") return true;
    try {
      const image = new Ctor();
      image.src = src;
      await image.decode();
      return image.naturalWidth > 0 && image.naturalHeight > 0;
    } catch (err) {
      return false;
    }
  }

  /* 後から差し替えの影響を受けない scene の写し(slides / elements / 各要素まで複製)。動画書き出し用 */
  const snapshotScene = (scene) => ({
    ...scene, slides: scene.slides.map((s) => ({ ...s, elements: s.elements.map((el) => ({ ...el })) })),
  });

  /* stats-art の古い応答を捨てる札。後の begin / cancel、またはテンプレートの切替で無効になる */
  function createStatsArtTracker() {
    let seq = 0;
    return {
      begin(templateId) { seq += 1; return { seq, templateId }; },
      cancel() { seq += 1; },
      isCurrent(ticket, templateId) { return !!ticket && ticket.seq === seq && ticket.templateId === templateId; },
    };
  }

  const api = {
    DEFAULT, VARIANTS, DENSITIES, ANIMATIONS, INVALID_SCENE_MESSAGE, MAX_FONT_SIZE,
    normalize, same, isDefault, toContent, isValidScene, initial, isPending, reduce, view, createStore,
    STATS_SLIDE_INDEX, isPngDataUrl, decodesAsImage, applyStatsArtToScene, snapshotScene, createStatsArtTracker,
  };
  root.DesignState = api;
  if (typeof module === "object" && module.exports) module.exports = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
