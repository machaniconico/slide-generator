// デザイン状態機械(web/static/design_state.js)の単体テスト: node --test tests/design_state.test.cjs
const test = require('node:test');
const assert = require('node:assert/strict');
const DS = require('../web/static/design_state.js');

const T1 = '01_minimal_white', T2 = '02_corporate_navy', T3 = '03_editorial_terracotta';
const V = (variant, extra) => DS.normalize(Object.assign({ variant }, extra || {}));
const DEF = DS.normalize({});

/* イベント列を流し、各段の {state, effects} を残す */
function run(events, init) {
  let s = init || DS.initial(T1, {});
  const steps = [];
  for (const ev of events) {
    const prev = s;
    const r = DS.reduce(s, ev);
    s = r.state;
    steps.push({ ev, prev, state: s, effects: r.effects });
  }
  return { state: s, steps };
}
const reqOf = (step) => step.effects.find((e) => e.type === 'request');
const savesOf = (steps) => steps.flatMap((st) => st.effects.filter((e) => e.type === 'save').map((e) => e.design));
/* 下書きに最後に保存された design(save effect は committed を運ぶ) */
const lastSaved = (steps) => { const s = savesOf(steps); return s.length ? s[s.length - 1] : null; };
const sel = (variant, extra) => ({ type: 'select', design: Object.assign({ variant }, extra || {}) });
const ok = (gen) => ({ type: 'response', gen, ok: true });
const ng = (gen) => ({ type: 'response', gen, ok: false, error: { message: 'x' } });

/* ---- 今回のブロッカー ---- */

test('blocker1_stale_template_400_keeps_selected_template_design', () => {
  // 01 で alt1 確定 → 02 用の要求は保留 → 03 を選択(templateChange) → 古い 02 の 400 → 03 + alt1 のまま
  let { state, steps } = run([sel('alt1')]);
  const g1 = reqOf(steps[0]).gen;
  ({ state } = run([ok(g1)], state));
  // selectTemplate は scene を取れた時だけ templateChange を出す(02 の要求はここでは state に入らない)
  ({ state } = run([{ type: 'templateChange', templateId: T3, design: state.desired }], state));
  const before = state;
  // 02 の応答は design 状態機械の要求ではない(gen を持たない)が、旧世代の gen で来ても無視される
  for (let g = 0; g <= before.generation; g++) {
    const r = DS.reduce(before, ng(g));
    assert.equal(r.state, before, 'stale response must not change state (gen ' + g + ')');
    assert.deepEqual(r.effects, []);
  }
  assert.equal(before.templateId, T3);
  assert.deepEqual(DS.view(before).selected, V('alt1'));
  assert.deepEqual(DS.toContent(DS.view(before).committed), { variant: 'alt1' });
});

test('blocker1_template_change_drops_pending_requests_of_old_template', () => {
  let { state, steps } = run([sel('alt1')]);
  const g1 = reqOf(steps[0]).gen;
  ({ state } = run([ok(g1), sel('alt2')], state));
  const g2 = state.generation;
  ({ state } = run([{ type: 'templateChange', templateId: T2, design: V('alt1') }], state));
  for (const r of [ok(g2), ng(g2)]) assert.equal(DS.reduce(state, r).state, state);
  assert.deepEqual(state.committed, V('alt1'));
  assert.equal(DS.isPending(state), false);
});

test('blocker2_reset_settles_immediately_without_waiting_old_request', async () => {
  const saves = [];
  const store = DS.createStore(DS.initial(T1, {}), (effects) => { for (const e of effects) if (e.type === 'save') saves.push(e.design); });
  store.dispatch(sel('alt2'));
  const g = store.state.generation;
  const resolved = [];
  const waits = ['pptx', 'json', 'present'].map((k) => store.settle().then((v) => { resolved.push(k); return v; }));
  await Promise.resolve();
  assert.deepEqual(resolved, [], 'must wait while alt2 is pending');
  store.dispatch({ type: 'reset' });
  const results = await Promise.all(waits);
  assert.deepEqual(resolved.sort(), ['json', 'pptx', 'present']);
  for (const r of results) { assert.deepEqual(r.design, DEF); assert.equal(r.rejected, false); }
  assert.deepEqual(saves[saves.length - 1], DEF, 'default saved to draft');
  // 後から来た古い要求の 400 は何も変えない
  const before = store.state;
  store.dispatch(ng(g));
  assert.equal(store.state, before);
});

test('blocker3_pagehide_keeps_last_accepted_design', () => {
  // 標準 → alt1 → alt2、alt1 だけ 200、alt2 保留中 → 下書きは alt1(committed)
  const r = run([sel('alt1'), sel('alt2')]);
  const g1 = reqOf(r.steps[0]).gen;
  const r2 = run([ok(g1)], r.state);
  assert.deepEqual(r2.state.committed, V('alt1'));
  assert.deepEqual(r2.state.desired, V('alt2'));
  assert.equal(DS.isPending(r2.state), true);
  assert.deepEqual(lastSaved(r2.steps), V('alt1'), 'accepted alt1 is saved immediately');
  assert.deepEqual(DS.toContent(r2.state.committed), { variant: 'alt1' }, 'pagehide saves committed');
});

/* ---- 前回の 3 件 ---- */

test('prev1_stale_400_does_not_overwrite_imported_json', () => {
  let { state, steps } = run([sel('alt1')]);
  ({ state } = run([ok(reqOf(steps[0]).gen)], state));
  const r = run([sel('alt2')], state);
  const g2 = reqOf(r.steps[0]).gen;
  const r2 = run([{ type: 'importContent', design: { variant: 'alt3' } }, ng(g2)], r.state);
  assert.deepEqual(r2.state.desired, V('alt3'));
  assert.deepEqual(r2.state.committed, V('alt3'));
  assert.equal(r2.steps[1].state, r2.steps[1].prev, 'stale 400 ignored');
  assert.ok(!r2.steps[1].effects.some((e) => e.type === 'rejected'));
});

test('prev2_export_waits_pending_design_and_uses_rollback', async () => {
  const store = DS.createStore(DS.initial(T1, {}));
  store.dispatch(sel('alt1')); store.dispatch(ok(store.state.generation));
  store.dispatch(sel('alt2'));
  const g = store.state.generation;
  let done = null;
  const p = store.settle().then((v) => { done = v; });
  await Promise.resolve();
  assert.equal(done, null);
  store.dispatch(ng(g));
  await p;
  assert.deepEqual(done, { design: V('alt1'), rejected: true });
  // 200 の場合は選んだ設定で解決
  store.dispatch(sel('alt2')); const g2 = store.state.generation;
  const p2 = store.settle(); store.dispatch(ok(g2));
  assert.deepEqual(await p2, { design: V('alt2'), rejected: false });
});

test('prev3_consecutive_400_roll_back_to_last_accepted', () => {
  for (const order of [[0, 1], [1, 0]]) {
    const r = run([sel('alt1'), { type: 'select', design: { density: 'compact' } }]);
    const gens = [reqOf(r.steps[0]).gen, reqOf(r.steps[1]).gen];
    const r2 = run(order.map((i) => ng(gens[i])), r.state);
    assert.deepEqual(r2.state.desired, DEF, 'order ' + order);
    assert.deepEqual(r2.state.committed, DEF);
    assert.equal(DS.isPending(r2.state), false);
    assert.equal(r2.steps.flatMap((s) => s.effects).filter((e) => e.type === 'rejected').length, 1);
    assert.equal(DS.toContent(lastSaved(r2.steps)), null, 'rejected design never saved');
  }
});

/* ---- 不変条件(個別) ---- */

test('I3_template_change_ignores_all_previous_template_responses', () => {
  const r = run([sel('alt1'), sel('alt2'), sel('alt3')]);
  const gens = r.steps.map((s) => reqOf(s).gen);
  let s = DS.reduce(r.state, { type: 'templateChange', templateId: T2, design: {} }).state;
  for (const g of gens) for (const resp of [ok(g), ng(g)]) assert.equal(DS.reduce(s, resp).state, s);
});

test('I5_cached_and_committed_designs_commit_without_request', () => {
  let { state, steps } = run([sel('alt1')]);
  ({ state } = run([ok(reqOf(steps[0]).gen), sel('alt2')], state));
  const back = DS.reduce(state, sel('alt1'));   // 確定済みへ戻すのは要求不要
  assert.ok(!back.effects.some((e) => e.type === 'request'));
  assert.equal(DS.isPending(back.state), false);
  const cached = DS.reduce(state, Object.assign(sel('alt3'), { cached: true }));
  assert.ok(!cached.effects.some((e) => e.type === 'request' || e.type === 'prefetch'));
  assert.deepEqual(cached.state.committed, V('alt3'));
});

test('I6_rejection_restores_selection_to_committed', () => {
  const r = run([sel('alt1')]);
  const r2 = run([ng(reqOf(r.steps[0]).gen)], r.state);
  assert.deepEqual(DS.view(r2.state).selected, DEF);
  assert.deepEqual(r2.state.lastError.design, V('alt1'));
});

test('select_without_template_or_same_design_is_noop', () => {
  const s0 = DS.initial(null, {});
  assert.equal(DS.reduce(s0, sel('alt1')).state, s0);
  const s1 = DS.initial(T1, { variant: 'alt1' });
  assert.equal(DS.reduce(s1, sel('alt1')).state, s1);
});

/* ---- 性質テスト: 3 回の select と応答の到着順・成否の全組み合わせで I1〜I6 ---- */

test('property_all_orders_and_outcomes_keep_invariants', () => {
  const CHOICES = [{ variant: 'alt1' }, { variant: 'alt2' }, { variant: 'alt3' }, { ...DS.DEFAULT }];
  let sequences = 0;
  function check(state, events, accepted) {
    // state, 発行済み要求 [{gen, design, answered}]、残りの select、受理されたことのある design 集合
    const { s, reqs, selects } = state;
    if (!selects.length && reqs.every((r) => r.answered)) {
      sequences++;
      // 全応答後: 応答待ちなし、I1
      assert.equal(DS.isPending(s), false, events);
      assert.ok(DS.same(s.desired, s.committed), 'I1 final ' + events);
      return;
    }
    const step = (ev, label, nextReqs, nextSelects) => {
      const r = DS.reduce(s, ev);
      const ns = r.state;
      const evs = events + ' ' + label;
      const acc = new Set(accepted);
      // I1: 応答待ちでなければ選択表示と書き出しの design は同じ
      if (!DS.isPending(ns)) assert.ok(DS.same(DS.view(ns).selected, DS.view(ns).committed), 'I1 ' + evs);
      if (ev.type === 'response') {
        const live = s.inflight.some((q) => q.gen === ev.gen);
        // I2: inflight に無い世代の応答は state を変えない
        if (!live) { assert.equal(ns, s, 'I2 ' + evs); assert.deepEqual(r.effects, []); }
        if (live && ev.ok) acc.add(JSON.stringify(s.inflight.find((q) => q.gen === ev.gen).design));
        if (live && !ev.ok) {
          if (ev.gen === s.generation) {
            // I6: 最新世代の拒否 → 確定値は変えず、選択表示を確定値へ戻す
            assert.ok(DS.same(ns.committed, s.committed), 'I6 committed ' + evs);
            assert.ok(DS.same(ns.desired, s.committed), 'I6 desired ' + evs);
            assert.ok(r.effects.some((e) => e.type === 'rejected'));
          } else {
            // 古い世代の拒否は表示も確定値も変えない
            assert.ok(DS.same(ns.desired, s.desired) && DS.same(ns.committed, s.committed), 'old reject ' + evs);
          }
        }
        // I5: 最新世代に応答が来たら(成否とも)応答待ちは解ける。古い要求が残っていても待たない
        if (live && ev.gen === s.generation) assert.equal(DS.isPending(ns), false, 'I5 ' + evs);
      }
      if (ev.type === 'select' && DS.isDefault(ns.desired)) {
        acc.add(JSON.stringify(DS.DEFAULT));
        assert.equal(DS.isPending(ns), false, 'I5 default commits at once ' + evs);
      }
      // I4: 保存される design は常に committed で、受理されたことがある値
      for (const e of r.effects.filter((x) => x.type === 'save')) {
        assert.ok(DS.same(e.design, ns.committed), 'I4 save=committed ' + evs);
      }
      assert.ok(acc.has(JSON.stringify(ns.committed)), 'I4 committed was accepted ' + evs + ' ' + JSON.stringify(ns.committed));
      // pending ⇔ 最新世代の要求が inflight にある
      assert.equal(DS.isPending(ns), ns.inflight.some((q) => q.gen === ns.generation));
      const req = r.effects.find((e) => e.type === 'request');
      const nr = nextReqs.slice();
      if (req) nr.push({ gen: req.gen, answered: false });
      check({ s: ns, reqs: nr, selects: nextSelects }, evs, acc);
    };
    if (selects.length) step({ type: 'select', design: selects[0] }, 'sel' + JSON.stringify(selects[0].variant), reqs, selects.slice(1));
    reqs.forEach((q, i) => {
      if (q.answered) return;
      const nr = reqs.map((x, j) => (j === i ? { ...x, answered: true } : x));
      step(ok(q.gen), 'ok' + q.gen, nr, selects);
      step(ng(q.gen), 'ng' + q.gen, nr, selects);
    });
  }
  for (const a of CHOICES) for (const b of CHOICES) for (const c of CHOICES) {
    const init = DS.initial(T1, {});
    check({ s: init, reqs: [], selects: [a, b, c] }, '', new Set([JSON.stringify(init.committed)]));
  }
  assert.ok(sequences > 1000, 'enumerated ' + sequences);
});

test('property_template_change_mid_flight_ignores_old_responses', () => {
  // 3 回の select の後、任意の時点でテンプレ変更 → 以前の応答は全て無視(I3)
  for (let cut = 0; cut <= 3; cut++) {
    const evs = [sel('alt1'), sel('alt2'), sel('alt3')];
    const r = run(evs);
    const gens = r.steps.map((s) => reqOf(s).gen);
    let s = r.state;
    for (let i = 0; i < cut; i++) s = DS.reduce(s, ok(gens[i])).state;
    s = DS.reduce(s, { type: 'templateChange', templateId: T3, design: { variant: 'alt1' } }).state;
    const fixed = s;
    for (const g of gens) for (const resp of [ok(g), ng(g)]) assert.equal(DS.reduce(fixed, resp).state, fixed);
    assert.equal(fixed.templateId, T3);
  }
});

/* ---- レビュー 5 回目: テンプレ切替 × 取り込み / 不正な scene ---- */
const SCENE = { width: 960, height: 540, slides: Array.from({ length: 10 }, () => ({ elements: [] })) };
const tReq = (r) => r.effects.find((e) => e.type === 'templateRequest');
const tOk = (seq) => ({ type: 'templateResponse', seq, ok: true, scene: SCENE });
const t400 = (seq) => ({ type: 'templateResponse', seq, ok: false, error: { status: 400, message: 'x' } });

test('review5_1_template_switch_keeps_design_imported_while_waiting', () => {
  // 01 で取り込み検証中に 02 を選択 → 取り込みが先に完了 → 02 の scene が返る → 02 + 取り込んだ alt1
  let s = DS.initial(T1, {});
  let r = DS.reduce(s, { type: 'templateSelect', templateId: T2 });
  const first = tReq(r); assert.deepEqual(first.design, DEF);
  s = DS.reduce(r.state, { type: 'importContent', templateId: T1, design: { variant: 'alt1' } }).state;
  r = DS.reduce(s, tOk(first.seq));
  assert.equal(r.state.templateId, T1, 'not applied with the design captured at switch start');
  const again = tReq(r); assert.deepEqual(again.design, V('alt1'), 're-requested with the imported design');
  r = DS.reduce(r.state, tOk(again.seq));
  const applied = r.effects.find((e) => e.type === 'templateApplied');
  assert.deepEqual(applied, { type: 'templateApplied', templateId: T2, fallback: false });
  assert.equal(r.state.templateId, T2);
  assert.deepEqual(r.state.committed, V('alt1')); assert.deepEqual(r.state.desired, V('alt1'));
  // 取り込んだ配色が 02 で 400 なら標準(動きは保つ)へ戻して知らせる
  let q = DS.reduce(DS.initial(T1, { variant: 'alt1', animation: 'subtle' }), { type: 'templateSelect', templateId: T2 });
  q = DS.reduce(q.state, t400(tReq(q).seq));
  assert.deepEqual(tReq(q).design, DS.normalize({ animation: 'subtle' }));
  q = DS.reduce(q.state, tOk(tReq(q).seq));
  assert.equal(q.effects[0].fallback, true);
  assert.deepEqual(q.state.committed, DS.normalize({ animation: 'subtle' }));
});

test('review5_1_cancelled_or_superseded_template_switch_is_ignored', () => {
  let r = DS.reduce(DS.initial(T1, {}), { type: 'templateSelect', templateId: T2 });
  const seq2 = tReq(r).seq;
  r = DS.reduce(r.state, { type: 'templateSelect', templateId: T3 });
  const seq3 = tReq(r).seq;
  assert.equal(DS.reduce(r.state, tOk(seq2)).state, r.state, 'older switch ignored');
  assert.equal(DS.reduce(r.state, t400(seq2)).state, r.state);
  const c = DS.reduce(r.state, { type: 'templateCancel' }).state;
  assert.equal(DS.reduce(c, tOk(seq3)).state, c, 'cancelled switch ignored');
});

test('review5_2_invalid_scene_200_is_rejected_not_committed', () => {
  const r = run([sel('alt1'), sel('alt2')]);
  const g2 = reqOf(r.steps[1]).gen;
  for (const bad of [{}, { slides: [] }, { width: 1, height: 1, slides: [{}] }, null]) {
    const x = DS.reduce(r.state, { type: 'response', gen: g2, ok: true, scene: bad });
    assert.deepEqual(x.state.committed, DEF, JSON.stringify(bad));
    assert.deepEqual(x.state.desired, DEF);
    assert.equal(x.effects[0].type, 'rejected'); assert.equal(x.effects[0].message, DS.INVALID_SCENE_MESSAGE);
    assert.ok(!x.effects.some((e) => e.type === 'save' && !DS.same(e.design, DEF)), 'alt2 never saved');
  }
  const t = DS.reduce(DS.initial(T1, {}), { type: 'templateSelect', templateId: T2 });
  const tf = DS.reduce(t.state, { type: 'templateResponse', seq: tReq(t).seq, ok: true, scene: {} });
  assert.equal(tf.effects[0].type, 'templateFailed'); assert.equal(tf.state.templateId, T1);
});

test('review5_2_settle_resolves_even_if_effects_throw', async () => {
  const saved = [];
  const store = DS.createStore(DS.initial(T1, {}), (effects, s) => {
    for (const e of effects) {
      if (e.type === 'save') saved.push(e.design);
      if (e.type === 'render' && !DS.isPending(s)) throw new Error('render failed');
    }
  });
  store.dispatch(sel('alt2'));
  const waits = [store.settle(), store.settle()];
  assert.throws(() => store.dispatch({ type: 'response', gen: store.state.generation, ok: true, scene: SCENE }), /render failed/);
  const res = await Promise.all(waits);
  for (const v of res) assert.deepEqual(v, { design: V('alt2'), rejected: false });
  assert.deepEqual(saved[saved.length - 1], V('alt2'));
});

test('property_template_switch_x_import_x_invalid_responses', () => {
  // 台本: select alt1 → select alt2(順序固定)、取り込み alt3、02 への切替を任意の順に挟む。
  // 応答は発行後の任意の時点に、design は ok / 400 / 200 だが不正な scene、テンプレは ok / 400
  const scripts = [sel('alt1'), sel('alt2')];
  const extra = [{ type: 'importContent', templateId: T1, design: { variant: 'alt3' } }, { type: 'templateSelect', templateId: T2 }];
  let count = 0;
  function walk(s, todo, outstanding, accepted, log) {
    const moves = [];
    if (todo.length) {
      const nextSel = todo.find((e) => e.type === 'select');
      for (const e of todo) if (e.type !== 'select' || e === nextSel) moves.push({ ev: e, todo: todo.filter((x) => x !== e), out: outstanding });
    }
    outstanding.forEach((o, i) => {
      const rest = outstanding.filter((_, j) => j !== i);
      const outs = o.kind === 'design'
        ? [{ type: 'response', gen: o.gen, ok: true, scene: SCENE }, ng(o.gen), { type: 'response', gen: o.gen, ok: true, scene: {} }]
        : [tOk(o.seq), t400(o.seq)];
      for (const ev of outs) moves.push({ ev, todo, out: rest });
    });
    if (!moves.length) {
      count++;
      assert.equal(DS.isPending(s), false, log);
      assert.ok(DS.same(s.desired, s.committed), 'I1 final ' + log);
      assert.equal(s.pendingTemplate, null, 'template switch resolved ' + log);
      return;
    }
    for (const m of moves) {
      const r = DS.reduce(s, m.ev);
      const ns = r.state;
      const lg = log + ' ' + m.ev.type + (m.ev.ok === undefined ? '' : m.ev.ok ? (m.ev.scene && !m.ev.scene.slides ? ':bad' : ':ok') : ':ng');
      const acc = new Set(accepted);
      if (m.ev.type === 'response' || m.ev.type === 'templateResponse') {
        const live = m.ev.type === 'response' ? s.inflight.some((q) => q.gen === m.ev.gen) : !!(s.pendingTemplate && s.pendingTemplate.seq === m.ev.seq);
        if (!live) assert.equal(ns, s, 'I2 ' + lg);
        if (m.ev.type === 'response' && live && m.ev.ok && m.ev.scene && m.ev.scene.slides) acc.add(JSON.stringify(s.inflight.find((q) => q.gen === m.ev.gen).design));
        if (m.ev.type === 'response' && m.ev.ok && !(m.ev.scene && m.ev.scene.slides)) assert.ok(DS.same(ns.committed, s.committed), 'invalid scene never committed ' + lg);
      }
      if (m.ev.type === 'importContent') acc.add(JSON.stringify(V('alt3')));
      const applied = r.effects.find((e) => e.type === 'templateApplied');
      if (applied) {
        acc.add(JSON.stringify(ns.committed));
        // 適用する design は応答時点の desired(標準へ戻した時だけ例外)
        if (!applied.fallback) assert.ok(DS.same(ns.committed, s.desired), 'applied design = desired at response time ' + lg);
        else assert.ok(DS.same(ns.committed, DS.normalize({ animation: s.desired.animation })), lg);
      }
      if (DS.isDefault(ns.committed)) acc.add(JSON.stringify(DEF));
      if (!DS.isPending(ns)) assert.ok(DS.same(ns.desired, ns.committed), 'I1 ' + lg);
      for (const e of r.effects.filter((x) => x.type === 'save')) assert.ok(DS.same(e.design, ns.committed), 'I4 ' + lg);
      assert.ok(acc.has(JSON.stringify(ns.committed)), 'I4 accepted ' + lg + ' ' + JSON.stringify(ns.committed));
      const out = m.out.slice();
      for (const e of r.effects) {
        if (e.type === 'request') out.push({ kind: 'design', gen: e.gen });
        if (e.type === 'templateRequest') out.push({ kind: 'template', seq: e.seq });
      }
      walk(ns, m.todo, out, acc, lg);
    }
  }
  const init = DS.initial(T1, {});
  walk(init, [...scripts, ...extra], [], new Set([JSON.stringify(init.committed)]), '');
  assert.ok(count > 1000, 'enumerated ' + count);
});

test('final_invalid_scene_elements_are_rejected', () => {
  const sl = (elements) => ({ width: 960, height: 540, slides: Array.from({ length: 10 }, () => ({ elements })) });
  const good = { kind: 'text', x: 0, y: 0, w: 10, h: 10, paragraphs: [{ runs: [{ text: 'a' }] }] };
  assert.equal(DS.isValidScene(sl([good, { kind: 'line', x: 0, y: 0, w: 1, h: 0 }])), true);
  for (const bad of [null, 1, {}, { kind: 'star', x: 0, y: 0, w: 1, h: 1 }, { kind: 'rect', x: 0, y: 0, w: 1 },
    { ...good, paragraphs: [null] }, { ...good, paragraphs: [{ runs: [null] }] }, { ...good, paragraphs: {} }]) {
    assert.equal(DS.isValidScene(sl([good, bad])), false, JSON.stringify(bad));
  }
  const r = run([sel('alt1')]);
  const x = DS.reduce(r.state, { type: 'response', gen: reqOf(r.steps[0]).gen, ok: true, scene: sl([null]) });
  assert.equal(x.effects[0].type, 'rejected'); assert.deepEqual(x.state.committed, DEF);
});

test('scene accepts embedded raster art and rejects external or malformed image sources', () => {
  const image = { kind: 'image', x: 0, y: 0, w: 960, h: 540, src: 'data:image/png;base64,iVBORw0KGgo=' };
  const scene = { width: 960, height: 540, slides: Array(10).fill({ elements: [image] }) };
  assert.equal(DS.isValidScene(scene), true);
  for (const src of [undefined, 'https://example.org/image.png', 'data:image/png;base64,', 'data:text/html;base64,AAAA']) {
    image.src = src;
    assert.equal(DS.isValidScene(scene), false);
  }
});

test('image src requires non-empty, 4-character padded base64', () => {
  const image = { kind: 'image', x: 0, y: 0, w: 960, h: 540, src: '' };
  const scene = { width: 960, height: 540, slides: Array(10).fill({ elements: [image] }) };
  const check = (payload) => { image.src = 'data:image/png;base64,' + payload; return DS.isValidScene(scene); };
  for (const bad of ['A===', '', 'ABC', 'AB', 'A', '====', 'AA=A', 'AAAA=', 'AAAAA', 'AAAA\n']) {
    assert.equal(check(bad), false, JSON.stringify(bad));
  }
  for (const good of ['AAAA', 'iVBORw0KGgo=', 'iVBORw==', 'iVBORw0K', 'A'.repeat(8 * 1024 * 1024)]) {
    assert.equal(check(good), true, good.slice(0, 16) + ' (' + good.length + ')');
  }
  // 短い全パターンで、4 文字単位を書き下した厳密な正規表現と同じ判定になる
  const strict = /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=|[A-Za-z0-9+/]{4})$/;
  let payloads = [''];
  for (let n = 0; n <= 8; n++) {
    for (const s of payloads) assert.equal(check(s), strict.test(s), JSON.stringify(s));
    payloads = payloads.flatMap((s) => [s + 'A', s + '=', s + '-']);
  }
});

/* ---- 画面側の回帰テスト(DOM は最小の代役) ---- */
const fs = require('node:fs');
const path = require('node:path');
const readStatic = (name) => fs.readFileSync(path.join(__dirname, '..', 'web', 'static', name), 'utf8');
const importStatic = (name) => import('data:text/javascript;base64,' + Buffer.from(readStatic(name)).toString('base64'));
/* app.js は読み込むと画面を組み立てるため、対象の関数だけを切り出して評価する */
const slice = (src, from, to) => {
  const a = src.indexOf(from), b = src.indexOf(to, a);
  assert.ok(a >= 0 && b > a, 'source markers not found: ' + from);
  return src.slice(a, b);
};

test('mini thumbnail caps long combining-character text and stays linear', async () => {
  const { estWidth } = await importStatic('width_table.js');
  const app = readStatic('app.js');
  const source = slice(app, 'const THUMB_TEXT_MIN', 'function renderFields()')
    + slice(app, 'const MIN_FIT_SIZE', 'function escColor')
    + slice(app, 'function escColor', 'async function videoSource');
  let measured = 0;
  const counting = (text, size) => { measured += text.length; return estWidth(text, size); };
  const nodes = [];
  const fakeDocument = { createElementNS: (ns, tag) => { const n = { tag, textContent: '', setAttribute() {} }; nodes.push(n); return n; } };
  const state = { content: { t: '' } };
  const drawThumb = new Function('document', 'estWidth', 'getPath', 'state', 'SVGNS', 'shapeNode', source + '; return drawThumb;')(
    fakeDocument, counting, (content, key) => content[key], state, '', () => ({}));
  const svg = { firstChild: null, setAttribute() {}, appendChild() {} };
  const scene = { width: 960, height: 540, slides: [{ background: '#ffffff', elements: [
    { kind: 'text', binding: 't', x: 0, y: 0, w: 600, h: 200, fontSize: 40 },
  ] }] };
  for (const value of ['A' + '́'.repeat(20000), 'あ'.repeat(20000), 'a' + '\u{1F600}'.repeat(20000)]) {
    state.content.t = value;
    measured = 0;
    nodes.length = 0;
    drawThumb(svg, scene, 0);
    assert.ok(measured < 100000, 'measured characters: ' + measured);
    for (const n of nodes) {
      assert.ok(n.textContent.length <= 240, 'line length ' + n.textContent.length);
      assert.ok(!/[\uD800-\uDBFF]$/.test(n.textContent), 'split surrogate pair');
    }
  }
});

test('presenter wakes on focus and Tab, and removes those listeners on close', async () => {
  const fakeTarget = () => {
    const listeners = new Map(), classes = new Set();
    return {
      listeners, dataset: {},
      classList: { add: (c) => classes.add(c), remove: (c) => classes.delete(c), contains: (c) => classes.has(c) },
      addEventListener(type, fn) { if (!listeners.has(type)) listeners.set(type, new Set()); listeners.get(type).add(fn); },
      removeEventListener(type, fn) { if (listeners.has(type)) listeners.get(type).delete(fn); },
      emit(type, ev) { for (const fn of listeners.get(type) || []) fn(ev || {}); },
      setAttribute() {}, removeAttribute() {}, focus() {}, appendChild() {}, remove() {},
      style: { setProperty() {} },
      querySelectorAll: () => [],
    };
  };
  const stage = fakeTarget();
  const parts = new Map();
  stage.querySelector = (sel) => { if (!parts.has(sel)) parts.set(sel, fakeTarget()); return parts.get(sel); };
  const saved = { window: globalThis.window, document: globalThis.document, AnimTimeline: globalThis.AnimTimeline };
  const doc = Object.assign(fakeTarget(), { body: fakeTarget(), querySelector: () => null, createElement: fakeTarget, createElementNS: fakeTarget, fullscreenElement: null });
  Object.assign(globalThis, { window: {}, document: doc, AnimTimeline: require('../web/static/anim_timeline.js') });
  try {
    const { createPresenter } = await importStatic('present.js');
    const presenter = createPresenter({ stage, drawSlide() {} });
    presenter.open({ width: 960, height: 540, slides: [{ elements: [] }] }, 'none', 0, null);
    for (const [type, ev] of [['focusin', {}], ['keydown', { key: 'Tab' }]]) {
      stage.classList.add('is-idle');
      stage.emit(type, ev);
      assert.equal(stage.classList.contains('is-idle'), false, type + ' must wake the bar');
    }
    presenter.close();
    for (const [type, set] of stage.listeners) assert.equal(set.size, 0, 'listener left on stage: ' + type);
  } finally {
    Object.assign(globalThis, saved);
  }
});

test('styles keep the focused presenter bar visible and give the editor title a snug focus ring', () => {
  const css = readStatic('styles.css');
  const hide = css.indexOf('.present-stage.is-idle .present-bar, .present-stage.is-idle .present-counter { opacity: 0; }');
  const show = css.indexOf('.present-stage.is-idle .present-bar:focus-within, .present-stage.is-idle .present-bar:hover { opacity: 1; pointer-events: auto; }');
  assert.ok(hide >= 0 && show > hide);
  assert.match(css, /#editor-title:focus, #editor-title:focus-visible \{ outline: none; \}/);
  assert.match(css, /\.editor-head \.page-title \{[^}]*width: fit-content/);
});

test('video renderer survives an image that fails to decode and skips drawing it', async () => {
  class FakeImage {
    get complete() { return true; }
    get naturalWidth() { return this.src === 'bad' ? 0 : 10; }
    decode() { return this.src === 'good' ? Promise.resolve() : Promise.reject(new Error('EncodingError')); }
  }
  const saved = { Image: globalThis.Image, document: globalThis.document };
  Object.assign(globalThis, { Image: FakeImage, document: { createElement: () => ({ getContext: () => ({}) }) } });
  try {
    const { createCanvasRenderer } = await importStatic('canvas_renderer.js');
    // partial: 寸法は読めるがデコードに失敗する画像
    const elements = ['bad', 'partial', 'good'].map((src) => ({ kind: 'image', src, x: 0, y: 0, w: 1, h: 1 }));
    const draw = await createCanvasRenderer({ width: 960, height: 540, slides: [{ elements }] }, {});
    const drawn = [];
    const ctx = { canvas: { width: 960, height: 540 }, save() {}, restore() {}, scale() {}, fillRect() {}, drawImage: (img) => drawn.push(img.src) };
    draw(ctx, 0, {});
    assert.deepEqual(drawn, ['good']);
  } finally {
    Object.assign(globalThis, saved);
  }
});

/* ---- 3D KPI プレビュー(stats-art) ---- */

const png = (body) => 'data:image/png;base64,' + body;
const OLD_ART = png('AAAA'), NEW_ART = png('QkJCQg==');
const statsScene = (elements) => ({
  width: 960, height: 540,
  slides: Array.from({ length: 10 }, (_, i) => ({ elements: i === DS.STATS_SLIDE_INDEX ? elements : [] })),
});
const image = (extra) => Object.assign({ kind: 'image', x: 0, y: 0, w: 960, h: 540, src: OLD_ART }, extra || {});

test('stats art replaces only the stats slide picture, preferring deco:art3d', () => {
  const text = { kind: 'text', x: 0, y: 0, w: 1, h: 1, text: '' };
  const unnamed = statsScene([image(), text]);   // scene API の image 要素には name が無い
  assert.equal(DS.applyStatsArtToScene(unnamed, DS.STATS_SLIDE_INDEX, NEW_ART), true);
  assert.equal(unnamed.slides[6].elements[0].src, NEW_ART);
  assert.deepEqual(unnamed.slides[6].elements[1], text);
  assert.equal(DS.isValidScene(unnamed), true);

  const named = statsScene([image(), image({ name: 'deco:art3d' })]);
  assert.equal(DS.applyStatsArtToScene(named, DS.STATS_SLIDE_INDEX, NEW_ART), true);
  assert.deepEqual(named.slides[6].elements.map((el) => el.src), [OLD_ART, NEW_ART]);
});

test('stats art is a no-op without a target picture (non-3D template, bad scene)', () => {
  const flat = statsScene([{ kind: 'rect', x: 0, y: 0, w: 1, h: 1 }]);
  const before = structuredClone(flat);
  assert.equal(DS.applyStatsArtToScene(flat, DS.STATS_SLIDE_INDEX, NEW_ART), false);
  assert.equal(DS.applyStatsArtToScene(flat, 99, NEW_ART), false);
  assert.deepEqual(flat, before);
  for (const scene of [null, undefined, {}, { slides: [] }]) {
    assert.equal(DS.applyStatsArtToScene(scene, DS.STATS_SLIDE_INDEX, NEW_ART), false);
  }
});

test('stats art rejects anything but a well-formed PNG data URL', () => {
  const scene = statsScene([image()]);
  const bad = [null, undefined, '', 123, 'https://example.com/a.png', 'javascript:alert(1)',
    'data:image/jpeg;base64,AAAA', 'data:image/svg+xml;base64,AAAA', png(''), png('abc'), png('AA"A'), 'data:image/png,AAAA'];
  for (const src of bad) assert.equal(DS.applyStatsArtToScene(scene, DS.STATS_SLIDE_INDEX, src), false, String(src));
  assert.equal(scene.slides[6].elements[0].src, OLD_ART);
});

test('stats art tracker discards older responses, template switches and cancels', () => {
  const tracker = DS.createStatsArtTracker();
  const first = tracker.begin(T1);
  assert.equal(tracker.isCurrent(first, T1), true);
  const second = tracker.begin(T1);
  assert.equal(tracker.isCurrent(first, T1), false, 'superseded by a newer request');
  assert.equal(tracker.isCurrent(second, T1), true);
  assert.equal(tracker.isCurrent(second, T2), false, 'template switched before the response');
  tracker.cancel();
  assert.equal(tracker.isCurrent(second, T1), false, 'cancelled');
  assert.equal(tracker.isCurrent(null, T1), false);
});

test('stage tilt stays within 2.2deg, resets at once and obeys motion / pointer / press / selection guards', async () => {
  const target = () => {
    const listeners = new Map(), attrs = new Map(), props = new Map();
    return {
      listeners, attrs, props,
      addEventListener(type, fn) { if (!listeners.has(type)) listeners.set(type, new Set()); listeners.get(type).add(fn); },
      removeEventListener(type, fn) { if (listeners.has(type)) listeners.get(type).delete(fn); },
      emit(type, ev) { for (const fn of listeners.get(type) || []) fn(ev || {}); },
      count() { return [...listeners.values()].reduce((n, set) => n + set.size, 0); },
      setAttribute(k, v) { attrs.set(k, v); }, removeAttribute(k) { attrs.delete(k); },
      style: { setProperty: (k, v) => props.set(k, v), removeProperty: (k) => props.delete(k) },
      getBoundingClientRect: () => ({ left: 0, top: 0, width: 200, height: 100 }),
    };
  };
  const media = { '(prefers-reduced-motion: reduce)': false, '(pointer: fine)': true };
  let selected = '';
  const win = Object.assign(target(), { matchMedia: (q) => ({ get matches() { return media[q]; } }) });
  const doc = Object.assign(target(), { getSelection: () => ({ toString: () => selected }) });
  const saved = {};
  for (const k of ['window', 'document', 'AnimTimeline', 'requestAnimationFrame', 'cancelAnimationFrame']) saved[k] = globalThis[k];
  Object.assign(globalThis, {
    window: win, document: doc, AnimTimeline: require('../web/static/anim_timeline.js'),
    requestAnimationFrame: (fn) => { fn(); return 0; }, cancelAnimationFrame() {},
  });
  try {
    const { createStageTilt } = await importStatic('present.js');
    const host = target();
    const tilt = createStageTilt(host);
    const move = (extra) => host.emit('pointermove', Object.assign({ pointerType: 'mouse', buttons: 0, clientX: 999, clientY: -50 }, extra || {}));
    const flat = (why) => { assert.equal(host.attrs.has('data-tilting'), false, why); assert.equal(host.props.size, 0, why); };

    move();
    flat('disabled stage must not react');
    tilt.setEnabled(true);
    assert.equal(host.attrs.get('data-art3d'), 'true');
    move();
    assert.deepEqual(Object.fromEntries(host.props), { '--tilt-x': '2.2deg', '--tilt-y': '2.2deg', '--sheen-x': '100%', '--sheen-y': '0%' });

    for (const [type, emitter] of [['pointerleave', host], ['pointerdown', host], ['blur', win]]) {
      move();
      emitter.emit(type);
      flat(type + ' resets');
    }
    move({ buttons: 1 }); flat('button held');
    move({ pointerType: 'touch' }); flat('touch');
    media['(pointer: fine)'] = false; move(); flat('coarse pointer'); media['(pointer: fine)'] = true;
    media['(prefers-reduced-motion: reduce)'] = true; move(); flat('reduced motion'); media['(prefers-reduced-motion: reduce)'] = false;
    move(); selected = 'abc'; doc.emit('selectionchange'); flat('text selection'); selected = '';

    move();
    tilt.setEnabled(false);
    flat('non-3D switch resets');
    assert.equal(host.attrs.has('data-art3d'), false);
    assert.equal(host.count() + doc.count() + win.count(), 0, 'listeners removed');
  } finally {
    Object.assign(globalThis, saved);
  }
});

test('stats art arriving during a video export does not change the pictures the export preloaded', async () => {
  const app = readStatic('app.js');
  const live = statsScene([image()]);
  const videoSource = new Function('DS', 'designStore', 'state', 'designOf', 'ensureScene', 'flushStatsArt', 'LINE_HEIGHT', 'fitSize', 'sceneKey',
    slice(app, 'async function videoSource', 'function renderPreview()') + '; return videoSource;')(
    DS, { settle: async () => {} }, { content: {}, templateId: T1, scenes: new Map() }, () => ({ density: 'standard' }), async () => live, async () => {}, {}, () => 0,
    () => 'k');
  class FakeImage {
    get complete() { return true; }
    get naturalWidth() { return 10; }
    decode() { return Promise.resolve(); }
  }
  const saved = { Image: globalThis.Image, document: globalThis.document };
  Object.assign(globalThis, { Image: FakeImage, document: { createElement: () => ({ getContext: () => ({}) }) } });
  try {
    const { createCanvasRenderer } = await importStatic('canvas_renderer.js');
    const source = await videoSource();
    const scene = await source.loadScene(source.templateId, source.design);
    const draw = await createCanvasRenderer(scene, source);
    const drawn = [];
    const ctx = { canvas: { width: 960, height: 540 }, save() {}, restore() {}, scale() {}, fillRect() {}, drawImage: (img) => drawn.push(img.src) };
    assert.equal(DS.applyStatsArtToScene(live, DS.STATS_SLIDE_INDEX, NEW_ART), true);
    draw(ctx, DS.STATS_SLIDE_INDEX, {});
    assert.deepEqual(drawn, [OLD_ART]);
    assert.equal(scene.slides[DS.STATS_SLIDE_INDEX].elements[0].src, OLD_ART);
    assert.equal(live.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART, 'the editor still gets the new art');
  } finally {
    Object.assign(globalThis, saved);
  }
});

test('stats art swaps in copies and leaves the previous slide and elements untouched', () => {
  const scene = statsScene([image()]);
  const slide = scene.slides[DS.STATS_SLIDE_INDEX], elements = slide.elements, art = elements[0];
  assert.equal(DS.applyStatsArtToScene(scene, DS.STATS_SLIDE_INDEX, NEW_ART), true);
  assert.equal(art.src, OLD_ART);
  assert.equal(elements[0], art);
  assert.equal(slide.elements, elements);
  const next = scene.slides[DS.STATS_SLIDE_INDEX];
  assert.equal(next.elements[0].src, NEW_ART);
  assert.equal(DS.applyStatsArtToScene(scene, DS.STATS_SLIDE_INDEX, NEW_ART), true);
  assert.equal(scene.slides[DS.STATS_SLIDE_INDEX], next, 'same art again must not copy on every render');
});

/* app.js の stats-art 部分を、手動で進めるタイマーと差し替え可能な通信で動かす */
const statsArtHarness = (opts = {}) => {
  const app = readStatic('app.js');
  const timers = new Map(), requests = [];
  let timerId = 0;
  const content = { value: '20%' };
  const scenes = new Map([['scene', statsScene([image()])]]);
  const art3d = { value: opts.art3d !== false };
  const { syncStatsArt: sync, flushStatsArt: flush } = new Function('DS', 'state', 'isArt3d', 'designStore', 'getPath', 'sceneKey', 'postJson', 'showStatsArt', 'setTimeout', 'clearTimeout', 'console',
    slice(app, 'const STATS_ART_DELAY_MS', '/* 届いた画像を今の画面へ') + '; return { syncStatsArt, flushStatsArt };')(
    DS, { content, templateId: T1, scenes }, () => art3d.value, { state: { committed: {} } },
    (c) => c.value, () => 'scene',
    (url, body) => new Promise((resolve, reject) => requests.push({ resolve, reject, body })),
    () => sync(),
    (fn) => { timers.set(++timerId, fn); return timerId; }, (id) => timers.delete(id),
    { warn() {} });
  const elapse = () => {
    const due = [...timers.values()];
    timers.clear();
    return due.map((fn) => fn());
  };
  const artSrc = () => scenes.get('scene').slides[DS.STATS_SLIDE_INDEX].elements[0].src;
  return { content, sync, flush, elapse, requests, artSrc, art3d };
};
const okArt = { res: { ok: true, status: 200 }, data: { src: NEW_ART } };
const abortError = () => Object.assign(new Error('aborted'), { name: 'AbortError' });

test('a failed stats art request is retried when the same input is synced again', async () => {
  const failures = {
    'HTTP 503': (r) => r.resolve({ res: { ok: false, status: 503 }, data: null }),
    'network error': (r) => r.reject(new TypeError('Failed to fetch')),
    'abort': (r) => r.reject(abortError()),
    'unparsable 200': (r) => r.resolve({ res: { ok: true, status: 200 }, data: null }),
    'invalid src 200': (r) => r.resolve({ res: { ok: true, status: 200 }, data: { src: 'x' } }),
  };
  for (const [name, fail] of Object.entries(failures)) {
    const h = statsArtHarness();
    h.sync();
    const [first] = h.elapse();
    fail(h.requests[0]);
    await first;
    h.sync();
    const [second] = h.elapse();
    assert.equal(h.requests.length, 2, name);
    h.requests[1].resolve(okArt);
    await second;
    h.sync();
    h.elapse();
    assert.equal(h.requests.length, 2, name + ': a successful result is cached');
  }
});

test('a superseded stats art request does not release the newer pending one', async () => {
  const h = statsArtHarness();
  h.sync();
  const [old] = h.elapse();
  h.content.value = '30%';
  h.sync();                          // 新しい組は待機中(まだ要求していない)
  h.requests[0].reject(abortError());
  await old;
  h.sync();
  const running = h.elapse();
  assert.equal(running.length, 1);
  assert.equal(h.requests.length, 2);
  h.sync();                          // 要求中の同じ組は重ねて要求しない
  assert.equal(h.elapse().length, 0);
  h.requests[1].resolve(okArt);
  await running[0];
});

test('a late failure of an old stats art request leaves the in-flight newer one alone', async () => {
  const h = statsArtHarness();
  h.sync();
  const [old] = h.elapse();
  h.content.value = '30%';
  h.sync();
  const [newer] = h.elapse();
  h.requests[0].reject(new TypeError('Failed to fetch'));
  await old;
  h.sync();
  assert.equal(h.elapse().length, 0);
  assert.equal(h.requests.length, 2);
  h.requests[1].resolve(okArt);
  await newer;
});

/* ---- Astra R2 ブロッカー 1: 動画書き出しは待機中・要求中の KPI 画像を反映してから scene を写す ---- */
const settledWithin = async (p) => {
  let done = false;
  p.then(() => { done = true; });
  for (let i = 0; i < 20; i++) await Promise.resolve();
  return done;
};

test('blocker_statsart_flush_sends_debounced_request_at_once_and_waits_for_it', async () => {
  const h = statsArtHarness();
  h.content.value = '100%';
  h.sync();
  const [first] = h.elapse();
  h.requests[0].resolve({ res: { ok: true, status: 200 }, data: { src: OLD_ART } });
  await first;
  h.content.value = '15%';
  h.sync();                                          // デバウンス中(まだ要求していない)
  assert.equal(h.requests.length, 1);
  const flushing = h.flush();
  assert.equal(h.requests.length, 2, 'flush sends the debounced request without waiting for the timer');
  assert.deepEqual(h.requests[1].body.stats[0][0], '15%');
  assert.equal(await settledWithin(flushing), false, 'flush waits for the response');
  h.requests[1].resolve(okArt);
  await flushing;
  assert.equal(h.artSrc(), NEW_ART, 'the 3D gauge matches the 15% text');
  assert.equal(h.elapse().length, 0, 'no leftover debounced request');
});

test('blocker_statsart_flush_waits_for_in_flight_request', async () => {
  const h = statsArtHarness();
  h.content.value = '15%';
  h.sync();
  h.elapse();                                        // 要求中
  const flushing = h.flush();
  assert.equal(h.requests.length, 1, 'the in-flight request for the same input is not duplicated');
  assert.equal(await settledWithin(flushing), false);
  h.requests[0].resolve(okArt);
  await flushing;
  assert.equal(h.artSrc(), NEW_ART);
});

test('blocker_statsart_flush_replaces_stale_in_flight_request_with_latest_input', async () => {
  const h = statsArtHarness();
  h.content.value = '100%';
  h.sync();
  h.elapse();                                        // 100% を要求中(応答は来ないまま)
  h.content.value = '15%';
  const flushing = h.flush();
  assert.equal(h.requests.length, 2);
  assert.deepEqual(h.requests[1].body.stats[0][0], '15%');
  h.requests[1].resolve(okArt);
  await flushing;
  assert.equal(h.artSrc(), NEW_ART);
  h.requests[0].resolve({ res: { ok: true, status: 200 }, data: { src: png('Q0NDQw==') } });
  await Promise.resolve();
  assert.equal(h.artSrc(), NEW_ART, 'a late stale response does not overwrite the latest art');
});

test('blocker_statsart_flush_resolves_on_failure_cache_and_non_3d', async () => {
  const fail = statsArtHarness();
  fail.content.value = '15%';
  const flushing = fail.flush();
  fail.requests[0].resolve({ res: { ok: false, status: 400 }, data: null });
  await flushMicrotasks();
  assert.equal(fail.requests.length, 2, 'retried once');
  fail.requests[1].resolve({ res: { ok: false, status: 400 }, data: null });
  assert.equal(await flushing, false);               // reject しない
  assert.equal(fail.requests.length, 2);
  assert.equal(fail.artSrc(), OLD_ART, 'a failed request keeps the current picture');
  const net = statsArtHarness();
  const f2 = net.flush();
  net.requests[0].reject(new TypeError('Failed to fetch'));
  await flushMicrotasks();
  net.requests[1].resolve(okArt);
  assert.equal(await f2, true, 'the retry succeeded');
  assert.equal(net.artSrc(), NEW_ART);

  const cached = statsArtHarness();
  const f3 = cached.flush();
  cached.requests[0].resolve(okArt);
  assert.equal(await f3, true);
  assert.equal(await cached.flush(), true);
  assert.equal(cached.requests.length, 1, 'a cached result needs no request');

  const flat = statsArtHarness({ art3d: false });
  assert.equal(await flat.flush(), true);
  assert.equal(flat.requests.length, 0);
});

test('blocker_statsart_flush_retries_after_a_failed_background_request', async () => {
  const h = statsArtHarness();
  h.content.value = '90%';
  h.sync();
  const [first] = h.elapse();
  h.requests[0].resolve({ res: { ok: false, status: 503 }, data: null });
  await first;
  const flushing = h.flush();
  assert.equal(h.requests.length, 2);
  h.requests[1].resolve(okArt);
  assert.equal(await flushing, true);
  assert.equal(h.artSrc(), NEW_ART);
});

test('blocker_statsart_flush_rejects_a_target_that_differs_from_the_current_input', async () => {
  const h = statsArtHarness();
  const target = (value) => ({ templateId: T1, design: {}, content: { value } });
  const first = h.flush(target('20%'));
  h.requests[0].resolve(okArt);
  assert.equal(await first, true);
  assert.equal(await h.flush(target('90%')), false, 'the export copy no longer matches the input');
  assert.equal(h.requests.length, 1);
});

test('blocker_statsart_export_is_aborted_when_the_art_cannot_be_synced', async () => {
  const app = readStatic('app.js');
  const MESSAGE = /const STATS_ART_UNSYNCED_MESSAGE = "([^"]+)"/.exec(app)[1];
  const targets = [];
  const videoSource = new Function('DS', 'designStore', 'state', 'designOf', 'ensureScene', 'flushStatsArt', 'LINE_HEIGHT', 'fitSize', 'sceneKey', 'STATS_ART_UNSYNCED_MESSAGE',
    slice(app, 'async function videoSource', 'function renderPreview()') + '; return videoSource;')(
    DS, { settle: async () => {} }, { content: { a: 1 }, templateId: T1, scenes: new Map() }, () => ({ density: 'standard' }),
    async () => statsScene([image()]), async (target) => { targets.push(target); return false; }, {}, () => 0, () => 'k', MESSAGE);
  const source = await videoSource();
  await assert.rejects(source.loadScene(source.templateId, source.design), (err) => err.userMessage === MESSAGE);
  assert.deepEqual(targets, [{ templateId: T1, design: { density: 'standard' }, content: { a: 1 } }]);
  assert.match(app, /toast\(err\.userMessage \|\|/, 'PDF / PNG export shows the reason');
  assert.match(readStatic('video_export.js'), /error\.userMessage \? error\.userMessage/, 'video export shows the reason');
});

test('blocker_statsart_video_loadScene_flushes_before_snapshot', async () => {
  const app = readStatic('app.js');
  const live = statsScene([image()]);
  const order = [];
  const videoSource = new Function('DS', 'designStore', 'state', 'designOf', 'ensureScene', 'flushStatsArt', 'LINE_HEIGHT', 'fitSize', 'sceneKey',
    slice(app, 'async function videoSource', 'function renderPreview()') + '; return videoSource;')(
    DS, { settle: async () => { order.push('settle'); } }, { content: {}, templateId: T1, scenes: new Map() }, () => ({ density: 'standard' }),
    async () => { order.push('ensureScene'); return live; },
    async () => { order.push('flush'); await Promise.resolve(); DS.applyStatsArtToScene(live, DS.STATS_SLIDE_INDEX, NEW_ART); },
    {}, () => 0, () => 'k');
  const source = await videoSource();
  const scene = await source.loadScene(source.templateId, source.design);
  assert.deepEqual(order, ['settle', 'ensureScene', 'flush']);
  assert.equal(scene.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART, 'the snapshot carries the flushed art');
  assert.notEqual(scene.slides[DS.STATS_SLIDE_INDEX], live.slides[DS.STATS_SLIDE_INDEX], 'still an isolated copy');
  DS.applyStatsArtToScene(live, DS.STATS_SLIDE_INDEX, OLD_ART);
  assert.equal(scene.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART, 'later art does not leak into the export');
});

/* ---- Astra R2 ブロッカー 2: 非文字列の binding は scene として拒否し、パス解決も落ちない ---- */
test('blocker_non_string_binding_is_rejected_and_path_lookup_is_guarded', () => {
  const sl = (el) => ({ width: 960, height: 540, slides: Array.from({ length: 10 }, (_, i) => ({ elements: i === 9 ? [el] : [] })) });
  const text = { kind: 'text', x: 0, y: 0, w: 10, h: 10, text: '' };
  for (const ok of [undefined, null, '', 'title_top', 'sections.1.slides.1.stats.0.0']) {
    assert.equal(DS.isValidScene(sl({ ...text, binding: ok })), true, JSON.stringify(ok));
  }
  for (const bad of [1, 0, true, {}, ['title_top'], { split: () => [] }]) {
    assert.equal(DS.isValidScene(sl({ ...text, binding: bad })), false, JSON.stringify(bad));
  }
  const r = run([sel('alt1')]);
  const x = DS.reduce(r.state, { type: 'response', gen: reqOf(r.steps[0]).gen, ok: true, scene: sl({ ...text, binding: 1 }) });
  assert.equal(x.effects[0].type, 'rejected');
  assert.deepEqual(x.state.committed, DEF);

  const app = readStatic('app.js');
  const { getPath, setPath } = new Function(slice(app, 'function getPath(', '/* ---------- ') + '; return { getPath, setPath };')();
  const content = { title_top: 'T', a: [{ b: 'x' }] };
  assert.equal(getPath(content, 'a.0.b'), 'x');
  for (const bad of [1, null, undefined, {}, ['a']]) {
    assert.doesNotThrow(() => getPath(content, bad));
    assert.equal(getPath(content, bad), '');
    assert.equal(setPath(content, bad, 'v'), false);
  }
});

/* ---- Astra R3 ブロッカー 1: 先読みと動画の loadScene が同じキーで並ぶと、動画だけ古い KPI 画像になる ---- */
/* app.js の scene キャッシュ(sceneUrl 〜 ensureScene)と videoSource を、手動で応答させる fetch で動かす */
function sceneHarness() {
  const app = readStatic('app.js');
  const fetches = [];
  const fetch = (url) => new Promise((resolve) => fetches.push({ url, respond: (scene) => resolve({ ok: true, json: async () => scene }) }));
  const state = { content: {}, templateId: T1, scenes: new Map(), lastScene: new Map() };
  const art = { flush: async () => {} };
  const api = new Function('DS', 'state', 'fetch', 'DESIGN_DEFAULT', 'designStore', 'designOf', 'flushStatsArt', 'LINE_HEIGHT', 'fitSize',
    slice(app, 'function sceneUrl(', 'function currentScene()')
    + slice(app, 'async function videoSource', 'function renderPreview()')
    + '; return { sceneKey, ensureScene, videoSource };')(
    DS, state, fetch, DS.DEFAULT, { settle: async () => {} }, () => DEF, () => art.flush(), {}, () => 0);
  return { ...api, state, fetches, art };
}
const flushMicrotasks = () => new Promise((resolve) => setImmediate(resolve));

test('blocker_r3_prefetch_and_video_loadScene_share_one_scene_fetch', async () => {
  const h = sceneHarness();
  const key = h.sceneKey(T1, DEF);
  const prefetch = h.ensureScene(T1, DEF);                  // 先読み(応答待ち)
  const source = await h.videoSource();
  h.art.flush = async () => {                                // stats-art は応答時点のキャッシュの scene に反映する
    DS.applyStatsArtToScene(h.state.scenes.get(key), DS.STATS_SLIDE_INDEX, NEW_ART);
  };
  const exported = source.loadScene(T1, DEF);                // 同じキーで動画書き出しが並ぶ
  await flushMicrotasks();
  assert.equal(h.fetches.length, 1, 'the same key must not be fetched twice while in flight');
  h.fetches[0].respond(statsScene([image()]));
  const [pre, snap] = await Promise.all([prefetch, exported]);
  assert.equal(h.state.scenes.get(key), pre, 'the cache keeps the one scene both callers got');
  assert.equal(pre.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART);
  assert.equal(snap.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART, 'the video gets the latest KPI art');
  // 取得後は同じキーで再取得しない・失敗した取得は次の呼び出しでやり直せる
  assert.equal(await h.ensureScene(T1, DEF), pre);
  assert.equal(h.fetches.length, 1);
});

test('blocker_r3_video_loadScene_snapshots_the_latest_cached_scene_after_flush', async () => {
  // 「動画取得 → 先読み → stats-art」の順: flush 中にキャッシュが新しい scene へ替わり、stats-art はそちらに入る
  const h = sceneHarness();
  const key = h.sceneKey(T1, DEF);
  const stale = statsScene([image()]);
  h.state.scenes.set(key, stale);
  const fresh = statsScene([image()]);
  h.art.flush = async () => {
    await Promise.resolve();
    h.state.scenes.set(key, fresh);
    DS.applyStatsArtToScene(h.state.scenes.get(key), DS.STATS_SLIDE_INDEX, NEW_ART);
  };
  const source = await h.videoSource();
  const snap = await source.loadScene(T1, DEF);
  assert.equal(stale.slides[DS.STATS_SLIDE_INDEX].elements[0].src, OLD_ART);
  assert.equal(snap.slides[DS.STATS_SLIDE_INDEX].elements[0].src, NEW_ART, 'not the stale scene the fetch returned');
  assert.notEqual(snap.slides[DS.STATS_SLIDE_INDEX], fresh.slides[DS.STATS_SLIDE_INDEX], 'still an isolated copy');
});

test('blocker_r3_failed_scene_fetch_is_not_shared_forever', async () => {
  const h = sceneHarness();
  const first = h.ensureScene(T1, DEF);
  await flushMicrotasks();
  h.fetches[0].respond({ width: 960, height: 540, slides: [] });   // 形が不正 → 拒否
  await assert.rejects(first, /invalid scene/);
  const second = h.ensureScene(T1, DEF);
  await flushMicrotasks();
  assert.equal(h.fetches.length, 2, 'a rejected fetch is retried, not reused');
  h.fetches[1].respond(statsScene([image()]));
  assert.ok(await second);
});

/* ---- Astra R3 ブロッカー 2: fontSize: 1e16 で fitSize の s -= 0.5 が進まず止まらない ---- */
test('blocker_r3_huge_font_size_is_rejected_and_fitSize_terminates', async () => {
  const sl = (el) => ({ width: 960, height: 540, slides: Array.from({ length: 10 }, (_, i) => ({ elements: i === 9 ? [el] : [] })) });
  const text = { kind: 'text', text: 'A', x: 0, y: 0, w: 10, h: 10 };
  const runEl = (fontSize) => ({ ...text, paragraphs: [{ runs: [{ text: 'A', fontSize }] }] });
  for (const ok of [undefined, null, 0.5, 18, DS.MAX_FONT_SIZE]) {
    assert.equal(DS.isValidScene(sl({ ...text, fontSize: ok })), true, 'el ' + String(ok));
    assert.equal(DS.isValidScene(sl(runEl(ok))), true, 'run ' + String(ok));
  }
  for (const bad of [1e16, DS.MAX_FONT_SIZE + 0.5, Infinity, -Infinity, NaN, 0, -1, '18', true, {}]) {
    assert.equal(DS.isValidScene(sl({ ...text, fontSize: bad })), false, 'el ' + String(bad));
    assert.equal(DS.isValidScene(sl(runEl(bad))), false, 'run ' + String(bad));
  }
  const r = run([sel('alt1')]);
  const x = DS.reduce(r.state, { type: 'response', gen: reqOf(r.steps[0]).gen, ok: true, scene: sl({ ...text, fontSize: 1e16 }) });
  assert.equal(x.effects[0].type, 'rejected');
  assert.deepEqual(x.state.committed, DEF);

  // 検査をすり抜けた値でも fitSize は有限回で終わる(上限は design_state.js と同じ)
  const { estWidth } = await importStatic('width_table.js');
  const app = readStatic('app.js');
  assert.equal(Number(/const MAX_FIT_SIZE = (\d+)/.exec(app)[1]), DS.MAX_FONT_SIZE);
  let calls = 0;
  const counting = (t, s) => { calls += 1; if (calls > 100000) throw new Error('fitSize does not terminate'); return estWidth(t, s); };
  const fitSize = new Function('estWidth', slice(app, 'const MIN_FIT_SIZE', 'function escColor') + '; return fitSize;')(counting);
  for (const base of [1e16, Number.MAX_VALUE, Infinity, NaN, -5, 0, undefined, '1e16']) {
    calls = 0;
    const size = fitSize(10, 10, 'A', base, 1.25);
    assert.ok(Number.isFinite(size) && size > 0 && size <= DS.MAX_FONT_SIZE, String(base) + ' -> ' + size);
  }
  assert.equal(fitSize(600, 200, 'A', 40, 1.25), 40, 'normal sizes are unchanged');
});

/* ---- Astra R4 の回帰 ---- */
test('astra_r4_template_400_with_animation_only_design_fails_without_rerequest', () => {
  // 動きだけ変えた design は「標準 + 同じ動き」と同一。400 で同じ要求を繰り返さず失敗として知らせる
  let r = DS.reduce(DS.initial(T1, { animation: 'subtle' }), { type: 'templateSelect', templateId: T2 });
  assert.deepEqual(tReq(r).design, DS.normalize({ animation: 'subtle' }));
  r = DS.reduce(r.state, t400(tReq(r).seq));
  assert.equal(tReq(r), undefined, 'no re-request with the identical design');
  assert.deepEqual(r.effects, [{ type: 'templateFailed', templateId: T2, message: 'x' }]);
  assert.equal(r.state.pendingTemplate, null);
  assert.equal(r.state.templateId, T1);
});

test('astra_r4_run_text_must_be_string_when_present', () => {
  const sl = (elements) => ({ width: 960, height: 540, slides: Array.from({ length: 10 }, () => ({ elements })) });
  const txt = (runs) => ({ kind: 'text', x: 0, y: 0, w: 10, h: 10, paragraphs: [{ runs }] });
  for (const runs of [[{ text: 'a' }], [{ text: '' }], [{ text: 'a' }, { text: 'b' }]]) {
    assert.equal(DS.isValidScene(sl([txt(runs)])), true, JSON.stringify(runs));
  }
  // canvas_renderer.js の for (const ch of run.text) で TypeError になる形はすべて拒否する
  for (const runs of [[{ text: 42 }], [{ text: 'a' }, { text: {} }], [{ text: ['a'] }], [{ text: true }], [{ text: null }], [{}], [{ text: undefined }]]) {
    assert.equal(DS.isValidScene(sl([txt(runs)])), false, JSON.stringify(runs));
  }
  // el.text: あるなら文字列。段落なし(省略・null・空配列)の text 要素は binding が無ければ el.text 必須
  const box = (extra) => ({ kind: 'text', x: 0, y: 0, w: 10, h: 10, ...extra });
  for (const extra of [{ text: 'a' }, { text: '' }, { text: 'a', paragraphs: [] }, { binding: 'title' }, { binding: 'title', paragraphs: null }, { paragraphs: [{ runs: [{ text: 'a' }] }] }]) {
    assert.equal(DS.isValidScene(sl([box(extra)])), true, JSON.stringify(extra));
  }
  for (const extra of [{ text: 42 }, { text: null }, { text: {} }, {}, { paragraphs: [] }, { paragraphs: null }, { text: 42, paragraphs: [{ runs: [{ text: 'a' }] }] }]) {
    assert.equal(DS.isValidScene(sl([box(extra)])), false, JSON.stringify(extra));
  }
  // 図形でも text があるなら文字列に限る(省略は可)
  const rect = (extra) => ({ kind: 'rect', x: 0, y: 0, w: 10, h: 10, ...extra });
  assert.equal(DS.isValidScene(sl([rect({})])), true);
  assert.equal(DS.isValidScene(sl([rect({ text: 42 })])), false);
});

/* ---- 壊れた 3D 画像(200 で data:image/png;base64,AAAA が返る)---- */

class DecodeImage {
  get complete() { return true; }
  get naturalWidth() { return this.src === 'partial' || !this.ok() ? 0 : 10; }
  get naturalHeight() { return this.naturalWidth; }
  ok() { return !String(this.src).endsWith('AAAA') && this.src !== 'bad'; }
  decode() { return this.ok() ? Promise.resolve() : Promise.reject(new Error('EncodingError')); }
}
const withGlobals = async (globals, fn) => {
  const saved = Object.fromEntries(Object.keys(globals).map((key) => [key, globalThis[key]]));
  Object.assign(globalThis, globals);
  try { return await fn(); } finally { Object.assign(globalThis, saved); }
};
const fakeDocument = { createElement: () => ({ getContext: () => ({}), toDataURL: () => 'data:image/png;base64,QQ==' }) };

test('decodesAsImage rejects a PNG data URL that does not decode, and passes in Node without Image', async () => {
  assert.equal(await DS.decodesAsImage(png('AAAA'), DecodeImage), false);
  assert.equal(await DS.decodesAsImage(NEW_ART, DecodeImage), true);
  assert.equal(await DS.decodesAsImage('data:image/jpeg;base64,QQ==', DecodeImage), false);
  assert.equal(await DS.decodesAsImage(5, DecodeImage), false);
  assert.equal(typeof globalThis.Image, 'undefined');
  assert.equal(await DS.decodesAsImage(png('AAAA')), true, 'Node: cannot check, the export renderer rejects instead');
  assert.equal(await DS.decodesAsImage(png('AAAA'), null), true);
});

test('stats-art response that does not decode is not cached as synced', async () => {
  const body = slice(readStatic('app.js'), 'async function requestStatsArt', '/* 届いた画像を今の画面へ');
  const run = async (src) => {
    const cache = new Map();
    let shown = 0;
    const requestStatsArt = new Function('DS', 'statsArtTracker', 'statsArtCache', 'postJson', 'state', 'showStatsArt', 'STATS_ART_CACHE_MAX',
      'let statsArtAbort = null, statsArtPending = "k";' + body + '; return requestStatsArt;')(
      DS, DS.createStatsArtTracker(), cache, async () => ({ res: { ok: true, status: 200 }, data: { src } }), { templateId: 'T' },
      () => { shown++; }, 8);
    const warn = console.warn;
    console.warn = () => {};
    try { await withGlobals({ Image: DecodeImage, AbortController }, () => requestStatsArt('k', 'T', {})); } finally { console.warn = warn; }
    return { cache, shown };
  };
  const broken = await run(png('AAAA'));
  assert.equal(broken.cache.size, 0);
  assert.equal(broken.shown, 0);
  const good = await run(NEW_ART);
  assert.deepEqual([...good.cache], [['k', NEW_ART]]);
  assert.equal(good.shown, 1);
});

test('canvas renderer with requireImages throws instead of dropping an undecodable image', async () => {
  await withGlobals({ Image: DecodeImage, document: fakeDocument }, async () => {
    const { createCanvasRenderer, IMAGE_DECODE_MESSAGE } = await importStatic('canvas_renderer.js');
    for (const src of [png('AAAA'), 'bad', 'partial']) {
      const scene = { width: 960, height: 540, slides: [{ elements: [image({ src: NEW_ART }), image({ src })] }] };
      await assert.rejects(createCanvasRenderer(scene, {}, { requireImages: true }), (err) => err.userMessage === IMAGE_DECODE_MESSAGE, src);
      await createCanvasRenderer(scene, {});   // 動画(既定)は従来どおり止めない
    }
    const ok = { width: 960, height: 540, slides: [{ elements: [image({ src: NEW_ART })] }] };
    assert.equal(typeof await createCanvasRenderer(ok, {}, { requireImages: true }), 'function');
  });
});

test('PDF / PNG export aborts with a clear message when the 3D art does not decode', async () => {
  const renderer = 'data:text/javascript;base64,' + Buffer.from(readStatic('canvas_renderer.js')).toString('base64');
  const source = readStatic('slide_export.js');
  assert.ok(source.includes('{ requireImages: true }'));
  const patched = source.replace('"./canvas_renderer.js"', JSON.stringify(renderer));
  assert.notEqual(patched, source);
  const { renderSlideImages } = await import('data:text/javascript;base64,' + Buffer.from(patched).toString('base64'));
  const { IMAGE_DECODE_MESSAGE } = await import(renderer);
  await withGlobals({ Image: DecodeImage, document: fakeDocument }, async () => {
    const scene = statsScene([image({ src: png('AAAA') })]);
    await assert.rejects(renderSlideImages(scene, {}), (err) => err.userMessage === IMAGE_DECODE_MESSAGE);
  });
});
