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
