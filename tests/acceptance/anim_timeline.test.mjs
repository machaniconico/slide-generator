// §9 M: web/static/anim_timeline.js の純粋関数テスト。実行: node --test tests/acceptance/anim_timeline.test.mjs
// ソースの形式(CommonJS / ESM / classic script + globalThis.AnimTimeline)に依存せず読み込む。
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import vm from 'node:vm';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const src = path.resolve(here, '..', '..', 'web', 'static', 'anim_timeline.js');

const need = ['slideTransition', 'autoSchedule', 'opacityAt'];
const complete = m => m && need.every(k => typeof m[k] === 'function');

// 読み込み順: createRequire で require → import の名前空間 → vm で評価して globalThis.AnimTimeline
async function load() {
  assert.ok(fs.existsSync(src), 'anim_timeline.js が無い: ' + src);
  try {
    const m = createRequire(import.meta.url)(src);
    if (complete(m)) return m;
    if (complete(m && m.default)) return m.default;
    if (m && complete(m.AnimTimeline)) return m.AnimTimeline;
  } catch (e) { /* ESM などで require できない場合は次へ */ }
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'anim-timeline-'));
  const tmp = path.join(dir, 'anim_timeline.mjs');
  fs.copyFileSync(src, tmp);
  try {
    const mod = await import(pathToFileURL(tmp).href);
    if (complete(mod)) return mod;
    if (complete(mod.default)) return mod.default;
  } catch (e) { /* classic script は ESM として読めない場合がある */ }
  const ctx = { module: { exports: {} } };
  ctx.globalThis = ctx; ctx.window = ctx; ctx.self = ctx; ctx.exports = ctx.module.exports;
  vm.runInNewContext(fs.readFileSync(src, 'utf8'), ctx, { filename: src });
  for (const c of [ctx.AnimTimeline, ctx.module.exports, ctx]) if (complete(c)) return c;
  assert.fail('slideTransition / autoSchedule / opacityAt を取得できない: ' + src);
}

// 戻り値の形(オブジェクト / 配列)と項目名の揺れを吸収して { type, ms } にそろえる。
function tr(v) {
  if (Array.isArray(v)) return { type: v[0], ms: v[1] };
  const type = v.type ?? v.kind ?? v.name ?? v.mode;
  const ms = v.ms ?? v.duration ?? v.dur;
  return { type, ms };
}
function sched(v) {
  if (Array.isArray(v)) return { delay: v[0], duration: v[1] };
  return { delay: v.delay ?? v.start ?? v.at, duration: v.duration ?? v.ms ?? v.dur };
}

test('test_transition_table', async () => {
  const m = await load();
  const t = (p, d, r) => tr(m.slideTransition(p, d, r));
  assert.deepEqual(t('none', false, false), { type: 'none', ms: 0 });
  assert.deepEqual(t('none', true, false), { type: 'none', ms: 0 });
  for (const p of ['subtle', 'standard']) {
    assert.deepEqual(t(p, false, false), { type: 'fade', ms: 400 }, p);
    assert.deepEqual(t(p, true, false), { type: 'fade', ms: 400 }, p + ' divider');
  }
  assert.deepEqual(t('presenter', true, false), { type: 'push-up', ms: 500 });
  assert.deepEqual(t('presenter', false, false), { type: 'fade', ms: 400 });
  for (const p of ['subtle', 'standard', 'presenter']) {
    for (const d of [true, false]) {
      assert.deepEqual(t(p, d, true), { type: 'fade', ms: 200 }, `reduced ${p} ${d}`);
    }
  }
  assert.deepEqual(t('none', false, true), { type: 'none', ms: 0 });
});

test('test_auto_schedule', async () => {
  const m = await load();
  const norm = r => Array.from(r, sched);
  assert.deepEqual(norm(m.autoSchedule([0, 1, 2], false)),
    [{ delay: 0, duration: 500 }, { delay: 500, duration: 500 }, { delay: 1000, duration: 500 }]);
  assert.deepEqual(norm(m.autoSchedule([0, 1, 2], true)),
    [{ delay: 0, duration: 200 }, { delay: 200, duration: 200 }, { delay: 400, duration: 200 }]);
});

test('test_opacity', async () => {
  const m = await load();
  const d = 1000;
  assert.equal(m.opacityAt(d, d, 500), 0);
  assert.equal(m.opacityAt(d + 250, d, 500), 0.5);
  assert.equal(m.opacityAt(d + 500, d, 500), 1);
});
