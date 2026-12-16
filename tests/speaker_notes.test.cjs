// 発表者ノートと発表の経過時間の単体テスト: node --test tests/speaker_notes.test.cjs
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..');
const readStatic = (name) => fs.readFileSync(path.join(ROOT, 'web', 'static', name), 'utf8');
const importStatic = (name) => import('data:text/javascript;base64,' + Buffer.from(readStatic(name)).toString('base64'));
globalThis.AnimTimeline = require('../web/static/anim_timeline.js');   // present.js は読み込み時に参照する
const presentModule = importStatic('present.js');
const notesModule = importStatic('speaker_notes.js');

test('formatElapsed: MM:SS, then H:MM:SS from 60 minutes, clamps bad input', async () => {
  const { formatElapsed } = await presentModule;
  const cases = [[0, '00:00'], [999, '00:00'], [1000, '00:01'], [65000, '01:05'], [3599000, '59:59'], [3599999, '59:59'],
    [3600000, '1:00:00'], [36061000, '10:01:01'], [-5000, '00:00'], [NaN, '00:00'], [Infinity, '00:00'], [undefined, '00:00']];
  for (const [ms, expected] of cases) assert.equal(formatElapsed(ms), expected, String(ms));
});

test('stopwatch: pause, resume and reset keep elapsed time exact', async () => {
  const { createStopwatch } = await presentModule;
  let t = 1000;
  const watch = createStopwatch(() => t);
  assert.equal(watch.elapsed(), 0);
  assert.equal(watch.isRunning(), false);
  watch.start();
  t += 5000;
  assert.equal(watch.elapsed(), 5000);
  watch.pause();
  t += 60000;
  watch.pause();                                   // 二度押しで増えない
  assert.equal(watch.elapsed(), 5000);
  watch.resume();
  t += 2000;
  watch.resume();                                  // 動作中の resume は起点を動かさない
  assert.equal(watch.elapsed(), 7000);
  watch.reset();                                   // 動作中の reset は数え直して動き続ける
  assert.equal(watch.elapsed(), 0);
  t += 3000;
  assert.equal(watch.elapsed(), 3000);
  watch.pause();
  watch.reset();                                   // 停止中の reset は停止のまま
  t += 9000;
  assert.equal(watch.elapsed(), 0);
  assert.equal(watch.isRunning(), false);
  watch.resume();
  t -= 500;                                        // 時計が戻っても負にならない
  assert.equal(watch.elapsed(), 0);
  watch.start();
  assert.equal(watch.elapsed(), 0);
});

test('notes: lookup by slide index tolerates missing, short and malformed values', async () => {
  const { noteAt } = await notesModule;
  for (const notes of [undefined, null, 'abc', 5, {}]) assert.equal(noteAt(notes, 0), '');
  assert.equal(noteAt(['a'], 0), 'a');
  assert.equal(noteAt(['a'], 9), '');
  assert.equal(noteAt([1, null, {}], 0), '');
  assert.equal(noteAt(['a'], -1), '');
});

test('notes: normalization keeps 10 strings or removes the key', async () => {
  const { normalizeNotes, assignNotes, setNote, isValidNotes } = await notesModule;
  for (const empty of [undefined, null, [], [''], ['  \n\t '], Array(10).fill('')]) assert.equal(normalizeNotes(empty), null);
  assert.deepEqual(normalizeNotes(['a']), ['a', ...Array(9).fill('')]);
  assert.equal(normalizeNotes(Array(12).fill('x')).length, 10);

  const content = { title_top: 't' };
  assert.deepEqual(assignNotes(content, null), { title_top: 't' });
  setNote(content, 3, '4枚目\nのメモ');
  assert.equal(content.notes.length, 10);
  assert.equal(content.notes[3], '4枚目\nのメモ');
  setNote(content, 0, 'x');
  setNote(content, 3, '');
  assert.deepEqual(content.notes, ['x', ...Array(9).fill('')]);
  for (const bad of [-1, 10, 1.5, '1']) setNote(content, bad, 'ignored');
  assert.deepEqual(content.notes, ['x', ...Array(9).fill('')]);
  setNote(content, 0, '');
  assert.equal('notes' in content, false);

  for (const ok of [undefined, null, [], ['a'], Array(10).fill('')]) assert.equal(isValidNotes(ok), true);
  for (const bad of ['a', 1, {}, [1], [null], Array(11).fill('')]) assert.equal(isValidNotes(bad), false);
});

test('notes: the 2000 cap counts code points, not UTF-16 units', async () => {
  const { limitNoteInput, setNote, NOTE_MAX_CHARS } = await notesModule;
  const count = (s) => Array.from(s).length;
  for (const n of [1001, 2000]) {
    const text = '🎉'.repeat(n);
    assert.equal(limitNoteInput('', text).value, text, n + ' emoji must be preserved');
    assert.equal(setNote({}, 0, text).notes[0], text);
  }
  const full = '🎉'.repeat(NOTE_MAX_CHARS);
  for (const next of ['🎉'.repeat(NOTE_MAX_CHARS + 1), '🎉'.repeat(5000)]) {
    const { value, caret } = limitNoteInput('', next);
    assert.equal(value, full, 'no split surrogate pair');
    assert.equal(caret, full.length);
  }
  // 途中への挿入は入力した分だけを落とし、末尾は残す
  const body = 'a'.repeat(NOTE_MAX_CHARS - 1) + 'Z';
  assert.deepEqual(limitNoteInput(body, 'aXY' + body.slice(1), 3), { value: body, caret: 1 });
  // 読み込みで超過しているノートは、削る・同じ長さの置換では切らない。増やせない
  const long = 'b'.repeat(2500);
  assert.equal(limitNoteInput(long, long.slice(1)).value, long.slice(1));
  assert.equal(limitNoteInput(long, 'c' + long.slice(1), 1).value, 'c' + long.slice(1));
  assert.deepEqual(limitNoteInput(long, 'c' + long, 1), { value: long, caret: 0 });
  // 上限は入力ハンドラ側だけ(maxlength は UTF-16 単位で切るので付けない)
  const html = fs.readFileSync(path.join(ROOT, 'web', 'index.html'), 'utf8');
  assert.doesNotMatch(html.match(/<textarea id="speaker-note-input"[^>]*>/)[0], /maxlength/);
});

test('markdown import keeps the speaker notes of the current content', async () => {
  const { parseMarkdownToContent, SAMPLE_MARKDOWN } = await importStatic('markdown_import.js');
  const notes = ['残すメモ', ...Array(9).fill('')];
  const base = { notes };
  const { content } = parseMarkdownToContent(SAMPLE_MARKDOWN, base);
  assert.deepEqual(content.notes, notes);
  assert.notEqual(content.notes, notes, 'copy, not the same array');
  assert.equal('notes' in parseMarkdownToContent(SAMPLE_MARKDOWN, {}).content, false);
});

/* 発表の DOM は持たないので、使う口だけの代役で開閉・キー・interval を確かめる */
function fakeElement() {
  const listeners = new Map(), classes = new Set(), attrs = new Map();
  return {
    listeners, attrs, classes, dataset: {}, textContent: '', scrollTop: 0, scrollHeight: 0, clientHeight: 0, focused: 0,
    classList: { add: (c) => classes.add(c), remove: (c) => classes.delete(c), contains: (c) => classes.has(c) },
    addEventListener(type, fn) { if (!listeners.has(type)) listeners.set(type, new Set()); listeners.get(type).add(fn); },
    removeEventListener(type, fn) { if (listeners.has(type)) listeners.get(type).delete(fn); },
    emit(type, ev) { for (const fn of [...(listeners.get(type) || [])]) fn(ev); },
    setAttribute(k, v) { attrs.set(k, v); }, removeAttribute(k) { attrs.delete(k); }, focus() { this.focused++; },
    appendChild() {}, remove() {}, closest: () => null, style: { setProperty() {} }, querySelectorAll: () => [],
  };
}

function fakePresenterDom() {
  const stage = fakeElement(), parts = new Map(), app = { inert: false };
  stage.querySelector = (sel) => { if (!parts.has(sel)) parts.set(sel, fakeElement()); return parts.get(sel); };
  const part = (id) => stage.querySelector('#present-' + id);
  const doc = Object.assign(fakeElement(), { body: fakeElement(), querySelector: () => app, createElement: fakeElement,
    createElementNS: fakeElement, fullscreenElement: null, activeElement: null });
  const intervals = new Set();
  let nextId = 0;
  const saved = { window: globalThis.window, document: globalThis.document, setInterval: globalThis.setInterval, clearInterval: globalThis.clearInterval };
  Object.assign(globalThis, { window: {}, document: doc,
    setInterval: () => { intervals.add(++nextId); return nextId; }, clearInterval: (id) => { intervals.delete(id); } });
  return { stage, part, doc, app, intervals, restore: () => Object.assign(globalThis, saved) };
}

test('presenter: timer controls, N key, note updates, click guard and interval cleanup', async () => {
  const { stage, part, doc, intervals, restore } = fakePresenterDom();
  try {
    const { createPresenter } = await presentModule;
    const notes = ['1枚目のメモ', ''];
    const presenter = createPresenter({ stage, drawSlide() {}, getNote: (i) => notes[i] });
    const scene = { width: 960, height: 540, slides: [{ elements: [] }, { elements: [] }] };
    const panel = part('notes-panel'), body = part('notes-body'), toggle = part('notes-toggle'), timerToggle = part('timer-toggle');
    const key = (value, extra) => doc.emit('keydown', { key: value, target: stage, preventDefault() {}, stopPropagation() {}, ...extra });
    const click = (el, detail) => el.emit('click', { detail, stopPropagation() {} });

    presenter.open(scene, 'none', 0, null);
    assert.equal(intervals.size, 1);
    assert.equal(part('timer').textContent, '00:00');
    assert.equal(panel.classes.has('hidden'), true);
    assert.equal(body.textContent, '1枚目のメモ');

    key('n');
    assert.equal(panel.classes.has('hidden'), false);
    assert.equal(panel.dataset.enter, 'instant');
    assert.equal(toggle.attrs.get('aria-pressed'), 'true');
    assert.equal(toggle.attrs.get('aria-expanded'), 'true');
    for (const extra of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }, { repeat: true }, { isComposing: true },
      { target: { closest: (s) => s.includes('textarea') } }]) key('n', extra);
    assert.equal(panel.classes.has('hidden'), false, 'ignored keys must not toggle');
    key('N');
    assert.equal(panel.classes.has('hidden'), true);
    click(toggle, 1);
    assert.equal(panel.dataset.enter, 'pointer');
    assert.equal(stage.focused > 1, true, 'pointer click returns focus to the stage');

    key('ArrowRight');
    assert.equal(body.textContent, 'このスライドのノートはありません。');
    assert.equal(body.classes.has('is-empty'), true);
    key('ArrowLeft');
    assert.equal(body.textContent, '1枚目のメモ');
    assert.equal(body.classes.has('is-empty'), false);

    // 長いノートを選んでいる時、上下キーはスクロールに任せる(PageDown はページ送りのまま)
    body.scrollHeight = 500; body.clientHeight = 100;
    key('ArrowDown', { target: body });
    assert.equal(stage.dataset.slide, '0');
    key('PageDown', { target: body });
    assert.equal(stage.dataset.slide, '1');

    // ノート面と操作列のクリックはページを送らない
    key('Home');
    stage.emit('click', { target: { closest: (s) => (s.includes('.present-notes-panel') && s.includes('.present-bar') ? {} : null) } });
    assert.equal(stage.dataset.slide, '0');

    click(timerToggle, 0);
    assert.equal(intervals.size, 0, 'paused timer has no interval');
    assert.equal(timerToggle.textContent, '再開');
    assert.equal(timerToggle.attrs.get('aria-pressed'), 'true');
    click(part('timer-reset'), 0);
    assert.equal(intervals.size, 0, 'reset while paused stays paused');
    click(timerToggle, 0);
    assert.equal(intervals.size, 1);
    assert.equal(timerToggle.textContent, '一時停止');

    presenter.close();
    assert.equal(intervals.size, 0, 'interval left after close');
    assert.equal(panel.classes.has('hidden'), true);

    presenter.open(scene, 'none', 0, null);      // 開き直すと閉じた状態・動作中から
    assert.equal(panel.classes.has('hidden'), true);
    assert.equal(toggle.attrs.get('aria-pressed'), 'false');
    assert.equal(intervals.size, 1);
    presenter.close();
    assert.equal(intervals.size, 0);
  } finally {
    restore();
  }
});

test('presenter: a failing drawSlide on open() leaves nothing attached', async () => {
  const { stage, part, doc, app, intervals, restore } = fakePresenterDom();
  try {
    const { createPresenter } = await presentModule;
    let fail = true, closed = 0;
    const presenter = createPresenter({ stage, getNote: () => '', onClose: () => { closed++; },
      drawSlide() { if (fail) throw new Error('draw failed'); } });
    const scene = { width: 960, height: 540, slides: [{ elements: [] }] };
    const opener = fakeElement();
    assert.throws(() => presenter.open(scene, 'none', 0, opener), /draw failed/);
    assert.equal(presenter.isOpen(), false);
    assert.equal(intervals.size, 0, 'interval leaked');
    for (const [name, el] of [['document', doc], ['stage', stage]]) {
      for (const [type, fns] of el.listeners) assert.equal(fns.size, 0, name + ' ' + type + ' listener leaked');
    }
    assert.equal(app.inert, false);
    assert.equal(doc.body.classes.has('present-open'), false);
    assert.equal(stage.classes.has('hidden'), true);
    assert.equal(stage.attrs.has('aria-modal'), false);
    assert.equal(closed, 1);
    assert.equal(opener.focused, 1);

    fail = false;                                  // 失敗の後でも開き直せる
    presenter.open(scene, 'none', 0, null);
    assert.equal(presenter.isOpen(), true);
    assert.equal(intervals.size, 1);
    assert.equal(part('timer').textContent, '00:00');
    presenter.close();
    assert.equal(intervals.size, 0);
  } finally {
    restore();
  }
});

test('idle presenter bar ignores taps so the hidden Notes button cannot be pressed, but keyboard focus brings it back', () => {
  const css = readStatic('styles.css');
  const rules = [...css.matchAll(/([^{}]+)\{([^}]*)\}/g)].map((m) => ({ sel: m[1].trim(), body: m[2] }));
  const idleBar = rules.filter((r) => r.sel.split(',').map((s) => s.trim()).includes('.present-stage.is-idle .present-bar'));
  assert.ok(idleBar.some((r) => /pointer-events:\s*none/.test(r.body)), 'idle bar must set pointer-events: none');
  const focus = rules.find((r) => r.sel.split(',').map((s) => s.trim()).includes('.present-stage.is-idle .present-bar:focus-within'));
  assert.ok(focus && /opacity:\s*1/.test(focus.body) && /pointer-events:\s*auto/.test(focus.body));
  // :hover で復帰させると、タッチのタップ(擬似 hover)で見えないボタンが有効になりうる
  assert.doesNotMatch(css, /\.present-stage\.is-idle \.present-bar:hover/);
});
