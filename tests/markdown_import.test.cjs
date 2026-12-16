// Markdown 取込の単体テスト: node --test tests/markdown_import.test.cjs
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const ROOT = path.join(__dirname, '..');
// package.json は commonjs なので、ブラウザ用の ESM は data: URL で読み込む(依存の無いモジュール)
const source = fs.readFileSync(path.join(ROOT, 'web', 'static', 'markdown_import.js'), 'utf8');
const loaded = import('data:text/javascript,' + encodeURIComponent(source));
const parse = async (markdown, base) => (await loaded).parseMarkdownToContent(markdown, base);

const len = (s) => Array.from(s).length;
const overview = (c) => c.sections[0].slides[0];
const cardSlide = (c) => c.sections[1].slides[0];
const stats = (c) => c.sections[1].slides[1].stats;
const steps = (c) => c.sections[2].slides[0].timeline;

/* 上限と形の検査(サーバーの validate_payload と同じ規則) */
function assertShape(c) {
  const limit = (value, n, label) => {
    assert.equal(typeof value, 'string', label);
    assert.ok(len(value) <= n, label + ' is too long: ' + value);
  };
  limit(c.title_top, 6, 'title_top');
  limit(c.title_mid, 8, 'title_mid');
  limit(c.title_bottom, 8, 'title_bottom');
  limit(c.subtitle, 30, 'subtitle');
  limit(c.closing_quote, 30, 'closing_quote');
  assert.equal(c.sections.length, 3);
  c.sections.forEach((s) => { limit(s.number, 10, 'number'); limit(s.name, 10, 'name'); });
  assert.deepEqual(c.sections.map((s) => s.slides.map((x) => x.type)), [['overview'], ['cards', 'stats'], ['timeline']]);
  for (const [key, n] of [['title_top', 4], ['title_bottom', 8], ['subtitle', 15], ['detail', 50], ['body', 40]]) limit(overview(c)[key], n, key);
  for (const s of [cardSlide(c), c.sections[2].slides[0]]) { limit(s.title, 15, 'title'); limit(s.body, 40, 'body'); }
  assert.deepEqual(cardSlide(c).cards.map((x) => x.length), [2, 2, 2, 2]);
  assert.deepEqual(stats(c).map((x) => x.length), [2, 2, 2]);
  assert.deepEqual(steps(c).map((x) => x.length), [3, 3, 3]);
  for (const cell of [...cardSlide(c).cards, ...stats(c), ...steps(c)].flat()) assert.equal(typeof cell, 'string');
}

/* 実際のサーバー検証にまとめて通す */
function serverValidate(contents) {
  const python = fs.existsSync(path.join(ROOT, '.venv', 'bin', 'python')) ? path.join(ROOT, '.venv', 'bin', 'python') : 'python3';
  const script = 'import json,sys,web_app\nfor c in json.load(sys.stdin): web_app.validate_payload(c)\nprint("ok")';
  const run = spawnSync(python, ['-c', script], { cwd: ROOT, input: JSON.stringify(contents), encoding: 'utf8' });
  assert.equal(run.status, 0, run.stderr);
}

test('記入例は全欄を読み取り、警告が出ない', async () => {
  const { SAMPLE_MARKDOWN } = await loaded;
  const r = await parse(SAMPLE_MARKDOWN);
  const c = r.content;
  assertShape(c);
  assert.deepEqual(r.warnings, []);
  assert.deepEqual([c.title_top, c.title_mid, c.title_bottom], ['地域', '連携', '推進計画']);
  assert.equal(c.subtitle, '小さな拠点から、暮らしを支える');
  assert.deepEqual(c.sections.map((s) => s.name), ['背景と目的', '提案の全体像', '実行プラン']);
  assert.deepEqual(overview(c), { type: 'overview', title_top: '共有', title_bottom: '現状と課題', subtitle: '背景の整理',
    detail: '人口構成の変化を整理し、提案の方向性を共有します。', body: '現場の声をもとに、目指す姿を描きます。' });
  assert.equal(cardSlide(c).title, '4つの柱');
  assert.equal(cardSlide(c).body, '四つの取り組みで暮らしを支えます。');
  assert.deepEqual(cardSlide(c).cards[2], ['担い手育成', '研修で人を増やす']);
  assert.deepEqual(stats(c), [['120%', '相談件数の伸び'], ['3倍', '参加者の増加'], ['85%', '利用者の満足度']]);
  assert.equal(c.sections[2].slides[0].title, '実行の流れ');
  assert.equal(c.sections[2].slides[0].body, '小さく始めて、確かめながら進めます。');
  assert.deepEqual(steps(c), [['4月', '準備', '体制を整える'], ['7月', '試行', '2地区で実施'], ['10月', '展開', '全地区へ広げる']]);
  assert.equal(c.closing_quote, '小さく始めて、続けて育てる');
  assert.ok(r.appliedCount >= 35, String(r.appliedCount));
  assert.equal(r.summary.length, 8);
  serverValidate([c]);
});

test('一部だけの入力は現在の内容を残す', async () => {
  const { SAMPLE_MARKDOWN } = await loaded;
  const base = (await parse(SAMPLE_MARKDOWN)).content;
  base.style = 'ボールド';
  base.design = { variant: 'alt1', density: 'compact' };
  const before = structuredClone(base);
  const r = await parse('## 新しい背景\n\n## 新しい提案\n- 速さ: すぐ始められる\n', base);
  assertShape(r.content);
  assert.deepEqual(base, before, 'baseContent は変更しない');
  assert.equal(r.content.title_mid, '連携');
  assert.equal(r.content.style, 'ボールド');
  assert.deepEqual(r.content.design, before.design);
  assert.deepEqual(r.content.sections.map((s) => s.name), ['新しい背景', '新しい提案', '実行プラン']);
  assert.deepEqual(cardSlide(r.content).cards[0], ['速さ', 'すぐ始められる']);
  assert.deepEqual(cardSlide(r.content).cards.slice(1), cardSlide(before).cards.slice(1));
  assert.deepEqual(stats(r.content), stats(before));
  assert.deepEqual(steps(r.content), steps(before));
  assert.equal(r.appliedCount, 4);
  assert.ok(r.warnings.some((w) => w.includes('カードは1件分')), r.warnings.join('\n'));
  assert.ok(r.warnings.some((w) => w.includes('セクション（##）が2つ')));
  serverValidate([r.content]);
});

test('カードは全角コロン・縦棒・太字・字下げの説明を読み取る', async () => {
  const r = await parse(['## a', '## b', '- **速さ**：すぐ始める', '- 安さ | 追加費用なし', '1. 安心', '   - 専任が支援', '* [拡張](https://example.com): 後から足せる', '- 五つ目: 入らない'].join('\n'));
  assert.deepEqual(cardSlide(r.content).cards, [['速さ', 'すぐ始める'], ['安さ', '追加費用なし'], ['安心', '専任が支援'], ['拡張', '後から足せる']]);
  assert.equal(r.detected.cards, 4);
  assert.ok(r.warnings.some((w) => w.includes('カードは4件まで')));
});

test('KPI は数値の行と「### 成果」の下の行を数値にする', async () => {
  const auto = await parse('## a\n## b\n- 120%｜売上\n- 3倍: 処理速度\n- ¥1,200万 | 削減額\n- 24時間対応: 窓口あり');
  assert.deepEqual(stats(auto.content), [['120%', '売上'], ['3倍', '処理速度'], ['¥1,200万', '削減額']]);
  assert.deepEqual(cardSlide(auto.content).cards[0], ['24時間対応', '窓口あり']);
  const marked = await parse('## a\n## b\n### 成果\n- 利用者満足度: 92%\n- 40% 工数削減\n- 導入社数｜約30社\n- 4件目 | 余り');
  assert.deepEqual(stats(marked.content), [['92%', '利用者満足度'], ['40%', '工数削減'], ['約30社', '導入社数']]);
  assert.ok(marked.warnings.some((w) => w.includes('数値は3件まで')));
  const cardsOnly = await parse('## a\n## b\n### カード\n- 3倍: 処理が速い');
  assert.deepEqual(cardSlide(cardsOnly.content).cards[0], ['3倍', '処理が速い']);
  assert.equal(cardsOnly.detected.stats, 0);
  const bold = await parse('## a\n## b\n**KPI**:\n- 40% 削減\n**カード**\n- 早い: すぐ終わる');
  assert.deepEqual(stats(bold.content)[0], ['40%', '削減']);
  assert.deepEqual(cardSlide(bold.content).cards[0], ['早い', 'すぐ終わる']);
});

test('流れは縦棒とコロンの両方の形式を読み取る', async () => {
  const base = (await parse('')).content;
  const r = await parse('## a\n## b\n## c\n- 2026 Q1 | 設計 | 要件をまとめる\n- 4月: 試作 - 現場で試す\n- 公開する\n- 4件目: 余り');
  assert.deepEqual(steps(r.content), [['2026 Q1', '設計', '要件をまとめる'], ['4月', '試作', '現場で試す'], ['03', '公開する', steps(base)[2][2]]]);    // 書かれていない説明は現在の内容のまま
  assert.notEqual(steps(base)[2][2], '');
  assert.ok(r.warnings.some((w) => w.includes('手順は3件まで')));
  const clock = await parse('## a\n## b\n## c\n- 9:00: 受付 - 1階ロビー');
  assert.deepEqual(steps(clock.content)[0], ['9:00', '受付', '1階ロビー']);
});

test('締めは「## クロージング」か最後の引用。表紙の引用は締めにしない', async () => {
  assert.equal((await parse('# 題名\n## a\n## クロージング\nいっしょに始めよう')).content.closing_quote, 'いっしょに始めよう');
  const trailing = await parse('# 題名\n## a\n## b\n## c\n- 1月: 開始\n\n> 次の一歩を、\n> 今日から');
  assert.equal(trailing.content.closing_quote, '次の一歩を、今日から');
  assert.equal(trailing.content.sections[2].slides[0].body, '小さく始めて、確かめながら進めます。');
  const coverOnly = await parse('# 題名\n> 副題です');
  assert.equal(coverOnly.content.subtitle, '副題です');
  assert.equal(coverOnly.detected.closing, false);
});

test('表紙タイトルは区切り指定と自動の行分けに対応し、上限を超えない', async () => {
  const lines = async (md) => { const c = (await parse(md)).content; return [c.title_top, c.title_mid, c.title_bottom]; };
  assert.deepEqual(await lines('# 春の / 新商品 / 発表会'), ['春の', '新商品', '発表会']);
  assert.deepEqual(await lines('# 春の\n# 新商品\n# 発表会'), ['春の', '新商品', '発表会']);
  assert.deepEqual(await lines('# 新商品'), ['', '新商品', '']);
  for (const title of ['新製品の市場投入戦略', '2026年度 営業方針の説明', 'Product Strategy', 'デジタルトランスフォーメーション推進']) {
    const got = await lines('# ' + title);
    assertShape((await parse('# ' + title)).content);
    assert.equal(got.join('').replace(/ /g, ''), title.replace(/ /g, ''), title + ' -> ' + got.join('|'));
  }
  assert.deepEqual(await lines('# 2026年度 営業方針の説明'), ['2026年度', '営業方針の説明', '']);
  assert.deepEqual(await lines('# 新製品の市場投入戦略'), ['新製品の', '市場投入戦略', '']);
  assert.deepEqual(await lines('# 提案書: 新規事業'), ['提案書', '新規事業', '']);
  assert.deepEqual(await lines('# 新サービスのご案内と今後の展開について詳しく説明する資料'), ['新サービスの', 'ご案内と今後の', '展開について']);
  const over = await parse('# ' + 'あ'.repeat(60));
  assertShape(over.content);
  assert.ok(over.warnings.some((w) => w.includes('表紙タイトル')));
});

test('空・見出し無し・壊れた入力でも例外を出さず、検証を通る内容を返す', async () => {
  const inputs = ['', '   \n\n', 'ただの文章です', '#\n##\n-\n>', '```\n```', '|---|---|', '## 目次\n- a', '**' .repeat(5000), null, undefined, 123, {}];
  const bases = [undefined, null, 'x', [], { sections: 'broken', title_top: 5 }, { sections: [null, { slides: [null] }] }];
  const contents = [];
  for (const input of inputs) {
    const r = await parse(input);
    assertShape(r.content);
    contents.push(r.content);
  }
  for (const base of bases) {
    const r = await parse('', base);
    assertShape(r.content);
    assert.equal(r.appliedCount, 0);
    contents.push(r.content);
  }
  assert.equal((await parse('')).appliedCount, 0);
  assert.deepEqual((await parse('')).warnings, []);
  assert.ok((await parse('ただの文章です')).warnings.length > 0);
  serverValidate(contents);
});

test('長すぎる文字列は上限に切り詰め、書記素とサロゲートを壊さない', async () => {
  const long = 'あ'.repeat(3000);
  const family = '👨‍👩‍👧‍👦';
  const md = ['# ' + long, '> ' + long, '## ' + long, '### ' + long, '- 詳細: ' + long, '- 補足: ' + family.repeat(30),
    '## ' + long, long, '- ' + long + ': ' + long, '- 100%: ' + long, '## ' + long, '- ' + long + ' | ' + long + ' | ' + long,
    '## まとめ', '> ' + long, '## 余り', '- 😀\u0000\uD800: 制御文字'].join('\n');
  const overLimitBase = { title_top: long, subtitle: long, closing_quote: long };
  const r = await parse(md, overLimitBase);
  assertShape(r.content);
  assert.equal(overview(r.content).body, family.repeat(5), '家族の絵文字(7 コードポイント)を途中で切らない');
  assert.ok(r.warnings.length > 5);
  assert.ok(!/[\u0000]|\p{Cs}/u.test(JSON.stringify(r.content)));
  serverValidate([r.content]);
});

test('4 つ目以降のセクションの中身は締めの言葉にも他の欄にも入らない', async () => {
  const base = (await parse('')).content;
  base.closing_quote = '元の締め';
  const without = await parse('## a\n## b\n## c', base);
  for (const md of ['## a\n## b\n## c\n## d\n> 秘密', '## a\n## b\n## c\n## d\n## e\n- x\n> 秘密', '## a\n## b\n## c\n> 途中\n## d\n> 秘密']) {
    const r = await parse(md, base);
    assert.equal(r.content.closing_quote, '元の締め', md);
    assert.equal(r.detected.closing, false, md);
    assert.ok(!JSON.stringify(r.content).includes('秘密'), md);
    assert.ok(r.warnings.some((w) => w.includes('3つまで')), md);
  }
  assert.deepEqual((await parse('## a\n## b\n## c\n## d\n> 秘密', base)).content, without.content);
  // 「## まとめ」は 4 つ目以降のセクションがあっても締めになる
  assert.equal((await parse('## a\n## b\n## c\n## d\n> 秘密\n## まとめ\n> 締めます', base)).content.closing_quote, '締めます');
});

test('読み取らなかった欄は現在の内容を切り詰めずに残す', async () => {
  const base = (await parse('')).content;
  cardSlide(base).cards[0][1] = 'あ'.repeat(501);
  base.sections[0].name = 'な'.repeat(11);
  base.subtitle = '副'.repeat(31);
  const r = await parse('# 題', base);
  assert.equal(len(cardSlide(r.content).cards[0][1]), 501);
  assert.deepEqual(r.content.sections, base.sections);
  assert.equal(r.content.subtitle, base.subtitle);
  assert.equal(r.content.closing_quote, base.closing_quote);
  assert.equal(r.content.title_mid, '題');
  assert.ok(!r.warnings.some((w) => w.includes('切り詰め')), r.warnings.join('\n'));
});

test('大量の行でも時間内に終わる', async () => {
  const started = Date.now();
  await parse('# t\n## a\n' + '- 項目: 説明 **x\n'.repeat(5000) + '[' .repeat(20000));
  assert.ok(Date.now() - started < 3000, 'took ' + (Date.now() - started) + 'ms');
});

test('説明・ラベル・手順の見出しを書かない行は、現在の内容のそれらの欄を残す', async () => {
  const base = JSON.parse(fs.readFileSync(path.join(ROOT, 'content.json'), 'utf8'));
  const before = structuredClone(base);
  const r = await parse('## a\n## b\n- 新見出し\n### KPI\n- 50%', base);
  const c = r.content;
  assertShape(c);
  assert.deepEqual(base, before, 'baseContent は変更しない');
  const beforeCards = before.sections[1].slides[0].cards;
  const beforeStats = before.sections[1].slides[1].stats;
  assert.deepEqual(cardSlide(c).cards[0], ['新見出し', beforeCards[0][1]]);
  assert.notEqual(cardSlide(c).cards[0][1], '');
  assert.deepEqual(stats(c)[0], ['50%', beforeStats[0][1]]);
  assert.notEqual(stats(c)[0][1], '');
  assert.deepEqual(cardSlide(c).cards.slice(1), beforeCards.slice(1));
  assert.deepEqual(stats(c).slice(1), beforeStats.slice(1));

  // 手順: 見出しも説明も無い行・説明だけ無い行は、書かれていない欄を残す
  const beforeSteps = before.sections[2].slides[0].timeline;
  const t = (await parse('## a\n## b\n## c\n- 2030:\n- 2031: 新しい手順', base)).content;
  assert.deepEqual(steps(t)[0], ['2030', beforeSteps[0][1], beforeSteps[0][2]]);
  assert.deepEqual(steps(t)[1], ['2031', '新しい手順', beforeSteps[1][2]]);
  assert.deepEqual(steps(t)[2], beforeSteps[2]);
  serverValidate([c, t]);
});

test('KPI の下で空白を挟んだ単位は値に残し、現在のラベルを消さない', async () => {
  const base = JSON.parse(fs.readFileSync(path.join(ROOT, 'content.json'), 'utf8'));
  const beforeStats = structuredClone(base.sections[1].slides[1].stats);
  const r = await parse('## a\n## b\n### KPI\n- 50 %', base);
  assert.deepEqual(stats(r.content)[0], ['50 %', beforeStats[0][1]]);
  assert.notEqual(stats(r.content)[0][1], '');

  const units = await parse('## a\n## b\n### KPI\n- 50 %\n- 1 億円\n- 3 倍');
  assert.deepEqual(stats(units.content).slice(0, 3).map((s) => s[0]), ['50 %', '1 億円', '3 倍']);

  const labeled = await parse('## a\n## b\n### KPI\n- 50 % 達成率\n- 1 億円 売上高\n- 継続率 98 %');
  assert.deepEqual(stats(labeled.content).slice(0, 3), [['50 %', '達成率'], ['1 億円', '売上高'], ['98 %', '継続率']]);
});

test('KPI の半角コロン直後の数値・空白を挟んだ「以上」・末尾の数値を値にする', async () => {
  const colon = await parse('## a\n## b\n### KPI\n- 達成率:50 %');
  assert.deepEqual(stats(colon.content)[0], ['50 %', '達成率']);
  const suffix = await parse('## a\n## b\n### KPI\n- 50 % 以上');
  // ラベルが空の時は現在のラベルを残す(既存の挙動)。「以上」がラベルへ移らないことを確かめる
  assert.equal(stats(suffix.content)[0][0], '50 % 以上');
  assert.notEqual(stats(suffix.content)[0][1], '以上');
  const tail = await parse('## a\n## b\n### KPI\n- 顧客 継続率 98 %');
  assert.deepEqual(stats(tail.content)[0], ['98 %', '顧客 継続率']);
  serverValidate([colon.content, suffix.content, tail.content]);
});

test('KPI の「Q1:50 %」は時刻として扱わずコロンで区切る', async () => {
  const r = await parse('## a\n## b\n### KPI\n- Q1:50 %');
  assert.deepEqual(stats(r.content)[0], ['50 %', 'Q1']);
  // 単独の時刻「10:30」は区切らない
  const clock = await parse('## a\n## b\n### KPI\n- 10:30 開始');
  assert.deepEqual(stats(clock.content)[0], ['10:30', '開始']);
  serverValidate([r.content, clock.content]);
});

test('KPI の先頭が年などの裸の整数なら、単位付きの末尾の数値を値にする', async () => {
  const r = await parse('## a\n## b\n### KPI\n- 2025 年度 達成率 98 %');
  assert.deepEqual(stats(r.content)[0], ['98 %', '2025 年度 達成率']);
  // 先頭に単位がある時は従来どおり先頭を値にする
  const head = await parse('## a\n## b\n### KPI\n- 50 % 達成率');
  assert.deepEqual(stats(head.content)[0], ['50 %', '達成率']);
  serverValidate([r.content, head.content]);
});

test('「KPI」で始まる数値の行は見出しとして捨てない', async () => {
  const r = await parse('## a\n## b\n### KPI\nKPI達成率 50 %');
  assert.equal(r.detected.stats, 1);
  assert.deepEqual(stats(r.content)[0], ['50 %', 'KPI達成率']);
  // 「成果: 50%」も見出しではなく数値の行
  const data = await parse('## a\n## b\n### KPI\n成果: 50%');
  assert.deepEqual(stats(data.content)[0], ['50%', '成果']);
  // 見出しの形(主要KPI・KPI（2025）・太字の KPI:)は引き続き切り替えになる
  const forms = await parse('## a\n## b\n### 主要KPI\n- 40% 削減\n### カード\n- 早い: すぐ\n**KPI（2025）**\n- 3倍 速度');
  assert.deepEqual(stats(forms.content).slice(0, 2), [['40%', '削減'], ['3倍', '速度']]);
  serverValidate([r.content, data.content, forms.content]);
});

test('URL の「://」とポートのコロンでは区切らない', async () => {
  const r = await parse('## a\n## b\n### カード\n- 公式: https://example.com:8443/a\n- http://ex.jp:8080/b | 社内');
  assert.deepEqual(cardSlide(r.content).cards.slice(0, 2), [['公式', 'https://example.com:8443/a'], ['http://ex.jp:8080/b', '社内']]);
});
