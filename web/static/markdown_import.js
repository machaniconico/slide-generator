/* Markdown / AI が作った構成案を、10 枚構成の content へ振り分ける。DOM も通信も使わない(node のテストからも読む)。
   返す content はサーバーの検証(web_app.validate_payload)を通る形にする。
   ただし Markdown から読み取らなかった欄は、現在の内容の文字列をそのまま残す(切り詰めない)。
   文字数の上限はサーバーの HARD_LIMITS / _check_hard_lengths と同じで、コードポイントで数える。 */

const MAX_INPUT_CHARS = 50000;
const MAX_LINE_CHARS = 600;

const DEFAULT_CONTENT = {
  title_top: "企画", title_mid: "伝わる", title_bottom: "プレゼン", subtitle: "アイデアを、次のアクションへ",
  sections: [
    { number: "01", name: "背景と目的", slides: [{ type: "overview", title_top: "共有", title_bottom: "現状と課題",
      subtitle: "背景の整理", detail: "目的と現状を整理し、提案の方向性を共有します。", body: "課題を踏まえ、目指す姿を明確にします。" }] },
    { number: "02", name: "提案の全体像", slides: [
      { type: "cards", title: "提案のポイント", body: "四つの観点で価値を届けます。",
        cards: [["分かりやすさ", "要点を絞って伝える"], ["進め方", "手順を明確にする"], ["協力体制", "役割を分担する"], ["継続支援", "振り返りを続ける"]] },
      { type: "stats", stats: [["120%", "目標達成の例"], ["3倍", "効率化の例"], ["85%", "満足度の例"]] }] },
    { number: "03", name: "実行プラン", slides: [{ type: "timeline", title: "実行の流れ", body: "小さく始めて、確かめながら進めます。",
      timeline: [["01", "準備を整える", "体制と資料を準備"], ["02", "提案を実行する", "順に取り組みを進行"], ["03", "振り返り改善", "成果を確認し改善"]] }] },
  ],
  closing_quote: "小さく始めて、続けて育てる",
};

export const SAMPLE_MARKDOWN = `# 地域 / 連携 / 推進計画
> 小さな拠点から、暮らしを支える

## 01 背景と目的
### 共有 / 現状と課題
- 小見出し: 背景の整理
- 詳細: 人口構成の変化を整理し、提案の方向性を共有します。
- 補足: 現場の声をもとに、目指す姿を描きます。

## 02 提案の全体像
四つの取り組みで暮らしを支えます。
### 4つの柱
- 相談窓口: 一か所で受け付ける
- 移動支援: 予約制で送り迎え
- 担い手育成: 研修で人を増やす
- 情報共有: 月1回の連絡会

### KPI
- 120% | 相談件数の伸び
- 3倍 | 参加者の増加
- 85% | 利用者の満足度

## 03 実行プラン
小さく始めて、確かめながら進めます。
### 実行の流れ
- 4月: 準備 - 体制を整える
- 7月: 試行 - 2地区で実施
- 10月: 展開 - 全地区へ広げる

## まとめ
> 小さく始めて、続けて育てる
`;

/* ---------- text helpers ---------- */
const segmenterFor = (granularity) =>
  (typeof Intl.Segmenter === "function" ? new Intl.Segmenter("ja", { granularity }) : null);
const graphemeSegmenter = segmenterFor("grapheme");
const wordSegmenter = segmenterFor("word");

const length = (text) => Array.from(text).length;
const segments = (segmenter, text) =>
  (segmenter ? Array.from(segmenter.segment(text), (part) => part.segment) : Array.from(text));

/* 絵文字などの書記素を途中で切らずに、上限コードポイント数まで残す */
function clip(text, limit) {
  if (length(text) <= limit) return text;
  let out = "", used = 0;
  for (const g of segments(graphemeSegmenter, text)) {
    used += length(g);
    if (used > limit) break;
    out += g;
  }
  return out.trimEnd();
}

/* 行内の Markdown 記法と、PPTX(XML)に書けない文字を取り除く */
function clean(text) {
  return String(text)
    .replace(/[\u0000-\u0008\u000E-\u001F\u007F-\u009F\uFFFE\uFFFF]|\p{Cs}/gu, "")
    .replace(/<br\s*\/?>/gi, " ")
    .replace(/<\/?[a-z][^<>]*>/gi, "")
    .replace(/!\[([^[\]]*)\]\([^()]*\)/g, "$1")
    .replace(/\[([^[\]]*)\]\([^()]*\)/g, "$1")
    .replace(/(\*\*|__|~~)(.+?)\1/g, "$2")
    .replace(/`([^`]*)`/g, "$1")
    .replace(/(^|[^*\w])\*([^*\s][^*]*?)\*(?![*\w])/g, "$1$2")
    .replace(/\s+/g, " ")
    .trim();
}

const joinText = (a, b) => (/[A-Za-z0-9,.!?]$/.test(a) && /^[A-Za-z0-9]/.test(b) ? a + " " + b : a + b);

/* ---------- 行の分類 ---------- */
function tokenize(markdown) {
  const tokens = [];
  let blankBefore = true;
  for (const raw of markdown.replace(/^\uFEFF/, "").split(/\r\n|[\r\n\u2028\u2029]/)) {
    const line = raw.slice(0, MAX_LINE_CHARS).replace(/^(\s*)(＃+)/, (_, space, marks) => space + "#".repeat(marks.length));
    if (!line.trim()) { blankBefore = true; continue; }
    // コードフェンス・区切り線・表の罫線は内容を持たない
    if (/^\s*(```|~~~)/.test(line) || /^\s*([-*_])(\s*\1){2,}\s*$/.test(line) || /^\s*\|?\s*:?-{3,}/.test(line)) {
      blankBefore = true;
      continue;
    }
    let m;
    if ((m = line.match(/^\s{0,3}(#{1,6})(\s*)(.*)$/)) && (m[2] || m[1].length > 1)) {
      tokens.push({ type: "heading", level: m[1].length, text: m[3].replace(/\s+#+\s*$/, "").trim() });
    } else if ((m = line.match(/^\s*[>＞]+\s?(.*)$/))) {
      const last = tokens[tokens.length - 1];
      const text = m[1].trim();
      if (last && last.type === "quote" && !blankBefore) last.text = joinText(last.text, text);
      else tokens.push({ type: "quote", indent: 0, text });
    } else if ((m = line.match(/^(\s*)(?:[-*+•‣◦]\s+|[・●○]\s*|\d{1,2}[.)．）](?!\d)\s*|[①-⑳]\s*)(.*)$/))) {
      tokens.push({ type: "item", indent: m[1].length, text: m[2].trim() });
    } else {
      tokens.push({ type: "text", indent: line.length - line.trimStart().length, text: line.trim() });
    }
    blankBefore = false;
  }
  return tokens;
}

const stripNumbering = (text) => {
  const rest = text.replace(/^(?:(?:section|セクション)\s*\d{1,2}\s*[:：.\-–—]?|0\d(?=\s)|\d{1,2}[.．、)）](?!\d)|[０][０-９](?=\s))\s*/i, "");
  return rest || text;
};

const CLOSING_HEADING = /^(?:まとめ|クロージング|締め|締めくくり|結び|おわりに|終わりに|むすび|closing|conclusion|summary)(?:$|[\s:：\-—–（(]|の)/i;
const AGENDA_HEADING = /^(?:目次|アジェンダ|agenda|contents)$/i;

/* 見出しで区切る。## の順番がそのまま 概要 → ポイントと数字 → 流れ になる */
function outline(tokens, warnings) {
  const doc = { title: [], preamble: [], sections: [], closing: null };
  let bucket = doc.preamble, sawSecond = false, previousWasTitle = false;
  for (const token of tokens) {
    let isTitle = false;
    if (token.type === "heading" && token.level === 1) {
      if (!sawSecond && (!doc.title.length || previousWasTitle) && doc.title.length < 3) {
        doc.title.push(token.text);
        isTitle = true;
        doc.preamble.length = 0;             // 表紙より前の前置きは取り込まない
      } else if (CLOSING_HEADING.test(clean(token.text))) {
        doc.closing = { heading: clean(token.text), tokens: [] };
        bucket = doc.closing.tokens;
      } else {
        warnings.push("2つ目以降の「#」見出し「" + clip(clean(token.text), 16) + "」は取り込みません。区切りには「##」を使ってください。");
      }
    } else if (token.type === "heading" && token.level === 2) {
      sawSecond = true;
      const heading = stripNumbering(clean(token.text));
      if (CLOSING_HEADING.test(heading)) {
        doc.closing = { heading, tokens: [] };
        bucket = doc.closing.tokens;
      } else if (AGENDA_HEADING.test(heading)) {
        warnings.push("目次はセクション名から自動で作るため、「" + heading + "」の内容は取り込みません。");
        bucket = [];
      } else {
        const section = { heading, tokens: [] };
        doc.sections.push(section);
        bucket = section.tokens;
      }
    } else {
      bucket.push(token.type === "heading" ? { type: "sub", text: token.text } : token);
    }
    previousWasTitle = isTitle;
  }
  return doc;
}

/* 「名前: 値」。値の区切りは全角・半角コロン(URL と時刻の : は区切らない) */
const COLON = /：|:(?!\/\/|\d)/;
function labeled(text) {
  const match = COLON.exec(text);
  if (!match || match.index === 0 || match.index > 12) return null;
  const key = text.slice(0, match.index).trim();
  return /[|｜]/.test(key) ? null : { key, value: text.slice(match.index + 1).trim() };
}

/* 「左: 右」「左｜右」を 2 つに分ける */
function splitPair(text) {
  const trimmed = text.replace(/^[|｜]\s*|\s*[|｜]$/g, "");
  // URL の中(「https://」やポートの「:8080」)は区切らないよう、同じ長さで塗りつぶしてから探す。
  // 半角コロンは「10:30」(単独の時刻)の時だけ区切らない。「達成率:50 %」「Q1:50 %」は区切る
  const masked = trimmed.replace(/[a-z][\w+.-]*:\/\/\S*/gi, (url) => "_".repeat(url.length));
  const match = /[|｜：]|(?<!(?:^|[^\p{L}\p{N}])\d+):|:(?!\d)/u.exec(masked);
  if (!match) return null;
  const left = trimmed.slice(0, match.index).trim();
  const right = trimmed.slice(match.index + 1).replace(/\s*[|｜]\s*/g, " ").trim();
  return left ? [left, right] : null;
}

/* ---------- タイトルの行分け ---------- */
/* 単語の切れ目で分け、助詞・送り仮名・句読点は前の語に、接頭語と開き括弧は次の語に付ける */
function titleUnits(text) {
  const units = [];
  let prefix = "";
  for (const word of segments(wordSegmenter, text)) {
    if (/^[新旧全各再未非第ごお（(「『【[]$/.test(word)) { prefix += word; continue; }
    const attaches = units.length && !prefix &&
      (/^[\p{P}\s]+$/u.test(word) || /^(?:[ぁ-ん]{1,2}|による|します|された|される|できる|[ー々].*)$/.test(word) ||
        (/^(?:年度|年|月|日|期|版)$/.test(word) && /[0-9０-９]$/.test(units[units.length - 1])));
    if (attaches) units[units.length - 1] += word;
    else { units.push(prefix + word); prefix = ""; }
  }
  if (prefix) units.push(prefix);
  return units;
}

/* 改行位置の不自然さ。空白・句読点の後が最良、次が助詞の後 */
const breakCost = (line) => (/[\s、。・:：！？!?）)」』】]$/.test(line) ? 0 : /[のをにとでへはがも]$/.test(line) ? 5 : 25);
const trimBreak = (line) => line.trim().replace(/[\s、・:：|｜\-–—]+$/, "");

/* limits の行に、区切りの良い位置で配る。1 行だけの時は一番大事な行(main)に置く */
function splitTitle(text, limits, main) {
  const total = length(text);
  const capacity = limits.reduce((sum, n) => sum + n, 0);
  const empty = () => limits.map(() => "");
  let best = null;
  if (total <= capacity + limits.length) {
    const units = titleUnits(text);
    const wanted = total <= limits[main] * 0.75 ? 1 : total <= capacity * 0.55 ? Math.min(2, limits.length) : limits.length;
    const visit = (from, parts) => {
      if (from === units.length) {
        for (let start = 0; start + parts.length <= limits.length; start++) {
          if (parts.some((part, i) => length(part.trim()) > limits[start + i])) continue;
          const preferred = parts.length === 1 ? main : 0;
          const lines = parts.map((part) => part.trim());
          const score = Math.abs(lines.length - wanted) * 8 + (start === preferred ? 0 : 10) +
            parts.slice(0, -1).reduce((sum, part) => sum + breakCost(part), 0) +
            lines.reduce((sum, line) => sum + (/\s/.test(line) ? 20 : 0) + (length(line) - total / lines.length) ** 2, 0);
          if (!best || score < best.score) best = { score, start, parts: lines.map(trimBreak) };
        }
        return;
      }
      if (parts.length === limits.length) return;
      let part = "";
      for (let to = from; to < units.length; to++) {
        part += units[to];
        const line = part.trim();
        if (length(line) > Math.max(...limits)) break;
        if (line) visit(to + 1, [...parts, part]);
      }
    };
    visit(0, []);
  }
  const lines = empty();
  if (best) {
    best.parts.forEach((part, i) => { lines[best.start + i] = part; });
    return { lines, truncated: false, forced: false };
  }
  /* どのみち入りきらない長さなら、単語の切れ目で打ち切る。収まる長さなら、文字数で詰めて全部残す */
  const units = total > capacity ? titleUnits(text) : [text];
  limits.forEach((limit, i) => {
    let line = "";
    while (units.length && length((line + units[0]).trim()) <= limit) line += units.shift();
    if (units.length && (!line || total <= capacity)) {   // 1 語が 1 行より長い
      const head = clip(line + units[0], limit);
      units[0] = units[0].slice(head.length - line.length);
      line = head;
    }
    lines[i] = line.trim();
  });
  return { lines, truncated: units.join("").trim().length > 0, forced: true };
}

/* H1 の文字列(複数行・「A / B / C」)を行に分ける */
function titleLines(rawLines, limits, main, label, warnings) {
  const parts = rawLines
    .flatMap((line) => line.split(/<br\s*\/?>|\s+[/／]\s+|／|\\n/i))
    .map(clean)
    .filter(Boolean);
  if (!parts.length) return null;
  if (parts.length > 1 && parts.length <= limits.length && parts.every((part, i) => length(part) <= limits[i])) {
    return limits.map((_, i) => parts[i] || "");
  }
  const result = splitTitle(parts.reduce(joinText), limits, main);
  if (result.truncated) warnings.push(label + "が長いため、" + limits.join("・") + "文字の行に収まる分だけ取り込みました。");
  else if (result.forced) warnings.push(label + "は単語の途中で改行されています。「A / B」のように区切ると指定できます。");
  return result.lines;
}

/* ---------- セクションごとの読み取り ---------- */
const OVERVIEW_KEYS = [
  [/^(?:小見出し|サブタイトル|副題)$/, "subtitle"], [/^(?:詳細|概要)$/, "detail"], [/^(?:補足|本文)$/, "body"],
  [/^(?:(?:見出し|タイトル)?上段)$/, "title_top"], [/^(?:(?:見出し|タイトル)?下段)$/, "title_bottom"],
  [/^(?:見出し|タイトル)$/, "heading"],
];

function readOverview(tokens, warnings) {
  const found = {}, loose = [];
  let waiting = null;
  const setHeading = (value) => {
    if (!value || /^(?:概要|overview|本文|詳細)$/i.test(clean(value))) return;
    const lines = titleLines([value], [4, 8], 1, "概要の見出し", warnings);
    if (!lines) return;
    if (lines[0]) found.title_top = lines[0];
    found.title_bottom = lines[1];
  };
  for (const token of tokens) {
    if (token.type === "sub") { setHeading(token.text); continue; }
    const text = clean(token.text);
    const pair = labeled(text);
    const key = pair && OVERVIEW_KEYS.find(([pattern]) => pattern.test(pair.key));
    if (key) {
      if (!pair.value) waiting = key[1];
      else if (key[1] === "heading") setHeading(pair.value);
      else found[key[1]] = pair.value;
    } else if (waiting) {
      if (waiting === "heading") setHeading(text);
      else found[waiting] = text;
      waiting = null;
    } else if (token.type === "quote" && !found.subtitle) found.subtitle = text;
    else if (text) loose.push(text);
  }
  if (!found.subtitle && loose.length && length(loose[0]) <= 15 && !/[。.!?！？]$/.test(loose[0])) found.subtitle = loose.shift();
  if (!found.detail && loose.length) found.detail = loose.shift();
  if (!found.body && loose.length) found.body = loose.shift();
  if (loose.length) warnings.push("概要に入りきらない " + loose.length + " 行は取り込みません。");
  return found;
}

const STATS_HEADING = /^(?:主な|主要な?)?(?:KPI|ＫＰＩ|数値|数字|成果|実績|指標|成果指標|数値目標|目標値)(?:\s*[（(:：].*)?$/i;
const CARDS_HEADING = /^(?:カード|ポイント|cards?)$/i;
/* 「50 % 以上」の「以上」「超」は空白を挟んでも数値の一部。「40% 削減」の「削減」は空白があればラベル */
const NUMERIC = /^(?:約|計|最大|月|年|▲|△)?[+\-−±]?[¥￥$]?[0-9０-９][0-9０-９,，.．]*(?:\s?(?:%|％|倍|x|×|件|人|名|社|円|万|億|兆|時間|分|秒|日|週間|週|ヶ月|か月|カ月|年|回|台|店|拠点|点|位|pt|ms|k|m|b|\+)){0,3}(?:\s?(?:以上|超)|増|減|削減|向上)?$/i;

/* 数値の行なら [数値, ラベル]。forced は「### KPI」の下 */
function asStat(text, forced) {
  let pair = splitPair(text);
  if (!pair && forced) {
    // 「50 %」「1 億円」のように空白を挟んだ単位は、行全体を数値として残す
    if (NUMERIC.test(text)) return [text, ""];
    // 「50 % 達成率」は数値として読める最長の先頭を値にし、残りをラベルにする
    const gaps = [...text.matchAll(/\s+/g)].filter((gap) => gap.index > 0 && gap.index + gap[0].length < text.length);
    const gap = gaps.findLast((g) => NUMERIC.test(text.slice(0, g.index)));
    // 「顧客 継続率 98 %」は数値として読める最長の末尾を値にし、前をラベルにする
    const tail = gaps.find((g) => NUMERIC.test(text.slice(g.index + g[0].length)));
    // 「2025 年度 達成率 98 %」のように先頭が単位の無い整数(年など)で、末尾に単位・記号付きの数値がある時は末尾を値にする
    const tailValue = tail && text.slice(tail.index + tail[0].length);
    const bareHead = gap && /^[0-9０-９]+$/.test(text.slice(0, gap.index));
    const yearLabel = /^[0-9０-９]+\s*年度?\s/.test(text);
    if (tail && (!gap || (tail.index > gap.index && ((bareHead && /[^0-9０-９,，.．\s]/.test(tailValue)) || yearLabel)))) {
      return [tailValue, text.slice(0, tail.index)];
    }
    const cut = gap || gaps[0];
    if (cut) pair = [text.slice(0, cut.index), text.slice(cut.index + cut[0].length)];
  }
  if (!pair) return forced && NUMERIC.test(text) ? [text, ""] : null;
  if (NUMERIC.test(pair[0])) return pair;
  if (!forced) return null;
  return NUMERIC.test(pair[1]) ? [pair[1], pair[0]] : pair;
}

const TITLE_KEY = /^(?:タイトル|見出し)$/;
const BODY_KEY = /^(?:説明|本文|補足|リード)$/;

/* 字下げした行は、直前の項目の説明になる */
function fillNested(last, token, text, column) {
  if (!last || !(token.indent > last.indent) || last.values[column]) return false;
  last.values[column] = text;
  return true;
}

function readCards(tokens, warnings) {
  const found = { cards: [], stats: [] };
  let mode = "auto", last = null, skipped = 0;
  for (const token of tokens) {
    const text = clean(token.text);
    if (token.type === "sub") {
      if (STATS_HEADING.test(text)) mode = "stats";
      else if (CARDS_HEADING.test(text)) mode = "cards";
      else { mode = "auto"; if (!found.title) found.title = text; }
      last = null;
      continue;
    }
    /* 太字だけの行などの「KPI」「カード」も、### と同じ切り替えにする */
    const marker = token.type === "text" && text.replace(/\s*[:：]$/, "");
    // 「成果: 50%」のような数値の行は見出しではなくデータとして読む
    const data = marker && asStat(text, true);
    if (marker && length(marker) <= 15 && !(data && NUMERIC.test(data[0])) &&
        (STATS_HEADING.test(marker) || CARDS_HEADING.test(marker))) {
      mode = STATS_HEADING.test(marker) ? "stats" : "cards";
      last = null;
      continue;
    }
    if (!text || (token.type !== "quote" && fillNested(last, token, text, 1))) continue;
    const pair = labeled(text);
    if (pair && TITLE_KEY.test(pair.key)) { found.title = pair.value; continue; }
    if (pair && BODY_KEY.test(pair.key)) { found.body = pair.value; continue; }
    const forced = mode === "stats";
    if (token.type !== "item" && !(forced && asStat(text, true))) {
      if (!found.body) found.body = text;
      else skipped++;
      continue;
    }
    const stat = mode === "cards" ? null : asStat(text, forced);
    if (stat) {
      last = { indent: token.indent, values: stat };
      found.stats.push(stat);
    } else if (forced) {
      skipped++;
    } else {
      const card = splitPair(text) || [text, ""];
      last = { indent: token.indent, values: card };
      found.cards.push(card);
    }
  }
  if (skipped) warnings.push("「ポイントと数字」の " + skipped + " 行は振り分け先がないため取り込みません。");
  return found;
}

const STEP_BREAK = /\s+[-—–―]\s+|\s*[—―]\s*|\s*(?:：|:(?!\/\/|\d))\s*/;

function readStep(text, index) {
  if (/[|｜]/.test(text)) {
    const parts = text.replace(/^[|｜]\s*|\s*[|｜]$/g, "").split(/\s*[|｜]\s*/);
    return [parts[0], parts[1] || "", parts.slice(2).join(" ")];
  }
  const colon = COLON.exec(text);
  const dated = colon && colon.index > 0 && colon.index <= 16;
  const when = dated ? text.slice(0, colon.index).trim() : String(index + 1).padStart(2, "0");
  const rest = dated ? text.slice(colon.index + 1).trim() : text;
  const cut = STEP_BREAK.exec(rest);
  return cut ? [when, rest.slice(0, cut.index).trim(), rest.slice(cut.index + cut[0].length).trim()] : [when, rest, ""];
}

function readTimeline(tokens, warnings) {
  const found = { timeline: [] };
  let last = null, skipped = 0;
  for (const token of tokens) {
    const text = clean(token.text);
    if (token.type === "sub") {
      if (!found.title && !/^(?:流れ|スケジュール|タイムライン|手順)$/.test(text)) found.title = text;
      last = null;
      continue;
    }
    if (!text || (token.type !== "quote" && fillNested(last, token, text, 2))) continue;
    const pair = labeled(text);
    if (pair && TITLE_KEY.test(pair.key)) { found.title = pair.value; continue; }
    if (pair && BODY_KEY.test(pair.key)) { found.body = pair.value; continue; }
    if (token.type === "item" || /[|｜].*[|｜]/.test(text)) {
      const values = readStep(text, found.timeline.length);
      last = { indent: token.indent, values };
      found.timeline.push(values);
    } else if (!found.body) found.body = text;
    else skipped++;
  }
  if (skipped) warnings.push("「流れ」の " + skipped + " 行は振り分け先がないため取り込みません。");
  return found;
}

/* 締めの言葉。「## まとめ」が無ければ、文書の最後にある引用 */
function readClosing(doc, subtitleToken) {
  if (doc.closing) {
    const tokens = doc.closing.tokens.filter((token) => clean(token.text));
    const chosen = tokens.find((token) => token.type === "quote") || tokens.find((token) => token.type !== "sub") || tokens[0];
    if (chosen) return clean(chosen.text).replace(/^(?:メッセージ|締めの言葉|締め)\s*[:：]\s*/, "");
    const inline = doc.closing.heading.match(/[:：]\s*(.+)$/);
    return inline ? inline[1] : "";
  }
  // 4 つ目以降のセクションは丸ごと取り込まない。文書の末尾がその中なら締めの言葉は無い
  if (doc.sections.length > 3) return "";
  const bucket = doc.sections.length ? doc.sections[doc.sections.length - 1].tokens : doc.preamble;
  const last = bucket[bucket.length - 1];
  if (!last || last.type !== "quote" || last === subtitleToken) return "";
  bucket.pop();
  return clean(last.text);
}

/* ---------- content の組み立て ---------- */
const isObject = (value) => Boolean(value) && typeof value === "object" && !Array.isArray(value);

/* 現在の内容を土台にする。型が違う欄は既定値。文字列は上限を超えていても変えない(上限は読み取った欄にだけかける) */
function buildBase(base) {
  const source = isObject(base) ? base : {};
  const text = (value, fallback) => (typeof value === "string" ? value : fallback);
  const rows = (value, fallback) => fallback.map((row, i) => row.map((cell, j) => text(value?.[i]?.[j], cell)));
  const slide = (i, j) => source.sections?.[i]?.slides?.[j] || {};
  const [d1, d2, d3] = DEFAULT_CONTENT.sections;
  const section = (i, fallback, slides) => ({
    number: text(source.sections?.[i]?.number, fallback.number),
    name: text(source.sections?.[i]?.name, fallback.name),
    slides,
  });
  const overview = slide(0, 0), cards = slide(1, 0), stats = slide(1, 1), timeline = slide(2, 0);
  const content = {
    title_top: text(source.title_top, DEFAULT_CONTENT.title_top),
    title_mid: text(source.title_mid, DEFAULT_CONTENT.title_mid),
    title_bottom: text(source.title_bottom, DEFAULT_CONTENT.title_bottom),
    subtitle: text(source.subtitle, DEFAULT_CONTENT.subtitle),
    sections: [
      section(0, d1, [{ type: "overview",
        title_top: text(overview.title_top, d1.slides[0].title_top),
        title_bottom: text(overview.title_bottom, d1.slides[0].title_bottom),
        subtitle: text(overview.subtitle, d1.slides[0].subtitle),
        detail: text(overview.detail, d1.slides[0].detail),
        body: text(overview.body, d1.slides[0].body) }]),
      section(1, d2, [
        { type: "cards", title: text(cards.title, d2.slides[0].title), body: text(cards.body, d2.slides[0].body),
          cards: rows(cards.cards, d2.slides[0].cards) },
        { type: "stats", stats: rows(stats.stats, d2.slides[1].stats) }]),
      section(2, d3, [{ type: "timeline", title: text(timeline.title, d3.slides[0].title),
        body: text(timeline.body, d3.slides[0].body), timeline: rows(timeline.timeline, d3.slides[0].timeline) }]),
    ],
    closing_quote: text(source.closing_quote, DEFAULT_CONTENT.closing_quote),
  };
  for (const key of ["style", "color"]) if (typeof source[key] === "string") content[key] = source[key];
  if (isObject(source.design)) content.design = { ...source.design };
  if (Array.isArray(source.notes)) content.notes = source.notes.slice();   // 発表者ノートは文章の取込で変えない
  return content;
}

const CARD_COLUMNS = [["タイトル", 20, 6], ["説明", 60, 15]];
const STAT_COLUMNS = [["数値", 12, 5], ["ラベル", 30, 10]];
const STEP_COLUMNS = [["時期", 16, 4], ["見出し", 24, 8], ["説明", 40, 12]];

export function parseMarkdownToContent(markdown, baseContent) {
  const warnings = [];
  const content = buildBase(baseContent);
  const detected = { title: false, subtitle: false, sectionNames: [false, false, false], overview: 0,
    cards: 0, stats: 0, timeline: 0, closing: false };
  let appliedCount = 0;

  let input = typeof markdown === "string" ? markdown : "";
  if (input.length > MAX_INPUT_CHARS) {
    input = input.slice(0, MAX_INPUT_CHARS);
    warnings.push("文章が長いため、先頭の" + MAX_INPUT_CHARS + "文字だけを読み取りました。");
  }

  /* 上限(limit)を超えた分は切り詰め、目安(recommended)を超えた欄は残して知らせる */
  const put = (target, key, value, label, limit, recommended) => {
    if (typeof value !== "string") return false;
    const text = clip(value, limit);
    if (length(value) > limit) warnings.push(label + "は上限" + limit + "文字に切り詰めました。");
    else if (recommended && length(text) > recommended) warnings.push(label + "は目安の" + recommended + "文字を超えています。");
    target[key] = text;
    if (text) appliedCount++;
    return Boolean(text);
  };
  const putText = (target, key, value, label, limit) =>
    Boolean(value && clean(value)) && put(target, key, clean(value), label, limit);
  const putRows = (target, rows, columns, name, unit) => {
    const count = Math.min(rows.length, target.length);
    for (let i = 0; i < count; i++) {
      columns.forEach(([column, limit, recommended], j) => {
        /* 書かれていない欄(カードの説明・数値のラベル・手順の見出しや説明)は現在の内容を残す */
        const value = clean(rows[i][j] || "");
        if (value) put(target[i], j, value, name + (i + 1) + "の" + column, limit, recommended);
      });
    }
    if (rows.length > target.length) warnings.push(name + "は" + target.length + unit + "までです。残り" + (rows.length - target.length) + unit + "は取り込みません。");
    else if (count && count < target.length) warnings.push(name + "は" + count + unit + "分を反映します。残り" + (target.length - count) + unit + "は現在の内容のままです。");
    return count;
  };

  const doc = outline(tokenize(input), warnings);

  const cover = titleLines(doc.title.map((line) => line.replace(/^(?:表紙|タイトル)\s*[:：]\s*/, "")),
    [6, 8, 8], 1, "表紙タイトル", warnings);
  if (cover) {
    [content.title_top, content.title_mid, content.title_bottom] = cover;
    appliedCount += cover.filter(Boolean).length;
    detected.title = true;
  }

  let subtitle = "", subtitleToken = null;
  const hasOutline = doc.title.length > 0 || doc.sections.length > 0;
  for (const token of doc.preamble) {
    const pair = labeled(clean(token.text));
    if (pair && /^(?:サブタイトル|副題)$/.test(pair.key)) { subtitle = pair.value; subtitleToken = token; break; }
  }
  if (!subtitleToken && hasOutline) {
    subtitleToken = doc.preamble.find((token) => token.type === "quote" && clean(token.text)) ||
      (doc.title.length ? doc.preamble.find((token) => token.type !== "sub" && clean(token.text)) : null) || null;
    if (subtitleToken) subtitle = subtitleToken.text;
  }
  detected.subtitle = putText(content, "subtitle", subtitle, "サブタイトル", 30);

  const closing = readClosing(doc, subtitleToken);

  doc.sections.slice(0, 3).forEach((section, i) => {
    detected.sectionNames[i] = putText(content.sections[i], "name", section.heading, "セクション" + (i + 1) + "の名前", 10);
  });
  if (doc.sections.length > 3) {
    warnings.push("セクション（##）は3つまでです。「" + clip(doc.sections[3].heading, 16) + "」以降の " + (doc.sections.length - 3) + " 件は取り込みません。");
  }

  const [first, second, third] = doc.sections;
  if (first) {
    const found = readOverview(first.tokens, warnings);
    const target = content.sections[0].slides[0];
    for (const [key, label, limit] of [["title_top", "概要の見出し上段", 4], ["title_bottom", "概要の見出し下段", 8],
      ["subtitle", "概要の小見出し", 15], ["detail", "概要の詳細", 50], ["body", "概要の補足", 40]]) {
      if (putText(target, key, found[key], label, limit)) detected.overview++;
    }
  }
  if (second) {
    const found = readCards(second.tokens, warnings);
    const [cardSlide, statSlide] = content.sections[1].slides;
    putText(cardSlide, "title", found.title, "ポイントの見出し", 15);
    putText(cardSlide, "body", found.body, "ポイントの説明", 40);
    detected.cards = putRows(cardSlide.cards, found.cards, CARD_COLUMNS, "カード", "件");
    detected.stats = putRows(statSlide.stats, found.stats, STAT_COLUMNS, "数値", "件");
  }
  if (third) {
    const found = readTimeline(third.tokens, warnings);
    const target = content.sections[2].slides[0];
    putText(target, "title", found.title, "流れの見出し", 15);
    putText(target, "body", found.body, "流れの説明", 40);
    detected.timeline = putRows(target.timeline, found.timeline, STEP_COLUMNS, "手順", "件");
  }
  detected.closing = putText(content, "closing_quote", closing, "締めの言葉", 30);

  if (input.trim()) {
    if (!doc.sections.length) warnings.push("「##」で始まるセクション見出しがありません。セクションは現在の内容のままです。");
    else if (doc.sections.length < 3) warnings.push("セクション（##）が" + doc.sections.length + "つです。残りは現在の内容のままです。");
  }

  const summary = [];
  if (detected.title) summary.push("表紙タイトル「" + cover.filter(Boolean).join(" / ") + "」");
  if (detected.subtitle) summary.push("サブタイトル");
  const names = detected.sectionNames.filter(Boolean).length;
  if (names) summary.push("セクション名 " + names + "件");
  if (detected.overview) summary.push("概要 " + detected.overview + "項目");
  if (detected.cards) summary.push("カード " + detected.cards + "件");
  if (detected.stats) summary.push("数値 " + detected.stats + "件");
  if (detected.timeline) summary.push("流れ " + detected.timeline + "件");
  if (detected.closing) summary.push("締めの言葉");

  return { content, appliedCount, summary, warnings, detected };
}
