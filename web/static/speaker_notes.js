/* 発表者ノート(content.notes)の扱い。画面に依存しない純粋な関数だけを置く。
   node --test が data: URL で読むので、他のモジュールを読み込まない。
   形: 全ページ空なら notes を持たない。1 ページでも入力があれば 10 件の文字列配列。 */
export const NOTE_SLIDE_COUNT = 10;
export const NOTE_MAX_CHARS = 2000;   // native_templates.MAX_NOTE_CHARS と同じ値

/* notes が省略・null・短い配列・文字列以外の要素でも、必ず文字列を返す */
export function noteAt(notes, index) {
  const value = Array.isArray(notes) ? notes[index] : undefined;
  return typeof value === "string" ? value : "";
}

/* 入力欄の上限。HTML の maxlength は UTF-16 単位で数えるので使わず、Python の len() と同じコードポイントで数える。
   超えた分はキャレット直前(いま入力した分)から落とし、後ろの本文は残す。
   読み込みで既に上限を超えているノートは勝手に切らない(増やせないだけで、削って直せる)。 */
export function limitNoteInput(previous, next, caret = next.length) {
  const excess = Array.from(next).length - Math.max(NOTE_MAX_CHARS, Array.from(previous).length);
  if (excess <= 0) return { value: next, caret };
  const head = Array.from(next.slice(0, caret));
  const kept = head.slice(0, Math.max(0, head.length - excess)).join("");
  return { value: kept + next.slice(caret), caret: kept.length };
}

/* 10 件にそろえる。全ページが空(空白だけを含む)なら null */
export function normalizeNotes(notes) {
  const out = Array.from({ length: NOTE_SLIDE_COUNT }, (_, i) => noteAt(notes, i));
  return out.some((note) => note.trim() !== "") ? out : null;
}

/* content.notes を正規の形にする(空ならキーごと消す。書き出す JSON を省略時と同じに保つ) */
export function assignNotes(content, notes) {
  const next = normalizeNotes(notes);
  if (next) content.notes = next;
  else delete content.notes;
  return content;
}

export function setNote(content, index, value) {
  if (!Number.isInteger(index) || index < 0 || index >= NOTE_SLIDE_COUNT) return content;
  const next = Array.from({ length: NOTE_SLIDE_COUNT }, (_, i) => noteAt(content.notes, i));
  next[index] = String(value);
  return assignNotes(content, next);
}

/* 保存されていた値を、何も捨てずに読めるか(下書きの復元で「元どおりに戻せたか」の判定に使う) */
export function isValidNotes(notes) {
  return notes === undefined || notes === null ||
    (Array.isArray(notes) && notes.length <= NOTE_SLIDE_COUNT && notes.every((note) => typeof note === "string"));
}
