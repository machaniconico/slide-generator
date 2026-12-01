"""文字幅表 data/width_table.json(生成側が引く)と web/static/width_table.js(プレビューが引く)を生成する。

規則は generate_from_template._rule_width_factor の 1 箇所だけにあり、この
スクリプトはそれを U+0000〜U+10FFFF の全コードポイントに適用して、同じ係数が
続く区間を [開始コードポイント, 係数番号] に圧縮し、同じ区間データを JSON と JS の両方に書き出す。
表には生成時の unicodedata.unidata_version を記録する。実行時は両側ともこの表だけを引くので、
Python の Unicode 版が違う環境でも幅は変わらない。

    python3 tools/gen_width_table.py          # 表を書き出す
    python3 tools/gen_width_table.py --check  # 同梱の表が最新か検査(差分があれば終了コード 1)

--check は「JS が JSON と同じ区間データか」を常に検査し、さらに実行中の Python の
unidata_version が表の記録と同じ時だけ「JSON が規則から作り直した物と同じか」も検査する
(版が違う Python で規則を当て直すと別の Unicode 版の表になるため)。
"""
import json
import os
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from generate_from_template import WIDTH_TABLE_PATH, _rule_width_factor  # noqa: E402

OUT = os.path.join(ROOT, "web", "static", "width_table.js")
OUT_JSON = WIDTH_TABLE_PATH

JS_TEMPLATE = """// 自動生成: tools/gen_width_table.py(手で編集しない)。
// 規則の本体は generate_from_template._rule_width_factor。区間データは data/width_table.json と同一。
// 生成時の Unicode %(unicode)s(Python unicodedata)。
// STARTS[i] から次の区間の手前までのコードポイントは係数 FACTORS[CLASSES[i]]。
const FACTORS = %(factors)s;
const STARTS = [%(starts)s];
const CLASSES = "%(classes)s";

export const UNICODE_VERSION = "%(unicode)s";

export function charWidthFactor(cp) {
  let lo = 0, hi = STARTS.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (STARTS[mid] <= cp) lo = mid; else hi = mid - 1;
  }
  return FACTORS[CLASSES.charCodeAt(lo) - 48];
}

/* 生成側 estimate_text_width と同じ式: 各文字の係数 × size の和 */
export function estWidth(text, size) {
  let w = 0;
  for (const ch of text) w += size * charWidthFactor(ch.codePointAt(0));
  return w;
}
"""


def build_table():
    """規則を全コードポイントに適用した表(JSON に書く dict)を返す。隣接区間は係数が異なる。"""
    runs = []
    prev = None
    for cp in range(0x110000):
        f = _rule_width_factor(chr(cp))
        if f != prev:
            runs.append((cp, f))
            prev = f
    factors = sorted({f for _, f in runs})
    if len(factors) > 10:
        raise SystemExit("係数の種類が多すぎます: %r" % factors)
    index = {f: i for i, f in enumerate(factors)}
    return {
        "unicode_version": unicodedata.unidata_version,
        "factors": factors,
        "starts": [cp for cp, _ in runs],
        "classes": "".join(chr(48 + index[f]) for _, f in runs),
    }


def render_json(table):
    return json.dumps(table, ensure_ascii=True, separators=(",", ":")) + "\n"


def render_js(table):
    starts = []
    for i, cp in enumerate(table["starts"]):
        starts.append(("\n  " if i % 16 == 0 else " ") + "0x%x," % cp)
    return JS_TEMPLATE % {
        "unicode": table["unicode_version"],
        "factors": "[" + ", ".join(repr(f) for f in table["factors"]) + "]",
        "starts": "".join(starts) + "\n",
        "classes": table["classes"],
    }


def _read(path):
    try:
        with open(path, encoding="utf-8", newline="") as f:
            return f.read()
    except FileNotFoundError:
        return None


def check():
    """同梱の表が最新なら 0、古ければ理由を stderr に出して 1。"""
    current = _read(OUT_JSON)
    try:
        table = json.loads(current) if current is not None else None
    except ValueError:
        table = None
    if table is None or render_json(table) != current:
        print("data/width_table.json が無いか壊れています。python3 tools/gen_width_table.py で作り直してください。",
              file=sys.stderr)
        return 1
    if _read(OUT) != render_js(table):
        print("web/static/width_table.js が data/width_table.json と食い違います。"
              "python3 tools/gen_width_table.py で作り直してください。", file=sys.stderr)
        return 1
    if table["unicode_version"] != unicodedata.unidata_version:
        print("注意: 表は Unicode %s、この Python は %s のため、規則との照合は行いません(JS と JSON の一致のみ検査)。"
              % (table["unicode_version"], unicodedata.unidata_version), file=sys.stderr)
        return 0
    if render_json(build_table()) != current:
        print("data/width_table.json が規則と食い違います。python3 tools/gen_width_table.py で作り直してください。",
              file=sys.stderr)
        return 1
    return 0


def main(argv):
    if "--check" in argv:
        return check()
    table = build_table()
    os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)
    for path, text in ((OUT_JSON, render_json(table)), (OUT, render_js(table))):
        with open(path, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        print("書き出しました: %s (Unicode %s)" % (os.path.relpath(path, ROOT), table["unicode_version"]))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
