"""
JSONファイルからスライド資料を生成
使い方:
  py generate_from_json.py                          # content.json + 既定テンプレ（毎回同じ結果）
  py generate_from_json.py --template Bold          # テンプレ指定
  py generate_from_json.py --random --seed 42       # 乱択（seed で再現可能）
  py generate_from_json.py --version                # バージョン表示
  py generate_from_json.py --input research.json    # 入力JSON指定
  py generate_from_json.py --output result.pptx     # 出力ファイル指定
"""

import argparse
import json
import logging
import sys
import os

from slidegen_version import __version__

# generate_from_template の関数を再利用
from native_templates import validate_content
from generate_from_template import (pick_template, generate_presentation, list_templates, convert_to_pdf,
                                    FONT_STYLES, COLOR_PALETTES, OUTPUT_DIR)


def load_content(json_path):
    """JSONファイルを読み込み、tupleが必要な箇所を変換"""
    with open(json_path, "r", encoding="utf-8") as f:
        raw = f.read()
    if not raw.strip():
        raise ValueError(f"入力ファイルが空です: {json_path}")
    try:
        data = json.loads(raw)
    except RecursionError as e:
        raise ValueError("JSONの入れ子が深すぎます") from e
    except json.JSONDecodeError as e:
        raise ValueError(f"JSONの形式が正しくありません（{e.lineno}行目 {e.colno}列目付近）: {e.msg}") from e
    validate_content(data)

    # JSONではtupleがlistになるので、cards/stats/timeline を tuple に変換
    # （型は validate_content で確認済みのもののみ。余分なキーの型違いは触らない）
    for section in data["sections"]:
        for slide in section["slides"]:
            for key in ("cards", "stats", "timeline"):
                if isinstance(slide.get(key), list):
                    slide[key] = [tuple(x) if isinstance(x, list) else x for x in slide[key]]

    return data


def _fail(message):
    """日本語メッセージを stderr に出して終了コード2で終了（トレースバックは出さない）"""
    print(f"エラー: {message}", file=sys.stderr)
    sys.exit(2)


def _check_output(output):
    """出力先に書けない(ディレクトリ・親が無い・権限が無い)なら生成前に日本語メッセージで終了2"""
    path = os.path.join(OUTPUT_DIR, output)   # generate_presentation と同じ解決(絶対パスはそのまま)
    parent = os.path.dirname(path) or "."
    if os.path.isdir(path):
        _fail(f"出力先 {output} はディレクトリです。ファイル名(例: {os.path.join(output, 'result.pptx')})を指定してください")
    if not os.path.isdir(parent):
        _fail(f"出力先のフォルダ {parent} が存在しません")
    target = path if os.path.exists(path) else parent
    if not os.access(target, os.W_OK):
        _fail(f"出力先 {output} に書き込む権限がありません")


def main():
    parser = argparse.ArgumentParser(description="JSONからスライド資料を生成")
    parser.add_argument("--input", "-i", default="content.json",
                        help="入力JSONファイル (default: content.json)")
    parser.add_argument("--template", "-t", default=None,
                        help="テンプレート名 (部分一致, 省略で既定テンプレ)")
    parser.add_argument("--output", "-o", default="output_presentation.pptx",
                        help="出力ファイル名 (default: output_presentation.pptx)")
    parser.add_argument("--style", "-s", default=None,
                        help="フォント名 (CLI > JSON指定。未指定ならネイティブテンプレートは元の書体、従来SEOは固定の先頭スタイル)")
    parser.add_argument("--color", "-c", default=None,
                        help="配色名 (CLI > JSON指定。未指定ならネイティブテンプレートは元の文字色、従来SEOは固定の先頭配色)")
    parser.add_argument("--variant", default=None,
                        help="配色バリエーション: default / alt1 / alt2 / alt3 (CLI > JSONのdesign > 既定)")
    parser.add_argument("--accent", default=None,
                        help="アクセント色 #RRGGBB (読みやすさのため自動補正されることがあります)")
    parser.add_argument("--density", default=None,
                        help="文字の密度: relaxed / standard / compact (CLI > JSONのdesign > 既定)")
    parser.add_argument("--animation", default=None,
                        help="アニメーション: none / subtle / standard / presenter (CLI > JSONのdesign > 既定)")
    parser.add_argument("--random", action="store_true", dest="randomize",
                        help="テンプレ・スタイル・配色の未指定項目を乱択（省略時は固定）")
    parser.add_argument("--seed", type=int, default=None,
                        help="乱択の seed（指定すると --random も有効。同じ値で同じ結果）")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}",
                        help="バージョンを表示して終了")
    parser.add_argument("--pdf", action="store_true",
                        help="PDFも同時に出力（PowerPointデスクトップ版が必要）")
    parser.add_argument("--list", action="store_true",
                        help="利用可能なテンプレート・スタイル一覧を表示")
    args = parser.parse_args()
    logging.basicConfig(level=logging.WARNING, format="警告: %(message)s")

    if args.list:
        print("利用可能なテンプレート:")
        for t in list_templates():
            print(f"  - {t}")
        print(f"\nフォントスタイル（{len(FONT_STYLES)}種）:")
        for s in FONT_STYLES:
            print(f"  - {s['name']}")
        print(f"\n配色パターン（{len(COLOR_PALETTES)}種）:")
        for c in COLOR_PALETTES:
            print(f"  - {c['name']}")
        print(f"\n組み合わせ: {len(FONT_STYLES) * len(COLOR_PALETTES)}通り")
        return

    # JSON読み込み
    script_dir = os.path.dirname(os.path.abspath(__file__))
    json_path = os.path.join(script_dir, args.input)
    if not os.path.exists(json_path):
        # カレントディレクトリも探す
        if os.path.exists(args.input):
            json_path = args.input
        else:
            _fail(f"入力ファイル {args.input} が見つかりません")

    try:
        content = load_content(json_path)
    except ValueError as e:
        _fail(f"入力内容に問題があります: {e}")
    except (OSError, UnicodeDecodeError) as e:
        _fail(f"入力ファイル {args.input} を読み込めません: {e}")
    print(f"コンテンツ読み込み: {json_path}")
    _check_output(args.output)

    try:
        # テンプレート選択
        template_path = pick_template(args.template, args.randomize, args.seed)
        print(f"テンプレート: {os.path.basename(template_path)}")

        # スタイル・配色の決定（優先順: CLI引数 > JSONのstyle/color > 既定。乱択は --random/--seed のみ）
        style_name = args.style or content.get("style")
        color_name = args.color or content.get("color")

        # デザイン(色・密度・動き): キー単位で CLI > JSON の design > 既定
        design = dict(content.get("design") or {})
        for key in ("variant", "accent", "density", "animation"):
            value = getattr(args, key)
            if value is not None:
                design[key] = value

        # 生成
        output_path = generate_presentation(template_path, content, args.output, style_name, color_name,
                                            randomize=args.randomize, seed=args.seed, design=design)

        # 試験的な設定(SPEC §11: PowerPoint 実機の検証 M1・配色の承認 M2 が済むまで)。出力は変えず、stderr に 1 行だけ知らせる
        experimental = []
        if design.get("animation") in ("standard", "presenter"):
            experimental.append("動き %s(PowerPoint 実機での表示を検証中です)" % design["animation"])
        if design.get("variant") in ("alt1", "alt2", "alt3"):
            experimental.append("配色 %s(配色は最終調整中です)" % design["variant"])
        if experimental:
            print("注意: 試験的な設定を使っています: " + "、".join(experimental), file=sys.stderr)

        # PDF出力
        if args.pdf:
            convert_to_pdf(output_path)
    except (ValueError, FileNotFoundError, PermissionError, RuntimeError, TypeError, KeyError) as e:
        _fail(str(e))
    except OSError as e:   # 事前検査をすり抜けた入出力エラー(書込中のディスク不足等)もトレースバックにしない
        _fail(f"ファイルを読み書きできません: {e}")


if __name__ == "__main__":
    main()
