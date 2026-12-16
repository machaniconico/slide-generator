# 20種類のスライドテンプレート

日本語向けの編集可能なPowerPointテンプレートです。各10枚、16:9。
文字・図形はPowerPointで編集できます。写真や外部素材を必要としません。

![20種類の表紙一覧](previews/catalog.png)

| ID / ファイル名 | テイスト | 主な用途 | 全10枚のプレビュー |
|---|---|---|---|
| [01_minimal_white.pptx](01_minimal_white.pptx) | 白と黒、余白を生かしたミニマル | 汎用の説明・報告 | [見る](previews/01_minimal_white.png) |
| [02_corporate_navy.pptx](02_corporate_navy.pptx) | ネイビーとブルー、分割パネル | 事業提案・社内報告 | [見る](previews/02_corporate_navy.png) |
| [03_editorial_terracotta.pptx](03_editorial_terracotta.pptx) | 温かい紙色とテラコッタ、明朝体 | ブランド・企画紹介 | [見る](previews/03_editorial_terracotta.png) |
| [04_botanical_sage.pptx](04_botanical_sage.pptx) | クリームとフォレスト、柔らかい図形 | 暮らし・環境・教育 | [見る](previews/04_botanical_sage.png) |
| [05_midnight_tech.pptx](05_midnight_tech.pptx) | 濃紺とシアン、幾何学グリッド | 技術紹介・プロダクト提案 | [見る](previews/05_midnight_tech.png) |
| [06_bold_coral.pptx](06_bold_coral.pptx) | コーラル、大きな円と色面 | 新企画・キャンペーン | [見る](previews/06_bold_coral.png) |
| [07_luxury_charcoal.pptx](07_luxury_charcoal.pptx) | チャコールとブラス、明朝体と細い罫線 | サービス・ブランド紹介 | [見る](previews/07_luxury_charcoal.png) |
| [08_ocean_blue.pptx](08_ocean_blue.pptx) | 白とコバルト、帯と円 | 営業資料・サービス説明 | [見る](previews/08_ocean_blue.png) |
| [09_playful_lilac.pptx](09_playful_lilac.pptx) | ライラックとイエロー、角丸とドット | ワークショップ・学習 | [見る](previews/09_playful_lilac.png) |
| [10_japanese_ink.pptx](10_japanese_ink.pptx) | 生成りと墨色と朱色、縦の罫線 | 日本文化・落ち着いた企画 | [見る](previews/10_japanese_ink.png) |
| [11_calm_clinic.pptx](11_calm_clinic.pptx) | 白とティール、清潔で読みやすい面構成 | 医療・公共・行政の説明 | [見る](previews/11_calm_clinic.png) |
| [12_startup_pitch.pptx](12_startup_pitch.pptx) | 黒とライム、分割パネルと大きな数字 | スタートアップのピッチ・投資家向け | [見る](previews/12_startup_pitch.png) |
| [13_academic_burgundy.pptx](13_academic_burgundy.pptx) | 象牙白とワインレッド、明朝体の端正な組 | 学術・研究発表・講義 | [見る](previews/13_academic_burgundy.png) |
| [14_friendly_classroom.pptx](14_friendly_classroom.pptx) | クリームとグリーン、陽だまりの黄 | 教育・研修・社内勉強会 | [見る](previews/14_friendly_classroom.png) |
| [15_sakura_spring.pptx](15_sakura_spring.pptx) | 桜色とプラム、柔らかな色面 | 春の企画・新年度・暮らし | [見る](previews/15_sakura_spring.png) |
| [16_isometric_studio.pptx](16_isometric_studio.pptx) | 白磁と青緑の立体建築 | 空間設計・製品紹介 | [見る](previews/16_isometric_studio.png) |
| [17_neon_prism_3d.pptx](17_neon_prism_3d.pptx) | 黒曜石に輝く光のプリズム | 技術発表・イベント | [見る](previews/17_neon_prism_3d.png) |
| [18_aurora_glass.pptx](18_aurora_glass.pptx) | 深い藍とオーロラのガラス層 | サービス・ビジョン紹介 | [見る](previews/18_aurora_glass.png) |
| [19_architect_blueprint.pptx](19_architect_blueprint.pptx) | 紺地に浮かぶ建築透視図 | 設計レビュー・開発計画 | [見る](previews/19_architect_blueprint.png) |
| [20_kintsugi_depth.pptx](20_kintsugi_depth.pptx) | 墨色と金の亀裂、明朝体 | 工芸・ブランド紹介 | [見る](previews/20_kintsugi_depth.png) |

16〜20 の立体背景は各ページに埋め込んだ PNG 画像です。文字は個別に編集できます。

## 構成

1. 表紙
2. 目次
3. セクション1の扉
4. 概要
5. セクション2の扉
6. カード4項目
7. 数値3項目
8. セクション3の扉
9. タイムライン3項目
10. クロージング

テンプレート内の企画名・数値・計画は架空の記入例です。
基本フォントは游ゴシック、一部の見出しは游明朝です。未インストールの環境では代替フォントになり、改行位置が変わる場合があります。

## JSONから生成する

プロジェクトのルートで実行してください。Windowsでは `python` を `py` に置き換えられます。

```bash
python -m pip install -r requirements.txt
python generate_from_json.py --list
python generate_from_json.py --input content.json --template 01_minimal_white --output result.pptx
```

`--template` にはID、ファイル名、または一意に判別できる名前の一部を指定します。省略時は対応するテンプレートからランダムに選びます。

この20種類は、指定しなければテンプレート本来のフォントと文字色を維持します。
`--style` / `--color`、またはJSONの `style` / `color` で文字のスタイルを変更できます。
配色指定は文字色に適用され、背景と装飾の色はテンプレートに従います。

入力は既存の `content.json` の構造を使います。セクションは3つで、
概要1枚 → カード1枚＋数値1枚 → タイムライン1枚の順です。
カード4件・数値3件・タイムライン3件を指定し、値はすべて文字列にしてください。
項目の不足や過剰、構造の間違いはエラーになります。
長文は自動縮小されるため、`INSTRUCTIONS.md` の推奨文字数に収めると読みやすくなります。

## 再生成・確認

```bash
python build_templates.py
python -m unittest discover -s tests -v
```

開発用の `python tools/render_previews.py --premium` で 16〜20 の一覧と Web 用の表紙を作り直せます。同梱フォントと Pillow を使い、既存の表紙を含む `previews/catalog.png` も更新します。全種類を PDF 経由で描画する場合は LibreOffice と pymupdf も必要です。開発用ツールは配布 ZIP に含まれません。

ビルダーはこの20種類と `catalog.json` を再生成します。内容が同じ PPTX は上書きしません。手動編集したPPTXを残す場合は別名で保存してください。
`python build_templates.py --output-dir <別フォルダ>` で別の場所にも作成できます。

新規PPTXは `slide-generator:native-v1` という識別子と、選択ウィンドウに表示される `sg:` で始まる図形名でJSONの項目を結び付けています。JSON生成に使う場合はこの情報を維持してください。文字を直接編集するだけなら通常のPowerPointとして使えます。

開発用の作業ディレクトリに、第三者由来のテンプレート(Canva 由来の SEO 資料など)が置かれていることがありますが、これらは販売物(配布 ZIP)に含まれず、サポート対象外です。`catalog.json` に載る上記20種類だけが製品のテンプレートです。

## 検証

2026-09-18(初回10種類)にpython-pptx 1.0.2 / LibreOffice 24.2.7.2で確認しました。
テンプレート100枚、既存JSONからの生成100枚、文字数上限の入力からの生成100枚をPDFへ変換し、全テキストの残存を照合しています。
自動テストは20種類すべてを対象に実行しています(件数は `catalog.json` から数えます)。
16〜20 の一覧画像は PPTX から読み取った Web プレビューの情報を使って描画しています。PowerPointデスクトップでの操作確認は未実施です。
