# Slide Studio(slide-generator)

JSON またはブラウザ上の編集画面から、**PowerPoint で編集できる PPTX スライド**を作るローカルツールです。20 種類のデザインテンプレートを収録し、入力した内容は外部へ送信されません(サーバーは `127.0.0.1` のみで待ち受けます)。

バージョン: 1.1.0(`slidegen_version.py` / 変更履歴は [CHANGELOG.md](CHANGELOG.md))

## 動作環境

- Python 3.10 以上(Windows / macOS / Linux)
- 依存パッケージ: python-pptx, lxml, Flask, Werkzeug(`requirements.txt` で固定。起動スクリプトが自動で導入します)
- Node.js は不要。PDF 出力(`--pdf`)だけは PowerPoint デスクトップ版が必要です

## インストールと起動(Web UI)

ZIP を展開したフォルダで実行します。初回は専用の仮想環境を作り、依存を導入します(共通の Python 環境は変更しません)。

| OS | 方法 |
|---|---|
| Windows | `start_web.bat` をダブルクリック(仮想環境は `.venv-web`) |
| macOS / Linux | ターミナルで `./start_web.sh`(仮想環境は `.venv`。実行権限が無ければ `bash start_web.sh`) |

ブラウザが開かない場合は <http://127.0.0.1:8765> を開いてください。終了はターミナルで `Ctrl+C`。ポート変更は `./start_web.sh --port 8766`(Windows は `python web_app.py --port 8766 --open`)。
Debian / Ubuntu で仮想環境を作れない場合は `sudo apt install python3-venv` を実行してください。

手動で起動する場合:

```bash
python3 -m pip install -r requirements.txt
python3 web_app.py --open
```

使い方の詳細は [WEB_APP.md](WEB_APP.md) を参照してください。

### デザイン設定

編集画面の「デザイン設定」で、スライドの見た目を整えられます。「デザインを標準に戻す」でいつでも元に戻せます。

| 項目 | 選べる内容 |
|---|---|
| 色 | 4 つの配色バリエーションと、好きな差し色。文字が読みにくくならないよう、色は自動で調整されます |
| 書体 | 16 セット(下の「書体セット」を参照) |
| 密度 | ゆったり / 標準 / 詰め(ゆったりは入る文字数が少なめ) |
| 動き | なし / 控えめ(ページ切り替えのみ) / 標準(内容が順に自動で現れる) / 発表向け(クリックごとに 1 つずつ現れる) |

動きを選んで PPTX に書き出すと、PowerPoint のスライドショーでも動きが付きます(標準・発表向けは試験的: PowerPoint 実機で検証中)。

**試験的な選択肢**: 動きの「標準」「発表向け」(PowerPoint 実機での表示を検証中)と、配色「同系の深色」「色相を変更」「明暗反転」(`alt1`〜`alt3`。配色は最終調整中)は試験的です。画面では「試験的」と表示し、コマンドラインで使うと「注意: 」で始まる 1 行を表示します(出力・終了コードは変わりません)。検証と承認が済みしだい表示を外します。

### 発表モード

「発表」で、ブラウザ上でスライドショーを始められます。

| 操作 | キー |
|---|---|
| 進む | → / ↓ / PageDown / Space / Enter / クリック |
| 戻る | ← / ↑ / PageUp |
| 最初・最後のスライド | Home / End |
| 発表者ノートの表示・非表示 | N（または画面の「ノート (N)」） |
| 終了 | Esc(または画面の「終了」) |

全画面にできないブラウザや環境では、画面いっぱいの表示になります。

画面下の操作列には経過時間が出て、一時停止・再開・リセットができます。発表者ノートは、編集画面の「発表者ノート（任意）」で1ページにつき2000文字まで入力でき（JSON では `notes` に最大10件の文字列）、PPTX の「ノート」欄にも書き出します。発表中のノートはスライドに重ねて表示するため、投影中は聞き手にも見えます。

### 動画の書き出し

「動画で書き出し」で、スライドを動画ファイルにできます。解像度(1280×720 / 1920×1080)とスライド 1 枚の表示時間(3 / 5 / 8 秒)を選びます。保存形式はブラウザに合わせて MP4 または WebM が自動で選ばれ、ダイアログに表示されます。

- 書き出し中は、**このタブを前面に表示したまま**にしてください。背景タブでは処理が遅くなり、WebM の録画は止まります
- 書き出した動画は無音です

### 下書きの自動保存

編集内容は、同じブラウザに自動で保存されます。下書きはタブごとに別々に保存され、ほかのタブの下書きを上書きすることはありません。以前の下書きを元どおりに読み込めない場合も、元の下書きは消さずにそのまま残し、画面に案内を表示します。「下書き」画面の「他の下書き」から開く・「JSONとして保存」で取り出す・確認のうえ削除する、ができます。削除した下書きは「ごみ箱(30 日)」に移り、30 日間は「元に戻す」「JSONとして保存」「完全に削除」ができます(30 日を過ぎたごみ箱の中身だけが自動で消えます)。下書き本体を自動で削除することはありません(20 件を超えると整理を案内します)。

## コマンドラインで生成(CLI)

```bash
python3 generate_from_json.py                          # content.json から既定テンプレートで生成(毎回同じ結果)
python3 generate_from_json.py --random                 # 未指定のテンプレート・フォント・配色を乱択
python3 generate_from_json.py --seed 42                # 乱択を seed で再現(--random も有効になる)
python3 generate_from_json.py -t 05_midnight -o out.pptx   # テンプレートを部分一致で指定
python3 generate_from_json.py -i my.json -s "Yu Mincho"    # 入力 JSON・フォントを指定
python3 generate_from_json.py --list                   # テンプレート・フォント・配色の一覧
python3 generate_from_json.py --variant alt1 --accent "#c34b28" --density compact --animation standard
                                                       # 色・差し色・密度・動きを指定
```

主なオプション: `--input/-i`, `--template/-t`, `--output/-o`(既定 `output_presentation.pptx`), `--style/-s`(フォント), `--color/-c`(配色), `--random`(未指定項目を乱択。省略時は決定的), `--seed`(乱択の seed), `--pdf`, `--variant`(配色: default / alt1 / alt2 / alt3), `--accent`(差し色 #RRGGBB), `--density`(relaxed / standard / compact), `--animation`(none / subtle / standard / presenter)。JSON では `design` キーに同じ指定を書けます(既定値は書かなくてかまいません。`design` のない旧 JSON もそのまま使えます。`design.animation` を指定しない場合、テンプレートに既にある動きはそのまま残ります)。JSON の書式と文字数の目安は [INSTRUCTIONS.md](INSTRUCTIONS.md)、スキーマは `content_schema.json` にあります。Claude などの AI に JSON を書かせる使い方も INSTRUCTIONS.md にあります。

## テンプレート一覧

| ID | 名前 | 特徴 |
|---|---|---|
| 01_minimal_white | ミニマル ホワイト | 白×黒のスイス風(游ゴシック) |
| 02_corporate_navy | コーポレート ネイビー | ネイビー×ブルーの分割パネル(游ゴシック) |
| 03_editorial_terracotta | エディトリアル テラコッタ | 暖色ペーパー×テラコッタ、serif 見出し(游明朝) |
| 04_botanical_sage | ボタニカル セージ | クリーム×深緑(游ゴシック) |
| 05_midnight_tech | ミッドナイト テック | 深夜ネイビー×シアンの幾何グリッド(游ゴシック) |
| 06_bold_coral | ボールド コーラル | クリーム×コーラルの大円と色面(游ゴシック) |
| 07_luxury_charcoal | ラグジュアリー チャコール | チャコール×真鍮の細枠(游明朝) |
| 08_ocean_blue | オーシャン ブルー | 白×コバルトの重なる帯と円(游ゴシック) |
| 09_playful_lilac | プレイフル ライラック | 淡ライラック×黄の角丸カード(游ゴシック) |
| 10_japanese_ink | ジャパニーズ インク | 生成り×墨×朱の縦罫(游明朝) |
| 11_calm_clinic | カーム クリニック | 白×ティール、細い十字とライン(游ゴシック) |
| 12_startup_pitch | スタートアップ ピッチ | 黒×ライム、進捗バーと斜めの帯(游ゴシック) |
| 13_academic_burgundy | アカデミック バーガンディ | 象牙白×ワインレッド、二重罫線(游明朝) |
| 14_friendly_classroom | フレンドリー クラスルーム | クリーム×グリーン、角丸の色面とドット(游ゴシック) |
| 15_sakura_spring | サクラ スプリング | 桜色×プラム、重なる円と花(游ゴシック) |
| 16_isometric_studio | アイソメトリック スタジオ | 白磁と青緑の積層ブロック(游ゴシック) |
| 17_neon_prism_3d | ネオン プリズム 3D | シアンとマゼンタのプリズムと光の波(游ゴシック) |
| 18_aurora_glass | オーロラ グラス | 藍色のオーロラとすりガラス(游ゴシック) |
| 19_architect_blueprint | アーキテクト ブループリント | 紺地の建築透視図と寸法線(游ゴシック) |
| 20_kintsugi_depth | 金継ぎ デプス | 墨色の台座と金継ぎの球体(游明朝) |

プレビュー画像は `templates/previews/`、各テンプレートの構成は [templates/README.md](templates/README.md) にあります。

## フォントについて

テンプレートは日本語フォントとして游ゴシック / 游明朝(Yu Gothic / Yu Mincho)を指定しています。Windows の Microsoft 365 / Office と macOS には標準で入っていますが、**入っていない環境(多くの Linux、一部の Office 非導入の PC など)では PowerPoint などが別のフォントに自動置換**し、文字幅や改行位置が変わることがあります。

- 置換されても文字は読めます。気になる場合は、書き出し画面または `--style` で Meiryo、Noto Sans JP、Noto Serif JP など手元にあるフォントを指定してください(Web UI のフォント選択、`generate_from_json.py --list` で候補を確認)
- Web UI のプレビューはブラウザのフォントで描くため、PowerPoint の見え方とは多少異なります。仕上げは PowerPoint 等で開いて確認してください

### 書体セット(16 種類)

`--style`(Web UI では「書体」)に 16 セットの名前を指定できます(`--list` で一覧)。見出しと本文の書体の組み合わせで、書体を指定しなければテンプレート本来の書体のままです。

- 既存 10 セット(シンプル / アーティスティック / コーポレート / カジュアル / フォーマル / テック / ナチュラル / ボールド / ソフト / ミニマル): Windows 標準の書体(游書体は Office for Mac でも可)
- 新規 6 セット(**モダン / 上品 / 丸ゴシック / ポップ / インパクト / 読みやすさ(UD)**): SIL OFL 1.1 の書体を同梱。**[fonts/](fonts/README.md) の TTF をインストールしてから** PowerPoint で開いてください。インストール手順(Windows / macOS)、受け取る人にもフォントが必要な点、PDF にすれば埋め込まれる点、ライセンスは [fonts/README.md](fonts/README.md) にあります。M PLUS Rounded 1c(ポップ)は第 2 水準漢字の一部を収録していません
- Web UI では選んだ書体がプレビューにも反映されます(同梱書体のプレビュー用フォントは選んだ時に読み込みます)
- 文字数の上限・目安は編集画面の入力チェックに表示されます

## 制限事項

- **PowerPoint 実機でのアニメーション確認は今後の作業です**(リリース前チェック項目)。動きを付けた PPTX は、使う前に PowerPoint のスライドショーで確認してください
- Web UI のプレビューは近似表示です。PowerPoint とは書体・改行位置が多少異なります
- SVG プレビューでは、回転した文字が回転しません(同梱テンプレートには該当なし)
- テンプレート 06(ボールド コーラル)の既定の配色の一部は、文字色のコントラスト比が WCAG の 4.5:1 をわずかに下回ります(4.49)
- PowerPoint で編集し、特殊な互換形式を含むようになったテンプレートでは、一部のスライドに動きが付かないことがあります(その場合は警告を表示します)

## トラブルシュート

- **ポートが使用中**: `--port 8766` のように別のポートを指定します
- **`localhost` で繋がらない**: 環境により `localhost` が IPv6 に向いて失敗します。`http://127.0.0.1:8765` を使ってください。ブラウザの下書きは `localhost` と `127.0.0.1` で別々に保存されるため、同じ URL を使い続けてください
- **仮想環境を作れない / 依存を入れられない**: Python 3.10 以上か確認し(`python3 --version`)、Linux では `python3-venv` を導入します。ネットワーク制限下では `pip install -r requirements.txt` が通る環境で実行してください
- **PDF が出力されない**: `--pdf` は PowerPoint デスクトップ版が必要です。PPTX を PowerPoint で開いて PDF として保存してください

## 同梱物の確認とテスト

```bash
python3 -m unittest discover -s tests     # テスト
python3 make_dist.py                      # dist/slide-generator-<version>.zip を作成
```

`tools/` は開発用です(文字幅表やプレビュー画像の再生成)。販売物には含まれません。

ライセンス条件は購入時の案内に従ってください。
