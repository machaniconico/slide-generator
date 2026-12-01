# 同梱フォント

Slide Studio / `generate_from_json.py` の書体指定で使える、6 セット分のフォントです。PowerPoint で正しい書体を表示するには、**この `fonts/` 内の TTF を使うパソコンにインストール**してください。
(書体を指定しない場合は、テンプレート本来の書体のままで、インストールは不要です。)

| 書体名(アプリ内の名前) | 見出し | 本文 | PowerPoint 上のフォント名 |
|---|---|---|---|
| モダン | Noto Sans JP Bold | Noto Sans JP Regular | Noto Sans JP |
| 上品 | Shippori Mincho Bold | Shippori Mincho Regular | Shippori Mincho |
| 丸ゴシック | Zen Maru Gothic Bold | Zen Maru Gothic Regular | Zen Maru Gothic |
| ポップ | M PLUS Rounded 1c Bold | M PLUS Rounded 1c Regular | Rounded Mplus 1c |
| インパクト | Dela Gothic One | Noto Sans JP Regular | Dela Gothic One / Noto Sans JP |
| 読みやすさ(UD) | BIZ UDPGothic Bold | BIZ UDPGothic Regular | BIZ UDPGothic |

「ポップ」のフォント名が `Rounded Mplus 1c` なのは、配布元(Google Fonts)の版がそう名付けているためです。インストール後、PowerPoint のフォント一覧にはこの名前で出ます。

## インストール手順

### Windows

1. `fonts` フォルダーを開き、使いたい `.ttf` を選びます(全部選んでもかまいません)。
2. 右クリックして「インストール」(全員で使うなら「すべてのユーザー用にインストール」)を選びます。
3. 開いている PowerPoint があれば、いったん閉じて開き直します。

### macOS

1. `fonts` フォルダーの `.ttf` をダブルクリックし、「フォントブック」の「フォントをインストール」を押します。
2. 複数あるときは、まとめて選んで Font Book のウィンドウへドラッグしても入ります。
3. PowerPoint を開き直します。

## 受け取る人にもフォントが必要です

PPTX にはフォント自体は入りません(書体の名前だけが入ります)。作ったファイルを人に渡すとき、相手のパソコンに同じフォントがないと、別の書体に置き換わって見た目が変わります。

- **PDF で渡す**: PowerPoint の「PDF として保存」で書体が埋め込まれ、相手はインストール不要です。いちばん確実です。
- **PPTX で渡す**: 相手に同じフォントのインストールをお願いするか、PowerPoint(Windows 版)の「ファイル → オプション → 保存 → ファイルにフォントを埋め込む」を使ってください。

## ライセンス(SIL Open Font License 1.1)

6 書体はすべて SIL Open Font License 1.1(OFL)です。全文と著作権表示は `fonts/licenses/` にあります。要点は次のとおりです(法的助言ではありません。原文を確認してください)。

- 仕事・商用で使ってかまいません。作ったスライドや PDF を配るときにライセンス表示は不要です。
- フォントファイルを再配布するときは、このフォルダーの `licenses/` を一緒に付けてください。
- フォントファイルだけを単独で販売してはいけません。
- 改変して配るときは OFL のまま配布します。
- 製品に同梱した TTF は元の配布物をそのまま、または Regular / Bold の静的な形に切り出したもので、書体名は変えていません。Web プレビュー用の woff2(`web/static/fonts/`)は、同じフォントを JIS X 0208(第 1・第 2 水準漢字を含む)の範囲に絞って変換したものです。

## 既知の制限

- **M PLUS Rounded 1c は第 2 水準漢字の約 43%(3,390 字中 1,447 字)を収録していません**(第 1 水準・かな・記号は全て収録)。例: 「丐」「傚」「僊」など、ふだんあまり使わない漢字。人名・地名などで欠けた場合は別のフォントで表示されます。気になる文字がある場合は「モダン」「丸ゴシック」など他の書体を使ってください。
- Dela Gothic One は太字が 1 種類のみです(Bold を重ねると崩れるので見出しにだけ使っています)。
- Noto Sans JP は、配布元が可変フォント 1 本のみなので、Regular と Bold の 2 つの静的フォントに切り出してあります。
