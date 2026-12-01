# サードパーティ・ライセンス表記

本製品には、第三者が権利を持つ次のフォントとソフトウェアが含まれます。各ライセンスの全文は、下記のファイルにも収録されています。

## 1. フォント(`fonts/`)

6 書体 11 ファイル(TTF)は、すべて SIL Open Font License, Version 1.1(OFL 1.1)で提供されています。OFL 1.1 の全文: https://openfontlicense.org 。ライセンス全文は `fonts/licenses/` の各ファイルにあります。

著作権表記は、上流(配布元)の OFL に記載された行を主表記とします。同梱ファイルの表記が上流と食い違う箇所は、表の下に「同梱ファイル側の注記」として 1 行ずつ残します。「フォントファイル内の表記」は各 TTF の name テーブル(nameID 0)、「同梱ライセンスファイル」は `fonts/licenses/` の各ファイルの 1 行目です。同じ書体の Regular / Bold で表記は同一でした。

| 書体 | ファイル(`fonts/`) | 著作権表記(上流 OFL) | ライセンス全文 |
|---|---|---|---|
| Noto Sans JP | `NotoSansJP-Regular.ttf`, `NotoSansJP-Bold.ttf` | Copyright 2014-2021 Adobe (http://www.adobe.com/), with Reserved Font Name 'Source' | `OFL-notosansjp.txt` |
| Shippori Mincho | `ShipporiMincho-Regular.ttf`, `ShipporiMincho-Bold.ttf` | Copyright 2021 The Shippori Mincho Project Authors (https://github.com/fontdasu/ShipporiMincho) | `OFL-shipporimincho.txt` |
| Zen Maru Gothic | `ZenMaruGothic-Regular.ttf`, `ZenMaruGothic-Bold.ttf` | Copyright 2021 The Zen Maru Gothic Project Authors (https://github.com/googlefonts/zen-marugothic) | `OFL-zenmarugothic.txt` |
| M PLUS Rounded 1c(PowerPoint 上の名前: Rounded Mplus 1c) | `MPLUSRounded1c-Regular.ttf`, `MPLUSRounded1c-Bold.ttf` | Copyright 2021 The M+ FONTS Project Authors (https://github.com/coz-m/MPLUS_FONTS) | `OFL-mplusrounded1c.txt` |
| Dela Gothic One | `DelaGothicOne-Regular.ttf` | Copyright 2020 The Dela Gothic Project Authors (https://github.com/syakuzen/DelaGothic) | `OFL-delagothicone.txt` |
| BIZ UDPGothic | `BIZUDPGothic-Regular.ttf`, `BIZUDPGothic-Bold.ttf` | Copyright 2022 The BIZ UDGothic Project Authors (https://github.com/googlefonts/morisawa-biz-ud-gothic) | `OFL-bizudpgothic.txt` |

出典(上流の表記): Noto Sans JP は https://github.com/google/fonts/blob/main/ofl/notosansjp/OFL.txt 、Zen Maru Gothic は https://github.com/google/fonts/blob/main/ofl/zenmarugothic/OFL.txt 、M PLUS Rounded 1c は https://github.com/coz-m/MPLUS_FONTS/blob/master/OFL.txt 、BIZ UDPGothic は https://github.com/google/fonts/blob/main/ofl/bizudpgothic/METADATA.pb です。Shippori Mincho と Dela Gothic One は、フォントファイル内と同梱ライセンスファイルの表記が一致しており、上流との照合は行っていません。

同梱ファイル側の注記:

- Noto Sans JP: 同梱 OFL は上流 OFL(https://github.com/google/fonts/blob/main/ofl/notosansjp/OFL.txt)と一致します。フォントファイル内は「(c) 2014-2021 Adobe ...」で、書き出しの書式のみ異なります(METADATA.pb と同じ書式)。
- Zen Maru Gothic: 同梱 OFL は上流 OFL(https://github.com/google/fonts/blob/main/ofl/zenmarugothic/OFL.txt)と一致します。フォントファイル内は「The Zen Maru Gothic Authors」(「Project」なし)です。
- M PLUS Rounded 1c: 同梱 OFL は上流 OFL(https://github.com/coz-m/MPLUS_FONTS/blob/master/OFL.txt)と一致します。フォントファイル内の「Copyright 2016 The Rounded M+ Project Authors.」は旧表記です。
- BIZ UDPGothic: フォントファイル内は上流(https://github.com/google/fonts/blob/main/ofl/bizudpgothic/METADATA.pb)と一致します。同梱 `OFL-bizudpgothic.txt` は URL 末尾が `morisawa-biz-ud-mincho` で、上流 OFL.txt 自体の誤記をそのまま含みます。

参照 URL(フォントファイル内の nameID 11 = 製作者 URL、nameID 14 = ライセンス URL。nameID 13 はいずれも OFL 1.1 の宣言文):

| 書体 | nameID 11 | nameID 14 |
|---|---|---|
| Noto Sans JP | http://www.adobe.com/type/ | http://scripts.sil.org/OFL |
| Shippori Mincho | http://fontdasu.com | https://scripts.sil.org/OFL |
| Zen Maru Gothic | https://positype.com | https://scripts.sil.org/OFL |
| M PLUS Rounded 1c | http://jikasei.me/ | http://scripts.sil.org/OFL |
| Dela Gothic One | twitter.com/artakana | https://scripts.sil.org/OFL |
| BIZ UDPGothic | http://www.morisawa.co.jp/ | https://scripts.sil.org/OFL |

注記:

- `fonts/README.md` によると、Noto Sans JP は配布元が可変フォント 1 本のみのため、Regular / Bold の静的フォントに切り出してあります。書体名は変えていません。
- Web プレビュー用の woff2(`web/static/fonts/`)は 11 ファイル(`*.subset.woff2`。`fonts/` の 11 個の TTF と 1 対 1)です。出自は `fonts/README.md` の記載(同じフォントを JIS X 0208 の範囲に絞って変換したもの)と `web/static/fonts.css` の参照によるもので、2026-12-02 に fontTools + brotli で 11 ファイルすべての name テーブル(nameID 0 著作権 / 1 ファミリー名 / 5 バージョン)を読み、対応する TTF と著作権表記(nameID 0)・バージョン(nameID 5)が一致することを確認しました(BIZ UDPゴシックとしっぽり明朝の Regular / Bold は、サブセット化で日本語のファミリー名(nameID 1)が省略されています)(`fonts/` の TTF から形式変換・サブセット化した物)。著作権表示は対応する TTF と同じものとして上表を参照してください。OFL は改変物(形式変換・サブセット)にも同じ OFL 1.1 を適用する旨を定めており、これらにも同じ OFL 1.1 が適用されます。
- woff2 のライセンス: woff2 には個別のライセンスファイルを置かず、配布 ZIP の `fonts/licenses/` にある各書体の OFL 全文(`OFL-*.txt`)を参照します。これは配布 ZIP に同梱されます(`make_dist.py` の `FONT_LICENSES`)。

## 2. mp4-muxer 5.2.2(`web/static/vendor/mp4-muxer-5.2.2.js`)

- ライセンス: MIT License(`web/static/vendor/LICENSE`)
- 著作権: Copyright (c) 2023 Vanilagy
- 配布元: npm パッケージ `mp4-muxer`(https://www.npmjs.com/package/mp4-muxer 、レジストリ上の 5.2.2 は license=MIT、author=Vanilagy)、GitHub https://github.com/Vanilagy/mp4-muxer 。2026-12-02 に確認し、上流 `LICENSE`(MIT、Copyright (c) 2023 Vanilagy)が `web/static/vendor/LICENSE` と全文一致することを確認しました。

ライセンス全文(`web/static/vendor/LICENSE` より):

> MIT License
>
> Copyright (c) 2023 Vanilagy
>
> Permission is hereby granted, free of charge, to any person obtaining a copy
> of this software and associated documentation files (the "Software"), to deal
> in the Software without restriction, including without limitation the rights
> to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
> copies of the Software, and to permit persons to whom the Software is
> furnished to do so, subject to the following conditions:
>
> The above copyright notice and this permission notice shall be included in all
> copies or substantial portions of the Software.
>
> THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
> IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
> FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
> AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
> LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
> OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
> SOFTWARE.

## 3. Python 依存(`requirements.txt`)

ライセンス名は、venv `/home/macha/venvs/slide-generator` のパッケージメタデータ(`importlib.metadata`)で確認しました。

| パッケージ | バージョン | ライセンス |
|---|---|---|
| python-pptx | 1.0.2 | MIT |
| lxml | 6.2.1 | BSD-3-Clause |
| Flask | 3.1.3 | BSD-3-Clause |
| Werkzeug | 3.1.9 | BSD-3-Clause |

各パッケージのライセンス全文は `licenses/python/<パッケージ名>.txt` に、各パッケージのメタデータ(`importlib.metadata` の LICENSE / license_files)からコピーしました(配布 ZIP にも同梱)。BSD の種別は全文の内容(条項数・"endorse" 条項の有無)で判定しました。

参考: 上記パッケージの依存として同じ venv にインストールされている推移依存(`requirements.txt` には記載なし)。

| パッケージ | バージョン | ライセンス |
|---|---|---|
| Pillow | 13.0.0 | MIT-CMU |
| XlsxWriter | 3.3.5 | BSD-2-Clause |
| Jinja2 | 3.1.6 | BSD-3-Clause(全文で確認) |
| MarkupSafe | 3.0.4 | BSD-3-Clause |
| itsdangerous | 2.2.0 | BSD-3-Clause(全文で確認) |
| click | 8.5.1 | BSD-3-Clause |
| blinker | 1.9.0 | MIT |
| typing_extensions | 4.16.0 | PSF-2.0 |

配布の形: 本製品は Python 依存を同梱せず、利用者が `requirements.txt` から `pip install` します。そのため依存の再配布は本製品では行いませんが、参考として上記の全文を `licenses/python/` に同梱しています。依存を同梱して配布する形に変える場合は、これらの全文と著作権表示を必ず付けてください。
