# 二分探索の考え方

二分探索の考え方と比較回数を解説する PowerPoint の使用例である。画面比率は 4:3、全 13 ページで、説明時間は合計 7 分 35 秒を想定している。
構成、用語、文、書式は [スライド作成のガイド](../../writing_ja/slide_guide_general.md) と [日本語の基準](../../writing_ja/japanese_style_guide.md) にしたがう。
`[math] fallback = "required"` を指定し、数式を含むすべての要素に互換画像を付ける。

## ページと機能

| ページ | 識別子 | 示す機能 |
|---|---|---|
| 1 表紙 | `cover` | 雛形 (`template.pptx`)、表紙、題名の下の線 |
| 2 二分探索の入力と結果 | `overview` | `Emphasis` で初出の用語を強調する。表 `result` の `column_styles` で項目名の列の書式を指定する。要点の 1 行は役割 `takeaway` と `word_wrap=False` で 1 行に収める |
| 3 章扉 | `idea` | `theme.toml` の `[[page_kinds.section.decorations]]` に、章扉で共通して使用するひし形 2 個と線を定義する |
| 4 比較による探索範囲の更新 | `branching` | `parse()` で文中に数式を記述する。定義の枠と手順の箱に `padding_pt` の辞書で辺ごとの余白を設定する。まとまり `decision` のひし形と箱を `anchor(..., gap=6)` の矢印で接続する |
| 5 探索範囲の推移の例 | `trace` | 前のページの内容を確認する枠 (役割 `recall`)。見出しにも数式を含む表 `values` に `header_style` を適用する。計算結果から状態図 `states` を作成し、`key_id()` で識別子を付ける。半開区間 `[0,\,8)` では数字間のカンマを数の一部として扱うため、`\,` でカンマの後に空白を入れる |
| 6 繰り返しの間に成り立つ条件 | `invariant` | `Rect.columns()`, `distribute()`, `align()`, `slide.measure()` による配置、辺の上の位置を指定した矢印 (`anchor("top", at=0, gap=4)`) |
| 7 考え方のまとめ | `idea_summary` | 項目名 (役割 `item`) と、本編と同じ文の再掲 |
| 8 章扉 | `cost` | 3 ページ目と同じ飾り |
| 9 最悪の比較回数の式 | `recurrence` | `slide.stack()` で文と式を縦に配置する。役割 `equation` の揃えを上書きし、`equation()` の左揃えと中央揃えを示す。式には `\left\lfloor … \right\rfloor` を使用し、出典に文献キーを指定する |
| 10 要素数に対する増加 | `growth` | SVG の図に `vector=True`、代替テキスト、出典 `figure_script` を指定する。ページの `allow_roles` で役割 `chart_label` を許可する。線の名前と値のラベルを線の終わりに添え、図との重なりは `slide.allow_warning()` で許容する |
| 11 線形探索との比較 | `comparison` | 枠線と数式を含む表 `methods` に `column_styles`, `row_styles`, `math_role` を適用する |
| 12 比較回数のまとめ | `cost_summary` | 7 ページ目と同じ形のまとめ |
| 13 参考文献 | `references` | `slide.references()` で `.bib` から文献一覧を作成する。`math_candidates.exclude_page_kinds` で文献のページを数式候補の検査から除外する |

`decision`, `states` は数式を含まないため、PowerPoint でグループ単位の選択と移動ができる。
数式を含むまとまりでは子要素が個別の図形として出力される。4 ページ目と 5 ページ目ではグループを維持するため、条件式と更新式をまとまりの外に配置した。

`slides.py` は章ごとに生成関数を定義する。`CHAPTERS` と `context.selected()` で選択対象のページを含む章を特定し、その章だけを生成する。
`--slides` で担当するページを指定すると、編集中のほかの章に誤りがあっても、自分の章を検査、生成できる。

## 部品の役割

枠と色の役割は 1 つずつに固定している。色と役割は `src/theme.toml`、部品を作成する関数は `src/slides.py` にある。

| 部品 | 役割 | 関数 |
|---|---|---|
| 淡い緑の枠 | 定義 | `definition()` |
| 灰色の箱 | そのページが説明する手順 | `steps_box()` |
| 薄い水色の枠 | 前のページの定義、記号、結論の確認 | `recall()` |
| 赤の太字 | 要点の 1 行と初出の用語 | `takeaway()`, `Emphasis` |
| 青緑の太字 | 項目名 | `item()` |

図の橙色は、比較する中央の位置だけに使用する。

## 用語と記号

| 用語・記号 | 意味 | 出所 | 初出のページ |
|---|---|---|---|
| 二分探索 | 中央の値との比較で、探索範囲を半分にする探索方法 | Knuth、Cormen ほか | 2 |
| 昇順の配列 $a_0, \ldots, a_{n-1}$、添字 $i$ | 値を小さい順に並べた配列と、値の位置 | 同上 | 2 |
| 探索値 $x$ | 位置を求める対象の値 | HTML の使用例と同じ語 | 2 |
| 要素数 $n$ | 配列の値の個数 | 同上 | 2 |
| 探索範囲 $[l, r)$、左端 $l$、右端 $r$ | 探索値との大小が確定していない添字の範囲。左端を含み、右端を含まない | Knuth の区間の扱い | 4 |
| 中央の添字 $m$ | $\lfloor (l + r) / 2 \rfloor$ | 同上 | 4 |
| 最悪の比較回数 $T(n)$ | 要素数 $n$ の探索範囲が空になるまでの比較回数の最大値 | Cormen ほか | 9 |
| 線形探索 | 先頭から順に比較する探索方法 | 同上 | 10 |

## ページの一覧

| ページ | 題 | 伝えること (1 文) | 図 |
|---|---|---|---|
| 1 | 二分探索の考え方 | — | — |
| 2 | 二分探索の入力と結果 | 昇順の配列から探索値以上の最初の値の位置を、最悪 $\lfloor \log_2 n \rfloor + 1$ 回の比較で求める | 入力、出力、比較回数の表 |
| 3 | 考え方 | — | — |
| 4 | 考え方：比較による探索範囲の更新 | 中央の値と探索値を比較し、結果に応じて探索範囲の一方の端を更新する | 分岐の図 |
| 5 | 考え方：探索範囲の推移の例 | 8 個の値から 13 を探すと、3 回の比較で探索範囲が空になり、位置 5 が求まる | 値の表と探索範囲の推移 |
| 6 | 考え方：繰り返しの間に成り立つ条件 | 探索範囲の左はすべて探索値未満、右はすべて探索値以上なので、終了時の $l$ が答えになる | 3 つの区間の図 |
| 7 | 考え方：まとめ | 主張、探索範囲、手順、成り立つ条件を本編と同じ文で示す | — |
| 8 | 比較回数 | — | — |
| 9 | 比較回数：最悪の比較回数の式 | 1 回の比較で要素数が半分以下になるので、最悪の比較回数は $\lfloor \log_2 n \rfloor + 1$ 回である | 漸化式と解 |
| 10 | 比較回数：要素数に対する増加 | 要素数が 64 のとき、線形探索の 64 回に対して二分探索は 7 回である | 比較回数のグラフ |
| 11 | 比較回数：線形探索との比較 | 配列がソート済みであれば、最悪の比較回数は要素数の対数で済む | 比較の表 |
| 12 | 比較回数：まとめ | 主張、定義、式、線形探索との比較を本編と同じ文で示す | — |
| 13 | 参考文献 | — | — |

## 例の照合

5 ページ目の例は、配列 `[2, 3, 5, 7, 11, 13, 17, 19]` と探索値 13 である。各比較を手で計算し、図と表が `slides.py` の `trace()` の結果と一致することを確認した。

| 探索範囲 | 中央の添字 | 比較 | 更新 |
|---|---|---|---|
| [0, 8) | (0 + 8) // 2 = 4 | 11 < 13 | $l$ を 5 にする |
| [5, 8) | (5 + 8) // 2 = 6 | 17 ≥ 13 | $r$ を 6 にする |
| [5, 6) | (5 + 6) // 2 = 5 | 13 ≥ 13 | $r$ を 5 にする |
| [5, 5) | — | — | 終了。求める位置は 5 |

式の値も計算で確認した。$\lfloor \log_2 10^6 \rfloor + 1 = 20$、$\lfloor \log_2 64 \rfloor + 1 = 7$ である。要素数が 2 倍になると $\lfloor \log_2 2n \rfloor + 1 = \lfloor \log_2 n \rfloor + 2$ で、増加は 1 回である。

文献で確認した範囲は公開の書誌情報に限る。探索の方法と漸化式には Knuth の文献キーを、漸化式の解と線形探索との比較には Cormen ほかの文献キーを指定した。

## ファイル

資料の直下に完成物と README を、`src/` に編集元と作業用ファイルを配置する。[ディレクトリの構成](../../docs/usage.md#ディレクトリの構成)

| ファイル | 内容 |
|---|---|
| `binary_search.pptx`, `binary_search.pdf`, `speaker_notes.md` | 確認を終えて反映した完成物 (`slidekit export` の出力) |
| `src/deck.toml`, `src/theme.toml`, `src/rules.toml` | 資料の設定、テーマ、記述規則 |
| `src/brief.md` | 資料の目的と要件。一覧画像の確認時に依頼内容と資料を照合する |
| `src/slides.py` | 生成コード |
| `src/references.bib` | 書誌情報 2 件 |
| `src/make_template.py`, `src/template.pptx` | 雛形を作るスクリプトと、その出力 |
| `src/make_figure.py`, `src/figures/comparisons.svg` | 図を作るスクリプトと、その出力 |
| `src/deliverables.json` | 採用記録 |

作成者・最終更新者・雛形の作成者は、すべて `slidekit example` である。

## 雛形と図の再生成

雛形と図は同梱している。再生成する場合は `pyproject.toml` のあるディレクトリで次のコマンドを実行する。
出力には日時など実行ごとに変化する情報を含めない。同じ版の python-pptx と fontTools、同じ書体を使用すれば、同じ内容のファイルを生成できる。
図の目盛りの数字には DejaVu Sans の字形の輪郭を使用する。フォントのパスは `/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf` である。

```sh
python examples/binary_search/src/make_template.py
python examples/binary_search/src/make_figure.py
```

雛形は python-pptx に同梱の既定の雛形を基にし、テーマの名前・配色・フォントだけを変えて、見本のページを 1 枚入れている。
slidekit は雛形のテーマ・マスター・レイアウトを引き継ぎ、雛形のページは外す。
図は線形探索の `n` と二分探索の `⌊log2 n⌋ + 1` を計算して描く。図中の文字は目盛りの数字だけで、SVG に字形の輪郭を記録する。これにより、閲覧環境の書体が異なっても字形は変わらず、PDF の文字検査では目盛りの数字をスライドの本文として抽出しない。
軸名と線の名前はスライドの文字で置き、線の終わりに添えるラベルの位置は `make_figure.plot_point()` で求める。

## 生成と確認

各コマンドは要約を出し、最後に次の操作を示す。結果をプログラムで処理する場合は `--json` を付ける。

```sh
# 配置と記述規則だけを検査する（PowerPoint を使わず、ファイルを書かない）
slidekit layout --project examples/binary_search/src/deck.toml
# 自分の章だけを検査する（選んだページを含む章だけを作る）
slidekit layout --project examples/binary_search/src/deck.toml --slides trace
# 下書き（互換画像を省く）で表示を確かめ、直し終えたら通常の生成を行う
slidekit build --draft --project examples/binary_search/src/deck.toml
slidekit build --project examples/binary_search/src/deck.toml
# 残っている確認と、記録のコマンドの形を示す
slidekit review status --project examples/binary_search/src/deck.toml
```

機械検査の結果はエラー 0 件、警告 2 件である。どちらも 10 ページ目の意図した重なりで、資料側の `slide.allow_warning()` で許容している。
診断には宣言の理由と場所が記録される。この 2 件は確認記録を追加せずに最終検査を通過する。`review status` と `check --final` の要約で件数を確認できる。
`layout` と `build` の要約では「警告 2 件、うち宣言で許容 2 件」と示し、警告の行の末尾に「（宣言で許容）」を付ける。

ページの画像を開き、確認した範囲を `slidekit review record` に記録する。数式には互換画像があるため、標準表示と互換表示 (`--variant fallback`) の両方を確認する。`review status` が完了になったら `slidekit export` で直下の完成物に反映する。
`build` は前回の確認記録を自動で引き継ぐ。引き継ぎを無効にするには `--carry-from none` を指定する。
資料の作成から反映までの手順は [作成手順](../../workflows/authoring.md)、コマンドと記録の詳細は [利用ガイド](../../docs/usage.md) を参照する。
