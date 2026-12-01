---
name: slidekit
description: slidekit で日本語の技術資料を作成、修正、確認し、完成物に反映するための手順。PowerPoint 資料と HTML 資料の両方を対象とし、数式、図、表の配置、deck.toml と slides.py の編集、slidekit の layout, build, review, export の各コマンドを扱う。
---

# slidekit で資料を作る

資料の内容と配置は `slides.py` に記述する。`slidekit` は配布用の資料と確認用画像を生成する。PowerPoint 資料では文字の折り返しとはみ出しを予測し、Windows 版 PowerPoint で変換した PDF と照合する。

## 前提

- Python 3.12 以上を使用する。WSL では `source .venv/bin/activate` で slidekit の仮想環境を有効にしてからコマンドを実行する。
- 初回とフォント・PowerPoint・実行環境の設定を変更したときは `slidekit doctor --project <deck.toml>` で環境を確認する。
- PPTX の変換には Windows 版 PowerPoint が必要である。PowerPoint を使用する `build` と `doctor` は直列に実行し、利用者の PowerPoint や資料を閉じない。

## HTML 資料

数式用フォントを取得する `slidekit fonts fetch --project <deck.toml>` は利用者が取得を指示した場合だけ実行する。

`format = "html"` の資料の計測には導入済みの Chrome, Edge, Chromium のいずれかを使用する。

1. `layout` で静的検査を実行し、`build` で全ページの画像と印刷用 PDF を生成する。
2. `review status` に表示された未検査の範囲を優先してページの画像、本文、一覧画像を確認する。
3. `review record` に確認結果を記録し、`export` で HTML フォルダーと PDF を反映する。

HTML の表示方法は `standard` のみである。ページや一覧画像の照合に用いる値が一致すれば該当する確認記録を次の実行に引き継ぐ。

## 作業の流れ

確認の範囲、レビューの時期、README に記載する内容は [workflows/authoring.md](workflows/authoring.md) にしたがう。資料の内容の基準は `writing_ja/slide_guide_general.md` にある。

| 段階 | コマンド | 内容 |
|---|---|---|
| 1 | `slidekit layout --project P [--wraps]` | 編集ごとに配置と記述規則を検査する。表示ソフトやファイル出力を必要とせず、結果は数秒で表示される。`--wraps` を指定すると折り返し後の各行を確認できる |
| 2 | `slidekit build --draft --project P --slides SPEC` | 指定したページの表示確認用に下書きを生成する。互換画像は省略し、エラーがあれば変換前に停止する。下書きは確認記録と完成物の対象外である |
| 3 | `slidekit build --project P` | 全ページを生成し、変更のないページの確認記録を前回から引き継ぐ |
| 4 | `slidekit review status --project P` | 未確認の範囲と記録用のコマンドを表示する。未確認のページの比較画像は `review sheet` で生成できる |
| 5 | 画像と本文を確認し、`slidekit review record ...` を実行 | 実際に確認した範囲を記録する。残りの対象をすべて確認した場合は `--pending` で一括記録できる |
| 6 | `slidekit export --project P --build latest` | 最終検査に合格した実行の PPTX・PDF・ノートを完成物として保存する |

- `--unreviewed` は利用者が確認の省略を明示した場合に限り指定できる。反映後は要約に表示された未確認の範囲を利用者に報告する。
- `P` は `deck.toml` かそのディレクトリである。`SPEC` はページ番号 (`3`)、範囲 (`5-7`)、識別子 (`intro`) のカンマ区切り。
- 終了コードは成功が 0、品質上の未解決事項が 1、入力・環境・変換の失敗が 2 である。未解決事項にはエラーの診断、確認記録の不足、未対応の警告が含まれる。合否は要約の末尾に「結果: 合格（エラー 0、終了コード 0）」の形式で表示される。
- 許容した警告と生成時の参考情報は件数を表示する。一覧を確認する場合は `--verbose` を指定する。
- 結果をプログラムで処理する場合は `--json` を指定する。人が読む場合は通常の要約を使用する。
- 「次の操作」には起動方法に応じたコマンドが表示される。`slidekit`、絶対パス、`python -m slidekit` のいずれで起動した場合もそのまま実行できる。

### 確認と記録

- `build` は `<出力先>/runs/NNNN/` を作る。画像は `renders/powerpoint/standard/` の `contact-NNN.png` (一覧画像) と `slide-NNN.png`、互換表示は `renders/powerpoint/fallback/slide-NNN.png` にある。
- 一覧画像でページ順と全体の配置を見てから、`review status` が示す未確認のページの画像だけを開く。文字の欠け・はみ出し・重なり・数式・線の接続・表を確認する。
- `build` の要約の「前の実行 NNNN との比較」で変更のないページ、ページ番号だけが変わったページ、内容が変わったページを確認できる。新規ページや変更があったページは `review status` に従って画像を確認する。
- `slidekit review sheet --project P --build N` は未確認のページを前回の画像や互換表示の画像と横に並べ、差のある領域を赤い枠で示す。比較画像の保存先は `runs/NNNN/sheets/` である。表示の確認を記録する前に該当するページの画像を開いて確認する。
- 引き継がなかった確認の理由 (本文の変更・元資料の変更・表示環境の変更など) は `build` と `review status` の要約に出る。
- 確認を記録する際の `--build` には `latest` を使用できないため、確認した実行の番号を指定する。

```sh
slidekit review record --project P --build 4 --kind visual --variant all --slides all --reviewer "確認者" --note "全ページの文字・図表・数式を確認"
slidekit review record --project P --build 4 --kind overview --reviewer "確認者" --note "ページ順・全体の配置・文書情報を確認"
slidekit review record --project P --build 4 --kind content --slides all --reviewer "確認者" --note "依頼内容と本文・ノートを照合"
```

- 未確認をすべて見た後は `review status` の「次の操作」の先頭にある `slidekit review record --build N --pending --status-id s_… --reviewer "確認者" --note "…"` で表示・一覧画像・内容をまとめて記録できる (種類ごとの注記は `--note-visual`, `--note-overview`, `--note-content`)。記録の結果に残りの件数が出る。
- 画像を確認してから、`review status` が示すコマンドの `<確認者>` と `<確認した内容>` を実際の値に置き換える。画像を開くことができない場合は未確認のまま利用者に報告する。
- Claude Code の自動モードでは `review record` と `export` が権限の判定で拒否される場合がある。その場合は別の方法で実行を試みずに、利用者に許可の規則 (例: `Bash(<slidekit のパス> review record *)`) の追加を依頼する。許可の規則に一致させるため、コマンドは次のように記述する。
  - 変数、パイプ、`&&` を使用しない。
  - 1 回の実行に 1 つのコマンドだけを記述する。
- `export` が最終検査で止まったときは不足している確認のページと記録のコマンドが要約に出る。
- 意図した警告は資料のコードで `slide.allow_warning(...)` を宣言するか、`slidekit review accept --project P --build N --code CODE --slides SPEC --reviewer R --reason "理由"` で許容する。エラーは許容できない。

### 診断と画像の参照範囲

- 資料の作成にはこの手順を参照する。詳細が必要になったら関連文書の見出しから該当する節を選ぶ。
- 編集中は `layout` の診断を参照して修正する。画像は `build` で生成してから確認する。
- 折り返しの位置は `layout --wraps --slides <ページ>` の行の文字列で確かめる (文節の途中・ハイフンの後の折り返しに印が付く)。画像を開かずに判断できる。
- 文が幅に収まるかは `slidekit measure --project P --width 618 "文"` か `slide.measure()` で資料を作り直さずに確かめる。
- 見た目を確認するときは `build --draft --slides <直したページ>` にする。
- 確認では一覧画像の後に未確認のページだけを開く。`deck.json`, `layout.json` を丸ごと表示しない。

## 新しい資料

資料のディレクトリの直下に完成物と README、`src/` に編集元を置く。コマンドには `src/deck.toml` を渡す。

```text
seminar/
├── README.md
├── seminar.pptx・seminar.pdf・speaker_notes.md   export が書く完成物
└── src/
    ├── deck.toml・slides.py・theme.toml・rules.toml
    ├── brief.md        目的・対象者・必須事項（任意）
    ├── figures/        素材
    └── out/            実行ディレクトリ（build が作る）
```

```toml
# src/deck.toml
schema_version = 1
size = "16:9"            # 960×540 pt。"4:3" は 720×540 pt
theme = "theme.toml"     # 同梱の default に重ねる（任意）
rules = "rules.toml"     # 同梱の general に重ねる（任意）

[metadata]
title = "資料の題名"
author = "作成者名"            # 必須。匿名なら空文字列を明示する
last_modified_by = "作成者名"  # 必須

[deliverables]
pptx = "../seminar.pptx"
pdf = "../seminar.pdf"
notes = "../speaker_notes.md"
record = "deliverables.json"
```

- `theme.toml` に配色 `[colors]`、書体 `[fonts]`、余白 `[margins]`、書式の既定値 `[defaults]` と `[defaults.<種類>]`、役割 `[roles.<名前>]`、ページ種別 `[page_kinds.<種別>]` を指定する。基本の色名は `background`, `text`, `primary`, `accent`, `muted`, `line`, `surface` である。
- `rules.toml` の `require_notes = true` はノートを必須にし、`notes_style = "polite"` は文体をです・ます調に指定する。禁止文字は `forbidden_characters`、数式として記述すべき文字の判定は `[math_candidates]` に設定する。
- PPTX の雛形は `[template] path = "template.pptx"` で指定する。雛形からテーマとマスターを引き継ぎ、既存のページは除く。
- PowerPoint 以外のソフト向けに数式の互換画像を付ける場合は `[math] fallback = "required"` を指定する。既定値は `off` である。

## slides.py の書き方

座標と文字サイズは pt である。`Rect(x, y, w, h)` の幅か高さを `None` にすると内容から決まる。

```python
from slidekit import Deck, Math, Rect, Text, key_id
from slidekit.markup import parse


def build(context):
    deck = Deck(context)
    deck.slide(id="cover", kind="cover", title="二分探索の紹介", notes="二分探索の考え方を紹介します。")

    slide = deck.slide(id="idea", title="範囲を半分にする", notes="比較のたびに探す範囲を半分にします。")
    stack = slide.stack(slide.content, gap=16)  # 本文領域の上から順に積む
    stack.text(id="lead", text=parse(r"昇順の配列で、中央の値 $a_m$ と $x$ を比べる"))
    stack.equation(id="count", expression=r"\lfloor \log_2 n \rfloor + 1", place="center", width=360)
    left, right = stack.remaining.columns(2, gap=48)
    ask = slide.box(id="ask", area=Rect(left.x, left.y, left.w, None), text="中央と比べる",
                    shape="rounded_rectangle", align="center")
    done = slide.box(id="done", area=Rect(right.x, right.y, right.w, None),
                     text=[Text("範囲が空なら終了 "), Math("l = r")], align="center")
    slide.arrow(id="next", start=ask.anchor("right"), end=done.anchor("left"))  # PowerPoint の接続になる
    return deck
```

### 要素を作る関数

| 関数 | 必須の引数 | 主な任意の引数 |
|---|---|---|
| `deck.slide` | `id` | `kind` (`cover`, `section`, `content`, `references`, `blank`)、`title`, `notes`, `seconds`, `allow_roles`, `decorations` |
| `slide.text` | `id`, `text`, `area` | `role`、書式、`sources` |
| `slide.box` | `id`, `area` | `text`, `shape`, `role`, 書式、`tail_toward`。`shape` は `rectangle`, `rounded_rectangle`, `ellipse`, `diamond` から選ぶ。しっぽを向ける点は別の要素の `anchor()` または座標 `(x, y)` で指定する |
| `slide.equation` | `id`, `area`, `expression` | `align`、書式。数式だけなら独立した数式になる |
| `slide.line`, `slide.arrow` | `id`, `start`, `end` | `line_color`, `line_width_pt`, `dashed`。端は `(x, y)` か `要素.anchor(side, gap=0, at=0.5)` |
| `slide.image` | `id`, `path`, `area` | `fit` は `contain` または `cover`。PDF の `page` は必須で、ページ番号は 1 から始まる。PDF は PNG に変換するため、ベクター形式を保持する図には SVG と `vector=True` を使用する |
| `slide.table` | `id`, `rows`, `row_keys`, `column_keys`, `area` | `headers`, `column_widths`, `row_heights` (`"auto"` で内容から)、`column_styles`, `cell_styles`, `band_fills` |
| `slide.group` | `id` | `area`。戻り値の同じ名前の関数で子を作る (座標はまとまりの左上が原点、識別子は `まとまり/子`) |
| `slide.references` | `id` | `keys` (既定は出典の文献キー)。`inputs.bibliography` の `.bib` が必要である |
| `slide.stack` | `area` | 間隔は `gap`、避ける領域は `avoid` で指定する。`avoid` にはページ番号を避ける `"footer"` や `Rect` の列を指定できる。`text`, `box`, `equation`, `image`, `table` は `height`, `width`, `indent`, `place`, `gap` を受け取る。`take(h)`, `space(h)`, `remaining`, `cursor` で残りの領域や現在の位置を扱う。途中に要素を追加して再生成する場合も後続の要素の座標を手動で計算する必要はない |
| `slide.measure` | `text` | `kind`, `width`, `role`。要素を作らずに寸法 (`height`, `width`) と行 (`lines` の `text`, `width`) を求める |
| `slide.allow_warning` | `code`, `reason` | `element`, `related` (重なりの警告では `element` が必須) |

- 領域の計算: `slide.content` (本文領域)、`Rect` の `inset()`, `columns(n か重みの列, gap=)`, `rows()`, `translated()`, `right`, `bottom`, `center`, `align()`, `distribute()`。作った要素の `area` は数値になり、`move(dx, dy)` で動かすことができる。
- 識別子: 編集後も意味が変わらない名前を付ける。ページの中と表の中で重複させない。繰り返す要素の識別子には順番が変わっても同じ要素を指す `key_id("step", key)` を使用する。
- 描画順は作成順である。枠や背景を先に、文字を後に作る。

### 文字と書式

- 文章は文字列か `Text`, `Emphasis`, `Math` の断片の列で記述する。`parse(r"...")` を呼ぶ場合は `$…$` が数式、`**…**` が強調になる。脚注番号などの上付き文字には `Text("1", superscript=True)` を指定する。数式内の `^{1}` は直前の式の指数を表す。
- 和文で `phrase_wrap=True` を指定すると手動の改行を入れずに文節の境界で折り返すことができる。テーマの `[defaults]` にも指定できる。
- 文字は枠の幅に合わせて折り返す。文字は自動的に縮小されず、枠に収まらない場合は `text_overflow` が報告される。折り返しを無効にする要素には `word_wrap=False` を指定する。改行 `\n` は意味の区切りに入れる。
- 代表的な役割は `slide_title`, `heading` (24 pt), `body` (20 pt、既定), `note` (14 pt) である。各役割の最小文字サイズを下回るとエラーになる。小さい文字が必要な場合は最小値の低い役割をテーマで定義し、`restricted = true` と `allow_roles` で使用箇所を限定する。
- 主な書式の引数は `size_pt`, `color`, `bold`, `align`, `valign`, `line_spacing`, `padding_pt`, `fill`, `line_color`, `line_width_pt`, `dashed`, `corner_radius_pt` である。`align` は `left`, `center`, `right`, `justify` から、`valign` は `top`, `middle`, `bottom` から選ぶ。色はテーマの色名か 6 桁の 16 進数で指定する。`corner_radius_pt` は角丸の箱だけに適用し、同梱テーマの既定値は 6 である。
- 吹き出しを作成できるのは `slide.box` の `rectangle` と `rounded_rectangle` だけである。`tail_side` でしっぽの付く辺 (`left`, `right`, `top`, `bottom`) を指定し、`none` で役割の指定を取り消すことができる。付け根の位置 `tail_at` は 0 から 1 で、既定値は 0.5 である。幅 `tail_width_pt` の既定値は 10、長さ `tail_length_pt` の既定値は 8 である。
- `area` は吹き出し本体の範囲である。しっぽが相手に重なると `element_overlap` になるため、本体と相手の間を `tail_length_pt` 以上空けるか、`tail_toward` で相手を指定する。しっぽのある辺には線を接続しない。書式は役割にまとめて指定できる。
- 書式はテーマの `[defaults]` → `[defaults.<種類>]` → 役割 → `style=` の辞書 → キーワード引数の順に適用し、後の指定を優先する。

### 数式

- 記法は LaTeX に似ている。`$` で囲まず、式の中に改行を書かない。日本語は `\text{…}` の中に書く。`\text{…}` の中の `-` はハイフンとして書き出す (`\mathrm{delete}\text{-}\mathrm{min}`)。
- 普通の括弧は伸びない。伸ばすときは `\left(`, `\right)` で囲む。
- `/` は横書きの分数、`\frac{a}{b}` は上下の分数。`log`, `max` などは `\` がなくても立体の関数名になる。
- `equation()` は既定で折り返さない。文中の数式は途中で改行せず、式ごと次の行へ送る。
- 数式を含む要素は回転・反転できない。数式を含むまとまりは PowerPoint のグループにならない。

### 表の例

```python
slide.table(
    id="methods",
    headers=["方法", "最悪の比較回数"],
    rows=[["線形探索", Math("n")], ["二分探索", Math(r"\lfloor \log_2 n \rfloor + 1")]],
    row_keys=["linear", "binary"],
    column_keys=["method", "count"],
    area=Rect(slide.content.x, slide.content.y, None, None),
    column_widths="auto",
    row_heights="auto",
    column_styles={"count": {"align": "center"}},
)
```

セルの識別子は `表/行キー/列キー` (見出しの行キーは `_header`) で、戻り値の `cell(行キー, 列キー)` で取り出す。

## よく出る診断

| 診断 | 対処方法 |
|---|---|
| `text_overflow` (エラー) | 領域を広げるか文章を短くする。`Rect(x, y, w, None)` または `stack` で内容に合わせて高さを設定できる。幅の調整には要約の「1 行に収めるには内側の幅 N pt が要る」を参照する |
| `page_overflow` (エラー), `content_area_overflow` (警告) | `area` を修正する。本文は `slide.content` の中に置く |
| `layout_bounds_overflow` (エラー) | 高さを決めた `stack` に収まらない。領域を広げるか要素を減らす |
| `font_too_small` (エラー) | 文字サイズを上げるか、最小値の低い役割を使用する |
| `element_overlap` (警告) | 位置を修正する。意図した重なりは `anchor()` で接続するか `allow_warning` で宣言する |
| `text_padding_overlap` (警告) | 余白を小さくするか領域を広げる |
| `line_break` (警告) | 明示改行の位置を修正する (行頭に句読点・閉じ括弧が来ている) |
| `math_not_marked` (警告) | 本文の変数や数字を `Math` で書く。書誌など役割ごとに外すときはテーマの `[roles.<名前>] skip_checks = ["math_not_marked"]` |
| `notes_missing` (エラー) | ノートを書く |
| `pdf_line_count_mismatch` (警告) | 計測と PowerPoint で行数が違う。枠を広げるか改行を明示し、表示を確認する |
| `text_short_line`, `text_wrap_mid_phrase`, `text_wrap_hyphen` (参考) | 短い最後の行・文節の途中・ハイフンの後の折り返し。改行を明示するか `phrase_wrap=True` にするか、幅か文言を変える |
| `unknown_argument`, `invalid_style` (エラー) | 示された候補の名前に修正する |

`layout` と `build` の要約では診断を 1 件ずつ表示する。すべての診断の判定条件と対処方法は [診断の一覧](docs/diagnostics.md) を参照する。

## 詳しい文書

- [docs/usage.md](docs/usage.md): 設定、作成 API、文字の配置、表・線・まとまり、数式の互換画像、生成と確認の手順、実行環境
- [docs/reference.md](docs/reference.md): 書式の引数、要素を作る関数、`deck.toml`、テーマ、記述規則、`environment.toml` の全項目
- [docs/math.md](docs/math.md): 数式の記法と対応する命令の一覧
- [workflows/authoring.md](workflows/authoring.md): 資料を作るときの作業規則 (修正は原則 3 回まで、確認と報告の仕方)
- 使用例: [examples/binary_search](examples/binary_search/) (13 枚、雛形・分岐図・文献一覧など)
