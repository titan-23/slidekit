# 設定と引数の一覧

書式の引数と作成 API のほか、資料、テーマ、記述規則、実行環境の設定について、指定できる値と既定値を示す。表の項目は `tests/test_documents.py` で実装と照合する。定義のない名前や不正な値を指定するとエラーになり、似た名前がある場合は候補が表示される。
作成と確認の手順は [利用ガイド](usage.md)、診断ごとの対処方法は [診断の一覧](diagnostics.md)、数式の記法は [数式の書き方](math.md) を参照する。

## 書式の引数

書式は要素を作成する関数のキーワード引数か `style=` の辞書で指定する。テーマに既定値を設定する場合も、`[defaults]`, `[defaults.<種類>]`, 各役割に同じ名前で指定する。
「対象の要素」の `table_cell` は表の本文のセル、`table_header` は見出しのセルである。

| 引数 | 対象の要素 | 意味 | 値・単位 | 指定がないとき |
|---|---|---|---|---|
| `size_pt` | `text`, `box`, `equation`, `table_cell`, `table_header` | 文字サイズ | 正の数 (pt) | 役割の値 |
| `min_size_pt` | `text`, `box`, `equation`, `table_cell`, `table_header` | 最小文字サイズ。要素からは変更できず、役割と違う値はエラー (`minimum_override`) | 正の数 (pt) | 役割の値 |
| `color` | `text`, `box`, `equation`, `table_cell`, `table_header` | 文字の色 | 色の名前か 6 桁の 16 進数 | `text` |
| `emphasis_color` | `text`, `box`, `equation`, `table_cell`, `table_header` | `Emphasis` と `Math(..., emphasis=True)` の色 | 色 | `accent` |
| `bold` | `text`, `box`, `equation`, `table_cell`, `table_header` | 太字 | 真偽値 | `false` |
| `align` | `text`, `box`, `equation`, `table_cell`, `table_header` | 横の揃え | `left`, `center`, `right`, `justify` | `left` |
| `valign` | `text`, `box`, `equation`, `table_cell`, `table_header` | 縦の揃え | `top`, `middle`, `bottom` | `top` |
| `line_spacing` | `text`, `box`, `equation`, `table_cell`, `table_header` | 行間 (文字サイズの 1.2 倍を 1 とする倍率) | 正の数 | `1.15` |
| `line_spacing_pt` | `text`, `box`, `equation`, `table_cell`, `table_header` | 固定の行送り。指定すると `line_spacing` より優先する | 正の数 (pt) | なし |
| `padding_pt` | `text`, `box`, `equation`, `table_cell`, `table_header` | 枠と文字の間の余白 | 0 以上の数 (pt) か、`left`, `top`, `right`, `bottom` の一部を持つ辞書 | `0` (同梱テーマの `box` と表のセルは `6`) |
| `font_japanese` | `text`, `box`, `equation`, `table_cell`, `table_header` | 和文の書体 | 書体名 | テーマの `fonts.japanese` |
| `font_latin` | `text`, `box`, `equation`, `table_cell`, `table_header` | 欧文の書体 | 書体名 | テーマの `fonts.latin` |
| `font_math` | `text`, `box`, `equation`, `table_cell`, `table_header` | 数式の書体 (MATH 表が必要である) | 書体名 | テーマの `fonts.math` |
| `word_wrap` | `text`, `box`, `equation`, `table_cell`, `table_header` | 枠の幅で自動的に折り返すか | 真偽値 | `true` (同梱テーマの `equation` は `false`) |
| `phrase_wrap` | `text`, `box`, `equation`, `table_cell`, `table_header` | BudouX が判定した和文の文節の境界で折り返し、その位置に明示改行を出力する。文節自体が枠の内側より長い場合は文節内でも折り返す | 真偽値 | `false` |
| `fill` | `text`, `box`, `equation`, `table_cell`, `table_header` | 塗りの色。`"none"` と `None` は塗らない | 色か `"none"` | 塗らない (同梱テーマの `box` は `surface`、本文のセルは `background`、見出しは `surface`) |
| `line_color` | `text`, `box`, `equation`, `table_cell`, `table_header`, `line`, `arrow` | 枠線・線の色。文字枠では `"none"` と `None` は線なし | 色か `"none"` | 文字枠は線なし (同梱テーマの `box` と表のセルは `line`)、線と矢印は `color` |
| `line_width_pt` | `text`, `box`, `equation`, `table_cell`, `table_header`, `line`, `arrow` | 枠線・線の太さ | 0 以上の数 (pt) | `1` |
| `dashed` | `text`, `box`, `equation`, `table_cell`, `table_header`, `line`, `arrow` | 破線にする。文字枠は枠線の色があるときだけ適用される | 真偽値 | `false` |
| `corner_radius_pt` | `box` | 角丸の半径。`shape="rounded_rectangle"` だけに指定できる | 0 以上の数 (pt) | ライブラリは図形の既定 (短い辺の約 1/6)、同梱テーマは `6` |
| `tail_side` | `box` | 吹き出しのしっぽを付ける本体の辺。`shape` が `rectangle`, `rounded_rectangle` の図形だけに付く。`none` は役割で決めたしっぽを取り消す。`[defaults]`, `[defaults.<種類>]` には書くことができない | `left`, `right`, `top`, `bottom`, `none` | しっぽなし |
| `tail_at` | `box` | 辺の上での付け根の中心の位置 (上下の辺は左端 0〜右端 1、左右の辺は上端 0〜下端 1)。角丸の弧にかからない位置へ寄せる | 0 以上 1 以下の数 | `0.5` |
| `tail_width_pt` | `box` | しっぽの付け根の幅。辺の直線部分 (辺の長さから角丸の半径の 2 倍を除いた長さ) 以下にする | 正の数 (pt) | `10` |
| `tail_length_pt` | `box` | 本体の辺からしっぽの先端までの長さ | 正の数 (pt) | `8` |

書式はライブラリの既定値、テーマの `[defaults]`, `[defaults.<種類>]`、役割、要素の `style=`、キーワード引数の順に適用する。複数の箇所で同じ項目を指定した場合は、後の指定を優先する。
`[defaults.<種類>]` は、表の本文のセルでは `box` → `table_cell`、見出しのセルでは `box` → `table_cell` → `table_header`、矢印では `line` → `arrow` の順に重ねる。
`min_size_pt` には常に役割の値を使用する。値が `None` の場合は原則として優先順位の低い設定を引き継ぐ。例外として、文字枠を持つ要素の `fill` と `line_color` では `None` を `"none"` として扱う。
しっぽの項目 (`tail_side`, `tail_at`, `tail_width_pt`, `tail_length_pt`) は、しっぽが付く図形の書式だけに残り、ほかの要素と表のセルの書式からは除く。`tail_side` がないときは、ほかの 3 項目を使用しない ([吹き出し](usage.md#吹き出し))。
`padding_pt` の辞書は指定した辺だけを上書きし、指定しない辺は下の層の値を引き継ぐ。

表の書式の引数は `style=` またはキーワード引数で指定し、すべてのセルに適用する。画像とまとまりには書式の引数がない。[表](usage.md#表)

次の名前は書式の引数として指定できない。

- `z_index`。要素は作成順に描画する。
- `italic`, `shadow`, `autofit`, `shrink_to_fit`。文字の自動縮小には対応していない。
- `underline`, `link`。下線とリンクは文章の断片に指定する。
- `parent_id`。子要素はまとまりの戻り値から作成する。
- `font`, `font_family`。書体は `font_japanese` など用途別の名前で指定する。

## 要素の属性

要素の属性は書式とは別に指定する。表を含むまとまりで指定できる属性は `description` と `allow_roles` に限る。

| 属性 | 意味 | 値 |
|---|---|---|
| `description` | 代替テキスト (PowerPoint の説明) | 文字列 |
| `semantic` | 要素の意味。`background`, `decoration` を付けた要素は重なりの検査から外す | `background`, `decoration` |
| `rotation` | 時計回りの回転 | 角度 (度)。数式を含む要素には指定できない |
| `flip_h` | 左右の反転 | 真偽値。数式を含む要素には指定できない |
| `flip_v` | 上下の反転 | 真偽値。数式を含む要素には指定できない |
| `allow_roles` | 使用範囲を制限した役割のうち、この要素で許可する役割。まとまりへの指定は子孫にも適用する | 役割名の列 |

すべての要素は `id` (必須)、`role`, `sources` (出典。元資料の `document_id` か文献の `bib_key` を持つ辞書、またはその識別子の文字列、その列)、`style=` (書式の辞書) を受け付ける。

## 要素を作る関数

座標と寸法は pt である。`area` は `Rect(x, y, w, h)` か 4 つの数の列で、幅か高さの `None` は内容から決める ([寸法と配置を決める](usage.md#寸法と配置を決める))。

| 関数 | 必須の引数 | 任意の引数 | 戻り値 |
|---|---|---|---|
| `deck.slide` | `id` | `kind` (`cover`, `section`, `content`, `references`, `blank`、既定 `content`)、`title` (文字列・断片・断片の列。`None` は題名なし)、`notes` (`None` は空)、`seconds` (説明時間)、`title_role`, `title_area`, `title_style`, `decorations` (偽でページ種別の飾りを置かない)、`allow_roles` | ページ |
| `slide.text` | `id`, `text`, `area` | `role`、書式、属性、`sources` | 要素 |
| `slide.box` | `id`, `area` | `text`, `shape`, `role`, `tail_toward`, 書式、属性、`sources`。`shape` は `rectangle` (既定), `rounded_rectangle`, `ellipse`, `diamond` から選ぶ。`tail_toward` にはしっぽを向ける点を、同じページの別の要素の `anchor()` または `(x, y)` で指定する | 要素 |
| `slide.equation` | `id`, `area`, `expression` | `role` (既定はテーマの役割 `equation`)、書式、属性、`sources` | 要素 |
| `slide.line`, `slide.arrow` | `id`, `start`, `end` (`(x, y)` か要素の `anchor()`) | 線の書式、属性、`sources` | 要素 |
| `slide.image` | `id`, `path`, `area` | `fit`, `page`, `raster_scale`, `vector`, 属性、`sources`。`fit` は `contain` (既定) または `cover`。PDF では `page` に 1 から始まるページ番号を指定する | 要素 |
| `slide.table` | `id`, `rows`, `row_keys`, `column_keys`, `area` | [表](usage.md#表)の引数、書式 (すべてのセル。表全体の層) | `Table` |
| `slide.group` | `id` | `area` (既定は大きさ 0)、`role`, `pptx_group` (`None`, `True`, `False`)、`description`, `allow_roles`, `sources` | まとまり |
| `slide.references` | `id` | `keys` (既定は出典の文献キー)、`area` (既定は本文領域)、`formatter`, `gap_pt` (既定 8)、`role`, `pptx_group` (既定 `False`)、書式 | まとまり |
| `slide.stack` | `area` | `gap` の既定値は 12。`avoid` に `Rect` または `"footer"` を指定すると、その領域を避けて配置する。複数の領域は列で指定できる。`"footer"` はページ番号の領域を表す | 積み上げの補助 |
| `slide.measure` | `text` | `kind` (`text`, `box`, `equation`)、`width`, `role`, `shape`, `style`、書式 | `TextLayout` |
| `slide.allow_warning` | `code`, `reason` | `element`, `related` | なし |

まとまりの戻り値は `text`, `box`, `equation`, `image`, `line`, `arrow`, `table`, `group`, `references`, `stack`, `measure` を持ち、子をまとまりの左上を原点とする座標で作る。
子の識別子は「まとまりの識別子/子の識別子」となる。`stack` の `text`, `box`, `equation`, `image`, `table` は、`area` の代わりに `height`, `width`, `indent`, `place`, `gap` を受け取る。`place` には `left`, `center`, `right` を指定できる。
`image` の `raster_scale` は PDF・SVG を PNG にするときの配置寸法 1 pt あたりの画素数 (1 以上 16 以下) で、PDF・SVG の素材だけに指定できる。
`vector` を指定できるのは PDF と SVG の素材である。SVG には `True` を指定して元の SVG も埋め込める。PDF は PNG として埋め込むため、`True` を指定するとエラーになる。

`slidekit` は `Deck`, `Rect`, `Text`, `Emphasis`, `Math`, `Table`, `align`, `distribute`, `key_id` を公開する。`Table` は表を作成する関数の戻り値の型である。`parse` は `slidekit.markup` から読み込む。
断片の `Text`, `Emphasis` は `bold`, `color`, `size_pt`, `underline`, `link`, `superscript` (上付き)、`Math` は `bold`, `color`, `size_pt`, `emphasis` を受け取る ([文章の断片と記法](usage.md#文章の断片と記法))。
ページは `footer_area` (ページ番号の領域。番号を置かないページは `None`) を持つ。
生成関数が受け取る `context` (`Project`) は、`selection`, `selected()`, `bibliography`, `fonts`, `measure_text()`, `measure_math()` を持つ。
`Deck` は `slide()`, `cited_keys()`, `bibliography` を持つ。`cited_keys()` は出典の文献キーを初出順に返す。
要素は `id`, `area`, `anchor(side, gap=0, at=0.5)`, `measure()`, `move(dx, dy)` を持ち、`area` には新しい領域を代入できる。表の `Table` では、さらに `cell(行キー, 列キー)`, `row_keys`, `column_keys`, `column_widths`, `row_heights` を使用できる。
ページの本文領域は `content`、既定の役割は `default_role`、題名は `title` で参照する。

構築時に生成する `deck.json` では、しっぽのある図形 (吹き出し) にだけ次の項目を追加する。

| 項目 | 内容 |
|---|---|
| `actual_area` | しっぽまでを含む外接長方形 (枠線の太さは含めない)。`area` は本体のまま |
| `outside_parts` | 本体の外へ出る部分の列。吹き出しでは `{"part": "tail", "area": しっぽの 3 頂点の外接長方形}` の 1 つ |
| `tail` | しっぽの形状と向き。各項目を次の表に示す |

| `tail` の項目 | 内容 |
|---|---|
| `side` | しっぽの付く辺 |
| `at` | 角丸の弧を避けるよう調整した後の付け根の位置 |
| `width_pt`, `length_pt` | 付け根の幅としっぽの長さ。書式で省略した値には既定値を適用する |
| `points` | 付け根、先端、付け根の順に並ぶ 3 頂点。付け根の順序は左右の辺では上から下、上下の辺では左から右である |
| `tip_shift_pt` | `tail_toward` の点が付け根の正面にない場合に、辺に沿って先端をずらした量。左右の辺では下向き、上下の辺では右向きが正である。移動量が 0 の場合は省略する |
| `target` | `tail_toward` で指定した点。`anchor()` は接続先と同じ形式、座標は `{"point": [x, y]}` で記録する |

`actual_area` は画像と図形で意味が違う。

| 種類 | `actual_area` の意味 | 重なりの判定 |
|---|---|---|
| 画像 | `area` の内側の表示範囲 | `area` の代わりに使用する |
| 図形 (吹き出し) | 本体の `area` としっぽを含む範囲 | 本体は `area`、しっぽは `outside_parts` で個別に判定する |

## 資料の設定（deck.toml）

最上位の `format` で資料の形式を選ぶ。`"pptx"` (既定) は生成関数から `Deck` を返し、`"html"` は `Document` を返す。下表のうち HTML で使える項目は [HTML 資料](usage.md#html-資料) を参照する。

相対パスの基準は、その設定を記述した `deck.toml` のディレクトリである。

| 設定 | 値 | 既定値 | 内容 |
|---|---|---|---|
| `schema_version` | `1` | `1` | 設定の形式 |
| `extends` | `deck.toml` かそのディレクトリのパス | なし | 継承元の設定。`output_dir`, `deliverables` は引き継がない |
| `entrypoint` | `ファイル:関数` | `"slides.py:build"` | 生成関数 |
| `size` | `"16:9"`, `"4:3"`, `[幅, 高さ]` (pt) | `"16:9"` | ページ寸法。`16:9` は 960×540 pt、`4:3` は 720×540 pt |
| `theme` | 同梱の設定名かファイルのパス | `"default"` | テーマ。同梱の `default` に重ねる |
| `rules` | 同梱の設定名かファイルのパス | `"general"` | 記述規則。同梱の `general` に重ねる |
| `output_dir` | パス | `"out"` | 実行保存先 |
| `environment_override` | パス | なし | この資料だけの実行環境の設定。共通の設定に重ねる |
| `metadata.title` | 文字列 | 必須 | 題名 |
| `metadata.author` | 文字列 | 必須 | 作成者。匿名なら空文字列を明示する |
| `metadata.last_modified_by` | 文字列 | 必須 | PPTX の最終更新者。HTML では省略できる |
| `metadata.subject` | 文字列 | なし | 件名 |
| `metadata.keywords` | 文字列 | なし | キーワード |
| `metadata.comments` | 文字列 | なし | コメント |
| `metadata.category` | 文字列 | なし | 分類 |
| `metadata.content_status` | 文字列 | なし | 状態 |
| `metadata.identifier` | 文字列 | なし | 識別子 |
| `metadata.language` | 文字列 | なし | 言語 |
| `metadata.version` | 文字列 | なし | 版 |
| `inputs.read_roots` | パスの配列 | `["."]` | 作成 API が読む入力の範囲。継承したときは継承元の `deck.toml` のディレクトリも加わる |
| `inputs.python` | パスの配列 | `[]` | 任意。生成関数から読み込まれない Python ファイルを追跡するときに書く。入口と、構築の間に読み込まれた範囲内の Python ファイルは自動で追跡する |
| `inputs.documents` | `id`, `path` を必須とする表の配列。任意の `affects_content` の既定値は `true` | `[]` | 元資料。出典の `document_id` で参照する。`affects_content = false` の文書は参考資料とし、入力の変更判定 (`input_changed`) と内容の確認記録の照合から除く |
| `inputs.bibliography` | `.bib` のパスの配列 | `[]` | 文献ファイル。追加依存 `bibliography` が必要である |
| `inputs.asset_dirs` | パスの配列 | `[]` | 素材のディレクトリ |
| `math.fallback` | `required`, `off` | `"off"` | 数式の互換画像を付けるか ([雛形と数式の互換画像](usage.md#雛形と数式の互換画像)) |
| `math.fallback_scale` | 1 より大きく 8 以下の数 | `4` | 互換画像の倍率 (1 pt あたりの画素数) |
| `math.functions` | 英字だけの名前の配列 | `[]` | 資料に固有の関数名 (立体の関数名にする) |
| `images.raster_scale` | 1 以上 16 以下の数 | `2` | PDF・SVG を PNG にするときの 1 pt あたりの画素数 |
| `images.vector` | 真偽値 | `false` | SVG の素材を SVG でも埋め込む (拡大しても劣化しない)。PDF の素材には当てはめない |
| `deliverables.pptx` | パス | `"presentation.pptx"` | 完成物の PPTX |
| `deliverables.pdf` | パス | `"presentation.pdf"` | 完成物の PDF |
| `deliverables.notes` | パス | `"speaker_notes.md"` | 完成物の発表者ノート |
| `deliverables.record` | パス | `"deliverables.json"` | 採用記録 |
| `template.path` | PPTX のパス | なし | 雛形 |
| `template.layout_index` | 0 以上の整数 | `6` | 雛形の空白レイアウトの番号 (0 始まり) |
| `template.show_master_shapes` | 真偽値 | `false` | マスターの図形を表示する |

完成物の保存先は互いに重ならず、実行保存先の外にする。資料のディレクトリとその親は実行保存先にできない。

## テーマ

`theme` に指定した TOML は同梱のテーマ `default` に重ねる。表は再帰的に合成し、値と配列は資料の値で置き換える。

### テーマの表

| 項目 | 意味 | 値 | 同梱の既定値 |
|---|---|---|---|
| `schema_version` | 設定の形式 | `1` | `1` |
| `html.width_px` | HTML の本文の幅 | 正の数 (px) | `960` |
| `html.font_size_px` | 本文の文字サイズ | 正の数 (px) | `16` |
| `html.min_font_size_px` | 表示を計測するときの最小文字サイズ | 正の数 (px) | `11` |
| `html.line_height` | 行の高さ | 正の倍率 | `1.7` |
| `html.page_height_px` | ページの高さ。内容が収まらないページはエラーになる | 正の数 (px) | 枠の幅に対して 4:3 |
| `html.color_scheme` | 配色。`light` はテーマの `[colors]` を使用する。`dark` は `[colors]` にダークの配色を重ねる | `dark`, `light` | `dark` |
| `html.dark_colors.<色名>` | ダークの配色の色。同梱の値に重ねる。資料で追加した色名は、ここにもダーク用の値を指定する | 6 桁の 16 進数 | 背景 `121212`、枠の背景 `panel` `1B1F25`、文字 `E4E6EB` など |
| `html.fonts.body` | 本文の候補書体 (優先順) | 書体名の配列 | Yu Gothic UI、Hiragino Sans、Noto Sans CJK JP、sans-serif |
| `html.fonts.code` | コードの候補書体 (優先順) | 書体名の配列 | Consolas、Menlo、DejaVu Sans Mono、monospace |
| `html.fonts.math` | 数式の候補書体 (優先順) | 書体名の配列 | Cambria Math、STIX Two Math、Latin Modern Math、math |
| `html.subset_fonts` | 同梱する本文・コードのフォントを使用文字に絞る。数式用は常に全体を出力する | 真偽値 | `true` |
| `html.font_files.<用途>.regular` | 同梱し、候補の先頭に置く書体。用途は `body`, `code`, `math` | テーマからの相対パス | 同梱なし。用途を指定した場合は必須 |
| `html.font_files.<用途>.bold` | 本文・コードの太字 | テーマからの相対パス | なし |
| `html.font_files.<用途>.license` | 同梱する書体のライセンス文書 | テーマからの相対パス | 用途を指定した場合は必須 |
| `fonts.japanese` | 和文の書体 | 書体名 | `"Yu Gothic UI"` |
| `fonts.latin` | 欧文の書体 | 書体名 | `"Arial"` |
| `fonts.math` | 数式の書体 | MATH 表のある書体名 | `"Cambria Math"` |
| `colors.<名前>` | 色の名前。書式の色には名前か 16 進数を書くことができる。名前に `none` は使用できない | 6 桁の 16 進数 | `background`, `text`, `primary`, `accent`, `muted`, `line`, `surface` |
| `margins.left` | 本文領域の左の余白 | 0 以上の数 (pt) | `36` |
| `margins.right` | 本文領域の右の余白 | 0 以上の数 (pt) | `36` |
| `margins.top` | 本文領域の上の余白 (`blank` のページは `left` と同じ) | 0 以上の数 (pt) | `72` |
| `margins.bottom` | 本文領域の下の余白 | 0 以上の数 (pt) | `36` |
| `defaults.<書式>` | すべての要素の書式の既定値 | [書式の引数](#書式の引数) | `color`, `align`, `valign`, `line_spacing`, `padding_pt`, `line_width_pt` |
| `defaults.<種類>` | 種類ごとの既定値の表 (`text`, `box`, `equation`, `table_cell`, `table_header`, `line`, `arrow`) | 書式の表 | `box`, `table_cell`, `table_header`, `equation` |
| `roles.<名前>` | 文字の役割 | [役割の項目](#役割の項目) | `slide_title`, `cover_title`, `section_title`, `heading`, `body`, `note`, `references`, `equation` |
| `page_kinds.<種別>` | ページ種別の設定 (`cover`, `section`, `content`, `references`, `blank`) | [ページ種別の項目](#ページ種別の項目) | 各種別 |

### 役割の項目

役割には下の項目と [書式の引数](#書式の引数) のすべて (`fill`, `line_color`, `corner_radius_pt`, `tail_side` などを含む) を書くことができる。役割の書式のうち、その役割を使用する要素の種類が受け付ける書式だけが適用される。
しっぽの項目は、`shape` が `rectangle`, `rounded_rectangle` の図形だけに適用され、文字・楕円・ひし形・表のセルでは適用しない (エラーにもしない)。

| 項目 | 意味 | 値 |
|---|---|---|
| `size_pt` | 基本の文字サイズ。`inherits` で継承しない役割では必須 | 正の数 (pt) |
| `min_size_pt` | 最小文字サイズ。`inherits` で継承しない役割では必須 | 正の数 (pt) |
| `inherits` | 継承元の役割。継承元の項目に重ねる | 役割名 |
| `allowed_content` | 内容の種類を限る | `math` (数式だけ) か `text` (文字だけ) |
| `restricted` | 真なら、`allow_roles` で宣言した場所だけで使用できる | 真偽値 |
| `allowed_slide_ids` | 宣言がなくても使用を認めるページの識別子 | 識別子の配列 |
| `skip_checks` | この役割と継承先で省略する警告と参考の診断を指定する。たとえば、書誌の行では `math_not_marked` を省略できる。エラーは省略できない | 診断の識別子の配列 |

同梱の役割は `slide_title` (32 pt、最小 28)、`cover_title` (36 pt、最小 28)、`section_title` (48 pt、最小 36)、`heading` (24 pt、最小 20)、
`body` (20 pt、最小 18)、`note` (14 pt、最小 12)、`references` (`body` を継承、18 pt、最小 16)、`equation` (`body` を継承。役割を指定しない `equation()` が使う) である。

### ページ種別の項目

| 項目 | 意味 | 値 |
|---|---|---|
| `title_role` | 題名の役割 | 役割名 |
| `title_area` | 題名の領域 | ページに対する比 `[x, y, 幅, 高さ]` |
| `title_area_pt` | 題名の領域 (`title_area` より優先) | `[x, y, 幅, 高さ]` (pt) |
| `title_style` | 題名の書式 | 文字の書式の表 |
| `content_area` | 本文領域 (`slide.content`)。省略すると `margins` から決める | ページに対する比 |
| `content_area_pt` | 本文領域 (`content_area` より優先) | pt |
| `default_role` | 要素の既定の役割 | 役割名 (省略すると `body`) |
| `page_number` | ページ番号を置く | 真偽値 |
| `page_number_format` | ページ番号の書式。`{page}` をページ番号に、`{total}` を全体のページ数に置き換える (省略すると `"{page}"`。例：`"{page} / {total}"`) | `{page}` を含む文字列 |
| `footer_area_pt` | ページ番号の領域 (省略するとページの右下の幅 36 pt・高さ 20 pt) | pt |
| `footer_style` | ページ番号の書式 (役割は `note`、右揃え) | 文字の書式の表 |
| `background` | 背景の塗り (省略すると色 `background`)。`"none"` は背景の図形を作らない (雛形のマスターの図形を見せるときに使用する) | 色か `"none"` |
| `decorations` | ページ種別の飾り (`[[page_kinds.<種別>.decorations]]`) | [飾りの項目](#飾りの項目)の表の配列 |

### 飾りの項目

飾りは線・矢印か図形で、文字を置かない。描く順は背景の後、題名の前である。
書式は種類の既定 (`[defaults.<種類>]`) に重ね、役割の書式は重ねない。線・矢印には `line_color`, `line_width_pt`, `dashed`、図形にはさらに `fill` と `corner_radius_pt` を書くことができる。
飾りは場面で `_theme/decoration/<識別子>` の要素になり、`semantic` は `decoration` である。

| 項目 | 意味 | 値 |
|---|---|---|
| `kind` | 飾りの種類 | `line`, `arrow`, `box` |
| `id` | 飾りの識別子 (ページ種別の中で一意) | `/` と制御文字を含まない文字列 |
| `area` | 図形の領域 | ページに対する比 `[x, y, 幅, 高さ]` |
| `area_pt` | 図形の領域 (`area` とどちらか一方) | pt |
| `shape` | 図形の形 | `rectangle`, `rounded_rectangle`, `ellipse`, `diamond` |
| `start` | 線の始点 | ページに対する比 `[x, y]` |
| `end` | 線の終点 | ページに対する比 `[x, y]` |
| `start_pt` | 線の始点 (`start`, `end` の組とどちらか一方) | pt |
| `end_pt` | 線の終点 | pt |

## 記述規則

`rules` に指定した TOML を同梱の記述規則 `general` に重ねる。既定では句点やノートの文体に制限はなく、必要な制限を資料ごとの規則に記述する。

| 設定 | 既定値 | 内容 |
|---|---|---|
| `schema_version` | `1` | 設定の形式 |
| `forbidden_characters` | `[]` | 本文に使わない文字。1 項目に 1 文字を書く |
| `require_notes` | `false` | 真なら、全ページに発表者ノートを必須にする |
| `notes_style` | `"unrestricted"` | `"polite"` なら、です・ます調でないノートの文末を警告する |
| `math_candidates.enabled` | `false` | 真なら、数式として書くべき文字を警告する (`math_not_marked`) |
| `math_candidates.numbers` | `true` | 数字も候補にする |
| `math_candidates.variables` | `[]` | 候補に加える名前 (2 文字以上の変数名など) |
| `math_candidates.operations` | `[]` | 候補に加える操作名。扱いは `variables` と同じ |
| `math_candidates.exclude_patterns` | `[]` | 一致した部分を候補から外す正規表現 |
| `math_candidates.exclude_roles` | `[]` | 検査しない文字の役割 |
| `math_candidates.exclude_page_kinds` | `[]` | 検査しないページ種別 |

`math_candidates` は数式とリンクを除いた文字の中の、単独の英字 (全角を含む) と英字に数字・添字が続くもの (`n`, `n0`, `x_1`, `n²`)、
単独のギリシャ文字と `\alpha` のような数式の命令、`numbers` が真のときの数字、`variables`, `operations` に書いた名前を候補にする。
URL・DOI・arXiv の番号の中は候補にしない。題名は検査し、ページ番号と飾りは検査しない。年などは `exclude_patterns = ['\d{4}\s*年']` のように外す。

## 実行環境（environment.toml）

共通の設定の場所は、Linux と WSL では `~/.config/slidekit/environment.toml`、Windows では `%APPDATA%/slidekit/environment.toml` で、環境変数 `SLIDEKIT_ENVIRONMENT` で変更できる。
資料の `environment_override` の設定は共通の設定に重ねる。相対パスはその設定ファイルの場所を基準にする。

| 設定 | 値 | 既定値 | 内容 |
|---|---|---|---|
| `schema_version` | `1` | `1` | 設定の形式 |
| `jobs` | 1 以上の整数 | CPU の数と 8 の小さいほう | PowerPoint を使用しない処理 (ページ画像と互換画像の切り出し) の同時プロセス数。`--jobs` と環境変数 `SLIDEKIT_JOBS` が優先する |
| `font_directories` | フォルダーのパスの配列 | 自動で検索する | 指定時は一覧にあるフォルダーだけで既定の書体を検索する。空配列 `[]` を指定すると検索しない。[既定の書体の探し方](usage.md#既定の書体の探し方) |
| `fonts.<書体>.path` | フォントファイルのパス | 自動で探した結果 | 寸法の計算に使用するフォントファイル。書体名ごとの表に書く |
| `fonts.<書体>.index` | 0 以上の整数 | `0` | TTC の中の書体の番号 |
| `fonts.<書体>.bold_path` | フォントファイルのパス | 自動で探した結果 | 太字のフォントファイル。太字の文字を使用する書体では必須 |
| `fonts.<書体>.bold_index` | 0 以上の整数 | `0` | 太字の書体の番号 |
| `powerpoint.powershell` | 実行ファイル | `"powershell.exe"` | PowerShell |
| `powerpoint.timeout` | 正の秒数 | `90` | 1 回の変換の制限時間 |
| `powerpoint.wait_seconds` | 0 以上の秒数 | `600` | 別の変換が終わるのを待つ上限。`--wait` が優先する。`0` は待たない |

既定の書体の候補は Yu Gothic UI、Yu Gothic、Arial、Cambria Math、Calibri、Segoe UI、Meiryo、BIZ UDGothic である。テーマが使う書体のうち、`fonts` に指定がなく候補にあるものだけを探す。
候補にない書体は自動では探さないので、`fonts.<書体>.path` を指定する。

```toml
font_directories = ["/mnt/c/Windows/Fonts"]

[powerpoint]
timeout = 120
wait_seconds = 300

[fonts."Noto Sans JP"]
path = "fonts/NotoSansJP-Regular.ttf"
bold_path = "fonts/NotoSansJP-Bold.ttf"
```

## HTML のブラウザー設定と引数

使用するブラウザーは実行環境の設定の `[browser]` で `path` に指定する。相対パスの基準は設定ファイルのディレクトリである。指定した実行ファイルを優先し、省略時は `PATH` と OS 標準の配置先を検索する。WSL では `/mnt/c/Program Files/` などにある Windows 版の Chrome と Edge も検索対象になる。

```toml
[browser]
path = "/mnt/c/Program Files/Google/Chrome/Application/chrome.exe"
```

| コマンド・指定 | 動作 |
|---|---|
| `doctor --project P` | 実際の起動と計測、ブラウザーの場所・版と用途ごとの書体を確認する |
| `build --project P` | 静的検査、計測、画像と PDF の作成、生成記録の保存を行う |
| `--slides SPEC` | 番号・範囲・識別子で、診断と画像の対象にするページを選ぶ |
| `--draft` | 一覧画像と印刷用 PDF を省略する |
| `--stop-on-error` | 静的検査のエラーで、ブラウザーの起動前に停止する |
| `--wraps` | 自動で折り返した段落の行の文字列と幅を要約に加える |
| `--json` | 既存のコマンドと同じ形式で機械処理用の結果を出す |

HTML の `build` では `--keep-intermediate`, `--jobs`, `--wait` は使えない。ブラウザーが見つからないときの `build` と `doctor` の終了コードは 2 である。

HTML の `build --carry-from` は PPTX と同じく `auto`, `none`, `latest`、実行番号、実行のパスを受け付ける。

### 数式用フォントを取得するコマンド

`slidekit fonts fetch --project P [--font NAME] [--dir DIR]` は、フォントとライセンスの大きさと SHA-256 を検証してから保存する。

| 指定 | 内容 |
|---|---|
| `--project P` | HTML 資料の `deck.toml` またはそのディレクトリ。必須 |
| `--font NAME` | 既定値と使用できる名前は `noto-sans-math` (Noto Sans Math 3.000) |
| `--dir DIR` | 既定はテーマファイルと同じ場所の `fonts/`。テーマの指定がなければ `deck.toml` と同じ場所の `fonts/`。明示した相対パスは `deck.toml` から解決する。保存先は `inputs.read_roots` の範囲内で、実行保存先と完成物の保存先の外に置く |
| `--json` | 取得元、版、ライセンス、ファイルのパスと SHA-256、テーマに追加する TOML、終了コードを返す |

フォントとライセンスの両方が取得済みで検証値と一致する場合も、終了コードは 0 である。通信に失敗した場合は原因と手動で配置する手順を表示し、終了コード 2 を返す。

### HTML の完成物の保存先

`deck.toml` の `[deliverables]` に指定する。パスは資料のディレクトリを基準にする。

| 項目 | 既定値 | 内容 |
|---|---|---|
| `html` | `html` | 配布する HTML フォルダー。入力を含むフォルダーは指定できない |
| `pdf` | `document.pdf` | 印刷用 PDF |
| `record` | `deliverables.json` | 採用記録 |

## HTML の作成 API

HTML 資料の部品は `slidekit.html` から読み込む。各部品の戻り値は `Element` で、`str()` で HTML に変換できる。`section` の同名メソッドを呼ぶと部品を作成してそのページに追加する。要素の識別子は資料全体で一意にする。

| 関数 | 引数と戻り値 |
|---|---|
| `Document(context)` | 生成関数に渡された資料の設定で作る。`section(id=, title=, label=None, height="page", kind="content")` は新しいページを返す。`height="content"` を指定したページは、内容の高さまで伸びる。`kind="section"` を指定したページは章扉で、題を大きく中央に表示する |
| `document.add_css(path)`, `document.add_js(path)` | 資料のディレクトリを基準に CSS・通常の JavaScript ファイルを追加する |
| `section.add(element)` | 部品または `html()` の戻り値を追加し、その要素を返す |
| `html(text)`, `math(expression, display=False)` | 直接記述した HTML、または slidekit の記法から作る MathML |
| `@component` | HTML 文字列を返す資料側の関数を部品にする。編集元を記録し、収集可能な入力エラーを診断にする |
| `text(id=, text=, sources=())`, `note(id=, text=)` | 段落と補足。本文は文字列、断片、他の部品を受け取る |
| `list(id=, items=, ordered=False)` | 項目の列。番号付きにするには `ordered=True` |
| `equation(id=, expression=)` | 独立した数式 |
| `table(id=, headers=, rows=)` | 列の見出しと行の列。セルには断片や部品も使える |
| `code(id=, text=, line_numbers=True, highlight=())` | 行番号付きコード。強調する行は 1 始まり |
| `image(id=, path=, alt=None)` | 画像または SVG。装飾用の画像には空の代替テキストを指定する |
| `columns(id=, elements=, ratios=None)` | 要素を横に並べる。正の比率を列数だけ指定する。既定は等幅 |
| `section.references(id=, keys=None, formatter=None)` | 文献一覧。既定はそれまでに引用した順。書式を指定する関数は文献を受け取り、断片を返す |
| `document.bibliography`, `document.cited_keys()` | 文献キーから文献を引く辞書と、引用した順のキーの列。段落の `sources=[{"bib_key": "キー"}]` で引用する |
| `section.allow_warning(code, element=None, related=None, reason=)` | ページの警告を理由付きで許容する。対象は要素または識別子 |
| `generate(document)` | メモリー上の生成結果。パスからバイト列への対応を直接、または `files` で参照する。`locations` は識別子から編集元のファイルと行への対応、`issues` は静的検査の診断 |

`figures.SVG(width=, height=, alt=)` に図形を追加し、`element(id=None)` で SVG の要素を得る。座標は左上を原点とする。塗りと線の色にはテーマの色名を指定する。

| 関数 | 引数 |
|---|---|
| `rect`, `circle` | `rect(x, y, width, height, fill="surface", stroke="line")`, `circle(x, y, radius, fill="surface", stroke="line")` |
| `line`, `arrow` | `(x1, y1, x2, y2, color=...)`。既定の色は線が `line`、矢印が `primary` |
| `label` | `(x, y, text, color="text")` |
| `figures.array` | `(id=, values=, states=(), mode="switch", alt=None)`。`ArrayState(range=(開始, 終了), marks={"名前": 位置})` で半開区間と印を指定する |
| `figures.board` | `(id=, rows=, alt=None)`。同じ列数の行を並べる |
| `figures.graph` | `(id=, positions=, edges=, alt=None)`。頂点名から座標への辞書と、辺の端点の組を渡す |
| `figures.tree` | `(id=, root=, children=, alt=None)`。親から子の列への辞書を渡す |
| `figures.states` | `(id=, elements=, mode="switch")`。切り替えは `switch`、並べて表示する場合は `row` |

配列、盤面、グラフ、木で `alt` を省略すると、配列の値・範囲・印、盤面の寸法、頂点と辺、親子関係など、渡されたデータから代替テキストを作る。
