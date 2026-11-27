# slidekit

slidekit は、編集可能な PowerPoint 資料とブラウザーで閲覧する HTML 資料を Python で作成するライブラリである。どちらの形式でも図形、表、数式、画像を配置でき、配布用の資料と確認用画像をローカルで生成する。PowerPoint 資料では吹き出しも作成できる。
AI が作成、修正した生成コードも、slidekit は AI を呼び出さずに実行する。

**このツールを使い、よく理解していないまま自動生成したスライドで発表して詰められた報告を筆者は歓迎しています。**

## 導入

Python 3.12 以上が必要である。表示の確認に使用するソフトウェアは出力形式によって異なる。

- **PowerPoint 資料**の変換には Windows 版 PowerPoint を使用する。WSL で動作を確認している。既定の書体は Yu Gothic UI, Arial, Cambria Math である。文字寸法の計算に必要なフォントは、Windows のシステム用と利用者用のフォントフォルダーから自動で検索する。
- **HTML 資料**の静的検査は `layout` で実行できる。表示の計測、確認用画像と印刷用 PDF の生成には、導入済みの Chrome, Edge, Chromium のいずれかを使用する。

WSL では `pyproject.toml` のあるディレクトリで次のコマンドを実行する。

```sh
uv venv
source .venv/bin/activate
uv pip install -e '.[svg,bibliography]'
```

SVG 素材を使用する場合は `svg`、文献ファイルを使用する場合は `bibliography` が必要である。数式の計測に必要なパッケージは標準の依存関係に含まれる。
検証済みのバージョンを使用する場合はロックファイルから導入する。

```sh
uv pip install -r requirements-lock.txt
uv pip install --no-deps -e .
```

別のリポジトリで資料を作成する場合は、仮想環境を有効にするか、仮想環境内の `slidekit` を絶対パスで実行する。実行例は `/path/to/slidekit/.venv/bin/slidekit build --project src/deck.toml` である。
相対パス `../slidekit/.venv/bin/python -m slidekit` で起動すると、Python は実行のたびに `sys.prefix` に関する警告を 2 行出力する。
要約の「次の操作」には、今回の起動方法に合わせてコマンドが表示される。`slidekit`、絶対パス、`python -m slidekit` のいずれで起動した場合も、表示どおりに実行できる。

slidekit の配布物にはフォントファイルを含めない。HTML 資料に数式用の Noto Sans Math を同梱する場合は `slidekit fonts fetch --project deck.toml` で取得し、表示された設定をテーマに追加する。フォントは SIL Open Font License 1.1 で提供され、完成物にはフォントとライセンスファイルの両方が入る。[取得と同梱の手順](docs/usage.md#数式用フォントの取得と同梱)

## 使用例を生成する

| 使用例 | 内容 | 主な機能 |
|---|---|---|
| [binary_search](examples/binary_search/) | 二分探索の考え方 (4:3、13 枚) | 雛形、表紙と章扉の飾り、分岐図のグループと接続、表、内容から決める寸法、独立した数式、準備済みの図、警告の許容、文献一覧、章ごとの作成、互換画像 |
| [binary_search_html](examples/binary_search_html/) | 二分探索による挿入位置の計算 (HTML、6 ページ) | 状態を切り替える配列、直接記述した SVG、数式、比較表、コード、印刷用 PDF |

PPTX の使用例を初めて生成するときや実行環境を変更したときは、`slidekit doctor --project examples/binary_search/src/deck.toml` で PowerPoint とフォントを確認する。

```sh
slidekit layout --project examples/binary_search/src/deck.toml
slidekit build --project examples/binary_search/src/deck.toml
slidekit review status --project examples/binary_search/src/deck.toml
```

`layout` は配置と記述規則を数秒で検査する。`build` は PowerPoint で変換し、実行ごとに `examples/binary_search/src/out/runs/` に結果を保存する。要約には次に実行するコマンドが表示される。
PowerPoint の起動と終了を含む実測時間は 10.3 秒だった。[所要時間](docs/usage.md#生成の流れと所要時間)

## 資料を書く

資料ごとに `deck.toml` と `slides.py` を用意する。PowerPoint 資料では生成関数から `Deck` を返す。
資料は任意のディレクトリに配置できる。推奨する構成では、直下に完成物と README、`src/` に編集元と作業用ファイルを置く。[ディレクトリの構成](docs/usage.md#ディレクトリの構成)

```python
from slidekit import Deck, Math, Rect, Text
from slidekit.markup import parse


def build(context):
    deck = Deck(context)
    slide = deck.slide(id="intro", title="処理の概要", notes="対象と手順を説明します。")
    slide.text(
        id="premise",
        text=[Text("対象の件数を "), Math("n"), Text(" とする")],
        area=Rect(48, 100, 864, None),
    )
    slide.text(id="cost", text=parse(r"全体の計算量は $O(n \log n)$ である"), area=Rect(48, 160, 864, None))
    return deck
```

座標と文字サイズはポイント単位である。`Rect(48, 100, 864, None)` の高さは内容から決まる。`slide.stack()` を使用すると、要素を上から順に間隔を空けて置くことができる。
文字は既定で枠の幅に合わせて折り返し、`word_wrap=False` を指定した要素では折り返さない。文字は自動的に縮小されず、枠に収まらない箇所は診断で示される。
数式は PowerPoint で編集でき、PowerPoint 以外のソフト向けの互換画像も PowerPoint から作成できる。
互換画像を追加すると変換が 1 回増え、PPTX のサイズは数式を含む要素 1 個につき数 KB から数十 KB 増える。binary_search では 97 KB から 1.9 MB に増加した。[雛形と数式の互換画像](docs/usage.md#雛形と数式の互換画像)

HTML の資料は `deck.toml` に `format = "html"` を指定し、生成関数からページを持つ `Document` を返す。

```python
from slidekit.html import Document


def build(context):
    doc = Document(context)
    section = doc.section(id="range", title="探索範囲")
    section.text(id="definition", text="左端を含み、右端を含まない区間を使う。")
    return doc
```

## 確認と完成物

`build` は変更のないページの確認記録を前回の実行から引き継ぐ。`review status` で未確認の範囲を調べ、画像と本文を確認した範囲だけ `review record` に記録する。
`export` は最終検査を実行し、合格した実行の完成物を指定の保存先に反映する。
目視確認をあとで行う場合は、`export --unreviewed` で確認記録の不足だけを許容して反映できる。未確認の範囲は採用記録に残る。

## 文書

- [利用ガイド](docs/usage.md)：設定、作成 API、生成と確認の手順、実行環境、0.2 への移行、開発
- [設定と引数の一覧](docs/reference.md)：書式の引数、要素を作る関数、`deck.toml`、テーマ、記述規則、実行環境
- [診断の一覧](docs/diagnostics.md)：機械検査の判定条件と診断別の対処方法
- [数式の書き方](docs/math.md)：記法と対応する命令
- [資料を作成する手順](workflows/authoring.md)：AI または人が資料を作るときの作業規則
- [未解決の問題](docs/issues.md)
- [開発と資料作成の改善案](docs/improvements.md)

PDF の読み取りと画像化には pypdfium2 (PDFium) と pypdf を使用する。依存関係とそのライセンスは [開発と依存関係](docs/usage.md#開発と依存関係) にある。

## ライセンスと商標

slidekit 本体は [MIT ライセンス](LICENSE) で公開する。

Microsoft、PowerPoint、Windows は Microsoft Corporation の商標または登録商標である。
