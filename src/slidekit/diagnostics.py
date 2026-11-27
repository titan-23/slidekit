"""診断の表。識別子ごとに重大度・区分・判定・直し方と、確認の証拠に入れる範囲を持つ。

`docs/diagnostics.md` の表はこの表から作る（`python -m slidekit.diagnostics --write docs/diagnostics.md`）。
診断を出す処理を加えるときは、識別子をこの表に登録してから文書を作り直す。
このモジュールは標準ライブラリだけに依存する（要約・検査・確認記録から軽く読み込むため）。
"""

from __future__ import annotations

import argparse
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
import re
import sys
from types import MappingProxyType

# 文書の区分。診断の scope（検査の段階）とは別の分類で、並びは文書の節の順である。
CATEGORIES: dict[str, str] = {
    "input": "入力",
    "layout": "配置",
    "writing": "記述規則",
    "html": "HTML の静的検査",
    "pptx": "PPTX の検査",
    "pdf": "PDF の検査",
    "build": "生成の失敗",
    "check": "整合検査・最終検査",
}
SEVERITIES: dict[str, str] = {"error": "エラー", "warning": "警告", "info": "参考"}
EVIDENCE_ELEMENTS = frozenset({"all", "content"})
EVIDENCE_PAGE_VALUES = frozenset({"size", "notes", "content_area"})
START_MARKER = "<!-- slidekit:diagnostics:start -->"
END_MARKER = "<!-- slidekit:diagnostics:end -->"
_CODE = re.compile(r"[a-z][a-z0-9_]*")


@dataclass(frozen=True)
class EvidenceScope:
    """警告の証拠に入れるもの。既定は 0.1 と同じ広い範囲（記述規則の全体・フォント・要素の全体・寸法とノート）である。

    許容できるのは警告だけなので、範囲を狭めるのは警告の種類だけにする。
    """

    rules: tuple[str, ...] | None = None  # 記述規則の最上位の項目。None は全体
    roles: bool = False  # 要素の役割の定義（テーマ）を入れる
    fonts: bool = True  # 計測に使ったフォントの一覧を入れる
    element: str = "all"  # "all" は要素の全体、"content" は kind・content・role・semantic だけ
    page: tuple[str, ...] = ("size", "notes")  # 入れるページの値
    pair: bool = False  # 二つの要素の組の診断か（宣言の照合に使う）
    version: int = 1  # 判定の方法を変えたら上げる

    def __post_init__(self) -> None:
        if self.rules is not None and (
            not isinstance(self.rules, tuple) or not all(isinstance(name, str) and name for name in self.rules)
        ):
            raise ValueError(f"証拠の rules は None か項目名のタプルにする: {self.rules!r}")
        if self.element not in EVIDENCE_ELEMENTS:
            raise ValueError(f"証拠の element は all か content にする: {self.element!r}")
        if not isinstance(self.page, tuple) or not set(self.page) <= EVIDENCE_PAGE_VALUES:
            raise ValueError(f"証拠の page は size・notes・content_area のタプルにする: {self.page!r}")
        for name in ("roles", "fonts", "pair"):
            if not isinstance(getattr(self, name), bool):
                raise ValueError(f"証拠の {name} は真偽値にする")
        if isinstance(self.version, bool) or not isinstance(self.version, int) or self.version < 1:
            raise ValueError(f"証拠の version は 1 以上の整数にする: {self.version!r}")


@dataclass(frozen=True)
class DiagnosticSpec:
    """診断の種類ごとの定義。summary は判定（である調の句）、fix は直し方である。"""

    severity: str
    category: str
    summary: str
    fix: str
    evidence: EvidenceScope = EvidenceScope()

    def __post_init__(self) -> None:
        if self.severity not in SEVERITIES:
            raise ValueError(f"診断の重大度は error・warning・info のどれかにする: {self.severity!r}")
        if self.category not in CATEGORIES:
            raise ValueError(f"診断の区分が不正である: {self.category!r}")
        for name in ("summary", "fix"):
            value = getattr(self, name)
            if not isinstance(value, str) or not value.strip() or "\n" in value:
                raise ValueError(f"診断の {name} は 1 行の文字列にする")
        if not isinstance(self.evidence, EvidenceScope):
            raise ValueError("診断の evidence は EvidenceScope にする")


def _registry(entries: Iterable[tuple[str, DiagnosticSpec]]) -> Mapping[str, DiagnosticSpec]:
    table: dict[str, DiagnosticSpec] = {}
    for code, spec in entries:
        if not _CODE.fullmatch(code):
            raise ValueError(f"診断の識別子は英小文字・数字・_ にする: {code!r}")
        if code in table:
            raise ValueError(f"診断の識別子が重複している: {code}")
        table[code] = spec
    return MappingProxyType(table)


# 警告の証拠の範囲（範囲を決めていない種類は EvidenceScope() の広い範囲になる）。
# PDF の警告のページの値は、validate_pdf に渡すページの表示の証拠を使うので、ここでは入れない。
_PDF_WARNING = EvidenceScope(rules=(), fonts=False, element="all", page=())

DIAGNOSTICS: Mapping[str, DiagnosticSpec] = _registry(
    [
        (
            "html_overflow",
            DiagnosticSpec("error", "html", "要素が本文の幅を超えている", "幅か横スクロールの指定を修正する"),
        ),
        (
            "html_page_overflow",
            DiagnosticSpec(
                "error",
                "html",
                "内容がページの高さを超えている",
                "内容を減らすかページを分ける。全ページの高さはテーマの page_height_px で、"
                "そのページだけ内容の高さにする場合は document.section() の height で指定する",
            ),
        ),
        (
            "html_text_clipped",
            DiagnosticSpec("error", "html", "文字が枠で切れている", "文字の配置、枠の寸法、SVG の表示範囲を修正する"),
        ),
        (
            "html_text_overlap",
            DiagnosticSpec(
                "warning",
                "html",
                "別の要素の文字が重なっている",
                "文字の位置や間隔を修正する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_small_text",
            DiagnosticSpec(
                "warning",
                "html",
                "表示上の文字が小さい",
                "文字サイズと拡大縮小の指定を修正する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_low_contrast",
            DiagnosticSpec(
                "warning",
                "html",
                "文字と背景のコントラスト比が低い",
                "文字色か背景色を修正する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_asset_failed",
            DiagnosticSpec("error", "html", "素材か書体を読み込めない", "参照する素材や書体を確認する"),
        ),
        (
            "html_script_error",
            DiagnosticSpec("error", "html", "JavaScript の実行に失敗した", "エラーが発生したスクリプトを修正する"),
        ),
        ("html_external_request", DiagnosticSpec("error", "html", "外部への通信を試みた", "資料内の素材を参照する")),
        (
            "html_font_unavailable",
            DiagnosticSpec(
                "warning",
                "html",
                "候補の書体が PC にない",
                "利用可能な候補を追加するか書体を同梱する。数式用の書体は `slidekit fonts fetch --project P` で取得できる",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_print_split",
            DiagnosticSpec(
                "warning",
                "html",
                "図表やコードが用紙に収まらない",
                "図表を分割するか高さを調整する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_unchecked",
            DiagnosticSpec("info", "html", "画像の中や動的な表示に未検査の範囲がある", "対象を画像と完成物で確認する"),
        ),
        # HTML の静的検査
        (
            "html_duplicate_id",
            DiagnosticSpec("error", "html", "資料内で識別子が重複している", "ページと要素の id を一意にする"),
        ),
        (
            "html_broken_link",
            DiagnosticSpec("error", "html", "ページ内リンクの参照先がない", "href の識別子を修正する"),
        ),
        (
            "html_missing_asset",
            DiagnosticSpec(
                "error", "html", "素材が存在しないか参照範囲外にある", "パスと inputs.read_roots を確認する"
            ),
        ),
        (
            "html_external_resource",
            DiagnosticSpec("error", "html", "HTML または CSS が外部の素材を読み込む", "ローカルの素材として同梱する"),
        ),
        (
            "html_unsupported_script",
            DiagnosticSpec("error", "html", "ES モジュールを使用している", "通常のスクリプトを同梱する"),
        ),
        (
            "html_invalid_markup",
            DiagnosticSpec(
                "error", "html", "HTML の構造または状態の指定が不正である", "表示された編集元のタグと属性を修正する"
            ),
        ),
        (
            "html_font_missing",
            DiagnosticSpec(
                "error",
                "html",
                "指定したフォントかライセンスを読み込めない",
                "テーマの html.font_files と参照範囲を確認する",
            ),
        ),
        (
            "html_missing_glyph",
            DiagnosticSpec(
                "warning",
                "html",
                "同梱するフォントに本文・コード・数式で使用する文字がない",
                "該当する文字を含むフォントを指定する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        (
            "html_missing_alt",
            DiagnosticSpec(
                "warning",
                "html",
                "画像または図に代替テキストがない",
                "alt、aria-label、SVG の title などで内容を説明する",
                EvidenceScope(rules=(), fonts=False, page=()),
            ),
        ),
        # 入力
        (
            "invalid_page_size",
            DiagnosticSpec("error", "input", "ページ寸法が正の有限値でない", "`deck.toml` の `size` を修正する"),
        ),
        (
            "invalid_slide_id",
            DiagnosticSpec(
                "error",
                "input",
                "ページの識別子が文字列でないか、空であるか、`/`・制御文字・予約した接頭辞 `_theme` を含むか、ほかのページと重複している",
                "ページの `id` を、規則に合う一意の名前にする",
            ),
        ),
        (
            "invalid_element_id",
            DiagnosticSpec(
                "error",
                "input",
                "要素の識別子 (`key_id` のキーと表の行キー・列キーを含む) が文字列でないか、空であるか、`/`・制御文字・予約した接頭辞 `_theme` を含むか、同じページか同じ表で重複している。表の行キー `_header` は見出し行のために予約している",
                "要素の `id` とキーを、規則に合う一意の名前にする",
            ),
        ),
        ("unknown_element", DiagnosticSpec("error", "input", "要素の種類が未対応である", "公開 API で要素を作る")),
        (
            "parent_missing",
            DiagnosticSpec("error", "input", "親の `group` を参照できない", "親の `group` を同じページに作る"),
        ),
        ("parent_cycle", DiagnosticSpec("error", "input", "親子関係が循環している", "`group` の入れ子を修正する")),
        (
            "invalid_geometry",
            DiagnosticSpec(
                "error",
                "input",
                "座標・寸法・線の端点・回転・反転の値が不正である (有限でない、負、幅か高さが 0、線の両端が同じ、型の誤り)。または、寸法が内容から決まらない (縦横比の分からない画像、内容のない文字、線・まとまり・題名の領域、内容から決める寸法を使用する `Rect` の操作) か、`stack` と表の寸法 (幅・高さ・間隔・`indent`、列幅・行の高さとその数) が不正である",
                "`area`, `start`, `end` を修正する。内容から決まらない寸法は数値で指定する。`stack` と表は、メッセージの寸法を修正する",
            ),
        ),
        (
            "connection_missing",
            DiagnosticSpec(
                "error",
                "input",
                "線の接続先の要素を参照できない (`anchor()` の要素が線と別のページにある)",
                "`anchor()` の元の要素を同じページに置く",
            ),
        ),
        (
            "invalid_anchor",
            DiagnosticSpec(
                "error",
                "input",
                "`anchor()` の辺・間隔・位置が不正である (`center` に `gap`, `at` を指定した場合を含む) か、領域のないまとまりに接続している",
                "`side`, `gap`, `at` を修正するか、接続先のまとまりに領域を与える",
            ),
        ),
        (
            "math_transform",
            DiagnosticSpec(
                "error",
                "input",
                "数式を含む要素か、その親が回転・反転している。PPTX の検査でも同じ識別子を使用する",
                "数式を含む要素と親の回転・反転を外す",
            ),
        ),
        (
            "unknown_argument",
            DiagnosticSpec(
                "error",
                "input",
                "要素を作る関数の引数か書式の辞書 (`style=` など) に、未知の名前がある",
                "メッセージの候補の名前に修正する",
            ),
        ),
        (
            "unsupported_argument",
            DiagnosticSpec(
                "error",
                "input",
                "その種類の要素が受け付けない引数か書式がある (`z_index`、線と `stack` の要素の `area`、`equation` の `text`、まとまりの回転・反転など)",
                "引数を外し、メッセージの代わりの方法を使用する",
            ),
        ),
        (
            "invalid_style",
            DiagnosticSpec(
                "error",
                "input",
                '書式の値が不正である（型、範囲、余白の辺、`"none"` の誤用など）',
                "メッセージの書式名と値を修正する",
            ),
        ),
        (
            "undefined_color",
            DiagnosticSpec(
                "error",
                "input",
                "書式の色の名前がテーマの `colors` にない",
                "テーマの `colors` に色を定義するか、6 桁の 16 進数で指定する",
            ),
        ),
        (
            "invalid_fragment",
            DiagnosticSpec(
                "error",
                "input",
                "文章の断片が不正である (文字列でない値、空の数式、タブなどの制御文字、断片の書式の型)",
                "断片の文字と書式を修正する。改行は `\\n` だけを使用する",
            ),
        ),
        (
            "invalid_link",
            DiagnosticSpec(
                "error",
                "input",
                "断片のリンクが `https://`, `http://`, `mailto:` で始まらないか、空白を含む",
                "リンク先の URL を修正する",
            ),
        ),
        (
            "invalid_markup",
            DiagnosticSpec(
                "error",
                "input",
                "`markup.parse()` に渡した記法か引数が不正である (`$`, `**` が閉じていない、空の数式・強調、数式の中の改行、文字列・真偽値でない引数)",
                "メッセージの位置の記号を閉じるか、`\\$`, `\\*` と書く。引数は文字列と真偽値で渡す",
            ),
        ),
        (
            "invalid_table_key",
            DiagnosticSpec(
                "error",
                "input",
                "表の役割・書式の指定か `cell()` に、存在しない行キー・列キーがある (`row_styles` の `_header` を含む)",
                "メッセージの候補のキーに修正する。見出し行の書式は `header_style` で指定する",
            ),
        ),
        ("asset_missing", DiagnosticSpec("error", "input", "画像ファイルを参照できない", "`path` を修正する")),
        (
            "image_fit",
            DiagnosticSpec("error", "input", "画像の `fit` が `contain`, `cover` 以外である", "`fit` を修正する"),
        ),
        (
            "invalid_image_option",
            DiagnosticSpec(
                "error",
                "input",
                "画像の `raster_scale`, `vector` の値が不正であるか、PDF・SVG 以外の素材に指定しているか、"
                "PDF の素材に `vector=True` を指定している",
                "値を修正するか、PDF・SVG の素材だけに指定する。PDF の図を劣化させずに置くなら SVG に変換して使う",
            ),
        ),
        (
            "unknown_role",
            DiagnosticSpec(
                "error",
                "input",
                "文字の役割 (`allow_roles` で宣言した役割を含む) がテーマにない",
                "テーマに役割を定義するか、既存の役割を使用する",
            ),
        ),
        (
            "role_usage",
            DiagnosticSpec(
                "error",
                "input",
                "使用範囲を制限した役割を、許可されていない箇所で使用している。または、数式専用の役割に通常の文字が、文字専用の役割に数式がある",
                "`allow_roles` で宣言するか、内容に合う役割を使用する",
            ),
        ),
        (
            "minimum_override",
            DiagnosticSpec(
                "error", "input", "要素で役割の最小文字サイズを下げようとしている", "最小値の低い役割をテーマに定義する"
            ),
        ),
        (
            "font_glyph_missing",
            DiagnosticSpec(
                "error",
                "input",
                "和文と欧文のどちらのフォントにも、必要な字形がない",
                "字形のあるフォントを指定するか、文字を変える",
            ),
        ),
        (
            "text_measurement_failed",
            DiagnosticSpec(
                "error",
                "input",
                "文字か数式の寸法を計算できない",
                "観測値に示された理由を確認し、数式やフォントの指定を修正する",
            ),
        ),
        (
            "math_syntax_error",
            DiagnosticSpec(
                "error",
                "input",
                "数式の記法が間違っている (未対応の命令、閉じていない括弧など)",
                "観測値に示された位置と助言を参照して数式を修正する。対応する命令は [数式の書き方](math.md) を参照する",
            ),
        ),
        (
            "source_missing",
            DiagnosticSpec(
                "error",
                "input",
                "出典の `document_id`, `bib_key` を参照できない",
                "`inputs.documents`, `inputs.bibliography` に加えるか、識別子を修正する",
            ),
        ),
        (
            "invalid_reference",
            DiagnosticSpec(
                "error",
                "input",
                "文献ファイルの項目か、文献一覧・出典の文献キーが不正である (解析できない項目、重複したキー・項目、未対応の LaTeX 命令、エスケープしていない `%`、未定義のキーなど)",
                "メッセージの文献ファイルの項目か文献キーを修正する",
            ),
        ),
        (
            "invalid_selection",
            DiagnosticSpec(
                "error",
                "input",
                "`layout`, `build` の `--slides` に、範囲外のページ番号か、ないページの識別子がある (書式の誤りは処理を始める前に引数の誤りにする)",
                "メッセージに表示された候補を確認し、 `--slides` の指定を修正する",
            ),
        ),
        (
            "input_error",
            DiagnosticSpec(
                "error",
                "input",
                "資料の入力が不正である (ほかの識別子に当たらない誤り)",
                "メッセージと観測値の `location` を確認して編集元を修正する",
            ),
        ),
        (
            "allow_warning_unused",
            DiagnosticSpec("info", "input", "許容の宣言に対応する警告がない", "宣言を消すか、要素の識別子を修正する"),
        ),
        # 配置
        (
            "page_overflow",
            DiagnosticSpec(
                "error", "layout", "要素 (線は線幅と矢印の先を含む) がページの外へはみ出している", "`area` を修正する"
            ),
        ),
        (
            "content_area_overflow",
            DiagnosticSpec(
                "warning",
                "layout",
                "要素が本文領域 (`slide.content`) からはみ出している。まとまりと、テーマが置く要素は除く",
                "`slide.content` の中に置く。意図した配置なら許容する",
                EvidenceScope(rules=(), fonts=False, element="all", page=("size", "content_area")),
            ),
        ),
        (
            "layout_bounds_overflow",
            DiagnosticSpec(
                "error",
                "layout",
                "高さを数値で指定した `stack` で、積み上げた要素か `stack.take` で受け取った領域が、積み上げる領域を超えている",
                "領域を広げるか、要素や間隔を減らす",
            ),
        ),
        (
            "font_too_small",
            DiagnosticSpec(
                "error",
                "layout",
                "文字サイズ (断片の大きさを含む) が役割の最小値より小さい",
                "文字サイズを上げるか、最小値の低い役割を使用する",
            ),
        ),
        (
            "text_overflow",
            DiagnosticSpec(
                "error",
                "layout",
                "文字のインクが、図形の文字領域 (余白を含む) から許容幅 (線か塗りのある枠は 0.5 pt、ない枠は 1.5 pt) を超えてはみ出している。または、折り返す要素で、途中に分ける位置のない部分 (長い語・数式) が余白を除いた幅より長い (PowerPoint は長い語を語の途中で改行し、数式は改行しない。インクがはみ出さなくても報告する)",
                "領域を広げるか、文章を短くする。長い語や数式は短くするか分ける。高さを内容から決めるには `Rect(x, y, w, None)` を使用する",
            ),
        ),
        (
            "text_padding_overlap",
            DiagnosticSpec(
                "warning",
                "layout",
                "文字のインクが、余白のある辺で余白に入り込んでいる (入り込みが 1 pt とその辺の余白の 25 % の大きい方を超える)。`text_overflow` に当たる要素には出さない",
                "余白を小さくするか、領域を広げる。意図した配置なら許容する",
                EvidenceScope(rules=(), fonts=True, element="all", page=("size",)),
            ),
        ),
        (
            "text_wrap_near_limit",
            DiagnosticSpec(
                "info",
                "layout",
                "折り返しの位置が幅の限界に近く、PowerPoint の行数が計測と変わるおそれがある",
                "幅を広げるか、改行を明示する。行数は生成後の PDF の検査で確かめる",
            ),
        ),
        (
            "text_short_line",
            DiagnosticSpec(
                "info",
                "layout",
                "自動で折り返した段落の最後の行が、2 文字以下か内側の幅の 2 割未満である",
                "改行を明示するか、幅か文言を変えて行の長さをそろえる。行の文字列は `slidekit layout --wraps` で見る",
            ),
        ),
        (
            "text_wrap_mid_phrase",
            DiagnosticSpec(
                "info",
                "layout",
                "和文の文節の途中 (BudouX の日本語のモデルで判定した文節の境以外) で、自動で折り返している",
                "文節の境に改行を明示するか、幅か文言を変える。意図した折り返しなら対応は要らない",
            ),
        ),
        (
            "text_wrap_hyphen",
            DiagnosticSpec(
                "info",
                "layout",
                "欧文の語のハイフンの後で、自動で折り返している (PowerPoint はハイフンの後で改行する)",
                "語の前で改行を明示するか、幅を広げる",
            ),
        ),
        (
            "text_occluded",
            DiagnosticSpec(
                "error",
                "layout",
                "後に描く不透明な要素 (塗りのある箱か画像) が、文章のある要素の領域全体を覆っている",
                "要素の作成順か位置を修正する",
            ),
        ),
        (
            "element_overlap",
            DiagnosticSpec(
                "warning",
                "layout",
                "要素どうしが重なっている。箱の内側の要素 (先に描いた箱の文章と重ならないものと、塗りも文章もない箱の中のもの)、まとまりとその子孫、線どうし、接続した線と接続先、端が辺に接する線、背景と飾りは除く",
                "位置を修正する。意図した重なりなら `anchor()` で接続するか、`slide.allow_warning()` で宣言するか、理由を付けて許容する",
                EvidenceScope(rules=(), fonts=False, element="all", page=("size",), pair=True),
            ),
        ),
        # 記述規則
        (
            "notes_missing",
            DiagnosticSpec("error", "writing", "`require_notes` が真で、発表者ノートが空である", "ノートを書く"),
        ),
        (
            "notes_style",
            DiagnosticSpec(
                "warning",
                "writing",
                '`notes_style = "polite"` で、です・ます調でない文末がある（ひらがなで終わる文。括弧書き・引用・名詞止めは除く）',
                "文末を修正する。意図した文なら `slide.allow_warning()` で宣言するか、許容する",
                EvidenceScope(rules=("notes_style",), fonts=False, page=("notes",)),
            ),
        ),
        (
            "forbidden_character",
            DiagnosticSpec("error", "writing", "`forbidden_characters` の文字が本文にある", "その文字を除く"),
        ),
        (
            "math_not_marked",
            DiagnosticSpec(
                "warning",
                "writing",
                "`math_candidates` の候補 (英字と添字、数字、ギリシャ文字、数式の命令、指定した名前) が通常の文字にある。URL・DOI・arXiv の番号とリンクの中は除く",
                "`Math` で書く。数式でなければ `exclude_patterns`, `exclude_roles`, `exclude_page_kinds` で外すか、許容する",
                EvidenceScope(rules=("math_candidates",), fonts=False, element="content", page=()),
            ),
        ),
        (
            "line_break",
            DiagnosticSpec(
                "warning",
                "writing",
                "明示改行の直後の行頭に置かない文字 (閉じ括弧、句読点、小書きの仮名、長音、後置の単位記号など) か、直前の行末に置かない文字 (開き括弧、前置の通貨記号) がある。数式は 1 文字として扱い、中点で始まる行と自動折り返しは対象外",
                "改行の位置を修正する",
                EvidenceScope(rules=(), fonts=False, element="content", page=()),
            ),
        ),
        # PPTX の検査
        (
            "package_duplicate",
            DiagnosticSpec(
                "error", "pptx", "PPTX 内に同じ名前の部品が重複している", "再生成する。続く場合は雛形を確かめる"
            ),
        ),
        (
            "invalid_xml",
            DiagnosticSpec("error", "pptx", "PPTX 内の XML を解釈できない", "再生成する。続く場合は雛形を確かめる"),
        ),
        (
            "relationship_missing",
            DiagnosticSpec(
                "error", "pptx", "図形などが、存在しない関係を参照している", "再生成する。続く場合は雛形を確かめる"
            ),
        ),
        (
            "package_reference_missing",
            DiagnosticSpec("error", "pptx", "関係の参照先の部品がない", "再生成する。続く場合は雛形を確かめる"),
        ),
        (
            "metadata_mismatch",
            DiagnosticSpec(
                "error", "pptx", "文書情報が `deck.toml` の `metadata` と一致しない", "`metadata` を確かめて再生成する"
            ),
        ),
        ("presentation_missing", DiagnosticSpec("error", "pptx", "PPTX に資料本体がない", "再生成する")),
        (
            "page_size_mismatch",
            DiagnosticSpec("error", "pptx", "PPTX のページ寸法が指定と違う", "雛形と `size` を確かめる"),
        ),
        ("slide_count_mismatch", DiagnosticSpec("error", "pptx", "PPTX のページ数が違う", "再生成する")),
        ("slide_missing", DiagnosticSpec("error", "pptx", "PPTX のページを読み込むことができない", "再生成する")),
        ("slide_order_mismatch", DiagnosticSpec("error", "pptx", "PPTX のページの識別子か順序が違う", "再生成する")),
        (
            "element_id_duplicate",
            DiagnosticSpec("error", "pptx", "PPTX 内で要素の名前が重複している", "要素の識別子を確かめて再生成する"),
        ),
        ("element_missing", DiagnosticSpec("error", "pptx", "PPTX 内に要素がない", "再生成する")),
        (
            "geometry_mismatch",
            DiagnosticSpec("error", "pptx", "PPTX の図形の位置か寸法が、指定と 0.1 pt を超えて違う", "再生成する"),
        ),
        (
            "text_mismatch",
            DiagnosticSpec("error", "pptx", "PPTX の通常の文字か明示改行 (`a:br`) の数が編集元と違う", "再生成する"),
        ),
        (
            "automatic_text_adjustment",
            DiagnosticSpec(
                "error",
                "pptx",
                "文字枠に `a:noAutofit` がなく、PowerPoint が文字を自動で縮小・調整しうる",
                "再生成する",
            ),
        ),
        (
            "text_wrap_mismatch",
            DiagnosticSpec(
                "error", "pptx", "文字枠の折り返しの設定 (`wrap`) が編集元の `word_wrap` と一致しない", "再生成する"
            ),
        ),
        (
            "font_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "PPTX の通常文字について、区切りの数や文字列、区切りごとの太字、下線、色、フォントのいずれかが出力規則と一致しない。"
                "計測時に書体を決定した区切りでは、欧文と和文の両方にその書体を指定する必要がある",
                "フォントの指定を確認して再生成する",
            ),
        ),
        (
            "font_size_mismatch",
            DiagnosticSpec(
                "error", "pptx", "PPTX の文字サイズ (明示改行の大きさを含む) が、要素か断片の指定と違う", "再生成する"
            ),
        ),
        (
            "editable_math_missing",
            DiagnosticSpec("error", "pptx", "編集可能な数式 (`m:oMath`) の数が、編集元の数式の数と違う", "再生成する"),
        ),
        (
            "math_content_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "数式の構造か書式 (断片の大きさ・色・太字を含む) が編集元と違うか、期待する数式を作成できない",
                "再生成する",
            ),
        ),
        (
            "math_layout_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "数式の配置と段落構成が出力規則と一致しない。独立した数式と文中の数式の区別、`m:jc` の揃え、中央揃えの補正も判定対象である",
                "再生成する",
            ),
        ),
        (
            "math_grouped",
            DiagnosticSpec(
                "error", "pptx", "数式が PowerPoint のグループの中にあり、互換画像を作成できない", "再生成する"
            ),
        ),
        (
            "math_fallback_missing",
            DiagnosticSpec("error", "pptx", "必要な数式の互換画像がない", "`math.fallback` を確かめて再生成する"),
        ),
        (
            "group_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "`pptx_group` が真のまとまりに対応する PowerPoint のグループがないか、子孫の図形が所属すべき直近のグループに含まれていない。"
                "編集元と異なる入れ子、恒等変換以外の座標変換、出力対象外または編集元に存在しないまとまりに対応するグループも該当する",
                "再生成する",
            ),
        ),
        (
            "connection_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "線の端の PPTX の接続 (接続先と接続点) が、`anchor()` から決めた接続と一致しない。接続しない端に接続がある場合を含む",
                "再生成する",
            ),
        ),
        (
            "line_style_mismatch",
            DiagnosticSpec(
                "error",
                "pptx",
                "線・矢印と、枠線のある箱・文字・数式の要素で、破線か実線かが編集元の `dashed` と一致しない",
                "再生成する",
            ),
        ),
        (
            "image_vector_missing",
            DiagnosticSpec("error", "pptx", "SVG でも埋め込む画像に、SVG の部品か参照がない", "再生成する"),
        ),
        (
            "fallback_crop_clipped",
            DiagnosticSpec(
                "warning",
                "pptx",
                "数式の描画が互換画像の切り出し範囲を超え、超過部分が互換表示で欠ける。切り出し範囲はページ内かつ数式の枠の外側 16 pt までである。"
                "ほかの要素の線、矢印、箱の塗りと判定した描画は含めない",
                "文字枠を広げる。観測値 `nearby_elements` は超過部分に重なるほかの要素を示す。"
                "超過部分がその要素の描画で、数式が互換表示で欠けていなければ警告を許容できる",
                EvidenceScope(rules=(), fonts=False, element="all", page=()),
            ),
        ),
        ("notes_mismatch", DiagnosticSpec("error", "pptx", "PPTX の発表者ノートが編集元と違う", "再生成する")),
        ("pptx_unreadable", DiagnosticSpec("error", "pptx", "PPTX を検査できない", "観測値の理由を確かめて再生成する")),
        # PDF の検査
        ("pdf_page_count", DiagnosticSpec("error", "pdf", "PDF のページ数が違う", "変換をやり直す")),
        ("pdf_page_size", DiagnosticSpec("error", "pdf", "PDF のページ寸法が違う", "雛形と `size` を確かめる")),
        (
            "pdf_text_missing",
            DiagnosticSpec(
                "warning",
                "pdf",
                "PDF から抽出した文字に欠落の候補があるか、数式が描かれていない要素がある (文字と数式が混じる要素で数式だけが描かれない場合を含む)",
                "該当ページの画像で表示を確かめる。欠けていなければ許容する",
                _PDF_WARNING,
            ),
        ),
        ("pdf_text_overflow", DiagnosticSpec("error", "pdf", "表示した文字がページの外にある", "配置を修正する")),
        (
            "pdf_font_substitution",
            DiagnosticSpec(
                "warning",
                "pdf",
                "PDF に指定外のフォントがある",
                "フォントの導入と指定を確かめる。意図した置き換えなら許容する",
                _PDF_WARNING,
            ),
        ),
        (
            "pdf_element_text_overflow",
            DiagnosticSpec(
                "error",
                "pdf",
                "表示した文字と数式の線のインクが、図形の文字領域 (余白を含む) から許容幅 (線か塗りのある枠は 0.5 pt、ない枠は 1.5 pt) を超えてはみ出している",
                "領域を広げるか、文章を短くする",
            ),
        ),
        (
            "pdf_line_count_mismatch",
            DiagnosticSpec(
                "warning",
                "pdf",
                "PDF の行数 (文字か数式のある行) が計測と異なる",
                "枠の幅を広げるか、改行を明示する。表示を確かめて問題がなければ許容する",
                _PDF_WARNING,
            ),
        ),
        (
            "pdf_text_unassigned",
            DiagnosticSpec(
                "info",
                "pdf",
                "PDF の字形の一部が、どの要素にも割り当てられていない",
                "雛形の文字なら対応は要らない。要素の文字なら表示を確かめる",
            ),
        ),
        ("pdf_unreadable", DiagnosticSpec("error", "pdf", "PDF を検査できない", "変換をやり直す")),
        # 生成の失敗
        (
            "build_failed",
            DiagnosticSpec(
                "error",
                "build",
                "生成中に例外が起きた (生成コードの誤りなど)",
                "メッセージと観測値の `location` を確認して編集元を修正する",
            ),
        ),
        (
            "build_interrupted",
            DiagnosticSpec(
                "error",
                "build",
                "利用者が生成を中断した",
                "必要なら再実行する。途中の実行ディレクトリは `clean --failed` で消すことができる",
            ),
        ),
        (
            "settings_invalid",
            DiagnosticSpec(
                "error",
                "build",
                "資料の設定 (`deck.toml`)、テーマ・記述規則・実行環境の設定名か値が不正である",
                "表示されたファイルと位置の設定を修正する",
            ),
        ),
        (
            "final_form_mismatch",
            DiagnosticSpec(
                "error",
                "build",
                "最終 PPTX と、標準表示の確認に変換した最終形の PPTX で、スライドの XML か関係が一致しない",
                "再生成する。続く場合は雛形と互換画像の処理を確かめる",
            ),
        ),
        (
            "renderer_failed",
            DiagnosticSpec(
                "error", "build", "表示ソフトでの変換に失敗した", "エラーの詳細と表示ソフトの状態を確認する"
            ),
        ),
        (
            "renderer_busy",
            DiagnosticSpec(
                "error",
                "build",
                "別の変換が実行中で、待ち時間 (`--wait`・実行環境の設定の `wait_seconds`) の間に終わらなかった",
                "観測値の `holder` か `renderer status` で使用中の処理を確かめ、終わってから再実行するか、待ち時間を延ばす",
            ),
        ),
        (
            "renderer_pending",
            DiagnosticSpec(
                "error",
                "build",
                "前回の変換の残存記録 `pending.json` がある",
                "前回の処理の終了を確かめてから再実行する。解除は `renderer clear` で行う",
            ),
        ),
        (
            "renderer_timeout",
            DiagnosticSpec(
                "error",
                "build",
                "変換か事前確認が制限時間を超えたか、作業プロセスが準備を完了しなかった",
                "`renderer status` で状態を確かめる。続く場合は `timeout` を延ばすか、表示ソフトの状態を確かめる",
            ),
        ),
        (
            "renderer_interrupted",
            DiagnosticSpec(
                "error",
                "build",
                "利用者が表示ソフトでの変換を中断した",
                "`renderer status` で状態を確かめてから再実行する",
            ),
        ),
        (
            "renderer_protocol",
            DiagnosticSpec(
                "error",
                "build",
                "変換の作業プロセスの出力 (`renderer clear` の結果を含む) が不正であるか、作業プロセスが途中で終了して使用できない",
                "`renderer status` で状態を確かめてから再実行する。続く場合は表示ソフトの状態を確かめる",
            ),
        ),
        (
            "renderer_missing",
            DiagnosticSpec(
                "error", "build", "表示ソフトの実行ファイルがない", "実行環境の設定の `powershell` を修正する"
            ),
        ),
        ("renderer_unavailable", DiagnosticSpec("error", "build", "表示ソフトを実行できない", "実行環境を確かめる")),
        (
            "invalid_renderer",
            DiagnosticSpec(
                "error",
                "build",
                "表示ソフトの設定が不正である (表形式でない、制限時間・待ち時間の値が不正)",
                "実行環境の設定の `powerpoint` を修正する",
            ),
        ),
        (
            "font_unreadable",
            DiagnosticSpec("error", "build", "フォントを読み取ることができない", "実行環境の設定の `fonts` を修正する"),
        ),
        (
            "font_missing",
            DiagnosticSpec(
                "error", "build", "フォントのファイル指定がない", "実行環境の設定の `fonts` に `path` を書く"
            ),
        ),
        (
            "font_family_mismatch",
            DiagnosticSpec("error", "build", "書体名とフォントの内容が一致しない", "`path`, `index` を修正する"),
        ),
        (
            "windows_font_mismatch",
            DiagnosticSpec(
                "error",
                "build",
                "寸法計算のフォントと Windows に登録された書体を照合できない",
                "同じフォントを Windows に導入する",
            ),
        ),
        ("invalid_pdf", DiagnosticSpec("error", "build", "表示ソフトの出力が PDF でない", "変換をやり直す")),
        ("input_missing", DiagnosticSpec("error", "build", "変換する PPTX がない", "再生成する")),
        ("output_exists", DiagnosticSpec("error", "build", "PDF の出力先が既にある", "新しい実行で再生成する")),
        # 整合検査・最終検査
        ("artifact_unrecorded", DiagnosticSpec("error", "check", "必須の成果物が生成記録にない", "再生成する")),
        (
            "artifact_changed",
            DiagnosticSpec(
                "error", "check", "成果物が生成時と違う", "実行ディレクトリのファイルを変更しない。再生成する"
            ),
        ),
        ("input_changed", DiagnosticSpec("error", "check", "入力ファイルが生成時と違う", "再生成する")),
        ("build_incomplete", DiagnosticSpec("error", "check", "生成が完了していない", "再生成する")),
        (
            "build_not_exportable",
            DiagnosticSpec(
                "error",
                "check",
                "下書き・部分生成の実行は、確認記録と完成物の対象にできない",
                "全ページを通常の指定で再生成する",
            ),
        ),
        (
            "legacy_run",
            DiagnosticSpec("error", "check", "古い形式 (`schema_version` 1) の実行である", "再生成してから確認する"),
        ),
        (
            "record_error",
            DiagnosticSpec(
                "error",
                "check",
                "`check`, `review`, `export`, `clean` を続行できない。原因には実行、ページ、記録の識別子や確認者、確認の種類の指定誤り、"
                "生成記録や確認記録の読み込み失敗や形式の誤り、`runs/` の外への実行の複製、完成物の保存先の誤りがある。"
                "反映中の状態の変化、中断後の自動復旧の失敗、別の処理が実行中で資料単位のロックを待ち時間内に取得できない場合も該当する。"
                "生成の未完了には `build_incomplete`、成果物の不一致には `artifact_changed` または `artifact_unrecorded` を使用する",
                "診断が示す指定を修正する。完成物の保存先は `deck.toml` の `deliverables` で指定する。"
                "記録が破損している場合や実行が前提を満たさない場合は再生成する。ロックを取得できない場合は別の処理の終了後に再実行する",
            ),
        ),
        (
            "review_missing",
            DiagnosticSpec("error", "check", "必要な確認が記録されていない", "確認してから `review record` で記録する"),
        ),
        (
            "warning_unaccepted",
            DiagnosticSpec(
                "error",
                "check",
                "警告が直されず、許容も宣言もされていない",
                "直して再生成するか、`review accept` か `slide.allow_warning()` で許容する",
            ),
        ),
    ]
)

WARNING_CODES: frozenset[str] = frozenset(code for code, spec in DIAGNOSTICS.items() if spec.severity == "warning")


def _cell(value: str) -> str:
    return value.replace("|", "\\|")


def markdown() -> str:
    """`docs/diagnostics.md` の印の間に置く部分（区分ごとの見出しと表）を返す。"""
    sections = []
    for category, title in CATEGORIES.items():
        rows = [
            f"| `{code}` | {SEVERITIES[spec.severity]} | {_cell(spec.summary)} | {_cell(spec.fix)} |"
            for code, spec in DIAGNOSTICS.items()
            if spec.category == category
        ]
        if rows:
            sections.append(
                "\n".join([f"## {title}", "", "| 診断 | 重大度 | 判定条件 | 対処方法 |", "|---|---|---|---|", *rows])
            )
    return "\n\n".join(sections) + "\n"


def _split(text: str) -> tuple[str, str, str]:
    """文書を開始の印の前・印の間・終了の印の後に分ける。"""
    start = text.find(START_MARKER)
    end = text.find(END_MARKER, start + len(START_MARKER)) if start >= 0 else -1
    if start < 0 or end < 0 or text.count(START_MARKER) != 1 or text.count(END_MARKER) != 1:
        raise ValueError(f"生成部分の印 {START_MARKER} と {END_MARKER} が 1 組だけある文書にしてください")
    return text[:start], text[start + len(START_MARKER) : end], text[end + len(END_MARKER) :]


def main(argv: Sequence[str] | None = None) -> int:
    """`python -m slidekit.diagnostics [--write PATH | --check PATH]`。引数がなければ生成部分を標準出力へ出す。"""
    parser = argparse.ArgumentParser(
        prog="python -m slidekit.diagnostics", description="診断の一覧の Markdown を出力・更新・検査する"
    )
    target = parser.add_mutually_exclusive_group()
    target.add_argument(
        "--write", type=Path, metavar="PATH", help="PATH の印の間を、診断の表から作った一覧に置き換える"
    )
    target.add_argument(
        "--check", type=Path, metavar="PATH", help="PATH の印の間が、診断の表から作った一覧と一致するかを確かめる"
    )
    args = parser.parse_args(argv)
    generated = markdown()
    path = args.write or args.check
    if path is None:
        sys.stdout.write(generated)
        return 0
    try:
        text = path.read_text(encoding="utf-8")
        before, current, after = _split(text)
    except (OSError, UnicodeError, ValueError) as error:
        print(f"{path}: {error}", file=sys.stderr)
        return 2
    if args.check is not None:
        if current.strip() == generated.strip():
            return 0
        print(
            f"{path} の診断の一覧が表と一致しません。python -m slidekit.diagnostics --write {path} で更新してください。",
            file=sys.stderr,
        )
        return 1
    updated = f"{before}{START_MARKER}\n\n{generated.strip()}\n\n{END_MARKER}{after}"
    if updated != text:
        path.write_text(updated, encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
