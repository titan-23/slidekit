# slidekit の未解決の問題

2026 年 10 月 11 日の調査で記録した 61 項目はバージョン 0.2 で解消した。
10 月 23 日から 24 日には、数式の寸法、上付きの横分数を含む行のずれ、実行ディレクトリを整理する際の資料の判定に対応した。
11 月 13 日には、折り返しの検出、確認記録の作成と引き継ぎ、要約の表示、残存記録の解除を改善し、[開発と資料作成の改善案](improvements.md) に対応した。

各項目には、確認した版、最小の入力、実行コマンド、期待する結果、実際の結果、対応する回帰試験を書く。
解消した項目は削除し、ここには再現できる未解決事項だけを残す。許容幅の中に残る計測差は、[数式の書き方](math.md#残る差) にまとめる。

## 行間が広く分母が高い入れ子分数の基線のずれ (低)

- 確認した版：slidekit 0.2 (`MEASURE_VERSION` 8、数式の計測 `opentype-4`)、PowerPoint 16.0.20430.20182 (2026 年 10 月 24 日)。
- 最小の入力：独立した数式の `\frac{a}{\frac{b}{c}}` を、20 pt・行間 2.0・上揃えの `equation()` に置く。
- 実行コマンド：`python tools/calibrate.py run CONFIG --work 作業ディレクトリ` (CONFIG は `deck = "cases"` で上の式・大きさ・行間を指定する)。
- 期待する結果：PDF の外側の分数線から求めた基線と計測した基線の差が、照合の許容差に収まる。
- 実際の結果：枠の上端から基線までの距離は PDF が 88.57 pt、計測値が 73.30 pt で、計測上の基線が約 15.27 pt 高い。数式自体の寸法と字形の割り当ては一致し、枠切れもない。差が生じるのは、行間による高さの増分を基線の上下に配分する段階である。
- 回帰試験：なし (1 ケースだけに合わせた条件は加えていない)。この式の 20 pt・行間 1.5 までは照合データ (`tests/data/layout/powerpoint_layout.json`) で差が小さいことを確認した。
- 回避：広い行間を使用する場合は、生成後の PDF と表示で位置を確認する。
- 対応案：分母側が高い別の式と行間を `tools/calibrate.py` で照合し、行間の増分をすべて上に配る条件を確認する。

## PowerPoint 16.0.20527 における乗算記号 × の前後の間隔 (中)

- 確認した版：slidekit 0.2 (`MEASURE_VERSION` 9、数式の計測 `opentype-4`)、PowerPoint 16.0.20527.20150 (2026 年 11 月 13 日)。照合データ `tests/data/powerpoint_math.json` は 16.0.20430.20182 で作った。
- 最小の入力：`a\times b` を 20 pt の文中の数式と独立した数式で置く (数式の照合データの道具の式の一覧にある)。
- 実行コマンド：`printf 'schema_version = 1\ndeck = "math"\n' > math.toml && python tools/calibrate.py run math.toml --work 作業ディレクトリ`
- 期待する結果：照合データと同じく、× の前後に二項演算の空き (4/18 em ずつ) が入り、計測と合う。
- 実際の結果：332 件のうち `a\times b` の 2 件だけが照合データより 8.88 pt (0.444 em) 狭い。PDF の字形の位置では、𝑎 の後と 𝑏 の前の空きが二項演算の空きより小さい。同じ資料の `a\cdot b` は照合データと計測に合う。
  × は PowerPoint が和文の書体で描画する記号 `EAST_ASIAN_FONT_CHARACTERS` に含まれる。PowerPoint の更新によって数式内の × の扱いが変化した可能性があるが、原因は未確認である。
- 回帰試験：なし。`test_math_metrics_match_powerpoint` は保存した照合データと計測を比較するので、PowerPoint の更新では失敗しない。
- 回避：× を使用する式を枠いっぱいに置くときは、生成後の PDF の検査 (`pdf_element_text_overflow`, `pdf_line_count_mismatch`) と表示で確かめる。計測は実際より広いので、はみ出しを見落とす向きの誤差ではない。
- 対応案：`tools/calibrate.py` の `cases` で `\times`, `\div`, `\pm` を、数式の文字の言語 (`lang`) を替えて照合し、空きが消える条件を確認する。原因が分かったら照合データを再生成する。

## ページの一部を変更した場合の全ページ変換 (中)

- 確認した版：slidekit 0.2 (2026 年 11 月 13 日)。
- 最小の入力：33 ページの資料の 1 ページの 1 行だけを修正する。
- 実行コマンド：`slidekit build --project src/deck.toml`
- 期待する結果：変更のないページは前回の変換結果を再利用し、変更したページだけを変換する。
- 実際の結果：標準表示と互換表示の両方で全ページを変換し、約 25 秒かかる。下書きでは `build --draft --slides 14` で指定したページだけを変換できるが、その実行からは完成物を作成できない。
- 回帰試験：なし (機能がない)。
- 対応の条件：完成物の PDF と表示確認用画像は、最終 PPTX と同じスライド XML から変換する必要がある。ページ別に変換した PDF を結合する場合は、リンク、しおり、書体の埋め込みが一括変換の結果と一致することを確認する。
- 対応案：表示のハッシュ値 `evidence_hash` が一致するページは前回の PDF を再利用する。変更したページを変換して PDF を結合し、一括変換した PDF との差を PowerPoint で照合してから採否を判断する。

## 内容を再確認する際の元資料の変更箇所の特定 (低)

- 確認した版：slidekit 0.2 (2026 年 11 月 13 日)。
- 最小の入力：`inputs.documents` の `proofs` を参照する 10 ページの資料で、`proofs` の 1 節だけを修正して生成する。
- 実行コマンド：`slidekit build --project src/deck.toml` の後に `slidekit review status --project src/deck.toml`
- 期待する結果：内容の確認が未確認に戻った理由と、元資料の変わった節の見出しを示す。
- 実際の結果：「元資料の変更 p.3-12（proofs）」のように変更理由と対象ページを表示する。生成記録に保存するのは元資料全体のハッシュ値であるため、変更された節は特定できない。
- 回帰試験：`tests/test_records.py::test_pending_reasons_split_page_and_document_changes` (理由の区別まで)。
- 対応案：元資料が Markdown のときは、節ごとのハッシュ値を生成記録に入れて比べる。

## Windows の Python で起動した変換プロセスへの Ctrl+C の伝達 (低)

- 確認した版：slidekit 0.2 (2026 年 11 月 13 日、コードの確認だけ)。
- 最小の入力：Windows の Python で `slidekit build` を実行し、PowerPoint の変換中に Ctrl+C を押す。
- 実行コマンド：`python -m slidekit build --project src/deck.toml`
- 期待する結果：WSL と同じく、変換の処理 (PowerShell) は現在の変換を終えてから PowerPoint を閉じ、残存記録を消す。
- コードから予想される結果：`start_new_session` による別セッションでの起動は POSIX でのみ有効である。Windows の Python では Ctrl+C が変換プロセスにも届くと考えられる。WSL ではこの問題は発生しない。
- 回帰試験：なし。Windows の Python での動作は未確認である。
- 対応案：Windows では `CREATE_NEW_PROCESS_GROUP` で起動する。
